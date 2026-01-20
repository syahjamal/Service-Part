Attribute VB_Name = "MdlDef"
Option Explicit

'various Windows API definition
'040115 エスケープキー1発シャットダウン（極悪）機能追加
Public Type LUID
  UsedPart As Long
  IgnoredForNowHigh32BitPart As Long
End Type

Public Type TOKEN_PRIVILEGES
  PrivilegeCount As Long
  TheLuid As LUID
  Attributes As Long
End Type

'プロセスに関連付けられているアクセストークンを開きます｡
Public Declare Function OpenProcessToken Lib "advapi32" _
    (ByVal ProcessHandle As Long, ByVal DesiredAccess As Long, _
    TokenHandle As Long) As Long

'ローカル一意識別子（LUID）を取得し、指定された特権名を表現します
Public Declare Function LookupPrivilegeValue Lib "advapi32" _
    Alias "LookupPrivilegeValueA" (ByVal lpSystemName As String, _
    ByVal lpName As String, lpLuid As LUID) As Long

'カレントプロセスの擬似ハンドルを返す(P656)
Public Declare Function GetCurrentProcess Lib "kernel32" () As Long

'指定したアクセストークン内の特権を有効または無効にします
Public Declare Function AdjustTokenPrivileges Lib "advapi32" _
    (ByVal TokenHandle As Long, ByVal DisableAllPrivileges As Long, _
    NewState As TOKEN_PRIVILEGES, ByVal BufferLength As Long, _
    PreviousState As TOKEN_PRIVILEGES, ReturnLength As Long) As Long

'カレントユーザーのログオフ、Windowsの終了、再スタートを行う(P1073)
Public Declare Function ExitWindowsEx Lib "user32" _
    (ByVal uFlags As Long, ByVal dwReserved As Long) As Long


Public Const TOKEN_QUERY = &H8
Public Const TOKEN_ADJUST_PRIVILEGES = &H20
Public Const SE_SHUTDOWN_NAME = "SeShutdownPrivilege"
Public Const SE_PRIVILEGE_ENABLED = &H2

'uFlags　は終了の方法を指定する次の定数
Public Const EWX_FORCE = &H4       '応答のないプロセスを強制終了
Public Const EWX_LOGOFF = &H0      'ログオフ
Public Const EWX_REBOOT = &H2      '再起動
Public Const EWX_SHUTDOWN = &H1    'シャットダウン（ノートPCの終了）
Public Const EWX_POWEROFF = &H8    '電源をオフ

'どのウィンドウがアクティブかを調べるAPI関数
Public Declare Function GetActiveWindow Lib "user32" () As Long

'キー入力で運転開始、停止、ステップの各ボタンをできるようにする
Public kaisi_sw As Integer
Public teisi_sw As Integer
Public step_sw As Integer
Public kaisi_ok As Integer
Public INPUT_KEY As Integer
Public OLD_KEY As String
Public back_sw As Integer

Public OLD_STP_NO As Single

'キーストロークをシミュレートする(P1065)
Public Declare Sub keybd_event Lib "user32.dll" _
        (ByVal bVk As Byte, ByVal bScan As Byte, _
         ByVal dwFlags As Long, ByVal dwExtraInfo As Long)
'仮想キーコード・ASCII値・スキャンコード間でコードを変換する(P1067)
'Public Declare Function MapVirtualKey Lib "user32" _
    Alias "MapVirtualKeyA" (ByVal wCode As Long, _
    ByVal wMapType As Long) As Long
Public Const VK_CAPITAL = &H14
Public Const VK_A = &H41
Public Const VK_KANJI = &H19
Public Const VK_RETURN = &HD
Public Const VK_SHIFT = &H10
Public Const VK_HOME = &H24
Public Const VK_END = &H23
Public Const KEYEVENTF_EXTENDEDKEY = &H1
Public Const KEYEVENTF_KEYUP = &H2

'ウィンドウのZオーダーの配置を示す定数の宣言
Public Const HWND_TOPMOST = (-1)

'ウィンドウのサイズと位置の変更に関する定数の宣言
Public Const SWP_NOSIZE = &H1&
Public Const SWP_NOMOVE = &H2&

'ウィンドウのサイズと位置とZオーダーを設定する関数の宣言
Public Declare Function SetWindowPos Lib "user32" (ByVal hWnd As Long, ByVal hWndInsertAfter As Long, ByVal X As Long, ByVal Y As Long, ByVal cx As Long, ByVal cy As Long, ByVal wFlags As Long) As Long

'ウィンドウを生成したスレッドをフォアグラウンドにして、
'ウィンドウをアクティブにする関数の宣言
Public Declare Function SetForegroundWindow Lib "user32.dll" (ByVal hWnd As Long) As Long

'通信バッファをクリアするためのフラグ
Public Tsu_Rst_f As Integer

'通信ポートのエラーを監視する変数
Public Port_Err As Integer

'通常検査(1)か再投入(2)か判定する変数
Public Kensa_St As Integer

'検査ログを取得時、表示された作業指示を保存する変数
Public Log_ModePos As Integer
Public Log_ModeNo(200) As Integer
Public Log_Mode(200) As String
Public Log_EnableF(200) As Integer

'ファイル名を変更するAPI
Public Declare Function MoveFile Lib "kernel32" _
        Alias "MoveFileA" (ByVal lpExistingFileName As String, _
        ByVal lpNewFileName As String) As Long

'*********************************ここからＲ１運転検査追加定義***************************************
'running test program definition
Public Const SafetyChannelMax = 32
Public Const KindOfAdSensorMax = 24
Public Const SaftyInputItemMax = 5
'Public Const GraphChMax = 32

'Public Const StepMax = 300

'050715 冷媒充填追加
'050407 ファン数追加
'050124 室内／室外フラグ、Ｃ０，Ｃ１コマンドファイル名追加
'070518 ファン５０Ｈｚ／６０Ｈｚ、予備エリア追加
'Sebango data format
Public Type Hata_Format
    Number As String              '背番号
    Name As String                '機種名
    VoltFlg As Integer            '電圧指定フラグ
    Freq As Integer               '電源周波数
    Phase As Integer              '線種切替
    PowerLine As Integer          '治具選択フラグ
    ChekerFlg As Integer          'チェッカー選択フラグ
    UsefulAVR As Integer          'ＡＶＲ使用／未使用フラグ
    ByPassSel As Integer          'バイパス選択フラグ
    InOut As Integer              '室内／室外フラグ
    PTFile As String              'パタ－ン
    CTHeater(0 To 5) As Single    'ヒ－タ－電流
    FanRpm As Integer             'ファン電流／回転数切替フラグ
    FanFreq As Integer            '５０Ｈｚ／６０Ｈｚ切替フラグ
    Fan(0 To 15) As Single         'ファン電流（または回転数）
    CoolPower(0 To 1) As Single   '冷房運転時の電力
    CoolPrs(0 To 1) As Single     '冷房運転時の圧力
    CoolCur(0 To 1) As Single     '冷房運転時の電流
    HotPower(0 To 1) As Single    '暖房運転時の電力
    HotPrs(0 To 1) As Single      '暖房運転時の圧力
    HotCur(0 To 1) As Single      '暖房運転時の電流
    WrtEEPFile As String          '書き込みファイル（ダイレクトダウンロード用）
    CmpEEPFile As String          '照合ファイル（ダイレクトダウンロード用）
    IDFile As String              'MiconID用ファイル
    CmdFile As String             'EX4（E2コマンド、E3コマンド）用ファイル
    CCmdFile As String            'EX4（C0コマンド、C1コマンド）用ファイル
    ChkJig1 As Integer            '配管チェック治具１
    ChkJig2 As Integer            '配管チェック治具２
    FanNum As Integer             'ファン数
    RefCharge As Integer          '冷媒充填
    Reserve(0 To 9) As String     '予備エリア
    MenteDate As String           'メンテ日
End Type

'EEPROM data format
Public Type EEP_FORMAT
    HataNo As Integer
    WriteLen(0 To 15) As String
    WriteData(0 To 15) As String
    CmpLen(0 To 15) As String
    CmpData(0 To 15) As String
End Type

'variable data format
Public Type VariableFormat
    Number As String
    Parameter As String
    Var_Name As String
End Type

'E2 command format(for EX4 checker)
Public Type E2Format
    Len As Integer
    CalcData(42) As Integer
    DataName(42) As String
End Type

'E3 command format(for EX4 checker)
Public Type E3Format
    DemandCode As String
    Len As Integer
    CalcData(42) As Integer
    DataName(42) As String
End Type

'Micon ID data format
Public Type MiconIDFormat
    Number As Integer
    MiconID As String
End Type

'comment data format
Public Type Comment_Format
    Number As String
    Mode As String
    Error As String
End Type

'Ｃ０，Ｃ１コマンドフォーマット
'C0~C6 command format(for EX4 checker)
Public Type CFormat
    Len As Integer
    CalcData(42) As Integer
    DataName(42) As String
End Type

'050124 ヘッダー定義追加
'sequence data format
Public Type SQDATA_Format
    StepNo As Integer
    Power_F As String
    Gas_F As String
    Liquid_F As String
    ModeNo As String
    ErrorNo As String
    HeaderT1 As String
    HeaderT2 As String
    SendData As String
    RcvData As String
    CmpData As String
    ModeComment As String
    ErrorComment As String
    Bairitu As Single
    AbsCalc As Integer
    Date As String
End Type

'20070705 Powermeter setting 定義追加
'powermeter format
Public Type PmSelSetting
    PmSelMetod As Integer
    PmSel_Vol(10) As Integer
    PmSel_Jig(4) As Integer
End Type

Public HataData(9999) As Hata_Format

Public EEPData(9999) As EEP_FORMAT

Public NumberBuf As String
Public NameBuf As String

Public Var_dat(200) As VariableFormat

Public E2Mem As E2Format
Public E3Mem(256) As E3Format

Public C0Mem As CFormat
Public C1Mem As CFormat
'20070821 C2~C6 コマンド追加
Public C2Mem As CFormat
Public C3Mem As CFormat
Public C4Mem As CFormat
Public C5Mem As CFormat
Public C6Mem As CFormat


Public MiconID_dat(10) As MiconIDFormat

'こっちのシーケンスデータはファイルから読み出したそのもので判定などでは使わない。
Public Sq_data(1 To StepMax) As SQDATA_Format

'こっちのシーケンスデータは判定などで使用する目的で細分化したほう
Public Sqdata(1 To RT_Step_Max) As SqData_DBFormat

Public SQFileName As String

Public SKY_TH As Single
Public Sky63_ThSndMode As Integer

Public Sky63_SndCounter As Integer
Public Sky63_SndOK As Boolean
Public Sky63_RcvStr As String

'Public SMPLOG_STEP(1 To 300) As String
'Public SMPLOG_MODE(1 To 300) As String
'Public SMPLOG_AD(1 To 32, 1 To 300) As String
'Public SMPLOG_RCV(1 To 300) As String
'Public SMPLOG_VAR(1 To 200, 1 To 300) As String
'Public SMPLOG_COUNTER As Integer

Public SMPLOG_STEP(1 To 999) As String
Public SMPLOG_MODE(1 To 999) As String
Public SMPLOG_AD(1 To 32, 1 To 999) As String
Public SMPLOG_RCV(1 To 999) As String
Public SMPLOG_VAR(1 To 200, 1 To 999) As String
Public SMPLOG_COUNTER As Integer

Public PLC_STEP_InitF As Integer

Public Hata_ResetF As Integer
Public Hata_ResetOLD As Integer

Public Declare Function GetTickCount Lib "kernel32" () As Long

Public GetTickCount_OLD As Long
Public GetTickCount_R1S_OLD As Long
Public GetTickCount_R1R1_OLD As Long

Public GetTickCount_SP As Long

Public Ex4_Layout(50) As Single
Public OPCCODE As Single

Public Snd_VarDat(0 To 9) As String

Public SKY_RTmp As String
Public SKY_RTmpBuf As String

Public DownloadLevel As Integer

Public VRV_InOutOK As Integer

Public Retry_Check_F As Boolean

Public Error_List(255) As Integer
Public ErrorTime As Integer

Public WC_OLD As Integer
Public HataNo_OLD As Integer
Public KishuRunNo_OLD As String

Public KensaNG As Integer

'060710 Sleep関数定義追加
Public Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)

'070517 シーケンサー入出力変数追加
'Public PLCOutForSequence(3) As String
'070908 シーケンサー入出力変数追加
Public PLCOutForSequence(15) As String

'070518 ５０Ｈｚ／６０Ｈｚ対応追加
Public HzNG_F As Integer

'20070705 Powermeter setting 定義追加
Public PmSel As PmSelSetting
Public Powermeter(9999) As Integer
Public PmNumber As Integer

'20070710 SmoLog 保存するかどうかのフラグ追加
Public SmpLogSaveF As Integer

'20070710 日付時刻形式の改善のため追加
Public EndDateTime As Date
Public StartDateTime As Date

'20070822 室内機スイングフラップチェック対応
Public SwingFlapOK As Integer
Public SwingLimitON As Boolean
Public SwingLimitOFF As Boolean

'2007.09.18
Public CmdTHOK_F As Integer
'2007.09.18

'2007.12.10
Public Para_SendOLD(1) As String
'2007.12.10

'Windows NT/2000：システムをシャットダウンまたは再起動するには、
'呼び出し側プロセスは AdjustTokenPrivileges 関数を呼び出して、
'特権を有効にしておかなければなりません。


'Windows 95/98：シェルの仕様により、EWX_FORCE を指定して ExitWindowsEx 関数
'を呼び出すと、ユーザーを完全にログオフさせることはできません
'（システムはすべてのアプリケーションを終了させ、［ネットワークパスワードの
'入力］ダイアログボックスを表示しますが、元のユーザーのデスクトップはそのまま
'残っています）。ユーザーを強制的にログオフさせるには、［エクスプローラ］を
'終了させた後、EWX_LOGOFF と EWX_FORCE を指定して ExitWindowsEx 関数を
'呼び出してください。

Public Function sShutdown(myFlags As Long) As Long
    
'*************************************************
'function illustration：Windows shutdown(turn off)program
'type　　             ：function
'parameter            ：myFlags(shutdown,log off, ect..)
'return　             ：
'*************************************************
    
    'If CreateObject("SYSINFO.Sysinfo").OSPlatform = 2 Then
    If RunningTestForm.SysInfo1.OSPlatform = 2 Then
    'OS version : NT4,Win2000,WinXP
    'OS version : Win9X(this progarm is no use.)
    'OSがNT4・Win2000・WinXP の場合
    'OSがWin9x系の場合はExitWindowsEx関数のみでいい
        Dim lngResult    As Long
        Dim hTokenHandle As Long
        Dim tmpLuid      As LUID
        Dim tkpNew       As TOKEN_PRIVILEGES
        Dim tkpPrevious As TOKEN_PRIVILEGES
        'プロセスに関連づけアクセストークンのオープン
        lngResult = OpenProcessToken(GetCurrentProcess, TOKEN_QUERY Or _
                                TOKEN_ADJUST_PRIVILEGES, hTokenHandle)
         If lngResult = 0 Then Exit Function
        'ローカルシステムのシャットダウン特権の取得
        lngResult = LookupPrivilegeValue(vbNullString, _
                                            SE_SHUTDOWN_NAME, tmpLuid)
        If lngResult = 0 Then Exit Function
        tkpNew.PrivilegeCount = 1
        tkpNew.TheLuid = tmpLuid
        tkpNew.Attributes = SE_PRIVILEGE_ENABLED
        'アクセストークンの特権を変更する
        lngResult = AdjustTokenPrivileges(hTokenHandle, False, _
                                tkpNew, Len(tkpPrevious), tkpPrevious, 0&)
        If lngResult = 0 Then Exit Function
    End If
        lngResult = ExitWindowsEx(myFlags, 0&)
        sShutdown = lngResult
End Function
