Attribute VB_Name = "API_AIOWDM"
'===============================================================================================
'       AIO用ヘッダファイル
'===============================================================================================

'header file for A/D board program

'-----------------------------------------------------------------------------------------------
'入力レンジ
'input range
'-----------------------------------------------------------------------------------------------
Public Const PM10 = 0                   '±10V
Public Const PM5 = 1                    '±5V
Public Const PM25 = 2                   '±2.5V
Public Const PM125 = 3                  '±1.25V
Public Const PM1 = 4                    '±1V
Public Const PM0625 = 5                 '±0.625V
Public Const PM05 = 6                   '±0.5V
Public Const PM03125 = 7                '±0.3125V
Public Const PM025 = 8                  '±0.25V
Public Const PM0125 = 9                 '±0.125V
Public Const PM01 = 10                  '±0.1V
Public Const PM005 = 11                 '±0.05V
Public Const PM0025 = 12                '±0.025V
Public Const PM00125 = 13               '±0.0125V

Public Const P10 = 50                   '0～10V
Public Const P5 = 51                    '0～5V
Public Const P4095 = 52                 '0～4.095V
Public Const P25 = 53                   '0～2.5V
Public Const P125 = 54                  '0～1.25V
Public Const P1 = 55                    '0～1V
Public Const P05 = 56                   '0～0.5V
Public Const P025 = 57                  '0～0.25V
Public Const P01 = 58                   '0～0.1V
Public Const P005 = 59                  '0～0.05V
Public Const P0025 = 60                 '0～0.025V
Public Const P00125 = 61                '0～0.0125V

Public Const P20MA = 100                '0～20mA
Public Const P4TO20MA = 101             '4～20mA

Public Const P1TO5 = 150                '1～5V


'-----------------------------------------------------------------------------------------------
'アナログ入力イベント
'analog input events
'-----------------------------------------------------------------------------------------------
Public Const AIE_START = &H2            'AD変換開始条件成立イベント
Public Const AIE_RPTEND = &H10          'リピート終了イベント
Public Const AIE_END = &H20             'デバイス動作終了イベント
Public Const AIE_DATA_NUM = &H80        'データ指定個数格納イベント
Public Const AIE_OFERR = &H10000        'オーバーフローイベント
Public Const AIE_SCERR = &H20000        'サンプリングクロックエラーイベント
Public Const AIE_ADERR = &H40000        'AD変換エラーイベント

'-----------------------------------------------------------------------------------------------
'アナログ出力イベント
'analog output events
'-----------------------------------------------------------------------------------------------
Public Const AOE_START = &H2            'DA変換開始条件成立イベント
Public Const AOE_RPTEND = &H10          'リピート終了イベント
Public Const AOE_END = &H20             'デバイス動作終了イベント
Public Const AOE_DATA_NUM = &H80        'データ指定個数格納イベント
Public Const AOE_SCERR = &H20000        'サンプリングクロックエラーイベント
Public Const AOE_ADERR = &H40000        'DA変換エラーイベント

'-----------------------------------------------------------------------------------------------
'アナログ入力ステータス
'analog input status
'-----------------------------------------------------------------------------------------------
Public Const AIS_BUSY = &H1             'デバイス動作中
Public Const AIS_START_TRG = &H2        '開始トリガ待ち
Public Const AIS_DATA_NUM = &H10        '指定個数以上データ格納
Public Const AIS_OFERR = &H10000        'オーバーフロー
Public Const AIS_SCERR = &H20000        'サンプリングクロックエラー
Public Const AIS_ADERR = &H40000        'AD変換エラー

'-----------------------------------------------------------------------------------------------
'アナログ出力ステータス
'analog output status
'-----------------------------------------------------------------------------------------------
Public Const AOS_BUSY = &H1             'デバイス動作中
Public Const AOS_START_TRG = &H2        '開始トリガ待ち
Public Const AOS_DATA_NUM = &H10        '指定個数以上データ格納
Public Const AOS_SCERR = &H20000        'サンプリングクロックエラー
Public Const AOS_DAERR = &H40000        'DA変換エラー

'-----------------------------------------------------------------------------------------------
'アナログ入力メッセージ
'analog input message
'-----------------------------------------------------------------------------------------------
Public Const AIOM_AIE_START = &H1000    'AD変換開始条件成立イベント
Public Const AIOM_AIE_RPTEND = &H1001   'リピート終了イベント
Public Const AIOM_AIE_END = &H1002      'デバイス動作終了イベント
Public Const AIOM_AIE_DATA_NUM = &H1003 'データ指定個数格納イベント
Public Const AIOM_AIE_OFERR = &H1004    'オーバーフローイベント
Public Const AIOM_AIE_SCERR = &H1005    'サンプリングクロックエラーイベント
Public Const AIOM_AIE_ADERR = &H1006    'AD変換エラーイベント

'-----------------------------------------------------------------------------------------------
'アナログ出力メッセージ
'analog output message
'-----------------------------------------------------------------------------------------------
Public Const AIOM_AOE_START = &H1020    'DA変換開始条件成立イベント
Public Const AIOM_AOE_RPTEND = &H1021   'リピート終了イベント
Public Const AIOM_AOE_END = &H1022      'デバイス動作終了イベント
Public Const AIOM_AOE_DATA_NUM = &H1023 'データ指定個数格納イベント
Public Const AIOM_AOE_SCERR = &H1025    'サンプリングクロックエラーイベント
Public Const AIOM_AOE_ADERR = &H1026    'DA変換エラーイベント


'-----------------------------------------------------------------------------------------------
'関数プロトタイプ
'prototype for function
'-----------------------------------------------------------------------------------------------
'共通関数
'common function
Declare Function AioInit Lib "CAIO.DLL" _
                (ByVal DeviceName As String, ByRef Id As Integer) As Long
Declare Function AioExit Lib "CAIO.DLL" _
                (ByVal Id As Integer) As Long
Declare Function AioResetDevice Lib "CAIO.DLL" _
                (ByVal Id As Integer) As Long
Declare Function AioGetErrorString Lib "CAIO.DLL" _
                (ByVal ErrorCode As Long, ByVal ErrorString As String) As Long
Declare Function AioQueryDeviceName Lib "CAIO.DLL" _
                (ByVal Index As Integer, ByVal DeviceName As String, ByVal Device As String) As Long
Declare Function AioGetDeviceType Lib "CAIO.DLL" _
                (ByVal Device As String, ByRef DeviceType As Integer) As Long

'アナログ入力関数
'analog input function
Declare Function AioGetAiMaxChannels Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByRef AiMaxChannels As Integer) As Long
Declare Function AioGetAiResolution Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByRef AiResolution As Integer) As Long
Declare Function AioSetAiInputMethod Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByVal AiInputMethod As Integer) As Long
Declare Function AioGetAiInputMethod Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByRef AiInputMethod As Integer) As Long
Declare Function AioSetAiChannels Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByVal AiChannels As Integer) As Long
Declare Function AioGetAiChannels Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByRef AiChannels As Integer) As Long
Declare Function AioSetAiRange Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByVal AiChannel As Integer, ByVal AiRange As Integer) As Long
Declare Function AioGetAiRange Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByVal AiChannel As Integer, ByRef AiRange As Integer) As Long
Declare Function AioSetAiRangeAll Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByVal AiRange As Integer) As Long
Declare Function AioSetAiMemoryType Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByVal AiMemoryType As Integer) As Long
Declare Function AioGetAiMemoryType Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByRef AiMemoryType As Integer) As Long
Declare Function AioSetAiRepeatTimes Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByVal AiRepeatTimes As Long) As Long
Declare Function AioGetAiRepeatTimes Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByRef AiRepeatTimes As Long) As Long
Declare Function AioSetAiClockType Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByVal AiClockType As Integer) As Long
Declare Function AioGetAiClockType Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByRef AiClockType As Integer) As Long
Declare Function AioSetAiSamplingClock Lib "CAIO.DLL" _
                  (ByVal Id As Integer, ByVal AiSamplingClock As Single) As Long
Declare Function AioGetAiSamplingClock Lib "CAIO.DLL" _
                  (ByVal Id As Integer, ByRef AiSamplingClock As Single) As Long
Declare Function AioSetAiStartTrigger Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByVal AIStartTrigger As Integer) As Long
Declare Function AioGetAiStartTrigger Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByRef AIStartTrigger As Integer) As Long
Declare Function AioSetAiStartLevel Lib "CAIO.DLL" _
                  (ByVal Id As Integer, ByVal AiChannel As Integer, ByVal AiStartLevel As Long, ByVal AiDirection As Integer) As Long
Declare Function AioGetAiStartLevel Lib "CAIO.DLL" _
                  (ByVal Id As Integer, ByVal AiChannel As Integer, ByRef AiStartLevel As Long, ByRef AiDirection As Integer) As Long
Declare Function AioSetAiStopTrigger Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByVal AiStopTrigger As Integer) As Long
Declare Function AioGetAiStopTrigger Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByRef AiStopTrigger As Integer) As Long
Declare Function AioSetAiStopTimes Lib "CAIO.DLL" _
                  (ByVal Id As Integer, ByVal AiStopTimes As Long) As Long
Declare Function AioGetAiStopTimes Lib "CAIO.DLL" _
                  (ByVal Id As Integer, ByRef AiStopTimes As Long) As Long
Declare Function AioSetAiStopLevel Lib "CAIO.DLL" _
                  (ByVal Id As Integer, ByVal AiChannel As Integer, ByVal AiStopLevel As Long, ByVal AiDirection As Integer) As Long
Declare Function AioGetAiStopLevel Lib "CAIO.DLL" _
                  (ByVal Id As Integer, ByVal AiChannel As Integer, ByRef AiStopLevel As Long, ByRef AiDirection As Integer) As Long
Declare Function AioSetAiStopDelayTimes Lib "CAIO.DLL" _
                  (ByVal Id As Integer, ByVal AiStopDelayTimes As Long) As Long
Declare Function AioGetAiStopDelayTimes Lib "CAIO.DLL" _
                  (ByVal Id As Integer, ByRef AiStopDelayTimes As Long) As Long
Declare Function AioSetAiEvent Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByVal hWnd As Long, ByVal AiEvent As Long) As Long
Declare Function AioGetAiEvent Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByRef hWnd As Long, ByRef AiEvent As Long) As Long
Declare Function AioSetAiEventSamplingTimes Lib "CAIO.DLL" _
                  (ByVal Id As Integer, ByVal AIEventSamplingTimes As Long) As Long
Declare Function AioGetAiEventSamplingTimes Lib "CAIO.DLL" _
                  (ByVal Id As Integer, ByRef AIEventSamplingTimes As Long) As Long
Declare Function AioSetAiCondition Lib "CAIO.DLL" _
                (ByVal Id As Integer) As Long
Declare Function AioSingleAi Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByVal AiChannel As Integer, ByRef AiData As Long) As Long
Declare Function AioMultiAi Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByVal AiChannels As Integer, ByRef AiData As Long) As Long
Declare Function AioStartAi Lib "CAIO.DLL" _
                (ByVal Id As Integer) As Long
Declare Function AioStopAi Lib "CAIO.DLL" _
                (ByVal Id As Integer) As Long
Declare Function AioGetAiStatus Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByRef AiStatus As Long) As Long
Declare Function AioGetAiSamplingCount Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByRef AiSamplingCount As Long) As Long
Declare Function AioGetAiRepeatCount Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByRef AiRepeatCount As Long) As Long
Declare Function AioGetAiStopTriggerCount Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByRef AiStopTriggerCount As Long) As Long
Declare Function AioGetAiSamplingData Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByRef AiSamplingTimes As Long, ByRef AiData As Long) As Long
Declare Function AioResetAiStatus Lib "CAIO.DLL" _
                (ByVal Id As Integer) As Long
Declare Function AioResetAiMemory Lib "CAIO.DLL" _
                (ByVal Id As Integer) As Long


'アナログ出力関数
'analog output function
Declare Function AioSingleAo Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByVal AoChannel As Integer, ByVal AoData As Long) As Long
Declare Function AioMultiAo Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByVal AoChannels As Integer, ByRef AoData As Long) As Long
Declare Function AioGetAoResolution Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByRef AoResolution As Integer) As Long
Declare Function AioSetAoChannels Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByVal AoChannels As Integer) As Long
Declare Function AioGetAoChannels Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByRef AoChannels As Integer) As Long
Declare Function AioGetAoMaxChannels Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByRef AoMaxChannels As Integer) As Long
Declare Function AioSetAoRange Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByVal AoChannel As Integer, ByVal AoRange As Integer) As Long
Declare Function AioGetAoRange Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByVal AoChannel As Integer, ByRef AoRange As Integer) As Long
Declare Function AioSetAoRangeAll Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByVal AoRange As Integer) As Long

Declare Function AioSetAoMemoryType Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByVal AoMemoryType As Integer) As Long
Declare Function AioGetAoMemoryType Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByRef AoMemoryType As Integer) As Long
Declare Function AioSetAoRepeatTimes Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByVal AoRepeatTimes As Long) As Long
Declare Function AioGetAoRepeatTimes Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByRef AoRepeatTimes As Long) As Long
Declare Function AioSetAoClockType Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByVal AoClockType As Integer) As Long
Declare Function AioGetAoClockType Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByRef AoClockType As Integer) As Long
Declare Function AioSetAoSamplingClock Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByVal AoSamplingClock As Single) As Long
Declare Function AioGetAoSamplingClock Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByRef AoSamplingClock As Single) As Long
Declare Function AioSetAoSamplingData Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByVal AoSamplingTimes As Long, ByRef AoData As Long) As Long
Declare Function AioGetAoSamplingTimes Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByRef AoSamplingTimes As Long) As Long
Declare Function AioSetAoStartTrigger Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByVal AoStartTrigger As Integer) As Long
Declare Function AioGetAoStartTrigger Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByRef AoStartTrigger As Integer) As Long
Declare Function AioSetAoStopTrigger Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByVal AoStopTrigger As Integer) As Long
Declare Function AioGetAoStopTrigger Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByRef AoStopTrigger As Integer) As Long
Declare Function AioSetAoEvent Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByVal hWnd As Long, ByVal AoEvent As Long) As Long
Declare Function AioGetAoEvent Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByRef hWnd As Long, ByRef AoEvent As Long) As Long
Declare Function AioSetAoEventSamplingTimes Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByVal AoSamplingTimes As Long) As Long
Declare Function AioGetAoEventSamplingTimes Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByRef AoSamplingTimes As Long) As Long
Declare Function AioStartAo Lib "CAIO.DLL" _
                (ByVal Id As Integer) As Long
Declare Function AioStopAo Lib "CAIO.DLL" _
                (ByVal Id As Integer) As Long
Declare Function AioEnableAo Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByVal AoChannel As Integer) As Long
Declare Function AioDisableAo Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByRef AoChannel As Integer) As Long
Declare Function AioGetAoStatus Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByRef AoStatus As Long) As Long
Declare Function AioGetAoSamplingCount Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByRef AoSamplingCount As Long) As Long
Declare Function AioGetAoRepeatCount Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByRef AoRepeatCount As Long) As Long
Declare Function AioResetAoStatus Lib "CAIO.DLL" _
                (ByVal Id As Integer) As Long
Declare Function AioResetAoMemory Lib "CAIO.DLL" _
                (ByVal Id As Integer) As Long


'デジタル入出力関数
'digital input/output function
Declare Function AioInputDiBit Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByVal DiBit As Integer, ByRef DiData As Long) As Long
Declare Function AioOutputDoBit Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByVal DoBit As Integer, ByVal DoData As Long) As Long
Declare Function AioInputDiByte Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByVal DiPort As Integer, ByRef DiData As Long) As Long
Declare Function AioOutputDoByte Lib "CAIO.DLL" _
                (ByVal Id As Integer, ByVal DoPort As Integer, ByVal DoData As Long) As Long






