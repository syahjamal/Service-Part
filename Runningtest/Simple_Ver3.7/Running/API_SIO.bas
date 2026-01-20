Attribute VB_Name = "API_SIO"
Option Explicit

' 定数
'constant
Public Const SIO_LENGTH = &H0                   ' 固定長 fixed length
Public Const SIO_DELIMITER = &H100              ' デリミタ delimiter

Public Const SIO_RESET_COMM = &H1               ' 通信エラーのリセット reset for communication error
Public Const SIO_RESET_RBUFF = &H2              ' 受信バッファのクリア clear for receiving buffer
Public Const SIO_RESET_WBUFF = &H4              ' 送信バッファのクリア clear for sending buffer
Public Const SIO_RESET_WTIMEOUT = &H8           ' 送信タイムアウトのクリア clear for sending time out

Public Const SIO_EV_NONE = &H0                  ' イベントなし events nothing
Public Const SIO_EV_READ = &H1                  ' 受信完了イベント receiving complation events
Public Const SIO_EV_READERROR = &H2             ' 受信エラーイベントreceving error events
Public Const SIO_EV_WRITE = &H4                 ' 送信完了イベントsending complation events
Public Const SIO_EV_WRITEERROR = &H8            ' 送信エラーイベント sending error events

Public Const SIO_DATABIT_5 = 5                  ' 5 データビット 5 data bit
Public Const SIO_DATABIT_6 = 6                  ' 6 データビット 6 data bit
Public Const SIO_DATABIT_7 = 7                  ' 7 データビット 7 data bit
Public Const SIO_DATABIT_8 = 8                  ' 8 データビット 8 data bit

Public Const SIO_STOPBIT_1 = 0                  ' 1 ストップビット 1 stop bit
Public Const SIO_STOPBIT_15 = 1                 ' 1.5 ストップビット 1.5stop bit
Public Const SIO_STOPBIT_2 = 2                  ' 2 ストップビット 2 stop bit

Public Const SIO_PARITY_NONE = 0                ' パリティなし non parity
Public Const SIO_PARITY_ODD = 1                 ' 奇数パリティ odd parity
Public Const SIO_PARITY_EVEN = 2                ' 偶数パリティ even parity
Public Const SIO_PARITY_MARK = 3                ' パリティビットは常に1 always 1 parity bit
Public Const SIO_PARITY_SPACE = 4               ' パリティビットは常に0 always 0 parity bit

Public Const SIO_FLOW_OFF = 0                   ' フロー制御なし non flow control
Public Const SIO_FLOW_ON = 1                    ' フロー制御あり having flow control

Public Const SIO_HDFLOW_OFF = &H0               ' ハードウェアフロー制御なし non hardware flow control
Public Const SIO_HDFLOW_CTS = &H1               ' CTSフロー制御あり CTS flow control
Public Const SIO_HDFLOW_DSR = &H2               ' DSRフロー制御あり DSR flow control
Public Const SIO_HDFLOW_RTS = &H4               ' RTSフロー制御あり RTS flow control
Public Const SIO_HDFLOW_DTR = &H8               ' DTRフロー制御あり DTR flow control

Public Const SIO_DUPLEX = 0                     ' 全二重 full-duplex
Public Const SIO_HALFDUPLEX = 1                 ' 半二重 harf-duplex(HD)

Public Const SIO_DCTS_ON = &H1                  ' DCTS(Delta Clear To Send) ON
Public Const SIO_DDSR_ON = &H2                  ' DDSR(Delta Data Set Ready) ON
Public Const SIO_TERI_ON = &H4                  ' TERI(Trailing Edge Ring Indicator) ON
Public Const SIO_DDCD_ON = &H8                  ' DDCD(Delta Data Carrier Detect) ON
Public Const SIO_CTS_ON = &H10                  ' CTS(Clear To Send) ON
Public Const SIO_DSR_ON = &H20                  ' DSR(Data Set Ready) ON
Public Const SIO_RI_ON = &H40                   ' RI(Ring Indicator) ON
Public Const SIO_DCD_ON = &H80                  ' DCD(Data Carrier Detect) ON

Public Const SIO_DR_ON = &H1                    ' DR(Data Ready) ON
Public Const SIO_OE_ON = &H2                    ' OE(Overrun Error) ON
Public Const SIO_PE_ON = &H4                    ' PE(Parity Error) ON
Public Const SIO_FE_ON = &H8                    ' FE(Framing Error) ON
Public Const SIO_BI_ON = &H10                   ' BI(Break Interrupt) ON
Public Const SIO_THRE_ON = &H20                 ' THRE(Transmitter Holding Register) ON
Public Const SIO_TEMT_ON = &H40                 ' TEMT(Transmitter Empty) ON
Public Const SIO_RBOF_ON = &H80                 ' RBOF(Receive Buffer Over Flow) ON

Public Const SIO_XOFF_RECEIVE = &H1             ' XOFFコード受信中 XOFF-Code receiving
Public Const SIO_XOFF_SEND = &H2                ' XOFFコード送信中 XOFF-Code sending

Public Const SIO_RTS_OFF = 0                    ' RTS(Request To Send) OFF
Public Const SIO_RTS_ON = 1                     ' RTS(Request To Send) ON

Public Const SIO_DTR_OFF = 0                    ' DTR(Data Terminal Ready) OFF
Public Const SIO_DTR_ON = 1                     ' DTR(Data Terminal Ready) ON

Public Const SIO_BREAK_OFF = 0                  ' ブレーク信号OFF break signal off
Public Const SIO_BREAK_ON = 1                   ' ブレーク信号ON(スペース状態) break signal on

Public Const SIO_WRITE_END = 0                  ' 受信完了 receving complation
Public Const SIO_WRITING = &H1                  ' 送信中 now sending
Public Const SIO_WRITE_TIMEOUT = &H2            ' 送信タイムアウト終了 sending time out end

' エラーコード error code
Public Const APITOOL_ERROR_OPEN = &H2C000001            ' 初期化エラー initial error
Public Const APITOOL_ERROR_PARAMETER = &H2C000002       ' パラメータエラー parameter error

Public Const SIO_ERROR_TIMEOUT = &H2C010001             ' タイムアウトエラー time out error
Public Const SIO_ERROR_RCVBUFFER = &H2C010002           ' 受信バッファエラー receiving buffer error
Public Const SIO_ERROR_BOARD = &H2C010003               ' ボードエラー board error
Public Const SIO_ERROR_COMMUNICATION = &H2C010004       ' 通信エラー communication error
Public Const SIO_ERROR_WRITING = &H2C010005             ' 送信未完了エラー sending incompleted error

' SIOOPN    SioOpen()で使用
Public Type SIOOPN
    dwBaudrate As Long                          ' ボーレート baurate
    dwDataBits As Long                          ' データビット長 data bit length
    dwStopBits As Long                          ' ストップビット長 stop bit length
    dwParity As Long                            ' パリティ parity
    dwXonXoffFlow As Long                       ' フロー制御 flow control
    dwXonCode As Long                           ' XONコード XON-Code
    dwXoffCode As Long                          ' XOFFコード XOFF-Code
    dwHardFlow As Long                          ' ハードウェアフロー制御 hardware flow control
    dwDuplex As Long                            ' 全二重/半二重 full-duplex/harf-duplex
    dwRcvSize As Long                           ' 受信バッファサイズreceiving buffer size
End Type

' SIOSTA    SioStatus()で使用
Public Type SIOSTA
    dwModemStatus As Long                       ' モデムステータス modem status
    dwLineStatus As Long                        ' ラインステータス line status
    dwFlowStatus As Long                        ' フロー制御ステータス flow control status
    dwReceiveLength As Long                     ' 受信データ長 receiving data length
    dwDelimiterCode As Long                     ' デリミタコード delimiter code
    dwDelimiterLength As Long                   ' デリミタまでの受信データ長 receiving data length to delimiter
End Type

' SIOSTAEX    SioStatusEx()で使用
Public Type SIOSTAEX
    dwModemStatus As Long                       'モデムステータス modem status
    dwLineStatus As Long                        'ラインステータス line status
    dwFlowStatus As Long                        'フロー制御ステータス flow control status
    dwReceiveLength As Long                     '受信データ長 reciving data length
    dwDelimiterCode As Long                     'デリミタコード delimiter code
    dwDelimiterLength As Long                   'デリミタまでの受信データ長 receiving data length to delimiter
    dwWriteStatus As Long                       '送信実行状態 sending state
End Type

' SIOCTL    SioControl()で使用
Public Type SIOCTL
    dwRtsLine As Long                           ' RTS
    dwDtrLine As Long                           ' DTR
    dwBreakSignal As Long                       ' ブレーク信号 break signal
End Type


'  Declare宣言
Declare Function SioOpen Lib "apisio.dll" (ByVal dwPortCh As Long, lpOpen As SIOOPN) As Long
Declare Function SioClose Lib "apisio.dll" (ByVal hDevice As Long) As Long

' 条件付きコンパイル
' "ﾂｰﾙ->ｵﾌﾟｼｮﾝ->詳細設定->条件付きコンパイル引数"で設定
' SIO_BINARY_COM = 0 のとき通常データで通信(0x00～0x7fのコードでの通信が可能)
' SIO_BINARY_COM = 1 のときバイナリデータで通信(すべてのコード0x00～0xffでの通信が可能)
' デフォルトはSIO_BINARY_COM = 0(通常データ)
#If SIO_BINARY_COM = False Then   ' 通常データ (SIO_BINARY_COM = 0(False))
 Declare Function SioRead Lib "apisio.dll" (ByVal hDevice As Long, ByVal dwRDelim As Long, ByVal dwRLen As Long, ByVal dwRTime As Long, ByVal szRBuf As String) As Long
 Declare Function SioWrite Lib "apisio.dll" (ByVal hDevice As Long, ByVal dwWDelim As Long, ByVal dwWLen As Long, ByVal dwWTime As Long, ByVal szWBuf As String) As Long
 Declare Function SioWriteEx Lib "apisio.dll" (ByVal hDevice As Long, ByVal dwWDelim As Long, ByVal dwWLen As Long, ByVal dwWTime As Long, ByVal szWBuf As String) As Long
#Else                             ' バイナリデータ (SIO_BINARY_COM = 1(True))
 Declare Function SioRead Lib "apisio.dll" (ByVal hDevice As Long, ByVal dwRDelim As Long, ByVal dwRLen As Long, ByVal dwRTime As Long, bRBuf As Byte) As Long
 Declare Function SioWrite Lib "apisio.dll" (ByVal hDevice As Long, ByVal dwWDelim As Long, ByVal dwWLen As Long, ByVal dwWTime As Long, bWBuf As Byte) As Long
 Declare Function SioWriteEx Lib "apisio.dll" (ByVal hDevice As Long, ByVal dwWDelim As Long, ByVal dwWLen As Long, ByVal dwWTime As Long, bWBuf As Byte) As Long
#End If

Public Declare Function SioStatus Lib "apisio.dll" (ByVal hDevice As Long, lpStatus As SIOSTA) As Long
Public Declare Function SioStatusEx Lib "apisio.dll" (ByVal hDevice As Long, lpStatusEx As SIOSTAEX) As Long
Public Declare Function SioControl Lib "apisio.dll" (ByVal hDevice As Long, lpControl As SIOCTL) As Long
Public Declare Function SioReset Lib "apisio.dll" (ByVal hDevice As Long, ByVal dwResType As Long) As Long
Public Declare Function SioSetBaudrate Lib "apisio.dll" (ByVal hDevice As Long, ByVal dwBaudtrateSet As Long) As Long
Public Declare Function SioSetEvent Lib "apisio.dll" (ByVal hDevice As Long, ByVal dwEventMask As Long, ByVal dwParam1 As Long, ByVal dwParam2 As Long) As Long
Public Declare Function SioWaitEvent Lib "apisio.dll" (ByVal hDevice As Long, dwEventStatus As Long) As Long

