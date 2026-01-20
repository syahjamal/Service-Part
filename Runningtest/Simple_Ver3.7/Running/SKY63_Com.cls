VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "SKY63_Com"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'now no use
Option Explicit

Public SKY63_InitialFlg As Boolean

Dim hDevice As Long
Dim Data_Snd As String            '送信データ
Dim Data_Rcv As String            '受信データ

Public Function SKY63_APISIO_Initilize(ByRef Rs_Chanel As Long, ByRef Rs232cPa As Variant) As Boolean
'*************************************************
'機能説明：ＲＳ２３２Ｃの初期化
'種類　　：関数
'引数　　：
'戻り値　：処理結果　1:正常　0:未実行　-1:異常
'*************************************************
Dim dwRet As Boolean
Dim SIO_Set_Data As SIOOPN
Dim Xer As Boolean
Dim Tmp As String

 '戻り値の初期化
 Xer = True
 'エラー処理の設定
 On Error GoTo Ers
 
 #If (UseApiSio = True) Then
  SIO_Set_Data.dwBaudrate = Rs232cPa(0)          ' ボーレート
  SIO_Set_Data.dwDataBits = Rs232cPa(1)          ' データビット長
  SIO_Set_Data.dwStopBits = Rs232cPa(2)          ' ストップビット長
  SIO_Set_Data.dwParity = Rs232cPa(3)            ' パリティ
  SIO_Set_Data.dwRcvSize = 1024                  ' 受信バッファサイズ
  SIO_Set_Data.dwXonXoffFlow = Rs232cPa(4)       ' フロー制御
  SIO_Set_Data.dwHardFlow = SIO_HDFLOW_OFF       ' ハードウェアフロー制御
  SIO_Set_Data.dwDuplex = SIO_DUPLEX             ' 全二重/半二重
  SIO_Set_Data.dwXonCode = &H11                  ' XONコード
  SIO_Set_Data.dwXoffCode = &H13                 ' XOFFコード
  hDevice = SioOpen(Rs_Chanel, SIO_Set_Data)
  dwRet = SioReset(hDevice, SIO_RESET_COMM)
  dwRet = dwRet And SioReset(hDevice, SIO_RESET_RBUFF)
 #Else
  If (Rs232cPort(Rs_Chanel).PortOpen = True) Then
   Rs232cPort(Rs_Chanel).PortOpen = False
  End If
  'ﾎﾞｰﾚｰﾄ
  If (Rs232cPa(0) <= 0) Then
   'ﾃﾞﾌｫﾙﾄ設定
   Tmp = "9600,"
  Else
   Tmp = Format(Rs232cPa(0), "0000") + ","
  End If
  'ﾊﾟﾘﾃｨｰ
  Select Case Rs232cPa(3)
   Case 1
    '偶数
    Tmp = Tmp + "o,"
   Case 2
    '奇数
    Tmp = Tmp + "e,"
   Case Else
    'なし:ﾃﾞﾌｫﾙﾄ設定
    Tmp = Tmp + "n,"
  End Select
  'ﾃﾞｰﾀ長
  If (Rs232cPa(1) <= 0) Then
   'ﾃﾞﾌｫﾙﾄ設定
   Tmp = Tmp + "8,"
  Else
   Tmp = Tmp + Format(Rs232cPa(1), "0") + ","
  End If
  'ｽﾄｯﾌﾟﾋﾞｯﾄ
  Select Case Rs232cPa(2)
   Case 1
    Tmp = Tmp + "1.5"
   Case 2
    Tmp = Tmp + "2"
   Case Else
    'ﾃﾞﾌｫﾙﾄ設定
    Tmp = Tmp + "1"
  End Select
  'Comﾎﾟｰﾄの設定処理
  Rs232cPort(Rs_Chanel).Settings = Tmp
  '受信ﾊﾞｯﾌｧ
  Rs232cPort(Rs_Chanel).InBufferSize = 1024
  'ﾃﾞｰﾀ種類の設定
  #If (SIO_BINARY_COM = False) Then
   '通常
   Rs232cPort(Rs_Chanel).InputMode = comInputModeText
  #Else
   'ﾊﾞｲﾅﾘ-
   Rs232cPort(Rs_Chanel).InputMode = comInputModeBinary
  #End If
  'ﾌﾛｰ制御
  Rs232cPort(Rs_Chanel).Handshaking = Rs232cPa(4)
  'ﾎﾟｰﾄのｵｰﾌﾟﾝ
  Rs232cPort(Rs_Chanel).PortOpen = True
  'ﾃﾞﾊﾞｲｽ番号=ﾎﾟｰﾄ番号に設定
  hDevice = Rs_Chanel
  '実行中にエラーが発生しなければ、正常終了と見なす。
  dwRet = Xer
 #End If
 '戻り値の設定
 If (dwRet = False) Or (Xer = False) Then
  '異常時の設定
  SKY63_APISIO_Initilize = False
  '初期化完了ﾌﾗｸﾞを未完了に設定
  SKY63_InitialFlg = False
  '異常表示
  Call MsgBox("Don't Initialize RS232C Port of 63Checker!!", vbCritical, "Message Box - SKY63_APISIO_Initilize")
 Else
  '正常時の設定
  SKY63_APISIO_Initilize = True
  '初期化完了ﾌﾗｸﾞを完了に設定
  SKY63_InitialFlg = True
 End If
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理
Ers:
 Xer = False
 Resume Next

End Function

Friend Function SKY63_Com_Main(ByRef STmp As SqData_DBFormat) As Boolean
'*************************************************
'機能説明：６３チェッカー送受信処理
'種類　　：関数
'引数　　：送信モード，送信データ長，送信データ
'戻り値　：処理結果　1:正常　0:未実行　-1:異常
'*************************************************
Dim i As Integer
Dim CmdTmp As String
Dim Xer As Boolean
Dim DSndBak As String
Dim DRcvBak As String

 '戻り値の初期設定
 Xer = True
 'エラー処理の設定
 On Error GoTo Ers_SKY63_Com_Main
 
 i = 0
 CmdTmp = Trim(STmp.SND_MD)
 Select Case CmdTmp
  Case "SA"
   i = Com_SKY63_SA(STmp)
  Case "RS"
   i = Com_SKY63_RS(STmp)
 End Select
 
 If (i = 1) And (Xer = True) Then
  '正常時
  SKY63_Com_Main = True
 Else
  '異常時
  SKY63_Com_Main = False
 End If
EXXD:
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_SKY63_Com_Main:
 Xer = False
 Resume Next

End Function

Private Function Sky63_Snd_Com(ByRef STmp As String, OpcLen As Integer) As Boolean
'*************************************************
'機能説明：ＥＸ４チェッカーの送信処理（メイン）
'種類　　：関数
'引数　　：STmp 送信ﾃﾞｰﾀ
'　　　　　OpcLen 送信ﾃﾞｰﾀ長(1文字[4ﾋﾞｯﾄ]単位　CMD～D41[FCCの手前まで])
'戻り値　：1→正常　-1→送信異常
'備考　　：OpcLenを1文字単位にしているのは、ｺﾏﾝﾄﾞ長が
'　　　　　1文字の場合もあるため
'*************************************************
Dim i As Integer
Dim Xer As Boolean
Dim SndBuf As String
Dim str1 As String

    Xer = True
    Sky63_SndOK = False
    
    On Error GoTo Ers_Sky63_Snd_Com

Snd:
    STmp = Left$(STmp, OpcLen)

    Select Case STmp
    Case ""
        Sky63_Snd_Com = False
        Exit Function
    Case "8201"
        Rs232cPort(hDevice).InBufferCount = 0
        i = 0
        SndBuf = Chr$(2) + "@@@" + Chr$(3) + vbCrLf
        
Init_Snd1:
        Rs232cPort(hDevice).Output = SndBuf
        
        Form_TM.TmSky63Snd.Enabled = True
        
Init_Wait1:
        DoEvents
        If Sky63_SndCounter = 0 Then
            GoTo Init_Wait1
        Else
            Sky63_SndCounter = 0
            i = i + 1
        End If
        
        If i < 4 Then
            GoTo Init_Snd1
        End If
        
        i = 0
        SndBuf = Chr$(2) + "***" + Chr$(3) + vbCrLf
        
Init_Snd2:
        Rs232cPort(hDevice).Output = SndBuf
        
        Form_TM.TmSky63Snd.Enabled = True
        
Init_Wait2:
        DoEvents
        If Sky63_SndCounter = 0 Then
            GoTo Init_Wait2
        Else
            Sky63_SndCounter = 0
            i = i + 1
        End If
        
        If i < 4 Then
            GoTo Init_Snd2
        End If
    
        SndBuf = Chr$(2) + "0200002810" + Chr$(3) + vbCrLf
        Rs232cPort(hDevice).Output = SndBuf
        
        Form_TM.TmSky63Snd.Enabled = False
        
        If Rs232cPort(hDevice).OutBufferCount = 0 Then
            Form_TM.TmSky63Rcv.Enabled = True
            Sky63_SndOK = True
        End If
    
    Case Else
        
        If Left$(STmp, 2) = "90" Then
            If CInt(Right$(STmp, 2)) < 6 Then
                Sky63_ThSndMode = CInt(Right$(STmp, 2))
            End If
        End If
    
        str1 = Mid$(STmp, 2, 1) + Mid$(STmp, 1, 1) + Mid$(STmp, 4, 1) + Mid$(STmp, 3, 1)
        
        SndBuf = Chr$(2) + "020000" + str1 + Chr$(3) + vbCrLf
        Rs232cPort(hDevice).Output = SndBuf
        
        If Rs232cPort(hDevice).OutBufferCount = 0 Then
            Sky63_SndOK = True
        End If
    
    End Select
 
EXXD:
    If (Xer = True) Then
        Sky63_Snd_Com = True
    End If

    On Error GoTo 0
    
    Exit Function

Ers_Sky63_Snd_Com:
    Xer = False
    Resume Next

End Function

Public Function Sky63_Rcv_Com() As String
'*************************************************
'機能説明：６３チェッカーの受信処理（メイン）
'種類　　：関数
'引数　　：無
'戻り値　：６３チェッカーからの受信データ
'*************************************************
Dim i As Integer
Dim j As Integer
Dim Rcv_D_Len As Long
Dim dwRet As Boolean
Dim RTmp As String
Dim lpStatus As SIOSTA
Dim Checker_Rcv_Data() As Byte
Dim CheckerRcvData As String * 512
Dim RtmpVa As Variant
Dim RcvCrCode As Boolean
Dim Xer As Boolean

 Xer = True

 On Error GoTo Ers_SKY63_Rcv_Com

 RTmp = ""

 RcvCrCode = False

 'Rs232cPort(hDevice).InBufferCount = 0

Rcv:

   If Rs232cPort(hDevice).InBufferCount = 0 Then
    RTmp = ""
    Rcv_D_Len = 0
    GoTo EXXD
   End If

   Rs232cPort(hDevice).InputLen = 0
   
   Rcv_D_Len = 0

   Do
    DoEvents
    Select Case Rs232cPort(hDevice).InputLen

     Case 0
      RtmpVa = Rs232cPort(hDevice).Input

      'RTmp = RTmp + CStr(RtmpVa)
      SKY_RTmpBuf = RTmp + CStr(RtmpVa)

      'If (InStr(RTmp, vbCrLf) > 0) Then
      ' RTmp = Left$(RTmp, InStr(RTmp, vbCrLf))
       'Rcv_D_Len = Len(RTmp)
      If (InStr(SKY_RTmpBuf, vbCrLf) > 0) Then
       SKY_RTmpBuf = Left$(SKY_RTmpBuf, InStr(SKY_RTmpBuf, vbCrLf))
       Rcv_D_Len = Len(SKY_RTmpBuf)
       RcvCrCode = True
      Else
       RcvCrCode = False
      End If

     Case Else
    
    End Select

LoopJmp:
   Loop Until RcvCrCode = True

   'Ex4_RcvDTmp = Space(Ex4Data_Max)
   'Rcv_D_Len = Len(Trim(RTmp))
   Rcv_D_Len = Len(Trim(SKY_RTmpBuf))

   Rs232cPort(hDevice).InBufferCount = 0

   'RTmp = Mid$(RTmp, 8, 1) + Mid$(RTmp, 7, 1) + Mid$(RTmp, 10, 1) + Mid$(RTmp, 9, 1)
   'RTmp = Mid$(RTmp, 9, 1) + Mid$(RTmp, 8, 1) + Mid$(RTmp, 11, 1) + Mid$(RTmp, 10, 1)
   SKY_RTmp = Mid$(SKY_RTmpBuf, 9, 1) + Mid$(SKY_RTmpBuf, 8, 1) + Mid$(SKY_RTmpBuf, 11, 1) + Mid$(SKY_RTmpBuf, 10, 1)

EXXD:
 'Sky63_Rcv_Com = RTmp
 Sky63_Rcv_Com = SKY_RTmp

 On Error GoTo 0

 Exit Function

Ers_SKY63_Rcv_Com:
 Xer = False
 Resume Next

End Function

Private Function Com_SKY63_SA(ByRef SndTmp As SqData_DBFormat) As Integer
'*************************************************
'機能説明：ＳＡコマンドの処理
'種類　　：関数
'引数　　：
'戻り値　：1→正常　-1→送信異常　-2→受信異常
'*************************************************
Dim i As Integer
Dim j As Integer
Dim STmp As String
Dim RTmp As String
Dim OpTmp As String
Dim Rcv_Len As Integer
Dim Ret As Boolean
Dim Xer As Integer

 '戻り値の初期化
 Xer = 1
 'エラー処理の設定
 On Error GoTo Ers
 
 STmp = Trim(SndTmp.Snd_D)
 '送信処理の実行
 'Ret = Sky63_Snd_Com(STmp, 2)
 Ret = Sky63_Snd_Com(STmp, 4)

EXXD:
 '戻り値の設定
 Com_SKY63_SA = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers:
 Xer = -4
 GoTo EXXD

End Function

Private Function Com_SKY63_RS(ByRef SndTmp As SqData_DBFormat) As Integer
'*************************************************
'機能説明：ＲＳコマンドの処理
'種類　　：関数
'引数　　：
'戻り値　：1→正常　-1→送信異常　-2→受信異常
'*************************************************
Dim i As Integer
Dim j As Integer
Dim STmp As String
Dim RTmp As String
Dim OpTmp As String
Dim Rcv_Len As Integer
Dim Ret As Boolean
Dim Xer As Integer

 '戻り値の初期化
 Xer = 1
 'エラー処理の設定
 On Error GoTo Ers
 
 STmp = Trim(SndTmp.Snd_D)
 '送信処理の実行
 'Ret = SKY63_Snd_Com(STmp, 2)

EXXD:
 '戻り値の設定
 Com_SKY63_RS = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers:
 Xer = -4
 GoTo EXXD

End Function

Public Function SKY63_APISIO_Close() As Long
'*************************************************
'機能説明：RS232Cﾎﾟｰﾄのｸﾛｰｽﾞ処理
'種類　　：関数
'引数　　：無
'戻り値　：True 正常  False 異常
'*************************************************
Dim Xer As Long

 '戻り値の初期化
 Xer = 0
 'エラー処理の設定
 On Error GoTo Ers_SKY63_APISIO_Close
 'ｸﾛｰｽﾞ処理
 #If (UseApiSio = True) Then
  If (hDevice > 0) Then
   Xer = SioClose(hDevice)
  End If
 #Else
  If (hDevice > 0) Then
   If (Rs232cPort(hDevice).PortOpen = True) Then
    Rs232cPort(hDevice).PortOpen = False
   End If
  End If
 #End If
 '処理結果の確認
 If (Xer <> 0) Then
  '異常表示
  Call MsgBox("Don't Close RS232C Port of 63Checker!!", vbCritical, "Message Box - SKY63_APISIO_Close")
 End If
EXXD:
 '戻り値の設定
 SKY63_APISIO_Close = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_SKY63_APISIO_Close:
 Xer = -1
 GoTo EXXD

End Function

'未使用
'Private Function SKY63_Rcv_Com_API() As String
'*************************************************
'機能説明：６３チェッカーの受信処理（メイン）
'種類　　：関数
'引数　　：無
'戻り値　：６３チェッカーからの受信データ
'*************************************************
'Dim i As Integer
'Dim j As Integer
'Dim Rcv_D_Len As Long
'Dim dwRet As Boolean
'Dim RTmp As String
'Dim lpStatus As SIOSTA
'Dim Checker_Rcv_Data() As Byte
'Dim CheckerRcvData As String * 512
'Dim RtmpVa As Variant
'Dim RcvCrCode As Boolean
'Dim Xer As Boolean

' Xer = True

' On Error GoTo Ers_SKY63_Rcv_Com_API

' If (Trim(sky63_RcvDTmp) <> "") Then
' Else
'  RTmp = ""
' End If

' RcvCrCode = False

' #If (SIO_BINARY_COM = True) Then
'  ReDim Checker_Rcv_Data(0 To Ex4Data_Max - 1)
' #End If

'Rcv:
' Do
'  DoEvents

'   lpStatus.dwDelimiterCode = CLng(SIO_DELIMITER) Or CLng(&HD)
'   Rcv_D_Len = 0
'   dwRet = SioStatus(hDevice, lpStatus)
'   Rcv_D_Len = lpStatus.dwDelimiterLength

' Loop Until ((EX4_RcvWaitTimer = 0) Or (Rcv_D_Len > 0))

' If (Rcv_D_Len > 0&) Then
'  #If (SIO_BINARY_COM = True) And (UseApiSio = True) Then

'   dwRet = SioRead(hDevice, lpStatus.dwDelimiterCode, Rcv_D_Len, 50&, Checker_Rcv_Data(0))

'   If (dwRet = True) Then
'    For i = 1 To Rcv_D_Len
'     RTmp = RTmp + ChrB$(Checker_Rcv_Data(i - 1))
'    Next i
'    RTmp = StrConv(RTmp, vbUnicode)
'   End If

'  #ElseIf (UseApiSio = True) Then

'   CheckerRcvData = Space(Ex4Data_Max)
'   dwRet = SioRead(hDevice, lpStatus.dwDelimiterCode, Rcv_D_Len, 50&, CheckerRcvData)
'   RTmp = CheckerRcvData

'  #End If

' Else
'  Xer = False
'  RTmp = ""
' End If

'EXXD:
' SKY63_Rcv_Com_API = RTmp
' Data_Rcv = RTmp
' Ex4_RcvData.Length = Format(Rcv_D_Len, "0")

' If (Xer = True) Then
'  EX4_RcvWaitTimer = 0
' Else
' End If

' On Error GoTo 0

' Exit Function

'Ers_SKY63_Rcv_Com_API:
' Xer = False
' Resume Next

'End Function
