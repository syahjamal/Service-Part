VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "SP_Com"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit                      'このステートメントを記述した場合、変数は、
                                     'Dim、Private、Public、ReDim、Static などの
                                     '各ステートメントで明示的に宣言する必要があります。
                                     '宣言されていない変数名を使うと、コンパイル時にエラーが発生します。
Public TimerReset As Boolean
Public SP_RcvWaitTimer As Long  '受信待ちﾀｲﾏｰ
                                'クラス モジュール内の Public 変数は、クラスの特定インスタンスへの参照を含む
                                'オブジェクト変数を持っている場合にのみ、外部からアクセスが可能です。
Dim hDevice As Long
Dim Data_Snd As String          '送信データ
Dim Data_Rcv As String          '受信データ
Dim SP_SndData As SP_Snd_FORMAT '送信データ（解析済み）
Dim SP_RcvData As SP_RCV_FORMAT '受信データ（解析済み）

'071201
Dim SP_RcvDTmp As String         '受信データ（受信途中経過）
Const SPData_Max = 100

Private Function SP_Snd_Com(ByRef STmp As String, OpcLen As Integer) As Integer
'*************************************************
'機能説明：ＳＰコンバータ送信処理
'種類　　：関数
'引数　　：Snd_Data　送信データ
'戻り値　：送信結果　1:正常
'*************************************************

'*************************************************
'function illustration：data sending to SP converter(main program)
'type　　             ：function
'parameter            ：STmp,OpcLen
'return　             ：true:normality,false:abnormality
'*************************************************

Dim i As Integer, Data_Sum As Integer
Dim dwRet As Boolean
Dim lpStatus As SIOSTA
Dim Checker_Snd_Data(100) As Byte
Dim Xer As Boolean
Dim STmpVa As Variant

 '処理結果ﾌﾗｸﾞの初期化（OKに設定）
 Xer = True
 'エラー処理の設定
 On Error GoTo Ers
 'ApiSio関数の設定
 #If (UseApiSio = True) Then
  'デミリタの設定
  lpStatus.dwDelimiterCode = SIO_DELIMITER Or CLng(&HD)
  '受信バッファ確認
  dwRet = SioStatus(hDevice, lpStatus)
  i = CInt(lpStatus.dwReceiveLength)
  If (i > 0) Then
   '受信バッファのクリア
   dwRet = SioReset(hDevice, SIO_RESET_RBUFF)
   '送信バッファのクリア
   dwRet = SioReset(hDevice, SIO_RESET_WBUFF)
  End If
 #End If
 'データの送信実行
 'STXとETXの設定
 'STmp = Chr$(&H2) & Left$(STmp, OpcLen * 2) & Chr$(&H3)
 STmp = Chr$(&H2) & Left$(STmp, OpcLen) & Chr$(&H3)
 '+2は、STXとETXのﾃﾞｰﾀ長
 OpcLen = OpcLen + 2&
 'BCCの設定処理
 'SP_SndData.Bcc = SP_Bcc(STmp, OpcLen * 2)
 SP_SndData.Bcc = SP_Bcc(STmp, OpcLen)
 STmp = STmp + SP_SndData.Bcc
 OpcLen = OpcLen + 1&
 '送信データの保存
 Data_Snd = STmp
 'If (CInt(Val(SP_SndData.ErrCode)) = OpcLen) Then
 If (Len(STmp) = OpcLen) Then
  '+1は、BCCのﾃﾞｰﾀ長
'  OpcLen = OpcLen + 1&
  #If (SIO_BINARY_COM = True) And (UseApiSio = True) Then
   'バイナリーデータへ変換
   STmp = StrConv(STmp, vbFromUnicode)
   For i = 1 To OpcLen
    Checker_Snd_Data(i - 1) = AscB(MidB$(STmp, i, 1))
   Next i
   'RS232Cへの出力処理
   dwRet = SioWrite(hDevice, SIO_LENGTH, OpcLen, 50&, Checker_Snd_Data(0))
  #ElseIf (UseApiSio = True) Then
   'RS232Cへの出力処理
   dwRet = SioWrite(hDevice, SIO_LENGTH, OpcLen, 50&, STmp)
  #Else
   '標準関数を使用する
   'ﾊﾞｯﾌｧｸﾘｱ
   Rs232cPort(hDevice).InBufferCount = 0
   Rs232cPort(hDevice).OutBufferCount = 0
   '送信処理
   #If (SIO_BINARY_COM = True) Then
    'バイナリーデータへ変換
    STmp = StrConv(STmp, vbFromUnicode)
    For i = 1 To OpcLen
     Checker_Snd_Data(i - 1) = AscB(MidB$(STmp, i, 1))
    Next i
    STmp = StrConv(STmp, vbUnicode)
    STmpVa = Checker_Snd_Data
   #Else
    STmpVa = STmp
   #End If
   'RS232Cへの出力処理
   Rs232cPort(hDevice).Output = STmpVa
  #End If
 Else
  '処理結果=NG
  Xer = False
 End If
 '戻り値の設定
 If (Xer = True) Then
  '正常時の設定
  SP_Snd_Com = 1
 Else
  '異常時の設定
  SP_Snd_Com = -1
 End If
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers:
 Xer = False
 Resume Next

End Function

'now no use
Private Function SP_Rcv_Com_API() As String
'*************************************************
'機能説明：ＳＰコンバータ受信処理
'種類　　：関数
'引数　　：無
'戻り値　：受信データ
'*************************************************
Dim i As Integer, Rcv_D_Len As Long
Dim dwRet As Boolean, RTmp As String
Dim lpStatus As SIOSTA
Dim Checker_Rcv_Data(100) As Byte
Dim CheckerRcvData As String * 512

 'エラー処理の設定
 On Error GoTo Ers
 '相手からのデータを受信
 '受信バッファのチェック
 lpStatus.dwDelimiterCode = SIO_DELIMITER Or CLng(&H3)
 Rcv_D_Len = 0
 If (SP_RcvWaitTimer <= 0) Then
  '待機時間を変更する場合は、SP_RcvWaitTimerを変更する
  SP_RcvWaitTimer = 2
 End If
 dwRet = SioStatus(hDevice, lpStatus)
 Rcv_D_Len = lpStatus.dwDelimiterLength
 '受信データの処理
 If (Rcv_D_Len > 0&) Then
  
#If (SIO_BINARY_COM = True) Then
  dwRet = SioRead(hDevice, SIO_LENGTH, Rcv_D_Len, 10&, Checker_Rcv_Data(0))
  If (dwRet = True) Then
   '文字データへ変換
   RTmp = ""
   For i = 1 To Rcv_D_Len
    RTmp = RTmp + ChrB$(Checker_Rcv_Data(i - 1))
   Next i
   'ユニコードへの変換
   RTmp = StrConv(RTmp, vbUnicode)
  End If
#Else
  CheckerRcvData = Space(512)
  '読出ｺﾏﾝﾄﾞの送信処理
  dwRet = SioRead(hDevice, lpStatus.dwDelimiterCode, Rcv_D_Len, 50&, CheckerRcvData)
  RTmp = CheckerRcvData
#End If

 End If
 '戻り値の設定
 If (Rcv_D_Len > 0) Then
  '正常時の設定
  SP_Rcv_Com_API = RTmp
  Data_Rcv = RTmp
 Else
  '異常時の設定
  SP_Rcv_Com_API = ""
  Data_Rcv = ""
 End If
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理
Ers:
 Resume Next

End Function
Friend Function SP_Com_Main(ByRef Snd_Data As SP_Snd_FORMAT) As SP_Ack_Format
'*************************************************
'機能説明：ＳＰコンバータ送受信処理（メイン）
'種類　　：関数
'引数　　：送信モード，送信データ長，送信データ
'戻り値　：処理結果　1:正常　0:未実行　-1:異常
'*************************************************

'*************************************************
'function illustration：SP converter communication(main program)
'type　　             ：function
'parameter            ：STmp(SP_Snd_FORMAT)
'return　             ：SP_Ack_Format
'*************************************************

Dim i As Integer
Dim Xer As Boolean

 '戻り値の初期設定
 Xer = True
 'エラー処理の設定
 On Error GoTo Ers
 'ﾃﾞｰﾀがない場合は、未実行とする
 If (Trim(Snd_Data.A1A2) = "") Then
  SP_Com_Main.Com_Result = False
  SP_Com_Main.ErrCode = -1
  GoTo EXXD
 End If
 '送信ﾃﾞｰﾀの代入
 SP_SndData = Snd_Data
 '受信データの初期化
 Xer = SP_Rcv_VInit(SP_RcvData)
 '通信ｺﾏﾝﾄﾞの分岐処理
 i = 0
 Select Case SP_SndData.A1A2
  Case "RR"
   i = Com_SP_RR(SP_SndData)
  Case "SF"
   i = Com_SP_SF(SP_SndData)
  Case "SO"
   i = Com_SP_SO(SP_SndData)
  Case "CF"
   i = Com_SP_CF(SP_SndData)
  Case "CO"
   i = Com_SP_CO(SP_SndData)
  Case "CT"
   i = Com_SP_CT(SP_SndData)
  Case "CE"
   i = Com_SP_CE(SP_SndData)
  Case "CR"
   i = Com_SP_CR(SP_SndData)
  Case "IC"
   i = Com_SP_IC(SP_SndData)
  Case "IU"
   i = Com_SP_IU(SP_SndData)
  Case "IT"
   i = Com_SP_IT(SP_SndData)
  Case "IS"
   i = Com_SP_IS(SP_SndData)
  Case "IM"
   i = Com_SP_IM(SP_SndData)
  Case Else
   i = 0
 End Select
EXXD:
 '戻り値の設定
 SP_Com_Main.Ana_SndData = SP_SndData
 SP_Com_Main.Data_Snd = Data_Snd
 SP_Com_Main.Ana_RcvData = SP_RcvData
 SP_Com_Main.Data_Rcv = Data_Rcv
 If (i = 1) And (Xer = True) Then
  '正常時
  SP_Com_Main.Com_Result = True
  SP_Com_Main.ErrCode = 0
 Else
  '異常時
  SP_Com_Main.Com_Result = False
  SP_Com_Main.ErrCode = i
 End If
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers:
 Xer = False
 Resume Next

End Function
Friend Function SP_APISIO_Initilize(ByRef Rs_Chanel As Long, ByRef Rs232cPa As Variant) As Boolean
'*************************************************
'機能説明：ＲＳ２３２Ｃの初期化
'種類　　：関数
'引数　　：
'戻り値　：処理結果　1:正常　0:未実行　-1:異常
'*************************************************

'*************************************************
'function illustration：SP converter initialize
'type　　             ：function
'parameter            ：Rs_Chanel,Ps232cPa
'return　             ：1:normality,other:abnormality
'*************************************************

Dim dwRet As Boolean
Dim SIO_Set_Data As SIOOPN
Dim Xer As Boolean
Dim Tmp As String

 '戻り値の初期化
 Xer = True
 'エラー処理の設定
 On Error GoTo Ers
 'Setting of Chanel For NSKY Checker
 #If (UseApiSio = True) Then
  SIO_Set_Data.dwBaudrate = Rs232cPa(0)     'ボーレート
  SIO_Set_Data.dwDataBits = Rs232cPa(1)     'データビット長
  SIO_Set_Data.dwStopBits = Rs232cPa(2)     'ストップビット長
  SIO_Set_Data.dwParity = Rs232cPa(3)       'パリティ
  SIO_Set_Data.dwRcvSize = 1024             '受信バッファサイズ
  SIO_Set_Data.dwXonXoffFlow = Rs232cPa(4)  'フロー制御
  SIO_Set_Data.dwHardFlow = SIO_HDFLOW_OFF  'ハードウェアフロー制御
  SIO_Set_Data.dwDuplex = SIO_DUPLEX        '全二重/半二重
  SIO_Set_Data.dwXonCode = &H11             'XONコード
  SIO_Set_Data.dwXoffCode = &H13            'XOFFコード
  hDevice = SioOpen(Rs_Chanel, SIO_Set_Data)
  dwRet = SioReset(hDevice, SIO_RESET_COMM)
  dwRet = SioReset(hDevice, SIO_RESET_RBUFF)
 #Else
  '標準関数を使用する場合の処理
  '標準関数の処理速度はAPI関数と比較すると、かなり遅くなるので注意する
  If (Rs232cPort(Rs_Chanel).PortOpen = True) Then
   'RS232Cﾎﾟｰﾄを閉じる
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
    Tmp = Tmp + "O,"
   Case 2
    '奇数
    Tmp = Tmp + "E,"
   Case Else
    'なし
    Tmp = Tmp + "N,"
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
 '初期化処理結果の確認
 If (dwRet = False) Or (Xer = False) Then
  '異常時
  SP_APISIO_Initilize = False
 Else
  '正常時
  SP_APISIO_Initilize = True
 End If
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers:
 Xer = False
 Resume Next

End Function
Private Function SP_Bcc(STmp As String, Data_Len As Integer) As String
'*************************************************
'機能説明：ＢＣＣの設定処理
'種類　　：関数
'引数　　：STmp　　　：送信データ
'　　　　　Data_Len　：データ長
'戻り値　：無
'*************************************************

'*************************************************
'function illustration：calculation SP converter BCC
'type　　             ：function
'parameter            ：STmp,Data_Len
'return　             ：BCC
'*************************************************

Dim i As Integer
Dim Data_Sum As Integer

 Data_Sum = Asc(Mid$(STmp, 2, 1))
 For i = 3 To Data_Len
  Data_Sum = Data_Sum Xor Asc(Mid$(STmp, i, 1))
 Next i
 SP_Bcc = Trim(Chr$(Data_Sum))

End Function
Private Function Com_SP_IM(OP As SP_Snd_FORMAT) As Integer
'*************************************************
'機能説明：ｺﾏﾝﾄﾞＩＭ
'種類　　：関数
'引数　　：STmp　送信データ
'戻り値　：送信結果　1:正常
'*************************************************

'*************************************************
'function illustration：IM command processing
'type　　             ：function
'parameter            ：OP(SP_Snd_FORMAT)
'return　             ：1:normality,other:abnormality
'*************************************************

Dim i As Integer
Dim STmp As String
Dim RTmp As String

 '送信ﾃﾞｰﾀの設定
 STmp = SP_SndData.A1A2 + SP_SndData.PortCode
 '送信処理
 'i = SP_Snd_Com(STmp, Len(Trim(STmp)) \ 2)
 i = SP_Snd_Com(STmp, Len(Trim(STmp)))
 If (i = 1) Then
  '受信処理
  
  '071205 受信待ち追加
  GetTickCount_SP = GetTickCount
  
  Do
   DoEvents
  Loop Until (GetTickCount - GetTickCount_SP > 100)
  
  RTmp = SP_Rcv_Com()
 Else
  '送信処理 異常時
  Com_SP_IM = -1
  Exit Function
 End If
 '受信ﾃﾞｰﾀの解析
 If (RTmp <> "") Then
  'B1･B2への代入
  SP_RcvData.B1B2 = Mid$(RTmp, 2, 2)
  'ﾏﾙﾁ各室ﾎﾟｰﾄ指定ｺｰﾄﾞ
  SP_RcvData.PortCode = Mid$(RTmp, 4, 1)
  '伝送状態ｺｰﾄﾞ
  SP_RcvData.ComMode = Mid$(RTmp, 5, 1)
  'ｴﾗｰｺｰﾄﾞ
  SP_RcvData.SpErrCode = Mid$(RTmp, 6, 2)
 End If
 '送信処理結果の確認
 If (SP_RcvData.B1B2 = OP.A1A2) Then
  '送信処理 正常時
  Com_SP_IM = 1
 Else
  '送信処理 異常時
  Com_SP_IM = -2
 End If

End Function
Private Function Com_SP_IC(OP As SP_Snd_FORMAT) As Integer
'*************************************************
'機能説明：ｺﾏﾝﾄﾞＩＣ
'種類　　：関数
'引数　　：STmp　送信データ
'戻り値　：送信結果　1:正常
'*************************************************

'*************************************************
'function illustration：IC command processing
'type　　             ：function
'parameter            ：OP(SP_Snd_FORMAT)
'return　             ：1:normality,other:abnormality
'*************************************************
Dim i As Integer
Dim STmp As String
Dim RTmp As String

 '送信ﾃﾞｰﾀの設定
 STmp = SP_SndData.A1A2 + SP_SndData.RoomCode
 '送信処理
 'i = SP_Snd_Com(STmp, Len(Trim(STmp)) \ 2)
 i = SP_Snd_Com(STmp, Len(Trim(STmp)))
 If (i = 1) Then
  '受信処理
  
  '071205 受信待ち追加
  GetTickCount_SP = GetTickCount
  
  Do
   DoEvents
  Loop Until (GetTickCount - GetTickCount_SP > 100)
  
  RTmp = SP_Rcv_Com
 Else
  '送信処理 異常時
  Com_SP_IC = -1
  Exit Function
 End If
 '受信ﾃﾞｰﾀの解析
 If (RTmp <> "") Then
  'B1･B2への代入
  SP_RcvData.B1B2 = Mid$(RTmp, 2, 2)
 End If
 '送信処理結果の確認
 If (SP_RcvData.B1B2 = OP.A1A2) Then
  '送信処理 正常時
  Com_SP_IC = 1
 Else
  '送信処理 異常時
  Com_SP_IC = -2
 End If

End Function
Private Function Com_SP_IU(OP As SP_Snd_FORMAT) As Integer
'*************************************************
'機能説明：ｺﾏﾝﾄﾞＩＵ
'種類　　：関数
'引数　　：STmp　送信データ
'戻り値　：送信結果　1:正常
'*************************************************

'*************************************************
'function illustration：IU command processing
'type　　             ：function
'parameter            ：OP(SP_Snd_FORMAT)
'return　             ：1:normality,other:abnormality
'*************************************************

Dim i As Integer
Dim STmp As String
Dim RTmp As String

 '送信ﾃﾞｰﾀの設定
 STmp = SP_SndData.A1A2 + SP_SndData.UnitCode
 '送信処理
 'i = SP_Snd_Com(STmp, Len(Trim(STmp)) \ 2)
 i = SP_Snd_Com(STmp, Len(Trim(STmp)))
 If (i = 1) Then
  '受信処理
  
  '071205 受信待ち追加
  GetTickCount_SP = GetTickCount
  
  Do
   DoEvents
  Loop Until (GetTickCount - GetTickCount_SP > 100)
  
  RTmp = SP_Rcv_Com
 Else
  '送信処理 異常時
  Com_SP_IU = -1
  Exit Function
 End If
 '受信ﾃﾞｰﾀの解析
 If (RTmp <> "") Then
  'B1･B2への代入
  SP_RcvData.B1B2 = Mid$(RTmp, 2, 2)
 End If
 '送信処理結果の確認
 If (SP_RcvData.B1B2 = OP.A1A2) Then
  '送信処理 正常時
  Com_SP_IU = 1
 Else
  '送信処理 異常時
  Com_SP_IU = -2
 End If

End Function
Private Function Com_SP_IS(OP As SP_Snd_FORMAT) As Integer
'*************************************************
'機能説明：ｺﾏﾝﾄﾞＩＳ
'種類　　：関数
'引数　　：STmp　送信データ
'戻り値　：送信結果　1:正常
'*************************************************

'*************************************************
'function illustration：IS command processing
'type　　             ：function
'parameter            ：OP(SP_Snd_FORMAT)
'return　             ：1:normality,other:abnormality
'*************************************************

Dim i As Integer
Dim STmp As String
Dim RTmp As String

 '送信ﾃﾞｰﾀの設定
 STmp = SP_SndData.A1A2 + SP_SndData.RoomCode
 '送信処理
 'i = SP_Snd_Com(STmp, Len(Trim(STmp)) \ 2)
 i = SP_Snd_Com(STmp, Len(Trim(STmp)))
 If (i = 1) Then
  '受信処理
  
  '071205 受信待ち追加
  GetTickCount_SP = GetTickCount
  
  Do
   DoEvents
  Loop Until (GetTickCount - GetTickCount_SP > 100)
  
  RTmp = SP_Rcv_Com
 Else
  '送信処理 異常時
  Com_SP_IS = -1
  Exit Function
 End If
 '受信ﾃﾞｰﾀの解析
 If (RTmp <> "") Then
  'B1･B2への代入
  SP_RcvData.B1B2 = Mid$(RTmp, 2, 2)
 End If
 '送信処理結果の確認
 If (SP_RcvData.B1B2 = OP.A1A2) Then
  '送信処理 正常時
  Com_SP_IS = 1
 Else
  '送信処理 異常時
  Com_SP_IS = -2
 End If

End Function
Private Function Com_SP_IT(OP As SP_Snd_FORMAT) As Integer
'*************************************************
'機能説明：ｺﾏﾝﾄﾞＩＴ
'種類　　：関数
'引数　　：STmp　送信データ
'戻り値　：送信結果　1:正常
'*************************************************

'*************************************************
'function illustration：IT command processing
'type　　             ：function
'parameter            ：OP(SP_Snd_FORMAT)
'return　             ：1:normality,other:abnormality
'*************************************************

Dim i As Integer
Dim STmp As String
Dim RTmp As String

'送信ﾃﾞｰﾀの設定
STmp = SP_SndData.A1A2 + SP_SndData.RoomCode + SP_SndData.TimRcv1 + SP_SndData.TimRcv2 + OP.TimSnd
'送信処理
'i = SP_Snd_Com(STmp, Len(Trim(STmp)) \ 2)
i = SP_Snd_Com(STmp, Len(Trim(STmp)))
If (i = 1) Then
 '受信処理
  
  '071205 受信待ち追加
  GetTickCount_SP = GetTickCount
  
  Do
   DoEvents
  Loop Until (GetTickCount - GetTickCount_SP > 100)
  
 RTmp = SP_Rcv_Com
Else
 '送信処理 異常時
 Com_SP_IT = -1
 Exit Function
End If
'受信ﾃﾞｰﾀの解析
If (RTmp <> "") Then
 'B1･B2への代入
 SP_RcvData.B1B2 = Mid$(RTmp, 2, 2)
End If
'送信処理結果の確認
If (SP_RcvData.B1B2 = OP.A1A2) Then
 '送信処理 正常時
 Com_SP_IT = 1
Else
 '送信処理 異常時
 Com_SP_IT = -2
End If

End Function
Private Function Com_SP_CR(OP As SP_Snd_FORMAT) As Integer
'*************************************************
'機能説明：ｺﾏﾝﾄﾞＣＲ
'種類　　：関数
'引数　　：OP　送信データ
'戻り値　：送信結果　1:正常
'*************************************************

'*************************************************
'function illustration：CR command processing
'type　　             ：function
'parameter            ：OP(SP_Snd_FORMAT)
'return　             ：1:normality,other:abnormality
'*************************************************

Dim i As Integer
Dim STmp As String
Dim RTmp As String

 '送信ﾃﾞｰﾀの設定
 STmp = SP_SndData.A1A2 + SP_SndData.PortCode + SP_SndData.OPCode
 '送信処理
 'i = SP_Snd_Com(STmp, Len(Trim(STmp)) \ 2)
 i = SP_Snd_Com(STmp, Len(Trim(STmp)))
 If (i = 1) Then
  '受信処理
  
  '071205 受信待ち追加
  GetTickCount_SP = GetTickCount
  
  Do
   DoEvents
  Loop Until (GetTickCount - GetTickCount_SP > 100)
  
  RTmp = SP_Rcv_Com()
 Else
  '送信処理 異常時
  Com_SP_CR = -1
  Exit Function
 End If
 '受信ﾃﾞｰﾀの解析
 If (RTmp <> "") Then
  'B1･B2への代入
  SP_RcvData.B1B2 = Mid$(RTmp, 2, 2)
  'ﾏﾙﾁ各室ﾎﾟｰﾄ指定ｺｰﾄﾞ
  SP_RcvData.PortCode = Mid$(RTmp, 4, 1)
  '変換ｺｰﾄﾞ
  SP_RcvData.FlagAorF = Mid$(RTmp, 5, 1)
  '変換ｺｰﾄﾞ
  SP_RcvData.FlagBorG = Mid$(RTmp, 6, 1)
  '変換ｺｰﾄﾞ
  SP_RcvData.FlagCorH = Mid$(RTmp, 7, 1)
  '変換ｺｰﾄﾞ
  SP_RcvData.FlagDorI = Mid$(RTmp, 8, 1)
  '変換ｺｰﾄﾞ
  SP_RcvData.FlagEorJ = Mid$(RTmp, 9, 1)
  'ｵﾍﾟﾚｰｼｮﾝ
  SP_RcvData.OPCode = Mid$(RTmp, 10, 2)
  'ｵﾍﾟﾗﾝﾄﾞ
  SP_RcvData.OPRand = Mid$(RTmp, 12, 2)
  'ｴﾗｰｺｰﾄﾞ
  SP_RcvData.SpErrCode = Mid$(RTmp, 14, 2)
 End If
 '送信処理結果の確認
 If (SP_RcvData.B1B2 = OP.A1A2) Then
  '送信処理 正常時
  Com_SP_CR = 1
 Else
  '送信処理 異常時
  Com_SP_CR = -2
 End If

End Function
Private Function Com_SP_RR(OP As SP_Snd_FORMAT) As Integer
'*************************************************
'機能説明：ｺﾏﾝﾄﾞＲＲ
'種類　　：関数
'引数　　：OP　送信データ
'戻り値　：送信結果　1:正常
'*************************************************

'*************************************************
'function illustration：RR command processing
'type　　             ：function
'parameter            ：OP(SP_Snd_FORMAT)
'return　             ：1:normality,other:abnormality
'*************************************************

Dim i As Integer
Dim STmp As String
Dim RTmp As String

'送信ﾃﾞｰﾀの設定
STmp = Right$("00" + Trim(OP.A1A2), 2) + Right$("00" + Trim(OP.RoomCode), 2) + Right$("00" + Trim(OP.OPCode), 2) + Right$("00" + Trim(OP.OPRand), 2)
'送信処理
'i = SP_Snd_Com(STmp, Len(Trim(STmp)) \ 2)
i = SP_Snd_Com(STmp, Len(Trim(STmp)))
If (i = 1) Then
 '受信処理
 
  '071205 受信待ち追加
  GetTickCount_SP = GetTickCount
  
  Do
   DoEvents
  Loop Until (GetTickCount - GetTickCount_SP > 100)
  
 RTmp = SP_Rcv_Com
Else
 '送信処理 異常時
 Com_SP_RR = -1
 Exit Function
End If
'受信ﾃﾞｰﾀの解析
If (RTmp <> "") Then
 'B1･B2への代入
 SP_RcvData.B1B2 = Mid$(RTmp, 2, 2)
End If
'送信処理結果の確認
If (SP_RcvData.B1B2 = OP.A1A2) Then
 '送信処理 正常時
 Com_SP_RR = 1
Else
 '送信処理 異常時
 Com_SP_RR = -2
End If

End Function
Private Function Com_SP_SF(OP As SP_Snd_FORMAT) As Integer
'*************************************************
'機能説明：ｺﾏﾝﾄﾞＳＦ
'種類　　：関数
'引数　　：OP　送信データ
'戻り値　：送信結果　1:正常
'*************************************************

'*************************************************
'function illustration：SF command processing
'type　　             ：function
'parameter            ：OP(SP_Snd_FORMAT)
'return　             ：1:normality,other:abnormality
'*************************************************

Dim i As Integer
Dim STmp As String
Dim RTmp As String

 '送信ﾃﾞｰﾀの設定
 STmp = SP_SndData.A1A2 + SP_SndData.RoomCode + SP_SndData.FlagAorF
 STmp = STmp + SP_SndData.FlagBorG + SP_SndData.FlagCorH + SP_SndData.FlagDorI + SP_SndData.FlagEorJ
 '送信処理
 'i = SP_Snd_Com(STmp, Len(Trim(STmp)) \ 2)
 i = SP_Snd_Com(STmp, Len(Trim(STmp)))
 If (i = 1) Then
  '受信処理
  
  '071205 受信待ち追加
  GetTickCount_SP = GetTickCount
  
  Do
   DoEvents
  Loop Until (GetTickCount - GetTickCount_SP > 100)
  
  RTmp = SP_Rcv_Com
 Else
  '送信処理 異常時
  Com_SP_SF = -1
  Exit Function
 End If
 '受信ﾃﾞｰﾀの解析
 If (RTmp <> "") Then
  'B1･B2への代入
  SP_RcvData.B1B2 = Mid$(RTmp, 2, 2)
 End If
 '送信処理結果の確認
 If (SP_RcvData.B1B2 = OP.A1A2) Then
  '送信処理 正常時
  Com_SP_SF = 1
 Else
  '送信処理 異常時
  Com_SP_SF = -2
 End If

End Function
Private Function Com_SP_SO(OP As SP_Snd_FORMAT) As Integer
'*************************************************
'機能説明：ｺﾏﾝﾄﾞＳＯ
'種類　　：関数
'引数　　：OP　送信データ
'戻り値　：送信結果　1:正常
'*************************************************

'*************************************************
'function illustration：SO command processing
'type　　             ：function
'parameter            ：OP(SP_Snd_FORMAT)
'return　             ：1:normality,other:abnormality
'*************************************************

Dim i As Integer
Dim STmp As String
Dim RTmp As String

 '送信ﾃﾞｰﾀの設定
 STmp = SP_SndData.A1A2 + SP_SndData.RoomCode
 STmp = STmp + SP_SndData.OPCode + SP_SndData.OPRand
 '送信処理
 'i = SP_Snd_Com(STmp, Len(Trim(STmp)) \ 2)
 i = SP_Snd_Com(STmp, Len(Trim(STmp)))
 If (i = 1) Then
  '受信処理
  
  '071205 受信待ち追加
  GetTickCount_SP = GetTickCount
  
  Do
   DoEvents
  Loop Until (GetTickCount - GetTickCount_SP > 100)
  
  RTmp = SP_Rcv_Com
 Else
  '送信処理 異常時
  Com_SP_SO = -1
  Exit Function
 End If
 '受信ﾃﾞｰﾀの解析
 If (RTmp <> "") Then
  'B1･B2への代入
  SP_RcvData.B1B2 = Mid$(RTmp, 2, 2)
 End If
 '送信処理結果の確認
 If (SP_RcvData.B1B2 = OP.A1A2) Then
  '送信処理 正常時
  Com_SP_SO = 1
 Else
  '送信処理 異常時
  Com_SP_SO = -2
 End If

End Function
Private Function Com_SP_CF(OP As SP_Snd_FORMAT) As Integer
'*************************************************
'機能説明：ｺﾏﾝﾄﾞＣＦ
'種類　　：関数
'引数　　：OP　送信データ
'戻り値　：送信結果　1:正常
'*************************************************

'*************************************************
'function illustration：CF command processing
'type　　             ：function
'parameter            ：OP(SP_Snd_FORMAT)
'return　             ：1:normality,other:abnormality
'*************************************************

Dim i As Integer
Dim STmp As String
Dim RTmp As String

 '送信ﾃﾞｰﾀの設定
 STmp = SP_SndData.A1A2 + SP_SndData.RoomCode + SP_SndData.FlagAorF
 STmp = STmp + SP_SndData.FlagBorG + SP_SndData.FlagCorH + SP_SndData.FlagDorI + SP_SndData.FlagEorJ
 '送信処理
 'i = SP_Snd_Com(STmp, Len(Trim(STmp)) \ 2)
 i = SP_Snd_Com(STmp, Len(Trim(STmp)))
 If (i = 1) Then
  '受信処理
  
  '071205 受信待ち追加
  GetTickCount_SP = GetTickCount
  
  Do
   DoEvents
  Loop Until (GetTickCount - GetTickCount_SP > 100)
  
  RTmp = SP_Rcv_Com
 Else
  '送信処理 異常時
  Com_SP_CF = -1
  Exit Function
 End If
 '受信ﾃﾞｰﾀの解析
 If (RTmp <> "") Then
  'B1･B2への代入
  SP_RcvData.B1B2 = Mid$(RTmp, 2, 2)
 End If
 '送信処理結果の確認
 If (SP_RcvData.B1B2 = OP.A1A2) Then
  '送信処理 正常時
  Com_SP_CF = 1
 Else
  '送信処理 異常時
  Com_SP_CF = -2
 End If

End Function
Private Function Com_SP_CO(OP As SP_Snd_FORMAT) As Integer
'*************************************************
'機能説明：ｺﾏﾝﾄﾞＩＭ
'種類　　：関数
'引数　　：OP　送信データ
'戻り値　：送信結果　1:正常
'*************************************************

'*************************************************
'function illustration：CO command processing
'type　　             ：function
'parameter            ：OP(SP_Snd_FORMAT)
'return　             ：1:normality,other:abnormality
'*************************************************

Dim i As Integer
Dim STmp As String
Dim RTmp As String

 '送信ﾃﾞｰﾀの設定
 STmp = SP_SndData.A1A2 + SP_SndData.RoomCode
 STmp = STmp + SP_SndData.OPCode + SP_SndData.OPRand
 '送信処理
 'i = SP_Snd_Com(STmp, Len(Trim(STmp)) \ 2)
 i = SP_Snd_Com(STmp, Len(Trim(STmp)))
 If (i = 1) Then
  '受信処理
  
  '071205 受信待ち追加
  GetTickCount_SP = GetTickCount
  
  Do
   DoEvents
  Loop Until (GetTickCount - GetTickCount_SP > 100)
  
  RTmp = SP_Rcv_Com
 Else
  '送信処理 異常時
  Com_SP_CO = -1
  Exit Function
 End If
 '受信ﾃﾞｰﾀの解析
 If (RTmp <> "") Then
  'B1･B2への代入
  SP_RcvData.B1B2 = Mid$(RTmp, 2, 2)
 End If
 '送信処理結果の確認
 If (SP_RcvData.B1B2 = OP.A1A2) Then
  '送信処理 正常時
  Com_SP_CO = 1
 Else
  '送信処理 異常時
  Com_SP_CO = -2
 End If

End Function
Private Function Com_SP_CE(OP As SP_Snd_FORMAT) As Integer
'*************************************************
'機能説明：ｺﾏﾝﾄﾞＣＥ
'種類　　：関数
'引数　　：OP　送信データ
'戻り値　：送信結果　1:正常
'*************************************************

'*************************************************
'function illustration：CE command processing
'type　　             ：function
'parameter            ：OP(SP_Snd_FORMAT)
'return　             ：1:normality,other:abnormality
'*************************************************

Dim i As Integer
Dim STmp As String
Dim RTmp As String

 '送信ﾃﾞｰﾀの設定
 STmp = SP_SndData.A1A2 + SP_SndData.RoomCode + SP_SndData.FlagAorF
 STmp = STmp + SP_SndData.FlagBorG + SP_SndData.FlagCorH + SP_SndData.FlagDorI + SP_SndData.FlagEorJ
 STmp = STmp + SP_SndData.OPCode + SP_SndData.OPRand
 '送信処理
 'i = SP_Snd_Com(STmp, Len(Trim(STmp)) \ 2)
 i = SP_Snd_Com(STmp, Len(Trim(STmp)))
 If (i = 1) Then
  '受信処理
  
  '071205 受信待ち追加
  GetTickCount_SP = GetTickCount
  
  Do
   DoEvents
  Loop Until (GetTickCount - GetTickCount_SP > 100)
  
  RTmp = SP_Rcv_Com()
 Else
  '送信処理 異常時
  Com_SP_CE = -1
  Exit Function
 End If
 '受信ﾃﾞｰﾀの解析
 If (RTmp <> "") Then
  'B1･B2への代入
  SP_RcvData.B1B2 = Mid$(RTmp, 2, 2)
 End If
 '送信処理結果の確認
 If (SP_RcvData.B1B2 = OP.A1A2) Then
  '送信処理 正常時
  Com_SP_CE = 1
 Else
  '送信処理 異常時
  Com_SP_CE = -2
 End If

End Function
Private Function Com_SP_CT(OP As SP_Snd_FORMAT) As Integer
'*************************************************
'機能説明：ｺﾏﾝﾄﾞＣＴ
'種類　　：関数
'引数　　：OP　送信データ
'戻り値　：送信結果　1:正常
'*************************************************

'*************************************************
'function illustration：CT command processing
'type　　             ：function
'parameter            ：OP(SP_Snd_FORMAT)
'return　             ：1:normality,other:abnormality
'*************************************************

Dim i As Integer
Dim STmp As String
Dim RTmp As String
Dim Rcv_Data As SP_RCV_FORMAT

 '送信ﾃﾞｰﾀの設定
 STmp = SP_SndData.A1A2 + SP_SndData.PortCode
 '送信処理
 'i = SP_Snd_Com(STmp, Len(Trim(STmp)) \ 2)
 i = SP_Snd_Com(STmp, Len(Trim(STmp)))
 If (i = 1) Then
  '受信処理
  
  '071205 受信待ち追加
  GetTickCount_SP = GetTickCount
  
  Do
   DoEvents
  Loop Until (GetTickCount - GetTickCount_SP > 100)
  
  RTmp = SP_Rcv_Com
 Else
  '送信処理 異常時
  Com_SP_CT = -1
  Exit Function
 End If
 '受信ﾃﾞｰﾀの解析
 If (RTmp <> "") Then
  'B1･B2への代入
  'SP_RcvData.B1B2 = Mid$(RTmp, 2, 2)
  '変換ｺｰﾄﾞ
  'SP_RcvData.TransCode = Mid$(RTmp, 4, 1)
  ''ｴﾗｰｺｰﾄﾞ
  'SP_RcvData.SpErrCode = Mid$(RTmp, 5, 2)
  '071201
  'B1･B2への代入
  SP_RcvData.B1B2 = Mid$(RTmp, 2, 2)
  'ﾏﾙﾁ各室ﾎﾟｰﾄ指定ｺｰﾄﾞ
  SP_RcvData.PortCode = Mid$(RTmp, 4, 1)
  '変換ｺｰﾄﾞ
  SP_RcvData.TransCode = Mid$(RTmp, 5, 1)
  'ｴﾗｰｺｰﾄﾞ
  SP_RcvData.SpErrCode = Mid$(RTmp, 6, 2)
 End If
 '送信処理結果の確認
 If (SP_RcvData.B1B2 = OP.A1A2) Then
  '送信処理 正常時
  Com_SP_CT = 1
 Else
  '送信処理 異常時
  Com_SP_CT = -2
 End If

End Function
Friend Function SP_Snd_VInit(ByRef VData As SP_Snd_FORMAT) As Boolean
'*************************************************
'機能説明：SPｺﾝﾊﾞｰﾀ通信(送信)用変数の初期化
'種類　　：関数
'引数　　：VData　送信用変数
'戻り値　：初期設定値
'*************************************************

'*************************************************
'function illustration：intializing variable data for SP coverter(sending data)
'type　　             ：function
'parameter            ：Vdata(SP_Snd_FORMAT)
'return　             ：true:normality,false:abnormality
'*************************************************
 
 VData.A1A2 = "  "
 VData.RoomCode = "  "
 VData.PortCode = " "
 VData.OPCode = "  "
 VData.OPRand = "  "
 VData.FlagAorF = " "
 VData.FlagBorG = " "
 VData.FlagCorH = " "
 VData.FlagDorI = " "
 VData.FlagEorJ = " "
 VData.TimRcv1 = " "
 VData.TimRcv2 = " "
 VData.TimSnd = " "
 '戻り値の設定
 SP_Snd_VInit = True

End Function
Friend Function SP_Rcv_VInit(ByRef VData As SP_RCV_FORMAT) As Boolean
'*************************************************
'機能説明：SPｺﾝﾊﾞｰﾀ通信(受信)用変数の初期化
'種類　　：関数
'引数　　：VData　受信用変数
'戻り値　：初期設定値
'*************************************************

'*************************************************
'function illustration：intializing variable data for SP converter(receiving data)
'type　　             ：function
'parameter            ：Vdata(SP_Rcv_FORMAT)
'return　             ：true:normality,false:abnormality
'*************************************************
 
 VData.B1B2 = "  "
 VData.RoomCode = "  "
 VData.PortCode = " "
 VData.OPCode = "  "
 VData.OPRand = "  "
 VData.SpErrCode = "  "
 VData.ErrCode = "  "
 VData.ComMode = " "
 VData.TransCode = " "
 VData.FlagAorF = " "
 VData.FlagBorG = " "
 VData.FlagCorH = " "
 VData.FlagDorI = " "
 VData.FlagEorJ = " "
 '戻り値の設定
 SP_Rcv_VInit = True

End Function
Public Function SP_APISIO_Close() As Long
'*************************************************
'機能説明：RS232Cﾎﾟｰﾄのｸﾛｰｽﾞ処理
'種類　　：関数
'引数　　：無
'戻り値　：True 正常  False 異常
'*************************************************

'*************************************************
'function illustration：closing of SP converter port
'type　　             ：function
'parameter            ：nothing
'return　             ：0:normality,other:abnormality
'*************************************************

Dim Xer As Long

 'エラー処理の設定
 On Error GoTo Ers_SP_APISIO_Close
 '戻り値の初期化
 Xer = 0
 'ｸﾛｰｽﾞ処理
 #If (UseApiSio = True) Then
  If (hDevice > 0) Then
   SP_APISIO_Close = SioClose(hDevice)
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
  Call MsgBox("Don't Close RS232C Port of QA Checker!!", vbCritical, "Message Box - SP_APISIO_Close")
 End If
EXXD:
 '戻り値の設定
 SP_APISIO_Close = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_SP_APISIO_Close:
 Xer = -1
 Resume Next

End Function

Friend Function DividerForSp(ByRef STmp As Variant, ByVal Tmp As String, ByVal CutLen As Integer) As Boolean
'*************************************************
'機能説明：ﾃﾞｰﾀの配列分配
'種類　　：関数
'引数　　：STmp→出力先（配列変数）
'　　　　　Tmp→分配前（String型）
'　　　　　CutLen→分割時の文字数
'戻り値　：無
'*************************************************

'*************************************************
'function illustration：SP data division
'type　　             ：function
'parameter            ：STmp,Tmp,CutLen
'return　             ：true:normality,false:abnormality
'*************************************************

Dim i As Integer
Dim j As Integer
Dim Xer As Boolean

 '戻り値の初期設定
 Xer = True
 'エラー処理の設定
 On Error GoTo Ers
 '変数の初期化
 Erase STmp
 '分配処理
 Tmp = RTrim(Tmp)
 j = Len(Tmp) \ CutLen
 'STmp()の書式は、STmp(0)→OP部 STmp(1)～STmp(42)→ﾌｨｰﾙﾄﾞNo[D0]～[D41]となっているため、それを超えるﾃﾞｰﾀは無視する。
 If (j > 42) Then j = 42
 For i = 0 To j - 1
  'ASCII文字の内、0は無効ﾃﾞｰﾀと判断した
  If (Asc(Mid$(Tmp, CutLen * i + 1, 1)) > 0) Then
   '分配後のﾃﾞｰﾀ内部割付は、[OP部]→Stmp(0),[D0]～[D41]→Stmp(1)～Stmp(42)
   'STmp(i) = CStr(IIf(IsNull(Mid$(Tmp, CutLen * i + 1, CutLen)), Space(CutLen), Mid$(Tmp, CutLen * i + 1, CutLen)))
   STmp(i + 1) = CStr(IIf(IsNull(Mid$(Tmp, CutLen * i + 1, CutLen)), Space(CutLen), Mid$(Tmp, CutLen * i + 1, CutLen)))
  Else
   '無効ﾃﾞｰﾀの場合は、空白にする
   'STmp(i) = Space(CutLen)
   STmp(i + 1) = Space(CutLen)
  End If
 Next i
 '戻り値の設定
 DividerForSp = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers:
 Xer = False
 Resume Next

End Function

'071201
Private Function SP_Rcv_Com() As String
'*************************************************
'機能説明：SPコンバーターの受信処理（メイン）
'種類　　：関数
'引数　　：無
'戻り値　：SPコンバーターからの受信データ
'*************************************************

'*************************************************
'function illustration：recieving data from SP converter (main program)
'type　　             ：function
'parameter            ：nothing
'return　             ：receving data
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

 On Error GoTo Ers_SP_Rcv_Com

 'If (Trim(Ex4_RcvDTmp) <> "") And (EX4_RcvWaitTimer > 0) Then
 ' RTmp = Ex4_RcvDTmp
 'Else
  RTmp = ""
 'End If

 RcvCrCode = False
 
#If (SIO_BINARY_COM = True) Then

  ReDim Checker_Rcv_Data(0 To SPData_Max - 1)
  RtmpVa = Checker_Rcv_Data

 #Else
  RtmpVa = ""
 #End If

Rcv:

   Rs232cPort(hDevice).InputLen = 0
   
   Rcv_D_Len = 0

   Do
    'InputLen=1にした場合は下のコメントをはずす
    'Rcv_D_Len = Rcv_D_Len + Rs232cPort(hDevice).InBufferCount

    'If (Rcv_D_Len <= 0) Then
    ' GoTo LoopJmp
    'End If

    Select Case Rs232cPort(hDevice).InputLen

     Case 0
      RtmpVa = Rs232cPort(hDevice).Input

      #If (SIO_BINARY_COM = True) Then

       For i = LBound(RtmpVa) To UBound(RtmpVa)
        RTmp = RTmp + StrConv(ChrB$(RtmpVa(i)), vbUnicode)
       Next i

      #Else
       RTmp = RTmp + CStr(RtmpVa)
      #End If

      'If (InStr(RTmp, Chr$(&HD)) > 0) Then
      ' RTmp = Left$(RTmp, InStr(RTmp, Chr$(&HD)))
      ' Rcv_D_Len = Len(RTmp)
      ' RcvCrCode = True
      If (InStr(RTmp, Chr$(&H2)) > 0) And (InStr(RTmp, Chr$(&H3)) > 0) Then
       'RTmp = Left$(RTmp, InStr(RTmp, Chr$(&H3)) - 1)
       'RTmp = Mid$(RTmp, 2)
       RTmp = Left$(RTmp, Len(RTmp) - 1)
       Rcv_D_Len = Len(RTmp)
       RcvCrCode = True
      Else
       RcvCrCode = False
      End If

     Case Is > 0
      For i = 1 To Rcv_D_Len Step CInt(Rs232cPort(hDevice).InputLen)
       RtmpVa = Rs232cPort(hDevice).Input

       #If (SIO_BINARY_COM = True) Then

        For j = 1 To Rs232cPort(hDevice).InputLen
         RTmp = RTmp + StrConv(ChrB$(RtmpVa(j)), vbUnicode)
        Next j

        If (RtmpVa = &HD) Then
         RcvCrCode = True
         Exit For
        End If

       #Else

        RTmp = RTmp + CStr(RtmpVa)

        If (RtmpVa = Chr$(&HD)) Then
         RcvCrCode = True
         Exit For
        End If

       #End If

      Next i
     Case Else
    End Select

LoopJmp:
    DoEvents
   Loop Until ((SP_RcvWaitTimer = 0) Or (RcvCrCode = True))

   If (RcvCrCode = False) Then

    If (SP_RcvWaitTimer > 0) Then
     'Ex4_RcvDTmp = RTrim(RTmp)
    Else
     SP_RcvDTmp = Space(SPData_Max)
    End If

    Xer = False
    Rcv_D_Len = 0
    RTmp = ""

   Else

    SP_RcvDTmp = Space(SPData_Max)
    Rcv_D_Len = Len(Trim(RTmp))

   End If

 Rs232cPort(hDevice).InBufferCount = 0

EXXD:
 SP_Rcv_Com = RTmp
 Data_Rcv = RTmp
 'SP_RcvData.Length = Format(Rcv_D_Len, "0")

 SMPLOG_RCV(SMPLOG_COUNTER) = RTmp

 If (Xer = True) Then
  SP_RcvWaitTimer = 0
 Else
 End If

 On Error GoTo 0

 Exit Function

Ers_SP_Rcv_Com:
 Xer = False
 Resume Next

End Function

