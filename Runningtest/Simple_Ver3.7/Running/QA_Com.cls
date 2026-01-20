VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "QA_Com"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit                      'このステートメントを記述した場合、変数は、
                                     'Dim、Private、Public、ReDim、Static などの
                                     '各ステートメントで明示的に宣言する必要があります。
                                     '宣言されていない変数名を使うと、コンパイル時にエラーが発生します。

Const QaData_Max = 100

Public TimerResetReq As Boolean
Public QA_RcvWaitTimer As Long
Public QA_InitialFlg As Boolean
                                    'クラス モジュール内の Public 変数は、クラスの特定インスタンスへの参照を含む
                                    'オブジェクト変数を持っている場合にのみ、外部からアクセスが可能です。
Dim hDevice As Long
Dim Data_Snd As String          '送信データ
Dim Data_Rcv As String          '受信データ
Dim QA_SndData As QA_Snd_FORMAT '送信データ（解析済み）
Dim QA_RcvData As QA_Rcv_FORMAT '受信データ（解析済み）
Dim QA_RcvDTmp As String        '受信データ（受信途中経過）
'備考：ユーザー定義型や固定長の文字列型は、ｸﾗｽﾓｼﾞｭｰﾙのPublicﾒﾝﾊﾞｰのﾃﾞｰﾀ型として宣言することはできません。→Friendﾒﾝﾊﾞｰに変更
Friend Function QA_Com_Main(ByRef Snd_Data As QA_Snd_FORMAT) As QA_Ack_Format
'*************************************************
'機能説明：ＱＡチェッカーの送受信処理（メイン）
'種類　　：関数
'引数　　：Snd_Data→送信ﾃﾞｰﾀ集
'戻り値　：ＱＡチェッカーからの受信ﾃﾞｰﾀ集
'*************************************************

'*************************************************
'function illustration：QA checker communication(main program)
'type　　             ：function
'parameter            ：STmp(QA_Snd_Format)
'return　             ：QA_Ack_Format
'*************************************************

Dim i As Integer
Dim Xer As Boolean
Dim Ret As Boolean
Dim TmpRcvA As QA_Rcv_FORMAT
Dim TmpRcvD As String
Dim TmpSndA As QA_Snd_FORMAT
Dim TmpSndD As String

 '処理結果の初期化
 Xer = True
 'エラー処理の設定
 On Error GoTo Ers_QA_Com_Main
 'ﾃﾞｰﾀがない場合 又は RS232Cの初期化が未完了の場合は、未実行とする
 If (Trim(Snd_Data.CommandMode) = "") Or (QA_InitialFlg = False) Then
  QA_Com_Main.Com_Result = False
  QA_Com_Main.ErrCode = -1
  GoTo EXXD
 End If
 '送信ﾃﾞｰﾀの代入
 QA_SndData = Snd_Data
 '受信ﾃﾞｰﾀの初期化
 Ret = QA_Rcv_VInit(QA_RcvData)
 '受信ﾃﾞｰﾀ(ｻﾌﾞ)の初期化：通信ｺﾏﾝﾄﾞが規定以外の場合は""とするため
 Data_Rcv = ""
 '通信ｺﾏﾝﾄﾞの分岐処理
 Select Case QA_SndData.CommandMode
  Case "SQ"
   i = Com_QA_SQ()
  Case "RQ"
   i = Com_QA_RQ()
  Case "EW"
   i = Com_QA_EW()
  Case "EC"
   i = Com_QA_EC()
  Case "MW"
   i = Com_QA_MW()
  Case "MC"
   i = Com_QA_MC()
  Case "IM"
   i = Com_QA_IM()
  Case "IS"
   i = Com_QA_IS()
  Case "MR"
   i = Com_QA_MR()
  Case "ER"
   i = Com_QA_ER()
  Case "MQ"
   QA_SndData.CommandMode = "MC"
   QA_SndData.Length = "04"
   QA_SndData.TblMode = "00"
   i = Com_QA_MC()
   If (i = 1) Then
    SysTm100(15) = 3
    Do
     DoEvents
    Loop Until (SysTm100(15) = 0)
    QA_SndData = Snd_Data
    QA_SndData.CommandMode = "MW"
    '2007.09.15
    'If CheckMode = 95 Then
        'QA_SndData.Length = "10"
    'End If
    '2007.09.15
    QA_SndData.TblMode = "02"
    i = Com_QA_MW()

'なぜかここにISコマンドが入っていたので外す。
'    If (i = 1) Then
'     SysTm100(15) = 3
'     Do
'      DoEvents
'     Loop Until (SysTm100(15) = 0)
'     TmpRcvA = QA_RcvData
'     TmpRcvD = Data_Rcv
'     TmpSndA = QA_SndData
'     TmpSndD = Data_Snd
'     QA_SndData.CommandMode = "IS"
'     QA_SndData.Length = "04"
'     QA_SndData.RoomCode = Snd_Data.RoomCode
'     i = Com_QA_IS()
'     If (i = 1) Then
'      QA_RcvData = TmpRcvA
'      Data_Rcv = TmpRcvD
'      QA_SndData = TmpSndA
'      Data_Snd = TmpSndD
'     End If
'    End If
   
   End If
 End Select
 '戻り値の設定
 QA_Com_Main.Ana_SndData = QA_SndData
 QA_Com_Main.Data_Snd = Data_Snd
 QA_Com_Main.Ana_RcvData = QA_RcvData
 QA_Com_Main.Data_Rcv = Data_Rcv
 If (i = 1) And (Xer = True) Then
  '正常時
  QA_Com_Main.Com_Result = True
  QA_Com_Main.ErrCode = 0
 Else
  '異常時
  QA_Com_Main.Com_Result = False
  QA_Com_Main.ErrCode = i
 End If
EXXD:
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理リーチン
Ers_QA_Com_Main:
 i = -4
 Xer = False
 Resume Next

End Function
Private Function QA_Com_Snd(ByRef STmp As String, OpcLen As Integer) As Boolean
'*************************************************
'機能説明：ＱＡチェッカーの送信処理
'種類　　：関数
'引数　　：STmp　送信データ(参照渡し)
'　　　　　OpcLen 送信ﾃﾞｰﾀ長(2文字[1Byte]単位)
'戻り値　：送信結果
'*************************************************

'*************************************************
'function illustration：data sending to QA checker(main program)
'type　　             ：function
'parameter            ：STmp,OpcLen
'return　             ：true:normality,false:abnormality
'*************************************************

Dim i As Integer, j As Integer
Dim lpStatus As SIOSTA
Dim Checker_Snd_Data() As Byte
Dim dwRet As Boolean
Dim Xer As Boolean
Dim STmpVa As Variant

 '処理結果ﾌﾗｸﾞの初期化（OKに設定）
 Xer = True
 'エラー処理の設定
 On Error GoTo Ers_QA_Com_Snd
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
 '送信ﾃﾞｰﾀの再設定
 STmp = Left$(STmp, OpcLen * 2)
 'BCCの設定
 QA_SndData.Bcc = QA_BCC(STmp)
 OpcLen = OpcLen + 1
 '送信データの設定
 STmp = STmp + QA_SndData.Bcc + Chr$(13)
 '送信データの保存
 Data_Snd = STmp
 'バイト配列の再設定
 #If (SIO_BINARY_COM = True) Then
  'バイナリ データは可変長バイト (Byte) 配列としてバッファに格納する必要があります。
  ReDim Checker_Snd_Data(0 To OpcLen - 1)
 #End If
 '送信データの確認（データ長による）
 'QA_SndData.Lengthは、[CMD]～[OP]～[D15][D16]で、[CMD]のﾃﾞｰﾀ長は2ﾊﾞｲﾄ(4文字)で計算しているが
 'OpcLenは、[CMD]～[OP]～[D15][D16][BCC]で、[CMD]のﾃﾞｰﾀ長は1ﾊﾞｲﾄ(2文字)で計算しているため、
 'QA_SndData.Length=OpcLenとなる。
 If (CInt(Val(QA_SndData.Length)) = OpcLen) Then
  'ﾃﾞｰﾀ長(ASCII文字数)：+1は、ｷｬﾘｯｼﾞﾘﾀｰﾝのﾃﾞｰﾀ長
  OpcLen = OpcLen * 2 + 1
  '送信処理
  #If (SIO_BINARY_COM = True) And (UseApiSio = True) Then
   'バイナリーデータへ変換
   STmp = StrConv(STmp, vbFromUnicode)
   For i = 1 To OpcLen
    Checker_Snd_Data(i - 1) = AscB(MidB$(STmp, i, 1))
   Next i
   STmp = StrConv(STmp, vbUnicode)
   'RS232Cへの出力処理
   dwRet = SioWrite(hDevice, lpStatus.dwDelimiterCode, OpcLen, 50&, Checker_Snd_Data(0))
  #ElseIf (UseApiSio = True) Then
   'RS232Cへの出力処理  通常データ (SIO_BINARY_COM = 0(False))
   dwRet = SioWrite(hDevice, lpStatus.dwDelimiterCode, OpcLen, 50&, STmp)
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
EXXD:
 '送信結果の確認
 If (Xer = True) Then
  '正常時の設定
  QA_Com_Snd = True
  If (TimerResetReq = True) Then
   '受信ﾀｲﾑｱｳﾄ時間を1000msに設定
   QA_RcvWaitTimer = 10
   TimerResetReq = False
  End If
 Else
  '異常時の設定
  QA_Com_Snd = False
 End If
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_QA_Com_Snd:
 '処理結果=NG
 Xer = False
 Resume Next

End Function
Private Function QA_Com_Rcv() As String
'*************************************************
'機能説明：ＱＡチェッカーの受信処理
'種類　　：関数
'引数　　：無
'戻り値　：ＱＡチェッカーからの受信データ
'*************************************************

'*************************************************
'function illustration：recieving data from QA checker (main program)
'type　　             ：function
'parameter            ：nothing
'return　             ：receiving data
'*************************************************

Dim i As Integer
Dim j As Integer
Dim RTmp As String
Dim Rcv_D_Len As Integer
Dim dwRet As Boolean
Dim Checker_Rcv_Data() As Byte
Dim CheckerRcvData As String * 512
Dim RtmpVa As Variant
Dim RcvCrCode As Boolean
Dim lpStatus As SIOSTA
Dim Xer As Boolean

 On Error GoTo Ers_QA_Com_Rcv

 RcvCrCode = False
 Xer = True

 'If (Trim(QA_RcvDTmp) <> "") Then
 ' RTmp = QA_RcvDTmp
 'Else
  RTmp = ""
 'End If

  RtmpVa = ""

Rcv:

  Rs232cPort(hDevice).InputLen = 0

  Rcv_D_Len = 0

  Do
   'InputLen=1にした場合は下のコメントをはずす
   'Rcv_D_Len = Rcv_D_Len+Rs232cPort(hDevice).InBufferCount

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

      If (InStr(RTmp, Chr$(&HD)) > 0) Then
       RTmp = Left$(RTmp, InStr(RTmp, Chr$(&HD)))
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
   Loop Until ((QA_RcvWaitTimer = 0) Or (RcvCrCode = True))

   If (RcvCrCode = False) Then

    If (QA_RcvWaitTimer > 0) Then
     'QA_RcvDTmp = RTrim(RTmp)
    Else
     QA_RcvDTmp = Space(QaData_Max)
    End If

    Xer = False
    Rcv_D_Len = 0
    RTmp = ""

   Else

    QA_RcvDTmp = Space(QaData_Max)
    Rcv_D_Len = Len(Trim(RTmp))

   End If

   Rs232cPort(hDevice).InBufferCount = 0

EXXD:
 QA_Com_Rcv = RTmp
 Data_Rcv = RTmp
 QA_RcvData.Length = Format(Rcv_D_Len, "0")

 SMPLOG_RCV(SMPLOG_COUNTER) = RTmp

 If (Xer = True) Then
  QA_RcvWaitTimer = 0
 Else
  QA_Com_Rcv = ""
  Data_Rcv = ""
 End If

 On Error GoTo 0

 Exit Function

Ers_QA_Com_Rcv:
 Rcv_D_Len = 0
 Xer = False
 Resume Next

End Function
Friend Function QA_APISIO_Initilize(ByRef Rs_Chanel As Long, ByRef Rs232cPa As Variant) As Boolean
'*************************************************
'機能説明：ＲＳ２３２Ｃの初期化
'種類　　：関数
'引数　　：
'戻り値　：処理結果　1:正常　0:未実行　-1:異常
'*************************************************

'*************************************************
'function illustration：QA checker initialize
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
 'Setting of Chanel For QA Checker
 #If (UseApiSio = True) Then
  'API関数を使用する場合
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
  dwRet = dwRet And SioReset(hDevice, SIO_RESET_RBUFF)
 #Else
  '標準関数を使用する場合の処理
  '標準関数の処理速度はAPI関数と比較すると、かなり遅くなるので注意する。
  'ﾎﾞｰﾚｰﾄ
  Tmp = Format(Rs232cPa(0), "0000") + ","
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
  Tmp = Tmp + Format(Rs232cPa(1), "0") + ","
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
  'ﾎﾟｰﾄ番号
  hDevice = Rs_Chanel
  '実行中にエラーが発生しなければ、正常終了と見なす。
  dwRet = Xer
 #End If
 '初期化処理結果の確認
 If (dwRet = False) Or (Xer = False) Then
  '異常時
  QA_APISIO_Initilize = False
  '初期化完了ﾌﾗｸﾞを未完了に設定
  QA_InitialFlg = False
  '異常表示
  Call MsgBox("Don't Initialize RS232C Port of QA Checker!!", vbCritical, "Message Box - QA_APISIO_Initilize")
 Else
  '正常時
  QA_APISIO_Initilize = True
  '初期化完了ﾌﾗｸﾞを完了に設定
  QA_InitialFlg = True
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
Private Function QA_BCC(ByVal STmp As String) As String
'*************************************************
'機能説明：ＢＣＣの計算処理
'種類　　：関数
'引数　　：STmp　 送信データ
'戻り値　：ＢＣＣ値
'*************************************************

'*************************************************
'function illustration：calculation QA checker BCC
'type　　             ：function
'parameter            ：STmp
'return　             ：BCC
'*************************************************

Dim i As Integer, j As Integer
Dim Sum As Integer

 'ﾃﾞｰﾀ長
 j = Len(Trim(STmp))
 'ユニコード→システムコード(ANSI)へ変換
 Sum = 0
 For i = 1 To j
  Sum = Sum Xor AscB(Mid$(STmp, i, 1))
 Next i
 'BCCの設定
 Sum = Sum Mod 256
 QA_BCC = Right$("00" + Trim(Hex$(Sum)), 2)

End Function
Private Function QA_SUM(ByVal STmp As String) As String
'*************************************************
'機能説明：チェックサムの計算処理
'種類　　：関数
'引数　　：STmp　 送信データ
'戻り値　：ＳＵＭ値
'*************************************************

'*************************************************
'function illustration：calculation QA checker SUM
'type　　             ：function
'parameter            ：STmp
'return　             ：SUM
'*************************************************

Dim i As Integer, j As Integer
Dim Sum As Integer

 'ﾃﾞｰﾀ長の設定
 j = Len(Trim(STmp))
 'SUM値の計算
 Sum = 0
 For i = 7 To j Step 2
  Sum = Sum + Val("&H" + Mid$(STmp, i, 2))
 Next i
 Sum = Sum Mod 256
 '戻り値の設定
 QA_SUM = Right("00" + Trim(Hex$(Sum)), 2)

End Function
Private Function Com_QA_SQ() As Integer
'*************************************************
'機能説明：ｺﾏﾝﾄﾞＳＱ
'種類　　：関数
'引数　　：無
'戻り値　：処理結果　1:正常
'*************************************************

'*************************************************
'function illustration：SQ command processing
'type　　             ：function
'parameter            ：nothing
'return　             ：1:normality,other:abnormality
'*************************************************

Dim i As Integer
Dim STmp As String
Dim RTmp As String
Dim Xer As Integer
Dim Ret As Boolean
Dim Tmp As String

 'エラー処理の設定
 On Error GoTo Ers
 '戻り値の初期設定
 Xer = 0
 '受信待ちの場合は、送信せずに受信処理へ移行する
 If (QA_RcvWaitTimer > 0) Then
  Ret = True
  GoTo Rcv
 End If
 '送信ﾃﾞｰﾀの設定
 '伝送ﾌｫｰﾏｯﾄ:[OPC]+[Header]+[Flag]+[D0～D15]+[SUM]
 STmp = Right$("00" + Trim(QA_SndData.OPCode), 2)
 STmp = STmp + Right$("00" + Trim(QA_SndData.Headre), 2) + Right$("00" + Trim(QA_SndData.Flag), 2)
 Ret = QA_Com.JointForQa(QA_SndData.D, Tmp)
 STmp = STmp + Trim(Tmp)
 'サムチェックの算出
 QA_SndData.Sum = QA_SUM(STmp)
 STmp = STmp + QA_SndData.Sum
 'CMD～RoomCodeを追加する
 STmp = Right$("00" + Trim(QA_SndData.RoomCode), 2) + STmp
 STmp = Right$("00" + Trim(Hex$(Val(QA_SndData.Length))), 2) + STmp
 STmp = Right$("00" + Trim(QA_SndData.CommandMode), 2) + STmp
 '送信処理：Len(STmp) \ 2は、文字数からバイト数へ変換
 Ret = QA_Com_Snd(STmp, Len(STmp) \ 2)
Rcv:
 If (Ret = True) Then

  '受信処理
  #If (UseApiSio = True) Then
   RTmp = QA_Com_Rcv_API()
  #Else
   RTmp = QA_Com_Rcv()
  #End If

 Else
  '送信処理 異常時
  Xer = -1
  GoTo EXXD
 End If
 '受信ﾃﾞｰﾀの解析
 If (RTmp <> "") Then
  'ｺﾏﾝﾄﾞ(QA伝送ﾁｪｯｶｰ用)
  QA_RcvData.CommandMode = Mid$(RTmp, 1, 2)
  'ﾃﾞｰﾀ長
  QA_RcvData.Length = Mid$(RTmp, 3, 2)
  '処理結果
  QA_RcvData.ComResult = Mid$(RTmp, 5, 2)
  If (QA_RcvData.ComResult <> "00") Then
   Xer = -3
  End If
  'BCC
  QA_RcvData.Bcc = Right$(7, 2)
 Else
  'コマンド送信処理 異常時
  Xer = -2
  GoTo EXXD
 End If
 '送信処理結果の確認
 If (QA_RcvData.CommandMode = QA_SndData.CommandMode) And (Xer = 0) Then
  '送信処理 正常時
  Xer = 1
 Else
  '送信処理 異常時
  Xer = -2
 End If

EXXD:
 '戻り値の設定
 Com_QA_SQ = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers:
 Xer = -4
 GoTo EXXD

End Function
Private Function Com_QA_RQ() As String
'*************************************************
'機能説明：ｺﾏﾝﾄﾞＲＱ
'種類　　：関数
'引数　　：
'戻り値　：
'*************************************************

'*************************************************
'function illustration：RQ command processing
'type　　             ：function
'parameter            ：nothing
'return　             ：1:normality,other:abnormality
'*************************************************

Dim i As Integer
Dim STmp As String
Dim RTmp As String
Dim Xer As Integer
Dim Ret As Boolean

 'エラー処理の設定
 On Error GoTo Ers
 '戻り値の初期設定
 Xer = 0
 '受信待ちの場合は、送信せずに受信処理へ移行する
 If (QA_RcvWaitTimer > 0) Then
  Ret = True
  GoTo Rcv
 End If
 '送信ﾃﾞｰﾀの設定
 STmp = QA_SndData.CommandMode + Right$("00" + Trim(QA_SndData.Length), 2)
 STmp = STmp + Right$("00" + Trim(QA_SndData.OPCode), 2) + Right$("00" + Trim(QA_SndData.RoomCode), 2)
 '送信処理の実行：Len(STmp) \ 2は、文字数からバイト数へ変換
 Ret = QA_Com_Snd(STmp, Len(STmp) \ 2)
Rcv:
 If (Ret = True) Then

  '受信処理
  #If (UseApiSio = True) Then
   RTmp = QA_Com_Rcv_API()
  #Else
   RTmp = QA_Com_Rcv()
  #End If

 Else
  '送信処理 異常時
  Xer = -1
  GoTo EXXD
 End If
 '受信ﾃﾞｰﾀの解析
 If (RTmp <> "") Then
  'ｺﾏﾝﾄﾞ(QA伝送ﾁｪｯｶｰ用)
  QA_RcvData.CommandMode = Mid$(RTmp, 1, 2)
  'ﾃﾞｰﾀ長
  QA_RcvData.Length = Format(Val("&H0" + Mid$(RTmp, 3, 2)), "00")
  'ｵﾍﾟﾚｰｼｮﾝｺｰﾄﾞ
  QA_RcvData.OPCode = Mid$(RTmp, 5, 2)
  'ﾙｰﾑｺｰﾄﾞ
  QA_RcvData.RoomCode = Mid$(RTmp, 7, 2)
  'ﾍｯﾀﾞｰ
  QA_RcvData.Headre = Mid$(RTmp, 11, 2)
  'ﾌﾗｸﾞ
  QA_RcvData.Flag = Mid$(RTmp, 13, 2)
  'ﾌｨｰﾙﾄﾞﾃﾞｰﾀ：要素分解
  Ret = QA_Com.DividerForQa(QA_RcvData.D(), Mid$(RTmp, 15, 32), 2)
  'SUM
  QA_RcvData.Sum = Mid$(RTmp, 47, 2)
  'BCC
  QA_RcvData.Bcc = Mid$(RTmp, 49, 2)
 Else
  'コマンド送信処理 異常時
  Xer = -2
  GoTo EXXD
 End If
 '送信処理結果の確認
 If (QA_RcvData.CommandMode = QA_SndData.CommandMode) And (Xer = 0) Then
  'コマンド送信処理 正常時
  Xer = 1
 Else
  'コマンド送信処理 異常時
  Xer = -3
 End If

EXXD:
 '戻り値の設定
 Com_QA_RQ = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers:
 Xer = -4
 GoTo EXXD

End Function
Private Function Com_QA_IS() As Integer
'*************************************************
'機能説明：ｺﾏﾝﾄﾞＩＳ
'種類　　：関数
'引数　　：
'戻り値　：
'*************************************************

'*************************************************
'function illustration：IS command processing
'type　　             ：function
'parameter            ：nothing
'return　             ：1:normality,other:abnormality
'*************************************************

Dim i As Integer
Dim STmp As String
Dim RTmp As String
Dim Xer As Integer
Dim Ret As Boolean

 'エラー処理の設定
 On Error GoTo 0
 '戻り値の初期設定
 Xer = 0
 '受信待ちの場合は、送信せずに受信処理へ移行する
 If (QA_RcvWaitTimer > 0) Then
  Ret = True
  GoTo Rcv
 End If
 '送信ﾃﾞｰﾀの設定
 STmp = QA_SndData.CommandMode + Right$("00" + Trim(QA_SndData.Length), 2)
 STmp = STmp + Right$("00" + Trim(QA_SndData.RoomCode), 2)
 '送信処理の実行：Len(STmp) \ 2は、文字数からバイト数へ変換
 Ret = QA_Com_Snd(STmp, Len(STmp) \ 2)
Rcv:
 If (Ret = True) Then

  '受信処理
  #If (UseApiSio = True) Then
   RTmp = QA_Com_Rcv_API()
  #Else
   RTmp = QA_Com_Rcv()
  #End If

 Else
  '送信処理 異常時
  Xer = -1
  GoTo EXXD
 End If
 '受信ﾃﾞｰﾀの解析
 If (RTmp <> "") Then
  'ｺﾏﾝﾄﾞ(QA伝送ﾁｪｯｶｰ用)
  QA_RcvData.CommandMode = Mid$(RTmp, 1, 2)
  'ﾃﾞｰﾀ長
  QA_RcvData.Length = Mid$(RTmp, 3, 2)
  '処理結果
  QA_RcvData.ComResult = Mid$(RTmp, 5, 2)
  If (QA_RcvData.ComResult <> "00") Then
   Xer = -3
  End If
  'BCC
  QA_RcvData.Bcc = Right$(RTmp, 2)
 Else
  'コマンド送信処理 異常時
  Xer = -2
  GoTo EXXD
 End If
 '送信処理結果の確認
 If (QA_RcvData.CommandMode = QA_SndData.CommandMode) And (Xer = 0) Then
  '送信処理 正常時
  Xer = 1
 ElseIf (Xer = 0) Then
  'コマンド送信処理 異常時
  Xer = -3
 End If

EXXD:
 '戻り値の設定
 Com_QA_IS = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers:
 Xer = -4
 GoTo EXXD

End Function
Private Function Com_QA_IM() As Integer
'*************************************************
'機能説明：ｺﾏﾝﾄﾞＩＭ
'種類　　：関数
'引数　　：
'戻り値　：
'*************************************************

'*************************************************
'function illustration：IM command processing
'type　　             ：function
'parameter            ：nothing
'return　             ：1:normality,other:abnormality
'*************************************************

Dim i As Integer
Dim j As Integer
Dim STmp As String
Dim RTmp As String
Dim Xer As Integer
Dim Ret As Boolean

 '戻り値の初期化
 Xer = 0
 'エラー処理の設定
 On Error GoTo Ers
 '受信待ちの場合は、送信せずに受信処理へ移行する
 If (QA_RcvWaitTimer > 0) Then
  Ret = True
  GoTo Rcv
 End If
 '送信ﾃﾞｰﾀの設定
 STmp = QA_SndData.CommandMode + Right$("00" + Trim(QA_SndData.Length), 2)
 For j = 0 To 5
  STmp = STmp + Left$(Trim(QA_SndData.D(j)) + String(2, "0"), 2)
 Next j
 '送信処理の実行：Len(STmp) \ 2は、文字数からバイト数へ変換
 Ret = QA_Com_Snd(STmp, Len(STmp) \ 2)
Rcv:
 If (Ret = True) Then

  '受信処理
  #If (UseApiSio = True) Then
   RTmp = QA_Com_Rcv_API()
  #Else
   RTmp = QA_Com_Rcv()
  #End If

 Else
  '送信処理 異常時
  Xer = -1
  GoTo EXXD
 End If
 '受信ﾃﾞｰﾀの解析
 If (RTmp <> "") Then
  'ｺﾏﾝﾄﾞ(QA伝送ﾁｪｯｶｰ用)
  QA_RcvData.CommandMode = Mid$(RTmp, 1, 2)
  'ﾃﾞｰﾀ長
  QA_RcvData.Length = Mid$(RTmp, 3, 2)
  '処理結果
  QA_RcvData.ComResult = Mid$(RTmp, 5, 2)
  If (QA_RcvData.ComResult <> "00") Then
   Xer = -3
  End If
  'BCC
  QA_RcvData.Bcc = Mid$(RTmp, 7, 2)
 Else
  'コマンド送信処理 異常時
  Xer = -2
  GoTo EXXD
 End If
 '送信処理結果の確認
 If (QA_RcvData.CommandMode = QA_SndData.CommandMode) And (Xer = 0) Then
  '送信処理 正常時
  Xer = 1
 ElseIf (Xer = 0) Then
  'コマンド送信処理 異常時
  Xer = -3
 End If

EXXD:
 '戻り値の設定
 Com_QA_IM = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers:
 Xer = -4
 GoTo EXXD

End Function
Private Function Com_QA_EW() As Integer
'*************************************************
'機能説明：ｺﾏﾝﾄﾞＥＷ
'種類　　：関数
'引数　　：
'戻り値　：
'*************************************************

'*************************************************
'function illustration：EW command processing
'type　　             ：function
'parameter            ：nothing
'return　             ：1:normality,other:abnormality
'*************************************************

Dim i As Integer
Dim STmp As String
Dim RTmp As String
Dim Xer As Integer
Dim Ret As Boolean
Dim Tmp As String

 'エラー処理の設定
 On Error GoTo Ers
 '戻り値の初期設定
 Xer = 0
 '受信待ちの場合は、送信せずに受信処理へ移行する
 If (QA_RcvWaitTimer > 0) Then
  Ret = True
  GoTo Rcv
 End If
 '伝送ﾌｫｰﾏｯﾄ:[OPC]+[Header]+[Flag]+[D0～D15]+[SUM]
 STmp = Right$("00" + Trim(QA_SndData.OPCode), 2)
 STmp = STmp + Right$("00" + Trim(QA_SndData.Headre), 2) + Right$("00" + Trim(QA_SndData.Flag), 2)
 Ret = QA_Com.JointForQa(QA_SndData.D, Tmp)
 STmp = STmp + Trim(Tmp)
 'サムチェックの算出
 QA_SndData.Sum = QA_SUM(STmp)
 STmp = STmp + QA_SndData.Sum
 'CMD～RoomCodeを追加する
 STmp = Right$("00" + Trim(QA_SndData.TblMode), 2) + STmp
 STmp = QA_SndData.CommandMode + Right$("00" + Trim(Hex$(Val(QA_SndData.Length))), 2) + STmp
 '送信処理の実行：Len(STmp) \ 2は、文字数からバイト数へ変換
 Ret = QA_Com_Snd(STmp, Len(STmp) \ 2)
Rcv:
 If (Ret = True) Then

  '受信処理
  #If (UseApiSio = True) Then
   RTmp = QA_Com_Rcv_API()
  #Else
   RTmp = QA_Com_Rcv()
  #End If

 Else
  '送信処理 異常時
  Xer = -1
  GoTo EXXD
 End If
 '受信ﾃﾞｰﾀの解析
 If (RTmp <> "") Then
  'ｺﾏﾝﾄﾞ(QA伝送ﾁｪｯｶｰ用)
  QA_RcvData.CommandMode = Mid$(RTmp, 1, 2)
  'ﾃﾞｰﾀ長
  QA_RcvData.Length = Mid$(RTmp, 3, 2)
  '処理結果
  QA_RcvData.ComResult = Mid$(RTmp, 5, 2)
  If (QA_RcvData.ComResult <> "00") Then
   Xer = -3
  End If
  'BCC
  QA_RcvData.Bcc = Right$(RTmp, 2)
 Else
  'コマンド送信処理 異常時
  Xer = -2
  GoTo EXXD
 End If
 '送信処理結果の確認
 If (QA_RcvData.CommandMode = QA_SndData.CommandMode) And (Xer = 0) Then
  '送信処理 正常時
  Xer = 1
 ElseIf (Xer = 0) Then
  '送信処理 異常時
  Xer = -3
 End If

EXXD:
 '戻り値の設定
 Com_QA_EW = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers:
 'コマンド送信処理 異常時
 Com_QA_EW = -4
 GoTo EXXD

End Function
Private Function Com_QA_ER() As Integer
'*************************************************
'機能説明：ｺﾏﾝﾄﾞＥＲ
'種類　　：関数
'引数　　：
'戻り値　：
'*************************************************

'*************************************************
'function illustration：ER command processing
'type　　             ：function
'parameter            ：nothing
'return　             ：1:normality,other:abnormality
'*************************************************

Dim i As Integer
Dim STmp As String
Dim RTmp As String
Dim Xer As Integer
Dim Ret As Boolean

 'エラー処理の設定
 On Error GoTo Ers
 '戻り値の初期設定
 Xer = 0
 '受信待ちの場合は、送信せずに受信処理へ移行する
 If (QA_RcvWaitTimer > 0) Then
  Ret = True
  GoTo Rcv
 End If
 'ﾃﾞｰﾀﾌｫｰﾏｯﾄ：[CMD][Length][TblNo][LineNo]
 STmp = QA_SndData.CommandMode + Right$("00" + Trim(Hex$(Val("&H" + QA_SndData.Length))), 2)
 STmp = STmp + Right$("00" + Trim(QA_SndData.TblMode), 2) + Right$("00" + Trim(QA_SndData.Flag), 2)
 '送信処理
 Ret = QA_Com_Snd(STmp, Len(STmp))
Rcv:
 If (Ret = True) Then

  '受信処理
  #If (UseApiSio = True) Then
   RTmp = QA_Com_Rcv_API()
  #Else
   RTmp = QA_Com_Rcv()
  #End If

 Else
  '送信処理 異常時
  Xer = -1
  GoTo EXXD
 End If
 '受信ﾃﾞｰﾀの解析
 If (RTmp <> "") Then
  'ｺﾏﾝﾄﾞ(QA伝送ﾁｪｯｶｰ用)
  QA_RcvData.CommandMode = Mid$(RTmp, 1, 2)
  'ﾃﾞｰﾀ長
  QA_RcvData.Length = Format(Val("&H" + Mid$(RTmp, 3, 2)), "00")
  'ｵﾍﾟﾚｰｼｮﾝｺｰﾄﾞ
  QA_RcvData.OPCode = Mid$(RTmp, 5, 2)
  'ﾍｯﾀﾞｰ
  QA_RcvData.Headre = Mid$(RTmp, 7, 2)
  'ﾌﾗｸﾞ
  QA_RcvData.Flag = Mid$(RTmp, 9, 2)
  'ﾌｨｰﾙﾄﾞﾃﾞｰﾀ：要素分解
  Ret = QA_Com.DividerForQa(QA_RcvData.D(), Mid$(RTmp, 11, 32), 2)
  'SUM
  QA_RcvData.Sum = Mid$(RTmp, 43, 2)
  'BCC
  QA_RcvData.Bcc = Mid$(RTmp, 45, 2)
 Else
  'コマンド送信処理 異常時
  Xer = -2
  GoTo EXXD
 End If
 '送信処理結果の確認
 If (QA_RcvData.CommandMode = QA_SndData.CommandMode) And (Xer = 0) Then
  '送信処理 正常時
  Com_QA_ER = 1
 ElseIf (Xer = 0) Then
  'コマンド送信処理 異常時
  Xer = -3
 End If

EXXD:
 '戻り値の設定
 Com_QA_ER = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers:
 'コマンド送信処理 異常時
 Com_QA_ER = -4
 GoTo EXXD

End Function
Private Function Com_QA_EC() As Integer
'*************************************************
'機能説明：ｺﾏﾝﾄﾞＥＣ
'種類　　：関数
'引数　　：
'戻り値　：
'*************************************************

'*************************************************
'function illustration：EC command processing
'type　　             ：function
'parameter            ：nothing
'return　             ：1:normality,other:abnormality
'*************************************************

Dim i As Integer
Dim STmp As String
Dim RTmp As String
Dim Xer As Integer
Dim Ret As Boolean

 'エラー処理の設定
 On Error GoTo Ers
 '戻り値の初期設定
 Xer = 0
 '受信待ちの場合は、送信せずに受信処理へ移行する
 If (QA_RcvWaitTimer > 0) Then
  Ret = True
  GoTo Rcv
 End If
 '送信ﾃﾞｰﾀの設定
 STmp = QA_SndData.CommandMode + Right$("00" + Trim(QA_SndData.Length), 2)
 STmp = STmp + Right$("00" + Trim(QA_SndData.TblMode), 2)
 '送信処理の実行：Len(STmp) \ 2は、文字数からバイト数へ変換
 Ret = QA_Com_Snd(STmp, Len(STmp) \ 2)
Rcv:
 If (Ret = True) Then

  '受信処理
  #If (UseApiSio = True) Then
   RTmp = QA_Com_Rcv_API()
  #Else
   RTmp = QA_Com_Rcv()
  #End If

 Else
  '送信処理 異常時
  Xer = -1
  Exit Function
 End If
 '受信ﾃﾞｰﾀの解析
 If (RTmp <> "") Then
  'ｺﾏﾝﾄﾞ(QA伝送ﾁｪｯｶｰ用)
  QA_RcvData.CommandMode = Mid$(RTmp, 1, 2)
  'ﾃﾞｰﾀ長
  QA_RcvData.Length = Mid$(RTmp, 3, 2)
  '処理結果
  QA_RcvData.ComResult = Mid$(RTmp, 5, 2)
  If (QA_RcvData.ComResult <> "00") Then
   Xer = -3
  End If
  'BCC
  QA_RcvData.Bcc = Mid$(RTmp, 7, 2)
 Else
  'コマンド送信処理 異常時
  Xer = -2
  GoTo EXXD
 End If
 '送信処理結果の確認
 If ((QA_RcvData.CommandMode = "IM") Or (QA_RcvData.CommandMode = QA_SndData.CommandMode)) And (Xer = 0) Then
  '送信処理 正常時
  Xer = 1
 ElseIf (Xer = 0) Then
  'コマンド送信処理 異常時
  Xer = -3
 End If

EXXD:
 '戻り値の設定
 Com_QA_EC = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers:
 'コマンド送信処理 異常時
 Xer = -4
 GoTo EXXD

End Function
Private Function Com_QA_MW() As Integer
'*************************************************
'機能説明：ｺﾏﾝﾄﾞＭＷ
'種類　　：関数
'引数　　：
'戻り値　：
'*************************************************

'*************************************************
'function illustration：MW command processing
'type　　             ：function
'parameter            ：nothing
'return　             ：1:normality,other:abnormality
'*************************************************

Dim i As Integer
Dim STmp As String
Dim RTmp As String
Dim Xer As Integer
Dim Ret As Boolean
Dim Tmp As String

 'エラー処理の設定
 On Error GoTo Ers
 '戻り値の初期設定
 Xer = 0
 '受信待ちの場合は、送信せずに受信処理へ移行する
 If (QA_RcvWaitTimer > 0) Then
  Ret = True
  GoTo Rcv
 End If
 '伝送ﾌｫｰﾏｯﾄ:[OPC]+[Header]+[Flag]+[D0～D15]+[SUM]
 STmp = Right$("00" + Trim(QA_SndData.OPCode), 2)
 STmp = STmp + Right$("00" + Trim(QA_SndData.Headre), 2) + Right$("00" + Trim(QA_SndData.Flag), 2)
 Ret = QA_Com.JointForQa(QA_SndData.D, Tmp)
 STmp = STmp + Trim(Tmp)
 'サムチェックの算出
 QA_SndData.Sum = QA_SUM(STmp)
 STmp = STmp + QA_SndData.Sum
 'CMD～RoomCodeを追加する
 STmp = Right$("00" + Trim(QA_SndData.TblMode), 2) + STmp
 STmp = Right$("00" + Trim(Hex$(Val(QA_SndData.Length))), 2) + STmp
 STmp = QA_SndData.CommandMode + STmp
 '送信処理の実行：Len(STmp) \ 2は、文字数からバイト数へ変換
 Ret = QA_Com_Snd(STmp, Len(STmp) \ 2)
Rcv:
 If (Ret = True) Then

  '受信処理
  #If (UseApiSio = True) Then
   RTmp = QA_Com_Rcv_API()
  #Else
   RTmp = QA_Com_Rcv()
  #End If

 Else
  '送信処理 異常時
  Xer = -1
  GoTo EXXD
 End If
 '受信ﾃﾞｰﾀの解析
 If (RTmp <> "") Then
  'ｺﾏﾝﾄﾞ(QA伝送ﾁｪｯｶｰ用)
  QA_RcvData.CommandMode = Mid$(RTmp, 1, 2)
  'ﾃﾞｰﾀ長
  QA_RcvData.Length = Mid$(RTmp, 3, 2)
  '処理結果
  QA_RcvData.ComResult = Mid$(RTmp, 5, 2)
  If (QA_RcvData.ComResult <> "00") Then
   Xer = -3
  End If
  'BCC
  QA_RcvData.Bcc = Right$(RTmp, 2)
 Else
  'コマンド送信処理 異常時
  Xer = -2
  GoTo EXXD
 End If
 '送信処理結果の確認
 If (QA_RcvData.CommandMode = QA_SndData.CommandMode) And (Xer = 0) Then
  '送信処理 正常時
  Xer = 1
 ElseIf (Xer = 0) Then
  'コマンド送信処理 異常時
  Xer = -3
 End If

EXXD:
 '戻り値の設定
 Com_QA_MW = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers:
 'コマンド送信処理 異常時
 Com_QA_MW = -4
 GoTo EXXD

End Function
Private Function Com_QA_MR() As Integer
'*************************************************
'機能説明：ｺﾏﾝﾄﾞＭＲ
'種類　　：関数
'引数　　：
'戻り値　：
'*************************************************

'*************************************************
'function illustration：MR command processing
'type　　             ：function
'parameter            ：nothing
'return　             ：1:normality,other:abnormality
'*************************************************

Dim i As Integer
Dim STmp As String
Dim RTmp As String
Dim Xer As Integer
Dim Ret As Boolean

 'エラー処理の設定
 On Error GoTo Ers
 '戻り値の初期設定
 Xer = 0
 '受信待ちの場合は、送信せずに受信処理へ移行する
 If (QA_RcvWaitTimer > 0) Then
  Ret = True
  GoTo Rcv
 End If
 'ﾃﾞｰﾀﾌｫｰﾏｯﾄ：[CMD][Length][TblNo][LineNo]
 STmp = QA_SndData.CommandMode + Right$("00" + Trim(Hex$(Val("&H" + QA_SndData.Length))), 2)
 STmp = STmp + Right$("00" + Trim(QA_SndData.TblMode), 2) + Right$("00" + Trim(QA_SndData.Flag), 2)
 '送信処理の実行：Len(STmp) \ 2は、文字数からバイト数へ変換
 Ret = QA_Com_Snd(STmp, Len(STmp) \ 2)
Rcv:
 If (Ret = True) Then

  '受信処理
  #If (UseApiSio = True) Then
   RTmp = QA_Com_Rcv_API()
  #Else
   RTmp = QA_Com_Rcv()
  #End If

 Else
  '送信処理 異常時
  Xer = -1
  GoTo EXXD
 End If
 '受信ﾃﾞｰﾀの解析
 If (RTmp <> "") Then
  'ｺﾏﾝﾄﾞ(QA伝送ﾁｪｯｶｰ用)
  QA_RcvData.CommandMode = Mid$(RTmp, 1, 2)
  'ﾃﾞｰﾀ長
  QA_RcvData.Length = Format(Val("&H" + Mid$(RTmp, 3, 2)), "00")
  'ｵﾍﾟﾚｰｼｮﾝｺｰﾄﾞ
  QA_RcvData.OPCode = Mid$(RTmp, 5, 2)
  'ﾍｯﾀﾞｰ
  QA_RcvData.Headre = Mid$(RTmp, 7, 2)
  'ﾌﾗｸﾞ
  QA_RcvData.Flag = Mid$(RTmp, 9, 2)
  'ﾌｨｰﾙﾄﾞﾃﾞｰﾀ：要素分解
  Ret = QA_Com.DividerForQa(QA_RcvData.D(), Mid$(RTmp, 11, 32), 2)
  'SUM
  QA_RcvData.Sum = Mid$(RTmp, 43, 2)
  'BCC
  QA_RcvData.Bcc = Mid$(RTmp, 45, 2)
 Else
  'コマンド送信処理 異常時
  Xer = -2
  GoTo EXXD
 End If
 '送信処理結果の確認
 If (QA_RcvData.CommandMode = QA_SndData.CommandMode) Then
  '送信処理 正常時
  Xer = 1
 Else
  'コマンド送信処理 異常時
  Xer = -3
 End If

EXXD:
 '戻り値の設定
 Com_QA_MR = Xer
 'エラー処理の解除
 On Error GoTo 0
 Exit Function

Ers:
 'コマンド送信処理 異常時
 Com_QA_MR = -4
 GoTo EXXD

End Function
Private Function Com_QA_MC() As Integer
'*************************************************
'機能説明：ｺﾏﾝﾄﾞＭＣ
'種類　　：関数
'引数　　：
'戻り値　：
'*************************************************

'*************************************************
'function illustration：MC command processing
'type　　             ：function
'parameter            ：nothing
'return　             ：1:normality,other:abnormality
'*************************************************

Dim i As Integer
Dim STmp As String
Dim RTmp As String
Dim Xer As Integer
Dim Ret As Boolean

 'エラー処理の設定
 On Error GoTo Ers
 '戻り値の初期設定
 Xer = 0
 '受信待ちの場合は、送信せずに受信処理へ移行する
 If (QA_RcvWaitTimer > 0) Then
  Ret = True
  GoTo Rcv
 End If
 '送信ﾃﾞｰﾀの設定
 STmp = QA_SndData.CommandMode + Right$("00" + Trim(QA_SndData.Length), 2)
 STmp = STmp + Right$("00" + Trim(QA_SndData.TblMode), 2)
 '送信処理の実行：Len(STmp) \ 2は、文字数からバイト数へ変換
 Ret = QA_Com_Snd(STmp, Len(STmp) \ 2)
Rcv:
 If (Ret = True) Then

  '受信処理
  #If (UseApiSio = True) Then
   RTmp = QA_Com_Rcv_API()
  #Else
   RTmp = QA_Com_Rcv()
  #End If

 Else
  '送信処理 異常時
  Xer = -1
  GoTo EXXD
 End If
 '受信ﾃﾞｰﾀの解析
 If (RTmp <> "") Then
  'ｺﾏﾝﾄﾞ(QA伝送ﾁｪｯｶｰ用)
  QA_RcvData.CommandMode = Mid$(RTmp, 1, 2)
  'ﾃﾞｰﾀ長
  QA_RcvData.Length = Mid$(RTmp, 3, 2)
  '処理結果
  QA_RcvData.ComResult = Mid$(RTmp, 5, 2)
  If (QA_RcvData.ComResult <> "00") Then
   Xer = -3
  End If
  'BCC
  QA_RcvData.Bcc = Mid$(RTmp, 7, 2)
 Else
  'コマンド送信処理 異常時
  Xer = -2
  GoTo EXXD
 End If
 '送信処理結果の確認
 If ((QA_RcvData.CommandMode = QA_SndData.CommandMode) Or (QA_RcvData.CommandMode = "MW")) And (Xer = 0) Then
  '送信処理 正常時
  Xer = 1
 ElseIf (Xer = 0) Then
  'コマンド送信処理 異常時
  Xer = -3
 End If

EXXD:
 '戻り値の設定
 Com_QA_MC = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers:
 'コマンド送信処理 異常時
 Com_QA_MC = -4
 GoTo EXXD

End Function
Friend Function QA_Rcv_VInit(ByRef RTmp As QA_Rcv_FORMAT) As Boolean
'*************************************************
'機能説明：ＱＡ伝送処理(受信)に使用する変数の初期化
'種類　　：関数
'引数　　：STmp
'　　　　　RTmp
'戻り値　：処理結果　1:完了
'*************************************************

'*************************************************
'function illustration：intializing variable data for QA checker(receiving data)
'type　　             ：function
'parameter            ：Vdata(QA_Rcv_FORMAT)
'return　             ：true:normality,false:abnormality
'*************************************************

Dim i As Integer

 RTmp.CommandMode = "  "   '送信モード
 RTmp.Length = "  "        'データ長
 RTmp.RoomCode = "  "
 RTmp.ComResult = "  "
 RTmp.OPCode = "  "        'オペレーション
 RTmp.Headre = "  "
 RTmp.Flag = "  "
 For i = 0 To 16
  RTmp.D(i) = Space(2)
 Next i
 RTmp.Sum = "  "
 RTmp.Bcc = "  "
 '戻り値の設定
 QA_Rcv_VInit = True

End Function
Public Function QA_APISIO_Close() As Long
'*************************************************
'機能説明：RS232Cﾎﾟｰﾄのｸﾛｰｽﾞ処理
'種類　　：関数
'引数　　：無
'戻り値　：True 正常  False 異常
'*************************************************

'*************************************************
'function illustration：closing of QA checker port
'type　　             ：function
'parameter            ：nothing
'return　             ：0:normality,other:abnormality
'*************************************************
Dim Xer As Long

 'エラー処理の設定
 On Error GoTo Ers_QA_APISIO_Close
 '戻り値の初期化
 Xer = 0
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
  Call MsgBox("Don't Close RS232C Port of QA Checker!!", vbCritical, "Message Box - QA_APISIO_Close")
 End If
EXXD:
 '戻り値の設定
 QA_APISIO_Close = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_QA_APISIO_Close:
 Xer = -1
 Resume Next

End Function
Friend Function DividerForQa(ByRef STmp As Variant, ByVal Tmp As String, ByVal CutLen As Integer) As Boolean
'*************************************************
'機能説明：ﾃﾞｰﾀの配列分配
'種類　　：関数
'引数　　：STmp→出力先（配列変数）
'　　　　　Tmp→分配前（String型）
'　　　　　CutLen→分割時の文字数
'戻り値　：無
'*************************************************

'*************************************************
'function illustration：QA data division
'type　　             ：function
'parameter            ：STmp,Tmp,CutLen
'return　             ：true:normality,false:abnormality
'*************************************************
Dim i As Integer
Dim j As Integer
Dim Xer As Boolean

Dim str1 As String

 '戻り値の初期設定
 Xer = True
 'エラー処理の設定
 On Error GoTo Ers_DividerForQa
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
   STmp(i) = CStr(IIf(IsNull(Mid$(Tmp, CutLen * i + 1, CutLen)), Space(CutLen), Mid$(Tmp, CutLen * i + 1, CutLen)))
   
   If Left(STmp(i), 1) = "!" Then
    str1 = STmp(i)
    STmp(i) = Snd_VarDat(CInt(Right(str1, 1)))
   End If
  
  Else
   '無効ﾃﾞｰﾀの場合は、空白にする
   STmp(i) = Space(CutLen)
  End If
 Next i
 '戻り値の設定
 DividerForQa = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_DividerForQa:
 Xer = False
 Resume Next

End Function
Friend Function QA_Snd_VInit(ByRef STmp As QA_Snd_FORMAT) As Boolean
'*************************************************
'機能説明：ＱＡ伝送処理(送信)に使用する変数の初期化
'種類　　：関数
'引数　　：STmp
'　　　　　RTmp
'戻り値　：処理結果　1:完了
'*************************************************

'*************************************************
'function illustration：intializing variable data for QA checker(sending data)
'type　　             ：function
'parameter            ：Vdata(QA_Snd_FORMAT)
'return　             ：true:normality,false:abnormality
'*************************************************
Dim i As Integer

 STmp.CommandMode = "  "   '送信モード
 STmp.Length = "  "        'データ長
 STmp.RoomCode = "  "
 STmp.TblMode = "  "
 STmp.OPCode = "  "        'オペレーション
 STmp.Headre = "  "
 STmp.Flag = "  "
 For i = 0 To 16
  STmp.D(i) = Space(2)
 Next i
 STmp.Sum = "  "
 STmp.Bcc = "  "
 '戻り値の設定
 QA_Snd_VInit = True

End Function
Friend Function JointForQa(ByVal STmp As Variant, ByRef Tmp As String) As Boolean
'*************************************************
'機能説明：ﾃﾞｰﾀの再結合処理
'種類　　：関数
'引数　　：STmp→結合前（配列変数）
'　　　　　Tmp→出力先（String型）
'戻り値　：無
'*************************************************

'*************************************************
'function illustration：QA data uniting
'type　　             ：function
'parameter            ：STmp,Tmp
'return　             ：true:normality,false:abnormality
'*************************************************
Dim i As Integer
Dim JTmp As String
Dim Xer As Boolean

 '戻り値の初期設定
 Xer = True
 'エラー処理の設定
 On Error GoTo Ers_JointForQa
 '結合処理
 JTmp = ""
 For i = 0 To 42
  '結合前のﾃﾞｰﾀ内部割付は、[OP部]→Stmp(0),[D0]～[D41]→Stmp(2)～Stmp(42)
  If (STmp(i) = "") Then
   Exit For
  End If
  JTmp = JTmp + STmp(i)
 Next i
 'ﾃﾞｰﾀの代入（全て大文字）
 Tmp = Format(JTmp, ">") + Space$(100)
EXXD:
 '戻り値の設定
 JointForQa = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_JointForQa:
 Xer = False
 Resume Next

End Function

'now no use
Private Function QA_Com_Rcv_API() As String
'*************************************************
'機能説明：ＱＡチェッカーの受信処理
'種類　　：関数
'引数　　：無
'戻り値　：ＱＡチェッカーからの受信データ
'*************************************************
Dim i As Integer
Dim j As Integer
Dim RTmp As String
Dim Rcv_D_Len As Integer
Dim dwRet As Boolean
Dim Checker_Rcv_Data() As Byte
Dim CheckerRcvData As String * 512
Dim RtmpVa As Variant
Dim RcvCrCode As Boolean
Dim lpStatus As SIOSTA
Dim Xer As Boolean

 On Error GoTo Ers_QA_Com_Rcv_API

 RcvCrCode = False
 Xer = True

 If (Trim(QA_RcvDTmp) <> "") Then
 Else
  RTmp = ""
 End If

 ReDim Checker_Rcv_Data(100)

Rcv:
 Do
  DoEvents

  lpStatus.dwDelimiterCode = CLng(SIO_DELIMITER) Or CLng(&HD)

  dwRet = SioStatus(hDevice, lpStatus)

  Rcv_D_Len = lpStatus.dwDelimiterLength

 Loop Until ((QA_RcvWaitTimer = 0) Or (Rcv_D_Len > 0))

 If (Rcv_D_Len > 0) Then

  #If (SIO_BINARY_COM = True) And (UseApiSio = True) Then
   dwRet = SioRead(hDevice, lpStatus.dwDelimiterCode, Rcv_D_Len, 50&, Checker_Rcv_Data(0))

   If (dwRet = True) Then

    For i = 1 To Rcv_D_Len
     RTmp = RTmp + ChrB$(Checker_Rcv_Data(i - 1))
    Next i

    RTmp = StrConv(RTmp, vbUnicode)
   End If

  #ElseIf (UseApiSio = True) Then
   CheckerRcvData = Space(512)
   dwRet = SioRead(hDevice, lpStatus.dwDelimiterCode, Rcv_D_Len, 50&, CheckerRcvData)
   RTmp = CheckerRcvData
  #End If

 End If

EXXD:
 QA_Com_Rcv_API = RTmp
 Data_Rcv = RTmp
 QA_RcvData.Length = Format(Rcv_D_Len, "0")

 If (Xer = True) Then
  QA_RcvWaitTimer = 0
 Else
  QA_Com_Rcv_API = ""
  Data_Rcv = ""
 End If

 On Error GoTo 0
 Exit Function

Ers_QA_Com_Rcv_API:
 Rcv_D_Len = 0
 Xer = False
 Resume Next

End Function
