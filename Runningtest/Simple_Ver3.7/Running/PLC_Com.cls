VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "PLC_Com"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit                      'このステートメントを記述した場合、変数は、
                                     'Dim、Private、Public、ReDim、Static などの
                                     '各ステートメントで明示的に宣言する必要があります。
                                     '宣言されていない変数名を使うと、コンパイル時にエラーが発生します。
Const PlcPcData_Max = 255
Public Rs232Ch_PLC As Long
Public PLC_TimerResetReq As Boolean
Public PLC_RcvWaitTimer As Long
Public PLC_InitialFlg As Boolean
                                    'クラス モジュール内の Public 変数は、クラスの特定インスタンスへの参照を含む
                                    'オブジェクト変数を持っている場合にのみ、外部からアクセスが可能です。
Dim hDevice As Long
Dim Data_Snd As String
Dim Data_Rcv As String
Dim Plc_Send As Plc_SndFormat
Dim Plc_Recv As Plc_RcvFormat
Dim Plc_RcvDTmp As String          '受信データ（受信途中経過）
'備考：ユーザー定義型や固定長の文字列型は、ｸﾗｽﾓｼﾞｭｰﾙのPublicﾒﾝﾊﾞｰのﾃﾞｰﾀ型として宣言することはできません。→Friendﾒﾝﾊﾞｰに変更
Friend Function Plc_Pc_ComMain_Omron(ByRef PlcSTmp As Plc_SndFormat) As Plc_Pc_Ack
'*************************************************
'機能説明：ＰＬＣ～パソコン間の送受信処理（メイン）
'種類　　：関数
'引数　　：PlcSTmp→送信データ（コマンド＋パラメータ）
'戻り値　：ＰＬＣからの受信データ
'*************************************************

'*************************************************
'function illustration：PLC communication program(OMRON)
'type　　             ：function
'parameter            ：PlcSTmp(Plc_SndFormat)
'return　             ：1:normality,other:abnormality
'*************************************************

Dim i As Integer
Dim j As Long
Dim STmp As String
Dim RTmp As String
Dim RTmpAna As Plc_RcvFormat
Dim Xer As Boolean

 'エラー処理の設定
 On Error GoTo Ers_Plc_Pc_ComMain_Omron
 '送信ﾃﾞｰﾀの再設定
 Plc_Send = PlcSTmp
 '受信待ちの場合は送信処理は実施しない
 If (PLC_RcvWaitTimer > 0) And (PLC_InitialFlg = True) Then
  Xer = True
  GoTo Rcv
 ElseIf (PLC_TimerResetReq = False) Or (PLC_InitialFlg = False) Then
  'PLC_RcvWaitTimer=0で、PLC_TimerResetReqが無い場合は実行しない
  'PLC_InitialFlg=False:初期化が未完了時は実行しない
  Data_Snd = ""
  Data_Rcv = ""
  RTmpAna.ErrCode = "FF"
  GoTo EXXD
 End If
 'ﾍｯﾀﾞｰの設定
 Plc_Send.Header = "@"
 'PLC番号の設定
 Plc_Send.PlcNo = "00"
 '処理ｺﾏﾝﾄﾞによる分岐処理
 Select Case Plc_Send.Command
  Case "RD"
   'リンクユニットは、00号機に固定
   '@+"号機No"
   STmp = Plc_Send.Header + Plc_Send.PlcNo + Plc_Send.Command
   STmp = STmp + Plc_Send.StartAddress + Plc_Send.EndAddress
  Case "WD"
   'リンクユニットは、00号機に固定
   '@+"号機No"
   STmp = Plc_Send.Header + Plc_Send.PlcNo + Plc_Send.Command
   '開始ｱﾄﾞﾚｽ
   STmp = STmp + Plc_Send.StartAddress
   '送信ﾃﾞｰﾀ終了は、空白4文字とする
   i = 1
   Do
    STmp = STmp + Plc_Send.SndD(i)
    i = i + 1
   Loop While (Trim(Plc_Send.SndD(i)) <> "")
  Case "SC"
   STmp = Plc_Send.Header + Plc_Send.PlcNo + Plc_Send.Command + Plc_Send.SndD(0)
  Case Else
   '特になし
 End Select
 'チェックサムの設定
 STmp = STmp + FCC(STmp, Len(Trim(STmp)))
 'フッターの設定
 STmp = STmp + "*"
 'ﾃﾞｰﾀ長
 j = CLng(Len(Trim(STmp)))
 '送信処理
 Xer = Plc_Pc_Snd(STmp, j)
 '受信待機時間の設定
 If (Xer = True) Then
  '
  RTmpAna.ErrCode = "00"
 Else
  '待機時間をﾘｾｯﾄする
  PLC_RcvWaitTimer = 0
  RTmpAna.ErrCode = "F0"
  GoTo EXXD
 End If
Rcv:
 If (Xer = True) Then
  '受信処理

  #If (UseApiSio = True) Then
   RTmp = Plc_Pc_Rcv_API()
  #Else
   RTmp = Plc_Pc_Rcv()
  #End If

 Else
  RTmp = ""
 End If
 '受信ﾃﾞｰﾀがある場合の処理
 If (RTmp <> "") Then
  '受信ﾃﾞｰﾀの解析
  RTmpAna.Header = Left$(RTmp, 1)
  RTmpAna.PlcNo = Mid$(RTmp, 2, 2)
  RTmpAna.Command = Mid$(RTmp, 4, 2)
  RTmpAna.ErrCode = Mid$(RTmp, 6, 2)
  '-10は、[Header(@)]+[PlcNo]+[Command]+[ErrCode]+[FCC]+[Footer(*)]+[ｷｬﾘｯｼﾞﾘﾀｰﾝ]
  i = Len(RTmp) - 11
  'PLC情報がある場合
  If (i > 0) Then
   '受信ﾃﾞｰﾀを配列に分配
   Xer = PLC_Com.DividerForPLC(RTmpAna.RcvD(), Mid$(RTmp, 8, i), 4)
  Else
   '配列変数の消去
   Erase RTmpAna.RcvD
  End If
  'ｺﾏﾝﾄﾞ照合:要求したﾃﾞｰﾀであるかを確認する
  If (RTmpAna.Command <> Plc_Send.Command) Then
   RTmpAna.ErrCode = "F4"
  End If
 Else
  '異常設定
  RTmpAna.ErrCode = "F1"
 End If
EXXD:
 '戻り値の設定
 Plc_Pc_ComMain_Omron.Ana_SndData = Plc_Send
 Plc_Pc_ComMain_Omron.Data_Snd = Data_Snd
 Plc_Pc_ComMain_Omron.Ana_RcvData = RTmpAna
 Plc_Pc_ComMain_Omron.Data_Rcv = Data_Rcv
 Plc_Pc_ComMain_Omron.ErrCode = CInt(Val("&H" + RTmpAna.ErrCode))
 If (RTmpAna.ErrCode = "00") And (Xer = True) Then
  '正常時
  Plc_Pc_ComMain_Omron.Com_Result = True
 Else
  '異常時
  Plc_Pc_ComMain_Omron.Com_Result = False
 End If
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_Plc_Pc_ComMain_Omron:
 '異常設定
 RTmpAna.ErrCode = "F2"
 '終了処理へ移行
 GoTo EXXD

End Function
Private Function Plc_Pc_Snd(ByVal STmp As String, ByVal SND_D_Len As Long) As Boolean
'*************************************************
'機能説明：ＰＬＣ～パソコン間の送信シーケンス
'種類　　：関数
'引数　　：STmp→送信ﾃﾞｰﾀ
'　　　　　SND_D_Len→文字数[4ﾋﾞｯﾄ単位]
'戻り値　：送信結果
'*************************************************

'*************************************************
'function illustration：sending data to PLC
'type　　             ：function
'parameter            ：STmp,SND_D_Len
'return　             ：1:normality,other:abnormality
'*************************************************

Dim i As Integer, Data_Sum As Integer
Dim Xer As Boolean
Dim dwRet As Boolean
Dim lpStatus As SIOSTA
Dim Plc_Snd_Data(PlcPcData_Max) As Byte
Dim STmpVa As Variant

 Xer = True
 'エラー処理の設定
 On Error GoTo Ers_Plc_Pc_Snd
 '送信処理(メイン)へ
 GoSub READ_Comunication_From_PC_To_PLC
EXXD:
 '戻り値の設定
 'dwRet:RS232Cの通信結果
 'Xer  :関数Plc_Pc_Sndの全体的な処理結果
 If (dwRet = True) And (Xer = True) Then
  '正常終了
  Plc_Pc_Snd = True
  '待機時間を400msecに設定
  If (PLC_TimerResetReq = True) Then
   PLC_RcvWaitTimer = 4
   PLC_TimerResetReq = False
  End If
 Else
  '異常終了
  Plc_Pc_Snd = False
 End If
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'送信処理(メイン)
READ_Comunication_From_PC_To_PLC:
 '送信準備処理
 #If (UseApiSio = True) Then
  'ApiSio関数の設定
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
 #Else
  '標準関数を使用する
  'ﾊﾞｯﾌｧｸﾘｱ
  Rs232cPort(hDevice).InBufferCount = 0
  Rs232cPort(hDevice).OutBufferCount = 0
 #End If
 'キャリッジリターンの設定
 STmp = STmp + Chr$(&HD)
 SND_D_Len = SND_D_Len + 1
 #If (SIO_BINARY_COM = True) And (UseApiSio = True) Then
  'バイナリーデータへ変換
  STmp = StrConv(STmp, vbFromUnicode)
  For i = 1 To SND_D_Len
   Plc_Snd_Data(i - 1) = AscB(MidB$(STmp, i, 1))
  Next i
  STmp = StrConv(STmp, vbUnicode)
  'RS232Cへの出力
  dwRet = SioReset(hDevice, SIO_RESET_COMM)
  dwRet = SioReset(hDevice, SIO_RESET_RBUFF)
  dwRet = SioWrite(hDevice, SIO_DELIMITER Or CLng(&HD), SND_D_Len, 50&, Plc_Snd_Data(0))
 #ElseIf (UseApiSio = True) Then
  'RS232Cへの出力   通常データ (SIO_BINARY_COM = 0(False))
  dwRet = SioWrite(hDevice, SIO_DELIMITER Or &HD, SND_D_Len, 50&, STmp)
 #Else
  '送信処理
  #If (SIO_BINARY_COM = True) Then
   'バイナリーデータへ変換
   STmp = StrConv(STmp, vbFromUnicode)
   For i = 1 To SND_D_Len
    Plc_Snd_Data(i - 1) = AscB(MidB$(STmp, i, 1))
   Next i
   STmp = StrConv(STmp, vbUnicode)
   STmpVa = Plc_Snd_Data
  #Else
   STmpVa = STmp
  #End If
  'RS232Cへの出力処理
  Rs232cPort(hDevice).Output = STmpVa
  '実行中にエラーが発生しなければ、正常終了と見なす。
  dwRet = Xer
 #End If
 '送信ﾃﾞｰﾀの保存
 Data_Snd = STmp
 '受信ﾃﾞｰﾀを途中経過なしに設定
 Plc_RcvDTmp = Space(PlcPcData_Max)
Return

'エラー処理ルーチン
Ers_Plc_Pc_Snd:
 '異常ﾌﾗｸﾞの設定
 Xer = False
 GoTo EXXD

End Function
Private Function Plc_Pc_Rcv() As String
'*************************************************
'機能説明：ＰＬＣ～パソコン間の受信シーケンス
'種類　　：関数
'引数　　：無
'戻り値　：ＰＬＣからの受信データ
'*************************************************

'*************************************************
'function illustration：receiving data from PLC
'type　　             ：function
'parameter            ：nothing
'return　             ：receiving data
'*************************************************

Dim i As Integer
Dim Rcv_D_Len As Long
Dim dwRet As Boolean, RTmp As String
Dim lpStatus As SIOSTA
Dim Plc_Rcv_Data() As Byte
Dim PlcRcvData As String * 512
Dim Xer As Boolean
Dim RtmpVa As Variant
Dim RcvCrCode As Boolean

 Xer = True

 On Error GoTo Ers_Plc_Pc_Rcv
 '受信ﾃﾞｰﾀの初期化
 '受信処理が途中の場合は、そのﾃﾞｰﾀをRtmpに代入する

 'If (Trim(Plc_RcvDTmp) <> "") Then
   'RTmp = Plc_RcvDTmp
 'Else
  RTmp = ""
 'End If

 RcvCrCode = False

 GoSub READ_Comunication_From_PLC_To_PC

EXXD:
 If (Xer = False) Then
  Plc_Pc_Rcv = ""
 Else
  Plc_Pc_Rcv = RTmp
  PLC_RcvWaitTimer = 0
 End If

 On Error GoTo 0
 Exit Function


READ_Comunication_From_PLC_To_PC:

   Rs232cPort(hDevice).InputLen = 0

   Do
    'InputLen=1の場合は下のコメントをはずす
    'Rcv_D_Len = Rs232cPort(hDevice).InBufferCount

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
      End If

     Case Is > 0
      For i = 1 To Rcv_D_Len Step CInt(Rs232cPort(hDevice).InputLen)
       RtmpVa = Rs232cPort(hDevice).Input

       #If (SIO_BINARY_COM = True) Then

        RTmp = RTmp + StrConv(ChrB$(RtmpVa), vbUnicode)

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
   Loop Until ((PLC_RcvWaitTimer <= 0) Or (RcvCrCode = True))
 
   If (RcvCrCode = False) Then
    'Plc_RcvDTmp = RTrim(RTmp)
    Xer = False
    Rcv_D_Len = 0
    RTmp = ""
   Else
    Plc_RcvDTmp = Space(PlcPcData_Max)
   End If

 Rs232cPort(hDevice).InBufferCount = 0
 
 Data_Rcv = RTmp

Return


Ers_Plc_Pc_Rcv:
 Xer = False
 GoTo EXXD

End Function
Public Function PLC_APISIO_Initilize(ByRef Rs_Chanel As Long, ByRef Rs232cPa As Variant) As Boolean
'*************************************************
'機能説明：ＲＳ２３２Ｃの初期化
'種類　　：サブルーチン
'引数　　：無
'戻り値　：初期化処理結果ﾌﾗｸﾞ　1:正常　0:異常
'*************************************************

'*************************************************
'function illustration：initializing for PLC communication
'type　　             ：function
'parameter            ：Rs_Chanel,Ps232cPa
'return　             ：1:normality,other:abnormality
'*************************************************

Dim dwRet As Boolean
Dim SIO_Set_Data As SIOOPN
Dim Xer As Boolean
Dim Tmp As String

 '異常ﾌﾗｸﾞの初期設定
 Xer = True
 'エラー処理の設定
 On Error GoTo Ers_PLC_APISIO_Initilize
 'Setting of Chanel 1 = For PLC
 #If (UseApiSio = True) Then
  SIO_Set_Data.dwBaudrate = Rs232cPa(0)          ' ボーレート
  SIO_Set_Data.dwDataBits = Rs232cPa(1)          ' データビット長
  SIO_Set_Data.dwStopBits = Rs232cPa(2)          ' ストップビット長
  SIO_Set_Data.dwParity = Rs232cPa(3)            ' パリティ
  SIO_Set_Data.dwRcvSize = 1024                  ' 受信バッファサイズ
  SIO_Set_Data.dwXonXoffFlow = Rs232cPa(4)       ' フロー制御
  SIO_Set_Data.dwHardFlow = SIO_HDFLOW_OFF       ' ハードウェアフロー制御
  SIO_Set_Data.dwXonCode = &H11                  ' XONコード
  SIO_Set_Data.dwXoffCode = &H13                 ' XOFFコード
  SIO_Set_Data.dwDuplex = SIO_DUPLEX             ' 全二重/半二重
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
  PLC_APISIO_Initilize = False
  '初期化完了ﾌﾗｸﾞを未完了に設定
  PLC_InitialFlg = False
 Else
  '正常時の設定
  PLC_APISIO_Initilize = True
  '初期化完了ﾌﾗｸﾞを完了に設定
  PLC_InitialFlg = True
 End If
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_PLC_APISIO_Initilize:
 Xer = False
 Resume Next

End Function
Private Function FCC(STmp As String, SND_D_Len As Long) As String
'*************************************************
'機能説明：チェックサムの計算
'種類　　：関数
'引数　　：STmp　　　 送信データ
'　　　　　Snd_D_Len　データ長
'戻り値　：チェックサム値
'*************************************************

'*************************************************
'function illustration：calculation PLC FCC
'type　　             ：function
'parameter            ：STmp,SND_D_Len
'return　             ：FCC
'*************************************************

Dim i As Integer
Dim Data_Sum As Integer

 'エラー処理の設定
 On Error GoTo Ers_FCC
 'チェックサムの設定
 Data_Sum = 0
 For i = 1 To SND_D_Len
  Data_Sum = Data_Sum Xor Asc(Mid$(STmp, i, 1))
 Next i
 '戻り値の設定
 FCC = Right$("00" & Trim(Hex$(Data_Sum)), 2)
EXXD:
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_FCC:
 Resume Next

End Function
Public Function DividerForPLC(ByRef STmp As Variant, ByVal Tmp As String, ByVal CutLen As Integer) As Boolean
'*************************************************
'機能説明：ﾃﾞｰﾀの配列分配
'種類　　：関数
'引数　　：
'戻り値　：無
'*************************************************

'*************************************************
'function illustration：PLC data division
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
 On Error GoTo Ers_DividerForPLC
 '変数の初期化
 Erase STmp
 '分配処理
 Tmp = RTrim(Tmp)
 j = Len(Tmp) \ CutLen
 If (j > 128) Then j = 128
 For i = 0 To j - 1
  'ASCII文字の内、0は無効ﾃﾞｰﾀと判断した
  If (Asc(Mid$(Tmp, CutLen * i + 1, 1)) > 0) Then
   '分配後のﾃﾞｰﾀ内部割付は、[D0]～[D127]→Stmp(0)～Stmp(127)
   STmp(i) = CStr(IIf(IsNull(Mid$(Tmp, CutLen * i + 1, CutLen)), Space(CutLen), Mid$(Tmp, CutLen * i + 1, CutLen)))
  Else
   '無効ﾃﾞｰﾀの場合は、空白にする
   STmp(i) = Space(CutLen)
  End If
 Next i
 '戻り値の設定
 DividerForPLC = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_DividerForPLC:
 Xer = False
 Resume Next

End Function
Public Function PLC_APISIO_Close() As Long
'*************************************************
'機能説明：RS232Cﾎﾟｰﾄのｸﾛｰｽﾞ処理
'種類　　：関数
'引数　　：無
'戻り値　：True 正常  False 異常
'*************************************************

'*************************************************
'function illustration：closing of PLC port
'type　　             ：function
'parameter            ：nothing
'return　             ：0:normality,other:abnormality
'*************************************************
 
 'エラー処理の設定
 On Error GoTo Ers_PLC_APISIO_Close
 '
 #If (UseApiSio = True) Then
  If (hDevice > 0) Then
   PLC_APISIO_Close = SioClose(hDevice)
  End If
 #Else
  If (hDevice > 0) Then
   If (Rs232cPort(hDevice).PortOpen = True) Then
    Rs232cPort(hDevice).PortOpen = False
   End If
  End If
 #End If
EXXD:
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_PLC_APISIO_Close:
 Resume Next

End Function
'備考：ユーザー定義型や固定長の文字列型は、ｸﾗｽﾓｼﾞｭｰﾙのPublicﾒﾝﾊﾞｰのﾃﾞｰﾀ型として宣言することはできません。→Friendﾒﾝﾊﾞｰに変更
Friend Function Plc_Pc_ComMain_Sharp(ByRef PlcSTmp As Plc_SndFormat) As Plc_Pc_Ack
'*************************************************
'機能説明：ＰＬＣ～パソコン間の送受信処理（メイン）
'種類　　：関数
'引数　　：Snd_Dat 送信データ（コマンド＋パラメータ）
'戻り値　：ＰＬＣからの受信データ
'*************************************************

'*************************************************
'function illustration：PLC communication program(SHARP)
'type　　             ：function
'parameter            ：PlcSTmp(Plc_SndFormat)
'return　             ：1:normality,other:abnormality
'*************************************************

Dim i As Integer
Dim j As Long
Dim STmp As String
Dim RTmp As String
Dim RTmpAna As Plc_RcvFormat
Dim Xer As Boolean

 'エラー処理の設定
 On Error GoTo Ers_Plc_Pc_ComMain_Sharp
 '送信ﾃﾞｰﾀの再設定
 Plc_Send = PlcSTmp
 '受信待ちの場合は送信処理は実施しない
 If (PLC_RcvWaitTimer > 0) And (PLC_InitialFlg = True) Then
  Xer = True
  GoTo Rcv
 ElseIf (PLC_TimerResetReq = False) Or (PLC_InitialFlg = False) Then
  'PLC_RcvWaitTimer=0で、PLC_TimerResetReqが無い場合は実行しない
  'PLC_InitialFlg=False:初期化が未完了時は実行しない
  Data_Snd = ""
  Data_Rcv = ""
  RTmpAna.ErrCode = "FF"
  GoTo EXXD
 End If
 'ﾍｯﾀﾞｰの設定
 Plc_Send.Header = "::01?1"
 '処理ｺﾏﾝﾄﾞによる分岐処理
 Select Case Plc_Send.Command
  Case "MRG"
   STmp = Plc_Send.Header + Plc_Send.Command
   STmp = STmp + Plc_Send.StartAddress + Plc_Send.EndAddress
  Case "WRG"
   STmp = Plc_Send.Header + Plc_Send.Command
   '開始ｱﾄﾞﾚｽ・終了ｱﾄﾞﾚｽ
   STmp = STmp + Plc_Send.StartAddress + Plc_Send.EndAddress
   '送信ﾃﾞｰﾀ終了は、空白4文字とする
   i = 1
   Do
    STmp = STmp + Plc_Send.SndD(i)
    i = i + 1
   Loop While (Trim(Plc_Send.SndD(i)) <> "")
  Case "EWR"
   STmp = Plc_Send.Header + Plc_Send.Command + "2"
  Case Else
   '特になし
 End Select
 'ﾌｯﾀの設定
 STmp = STmp + "@@"
 'ﾃﾞｰﾀ長
 j = CLng(Len(Trim(STmp)))
 '送信処理
 Xer = Plc_Pc_Snd(STmp, j)
 '送信結果の確認処理
 If (Xer = True) Then
  '送信処理　正常
  RTmpAna.ErrCode = "00"
 Else
  '送信処理　異常
  RTmpAna.ErrCode = "F0"
  GoTo EXXD
 End If
Rcv:
 If (Xer = True) Then

  '受信処理
  #If (UseApiSio = True) Then
   RTmp = Plc_Pc_Rcv_API()
  #Else
   RTmp = Plc_Pc_Rcv()
  #End If

 Else
  RTmp = ""
 End If
 '受信ﾃﾞｰﾀがある場合の処理
 If (RTmp <> "") Then
  '受信ﾃﾞｰﾀの解析
  RTmpAna.Header = Trim(Left$(RTmp, 6) + Space(6))
  '-22は、[::]+[AD(H)(L)]+[%/#/?,R1]+[ｺﾏﾝﾄﾞ][開始ｱﾄﾞﾚｽ][終了ｱﾄﾞﾚｽ]+[Footer(@@)]+[ｷｬﾘｯｼﾞﾘﾀｰﾝ]
  i = Len(RTmp) - 22
  'PLC情報がある場合
  If (Mid$(RTmpAna.Header, 5, 1) = "#") Then
   RTmpAna.ErrCode = "00"
   RTmpAna.Command = Mid$(RTmp, 7, 3)
   RTmpAna.StartAddress = Mid$(RTmp, 10, 5)
   RTmpAna.EndAddress = Mid$(RTmp, 15, 5)
   If (i > 0) Then
    '受信ﾃﾞｰﾀを配列に分配
    Xer = PLC_Com.DividerForPLC(RTmpAna.RcvD(), Mid$(RTmp, 20, i), 2)
   End If
  Else
   '配列変数の消去
   Erase RTmpAna.RcvD
   RTmpAna.ErrCode = Mid$(RTmp, 7, 2)
  End If
  'ｺﾏﾝﾄﾞ照合:要求したﾃﾞｰﾀであるかを確認する
  If (RTmpAna.Command <> Plc_Send.Command) Then
   '受信ﾃﾞｰﾀ　異常
   RTmpAna.ErrCode = "F4"
  End If
 Else
  '受信処理　異常終了
  RTmpAna.ErrCode = "F1"
 End If
EXXD:
 '戻り値の設定
 Plc_Pc_ComMain_Sharp.Ana_SndData = Plc_Send
 Plc_Pc_ComMain_Sharp.Data_Snd = Data_Snd
 Plc_Pc_ComMain_Sharp.Ana_RcvData = RTmpAna
 Plc_Pc_ComMain_Sharp.Data_Rcv = Data_Rcv
 Plc_Pc_ComMain_Sharp.ErrCode = CInt(Val("&H" + RTmpAna.ErrCode))
 If (RTmpAna.ErrCode = "00") And (Xer = True) Then
  '正常時
  Plc_Pc_ComMain_Sharp.Com_Result = True
 Else
  '異常時
  Plc_Pc_ComMain_Sharp.Com_Result = False
 End If
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_Plc_Pc_ComMain_Sharp:
 '異常設定
 RTmpAna.ErrCode = "F2"
 '終了処理へ移行
 GoTo EXXD

End Function

'now no use
Private Function Plc_Pc_Rcv_API() As String
'*************************************************
'機能説明：ＰＬＣ～パソコン間の受信シーケンス
'種類　　：関数
'引数　　：無
'戻り値　：ＰＬＣからの受信データ
'*************************************************
Dim i As Integer
Dim Rcv_D_Len As Long
Dim dwRet As Boolean, RTmp As String
Dim lpStatus As SIOSTA
Dim Plc_Rcv_Data() As Byte
Dim PlcRcvData As String * 512
Dim Xer As Boolean
Dim RtmpVa As Variant
Dim RcvCrCode As Boolean

 Xer = True

 On Error GoTo Ers_Plc_Pc_Rcv_API
 '受信ﾃﾞｰﾀの初期化
 '受信処理が途中の場合は、そのﾃﾞｰﾀをRtmpに代入する

 If (Trim(Plc_RcvDTmp) <> "") Then
   RTmp = ""
 Else
  RTmp = ""
 End If

 RcvCrCode = False

  ReDim Plc_Rcv_Data(PlcPcData_Max)

 GoSub READ_Comunication_From_PLC_To_PC_API

EXXD:
 If (Xer = False) Then
  Plc_Pc_Rcv_API = ""
 Else
  Plc_Pc_Rcv_API = RTmp
  PLC_RcvWaitTimer = 0
 End If

 On Error GoTo 0
 Exit Function

READ_Comunication_From_PLC_To_PC_API:
 Do
  DoEvents

   lpStatus.dwDelimiterCode = CLng(SIO_DELIMITER) Or CLng(&HD)
   Rcv_D_Len = 0
   dwRet = SioStatus(hDevice, lpStatus)
   Rcv_D_Len = lpStatus.dwDelimiterLength

 Loop Until ((PLC_RcvWaitTimer <= 0) Or (Rcv_D_Len > 0))

 If (Rcv_D_Len > 0) Then
  #If (SIO_BINARY_COM = True) And (UseApiSio = True) Then

   dwRet = SioRead(hDevice, lpStatus.dwDelimiterCode, Rcv_D_Len, 50&, Plc_Rcv_Data(0))

   For i = 1 To Rcv_D_Len
    RTmp = RTmp + ChrB$(Plc_Rcv_Data(i - 1))
   Next i

   'ユニコードへ変換
   RTmp = StrConv(RTmp, vbUnicode)

  #ElseIf (UseApiSio = True) Then

   PlcRcvData = Space(512)
   dwRet = SioRead(hDevice, lpStatus.dwDelimiterCode, Rcv_D_Len, 50&, PlcRcvData)
   RTmp = PlcRcvData

  #End If

 Else
  Xer = False
 End If

 Data_Rcv = RTmp
Return

Ers_Plc_Pc_Rcv_API:
 Xer = False
 GoTo EXXD

End Function
