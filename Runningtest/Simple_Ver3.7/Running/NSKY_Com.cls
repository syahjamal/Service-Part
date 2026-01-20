VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "NSKY_Com"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'now no use
Option Explicit                     'このステートメントを記述した場合、変数は、
                                    'Dim、Private、Public、ReDim、Static などの
                                    '各ステートメントで明示的に宣言する必要があります。
                                    '宣言されていない変数名を使うと、コンパイル時にエラーが発生します。

Const NSKYData_Max = 100

Public TimerResetReq As Boolean
Public NSKY_RcvWaitTimer As Long    '送受信処理ﾀｲﾏｰ:
Public NSKY_InitialFlg As Boolean
                                    'クラス モジュール内の Public 変数は、クラスの特定インスタンスへの参照を含む
                                    'オブジェクト変数を持っている場合にのみ、外部からアクセスが可能です。
Dim hDevice As Long
Dim Data_Snd As String              '送信データ
Dim Data_Rcv As String              '受信データ
Dim NSKY_SndData As NSKY_Snd_FORMAT '送信データ（解析済み）
Dim NSKY_RcvData As NSKY_Rcv_FORMAT '受信データ（解析済み）
Dim NSky_RcvDTmp As String          '受信データ（受信途中経過）
Public Function NSKY_APISIO_Initilize(ByRef Rs_Chanel As Long, ByRef Rs232cPa As Variant) As Boolean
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
 On Error GoTo Ers_NSKY_APISIO_Initilize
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
  '初期化処理結果の確認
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
  'ﾎﾟｰﾄ番号
  hDevice = Rs_Chanel
  '実行中にエラーが発生しなければ、正常終了と見なす。
  dwRet = Xer
 #End If
 '初期化処理結果の確認
 If (dwRet = False) Or (Xer = False) Then
  '異常時
  NSKY_APISIO_Initilize = False
  '初期化完了ﾌﾗｸﾞを未完了に設定
  NSKY_InitialFlg = False
 Else
  '正常時
  NSKY_APISIO_Initilize = True
  '初期化完了ﾌﾗｸﾞを完了に設定
  NSKY_InitialFlg = True
 End If
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_NSKY_APISIO_Initilize:
 Xer = False
 Resume Next

End Function
'備考：ユーザー定義型や固定長の文字列型は、ｸﾗｽﾓｼﾞｭｰﾙのPublicﾒﾝﾊﾞｰのﾃﾞｰﾀ型として宣言することはできません。→Friendﾒﾝﾊﾞｰに変更
Friend Function NSKY_Com_Main(ByRef STmp As NSKY_Snd_FORMAT) As NSKY_Ack_Format
'*************************************************
'機能説明：新伝送チェッカー送受信処理
'種類　　：関数
'引数　　：送信モード，送信データ長，送信データ
'戻り値　：処理結果　1:正常　0:未実行　-1:異常
'*************************************************
Dim i As Integer
Dim Xer As Boolean
Dim Ret As Boolean

 'エラー処理の設定
 On Error GoTo Ers_NSKY_Com_Main
 'ﾃﾞｰﾀがない 又は 初期化処理が完了していない場合は、未実行とする
 If (Trim(STmp.CommandMode) = "") Or (NSKY_InitialFlg = False) Then
  Xer = False
  i = -1
  GoTo EXXD
 End If
 '戻り値の初期設定
 Xer = True
 '送信データのコピー作成
 NSKY_SndData = STmp
 '受信ﾃﾞｰﾀの初期化
 Ret = NSKY_Rcv_VInit(NSKY_RcvData)
 '受信ﾃﾞｰﾀ(ｻﾌﾞ)の初期化：通信ｺﾏﾝﾄﾞが規定以外の場合は""とするため
 Data_Rcv = ""
 '送信処理の分岐
 i = 0
 Select Case NSKY_SndData.CommandMode
  'Case "00"
  Case "I "
   'Inital Checker：ﾁｪｯｶｰの動作ﾓｰﾄﾞを指定
   i = Com_NSKY_IC()
  'Case "01"
  Case "C "
   'Clear Resister
   i = Com_NSKY_CR()
  'Case "05"
  Case "RQ"
   'Recive Request
   i = Com_NSKY_RQ()
  'Case "06"
  Case "IM"
   'AutoAddress
   i = Com_NSKY_AT()
  'Case "10"
  Case "TQ"
   'Transfer Request
   i = Com_NSKY_TQ()
  'Case "13"
  Case "N "
   'Mode Change：擬似室内ﾓｰﾄﾞ⇔擬似室外ﾓｰﾄﾞ
   i = Com_NSKY_MC()
  'Case "20"
  Case "RM"
   'Read Memory
   i = Com_NSKY_RM()
  'Case "21"
  Case "CM"
   'Clear Memory
   i = Com_NSKY_CM()
 End Select
 '戻り値の設定
 NSKY_Com_Main.Ana_SndData = NSKY_SndData
 NSKY_Com_Main.Data_Snd = Data_Snd
 NSKY_Com_Main.Ana_RcvData = NSKY_RcvData
 NSKY_Com_Main.Data_Rcv = Data_Rcv

EXXD:
 If (i = 1) And (Xer = True) Then
  '正常時
  NSKY_Com_Main.Com_Result = True
  NSKY_Com_Main.ErrCode = 0
 Else
  '異常時
  NSKY_Com_Main.Com_Result = False
  NSKY_Com_Main.ErrCode = i
 End If
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理リーチン
Ers_NSKY_Com_Main:
 i = -4
 Xer = False
 Resume Next

End Function
Private Function NSKY_Sum(TmpS As String, TmpLen As Integer) As String
'*************************************************
'機能説明：新伝送チェッカーのＳＵＭの算出
'種類　　：関数
'引数　　：TmpS 送信データ  TmpLen 送信データ長
'戻り値　：ＳＵＭ値
'*************************************************
Dim i As Integer
Dim Data_Sum As Integer
Dim D_Sum As String

 'エラー処理の設定
 On Error GoTo Ers_NSKY_Sum
 'SUM計算
 Data_Sum = 0
 If (TmpLen <= 0) Then
  TmpLen = Len(Trim(TmpS))
 End If
 For i = 1 To TmpLen Step 2
  Data_Sum = Data_Sum + CInt(Val("&H" + Mid$(TmpS, i, 2)))
 Next i
 Data_Sum = (Not Data_Sum) Mod 256
 '戻り値の設定
 NSKY_Sum = Right$("00" + Trim(Hex$(Data_Sum)), 2)
EXXD:
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_NSKY_Sum:
 Resume Next

End Function
Private Function NSKY_Snd_Com(ByRef STmp As String, OpcLen As Integer) As Boolean
'*************************************************
'機能説明：新伝送チェッカーの送信処理（メイン）
'種類　　：関数
'引数　　：STmp 送信ﾃﾞｰﾀ
'　　　　　OpcLen 送信ﾃﾞｰﾀ長(2文字[1Byte]単位)
'戻り値　：1→正常　-1→送信異常
'*************************************************
Dim i As Integer
Dim dwRet As Boolean
Dim lpStatus As SIOSTA
Dim Checker_Snd_Data(100) As Byte
Dim Sum As String
Dim Xer As Boolean
Dim STmpVa As Variant

 '処理結果ﾌﾗｸﾞの初期化（OKに設定）
 Xer = True
 'エラー処理の設定
 On Error GoTo Ers_NSKY_Snd_Com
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
 'Sumの計算
 Sum = NSKY_Sum(STmp, OpcLen * 2)
 'Sumの保存
 NSKY_SndData.Sum = Sum
 '送信ﾃﾞｰﾀにSum+ｷｬﾘｯｼﾞﾘﾀｰﾝを追加
 STmp = Trim(STmp) + Trim(Sum) + Chr$(&HD)
 '+1はSum値のﾃﾞｰﾀ長(ﾊﾞｲﾄ単位)：ｷｬﾘｯｼﾞﾘﾀｰﾝのﾃﾞｰﾀ長(1ﾊﾞｲﾄ)は含めない
 OpcLen = OpcLen + 1
 '送信ﾃﾞｰﾀを保存
 Data_Snd = STmp
 'ﾃﾞｰﾀ長による送信ﾃﾞｰﾀ最終確認
 If (OpcLen = CInt(Val("&h" + NSKY_SndData.Length))) Then
  'ﾃﾞｰﾀ長(ASCII文字数)：+1は、ｷｬﾘｯｼﾞﾘﾀｰﾝのASCII文字数 及び * 2は、ﾊﾞｲﾄ単位→ASCII文字数へ変換のため
  OpcLen = OpcLen * 2 + 1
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
 '送信結果の確認
 If (Xer = True) Then
  '正常時の設定
  NSKY_Snd_Com = True
  If (TimerResetReq = True) Then
   '受信ﾀｲﾑｱｳﾄ時間を2000msに設定
   NSKY_RcvWaitTimer = 20
   TimerResetReq = False
  End If
 Else
  '異常時の設定
  NSKY_Snd_Com = False
 End If
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理
Ers_NSKY_Snd_Com:
 Xer = False
 Resume Next

End Function
Private Function NSKY_Rcv_Com() As String
'*************************************************
'機能説明：ＨＦＣチェッカーの受信処理
'種類　　：関数
'引数　　：無
'戻り値　：ＨＦＣチェッカーからの受信データ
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

 On Error GoTo Ers_NSKY_Com_Rcv

 RcvCrCode = False
 Xer = True

 'If (Trim(NSKY_RcvDTmp) <> "") Then
 ' RTmp = NSKY_RcvDTmp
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
   Loop Until ((NSKY_RcvWaitTimer = 0) Or (RcvCrCode = True))

   If (RcvCrCode = False) Then

    If (NSKY_RcvWaitTimer > 0) Then
     'NSKY_RcvDTmp = RTrim(RTmp)
    Else
     NSky_RcvDTmp = Space(NSKYData_Max)
    End If

    Xer = False
    Rcv_D_Len = 0
    RTmp = ""

   Else

    NSky_RcvDTmp = Space(NSKYData_Max)
    Rcv_D_Len = Len(Trim(RTmp))

   End If

   Rs232cPort(hDevice).InBufferCount = 0

EXXD:
 NSKY_Rcv_Com = RTmp
 Data_Rcv = RTmp
 NSKY_RcvData.Length = Format(Rcv_D_Len, "0")

 SMPLOG_RCV(SMPLOG_COUNTER) = RTmp

 If (Xer = True) Then
  NSKY_RcvWaitTimer = 0
 Else
  NSKY_Rcv_Com = ""
  Data_Rcv = ""
 End If

 On Error GoTo 0

 Exit Function

Ers_NSKY_Com_Rcv:
 Rcv_D_Len = 0
 Xer = False
 Resume Next

End Function
Private Function Com_NSKY_IC() As Integer
'*************************************************
'機能説明：コマンド(00)の処理
'種類　　：関数
'引数　　：送信データ
'戻り値　：1→正常　-1→送信異常　-2→受信異常
'*************************************************
Dim i As Integer
Dim STmp As String
Dim RTmp As String
Dim Xer As Integer
Dim Ret As Boolean
Dim SendCommand As String

 '戻り値の初期化
 Xer = 0
 'エラー処理の設定
 On Error GoTo Ers_Com_NSKY_IC
 '受信待ちの場合は、送信せずに受信処理へ移行する
 If (NSKY_RcvWaitTimer > 0) Then
  Ret = True
  GoTo Rcv
 End If
 '送信データの作成
 'STmp = NSKY_SndData.CommandMode + NSKY_SndData.Length
 'For i = 0 To 2
 ' STmp = STmp + NSKY_SndData.D(i)
 'Next i
 
 STmp = "0006010100"
 SendCommand = "00"
 NSKY_SndData.Length = "06"
 
 '送信処理の実行：Len(STmp) \ 2は、文字数からバイト数へ変換
 Ret = NSKY_Snd_Com(STmp, Len(STmp) \ 2)
Rcv:
 '送信結果の確認
 If (Ret = True) Then
  '受信処理
  #If (UseApiSio = True) Then
   RTmp = NSKY_Rcv_Com_API()
  #Else
   RTmp = NSKY_Rcv_Com()
  #End If

 Else
  '送信処理 異常時
  Xer = -1
  GoTo EXXD
 End If
 '受信ﾃﾞｰﾀの解析
 If (RTmp <> "") Then
  '受信ｺﾏﾝﾄﾞの代入
  NSKY_RcvData.CommandMode = Left$(RTmp, 2)
  '受信ﾃﾞｰﾀ長
  NSKY_RcvData.Length = Format(Val("&H" + Mid$(RTmp, 3, 2)), "00")
  '伝送ｴﾗｰｺｰﾄﾞ
  NSKY_RcvData.ErrCode = Mid$(RTmp, 5, 2)
  '受信SUMの代入
  NSKY_RcvData.Sum = Mid$(RTmp, CInt(Val("&H" + NSKY_RcvData.Length)) * 2 - 1, 2)
 Else
  Xer = -2
  GoTo EXXD
 End If
 '送信処理結果の確認
 'If (NSKY_RcvData.ErrCode = "00") And (Xer = 0) And (NSKY_SndData.CommandMode = NSKY_RcvData.CommandMode) Then
 If (NSKY_RcvData.ErrCode = "00") And (Xer = 0) And (SendCommand = NSKY_RcvData.CommandMode) Then
  '送信処理 正常時
  Com_NSKY_IC = 1
 ElseIf (Xer = 0) Then
  '送信処理 異常時
  Com_NSKY_IC = -3
 Else
  Com_NSKY_IC = Xer
 End If
EXXD:
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_Com_NSKY_IC:
 Xer = -4
 GoTo EXXD

End Function
Private Function Com_NSKY_CR() As Integer
'*************************************************
'機能説明：コマンド(01)の処理
'種類　　：関数
'引数　　：送信データ
'戻り値　：1→正常　-1→送信異常　-2→受信異常
'*************************************************
Dim i As Integer
Dim STmp As String
Dim RTmp As String
Dim Xer As Integer
Dim Ret As Boolean
Dim SendCommand As String

 '戻り値の初期化
 Xer = 0
 'エラー処理の設定
 On Error GoTo Ers_Com_NSKY_CR
 '受信待ちの場合は、送信せずに受信処理へ移行する
 If (NSKY_RcvWaitTimer > 0) Then
  Ret = True
  GoTo Rcv
 End If
 '送信データの作成
 'STmp = NSKY_SndData.CommandMode
 'STmp = STmp + NSKY_SndData.Length
 'STmp = STmp + NSKY_SndData.D(0)
 'STmp = STmp + NSKY_SndData.D(1)
 
 STmp = "0105FF00"
 SendCommand = "01"
 NSKY_SndData.Length = "05"
 
 '送信処理の実行：8 \ 2は、文字数からバイト数へ変換
 Ret = NSKY_Snd_Com(STmp, 8 \ 2)
 'Ret = NSKY_Snd_Com(STmp, 10 \ 2)
Rcv:
 '送信結果の確認
 If (Ret = True) Then
  '受信処理
  #If (UseApiSio = True) Then
   RTmp = NSKY_Rcv_Com_API()
  #Else
   RTmp = NSKY_Rcv_Com()
  #End If
 Else
  '送信処理 異常時
  Xer = -1
  GoTo EXXD
 End If
 '受信ﾃﾞｰﾀの解析
 If (RTmp <> "") Then
  'コマンドへの代入
  NSKY_RcvData.CommandMode = Left$(RTmp, 2)
  '受信ﾃﾞｰﾀ長
  NSKY_RcvData.Length = Mid$(RTmp, 3, 2)
  '伝送ｴﾗｰｺｰﾄﾞ
  NSKY_RcvData.ErrCode = Mid$(RTmp, 5, 2)
  '受信SUMの代入
  NSKY_RcvData.Sum = Mid$(RTmp, CInt(Val("&H" + NSKY_RcvData.Length)) * 2 - 1, 2)
 Else
  Xer = -2
  GoTo EXXD
 End If
 '送信処理結果の確認
 'If (NSKY_RcvData.ErrCode = "00") And (Xer = 0) And (NSKY_SndData.CommandMode = NSKY_RcvData.CommandMode) Then
 If (NSKY_RcvData.ErrCode = "00") And (Xer = 0) And (SendCommand = NSKY_RcvData.CommandMode) Then
  '送信処理 正常時
  Com_NSKY_CR = 1
 ElseIf (Xer = 0) Then
  '送信処理 異常時
  Com_NSKY_CR = -3
 Else
  Com_NSKY_CR = Xer
 End If
EXXD:
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_Com_NSKY_CR:
 Xer = -4
 GoTo EXXD

End Function
Private Function Com_NSKY_CM() As Integer
'*************************************************
'機能説明：コマンド(21)の処理
'種類　　：関数
'引数　　：送信データ
'戻り値　：1→正常　-1→送信異常　-2→受信異常
'*************************************************
Dim i As Integer
Dim STmp As String
Dim RTmp As String
Dim Xer As Boolean

Dim SendCommand As String

'戻り値の初期化
 Com_NSKY_CM = 0
 'エラー処理の設定
 On Error GoTo Ers_Com_NSKY_CM
 '受信待ちの場合は、送信せずに受信処理へ移行する
 If (NSKY_RcvWaitTimer > 0) Then
  Xer = True
  GoTo Rcv
 End If
 '送信データの作成
 'STmp = NSKY_SndData.CommandMode
 'STmp = STmp + NSKY_SndData.Length
 'STmp = STmp + NSKY_SndData.D(0)
 
 STmp = "210400"
 SendCommand = "21"
 NSKY_SndData.Length = "04"
 
 '送信処理の実行：6 \ 2は、文字数からバイト数へ変換
 'Xer = NSKY_Snd_Com(STmp, 8 \ 2)
 Xer = NSKY_Snd_Com(STmp, 6 \ 2)
Rcv:
 '送信結果の確認
 If (Xer = True) Then
  '受信処理
  #If (UseApiSio = True) Then
   RTmp = NSKY_Rcv_Com_API()
  #Else
   RTmp = NSKY_Rcv_Com()
  #End If
 Else
  '送信処理 異常時
  Com_NSKY_CM = -1
  GoTo EXXD
 End If
 '受信ﾃﾞｰﾀの解析
 If (RTmp <> "") Then
  'コマンドへの代入
  NSKY_RcvData.CommandMode = Left$(RTmp, 2)
  '受信ﾃﾞｰﾀ長
  NSKY_RcvData.Length = Mid$(RTmp, 3, 2)
  '伝送ｴﾗｰｺｰﾄﾞ
  NSKY_RcvData.ErrCode = Mid$(RTmp, 5, 2)
  '受信SUMの代入
  NSKY_RcvData.Sum = Mid$(RTmp, CInt(Val("&H" + NSKY_RcvData.Length)) * 2 - 1, 2)
 Else
  Com_NSKY_CM = -2
  GoTo EXXD
 End If
 '送信処理結果の確認
 'If (NSKY_RcvData.ErrCode = "00") And (NSKY_SndData.CommandMode = NSKY_RcvData.CommandMode) Then
 If (NSKY_RcvData.ErrCode = "00") And (SendCommand = NSKY_RcvData.CommandMode) Then
  '送信処理 正常時
  Com_NSKY_CM = 1
 Else
  '送信処理 異常時
  Com_NSKY_CM = -3
 End If
EXXD:
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_Com_NSKY_CM:
 Com_NSKY_CM = -4
 GoTo EXXD

End Function
Private Function Com_NSKY_RM() As Integer
'*************************************************
'機能説明：コマンド(20)の処理
'種類　　：関数
'引数　　：送信データ
'戻り値　：1→正常　-1→送信異常　-2→受信異常
'*************************************************
Dim i As Integer
Dim STmp As String
Dim RTmp As String
Dim Xer As Integer
Dim Ret As Boolean

Dim SendCommand As String

 '戻り値の初期化
 Xer = 0
 'エラー処理の設定
 On Error GoTo Ers_Com_NSKY_RM
 '受信待ちの場合は、送信せずに受信処理へ移行する
 If (NSKY_RcvWaitTimer > 0) Then
  Ret = True
  GoTo Rcv
 End If
 '送信データの作成
 'STmp = NSKY_SndData.CommandMode
 
 STmp = "20"
 SendCommand = "20"
 STmp = STmp + NSKY_SndData.Length
 STmp = STmp + NSKY_SndData.D(0)
 'STmp = STmp + NSKY_SndData.D(1)
 '送信処理の実行：8 \ 2は、文字数からバイト数へ変換
 'Ret = NSKY_Snd_Com(STmp, 8 \ 2)
 Ret = NSKY_Snd_Com(STmp, 6 \ 2)
Rcv:
 '送信結果の確認
 If (Ret = True) Then
  '受信処理
  #If (UseApiSio = True) Then
   RTmp = NSKY_Rcv_Com_API()
  #Else
   RTmp = NSKY_Rcv_Com()
  #End If
 Else
  '送信処理 異常時
  Xer = -1
  GoTo EXXD
 End If
 '受信ﾃﾞｰﾀの解析
 If (RTmp <> "") Then
  'コマンドへの代入
  NSKY_RcvData.CommandMode = Left$(RTmp, 2)
  '受信ﾃﾞｰﾀ長
  NSKY_RcvData.Length = Mid$(RTmp, 3, 2)
  '伝送ｴﾗｰｺｰﾄﾞ
  NSKY_RcvData.ErrCode = Mid$(RTmp, 5, 2)
  '受信SUMの代入
  NSKY_RcvData.Sum = Mid$(RTmp, CInt(Val("&H" + NSKY_RcvData.Length)) * 2 - 1, 2)
 Else
  Xer = -2
  GoTo EXXD
 End If
 '送信処理結果の確認
 'If (NSKY_RcvData.ErrCode = "00") And (Xer = 0) And (NSKY_SndData.CommandMode = NSKY_RcvData.CommandMode) Then
 If (NSKY_RcvData.ErrCode = "00") And (Xer = 0) And (SendCommand = NSKY_RcvData.CommandMode) Then
  '送信処理 正常時
  Com_NSKY_RM = 1
 ElseIf (Xer = 0) Then
  '送信処理 異常時
  Com_NSKY_RM = -3
 Else
  Com_NSKY_RM = Xer
 End If
EXXD:
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_Com_NSKY_RM:
 Xer = -4
 GoTo EXXD

End Function
Private Function Com_NSKY_AT() As Integer
'*************************************************
'機能説明：コマンド(06)の処理
'種類　　：関数
'引数　　：送信データ
'戻り値　：1→正常　-1→送信異常　-2→受信異常
'*************************************************
Dim i As Integer
Dim STmp As String
Dim RTmp As String
Dim Xer As Boolean

Dim SendCommand As String
 
 '戻り値の初期化
 Com_NSKY_AT = 0
 'エラー処理の設定
 On Error GoTo Ers_Com_NSKY_AT
 '受信待ちの場合は、送信せずに受信処理へ移行する
 If (NSKY_RcvWaitTimer > 0) Then
  Xer = True
  GoTo Rcv
 End If
 '送信データの作成
 'STmp = NSKY_SndData.CommandMode
 'STmp = STmp + NSKY_SndData.Length
 'STmp = STmp + NSKY_SndData.D(0)
 'STmp = STmp + NSKY_SndData.D(1)
 
 STmp = "060401"
 SendCommand = "06"
 NSKY_SndData.Length = "04"
 
 '送信処理の実行：8 \ 2は、文字数からバイト数へ変換
 'Xer = NSKY_Snd_Com(STmp, 8 \ 2)
 Xer = NSKY_Snd_Com(STmp, 6 \ 2)
Rcv:
 '送信結果の確認
 If (Xer = True) Then
  '受信処理
  #If (UseApiSio = True) Then
   RTmp = NSKY_Rcv_Com_API()
  #Else
   RTmp = NSKY_Rcv_Com()
  #End If
 Else
  '送信処理 異常時
  Com_NSKY_AT = -1
  GoTo EXXD
 End If
 '受信ﾃﾞｰﾀの解析
 If (RTmp <> "") Then
  'コマンドへの代入
  NSKY_RcvData.CommandMode = Left$(RTmp, 2)
  '受信ﾃﾞｰﾀ長
  NSKY_RcvData.Length = Mid$(RTmp, 3, 2)
  '伝送ｴﾗｰｺｰﾄﾞ
  NSKY_RcvData.ErrCode = Mid$(RTmp, 5, 2)
  '受信SUMの代入
  NSKY_RcvData.Sum = Mid$(RTmp, CInt(Val("&H" + NSKY_RcvData.Length)) * 2 - 1, 2)
 Else
  Com_NSKY_AT = -2
  GoTo EXXD
 End If
 '送信処理結果の確認
 'If (NSKY_RcvData.ErrCode = "00") And (NSKY_SndData.CommandMode = NSKY_RcvData.CommandMode) Then
 If (NSKY_RcvData.ErrCode = "00") And (SendCommand = NSKY_RcvData.CommandMode) Then
  '送信処理 正常時
  Com_NSKY_AT = 1
 Else
  '送信処理 異常時
  Com_NSKY_AT = -3
 End If
EXXD:
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_Com_NSKY_AT:
 Com_NSKY_AT = -4
 GoTo EXXD

End Function
Private Function Com_NSKY_MC() As Integer
'*************************************************
'機能説明：コマンド(13)の処理
'種類　　：関数
'引数　　：送信データ
'戻り値　：1→正常　-1→送信異常　-2→受信異常
'*************************************************
Dim i As Integer
Dim STmp As String
Dim RTmp As String
Dim Xer As Boolean

Dim SendCommand As String

 '戻り値の初期化
 Com_NSKY_MC = 0
 'エラー処理の設定
 On Error GoTo Ers_Com_NSKY_MC
 '受信待ちの場合は、送信せずに受信処理へ移行する
 If (NSKY_RcvWaitTimer > 0) Then
  Xer = True
  GoTo Rcv
 End If
 '送信データの作成
 'STmp = NSKY_SndData.CommandMode
 'STmp = STmp + NSKY_SndData.Length
 'STmp = STmp + NSKY_SndData.D(0)
 'STmp = STmp + NSKY_SndData.D(1)
 
 STmp = "130401"
 SendCommand = "13"
 NSKY_SndData.Length = "04"
 
 '送信処理の実行：8 \ 2は、文字数からバイト数へ変換
 'Xer = NSKY_Snd_Com(STmp, 8 \ 2)
 Xer = NSKY_Snd_Com(STmp, 6 \ 2)
Rcv:
 '送信結果の確認
 If (Xer = True) Then
  '受信処理
  #If (UseApiSio = True) Then
   RTmp = NSKY_Rcv_Com_API()
  #Else
   RTmp = NSKY_Rcv_Com()
  #End If
 Else
  '送信処理 異常時
  Com_NSKY_MC = -1
  GoTo EXXD
 End If
 '受信ﾃﾞｰﾀの解析
 If (RTmp <> "") Then
  'コマンドへの代入
  NSKY_RcvData.CommandMode = Left$(RTmp, 2)
  '受信ﾃﾞｰﾀ長
  NSKY_RcvData.Length = Mid$(RTmp, 3, 2)
  '伝送ｴﾗｰｺｰﾄﾞ
  NSKY_RcvData.ErrCode = Mid$(RTmp, 5, 2)
  '受信SUMの代入
  NSKY_RcvData.Sum = Mid$(RTmp, CInt(Val("&H" + NSKY_RcvData.Length)) * 2 - 1, 2)
 Else
  Com_NSKY_MC = -2
  GoTo EXXD
 End If
 '送信処理結果の確認
 'If (NSKY_RcvData.ErrCode = "00") And (NSKY_SndData.CommandMode = NSKY_RcvData.CommandMode) Then
 If (NSKY_RcvData.ErrCode = "00") And (SendCommand = NSKY_RcvData.CommandMode) Then
  '送信処理 正常時
  Com_NSKY_MC = 1
 Else
  '送信処理 異常時
  Com_NSKY_MC = -3
 End If
EXXD:
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_Com_NSKY_MC:
 Com_NSKY_MC = -4
 GoTo EXXD

End Function
Private Function Com_NSKY_TQ() As Integer
'*************************************************
'機能説明：Ｔコマンドの処理
'種類　　：関数
'引数　　：送信データ
'戻り値　：1→正常　-1→送信異常　-2→受信異常
'*************************************************
Dim i As Integer
Dim j As Integer
Dim STmp As String
Dim RTmp As String
Dim OpTmp As String
Dim Rcv_Len As Integer
Dim OpcLen As Integer
Dim Xer As Integer
Dim Ret As Boolean

Dim SendCommand As String
Dim TempLen As String

 '戻り値の初期化
 Xer = 0
 'エラー処理の設定
 On Error GoTo Ers_Com_NSKY_TQ
 '受信待ちの場合は、送信せずに受信処理へ移行する
 If (NSKY_RcvWaitTimer > 0) Then
  Ret = True
  GoTo Rcv
 End If
 '製品への送信OPの作成
 OpTmp = ""
 'ﾌｨｰﾙﾄﾞﾃﾞｰﾀの設定:ﾌｨｰﾙﾄﾞNo43は予備→常時ﾃﾞｰﾀ無し(空白)に設定されている
 For i = 1 To 42
  If (Trim(NSKY_SndData.D(i - 1)) <> "") Then
   OpTmp = OpTmp + NSKY_SndData.D(i - 1)
  Else
   '有効なﾌｨｰﾙﾄﾞﾃﾞｰﾀ数
   i = i - 1
   '設定終了
   Exit For
  End If
 Next i
 '送信ﾃﾞｰﾀ(ﾌｨｰﾙﾄﾞﾃﾞｰﾀ)数の算出:
 OpcLen = i
 '送信ﾃﾞｰﾀ長の確認：7は、[ｺﾏﾝﾄﾞ]+[ﾃﾞｰﾀ長]+[ﾊﾟﾗﾒｰﾀ]+[OP-H0]+[OP-H1]+[OP-BCC]+[ｺﾏﾝﾄﾞBCC]の合計ﾃﾞｰﾀ数
 'If (OpcLen > 0) And ((CInt(Val(NSKY_SndData.Length)) - 7) = OpcLen) Then
 If (OpcLen > 0) And ((CInt(Val(NSKY_SndData.Length)) - 4) = OpcLen) Then
  '送信ﾃﾞｰﾀの作成
  STmp = NSKY_SndData.OPCode              'ｵﾍﾟﾚｰｼｮﾝｺｰﾄﾞ[Opc]
  STmp = STmp + Trim(OpTmp)               'ﾌｨｰﾙﾄﾞﾃﾞｰﾀ[D00]-[D??]
  'STmp = Trim(NSKY_SndData.Header) + STmp '送信ﾍｯﾀﾞｰ[H0]･[H1]

  TempLen = Right$("00" + Hex$(NSKY_SndData.Length), 2)
  STmp = "C0" + TempLen + STmp '送信ﾍｯﾀﾞｰ[H0]･[H1]

  'OPCのSUM算出
  NSKY_SndData.OpcSum = NSKY_Sum(STmp, Len(STmp))
  STmp = STmp + NSKY_SndData.OpcSum
  'ﾊﾟﾗﾒｰﾀ[送信ﾓｰﾄﾞ]を連続送信に設定
  STmp = "00" + STmp
  'ﾃﾞｰﾀ長の設定：+3は、[ｺﾏﾝﾄﾞ]+[ﾃﾞｰﾀ長]+[送信ﾃﾞｰﾀ全体のSum値] 各1ﾊﾞｲﾄ
  'NSKY_SndData.Length = Right$("00" + Hex$((Len(STmp) \ 2) + 3), 2)
  NSKY_SndData.Length = Right$("00" + Hex$((Len(STmp) \ 2) + 3), 2)
  STmp = NSKY_SndData.Length + STmp
  
  'STmp = NSKY_SndData.CommandMode + STmp
  
  STmp = "10" + STmp
  SendCommand = "10"

  '送信処理の実行：Len(Trim(STmp)) \ 2は、文字数からバイト数へ変換
  j = Len(Trim(STmp)) \ 2
  Ret = NSKY_Snd_Com(STmp, j)
Rcv:
  '送信結果の確認
  If (Ret = True) Then
   '受信処理
  #If (UseApiSio = True) Then
   RTmp = NSKY_Rcv_Com_API()
  #Else
   RTmp = NSKY_Rcv_Com()
  #End If
  Else
   '送信処理 異常終了
   Xer = -1
   '受信ﾃﾞｰﾀの消去
   RTmp = ""
  End If
  '受信ﾃﾞｰﾀの解析
  If (RTmp <> "") Then
   'コマンドへの代入
   NSKY_RcvData.CommandMode = Left$(RTmp, 2)
   '受信ﾃﾞｰﾀ長
   NSKY_RcvData.Length = Mid$(RTmp, 3, 2)
   '通信ｴﾗｰｺｰﾄﾞ
   NSKY_RcvData.ErrCode = Mid$(RTmp, 5, 2)
   '受信FCCの代入
   NSKY_RcvData.Sum = Mid$(RTmp, 7, 2)
  Else
   Xer = -2
   GoTo EXXD
  End If
 Else
  '送信処理　異常終了
  Xer = -1
 End If
EXXD:
 '送信処理結果の確認
 'If (NSKY_RcvData.ErrCode = "00") And (Xer = 0) And (NSKY_SndData.CommandMode = NSKY_RcvData.CommandMode) Then
 If (NSKY_RcvData.ErrCode = "00") And (Xer = 0) And (SendCommand = NSKY_RcvData.CommandMode) Then
  '送信処理 正常終了
  Com_NSKY_TQ = 1
 ElseIf (Xer = 0) Then
  '送受信処理 異常ｺｰﾄﾞあり
  Com_NSKY_TQ = -3
 Else
  '送信処理　異常終了
  Com_NSKY_TQ = Xer
 End If
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_Com_NSKY_TQ:
 Xer = -4
 Resume Next

End Function
Private Function Com_NSKY_RQ() As Integer
'*************************************************
'機能説明：Ｒコマンドの処理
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
Dim Xer As Integer
Dim Ret As Boolean

Dim SendCommand As String

 '戻り値の初期化
 Xer = 0
 'エラー処理の設定
 On Error GoTo Ers_Com_NSKY_RQ
 '受信待ちの場合は、送信せずに受信処理へ移行する
 If (NSKY_RcvWaitTimer > 0) Then
  Ret = True
  GoTo Rcv
 End If
 '送信データの作成
 'STmp = NSKY_SndData.CommandMode
 
 STmp = "0504"
 SendCommand = "05"
 
 'STmp = STmp + NSKY_SndData.Length
 NSKY_SndData.Length = "04"
 STmp = STmp + NSKY_SndData.OPCode
 '送信処理の実行：6 \ 2は、文字数からバイト数へ変換
 Ret = NSKY_Snd_Com(STmp, 6 \ 2)
 'Ret = NSKY_Snd_Com(STmp, 8 \ 2)
 '送信結果の確認
Rcv:
 If (Ret = True) Then
  '受信処理
  #If (UseApiSio = True) Then
   RTmp = NSKY_Rcv_Com_API()
  #Else
   RTmp = NSKY_Rcv_Com()
  #End If
 Else
  '送信処理 異常時
  Xer = -1
  GoTo EXXD
 End If
 '受信ﾃﾞｰﾀの解析
 If (RTmp <> "") Then
  '受信ｺﾏﾝﾄﾞの代入
  NSKY_RcvData.CommandMode = Left$(RTmp, 2)
  '受信ﾃﾞｰﾀ長
  NSKY_RcvData.Length = Trim(Format(Val("&H" + Mid$(RTmp, 3, 2)), "00"))
  '通信ｴﾗｰｺｰﾄﾞ
  NSKY_RcvData.ErrCode = Mid$(RTmp, 5, 2)
  '[H0][H1]
  NSKY_RcvData.Header = Mid$(RTmp, 7, 4)
  'OP部
  NSKY_RcvData.OPCode = Mid$(RTmp, 11, 2)
  '受信ﾃﾞｰﾀ:-4は、[受信ｺﾏﾝﾄﾞ][受信ﾃﾞｰﾀ長][通信ｴﾗｰｺｰﾄﾞ][H0][H1][OP部][受信FCC] 各1ﾊﾞｲﾄ
  Ret = DividerForNSky(NSKY_RcvData.D(), Mid$(RTmp, 13, (CInt(Val(NSKY_RcvData.Length)) - 7) * 2), 2)
  '受信FCCの代入
  NSKY_RcvData.Sum = Mid$(RTmp, CInt(Val(NSKY_RcvData.Length)) * 2 - 1, 2)
 Else
  Xer = -2
  GoTo EXXD
 End If
EXXD:
 '送信処理結果の確認
 'If (NSKY_RcvData.ErrCode = "00") And (Xer = 0) And (NSKY_SndData.CommandMode = NSKY_RcvData.CommandMode) Then
 If (NSKY_RcvData.ErrCode = "00") And (Xer = 0) And (SendCommand = NSKY_RcvData.CommandMode) Then
  '送信処理 正常終了
  Com_NSKY_RQ = 1
 ElseIf (Xer = 0) Then
  '送受信処理 異常ｺｰﾄﾞあり
  Com_NSKY_RQ = -3
 Else
  '送信処理　異常終了
  Com_NSKY_RQ = Xer
 End If
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_Com_NSKY_RQ:
 Xer = -4
 Resume Next

End Function
Friend Function NSKY_Snd_VInit(ByRef VData As NSKY_Snd_FORMAT) As Boolean
'*************************************************
'機能説明：新伝送ﾁｪｯｶｰ通信(送信)用変数の初期化
'種類　　：関数
'引数　　：VData　送信用変数
'戻り値　：初期設定値
'*************************************************
Dim i As Integer

 'エラー処理の設定
 On Error GoTo Ers_NSKY_Snd_VInit
 '変数の初期化
 VData.CommandMode = "  "
 VData.Header = "       "
 VData.Length = "  "
 VData.OPCode = "  "
 For i = 0 To 41
  VData.D(i) = "  "
 Next i
EXXD:
 '戻り値の設定
 NSKY_Snd_VInit = True
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_NSKY_Snd_VInit:
 Resume Next

End Function
Friend Function NSKY_Rcv_VInit(ByRef VData As NSKY_Rcv_FORMAT) As Boolean
'*************************************************
'機能説明：新伝送ﾁｪｯｶｰ通信(受信)用変数の初期化
'種類　　：関数
'引数　　：VData　受信用変数
'戻り値　：初期設定値
'*************************************************
Dim i As Integer

 'エラー処理の設定
 On Error GoTo Ers_NSKY_Rcv_VInit
 '変数の初期設定
 VData.CommandMode = "  "
 VData.Header = "       "
 VData.Length = "  "
 VData.OPCode = "  "
 VData.ErrCode = "  "
 For i = 0 To 41
  VData.D(i) = "  "
 Next i
EXXD:
 '戻り値の設定
 NSKY_Rcv_VInit = True
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_NSKY_Rcv_VInit:
 Resume Next

End Function
Public Function DividerForNSky(ByRef STmp As Variant, ByVal Tmp As String, ByVal CutLen As Integer) As Boolean
'*************************************************
'機能説明：ﾃﾞｰﾀの配列分配
'種類　　：関数
'引数　　：
'戻り値　：無
'*************************************************
Dim i As Integer
Dim j As Integer
Dim Xer As Boolean

Dim str1 As String

 '戻り値の初期設定
 Xer = True
 'エラー処理の設定
 On Error GoTo Ers_DividerForNSky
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
 DividerForNSky = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_DividerForNSky:
 Xer = False
 Resume Next

End Function
Public Function NSKY_APISIO_Close() As Long
'*************************************************
'機能説明：RS232Cﾎﾟｰﾄのｸﾛｰｽﾞ処理
'種類　　：関数
'引数　　：無
'戻り値　：True 正常  False 異常
'*************************************************

 'エラー処理の設定
 On Error GoTo Ers_NSKY_APISIO_Close
 '
 #If (UseApiSio = True) Then
  If (hDevice > 0) Then
   NSKY_APISIO_Close = SioClose(hDevice)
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
Ers_NSKY_APISIO_Close:
 Resume Next

End Function
Public Function JointForNsky(ByVal STmp As Variant, ByRef Tmp As String)
'*************************************************
'機能説明：ﾃﾞｰﾀの再結合処理
'種類　　：関数
'引数　　：STmp→結合前（配列変数）
'　　　　　Tmp→出力先（String型）
'戻り値　：無
'*************************************************
Dim i As Integer
Dim JTmp As String
Dim Xer As Boolean

 '戻り値の初期設定
 Xer = True
 'エラー処理の設定
 On Error GoTo Ers_JointForNsky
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
 '戻り値の設定
 JointForNsky = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_JointForNsky:
 Xer = False
 Resume Next

End Function

Private Function NSKY_Rcv_Com_API() As String
'*************************************************
'機能説明：ＨＦＣチェッカーの受信処理（メイン）
'種類　　：関数
'引数　　：無
'戻り値　：ＨＦＣチェッカーからの受信データ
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

 On Error GoTo Ers_NSKY_Rcv_Com_API

 If (Trim(NSky_RcvDTmp) <> "") And (NSKY_RcvWaitTimer > 0) Then
 Else
  RTmp = ""
 End If

 RcvCrCode = False

 #If (SIO_BINARY_COM = True) Then
  ReDim Checker_Rcv_Data(0 To NSKYData_Max - 1)
 #End If

Rcv:
 Do
  DoEvents

   lpStatus.dwDelimiterCode = CLng(SIO_DELIMITER) Or CLng(&HD)
   Rcv_D_Len = 0
   dwRet = SioStatus(hDevice, lpStatus)
   Rcv_D_Len = lpStatus.dwDelimiterLength

 Loop Until ((NSKY_RcvWaitTimer = 0) Or (Rcv_D_Len > 0))

 If (Rcv_D_Len > 0&) Then
  #If (SIO_BINARY_COM = True) And (UseApiSio = True) Then

   dwRet = SioRead(hDevice, lpStatus.dwDelimiterCode, Rcv_D_Len, 50&, Checker_Rcv_Data(0))

   If (dwRet = True) Then
    For i = 1 To Rcv_D_Len
     RTmp = RTmp + ChrB$(Checker_Rcv_Data(i - 1))
    Next i
    RTmp = StrConv(RTmp, vbUnicode)
   End If

  #ElseIf (UseApiSio = True) Then

   CheckerRcvData = Space(NSKYData_Max)
   dwRet = SioRead(hDevice, lpStatus.dwDelimiterCode, Rcv_D_Len, 50&, CheckerRcvData)
   RTmp = CheckerRcvData

  #End If

 Else
  Xer = False
  RTmp = ""
 End If

EXXD:
 NSKY_Rcv_Com_API = RTmp
 Data_Rcv = RTmp
 NSKY_RcvData.Length = Format(Rcv_D_Len, "0")

 If (Xer = True) Then
  NSKY_RcvWaitTimer = 0
 Else
 End If

 On Error GoTo 0

 Exit Function

Ers_NSKY_Rcv_Com_API:
 Xer = False
 Resume Next

End Function

