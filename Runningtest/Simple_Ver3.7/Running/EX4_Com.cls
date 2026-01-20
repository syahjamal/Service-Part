VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "EX4_Com"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit                      'このステートメントを記述した場合、変数は、
                                     'Dim、Private、Public、ReDim、Static などの
                                     '各ステートメントで明示的に宣言する必要があります。
                                     '宣言されていない変数名を使うと、コンパイル時にエラーが発生します。
Const Ex4Data_Max = 100

Public TimerResetReq As Boolean
Public EX4_RcvWaitTimer As Long
Public EX4_InitialFlg As Boolean
                                    'クラス モジュール内の Public 変数は、クラスの特定インスタンスへの参照を含む
                                    'オブジェクト変数を持っている場合にのみ、外部からアクセスが可能です。
Dim hDevice As Long
Dim Data_Snd As String            '送信データ
Dim Data_Rcv As String            '受信データ
Dim Ex4_SndData As EX4_Snd_FORMAT '送信データ（解析済み）
Dim Ex4_RcvData As EX4_Rcv_FORMAT '受信データ（解析済み）
Dim Ex4_RcvDTmp As String         '受信データ（受信途中経過）
Public Function EX4_APISIO_Initilize(ByRef Rs_Chanel As Long, ByRef Rs232cPa As Variant) As Boolean
'*************************************************
'機能説明：ＲＳ２３２Ｃの初期化
'種類　　：関数
'引数　　：
'戻り値　：処理結果　1:正常　0:未実行　-1:異常
'*************************************************

'*************************************************
'function illustration：EX4 checker initialize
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
 'Setting of Chanel 2 = For EX4 Checker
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
  EX4_APISIO_Initilize = False
  '初期化完了ﾌﾗｸﾞを未完了に設定
  EX4_InitialFlg = False
  '異常表示
  Call MsgBox("Don't Initialize RS232C Port of EX4 Checker!!", vbCritical, "Message Box - EX4_APISIO_Initilize")
 Else
  '正常時の設定
  EX4_APISIO_Initilize = True
  '初期化完了ﾌﾗｸﾞを完了に設定
  EX4_InitialFlg = True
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
'備考：ユーザー定義型や固定長の文字列型は、ｸﾗｽﾓｼﾞｭｰﾙのPublicﾒﾝﾊﾞｰのﾃﾞｰﾀ型として宣言することはできません。→Friendﾒﾝﾊﾞｰに変更
Friend Function EX4_Com_Main(ByRef STmp As EX4_Snd_FORMAT) As Ex4_Ack_Format
'*************************************************
'機能説明：ＥＸ４チェッカー送受信処理
'種類　　：関数
'引数　　：送信モード，送信データ長，送信データ
'戻り値　：処理結果　1:正常　0:未実行　-1:異常
'*************************************************

'*************************************************
'function illustration：EX4 checker communication(main program)
'type　　             ：function
'parameter            ：STmp(Ex4_Snd_Format)
'return　             ：Ex4_Ack_Format
'*************************************************

Dim i As Integer
Dim CmdTmp As String
Dim Xer As Boolean
Dim EX4_SndDataBak As EX4_Snd_FORMAT
Dim EX4_RcvDataBak As EX4_Rcv_FORMAT
Dim DSndBak As String
Dim DRcvBak As String

Dim WaitCount As Long   '061018追加

 '戻り値の初期設定
 Xer = True
 'エラー処理の設定
 On Error GoTo Ers_EX4_Com_Main
 'ﾃﾞｰﾀがない場合 又は RS232Cの初期化が未完了の場合は、未実行とする
 If (Trim(STmp.CommandMode) = "") Or (EX4_InitialFlg = False) Then
  EX4_Com_Main.Com_Result = False
  EX4_Com_Main.ErrCode = -1
  GoTo EXXD
 End If
 '送信データのコピー作成
 Ex4_SndData = STmp
 '受信ﾃﾞｰﾀの初期化
 '毎回、必ず実行すること
 Xer = EX4_Rcv_VInit(Ex4_RcvData)
 '送信処理の分岐
 i = 0
 CmdTmp = Ex4_SndData.CommandMode
 Select Case CmdTmp
  Case "I "
   i = Com_EX4_I()
  Case "C1"
   i = Com_EX4_C()
  Case "C2"
   i = Com_EX4_C()
  Case "C3"
   i = Com_EX4_C()
  Case "S "
   'Sｺﾏﾝﾄﾞ単独送信
   i = Com_EX4_S(0)
   '061025追加 Sｺﾏﾝﾄﾞ再送、R1ｺﾏﾝﾄﾞ送信待ちの起点として追加
   GetTickCount_R1S_OLD = GetTickCount
   GetTickCount_R1R1_OLD = GetTickCount
  Case "R2"
   i = Com_EX4_R()
  Case "R1"
   'Sｺﾏﾝﾄﾞ付属送信
   'i = Com_EX4_S(1)
   
   '060725 Sｺﾏﾝﾄﾞをいちど送信したら一定時間はSｺﾏﾝﾄﾞ再送せずR1ｺﾏﾝﾄﾞ送信
   '061106 061109 待ち時間変更
   If (GetTickCount - GetTickCount_R1S_OLD > 800) Then
    i = Com_EX4_S(1)
    GetTickCount_R1S_OLD = GetTickCount
    '061109 Sleep関数追加
    Sleep (200)
   Else
    i = 1
   End If
   
   '061018 R1ｺﾏﾝﾄﾞをいちど送信したら次のR1ｺﾏﾝﾄﾞ送信まで待ち時間をとる
   Do
    WaitCount = GetTickCount - GetTickCount_R1R1_OLD
   Loop Until (WaitCount >= 500)
   GetTickCount_R1R1_OLD = GetTickCount
   
   'Sｺﾏﾝﾄﾞが正常終了ならば、引き続きRｺﾏﾝﾄﾞを送信する
   If (i = 1) Then
    '不要ﾃﾞｰﾀの消去
    Xer = EX4_Rcv_VInit(Ex4_RcvData)
    
    '060710 Sleep関数追加
    'Sleep (500)
    
    '受信待ちﾀｲﾏの初期化を再許可する
    TimerResetReq = True
    Do
     DoEvents
     i = Com_EX4_R()
    Loop Until (i = 1) Or (EX4_RcvWaitTimer = 0)
   Else
    'Sｺﾏﾝﾄﾞで異常が発生した場合、i<>0となるので
    'ここでは特にiの値を変更しない。
    'i = -1
   End If
  Case "T1"
   'Tｺﾏﾝﾄﾞ送信
   i = Com_EX4_T()
   'Tｺﾏﾝﾄﾞが正常終了ならば、引き続きSｺﾏﾝﾄﾞを送信する
   If (i = 1) Then
    EX4_SndDataBak = Ex4_SndData
    EX4_RcvDataBak = Ex4_RcvData
    DSndBak = Data_Snd
    DRcvBak = Data_Rcv
    
    '060710 Sleep関数追加
    Sleep (200)
    
    '受信待ちﾀｲﾏの初期化を再許可する
    TimerResetReq = True
    '不要ﾃﾞｰﾀの消去
    Xer = EX4_Rcv_VInit(Ex4_RcvData)
    'Sｺﾏﾝﾄﾞ送信
    Do
     DoEvents
     'Sｺﾏﾝﾄﾞ付属送信
     i = Com_EX4_S(1)
    Loop Until (i = 1) Or (EX4_RcvWaitTimer = 0)
    '不要ﾃﾞｰﾀの消去
    Xer = EX4_Rcv_VInit(Ex4_RcvData)
    'Sｺﾏﾝﾄﾞが正常終了ならば、Tｺﾏﾝﾄﾞの処理結果に戻す
    If (i = 1) Then
     Ex4_SndData = EX4_SndDataBak
     Ex4_RcvData = EX4_RcvDataBak
     Data_Rcv = DRcvBak
     Data_Snd = DSndBak
    End If
    '061025追加 Sｺﾏﾝﾄﾞ再送、R1ｺﾏﾝﾄﾞ送信待ちの起点として追加
    GetTickCount_R1S_OLD = GetTickCount
    GetTickCount_R1R1_OLD = GetTickCount
   End If
  Case "T2"
   i = Com_EX4_T()
  Case "T4"
   i = Com_EX4_T()
  Case "DW"     '050811 ダイレクトダウンロード
 
 
 End Select
 '戻り値の設定
 EX4_Com_Main.Ana_SndData = Ex4_SndData
 EX4_Com_Main.Data_Snd = Data_Snd
 EX4_Com_Main.Ana_RcvData = Ex4_RcvData
 EX4_Com_Main.Data_Rcv = Data_Rcv
 If (i = 1) And (Xer = True) Then
  '正常時
  EX4_Com_Main.Com_Result = True
  EX4_Com_Main.ErrCode = 0
 Else
  '異常時
  EX4_Com_Main.Com_Result = False
  EX4_Com_Main.ErrCode = i
 End If
EXXD:
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_EX4_Com_Main:
 i = -4
 Xer = False
 Resume Next

End Function
Private Function EX4_FCC(TmpS As String, TmpLen As Integer) As String
'*************************************************
'機能説明：ＥＸ４チェッカーのＦＣＣの算出
'種類　　：関数
'引数　　：送信データ
'戻り値　：ＱＡチェッカーからの受信データ
'*************************************************

'*************************************************
'function illustration：calculation EX4 checker FCC
'type　　             ：function
'parameter            ：TmpS,TmpLen
'return　             ：FCC
'*************************************************

Dim i As Integer
Dim Data_Sum As Integer
Dim D_Sum As String
Dim Xer As String

 'エラー処理の設定
 On Error GoTo Ers_EX4_FCC
 '戻り値の初期化
 Xer = ""
 'FCC計算処理
 Data_Sum = 0
 If (TmpLen <= 0) Then
  TmpLen = Len(Trim(TmpS))
 End If
 For i = 1 To TmpLen
  Data_Sum = Data_Sum + Asc(Mid$(TmpS, i, 1))
 Next i
 Data_Sum = (Not Data_Sum) Mod 256
 Xer = Right$("00" + Trim(Hex$(Data_Sum)), 2)
EXXD:
 '戻り値の設定
 EX4_FCC = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_EX4_FCC:
 Xer = ""
 GoTo EXXD

End Function
Private Function EX4_Snd_Com(ByRef STmp As String, OpcLen As Integer) As Boolean
'*************************************************
'機能説明：ＥＸ４チェッカーの送信処理（メイン）
'種類　　：関数
'引数　　：STmp 送信ﾃﾞｰﾀ
'　　　　　OpcLen 送信ﾃﾞｰﾀ長(1文字[4ﾋﾞｯﾄ]単位　CMD～D41[FCCの手前まで])
'戻り値　：1→正常　-1→送信異常
'備考　　：OpcLenを1文字単位にしているのは、ｺﾏﾝﾄﾞ長が
'　　　　　1文字の場合もあるため
'*************************************************

'*************************************************
'function illustration：data sending to EX4 checker(main program)
'type　　             ：function
'parameter            ：STmp,OpcLen
'return　             ：true:normality,false:abnormality
'*************************************************

Dim i As Integer
Dim dwRet As Boolean
Dim lpStatus As SIOSTA
Dim Checker_Snd_Data() As Byte
Dim FCC As String
Dim Xer As Boolean
Dim STmpVa As Variant

 Xer = True
 'エラー処理の設定
 On Error GoTo Ers_EX4_Snd_Com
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
Snd:
 '送信ﾃﾞｰﾀの再設定
 STmp = Left$(STmp, OpcLen)
 'FCCの計算
 FCC = EX4_FCC(STmp, OpcLen)
 '+2：FCCの文字数(1ﾊﾞｲﾄ→16進数で2桁)
 OpcLen = OpcLen + 2
 Ex4_SndData.FCC = FCC
 '送信ﾃﾞｰﾀにFCC+ｷｬﾘｯｼﾞﾘﾀｰﾝを追加
 STmp = Trim(STmp) + Trim(FCC) + Chr$(&HD)
 'データ長：+1は、ｷｬﾘｯｼﾞﾘﾀｰﾝの文字数
 OpcLen = OpcLen + 1
 '送信ﾃﾞｰﾀを保存
 Data_Snd = STmp
 'バイト配列の再設定
 #If (SIO_BINARY_COM = True) Then
  'バイナリ データは可変長バイト (Byte) 配列としてバッファに格納する必要があります。
  ReDim Checker_Snd_Data(0 To OpcLen - 1)
 #End If
 'EX4_SndData.Lengthは、ｺﾏﾝﾄﾞ又は[OP]～[D42]までのﾃﾞｰﾀ長を
 '示しており、全ｺﾏﾝﾄﾞ(ﾁｪｯｶｰ用ｺﾏﾝﾄﾞ+製品用ｺﾏﾝﾄﾞ)のﾃﾞｰﾀ長と
 '等しくないため、ここでは全ｺﾏﾝﾄﾞ長=Len(Trim(STmp))を使用する。
 If (Len(Trim(STmp)) = OpcLen) Then
  #If (SIO_BINARY_COM = True) And (UseApiSio = True) Then
   'バイナリーデータへ変換
   STmp = StrConv(STmp, vbFromUnicode)
   For i = 1 To OpcLen
    'AscB関数：指定した文字列内にある先頭の文字の文字コードを返す変換関数
    Checker_Snd_Data(i - 1) = AscB(MidB$(STmp, i, 1))
   Next i
   STmp = StrConv(STmp, vbUnicode)
   'RS232Cへの出力処理
   dwRet = SioWrite(hDevice, lpStatus.dwDelimiterCode, OpcLen, 50&, Checker_Snd_Data(0))
  #ElseIf (UseApiSio = True) Then
   'RS232Cへの出力処理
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
 '戻り値の設定
 If (Xer = True) Then
  '正常時の設定
  EX4_Snd_Com = True
  If (TimerResetReq = True) Then
   '受信待ちﾀｲﾏｰ値の設定(500ms)
   EX4_RcvWaitTimer = 6
   TimerResetReq = False
  End If
 Else
  '異常時の設定
  EX4_Snd_Com = False
 End If
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理
Ers_EX4_Snd_Com:
 Xer = False
 Resume Next

End Function
Private Function EX4_Rcv_Com() As String
'*************************************************
'機能説明：ＥＸ４チェッカーの受信処理（メイン）
'種類　　：関数
'引数　　：無
'戻り値　：ＥＸ４チェッカーからの受信データ
'*************************************************

'*************************************************
'function illustration：recieving data from EX4 checker (main program)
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

 On Error GoTo Ers_EX4_Rcv_Com

 'If (Trim(Ex4_RcvDTmp) <> "") And (EX4_RcvWaitTimer > 0) Then
 ' RTmp = Ex4_RcvDTmp
 'Else
  RTmp = ""
 'End If

 RcvCrCode = False
 
#If (SIO_BINARY_COM = True) Then

  ReDim Checker_Rcv_Data(0 To Ex4Data_Max - 1)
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
   Loop Until ((EX4_RcvWaitTimer = 0) Or (RcvCrCode = True))

   If (RcvCrCode = False) Then

    If (EX4_RcvWaitTimer > 0) Then
     'Ex4_RcvDTmp = RTrim(RTmp)
    Else
     Ex4_RcvDTmp = Space(Ex4Data_Max)
    End If

    Xer = False
    Rcv_D_Len = 0
    RTmp = ""

   Else

    Ex4_RcvDTmp = Space(Ex4Data_Max)
    Rcv_D_Len = Len(Trim(RTmp))

   End If

 Rs232cPort(hDevice).InBufferCount = 0

EXXD:
 EX4_Rcv_Com = RTmp
 Data_Rcv = RTmp
 Ex4_RcvData.Length = Format(Rcv_D_Len, "0")

 SMPLOG_RCV(SMPLOG_COUNTER) = RTmp

 If (Xer = True) Then
  EX4_RcvWaitTimer = 0
 Else
 End If

 On Error GoTo 0

 Exit Function

Ers_EX4_Rcv_Com:
 Xer = False
 Resume Next

End Function
Private Function Com_EX4_I() As Integer
'*************************************************
'機能説明：Ｉコマンドの処理
'種類　　：関数
'引数　　：送信データ
'戻り値　：1→正常　-1→送信異常　-2→受信異常
'*************************************************

'*************************************************
'function illustration：I command processing
'type　　             ：function
'parameter            ：nothing
'return　             ：1:normality,other:abnormality
'*************************************************

Dim i As Integer
Dim STmp As String
Dim RTmp As String
Dim Ret As Boolean
Dim Xer As Integer

 '戻り値の初期化
 Xer = 0
 'エラー処理の設定
 On Error GoTo Ers_Com_EX4_I
 '受信待ちの場合は、送信せずに受信処理へ移行する
 If (EX4_Com.EX4_RcvWaitTimer > 0) Then
  Ret = True
  GoTo Rcv
 End If
 '送信データの作成
 STmp = Trim(Ex4_SndData.CommandMode)
 '送信処理の実行
 Ret = EX4_Snd_Com(STmp, 1)
 '送信結果の確認
Rcv:
 If (Ret = True) Then

  '受信処理
  #If (UseApiSio = True) Then
   RTmp = EX4_Rcv_Com_API()
  #Else
   RTmp = EX4_Rcv_Com()
  #End If

 Else
  '送信処理 異常時
  Xer = -1
  GoTo EXXD
 End If
 '受信ﾃﾞｰﾀの保存
 Data_Rcv = RTmp
 '受信ﾃﾞｰﾀの解析
 If (RTmp <> "") Then
  '受信ｺﾏﾝﾄﾞの代入
  Ex4_RcvData.CommandMode = Left$(Left$(RTmp, 1) + Space$(2), 2)
  '受信FCCの代入
  Ex4_RcvData.FCC = Mid$(RTmp, 2, 2)
 Else
  '受信待ち
  Xer = -2
  GoTo EXXD
 End If
 '送信処理結果の確認
 If (Left$(Ex4_RcvData.CommandMode, 1) = "*") Then
  '送受信処理 正常時
  Xer = 1
 Else
  '送受信処理 異常時
  Xer = -3
 End If
EXXD:
 '戻り値の設定
 Com_EX4_I = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_Com_EX4_I:
 '送受信処理 異常時
 Xer = -4
 GoTo EXXD

End Function
Private Function Com_EX4_S(ByVal Mode As Integer) As Integer
'*************************************************
'機能説明：Ｉコマンドの処理
'種類　　：関数
'引数　　：Mode  0:通常 1:付属送信　その他:付属送信
'戻り値　：1→正常　-1→送信異常　-2→受信異常
'*************************************************

'*************************************************
'function illustration：S command processing
'type　　             ：function
'parameter            ：Mode
'return　             ：1:normality,other:abnormality
'*************************************************

Dim i As Integer
Dim STmp As String
Dim RTmp As String
Dim Ret As Boolean
Dim Xer As Integer

 '戻り値の初期設定
 Xer = 0
 'エラー処理の設定
 On Error GoTo Ers
 '受信待ちの場合は、送信せずに受信処理へ移行する
 If (EX4_Com.EX4_RcvWaitTimer > 0) Then
  Ret = True
  GoTo Rcv
 End If
 '送信データの作成
 If (Mode = 0) Then
  STmp = Trim(Ex4_SndData.CommandMode)
 Else
  STmp = "S"
 End If
 '送信処理の実行
 Ret = EX4_Snd_Com(STmp, 1)
Rcv:
 '送信結果の確認
 If (Ret = True) Then

  '受信処理
  #If (UseApiSio = True) Then
   RTmp = EX4_Rcv_Com_API()
  #Else
   RTmp = EX4_Rcv_Com()
  #End If

 Else
  '送信処理 異常時
  Xer = -1
  GoTo EXXD
 End If
 '受信ﾃﾞｰﾀの解析
 If (RTmp <> "") Then
  'Sｺﾏﾝﾄﾞ単独送信時のみ実行する
  '付属送信時は、本来の送信ｺﾏﾝﾄﾞ処理に影響を与えないように
  'Sｺﾏﾝﾄﾞ処理終了と同時にSｺﾏﾝﾄﾞ受信ﾃﾞｰﾀを破棄する。
  'ただし、送信処理結果のみ戻り値にて返信する。
  If (Mode <> 1) Then
   '受信ｺﾏﾝﾄﾞの代入
   Ex4_RcvData.CommandMode = Left$(RTmp, 1) + Space$(2)
   '受信FCCの代入
   Ex4_RcvData.FCC = Mid$(RTmp, 2, 2)
  End If
 Else
  Xer = -2
  GoTo EXXD
 End If
 '送信処理結果の確認
 'Sｺﾏﾝﾄﾞについては、単独送信と付属送信があるので、Ex4_RcvData.CommandMode="*"では
 '下記の部分で、付属送信時に異常(Xer=-3)になるため、Left$(RTmp, 1)="*"に変更する。
 If (Left$(RTmp, 1) = "*") Then
  '送信処理 正常時
  Xer = 1
 Else
  '送信処理 異常時
  Xer = -3
 End If
EXXD:
 '戻り値の設定
 Com_EX4_S = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function
 
'エラー処理ルーチン
Ers:
 Xer = -4
 GoTo EXXD
 
End Function
Private Function Com_EX4_C() As Integer
'*************************************************
'機能説明：Ｃコマンドの処理
'種類　　：関数
'引数　　：送信データ
'戻り値　：1→正常　-1→送信異常　-2→受信異常
'*************************************************

'*************************************************
'function illustration：C command processing
'type　　             ：function
'parameter            ：nothing
'return　             ：1:normality,other:abnormality
'*************************************************

Dim i As Integer
Dim STmp As String
Dim RTmp As String
Dim Ret As Boolean
Dim Xer As Integer

 '戻り値の初期化
 Xer = 0
 'エラー処理の設定
 On Error GoTo Ers
 '受信待ちの場合は、送信せずに受信処理へ移行する
 If (EX4_Com.EX4_RcvWaitTimer > 0) Then
  Ret = True
  GoTo Rcv
 End If
 '送信データの作成
 STmp = Trim(Ex4_SndData.CommandMode)
 '送信処理の実行
 Ret = EX4_Snd_Com(STmp, 2)
Rcv:
 '送信結果の確認
 If (Ret = True) Then

  '受信処理
  #If (UseApiSio = True) Then
   RTmp = EX4_Rcv_Com_API()
  #Else
   RTmp = EX4_Rcv_Com()
  #End If

 Else
  '送信処理 異常時
  Xer = -1
  GoTo EXXD
 End If
 '受信ﾃﾞｰﾀの解析
 If (RTmp <> "") Then
  'コマンドへの代入
  Ex4_RcvData.CommandMode = Left$(RTmp, 1) + Space$(2)
  '受信FCCの代入
  Ex4_RcvData.FCC = Mid$(RTmp, 2, 2)
 Else
  Xer = -2
  GoTo EXXD
 End If
 '送信処理結果の確認
 If (Left$(Ex4_RcvData.CommandMode, 1) = "*") Then
  '送信処理 正常時
  Xer = 1
 Else
  '送信処理 異常時
  Xer = -3
 End If
EXXD:
 '戻り値の設定
 Com_EX4_C = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers:
 Xer = -4
 GoTo EXXD

End Function
Private Function Com_EX4_T() As Integer
'*************************************************
'機能説明：Ｔコマンドの処理
'種類　　：関数
'引数　　：送信データ
'戻り値　：1→正常　-1→送信異常　-2→受信異常
'*************************************************

'*************************************************
'function illustration：T command processing
'type　　             ：function
'parameter            ：nothing
'return　             ：1:normality,other:abnormality
'*************************************************

Dim i As Integer
Dim j As Integer
Dim STmp As String
Dim RTmp As String
Dim OpTmp As String
Dim Rcv_Len As Integer
Dim OpcLen As Integer
Dim Ret As Boolean
Dim Xer As Integer

 'エラー処理の設定
 On Error GoTo Ers_Com_EX4_T
 '戻り値の初期化
 Xer = 0
 '受信待ちの場合は、送信せずに受信処理へ移行する
 If (EX4_Com.EX4_RcvWaitTimer > 0) Then
  Ret = True
  GoTo Rcv
 End If
 '製品への送信OPの作成(ﾌｨｰﾙﾄﾞ[D0]～[D**]：OPCは含まない)
 OpTmp = ""
 For i = 1 To 42
  If (Trim(Ex4_SndData.D(i - 1)) <> "") Then
   OpTmp = OpTmp + Ex4_SndData.D(i - 1)
  Else
   If (i = 1) Then
    '最初で発生した場合は、ﾃﾞｰﾀ無しと判断する
    i = 0
   End If
   Exit For
  End If
 Next i
 '送信ﾃﾞｰﾀが無い場合は実行しない
 '上記の部分で、i=Len(OpTmp)\2+1(+1：空白部分)となり、本来ならOpTmpの
 'ﾊﾞｲﾄ数はi-1となるが、次条件式のEx4_SndData.LengthにはOPCも含まれるので、
 '-1は実行しない。
 If Ex4_SndData.OPCode = "A3" Then
  OpcLen = 1
 Else
  OpcLen = i
 End If
 
 'ﾃﾞｰﾀ長による送信ﾃﾞｰﾀの確認：送信ﾃﾞｰﾀ生成処理ﾌﾟﾛｸﾞﾗﾑの異常検出
 If (OpcLen > 0) And (OpcLen = CInt(Val(Ex4_SndData.Length))) Then
 'If (OpcLen > 0) And (OpcLen = CInt(Val("&H" + Ex4_SndData.Length))) Then
 'If (OpcLen = CInt(Val(Ex4_SndData.Length))) Then
  'ﾍｯﾀﾞｰの設定
  Select Case Ex4_SndData.CommandMode
   Case "T1"
    '集中ﾎﾟｰﾄから送信する場合の設定
    If Sqdata(Step_Number).SND_T1HD = "" Then
     Ex4_SndData.Header = "FCFFFF08"
    Else
     Ex4_SndData.Header = Trim(Sqdata(Step_Number).SND_T1HD)
    End If
    
    'Ex4_SndData.Header = "FCFFFF08"
   Case "T2"
    'ﾘﾓｺﾝﾎﾟｰﾄから送信する場合の設定
    If Sqdata(Step_Number).SND_T2HD = "" Then
     Ex4_SndData.Header = "8080"
    Else
     Ex4_SndData.Header = Trim(Sqdata(Step_Number).SND_T2HD)
    End If
    
    'Ex4_SndData.Header = "8080    "
   Case "T3"
    'ﾘﾓｺﾝﾎﾟｰﾄから送信する場合の設定
    Ex4_SndData.Header = "8080    "
   Case "T4"
    'ﾘﾓｺﾝﾎﾟｰﾄから送信する場合の設定
    Ex4_SndData.Header = "00F0    "
  End Select
  '送信ﾃﾞｰﾀの作成
  '送信ｺﾏﾝﾄﾞ
  STmp = Trim(Ex4_SndData.CommandMode)
  'ﾍｯﾀﾞｰ
  STmp = STmp + Trim(Ex4_SndData.Header)
  'ﾃﾞｰﾀ長
  If (Ex4_SndData.CommandMode = "T1") Then
   'T1ｺﾏﾝﾄﾞ以外は実行ない
   STmp = STmp + Right$("00" + Hex$(CInt(Ex4_SndData.Length)), 2)
  End If
  'OPC
  If (Ex4_SndData.CommandMode <> "T3") Then
   STmp = STmp + Trim(Ex4_SndData.OPCode)
  End If
  'ﾌｨｰﾙﾄﾞﾃﾞｰﾀ
  STmp = STmp + Trim(OpTmp)
  'ﾃﾞｰﾀ長は1文字の場合があるのでﾊﾞｲﾄ数(2文字)単位に変換しない
  j = Len(Trim(STmp))
  '送信処理の実行
  Ret = EX4_Snd_Com(STmp, j)
 Else
  Ret = False
 End If
Rcv:
 '送信結果の確認
 If (Ret = True) Then

  '受信処理
  #If (UseApiSio = True) Then
   RTmp = EX4_Rcv_Com_API()
  #Else
   RTmp = EX4_Rcv_Com()
  #End If

 Else
  '送信処理 異常時
  Xer = -1
  GoTo EXXD
 End If
 '受信ﾃﾞｰﾀの解析
 If (RTmp <> "") Then
  'コマンドへの代入
  Ex4_RcvData.CommandMode = Left$(RTmp, 1) + Space$(2)
  '受信FCCの代入
  Ex4_RcvData.FCC = Mid$(RTmp, 2, 2)
 Else
  Xer = -2
  GoTo EXXD
 End If
 '送信処理結果の確認
 If (Trim(Ex4_RcvData.CommandMode) = "*") Then
  '送信処理 正常時
  Xer = 1
 Else
  '送信処理 異常時
  Xer = -3
 End If
EXXD:
 '戻り値の設定
 Com_EX4_T = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_Com_EX4_T:
 Xer = -4
 GoTo EXXD

End Function
Private Function Com_EX4_R() As Integer
'*************************************************
'機能説明：Ｒコマンドの処理
'種類　　：関数
'引数　　：
'戻り値　：1→正常　-1→送信異常　-2→受信異常
'*************************************************

'*************************************************
'function illustration：R command processing
'type　　             ：function
'parameter            ：nothing
'return　             ：1:normality,other:abnormality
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
 '受信待ちの場合は、送信せずに受信処理へ移行する
 If (EX4_Com.EX4_RcvWaitTimer > 0) Then
  Ret = True
  GoTo Rcv
 End If
 '送信データの作成
 STmp = Trim(Ex4_SndData.CommandMode)
 '送信処理の実行
 Ret = EX4_Snd_Com(STmp, 2)
Rcv:
 '送信結果の確認
 If (Ret = True) Then

  '受信処理
  #If (UseApiSio = True) Then
   RTmp = EX4_Rcv_Com_API()
  #Else
   RTmp = EX4_Rcv_Com()
  #End If

 Else
  '送信処理 異常時
  Xer = -1
  GoTo EXXD
 End If
 '受信ﾃﾞｰﾀの保存
 Data_Rcv = RTmp
 '受信ﾃﾞｰﾀの解析
 If (RTmp <> "") Then
  '受信ｺﾏﾝﾄﾞの代入
  Ex4_RcvData.CommandMode = Left$(RTmp, 2)
  '各受信ﾃﾞｰﾀの振り分け
  Select Case Ex4_RcvData.CommandMode
   Case "R1"
'   2007.6.22 EX4集中伝送で検査する機種(FVYP2800)でR1コマンド返信
'             データが照合処理されていないのを修正
'    If ModelBaseDB.ChekerFlg = 3 And ModelBaseDB.InOut = 2 Then
'     VRV_InOutOK = 1
'     GoTo EXXD
'    Else
'     'ﾃﾞｰﾀ長による受信ﾃﾞｰﾀの確認
'     i = CInt(Val(Ex4_RcvData.Length))
'     j = CInt(Val("&H" + Mid$(RTmp, 11, 2))) * 2
'     '-15：[Command:2]+[Header:10]+[BCC:2]+[ｷｬﾘｯｼﾞﾘﾀｰﾝ:1]
'     If (j = (i - 15)) And (i > 5) Then
'      'ﾍｯﾀﾞｰ
'      Ex4_RcvData.Header = Mid$(RTmp, 3, 8)
'      '受信ﾃﾞｰﾀ長：[OP]～[D**]
'      Ex4_RcvData.Length = Format(Val("&H" + Mid$(RTmp, 11, 2)), "0")
'      'ｵﾍﾟﾚｰｼｮﾝ
'      Ex4_RcvData.OPCode = Mid$(RTmp, 13, 2)
'      'ﾌｨｰﾙﾄﾞﾃﾞｰﾀ
'      Ret = DividerForEX4(Ex4_RcvData.D(), Mid$(RTmp, 15), 2)
'     Else
'      Xer = -2
'      '受信ﾃﾞｰﾀ長が異常時は、受信ﾃﾞｰﾀ なしに設定する。
'      Ex4_RcvData.Length = "0"
'     End If
'    End If
   
    If ModelBaseDB.ChekerFlg = 3 And ModelBaseDB.InOut = 2 Then
     VRV_InOutOK = 1
    End If
    'ﾃﾞｰﾀ長による受信ﾃﾞｰﾀの確認
    i = CInt(Val(Ex4_RcvData.Length))
    j = CInt(Val("&H" + Mid$(RTmp, 11, 2))) * 2
    '-15：[Command:2]+[Header:10]+[BCC:2]+[ｷｬﾘｯｼﾞﾘﾀｰﾝ:1]
    If (j = (i - 15)) And (i > 5) Then
     'ﾍｯﾀﾞｰ
     Ex4_RcvData.Header = Mid$(RTmp, 3, 8)
     '受信ﾃﾞｰﾀ長：[OP]～[D**]
     Ex4_RcvData.Length = Format(Val("&H" + Mid$(RTmp, 11, 2)), "0")
     'ｵﾍﾟﾚｰｼｮﾝ
     Ex4_RcvData.OPCode = Mid$(RTmp, 13, 2)
     'ﾌｨｰﾙﾄﾞﾃﾞｰﾀ
     Ret = DividerForEX4(Ex4_RcvData.D(), Mid$(RTmp, 15), 2)
    Else
     Xer = -2
     '受信ﾃﾞｰﾀ長が異常時は、受信ﾃﾞｰﾀ なしに設定する。
     Ex4_RcvData.Length = "0"
    End If
   Case "R2"
    Ex4_RcvData.Header = Mid$(RTmp, 3, 4)
    Ex4_RcvData.OPCode = Mid$(RTmp, 7, 2)
    Ret = DividerForEX4(Ex4_RcvData.D(), Mid$(RTmp, 9), 2)
   Case "R3"
    Ex4_RcvData.Header = Mid$(RTmp, 3, 4)
    Ret = DividerForEX4(Ex4_RcvData.D(), Mid$(RTmp, 7), 2)
   Case Else
    Xer = -2
  End Select
 Else
  Xer = -2
  GoTo EXXD
 End If
EXXD:
 '戻り値の設定
 Com_EX4_R = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers:
 Xer = -4
 GoTo EXXD

End Function
Friend Function EX4_Snd_VInit(ByRef VData As EX4_Snd_FORMAT) As Boolean
'*************************************************
'機能説明：EX4ﾁｪｯｶｰ通信(送信)用変数の初期化
'種類　　：関数
'引数　　：VData　送信用変数
'戻り値　：True 正常  False 異常
'　　　　　(参照渡し変数の変更による初期設定値)
'*************************************************

'*************************************************
'function illustration：intializing variable data for EX4 checker(sending data)
'type　　             ：function
'parameter            ：Vdata(Ex4_Snd_FORMAT)
'return　             ：true:normality,false:abnormality
'*************************************************

Dim i As Integer
Dim Xer As Boolean

 'エラー処理の設定
 On Error GoTo Ers_EX4_Snd_VInit
 '戻り値の初期化
 Xer = True
 '変数の初期設定
 VData.CommandMode = "  "
 VData.Header = "       "
 VData.Length = "  "
 VData.OPCode = "  "
 For i = 0 To 42
  VData.D(i) = Space(2)
 Next i
EXXD:
 '戻り値の設定
 EX4_Snd_VInit = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_EX4_Snd_VInit:
 Xer = False
 Resume Next

End Function
Friend Function EX4_Rcv_VInit(ByRef VData As EX4_Rcv_FORMAT) As Boolean
'*************************************************
'機能説明：EX4ﾁｪｯｶｰ通信(受信)用変数の初期化
'種類　　：関数
'引数　　：VData　受信用変数
'戻り値　：True 正常  False 異常
'　　　　　(参照渡し変数の変更による初期設定値)
'*************************************************

'*************************************************
'function illustration：intializing variable data for EX4 checker(receiving data)
'type　　             ：function
'parameter            ：Vdata(Ex4_Rcv_FORMAT)
'return　             ：true:normality,false:abnormality
'*************************************************

Dim i As Integer
Dim Xer As Boolean

 'エラー処理の設定
 On Error GoTo Ers_EX4_Rcv_VInit
 '戻り値の初期化
 Xer = True
 '初期化
 VData.CommandMode = "  "
 VData.Header = "       "
 VData.Length = "  "
 VData.OPCode = "  "
 For i = 0 To 42
  VData.D(i) = Space(2)
 Next i
EXXD:
 '戻り値の設定
 EX4_Rcv_VInit = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_EX4_Rcv_VInit:
 Xer = False
 Resume Next

End Function
Public Function EX4_APISIO_Close() As Long
'*************************************************
'機能説明：RS232Cﾎﾟｰﾄのｸﾛｰｽﾞ処理
'種類　　：関数
'引数　　：無
'戻り値　：True 正常  False 異常
'*************************************************

'*************************************************
'function illustration：closing of EX4 checker port
'type　　             ：function
'parameter            ：nothing
'return　             ：0:normality,other:abnormality
'*************************************************

Dim Xer As Long

 '戻り値の初期化
 Xer = 0
 'エラー処理の設定
 On Error GoTo Ers_EX4_APISIO_Close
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
  Call MsgBox("Don't Close RS232C Port of EX4 Checker!!", vbCritical, "Message Box - EX4_APISIO_Close")
 End If
EXXD:
 '戻り値の設定
 EX4_APISIO_Close = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_EX4_APISIO_Close:
 Xer = -1
 GoTo EXXD

End Function
Public Function DividerForEX4(ByRef STmp As Variant, ByVal Tmp As String, ByVal CutLen As Integer) As Boolean
'*************************************************
'機能説明：ﾃﾞｰﾀの配列分配
'種類　　：関数
'引数　　：
'戻り値　：無
'*************************************************

'*************************************************
'function illustration：EX4 data division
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
 On Error GoTo Ers_DividerForEX4
 '変数の初期化
 Erase STmp
 j = Len(Tmp) \ CutLen
 'STmp()の書式は、STmp(0)→OP部 STmp(1)～STmp(42)→ﾌｨｰﾙﾄﾞNo[D0]～[D41]となっているため、それを超えるﾃﾞｰﾀは無視する。
 If (j > 42) Then j = 42
 '分配処理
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
EXXD:
 '戻り値の設定
 DividerForEX4 = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_DividerForEX4:
 Xer = False
 Resume Next

End Function
Public Function JointForEX4(ByVal STmp As Variant, ByRef Tmp As String)
'*************************************************
'機能説明：ﾃﾞｰﾀの再結合処理
'種類　　：関数
'引数　　：STmp→結合前（配列変数）
'　　　　　Tmp→出力先（String型）
'戻り値　：無
'*************************************************

'*************************************************
'function illustration：EX4 data uniting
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
 On Error GoTo Ers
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
 JointForEX4 = Xer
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
Private Function EX4_Rcv_Com_API() As String
'*************************************************
'機能説明：ＥＸ４チェッカーの受信処理（メイン）
'種類　　：関数
'引数　　：無
'戻り値　：ＥＸ４チェッカーからの受信データ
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

 On Error GoTo Ers_EX4_Rcv_Com_API

 If (Trim(Ex4_RcvDTmp) <> "") And (EX4_RcvWaitTimer > 0) Then
 Else
  RTmp = ""
 End If

 RcvCrCode = False

 #If (SIO_BINARY_COM = True) Then
  ReDim Checker_Rcv_Data(0 To Ex4Data_Max - 1)
 #End If

Rcv:
 Do
  DoEvents

   lpStatus.dwDelimiterCode = CLng(SIO_DELIMITER) Or CLng(&HD)
   Rcv_D_Len = 0
   dwRet = SioStatus(hDevice, lpStatus)
   Rcv_D_Len = lpStatus.dwDelimiterLength

 Loop Until ((EX4_RcvWaitTimer = 0) Or (Rcv_D_Len > 0))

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

   CheckerRcvData = Space(Ex4Data_Max)
   dwRet = SioRead(hDevice, lpStatus.dwDelimiterCode, Rcv_D_Len, 50&, CheckerRcvData)
   RTmp = CheckerRcvData

  #End If

 Else
  Xer = False
  RTmp = ""
 End If

EXXD:
 EX4_Rcv_Com_API = RTmp
 Data_Rcv = RTmp
 Ex4_RcvData.Length = Format(Rcv_D_Len, "0")

 If (Xer = True) Then
  EX4_RcvWaitTimer = 0
 Else
 End If

 On Error GoTo 0

 Exit Function

Ers_EX4_Rcv_Com_API:
 Xer = False
 Resume Next

End Function
