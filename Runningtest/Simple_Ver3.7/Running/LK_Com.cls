VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "LK_Com"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'now no use
Option Explicit                      'このステートメントを記述した場合、変数は、
                                     'Dim、Private、Public、ReDim、Static などの
                                     '各ステートメントで明示的に宣言する必要があります。
                                     '宣言されていない変数名を使うと、コンパイル時にエラーが発生します。
Private Const LKData_Max = 129       '129:[OPC]+[D0]～[D127]のﾃﾞｰﾀ数（各１ﾊﾞｲﾄ）

Public TimerResetReq As Boolean   '
Public LK_RcvWaitTimer As Long
Public LK_InitialFlg As Boolean
                                  'クラス モジュール内の Public 変数は、クラスの特定インスタンスへの参照を含む
                                  'オブジェクト変数を持っている場合にのみ、外部からアクセスが可能です。
Dim hDevice As Long
Dim Data_Snd As String            '送信データ
Dim Data_Rcv As String            '受信データ
Dim LK_SndData As LK_Snd_FORMAT   '送信データ（解析済み）
Dim LK_RcvData As LK_Rcv_FORMAT   '受信データ（解析済み）
Dim LK_RcvDTmp As String          '受信データ（受信途中経過）
Public Function LK_APISIO_Initilize(ByRef Rs_Chanel As Long, ByRef Rs232cPa As Variant) As Boolean
'*************************************************
'機能説明：ＲＳ２３２Ｃの初期化
'種類　　：関数
'引数　　：
'戻り値　：処理結果　1:正常　0:未実行　-1:異常
'*************************************************
Dim dwRet As Boolean
Dim Xer As Boolean
Dim Tmp As String
Dim SIO_Set_Data As SIOOPN

 '戻り値の初期化
 Xer = True
 'エラー処理の設定
 On Error GoTo Ers_LK_APISIO_Initilize
 'Setting of Chanel 2 = For LK Line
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
  LK_APISIO_Initilize = False
  '初期化完了ﾌﾗｸﾞを未完了に設定
  LK_InitialFlg = False
  '異常表示
  Call MsgBox("Don't Initialize RS232C Port of LK Communication!!", vbCritical, "Message Box - LK_APISIO_Initilize")
 Else
  '正常時の設定
  LK_APISIO_Initilize = True
  '初期化完了ﾌﾗｸﾞを完了に設定
  LK_InitialFlg = True
 End If
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理
Ers_LK_APISIO_Initilize:
 Xer = False
 Resume Next

End Function
Public Function LK_APISIO_Close() As Long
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
 On Error GoTo Ers_LK_APISIO_Close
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
  Call MsgBox("Don't Close RS232C Port of LK Communication!!", vbCritical, "Message Box - LK_APISIO_Close")
 End If
EXXD:
 '戻り値の設定
 LK_APISIO_Close = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_LK_APISIO_Close:
 Xer = -1
 GoTo EXXD

End Function
Public Function DividerForLK(ByRef STmp As Variant, ByVal Tmp As String, ByVal CutLen As Integer) As Boolean
'*************************************************
'機能説明：ﾃﾞｰﾀの配列分配
'種類　　：関数
'引数　　：
'戻り値　：無
'*************************************************
Dim i As Integer
Dim j As Integer
Dim Xer As Boolean

 '格納されるデータの内容にかかわらず、バリアント型変数のサイズは常に 16 バイトです。
 'オブジェクト、文字列、および配列のデータは、バリアント型変数の領域自体には格納されません。
 'それらのデータはほかの場所に格納され、バリアント変数には、オブジェクトの参照あるいは文字列
 'または配列のポインタを表す 4 バイトの値が格納されます。
 
 '戻り値の初期設定
 Xer = True
 'エラー処理の設定
 On Error GoTo Ers_DividerForLK
 '変数の初期化
 Erase STmp
 If ((Len(Tmp) \ CutLen) > 0) Then
  '-1:分割後のﾃﾞｰﾀ数は Len(Tmp) \ CutLen となり、配列に格納する場合
  '   0～となるので、計算値より １だけ少なくなる。
  If (((Len(Tmp) \ CutLen) - 1) > UBound(STmp)) Then
   '配列の指定された次元で使用できる添字の最大値を調べる。
   j = UBound(STmp)
  Else
   j = (Len(Tmp) \ CutLen) - 1
  End If
  '分配処理
  For i = 0 To j
   'ASCII文字の内、0は無効ﾃﾞｰﾀと判断した
   If (Asc(Mid$(Tmp, CutLen * i + 1, 1)) > 0) Then
    '分配後のﾃﾞｰﾀ内部割付は、[OP部]→Stmp(0),[D0]～[D41]→Stmp(1)～Stmp(42)
    STmp(i) = CStr(IIf(IsNull(Mid$(Tmp, CutLen * i + 1, CutLen)), Space(CutLen), Mid$(Tmp, CutLen * i + 1, CutLen)))
   Else
    '無効ﾃﾞｰﾀの場合は、空白にする
    STmp(i) = Space(CutLen)
   End If
  Next i
 End If
EXXD:
 '戻り値の設定
 DividerForLK = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_DividerForLK:
 Xer = False
 Resume Next

End Function
Public Function JointForLK(ByVal STmp As Variant, ByRef Tmp As String)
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
 On Error GoTo Ers_JointForLK
 '結合処理
 JTmp = ""
 For i = 0 To 128
  '結合前のﾃﾞｰﾀ内部割付は、[OP部]→Stmp(0),[D0]～[D41]→Stmp(2)～Stmp(42)
  If (STmp(i) = "") Then
   Exit For
  End If
  JTmp = JTmp + STmp(i)
 Next i
 'ﾃﾞｰﾀの代入（全て大文字）
 Tmp = Format(JTmp, ">") + Space$(128)
 '戻り値の設定
 JointForLK = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_JointForLK:
 Xer = False
 Resume Next

End Function
Friend Function LK_Snd_VInit(ByRef VData As LK_Snd_FORMAT) As Boolean
'*************************************************
'機能説明：EX4ﾁｪｯｶｰ通信(送信)用変数の初期化
'種類　　：関数
'引数　　：VData　送信用変数
'戻り値　：True 正常  False 異常
'　　　　　(参照渡し変数の変更による初期設定値)
'*************************************************
Dim i As Integer
Dim Xer As Boolean

 'エラー処理の設定
 On Error GoTo Ers_LK_Snd_VInit
 '戻り値の初期化
 Xer = True
 '変数の初期設定
 VData.Header = "       "
 VData.Length = "  "
 VData.OPCode = "  "
 For i = 0 To LKData_Max - 1
  VData.D(i) = Space(2)
 Next i
EXXD:
 '戻り値の設定
 LK_Snd_VInit = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_LK_Snd_VInit:
 Xer = False
 Resume Next

End Function
Friend Function LK_Rcv_VInit(ByRef VData As LK_Rcv_FORMAT) As Boolean
'*************************************************
'機能説明：EX4ﾁｪｯｶｰ通信(受信)用変数の初期化
'種類　　：関数
'引数　　：VData　受信用変数
'戻り値　：True 正常  False 異常
'　　　　　(参照渡し変数の変更による初期設定値)
'*************************************************
Dim i As Integer
Dim Xer As Boolean

 'エラー処理の設定
 On Error GoTo Ers_LK_Rcv_VInit
 '戻り値の初期化
 Xer = True
 '初期化
 VData.Header = "       "
 VData.Length = "  "
 VData.OPCode = "  "
 For i = 0 To LKData_Max - 1
  VData.D(i) = Space(2)
 Next i
EXXD:
 '戻り値の設定
 LK_Rcv_VInit = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_LK_Rcv_VInit:
 Xer = False
 Resume Next

End Function
Private Function LK_Snd_Com(ByRef STmp As String, OpcLen As Integer) As Boolean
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
Dim dwRet As Boolean
Dim Checker_Snd_Data() As Byte
Dim CRC As String
Dim Xer As Boolean
Dim STmpVa As Variant
Dim STmpDmy As String
Dim lpStatus As SIOSTA
 
 Xer = True
 'エラー処理の設定
 On Error GoTo Ers_LK_Snd_Com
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
 'CRCの計算
 CRC = LK_CRC(STmp, OpcLen)
 '+4：CRCの文字数(1ﾊﾞｲﾄ→16進数で2桁)
 OpcLen = OpcLen + 4
 LK_SndData.CRC = CRC
 '送信ﾃﾞｰﾀにFCC+ｷｬﾘｯｼﾞﾘﾀｰﾝを追加
 STmp = Trim(STmp) + Trim(CRC) '+ Chr$(&HD)
 'データ長：+1は、ｷｬﾘｯｼﾞﾘﾀｰﾝの文字数
 'OpcLen = OpcLen + 1
 '送信ﾃﾞｰﾀを保存
 Data_Snd = STmp
 'バイト配列の再設定
 #If (SIO_BINARY_COM = True) Then
  'バイナリ データは可変長バイト (Byte) 配列としてバッファに格納する必要があります。
  ReDim Checker_Snd_Data(0 To OpcLen \ 2 - 1)
 #End If
 'LK_SndData.Lengthは、ｺﾏﾝﾄﾞ又は[SYNC][SYNC]～[D129]までのﾃﾞｰﾀ長を
 '示しており、全ｺﾏﾝﾄﾞ(ﾁｪｯｶｰ用ｺﾏﾝﾄﾞ+製品用ｺﾏﾝﾄﾞ)のﾃﾞｰﾀ長と
 '等しくないため、ここではLen(Trim(STmp))を使用する。
 If (Len(Trim(STmp)) = OpcLen) Then
  #If (SIO_BINARY_COM = True) And (UseApiSio = True) Then
   'バイナリーデータへ変換
   For i = 0 To OpcLen \ 2 - 1
    Checker_Snd_Data(i) = CByte(Val("&H" + Mid$(STmp, i * 2 + 1, 2)))
   Next i
   'RS232Cへの出力処理
   dwRet = SioWrite(hDevice, lpStatus.dwDelimiterCode, OpcLen, 50&, Checker_Snd_Data(0))
  #ElseIf (UseApiSio = True) Then
   'RS232Cへの出力処理
   STmpDmy = ""
   For i = 1 To OpcLen \ 2
    'ユニコードへの変換
    STmpDmy = STmpDmy + StrConv(ChrB$(CByte(Val("&H" + Mid$(STmp, i * 2 - 1, 2)))), vbUnicode)
   Next i
   dwRet = SioWrite(hDevice, lpStatus.dwDelimiterCode, OpcLen, 50&, STmpDmy)
  #Else
   '標準関数を使用する
   'ﾊﾞｯﾌｧｸﾘｱ
   Rs232cPort(hDevice).InBufferCount = 0
   Rs232cPort(hDevice).OutBufferCount = 0
   '送信処理
   #If (SIO_BINARY_COM = True) Then
    'バイナリーデータへ変換
    For i = 1 To OpcLen \ 2
     Checker_Snd_Data(i - 1) = CByte("&H" + Mid$(STmp, i * 2 - 1, 2))
    Next i
    'バリアント型 バイト配列へ代入
    STmpVa = Checker_Snd_Data
   #Else
    STmpDmy = ""
    For i = 1 To OpcLen \ 2
     'ユニコードへの変換
     STmpDmy = STmpDmy + StrConv(ChrB$(CByte("&H" + Mid$(STmp, i * 2 - 1, 2))), vbUnicode)
    Next i
    'バリアント型 テキスト変数へ代入
    STmpVa = STmpDmy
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
  LK_Snd_Com = True
  If (TimerResetReq = True) Then
   '受信待ちﾀｲﾏｰ値の設定(500ms)
   LK_RcvWaitTimer = 10
   TimerResetReq = False
  End If
 Else
  '異常時の設定
  LK_Snd_Com = False
 End If
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理
Ers_LK_Snd_Com:
 Xer = False
 Resume Next

End Function
Private Function LK_CRC(ByVal TmpS As String, ByVal TmpLen As Integer) As String
'*************************************************
'機能説明：ＬＫ通信のＣＲＣの算出
'種類　　：関数
'引数　　：TmpS→送信ﾃﾞｰﾀ
'　　　　　TmpLen→送信ﾃﾞｰﾀ長
'戻り値　：
'*************************************************
Dim i As Integer
Dim j As Integer
Dim SData As Byte
Dim CRC As Integer
Dim Xer As String
Dim ii As Byte
Dim jj As Byte

 'エラー処理の設定
 On Error GoTo Ers_LK_CRC
 '戻り値の初期化
 Xer = ""
 'CRC計算処理
 CRC = 0
 'ﾃﾞｰﾀ長の算出
 If (TmpLen <= 0) Then
  TmpLen = Len(Trim(TmpS))
 End If
 '5:ﾍｯﾀﾞｰ部[SYNC][SYNC]は、CRCの計算から除き
 '  [MessageType]から計算開始となり､その位置合わせ。
 For i = 5 To TmpLen Step 2
  '送信ﾃﾞｰﾀの抽出
  SData = CByte("&H" + Mid$(TmpS, i, 2))
  '各ﾋﾞｯﾄごとに計算
  For j = 0 To 7
   If (((SData And &H1) Xor (CRC And &H1)) = &H1) Then
    '右へシフト
    CRC = BitRightShift_2ByteType(CRC)
    CRC = CRC Xor &HA001
   Else
    '右へシフト
    CRC = BitRightShift_2ByteType(CRC)
   End If
   '右へシフト
   SData = SData \ 2
  Next j
 Next i
 'CRC計算結果の上位・下位を入れ替える。
 Xer = Right$("0000" + Hex$(CRC), 4)
 Xer = Right$(Xer, 2) + Left$(Xer, 2)
EXXD:
 '戻り値の設定
 LK_CRC = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_LK_CRC:
 Xer = ""
 GoTo EXXD

End Function
Private Function LK_Rcv_Com(ByVal RcvOpcLen As Integer) As String
'*************************************************
'機能説明：LK通信 受信処理（メイン）
'種類　　：関数
'引数　　：RcvOpcLen→コマンド毎の受信データ長
'戻り値　：製品からの受信データ
'*************************************************
Dim i As Integer
Dim j As Integer
Dim Rcv_D_Len As Long
Dim dwRet As Boolean
Dim RTmp As String
Dim Checker_Rcv_Data() As Byte
Dim CheckerRcvData As String * 512
Dim RtmpVa As Variant
Dim RcvDaEOF As Boolean
Dim Xer As Boolean
Dim lpStatus As SIOSTA

 '処理ﾌﾗｸﾞの初期設定
 Xer = True
 'エラー処理の設定
 On Error GoTo Ers_LK_Rcv_Com
 '受信処理が途中の場合は、そのﾃﾞｰﾀをRtmpに代入する
 If (Trim(LK_RcvDTmp) <> "") And (LK_RcvWaitTimer > 0) Then
  'ｺﾝﾃｯｸ製API関数を使う場合、ﾃﾞﾐﾘﾀ設定できるため、下記部分は不要
  #If (UseApiSio = False) Then
   'ｺﾝﾃｯｸ製API関数を使用しない場合は受信ﾃﾞｰﾀ(途中経過)を戻す
   RTmp = LK_RcvDTmp
  #End If
 Else
  RTmp = ""
 End If
 '受信完了ﾌﾗｸﾞの初期化
 RcvDaEOF = False
 'ApiSio関数を使用する場合は、配列のｻｲｽﾞを再設定する
 #If (SIO_BINARY_COM = True) Then
  'バイナリ データの場合はバイト配列として読み取られます。
  ReDim Checker_Rcv_Data(0 To LKData_Max - 1)
  #If (UseApiSio = False) Then
   'バイナリ型 バイト配列の設定
   RtmpVa = Checker_Rcv_Data
  #End If
 #Else
  #If (UseApiSio = False) Then
   'バイナリ型 テキスト変数の設定
   RtmpVa = ""
  #End If
 #End If
Rcv:
 '処理速度向上のため、Do～Loop関数を削除
 'Do
  DoEvents
  #If (UseApiSio = True) Then
   '固定長に設定(デリミタチェックなし)
   lpStatus.dwDelimiterCode = CLng(SIO_LENGTH)
   '受信データ長のクリア
   Rcv_D_Len = 0
   '受信状態(受信データ長等)の読み込み
   dwRet = SioStatus(hDevice, lpStatus)
   '受信データ長の取得
   Rcv_D_Len = lpStatus.dwReceiveLength
  #Else
   '受信データ長の取得
   Rcv_D_Len = Rs232cPort(hDevice).InBufferCount
  #End If
 'Loop Until ((LK_RcvWaitTimer = 0) Or (Rcv_D_Len > 0))
 '受信データの処理
 If (Rcv_D_Len > 0&) Then
  #If (SIO_BINARY_COM = True) And (UseApiSio = True) Then
   dwRet = SioRead(hDevice, lpStatus.dwDelimiterCode, RcvOpcLen, 10&, Checker_Rcv_Data(0))
   If (dwRet = True) Then
    '文字データへ変換
    For i = 1 To Rcv_D_Len
     RTmp = RTmp + Right$("00" + Hex$(Checker_Rcv_Data(i - 1)), 2)
    Next i
   End If
  #ElseIf (UseApiSio = True) Then
   CheckerRcvData = Space(LKData_Max)
   '読出ｺﾏﾝﾄﾞの送信処理
   dwRet = SioRead(hDevice, lpStatus.dwDelimiterLength, RcvOpcLen, 10&, CheckerRcvData)
   For i = 1 To Rcv_D_Len
    'テキスト→バイナリデータへ変換
    RTmp = RTmp + Right$("00" + Hex$(AscB(StrConv(Mid$(CheckerRcvData, i, 1), vbFromUnicode))), 2)
   Next i
  #Else
   'Rs232cPort(hDevice).InputLenを 0 に設定すると、Rs232cPort(hDevice).Inputを使用したときに、
   'コミュニケーション (MSComm) コントロールによって受信バッファの内容全体が読み取られます。
   '受信ﾊﾞｯﾌｧの読込ﾃﾞｰﾀ長の設定
   Rs232cPort(hDevice).InputLen = 0
   '処理速度向上のため、Do～Loop関数を削除
   'Do
    'ﾃﾞｰﾀ長の再設定
    Rcv_D_Len = Rs232cPort(hDevice).InBufferCount
    '受信ﾃﾞｰﾀがない場合は、以下処理はスキップする。
    If (Rcv_D_Len <= 0) Then
     GoTo LoopJmp
    End If
    '受信ﾃﾞｰﾀの読込処理
    Select Case Rs232cPort(hDevice).InputLen
     Case 0
      '受信ﾃﾞｰﾀ 一括読込
      'Input プロパティによって、バイナリ データがバリアント型のバイト配列で読み取られます。
      RtmpVa = Rs232cPort(hDevice).Input
      #If (SIO_BINARY_COM = True) Then
       'Rs232cPort(hDevice).Inputによって、テキスト データが
       'バリアント型 (Variant) で読み取られます。
       'バリアント型 (Variant) 変数は、単に値を保持しているだけではなく、
       '値の "内部処理形式" も保持しています。
       For i = LBound(RtmpVa) To UBound(RtmpVa)
        'バイナリデータへの変換
        RTmp = RTmp + Right$("00" + Hex$(RtmpVa(i)), 2)
       Next i
      #Else
       '変換
       For i = 1 To Rcv_D_Len
        'テキスト→バイナリデータへ変換
        RTmp = RTmp + Right$("00" + Hex$(AscB(StrConv(Mid$(RtmpVa, i, 1), vbFromUnicode))), 2)
       Next i
      #End If
      '受信データ長の確認
      If (Len(RTmp) = RcvOpcLen * 2) Then
       '受信完了
       RcvDaEOF = True
      ElseIf (Len(RTmp) > RcvOpcLen * 2) Then
       'ﾃﾞｰﾀ長が基準を超えた場合
       '受信途中
       RcvDaEOF = False
       '受信待ちﾀｲﾏｰを強制ﾘｾｯﾄする
       LK_RcvWaitTimer = 0
      Else
       '受信途中
       RcvDaEOF = False
      End If
     Case Is > 0
      '文字データの読込
      For i = 1 To Rcv_D_Len Step CInt(Rs232cPort(hDevice).InputLen)
       'Input プロパティによって、バイナリ データがバリアント型のバイト配列で読み取られます。
       RtmpVa = Rs232cPort(hDevice).Input
       #If (SIO_BINARY_COM = True) Then
        '読み込みモードが、バイナリ型の場合
        For j = 1 To Rs232cPort(hDevice).InputLen
         'テキスト変数（バイナリ形式）への変換
         RTmp = RTmp + Right$("00" + Hex$(RtmpVa(j - 1)), 2)
        Next j
       #Else
        '読み込みモードが、テキスト型の場合
        For j = 1 To Rs232cPort(hDevice).InputLen
         'テキスト変数（バイナリ形式）への変換
         RTmp = RTmp + Right$("00" + Hex$(AscB(StrConv(Mid$(RtmpVa, j, 1), vbFromUnicode))), 2)
        Next j
       #End If
      Next i
     Case Else
      '特に何もしない
    End Select
LoopJmp:
    DoEvents
   'Loop Until ((LK_RcvWaitTimer = 0) Or (RcvDaEOF = True))
   'ﾃﾞﾐﾘﾀ(ｷｬﾘｯｼﾞﾘﾀｰﾝ)の有無確認
   If (RcvDaEOF = False) Then
    '途中経過の保存
    If (LK_RcvWaitTimer > 0) Then
     'ﾀｲﾑｱｯﾌﾟしていない場合
     LK_RcvDTmp = RTrim(RTmp)
    Else
     'ﾀｲﾑｱｯﾌﾟした場合、途中経過なしに設定
     LK_RcvDTmp = Space(LKData_Max)
    End If
    '異常時のﾃﾞｰﾀ設定
    Xer = False
    Rcv_D_Len = 0
    RTmp = ""
   Else
    '途中経過なしに設定
    LK_RcvDTmp = Space(LKData_Max)
    '受信ﾃﾞｰﾀ長の再設定
    Rcv_D_Len = Len(Trim(RTmp)) \ 2
   End If
  #End If
 Else
  '受信ﾃﾞｰﾀ なし
  Xer = False
  '受信ﾃﾞｰﾀのｸﾘｱ
  RTmp = ""
 End If
EXXD:
 '戻り値の設定
 LK_Rcv_Com = RTmp
 Data_Rcv = RTmp
 LK_RcvData.Length = Format(Rcv_D_Len, "0")
 If (Xer = True) Then
  '正常時の設定
  '受信完了した場合、受信待ちﾀｲﾏｰをﾘｾｯﾄする
  LK_RcvWaitTimer = 0
 Else
  '異常時の設定
 End If
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_LK_Rcv_Com:
 Xer = False
 Resume Next

End Function
'備考：ユーザー定義型や固定長の文字列型は、ｸﾗｽﾓｼﾞｭｰﾙのPublicﾒﾝﾊﾞｰのﾃﾞｰﾀ型として宣言することはできません。→Friendﾒﾝﾊﾞｰに変更
Friend Function LK_Com_Main(ByRef STmp As LK_Snd_FORMAT) As LK_Ack_Format
'*************************************************
'機能説明：送受信処理
'種類　　：関数
'引数　　：送信モード，送信データ長，送信データ
'戻り値　：処理結果　1:正常　0:未実行　-1:異常
'*************************************************
Dim i As Integer
Dim CmdTmp As String
Dim Xer As Boolean
Dim LK_SndDataBak As LK_Snd_FORMAT
Dim LK_RcvDataBak As LK_Rcv_FORMAT
Dim DSndBak As String
Dim DRcvBak As String

 '戻り値の初期設定
 Xer = True
 'エラー処理の設定
 On Error GoTo Ers_LK_Com_Main
 'ﾃﾞｰﾀがない場合 又は RS232Cの初期化が未完了の場合は、未実行とする
 If (Trim(STmp.OPCode) = "") Or (LK_InitialFlg = False) Then
  LK_Com_Main.Com_Result = False
  LK_Com_Main.ErrCode = -1
  GoTo EXXD
 End If
 '送信データのコピー作成
 LK_SndData = STmp
 '受信ﾃﾞｰﾀの初期化
 '毎回、必ず実行すること
 Xer = LK_Rcv_VInit(LK_RcvData)
 '送信処理の分岐
 i = Com_CmdSnd()
 '戻り値の設定
 LK_Com_Main.Ana_SndData = LK_SndData
 LK_Com_Main.Data_Snd = Data_Snd
 LK_Com_Main.Ana_RcvData = LK_RcvData
 LK_Com_Main.Data_Rcv = Data_Rcv
 If (i = 1) And (Xer = True) Then
  '正常時
  LK_Com_Main.Com_Result = True
  LK_Com_Main.ErrCode = 0
 Else
  '異常時
  LK_Com_Main.Com_Result = False
  LK_Com_Main.ErrCode = i
 End If
EXXD:
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_LK_Com_Main:
 i = -4
 Xer = False
 Resume Next

End Function
Private Function Com_CmdSnd() As Integer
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
Dim RcvLen As Integer
Dim OpcLen As Integer
Dim Ret As Boolean
Dim Xer As Integer

 'エラー処理の設定
 On Error GoTo Ers_Com_CmdSnd
 '戻り値の初期化
 Xer = 0
 '受信待ちの場合は、送信せずに受信処理へ移行する
 If (LK_Com.LK_RcvWaitTimer > 0) Then
  Ret = True
  GoTo Rcv
 End If
 '製品への送信OPの作成(ﾌｨｰﾙﾄﾞ[D0]～[D**]：OPCは含まない)
 OpTmp = ""
 '-2:元の配列は、[OPC][D0]～[D127]→[Snd_D(0)=OPC][Snd_D(1)=D0]～[Snd_D(LKData_Max - 1)=D127]]
 '   [OPC]を除いたので、[Snd_D(0)=D0][Snd_D(1)=D1]～[Snd_D(LKData_Max - 2)=D127]となる。
 For i = 0 To LKData_Max - 2
  If (Trim(LK_SndData.D(i)) <> "") Then
   OpTmp = OpTmp + LK_SndData.D(i)
  Else
   'ﾃﾞｰﾀ終了と判断する
   Exit For
  End If
 Next i
 '送信ﾃﾞｰﾀが無い場合は実行しない
 'For～NEXT終了時に空白部分もｶｳﾝﾄされているので、送信ﾃﾞｰﾀ長(ﾊﾞｲﾄ単位)のみのﾊﾞｲﾄ数は i-1 となる。
 'しかし、iは 0から開始しているので、ﾌｨｰﾙﾄﾞﾃﾞｰﾀ長は (i-1)+1となる。
 OpcLen = i
 'ﾃﾞｰﾀ長による送信ﾃﾞｰﾀの確認：送信ﾃﾞｰﾀ生成処理ﾌﾟﾛｸﾞﾗﾑの異常検出
 '-1:[OPC]のﾃﾞｰﾀ長(LK_SndData.Length=[OPC][D0]～[D**]のﾃﾞｰﾀ長
 If (OpcLen > 0) And (OpcLen = CInt(LK_SndData.Length) - 1) Then
  '送信ﾃﾞｰﾀの作成
  STmp = Trim(LK_SndData.Header)                'ﾍｯﾀﾞｰ
  STmp = STmp + Trim(LK_SndData.OPCode)         'OPC
  STmp = STmp + Trim(OpTmp)                     'ﾌｨｰﾙﾄﾞﾃﾞｰﾀ
  'ﾃﾞｰﾀ長は1文字の場合があるのでﾊﾞｲﾄ数(2文字)単位に変換しない
  j = Len(Trim(STmp))
  '送信処理の実行
  Ret = LK_Snd_Com(STmp, j)
 Else
  Ret = False
 End If
Rcv:
 '送信結果の確認
 If (Ret = True) Then
  '受信データ長の設定
  Select Case LK_SndData.OPCode
   Case "11"
    'OPC 11hの受信データ長
    RcvLen = 69
   Case "12"
    'OPC 12hの受信データ長
    RcvLen = 22
   Case "18"
    'OPC 18hの受信データ長
    RcvLen = 11
   Case "37"
    'OPC 37hの受信データ長
    RcvLen = 9
   Case "75"
    'OPC 75hの受信データ長
    RcvLen = 9
   Case "77"
    'OPC 77hの受信データ長
    RcvLen = 15
   Case "07"
    '[SYNC]+[SYNC]+[OP]+[D0]+～+[D127]+[CRC1][CRC2]
    RcvLen = 133
   Case Else
    RcvLen = 133
  End Select
  '受信処理
  RTmp = LK_Rcv_Com(RcvLen)
 Else
  '送信処理 異常時
  Xer = -1
  GoTo EXXD
 End If
 '受信ﾃﾞｰﾀの解析
 If (RTmp <> "") Then
  'コマンドへの代入
  LK_RcvData.Header = Left$(RTmp, 4) + Space$(2)
  'OPCの代入
  LK_RcvData.OPCode = Mid$(RTmp, 5, 2) + Space$(2)
  '-6:[SYNC][SYNC][OPC][CRC上位][CRC下位]のﾃﾞｰﾀ長
  '   ﾌｨｰﾙﾄﾞﾃﾞｰﾀ数は、LK_RcvData.Length - 5 また、ﾌｨｰﾙﾄﾞNoは0～のため
  '   最終ﾌｨｰﾙﾄﾞNoは 1だけ少なくなる(-5 → -6)
  For i = 0 To LK_RcvData.Length - 6
   LK_RcvData.D(i) = Mid$(RTmp, 7 + i * 2, 2)
  Next i
  '受信CRCの代入
  LK_RcvData.CRC = Right$(RTmp, 4)
 Else
  Xer = -2
  GoTo EXXD
 End If
 '送信処理結果の確認
 If ((CByte("&H" + LK_SndData.OPCode) Or &H80) = CByte("&H" + LK_RcvData.OPCode)) Then
  '送信処理 正常時
  Xer = 1
 Else
  '送信処理 異常時
  Xer = -3
 End If
EXXD:
 '戻り値の設定
 Com_CmdSnd = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_Com_CmdSnd:
 Xer = -4
 GoTo EXXD

End Function
Private Function BitLeftShift_2ByteType(ByVal Data As Integer) As Integer
'*************************************************
'機能説明：ビットシフト（左側へ）の算出
'種類　　：関数
'引数　　：送信データ
'戻り値　：ＱＡチェッカーからの受信データ
'*************************************************
Dim Result As Integer
Dim ii As Byte
Dim jj As Byte
Dim Tmp As String

 'エラー処理の設定
 On Error GoTo Ers_BitLeftShift_2ByteType
 '結果の初期化
 Result = Data
 'シフト処理
 Tmp = Right$("0000" + Hex$(Data), 4)
 jj = CByte("&H" + Right$(Tmp, 2))
 ii = CByte(((CByte("&H" + Left$(Tmp, 2)) And &H7F) * 2) And &HFF) Or (jj \ &H80)
 jj = CByte(((jj And &H7F) * 2) And &HFF)
 'シフト結果の算出
 Result = CInt(Val("&h" + Right("00" + Hex$(ii), 2) + Right$("00" + Hex$(jj), 2)))
EXXD:
 'エラー処理の解除
 On Error GoTo 0
 '戻り値の設定
 BitLeftShift_2ByteType = Result
 '終了
 Exit Function

'エラー処理ルーチン
Ers_BitLeftShift_2ByteType:
 Resume Next

End Function
Private Function BitRightShift_2ByteType(ByVal Data As Integer) As Integer
'*************************************************
'機能説明：ビットシフト（右側へ）の算出
'種類　　：関数
'引数　　：送信データ
'戻り値　：ＱＡチェッカーからの受信データ
'*************************************************
Dim Result As Integer
Dim ii As Byte
Dim jj As Byte
Dim Tmp As String

 'エラー処理の設定
 On Error GoTo Ers_BitRightShift_2ByteType
 '結果の初期化
 Result = Data
 'シフト処理
 Tmp = Right$("0000" + Hex$(Data), 4)
 ii = CByte("&H" + Left$(Tmp, 2))
 jj = CByte(CByte("&H" + Right$(Tmp, 2)) \ 2) Or (&H80 * (ii And &H1))
 ii = CByte(ii \ 2)
 'シフト結果の算出
 Result = CInt(Val("&h" + Right("00" + Hex$(ii), 2) + Right$("00" + Hex$(jj), 2)))
EXXD:
 'エラー処理の解除
 On Error GoTo 0
 '戻り値の設定
 BitRightShift_2ByteType = Result
 '終了
 Exit Function

'エラー処理ルーチン
Ers_BitRightShift_2ByteType:
 Resume Next

End Function

