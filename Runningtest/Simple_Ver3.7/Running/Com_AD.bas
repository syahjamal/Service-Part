Attribute VB_Name = "Com_AD"
'AIO program
Option Explicit              'このステートメントを記述した場合、変数は、
                             'Dim、Private、Public、ReDim、Static などの
                             '各ステートメントで明示的に宣言する必要があります。
                             '宣言されていない変数名を使うと、コンパイル時にエラーが発生します。
Option Base 0

'Public Const AdBoardChMax = 16
Public Const AdBoardChMax = 32

'ｾﾝｻｰ種別のｷｰﾜｰﾄﾞ sensor keyword
Public Const BypassJigR22 = "ByPass(R22)"
Public Const BypassJigR407C = "ByPass(R407C)"
Public Const BypassJigR410A_1 = "ByPass(R410A)-1"
Public Const BypassJigR410A_2 = "ByPass(R410A)-2"
Public Const ClampJig_1 = "CrampMeter-1"
Public Const ClampJig_2 = "CrampMeter-2"
Public Const InjJigR22_1 = "Inj(R22)-1"
Public Const InjJigR22_2 = "Inj(R22)-2"
Public Const InjJigR407C_1 = "Inj(R407C)-1"
Public Const InjJigR407C_2 = "Inj(R407C)-2"
Public Const InjJigR410A_1 = "Inj(R410A)-1"
Public Const InjJigR410A_2 = "Inj(R410A)-2"
Public Const CurrentRJig = "Current(R)"
Public Const CurrentTJig = "Current(T)"
Public Const PowerJig = "Power"
Public Const Th1Jig = "Th_No1"
Public Const Th2Jig = "Th_No2"
Public Const Th3Jig = "Th_No3"
Public Const Th4Jig = "Th_No4"
Public Const Th5Jig = "Th_No5"
Public Const Th6Jig = "Th_No6"
Public Const PrsSensor1 = "PS_No1"
Public Const PrsSensor2 = "PS_No2"
Public Const PrsSensor3 = "PS_No3"

'20070705 電力、電流の定義追加
Public Const Current1RJig = "Current-1(R)"
Public Const Current1TJig = "Current-1(T)"
Public Const Power1Jig = "Power-1"
Public Const Current2RJig = "Current-2(R)"
Public Const Current2TJig = "Current-2(T)"
Public Const Power2Jig = "Power-2"

Public Const BypassJig = "ByPass"
Public Const InjJig1 = "InjJig1"
Public Const InjJig2 = "InjJig2"
Public Const Ta = "Ta"
Public Const Tb_1 = "Tb1"
Public Const Tb_2 = "Tb2"
Public Const Tdi = "Tdi"
Public Const Tds_1 = "Tds1"
Public Const Tds_2 = "Tds2"
Public Const Hp1 = "Hp(1)"
Public Const Hp2 = "Hp(2)"
Public Const Lp = "Lp"
Public Const InvHz = "Inv-Hz"
Public Const InvCT = "Inv-CT"
Public Const CT1 = "Std1-CT"
Public Const CT2 = "Std2-CT"
Public Const FanRpm1 = "FanRpm(1)"
Public Const FanRpm2 = "FanRpm(2)"
Public Const EIS = "EIS"
Public Const EOS = "EOS"
Public Const DCHS = "DCHS"
Public Const SS = "SS"
Public Const RS = "RS"
Public Const DSS = "DSS"
Public Const DRS = "DRS"
Public Const SGS = "SGS"
Public Const AMB = "AMB"
Public Const SMV = "MV"
Public Const EV = "EV"
Public Const PT = "Voltage"
'
'Public Const Channel_Max = 16 'Ａ/Ｄボード(シングルエンドモード)の総チャンネル数
'Public BypassPrsCh As Integer
'Public InjPrsCh_1 As Integer
'Public InjPrsCh_2 As Integer
'Public HpCh As Integer
'Public LpCh As Integer

'Const AD_Counters = 10 'A/Dﾎﾞｰﾄﾞのｶｳﾝﾄ設定
Const AD_Counters = 27 'A/Dﾎﾞｰﾄﾞのｶｳﾝﾄ設定
Const AD_ChannelsUsb = 8 'ADﾎﾞｰﾄﾞがUSBﾀｲﾌﾟの場合の最大ﾁｬﾝﾈﾙ数

'引数について、ユーザー定義型は参照渡し (既定) だけで引き渡すことができ、
'値渡しでは引き渡せません。
'ｾﾝｻの割付
Public Type SensorChLayout
 Power As Integer
 CurrentR As Integer
 CurrentT As Integer
 BpR22 As Integer
 BpR407C As Integer
 BpR410A(2) As Integer
 InjR22(2) As Integer
 InjR407C(2) As Integer
 InjR410A(2) As Integer
 CrampMeter(2) As Integer
 Th(6) As Integer
 PS(3) As Integer
 
 '20070705 電力、電流の定義追加
 Power1 As Integer
 Current1R As Integer
 Current1T As Integer
 Power2 As Integer
 Current2R As Integer
 Current2T As Integer
 
'ﾒｲﾝﾌﾟﾛｸﾞﾗﾑでは不要のため削除(ﾒﾝﾃﾅﾝｽﾌﾟﾛｸﾞﾗﾑでは必要)
' KeyWord(0 To 31) As String
End Type
'AD_Visual()        :Ａ/Ｄチャンネルのサンプリング 可／否
'AD_Conv()          :Ａ/Ｄチャンネルの係数
'AdSmpData()        :Ａ/Ｄサンプリングデータを記憶
'AD_Zero            :ゼロ点調整値
'Aio_Data()         :関数 AIOINPよる変換データの格納変数
'Aio_Inp            :A/Dﾎﾞｰﾄﾞの入力設定ﾊﾟﾗﾒｰﾀ
'Aio_Set_Data       :A/Dﾎﾞｰﾄﾞの初期設定ﾊﾟﾗﾒｰﾀ
'Graph_Data()       :画面に表示しているデータ
'hDrv               :A/Dﾎﾞｰﾄﾞのﾊﾝﾄﾞﾙ変数
Public AdSmpData(AdBoardChMax) As Single
Public AD_Visual(AdBoardChMax) As Integer
Public AdSensor As SensorChLayout
Public AdSensorEmergency As Boolean
'20070706 圧力・電流異常停止表示を保持する(ラッチ)変数追加
Public AdSensorEmergencyStop As Boolean

Dim AD_Conv(AdBoardChMax) As Single
Dim AdVoltOffset(AdBoardChMax) As Single
Dim AdRangeMax(AdBoardChMax) As Single
Dim AdRangeMin(AdBoardChMax) As Single
Dim SenInpRangeMax(AdBoardChMax) As Single
Dim SenInpRangeMin(AdBoardChMax) As Single
Dim SenOutRangeMax(AdBoardChMax) As Single
Dim SenOutRangeMin(AdBoardChMax) As Single
Dim AdDeviceName(1 To 3) As String
Dim AdDeviceId(1 To 3) As Integer
Dim AdResolution(1 To 3) As Integer
Dim AdChannelMax(1 To 3) As Integer
Dim SafetyData(1 To 2, AdBoardChMax) As Single
Public Function AdCnv_Init() As Boolean
'*************************************************
'機能説明：ＡＤボードの初期設定と係数パラメータの設定
'種類　　：サプルーチン
'引数　　：無
'戻り値　：True 正常  False 異常
'*************************************************

'*************************************************
'function illustration：A/D board initialize and parameter setting
'type　　             ：function
'parameter            ：nothing
'return　             ：true:normality,false:abnormality
'*************************************************

Dim i As Integer
Dim j As Integer
Dim Id As Integer
Dim Ret As Long
Dim Xer As Boolean
Dim XXer As Boolean
Dim Tmp As String * 256
Dim Ttmp As String * 256
Dim count As Integer
Dim ChMax As Integer

 '戻り値の初期化
 Xer = True
 'エラー処理の設定
 On Error GoTo Ers_AdCnv_Init
 
 'AdRangeMaxは、ＡＤ入力ユニットのレンジ上限を設定
 '電圧入力の場合は、レンジの上限は１０Ｖである
 '電流入力の場合は、レンジの上限は、２０ｍＡである

 'AdRangeMinは、ＡＤ入力ユニットのレンジ下限を設定
 '電圧入力の場合は、レンジの下限は０Ｖである
 '電流入力の場合は、レンジの下限は、４ｍＡである
 
 '変換パラメータの読込処理
 XXer = ReadSettingAdBoard(AD_Visual(), AdRangeMax(), AdRangeMin(), SenInpRangeMax(), SenInpRangeMin(), SenOutRangeMax(), SenOutRangeMin(), AdSensor)
 If (XXer = False) Then
  '読込異常表示
  i = MsgBox("Don't Read AD Parameter!!", vbCritical, "Message Box - AD Board Setting")
  Xer = False
  GoTo EXXD
 End If
 '設備安全ﾁｪｯｸの設定
 'ユーザー定義型は参照渡し (既定) だけで引き渡すことができ、値渡しでは引き渡せません。
 XXer = ReadSafetySetting(SafetyData(), AdSensor)
 If (XXer = False) Then
  '読込異常表示
  i = MsgBox("Don't Read Safety Parameter!!", vbCritical, "Message Box - AD Board Setting")
  Xer = False
  GoTo EXXD
 End If
 '変換係数の設定[(測定器の最大値-測定器の最小値)／(測定器のＡＤ出力の最大値-測定器のＡＤ出力の最小値)]
 'ただし、ＡＤボードに接続する直前に抵抗器で電流→電圧に変換している場合は、変換後のＡＤ出力の最大値と最小値を使用すること
 For i = 0 To AdBoardChMax - 1
  If ((SenOutRangeMax(i) - SenOutRangeMin(i)) > 0) Then
   AD_Conv(i) = (SenInpRangeMax(i) - SenInpRangeMin(i)) / (SenOutRangeMax(i) - SenOutRangeMin(i))
  Else
   '分母がゼロの場合（オーバーフロー異常を回避する）
   AD_Conv(i) = 0 '-1
  End If
 Next i
 'カウンタの初期化
 count = 0
 'ＡＤボードの初期化
 Select Case AD_UsefulFlg
  Case 2, 3
   'PCIﾊﾞｽ接続ﾀｲﾌﾟとUSB接続ﾀｲﾌﾟ(最大３台 接続可能)
   '接続されているﾃﾞﾊﾞｲｽ名を検索する
   For i = 0 To 2
    Tmp = Space(256)
    Ttmp = Space(256)
    Ret = AioQueryDeviceName(i, Ttmp, Tmp)
    If (Ret = 0) Then
     '-2:InStr(Ttmp, " ")は、"ﾃﾞﾊﾞｲｽ名"+Null文字+ｽﾍﾟｰｽ文字の文字列の長さと
     'なるため、ﾃﾞﾊﾞｲｽ名のみを抜き出す。
     AdDeviceName(i + 1) = Left$(Ttmp, (InStr(Ttmp, " ") - 2))
    Else
     AdDeviceName(i + 1) = ""
    End If
   Next i
   Ret = -1
   '初期化処理
   For i = 1 To 3
    If (Trim(AdDeviceName(i)) <> "") Then
     '初期化ｺﾏﾝﾄﾞ
     Ret = AioInit(AdDeviceName(i), Id)
     'ｺﾏﾝﾄﾞ終了時の設定
     If (Ret = 0) Then
      count = count + 1
      'ﾃﾞﾊﾞｲｽIDの保存
      AdDeviceId(i) = Id
     Else
      '異常時はﾃﾞﾊﾞｲｽIDを-1に設定する
      AdDeviceId(i) = -1
     End If
    Else
     '異常時はﾃﾞﾊﾞｲｽIDを-1に設定する
     AdDeviceId(i) = -1
    End If
   Next i
  Case Else
   '特に何もしない
   Ret = 0
 End Select
 '詳細設定
 If (count > 0) Then
  For i = 1 To 3
   If (AdDeviceId(i) >= 0) Then
    'デバイスのリセット、ドライバの初期化
    Ret = AioResetDevice(AdDeviceId(i))
    'クロック種類（内部クロック）の設定
    Ret = Ret Or AioSetAiClockType(AdDeviceId(i), 0)
    '分解能の読込
    Ret = Ret Or AioGetAiResolution(AdDeviceId(i), AdResolution(i))
    
    If AD_UsefulFlg = 2 Then        'ＡＤボード（ＰＣＩ）
        '入力レンジ：０～１０Ｖに設定
        Ret = Ret Or AioSetAiRangeAll(AdDeviceId(i), P10)
        'シングルエンドに設定
        Ret = Ret Or AioSetAiInputMethod(AdDeviceId(i), 0)
    ElseIf AD_UsefulFlg = 3 Then    'ＡＤボード（ＵＳＢ）
        '入力レンジ：０～５Ｖに設定
        Ret = Ret Or AioSetAiRangeAll(AdDeviceId(i), P5)
    End If
    
    '最大チャンネル数の読込
    Ret = Ret Or AioGetAiMaxChannels(AdDeviceId(i), AdChannelMax(i))
    '変換チャンネルの指定
    Ret = Ret Or AioSetAiChannels(AdDeviceId(i), AdChannelMax(i))
    'データメモリの初期化
    Ret = Ret Or AioResetAiMemory(AdDeviceId(i))
    '変換開始条件の設定（ソフトウェア）
    Ret = Ret Or AioSetAiStartTrigger(AdDeviceId(i), 0)
    '変換開始
    Ret = Ret Or AioStartAi(AdDeviceId(i))
    '異常確認
    If (Ret <> 0) Then
     j = MsgBox("There are some Error for AD board setting!!", vbCritical, "Message Box - AdCnv_Init")
     Xer = False
    End If
   End If
  Next i
 Else
  j = MsgBox("There aren't useful AD board!!", vbCritical, "Message Box - AdCnv_Init")
  Xer = False
 End If
 '一旦、ＯＳへコントロールを返す
 DoEvents
EXXD:
 '戻り値の設定
 AdCnv_Init = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_AdCnv_Init:
 Xer = False
 Resume Next

End Function
Public Function AIO_Transfar() As Boolean
'*************************************************
'機能説明：ＡＤボードからの値の取得（変換処理）
'種類　　：サプルーチン
'引数　　：無
'戻り値　：True 正常  False 異常
'*************************************************

'*************************************************
'function illustration：acquisition of value from A/D board
'type　　             ：function
'parameter            ：nothing
'return　             ：true:normality,false:abnormality
'*************************************************

Dim i As Integer
Dim j As Integer
Dim k As Integer
Dim ii As Single
Dim Ret As Long
Dim ChSel(AdBoardChMax) As Integer
Dim AdTmp(AdBoardChMax) As Single
Dim AdInpData As Single
Dim Data(AdBoardChMax) As Long
Dim Xer As Boolean

 'エラー処理の設定
 On Error GoTo Ers_AIO_Transfar
 '戻り値の初期設定
 Xer = True
 '変数の初期化
 Erase AdTmp
 Erase Data
 'ADﾎﾞｰﾄﾞからの入力処理
 Select Case AD_UsefulFlg
  Case 2, 3
   'PCIﾊﾞｽ接続ﾀｲﾌﾟ,USB接続ﾀｲﾌﾟ
   'Ａ／Ｄ値は平均処理を行う
   For k = 1 To AD_Counters
    'データ番号の初期化
    j = 0
    '入力処理
    For i = 1 To 3
     If (AdDeviceId(i) >= 0) Then
      Do
       Ret = AioMultiAi(AdDeviceId(i), AdChannelMax(i), Data(j))
       DoEvents
      Loop Until (Ret = 0)
      'データ番号の更新
      'ADﾁｬﾝﾈﾙ番号とData(j)のjは0～AdChannelMax(i)-1であり、
      '次のﾎﾞｰﾄﾞの開始ADﾁｬﾝﾈﾙ番号はAdChannelMax(i)～となるので、
      '下記の位置で式を実行する。
      j = j + AdChannelMax(i)
      If (j > AdBoardChMax) Then
       '最大ﾁｬﾝﾈﾙ数を超えた場合は終了する。
       Exit For
      End If
     End If
    Next i
    '入力値算出処理
    For j = 1 To 3
     If (AdDeviceId(j) >= 0) Then
      ii = CSng(2 ^ AdResolution(j)) - 1!
      For i = 0 To AdBoardChMax - 1
       'ADﾎﾞｰﾄﾞの入力値を算出（電圧または電流値）
       '電圧値 ＝ （オフセットバイナリ × （ レンジの最大値 － レンジの最小値 ） ÷ 分解能） ＋ レンジの最小値
       If AD_UsefulFlg = 2 Then        'ＡＤボード（ＰＣＩ）
        AdInpData = CSng((Data(i) * ((AdRangeMax(i) - AdRangeMin(i)) / ii)) + AdRangeMin(i))
       ElseIf AD_UsefulFlg = 3 Then        'ＡＤボード（ＵＳＢ）
        AdInpData = CSng((Data(i) * 5 / 4096))
       End If
       'ADﾎﾞｰﾄﾞの入力値からセンサ測定値を算出
       AdTmp(i) = AdTmp(i) + (AdInpData - SenOutRangeMin(i)) * AD_Conv(i)
      Next i
     End If
    Next j
   Next k
   'Ａ/Ｄ値の取得
   For i = 0 To AdBoardChMax - 1
    AdSmpData(i) = AdTmp(i) / AD_Counters
   Next i
  Case Else
   '特に何もしない
 End Select
EXXD:
 '戻り値の設定
 AIO_Transfar = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_AIO_Transfar:
 Xer = False
 Resume Next

End Function
Public Function ApiAd_Close() As Boolean
'*************************************************
'機能説明：ADﾎﾞｰﾄﾞのｸﾛｰｽﾞ処理
'種類　　：関数
'引数　　：無
'戻り値　：True 正常  False 異常
'*************************************************

'*************************************************
'function illustration：clesed for A/D board
'type　　             ：function
'parameter            ：nothing
'return　             ：true:normality,false:abnormality
'*************************************************

Dim i As Integer
Dim Ret As Long
Dim Xer As Boolean

 '戻り値の初期化
 Xer = True
 'エラー処理の設定
 On Error GoTo Ers_ApiAd_Close
 '終了処理
 Select Case AD_UsefulFlg
  Case 2, 3
   'PCIﾊﾞｽ接続ﾀｲﾌﾟ,USB接続ﾀｲﾌﾟ
   For i = 1 To 3
    If (AdDeviceId(i) >= 0) Then
     Ret = AioExit(CInt(AdDeviceId(i)))
     Xer = Xer And IIf(Ret = 0, True, False)
    End If
   Next i
  Case Else
   '特に何もしない
 End Select
 '戻り値の設定
 ApiAd_Close = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_ApiAd_Close:
 Xer = False
 Resume Next

End Function
Public Function Ad_AllTimeCheck() As Boolean
'*************************************************
'機能説明：ADﾎﾞｰﾄﾞの常時監視処理
'種類　　：関数
'引数　　：Safety：閾値ﾃﾞｰﾀ
'戻り値　：True 正常  False 異常
'*************************************************

'*************************************************
'function illustration：watch always for A/D board
'type　　             ：function
'parameter            ：nothing
'return　             ：true:normality,false:abnormality
'*************************************************

Dim i As Integer
Dim Xer As Boolean

 'エラー処理の設定
 On Error GoTo Ers_Ad_AllTimeCheck
 '非常停止ﾌﾗｸﾞの初期化
 Xer = False
 '確認処理
 For i = 0 To AdBoardChMax - 1
'20070706 修正
'  If (SafetyData(1, i) > 0) And (SafetyData(2, i) > 0) Then
'   '上限値超え 又は 下限値未満
'   If (SafetyData(1, i) > AdSmpData(i)) Or (SafetyData(2, i) < AdSmpData(i)) Then
'    Xer = Xer Or True
'   End If
'  ElseIf (SafetyData(1, i) < 0) And (SafetyData(2, i) > 0) Then
'   '上限値越え
'   If (SafetyData(2, i) < AdSmpData(i)) Then
'    Xer = Xer Or True
'   End If
'  ElseIf (SafetyData(1, i) > 0) And (SafetyData(2, i) < 0) Then
'   '下限値未満
'   If (SafetyData(1, i) > AdSmpData(i)) Then
'    Xer = Xer Or True
'   End If
  
  If (SafetyData(1, i) > 0) And (SafetyData(2, i) > 0) Then
   '上限値超え 又は 下限値未満
   If (SafetyData(1, i) < AdSmpData(i)) Or (SafetyData(2, i) > AdSmpData(i)) Then
    Xer = Xer Or True
   End If
  ElseIf (SafetyData(1, i) > 0) And (SafetyData(2, i) <= 0) Then
   '上限値越え
   If (SafetyData(1, i) < AdSmpData(i)) Then
    Xer = Xer Or True
   End If
  ElseIf (SafetyData(1, i) <= 0) And (SafetyData(2, i) > 0) Then
   '下限値未満
   If (SafetyData(2, i) > AdSmpData(i)) Then
    Xer = Xer Or True
   End If
  Else
   'ﾁｪｯｸ無効
   Xer = Xer Or False
  End If
 Next i
 '戻り値の設定
 Ad_AllTimeCheck = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_Ad_AllTimeCheck:
 Xer = True
 Resume Next

End Function

