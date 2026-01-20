Attribute VB_Name = "Com_LK"
'now no use

Option Explicit
Option Base 0

Public Const LK_FieldNoMax = 128
Private Const SMV_Max = 328!
Private Const EV_Max = 2000!
Private Const RamClearStartAdr = "602E8C"
Private Const RamClearEndAdr = "605990"

'オブジェクト(Class)モジュール内では Public のユーザー定義型は定義できません。
'ＬＫ通信(送信)フォーマット
Public Type LK_Snd_FORMAT
  Header As String * 4         'ヘッダー
  Length As String * 3         'データ長:[OPC][D00]～[D??]
  OPCode As String * 2         'オペレーション
  D(0 To LK_FieldNoMax) As String        'ﾌｨｰﾙﾄﾞﾃﾞｰﾀ
  CRC As String * 4
End Type
'ＬＫ通信(受信)フォーマット
Public Type LK_Rcv_FORMAT
  Header As String * 4         'ヘッダー
  Length As String * 3         'データ長
  OPCode As String * 2         'オペレーション
  D(0 To LK_FieldNoMax) As String       'ﾌｨｰﾙﾄﾞﾃﾞｰﾀ
  CRC As String * 4
End Type
'ＬＫ通信ACKフォーマット
Public Type LK_Ack_Format
  Com_Result As Boolean
  Ana_SndData As LK_Snd_FORMAT
  Ana_RcvData As LK_Rcv_FORMAT
  Data_Snd As String
  Data_Rcv As String
  ErrCode As Integer
End Type

Public LK_Ack As LK_Ack_Format
Public LK_Com As New LK_Com
Public ReadRamData As ReadRamCmpDataFormat
Public AddressMapNo As Integer

Dim LK_Send As LK_Snd_FORMAT
Dim StartRamClearAddress As String
Dim NowRamClearAddress As String
Dim EndRamClearAddress As String
Dim S_PTI_Start As Boolean
Public Function LK_MainCom(ByRef SqDTmp As SqData_DBFormat, ByRef OpcAck As OpcAckInf, ByRef RamData As ReadRamCmpDataFormat) As Integer
'*************************************************
'機能説明：EX4ﾁｪｯｶｰ通信処理(メイン)
'種類　　：関数
'引数　　：無
'戻り値　：処理結果　True:送信異常　False:送信未処理
'*************************************************
Dim i As Integer
Dim RTmp As LK_Rcv_FORMAT
Dim Xer As Integer
Dim Ret As Boolean

 'エラー処理の設定
 On Error GoTo Ers_LK_MainCom
 '
 Ret = True
 '初期化処理
 If (InsideSenInit = False) Then
  '製品情報の初期化
  Ret = Ret And OpcInfClear(OpcAck)
  '製品情報(RAM)の初期化
  InsideSenInit = Ret And RamDataInitialize(RamData)
  NowRamClearAddress = Space(6)
  EndRamClearAddress = Space(6)
  AddressMapNo = 0
  S_PTI_Start = False
 End If
 '初期化が完了していない場合は、以降の処理は実行しない。
 If (LK_Com.LK_InitialFlg = False) Then
  Xer = -1
  GoTo EXXD
 Else
  '戻り値の初期化
  Xer = 1
 End If
 '変数の初期化
 Ret = Ret And LK_Com.LK_Snd_VInit(LK_Send)
 '要素分解
 Ret = Ret And LK_Com.DividerForLK(LK_Send.D(), SqDTmp.Snd_D, 2)
 If (Ret = False) Then
  '送信ｺﾏﾝﾄﾞ設定異常
  Xer = -4
  '終了処理へ
  GoTo EXXD
 End If
 '
 Select Case LK_Send.D(0)
  Case "MC"
   'RAMｸﾘｱ処理
   Xer = Com_MC(SqDTmp, OpcAck)
  Case Else
   '他ｺﾏﾝﾄﾞ送信時もRAMｸﾘｱ ｱﾄﾞﾚｽを初期化する
   NowRamClearAddress = Space(6)
   EndRamClearAddress = Space(6)
   'ﾍｯﾀﾞｰ等の設定
   LK_Send.Header = Trim(SqDTmp.SND_HD) + Space(8)
   LK_Send.Length = SqDTmp.SND_D_Len
   'OP部の設定
   LK_Send.OPCode = LK_Send.D(0)
   'LK_Send.D()からOP部を削除→ﾌｨｰﾙﾄﾞﾃﾞｰﾀのみに変更
   For i = 0 To LK_FieldNoMax - 1
    LK_Send.D(i) = LK_Send.D(i + 1)
   Next i
   LK_Send.D(LK_FieldNoMax) = Space(2)
   '送受信データの割り込み処理
   If (Len(Trim(LK_Send.OPCode)) >= 1) Then
    '送受信処理
    LK_Ack = LK_Com.LK_Com_Main(LK_Send)
    '送受信処理の結果確認
    If (LK_Ack.Com_Result = False) Then
     '送受信処理結果が異常の場合、処理を中止する
     Xer = LK_Ack.ErrCode
     GoTo EXXD
    Else
     '受信ﾃﾞｰﾀの解析
     Ret = Ret And LK_Analysis(LK_Ack.Ana_RcvData, LK_Send, OpcAck, RamData)
    End If
   Else
    '送信ｺﾏﾝﾄﾞ設定異常
    Xer = -4
   End If
 End Select
EXXD:
 '戻り値の設定
 LK_MainCom = IIf(LK_Ack.Com_Result And Ret, Xer, -1)
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_LK_MainCom:
 '送受信ﾌﾟﾛｸﾞﾗﾑ異常
 Xer = -5
 Ret = False
 GoTo EXXD

End Function
Private Function LK_Analysis(ByRef Tmp As LK_Rcv_FORMAT, ByRef SDtmp As LK_Snd_FORMAT, ByRef OpcInfTmp As OpcAckInf, ByRef RamDataInf As ReadRamCmpDataFormat) As Boolean
'*************************************************
'機能説明：製品情報の解析処理(コンテナ)
'種類　　：関数
'引数　　：無
'戻り値　：True→正常　False→異常
'備考　　：
'*************************************************
Dim i As Integer
Dim ii As Long
Dim jj As Long
Dim kk As Long
Dim Xer As Boolean
Dim Dy As Integer
Dim Hr As Integer
Dim Mt As Integer
Dim Nw As Variant
Dim TmpY As String
Dim TmpM As String
Dim TmpD As String
Dim Tmpp As String

 '戻り値の初期設定
 Xer = True
 'エラー処理の設定
 On Error GoTo Ers_LK_Analysis
 '
 Select Case Tmp.OPCode
  Case "91"
   'Software Read 11hの受信ﾃﾞｰﾀ
   AddressMapNo = CInt(CByte(Val("&H" + Tmp.D(60))) \ 16)
   RamDataInf.SoftVer(0) = Tmp.D(1)
   RamDataInf.SoftVer(1) = " " + Left$(Tmp.D(61), 1)
   RamDataInf.SoftVer(2) = " " + Right$(Tmp.D(61), 1)
   RamDataInf.SoftVer(3) = Tmp.D(62)
   RamDataInf.SoftVer(4) = Tmp.D(63)
  Case "87"
   'OPC 07hの受信ﾃﾞｰﾀ
   Select Case SDtmp.D(0)
    Case "F0"
     'RAMﾃﾞｰﾀの読み出し(直接ｱﾄﾞﾚｽ指定)
     ii = CLng("&H" + SDtmp.D(1) + SDtmp.D(2) + SDtmp.D(3))
     For jj = 0& To 127&
      kk = jj + ii
      Select Case kk
       Case &H600094
        'RAMﾃﾞｰﾀ Aｴﾘｱ：ｾﾝｻｵﾌﾟｼｮﾝ USDA Sensor
        RamDataInf.USDA_Sensor(0) = CInt(CByte("&H" & Tmp.D(jj)))
       Case &H600096
        'RAMﾃﾞｰﾀ Aｴﾘｱ：ｾﾝｻｵﾌﾟｼｮﾝ DHU Control
        RamDataInf.DHU_Control(0) = CInt(CByte("&H" & Tmp.D(jj)))
       Case &H6000A8
        'RAMﾃﾞｰﾀ Aｴﾘｱ：ｺﾝﾄﾛｰﾗ基本設定 DECOS Version
        RamDataInf.DECOS_Ver(0) = CInt(CByte("&H" & Tmp.D(jj)))
       Case &H6000AA
        'RAMﾃﾞｰﾀ Aｴﾘｱ：ｺﾝﾄﾛｰﾗ基本設定 ﾛｸﾞｲﾝﾀｰﾊﾞﾙ
        RamDataInf.Log_Interval(0) = CInt(CByte("&H" & Tmp.D(jj)))
        'RAMﾃﾞｰﾀ内は、0と2がテレコで記憶されている
        If (RamDataInf.Log_Interval(0) = 2) Then
         RamDataInf.Log_Interval(0) = 0
        ElseIf (RamDataInf.Log_Interval(0) = 0) Then
         RamDataInf.Log_Interval(0) = 2
        End If
       Case &H6000AC
        'RAMﾃﾞｰﾀ Aｴﾘｱ：ｺﾝﾄﾛｰﾗ基本設定 ﾁｬｰﾄﾚｽｾﾝｻ
        RamDataInf.ChartLessSensor(0) = CInt(CByte("&H" & Tmp.D(jj)))
       Case &H6000AE
        'RAMﾃﾞｰﾀ Aｴﾘｱ：ｺﾝﾄﾛｰﾗ基本設定 Porwer
        RamDataInf.Power(0) = CInt(CByte("&H" & Tmp.D(jj)))
       Case &H6000B0
        'RAMﾃﾞｰﾀ Aｴﾘｱ：ｺﾝﾄﾛｰﾗ基本設定 HP
        RamDataInf.Hp(0) = CInt(CByte("&H" & Tmp.D(jj)))
       Case &H6000B2
        'RAMﾃﾞｰﾀ Aｴﾘｱ：ｺﾝﾄﾛｰﾗ基本設定 DISP OffMode
        RamDataInf.DISP_OffMode(0) = CInt(CByte("&H" & Tmp.D(jj)))
       Case &H6000B4
        'RAMﾃﾞｰﾀ Aｴﾘｱ：ｺﾝﾄﾛｰﾗ基本設定 COMP LOAD
        RamDataInf.Comp_Load(0) = CInt(CByte("&H" & Tmp.D(jj)))
       Case &H6000B6
        'RAMﾃﾞｰﾀ Aｴﾘｱ：ｺﾝﾄﾛｰﾗ基本設定 REHEAT PIPING
        RamDataInf.Reheat_Piping(0) = CInt(CByte("&H" & Tmp.D(jj)))
       Case &H6000B8
        'RAMﾃﾞｰﾀ Aｴﾘｱ：ｺﾝﾄﾛｰﾗ基本設定 FA Setting
        RamDataInf.FA_Setting(0) = CInt(CByte("&H" & Tmp.D(jj)))
       Case &H61FF14
        'RAMﾃﾞｰﾀ Bｴﾘｱ：ｾﾝｻｵﾌﾟｼｮﾝ USDA Sensor
        RamDataInf.USDA_Sensor(1) = CInt(CByte("&H" & Tmp.D(jj)))
       Case &H61FF16
        'RAMﾃﾞｰﾀ Bｴﾘｱ：ｾﾝｻｵﾌﾟｼｮﾝ DHU Control
        RamDataInf.DHU_Control(1) = CInt(CByte("&H" & Tmp.D(jj)))
       Case &H61FF28
        'RAMﾃﾞｰﾀ Bｴﾘｱ：ｺﾝﾄﾛｰﾗ基本設定 DECOS Version
        RamDataInf.DECOS_Ver(1) = CInt(CByte("&H" & Tmp.D(jj)))
       Case &H61FF2A
        'RAMﾃﾞｰﾀ Bｴﾘｱ：ｺﾝﾄﾛｰﾗ基本設定 ﾛｸﾞｲﾝﾀｰﾊﾞﾙ
        RamDataInf.Log_Interval(1) = CInt(CByte("&H" & Tmp.D(jj)))
        'RAMﾃﾞｰﾀ内は、0と2がテレコで記憶されている
        If (RamDataInf.Log_Interval(1) = 2) Then
         RamDataInf.Log_Interval(1) = 0
        ElseIf (RamDataInf.Log_Interval(1) = 0) Then
         RamDataInf.Log_Interval(1) = 2
        End If
       Case &H61FF2C
        'RAMﾃﾞｰﾀ Bｴﾘｱ：ｺﾝﾄﾛｰﾗ基本設定 ﾁｬｰﾄﾚｽｾﾝｻ
        RamDataInf.ChartLessSensor(1) = CInt(CByte("&H" & Tmp.D(jj)))
       Case &H61FF2E
        'RAMﾃﾞｰﾀ Bｴﾘｱ：ｺﾝﾄﾛｰﾗ基本設定 Porwer
        RamDataInf.Power(1) = CInt(CByte("&H" & Tmp.D(jj)))
       Case &H61FF30
        'RAMﾃﾞｰﾀ Bｴﾘｱ：ｺﾝﾄﾛｰﾗ基本設定 HP
        RamDataInf.Hp(1) = CInt(CByte("&H" & Tmp.D(jj)))
       Case &H61FF32
        'RAMﾃﾞｰﾀ Bｴﾘｱ：ｺﾝﾄﾛｰﾗ基本設定 DISP OffMode
        RamDataInf.DISP_OffMode(1) = CInt(CByte("&H" & Tmp.D(jj)))
       Case &H61FF34
        'RAMﾃﾞｰﾀ Bｴﾘｱ：ｺﾝﾄﾛｰﾗ基本設定 COMP LOAD
        RamDataInf.Comp_Load(1) = CInt(CByte("&H" & Tmp.D(jj)))
       Case &H61FF36
        'RAMﾃﾞｰﾀ Bｴﾘｱ：ｺﾝﾄﾛｰﾗ基本設定 REHEAT PIPING
        RamDataInf.Reheat_Piping(1) = CInt(CByte("&H" & Tmp.D(jj)))
       Case &H61FF38
        'RAMﾃﾞｰﾀ Bｴﾘｱ：ｺﾝﾄﾛｰﾗ基本設定 FA Setting
        RamDataInf.FA_Setting(1) = CInt(CByte("&H" & Tmp.D(jj)))
       Case &H60EC2E
        'RAMﾃﾞｰﾀ     ：ｵﾌﾟｼｮﾝ設定 ﾁｬｰﾄﾚｽｱﾗｰﾑ
        RamDataInf.ChartLessAlerm = CInt(CByte("&H" & Tmp.D(jj)))
       Case &H60EC30
        'RAMﾃﾞｰﾀ     ：ｵﾌﾟｼｮﾝ設定 USDA設定
        RamDataInf.USDA_Setting = CInt(CByte("&H" & Tmp.D(jj)))
       Case &H60EC32
        'RAMﾃﾞｰﾀ     ：ｵﾌﾟｼｮﾝ設定 H001 ｵﾌｾｯﾄ値：1
        RamDataInf.H001 = CInt(CByte("&H" & Tmp.D(jj))) + 1
       Case &H60EC34
        'RAMﾃﾞｰﾀ     ：ｵﾌﾟｼｮﾝ設定 H002 ｵﾌｾｯﾄ値：1
        RamDataInf.H002 = CInt(CByte("&H" & Tmp.D(jj))) + 1
       Case &H60EC36
        'RAMﾃﾞｰﾀ     ：ｵﾌﾟｼｮﾝ設定 H003 ｵﾌｾｯﾄ値：1
        RamDataInf.H003 = CInt(CByte("&H" & Tmp.D(jj))) + 1
       Case &H60EC38
        'RAMﾃﾞｰﾀ     ：ｵﾌﾟｼｮﾝ設定 H004 ｵﾌｾｯﾄ値：1
        RamDataInf.H004 = CInt(CByte("&H" & Tmp.D(jj))) + 1
       Case &H60EC3A
        'RAMﾃﾞｰﾀ     ：ｵﾌﾟｼｮﾝ設定 H005 ｵﾌｾｯﾄ値：1
        RamDataInf.H005 = CInt(CByte("&H" & Tmp.D(jj))) + 1
       Case &H60EC3C
        'RAMﾃﾞｰﾀ     ：ｵﾌﾟｼｮﾝ設定 H006 ｵﾌｾｯﾄ値：1
        RamDataInf.H006 = CInt(CByte("&H" & Tmp.D(jj))) + 1
       Case &H60EC3E
        'RAMﾃﾞｰﾀ     ：ｵﾌﾟｼｮﾝ設定 D1xx ｵﾌｾｯﾄ値：1
        RamDataInf.D1xx = CInt(CByte("&H" & Tmp.D(jj))) + 1
       Case &H60EC40
        'RAMﾃﾞｰﾀ     ：ｵﾌﾟｼｮﾝ設定 D2xx ｵﾌｾｯﾄ値：1
        RamDataInf.D2xx = CInt(CByte("&H" & Tmp.D(jj))) + 1
       Case &H60EC42
        'RAMﾃﾞｰﾀ     ：ｵﾌﾟｼｮﾝ設定 D3xx ｵﾌｾｯﾄ値：1
        RamDataInf.D3xx = CInt(CByte("&H" & Tmp.D(jj))) + 1
       Case &H60EC44
        'RAMﾃﾞｰﾀ     ：ｵﾌﾟｼｮﾝ設定 D1-x ｵﾌｾｯﾄ値：1
        RamDataInf.D_1x = CInt(CByte("&H" & Tmp.D(jj))) + 1
       Case &H60EC46
        'RAMﾃﾞｰﾀ     ：ｵﾌﾟｼｮﾝ設定 D2-x ｵﾌｾｯﾄ値：1
        RamDataInf.D_2x = CInt(CByte("&H" & Tmp.D(jj))) + 1
       Case &H60EC48
        'RAMﾃﾞｰﾀ     ：ｵﾌﾟｼｮﾝ設定 C/F
        RamDataInf.CorF = CInt(CByte("&H" & Tmp.D(jj)))
       Case &HFFF42F, &HFFF443
        '｢SET｣ｷｰの取得
        If ((kk = &HFFF42F) And (AddressMapNo = 2)) Or ((kk = &HFFF443) And (AddressMapNo = 3)) Then
         OpcInfTmp.SetKey = IIf(CByte("&H" & Tmp.D(jj)) = 1, True, False)
        End If
       Case &HFFF430, &HFFF444
        '｢SELECT｣ｷｰの取得
        If ((kk = &HFFF430) And (AddressMapNo = 2)) Or ((kk = &HFFF444) And (AddressMapNo = 3)) Then
         OpcInfTmp.SelectKey = IIf(CByte("&H" & Tmp.D(jj)) = 1, True, False)
        End If
       Case &HFFF431, &HFFF445
        '｢UP｣ｷｰの取得
        If ((kk = &HFFF431) And (AddressMapNo = 2)) Or ((kk = &HFFF445) And (AddressMapNo = 3)) Then
         OpcInfTmp.UpKey = IIf(CByte("&H" & Tmp.D(jj)) = 1, True, False)
        End If
       Case &HFFF432, &HFFF446
        '｢DOWN｣ｷｰの取得
        If ((kk = &HFFF432) And (AddressMapNo = 2)) Or ((kk = &HFFF446) And (AddressMapNo = 3)) Then
         OpcInfTmp.DownKey = IIf(CByte("&H" & Tmp.D(jj)) = 1, True, False)
        End If
       Case &HFFF433, &HFFF447
        '｢ENTER｣ｷｰの取得
        If ((kk = &HFFF433) And (AddressMapNo = 2)) Or ((kk = &HFFF447) And (AddressMapNo = 3)) Then
         OpcInfTmp.EnterKey = IIf(CByte("&H" & Tmp.D(jj)) = 1, True, False)
        End If
       Case &HFFF434, &HFFF448
        '｢C/F｣ｷｰの取得
        If ((kk = &HFFF434) And (AddressMapNo = 2)) Or ((kk = &HFFF448) And (AddressMapNo = 3)) Then
         OpcInfTmp.CfKey = IIf(CByte("&H" & Tmp.D(jj)) = 1, True, False)
        End If
       Case &HFFF435, &HFFF449
        '｢CHART｣ｷｰの取得
        If ((kk = &HFFF435) And (AddressMapNo = 2)) Or ((kk = &HFFF449) And (AddressMapNo = 3)) Then
         OpcInfTmp.ChartKey = IIf(CByte("&H" & Tmp.D(jj)) = 1, True, False)
        End If
       Case &HFFF436, &HFFF44A
        '｢G-SET｣ｷｰの取得
        If ((kk = &HFFF436) And (AddressMapNo = 2)) Or ((kk = &HFFF44A) And (AddressMapNo = 3)) Then
         OpcInfTmp.GSetkey = IIf(CByte("&H" & Tmp.D(jj)) = 1, True, False)
        End If
       Case &HFFF437, &HFFF44B
        '｢MANUAL DEFROST｣ｷｰの取得
        If ((kk = &HFFF437) And (AddressMapNo = 2)) Or ((kk = &HFFF44B) And (AddressMapNo = 3)) Then
         OpcInfTmp.ManualDefrostKey = IIf(CByte("&H" & Tmp.D(jj)) = 1, True, False)
        End If
       Case &HFFF438, &HFFF44C
        '｢UNIT ON｣ｷｰの取得
        If ((kk = &HFFF438) And (AddressMapNo = 2)) Or ((kk = &HFFF44C) And (AddressMapNo = 3)) Then
         OpcInfTmp.UnitOnOffKey = IIf(CByte("&H" & Tmp.D(jj)) = 1, True, False)
        End If
       Case &HFFF452, &H61301C
        'SMVの開度(全開 328ﾊﾟﾙｽ：0～100%) LXE10E-A**
        '&HFFF452:上位ﾃﾞｰﾀ　&HFFF453:下位ﾃﾞｰﾀ
        'SMVの開度(全開 328ﾊﾟﾙｽ：0～100%) LXE10E-1:ﾏｰｽｸ
        '&H61301C:上位ﾃﾞｰﾀ　&H61301D:下位ﾃﾞｰﾀ
        If ((kk = &HFFF452) And (AddressMapNo = 2)) Or ((kk = &H61301C) And (AddressMapNo = 3)) Then
         OpcInfTmp.SMV = CSng(CInt("&h" + Tmp.D(jj) + Tmp.D(jj + 1)) / SMV_Max)
        End If
       Case &H601B96 ', &H601B97
        '開口部の開度(流量 1ﾘｭｰﾍﾞｰ単位) ﾏｰｽｸ
        '&H601B96:上位ﾃﾞｰﾀ　&H601B97:下位ﾃﾞｰﾀ
        If (kk = &H601B96) And (AddressMapNo = 3) Then
         OpcInfTmp.FlowVol(1) = CSng(CInt("&h" + Tmp.D(jj) + Tmp.D(jj + 1)))
        End If
       Case &HFFF476 ', &HFFF477
        '開口部の開度(長さ 0.1mm単位) ﾏｰｽｸ
        '&HFFF476:上位ﾃﾞｰﾀ　&HFFF477:下位ﾃﾞｰﾀ
        If (kk = &HFFF476) And (AddressMapNo = 3) Then
         OpcInfTmp.FlowVol(2) = CSng(CInt("&h" + Tmp.D(jj) + Tmp.D(jj + 1)) / 0.1)
        End If
       Case Else
        '特に何もしない
      End Select
     Next jj
    Case "01"
     'RAMﾃﾞｰﾀの読み出し(ページ指定：1ページ目)
     '吹き出し温度
     OpcInfTmp.SS = CSng(CInt("&h" + Tmp.D(0) + Tmp.D(1))) * 0.1
     '吸い込み温度
     OpcInfTmp.RS = CSng(CInt("&h" + Tmp.D(6) + Tmp.D(7))) * 0.1
     'DCHS：吐出管温度
     OpcInfTmp.Tds(1) = CSng(CInt("&h" + Tmp.D(12) + Tmp.D(13))) * 0.1
     'AMB：外気温度
     OpcInfTmp.Ta = CSng(CInt("&h" + Tmp.D(14) + Tmp.D(15))) * 0.1
     'EOS：熱交温度
     OpcInfTmp.EOS = CSng(CInt("&h" + Tmp.D(16) + Tmp.D(17))) * 0.1
     'HPT：高圧圧力センサ(KPa単位→MPa単位)
     OpcInfTmp.Hp(1) = CSng(CInt("&h" + Tmp.D(20) + Tmp.D(21))) / 1000!
     'LPT：低圧圧力センサ(KPa単位→MPa単位)
     OpcInfTmp.Lp = CSng(CInt("&h" + Tmp.D(26) + Tmp.D(27))) / 1000!
     'CT1:圧縮機電流
     OpcInfTmp.CT(1) = CSng(CInt("&h" + Tmp.D(38) + Tmp.D(39))) * 0.01
     'CT2総合電流
     OpcInfTmp.CT(2) = CSng(CInt("&h" + Tmp.D(40) + Tmp.D(41))) * 0.01
     'R-S間の電圧
     OpcInfTmp.Voltage(1) = CSng(CInt("&h" + Tmp.D(34) + Tmp.D(35))) * 0.1
     'T-S間の電圧
     OpcInfTmp.Voltage(2) = CSng(CInt("&h" + Tmp.D(36) + Tmp.D(37))) * 0.1
     '正相/逆相（0:False 逆相　1:True 正相）
     OpcInfTmp.NorPhase = IIf((CInt("&h" + Tmp.D(115)) = 0), False, True)
     'WPS作動状態
     OpcInfTmp.WPS = IIf((CInt("&h" + Tmp.D(116)) = 0), False, True)
    Case "02"
     'RAMﾃﾞｰﾀの読み出し(ページ指定：2ページ目)
     'ｴﾗｰ情報の取得
     For i = 10 To 121
      '資料中のRAMｱﾄﾞﾚｽは 1～となっているが、ﾌｨｰﾙﾄﾞ番号は 0～である。
      'ゆえに、Tmp.D(i - 1)として差異を解消する
      '(ﾌﾟﾛｸﾞﾗﾑ入力後、この事実が判明→変更するのが面倒だから、これで行こう！！)
      If (CInt("&H" + Tmp.D(i - 1)) > 0) Then
       If (i < 51) Or (i > 54) Then
        'S-PTIでは、OK。だけど 異常ｺｰﾄﾞ(E425～E429・E423)は発生する
        'なぜ？→無視設定にする
        Exit For
       Else
        Debug.Print i
       End If
      End If
     Next i
     '異常ｺｰﾄﾞ識別情報の設定
     '資料中のRAMｱﾄﾞﾚｽは 1～となっているが、ﾌｨｰﾙﾄﾞ番号は 0～である事に注意する
     Select Case i
      Case Is <= 22
       OpcInfTmp.KeyWordOfErr = "F"
      Case Is <= 65
       OpcInfTmp.KeyWordOfErr = "E"
      Case Is <= 78
       OpcInfTmp.KeyWordOfErr = "F"
      Case Is <= 121
       OpcInfTmp.KeyWordOfErr = "E"
      Case Else
       'ｴﾗｰｺｰﾄﾞがない場合
       '他ページにて読み込んだ異常情報を消去しないようにするため
       If (OpcInfTmp.ErrCode = 0) Then
        OpcInfTmp.KeyWordOfErr = ""
        OpcInfTmp.ErrCode = 0
       End If
       '異常がない場合は、異常ｺｰﾄﾞの設定処理をｽｷｯﾌﾟする
       GoTo Jmp_RcvOp87_02Page
     End Select
     '異常ｺｰﾄﾞの設定
     Select Case i
      Case 10
       OpcInfTmp.ErrCode = 109
      Case 11
       OpcInfTmp.ErrCode = 111
      Case 12
       OpcInfTmp.ErrCode = 301
      Case 13
       OpcInfTmp.ErrCode = 401
      Case 14
       OpcInfTmp.ErrCode = 403
      Case 15
       OpcInfTmp.ErrCode = 603
      Case 16
       OpcInfTmp.ErrCode = 701
      Case 17
       OpcInfTmp.ErrCode = 705
      Case 18
       OpcInfTmp.ErrCode = 803
      Case 19
       'とりあえず
       OpcInfTmp.ErrCode = 998
      Case 20
       'とりあえず
       OpcInfTmp.ErrCode = 998
      Case 21
       'とりあえず
       OpcInfTmp.ErrCode = 998
      Case 22
       'とりあえず
       OpcInfTmp.ErrCode = 998
      Case 23
       OpcInfTmp.ErrCode = 406
      Case 24
       OpcInfTmp.ErrCode = 407
      Case 25
       OpcInfTmp.ErrCode = 101
      Case 26
       OpcInfTmp.ErrCode = 103
      Case 27
       OpcInfTmp.ErrCode = 105
      Case 28
       OpcInfTmp.ErrCode = 107
      Case 29
       OpcInfTmp.ErrCode = 109
      Case 30
       OpcInfTmp.ErrCode = 201
      Case 31
       OpcInfTmp.ErrCode = 203
      Case 32
       OpcInfTmp.ErrCode = 205
      Case 33
       OpcInfTmp.ErrCode = 207
      Case 34
       OpcInfTmp.ErrCode = 303
      Case 35
       OpcInfTmp.ErrCode = 305
      Case 36
       OpcInfTmp.ErrCode = 307
      Case 37
       OpcInfTmp.ErrCode = 311
      Case 38
       OpcInfTmp.ErrCode = 313
      Case 39
       OpcInfTmp.ErrCode = 315
      Case 40
       OpcInfTmp.ErrCode = 401
      Case 41
       OpcInfTmp.ErrCode = 403
      Case 42
       OpcInfTmp.ErrCode = 405
      Case 43
       OpcInfTmp.ErrCode = 409
      Case 44
       OpcInfTmp.ErrCode = 411
      Case 45
       OpcInfTmp.ErrCode = 413
      Case 46
       OpcInfTmp.ErrCode = 415
      Case 25
       OpcInfTmp.ErrCode = 101
      Case 24
       OpcInfTmp.ErrCode = 407
      Case 23
       OpcInfTmp.ErrCode = 406
      Case 40
       OpcInfTmp.ErrCode = 401
      Case 41
       OpcInfTmp.ErrCode = 403
      Case 42
       OpcInfTmp.ErrCode = 405
      Case 43
       OpcInfTmp.ErrCode = 409
      Case 44
       OpcInfTmp.ErrCode = 411
      Case 47
       OpcInfTmp.ErrCode = 417
      Case 48
       OpcInfTmp.ErrCode = 419
      Case 49
       OpcInfTmp.ErrCode = 421
      Case 50
       OpcInfTmp.ErrCode = 423
      Case 51 To 54
       'S-PTIでは、OK。だけど 異常ｺｰﾄﾞ(E425～E429・E423)は発生する
       'なぜ？
       OpcInfTmp.ErrCode = 0
      Case 58
       OpcInfTmp.ErrCode = 801
      Case 59
       OpcInfTmp.ErrCode = 805
      Case 60
       OpcInfTmp.ErrCode = 402
      Case 62
       OpcInfTmp.ErrCode = 404
      Case 63
       OpcInfTmp.ErrCode = 433
      Case 64
       OpcInfTmp.ErrCode = 901
      Case Is <= 64
       'とりあえず
       OpcInfTmp.ErrCode = 999
      Case 65
       OpcInfTmp.ErrCode = 101
      Case 66
       OpcInfTmp.ErrCode = 109
      Case 67
       OpcInfTmp.ErrCode = 111
      Case 68
       OpcInfTmp.ErrCode = 301
      Case 69
       OpcInfTmp.ErrCode = 401
      Case 70
       OpcInfTmp.ErrCode = 403
      Case 71
       OpcInfTmp.ErrCode = 603
      Case 72
       OpcInfTmp.ErrCode = 701
      Case 73
       OpcInfTmp.ErrCode = 705
      Case 74
       OpcInfTmp.ErrCode = 803
      Case 75
       '予備
       OpcInfTmp.ErrCode = 901
      Case 76
       '予備
       OpcInfTmp.ErrCode = 902
      Case 77
       '予備
       OpcInfTmp.ErrCode = 903
      Case 78
       '予備
       OpcInfTmp.ErrCode = 904
      Case 79
       OpcInfTmp.ErrCode = 406
      Case 80
       OpcInfTmp.ErrCode = 407
      Case 81
       OpcInfTmp.ErrCode = 101
      Case 82
       OpcInfTmp.ErrCode = 103
      Case 83
       OpcInfTmp.ErrCode = 105
      Case 84
       OpcInfTmp.ErrCode = 107
      Case 85
       OpcInfTmp.ErrCode = 109
      Case 86
       OpcInfTmp.ErrCode = 201
      Case 87
       OpcInfTmp.ErrCode = 203
      Case 88
       OpcInfTmp.ErrCode = 205
      Case 89
       OpcInfTmp.ErrCode = 207
      Case 90
       OpcInfTmp.ErrCode = 303
      Case 91
       OpcInfTmp.ErrCode = 305
      Case 92
       OpcInfTmp.ErrCode = 307
      Case 93
       OpcInfTmp.ErrCode = 311
      Case 94
       OpcInfTmp.ErrCode = 313
      Case 95
       OpcInfTmp.ErrCode = 315
      Case 96
       OpcInfTmp.ErrCode = 401
      Case 97
       OpcInfTmp.ErrCode = 403
      Case 98
       OpcInfTmp.ErrCode = 405
      Case 99
       OpcInfTmp.ErrCode = 409
      Case 100
       OpcInfTmp.ErrCode = 411
      Case 101
       OpcInfTmp.ErrCode = 413
      Case 102
       OpcInfTmp.ErrCode = 415
      Case 103
       OpcInfTmp.ErrCode = 417
      Case 104
       OpcInfTmp.ErrCode = 419
      Case 105
       OpcInfTmp.ErrCode = 421
      Case 106
       OpcInfTmp.ErrCode = 423
      Case 107
       OpcInfTmp.ErrCode = 425
      Case 108
       OpcInfTmp.ErrCode = 427
      Case 109
       OpcInfTmp.ErrCode = 429
      Case 110
       OpcInfTmp.ErrCode = 430
      Case 111
       OpcInfTmp.ErrCode = 603
      Case 112
       OpcInfTmp.ErrCode = 607
      Case 113
       '瞬停
       OpcInfTmp.ErrCode = 609
      Case 114
       OpcInfTmp.ErrCode = 801
      Case 115
       OpcInfTmp.ErrCode = 805
      Case 116
       OpcInfTmp.ErrCode = 807
      Case 117
       OpcInfTmp.ErrCode = 402
      Case 118
       OpcInfTmp.ErrCode = 404
      Case 119
       OpcInfTmp.ErrCode = 433
      Case 120
       OpcInfTmp.ErrCode = 901
      Case 121
       'PTIｺｰﾄﾞ
       OpcInfTmp.ErrCode = 903
      Case Else
       'それ以外
       '他ページにて読み込んだ異常情報を消去しないようにするため
       If (OpcInfTmp.ErrCode = 0) Then
        OpcInfTmp.KeyWordOfErr = ""
        OpcInfTmp.ErrCode = 999
       End If
     End Select
Jmp_RcvOp87_02Page:
    Case "03"
     'RAMﾃﾞｰﾀの読み出し(ページ指定：3ページ目)
     If (OpcInfTmp.S_PTI_StepNo >= 47) And (OpcInfTmp.S_PTI_StepNo <= 66) And (S_PTI_Start = False) Then
      'HPS作動圧：高圧圧力センサ(KPa単位→MPa単位)
      OpcInfTmp.S_PTI_P061HPT = CSng(CInt("&h" + Tmp.D(54) + Tmp.D(55)) / 1000)
      'HPS復帰圧：高圧圧力センサ(KPa単位→MPa単位)
      OpcInfTmp.S_PTI_P062HPT = CSng(CInt("&h" + Tmp.D(56) + Tmp.D(57)) / 1000)
      '
      OpcInfTmp.S_PTI_P161CT1 = CSng(CInt("&h" + Tmp.D(58) + Tmp.D(59)) * 0.01)
      OpcInfTmp.S_PTI_P162CT1 = CSng(CInt("&h" + Tmp.D(60) + Tmp.D(61)) * 0.01)
      '
      OpcInfTmp.S_PTI_P18CT1 = CSng(CInt("&h" + Tmp.D(62) + Tmp.D(63)) * 0.01)
      '
      OpcInfTmp.S_PTI_P20CT1 = CSng(CInt("&h" + Tmp.D(64) + Tmp.D(65)) * 0.01)
      OpcInfTmp.S_PTI_P20RS = CSng(CInt("&h" + Tmp.D(66) + Tmp.D(67)) * 0.1)
      OpcInfTmp.S_PTI_P20SS = CSng(CInt("&h" + Tmp.D(68) + Tmp.D(69)) * 0.1)
      '
      OpcInfTmp.S_PTI_P22RS = CSng(CInt("&h" + Tmp.D(72) + Tmp.D(73)) * 0.1)
      OpcInfTmp.S_PTI_P22SS = CSng(CInt("&h" + Tmp.D(74) + Tmp.D(75)) * 0.1)
      '
      OpcInfTmp.S_PTI_P24CT1 = CSng(CInt("&h" + Tmp.D(76) + Tmp.D(77)) * 0.01)
      '
      OpcInfTmp.S_PTI_P26RS = CSng(CInt("&h" + Tmp.D(78) + Tmp.D(79)) * 0.1)
      OpcInfTmp.S_PTI_P26SS = CSng(CInt("&h" + Tmp.D(80) + Tmp.D(81)) * 0.1)
      '
      OpcInfTmp.S_PTI_P28RS = CSng(CInt("&h" + Tmp.D(82) + Tmp.D(83)) * 0.1)
      OpcInfTmp.S_PTI_P28SS = CSng(CInt("&h" + Tmp.D(84) + Tmp.D(85)) * 0.1)
      '
      OpcInfTmp.S_PTI_P301HPT = CSng(CInt("&h" + Tmp.D(88) + Tmp.D(89)) / 1000)
      OpcInfTmp.S_PTI_P302HPT = CSng(CInt("&h" + Tmp.D(90) + Tmp.D(91)) / 1000)
      '
      OpcInfTmp.S_PTI_P321HPT = CSng(CInt("&h" + Tmp.D(92) + Tmp.D(93)) / 1000)
      OpcInfTmp.S_PTI_P322HPT = CSng(CInt("&h" + Tmp.D(94) + Tmp.D(95)) / 1000)
     End If
     'S-PTIでのｴﾗｰ情報の取得
     '資料中のRAMｱﾄﾞﾚｽは 1～となっているが、ﾌｨｰﾙﾄﾞ番号は 0～である。
     'ゆえに、Tmp.D(i - 1)として差異を解消する
     '(ﾌﾟﾛｸﾞﾗﾑ入力後、この事実が判明→変更するのが面倒だから、これで行こう！！)
     For i = 97 To 120
      'S-PTIの目視確認にて、合格判定の場合は異常ｺｰﾄﾞを無視する
      If (CInt("&H" + Tmp.D(i - 1)) > 0) And (S_PTI_VisualChkErr = True) Then
       Exit For
      End If
     Next i
     '異常ｺｰﾄﾞ識別情報の設定
     Select Case i
      Case Is <= 120
       OpcInfTmp.KeyWordOfErr = "J"
      Case Else
       'ｴﾗｰｺｰﾄﾞがない場合
       '他ページにて読み込んだ異常情報を消去しないようにするため
       If (OpcInfTmp.ErrCode = 0) Then
        OpcInfTmp.KeyWordOfErr = ""
        OpcInfTmp.ErrCode = 0
       End If
       '異常がない場合は、異常ｺｰﾄﾞの設定処理をｽｷｯﾌﾟする
       GoTo Jmp_RcvOp87_03Page
     End Select
     '異常ｺｰﾄﾞの設定
     Select Case i
      Case 97
       OpcInfTmp.ErrCode = 61
      Case 98
       OpcInfTmp.ErrCode = 62
      Case 99
       OpcInfTmp.ErrCode = 63
      Case 100
       OpcInfTmp.ErrCode = 64
      Case 101
       OpcInfTmp.ErrCode = 65
      Case 102
       OpcInfTmp.ErrCode = 81
      Case 103
       OpcInfTmp.ErrCode = 101
      Case 104
       OpcInfTmp.ErrCode = 121
      Case 105
       OpcInfTmp.ErrCode = 141
      Case 106
       OpcInfTmp.ErrCode = 161
      Case 107
       OpcInfTmp.ErrCode = 201
      Case 108
       OpcInfTmp.ErrCode = 221
      Case 109
       OpcInfTmp.ErrCode = 241
      Case 110
       OpcInfTmp.ErrCode = 281
      Case 111
       OpcInfTmp.ErrCode = 301
      Case 112
       OpcInfTmp.ErrCode = 321
      Case 113
       OpcInfTmp.ErrCode = 501
      Case 114
       OpcInfTmp.ErrCode = 502
      Case 115
       OpcInfTmp.ErrCode = 701
      Case 116
       OpcInfTmp.ErrCode = 901
      Case 117
       OpcInfTmp.ErrCode = 902
      Case 118
       '予備
       OpcInfTmp.ErrCode = 903
      Case 119
       'EV作動不良
       OpcInfTmp.ErrCode = 291
      Case 120
       '予備
       OpcInfTmp.ErrCode = 905
      Case Else
       'それ以外
       '他ページにて読み込んだ異常情報を消去しないようにするため
       If (OpcInfTmp.ErrCode = 0) Then
        OpcInfTmp.KeyWordOfErr = ""
        OpcInfTmp.ErrCode = 999
       End If
     End Select
Jmp_RcvOp87_03Page:
    Case "04"
     'RAMﾃﾞｰﾀの読み出し(ページ指定：4ページ目)
     '電子ﾚｺｰﾀﾞ出力情報 1:SS　0:RS
     OpcInfTmp.Rec_Rs_Ss = IIf((CByte("&h" + Tmp.D(51)) And &H40) > 0, 1, 0)
     'S-PTIの状態
     OpcInfTmp.S_PTI_StepNo = CByte("&h" + Tmp.D(55))
     'S-PTIがｽﾃｯﾌﾟ32まで実行した場合に、S-PTIを実行したと判断する
     If (OpcInfTmp.S_PTI_StepNo = 66) Then
      S_PTI_Start = True
     End If
     OpcInfTmp.S_PTI_End = IIf((Tmp.D(55) = "FF") And S_PTI_Start, True, False)
    Case "09"
     'RAMﾃﾞｰﾀの読み出し(ページ指定：9ページ目)
     'DSS：吹き出し温度(レコーダ用)
     OpcInfTmp.DSS = CSng(CInt("&h" + Tmp.D(116) + Tmp.D(117))) * 0.1
     'DRS：吸い込み温度(レコーダ用)
     OpcInfTmp.DRS = CSng(CInt("&h" + Tmp.D(118) + Tmp.D(119))) * 0.1
     'EIS：蒸発器入口温度
     OpcInfTmp.EIS = CSng(CInt("&h" + Tmp.D(122) + Tmp.D(123))) * 0.1
     'SGS：吸入温度
     OpcInfTmp.Ts = CSng(CInt("&h" + Tmp.D(124) + Tmp.D(125))) * 0.1
     'EV開度(全開 2000ﾊﾟﾙｽ：0～100%) EV情報は2倍されて送られてくる。
     OpcInfTmp.EV(1) = CSng(CInt("&h" + Tmp.D(126) + Tmp.D(127))) / 2! / EV_Max
    Case Else
     '特に何もしない
   End Select
  Case "F7"
   'OPC 77hの受信ﾃﾞｰﾀ
   Select Case SDtmp.D(0)
    Case "22"
     '現在時刻設定の読み出し
     OpcInfTmp.SetYear = Format$((CByte("&h" + Tmp.D(4)) And &H7F), "00")
     OpcInfTmp.SetMonth = Format$((CByte("&h" + Tmp.D(5)) And &HF), "00")
     OpcInfTmp.SetDay = Format$((CByte("&h" + Tmp.D(6)) And &H1F), "00")
     OpcInfTmp.SetHour = Format$((CByte("&h" + Tmp.D(7)) And &H1F), "00")
     OpcInfTmp.SetMinute = Format$((CByte("&h" + Tmp.D(8)) And &H3F), "00")
     OpcInfTmp.SetSecond = Format$((CByte("&h" + Tmp.D(9)) And &H3F), "00")
     'パソコンとの年月日の差を計算する
     '時間ﾃﾞｰﾀ
     Nw = Time$
     '日付ﾃﾞｰﾀ
     Tmpp = CStr(Now())
     '年の抽出
     i = InStr(1, Tmpp, "/")
     TmpY = Left$(Tmpp, i - 1)
     Tmpp = Mid$(Tmpp, i + 1)
     '月の抽出
     i = InStr(1, Tmpp, "/")
     TmpM = Left$(Tmpp, i - 1)
     Tmpp = Mid$(Tmpp, i + 1)
     '日の抽出
     i = InStr(1, Tmpp, " ")
     TmpD = Left$(Tmpp, i - 1)
     '年月日の差の計算
     Dy = CInt(DateSerial("20" + OpcInfTmp.SetYear, OpcInfTmp.SetMonth, OpcInfTmp.SetDay) - DateSerial(TmpY, TmpM, TmpD))
     'パソコンとの時間差を計算する
     Hr = CInt(Val(OpcInfTmp.SetHour) - Hour(Nw))
     Mt = CInt(Val(OpcInfTmp.SetMinute) - Minute(Nw))
     'GMTの計算
     RamDataInf.GMT = CSng(Dy * 24) + CSng(Hr) + (CSng(Mt) / 60!)
    Case Else
     '特に何もしない
   End Select
  Case "92"
   '
  Case Else
   '特に何もしない
 End Select
EXXD:
'戻り値の設定
 LK_Analysis = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_LK_Analysis:
 Xer = False
 Resume Next

End Function
Public Function RamDataInitialize(ByRef Tmp As ReadRamCmpDataFormat) As Boolean
'*************************************************
'機能説明：製品情報の初期化(コンテナ)
'種類　　：関数
'引数　　：無
'戻り値　：True→正常　False→異常
'備考　　：
'*************************************************
Dim i As Integer
Dim Xer As Boolean

 'エラー処理の設定
 On Error GoTo Ers_RamDataInitialize
 '戻り値の初期化
 Xer = True
 '初期設定
 For i = 0 To 4
  Tmp.SoftVer(i) = Space(2)
 Next i
 For i = 0 To 1
  Tmp.USDA_Sensor(i) = -1
  Tmp.DHU_Control(i) = -1
  Tmp.DECOS_Ver(i) = -1
  Tmp.Log_Interval(i) = -1
  Tmp.ChartLessSensor(i) = -1
  Tmp.Power(i) = -1
  Tmp.Hp(i) = -1
  Tmp.DISP_OffMode(i) = -1
  Tmp.Comp_Load(i) = -1
  Tmp.Reheat_Piping(i) = -1
 Next i
 Tmp.ChartLessAlerm = -1
 Tmp.USDA_Setting = -1
 Tmp.H001 = -1
 Tmp.H002 = -1
 Tmp.H003 = -1
 Tmp.H004 = -1
 Tmp.H005 = -1
 Tmp.H006 = -1
 Tmp.D1xx = -1
 Tmp.D2xx = -1
 Tmp.D3xx = -1
 Tmp.D_1x = -1
 Tmp.D_2x = -1
 Tmp.CorF = -1
 Tmp.GMT = -99
 Tmp.RamFileName = Space(128)
 Tmp.RamFileTitle = Space(128)
EXXD:
 '戻り値の設定
 RamDataInitialize = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_RamDataInitialize:
 Xer = False
 Resume Next

End Function
Private Function Com_MC(ByRef SqDTmp As SqData_DBFormat, ByRef OpcAck As OpcAckInf) As Integer
'*************************************************
'機能説明：製品情報の初期化(コンテナ)
'種類　　：関数
'引数　　：無
'戻り値　：True→正常　False→異常
'備考　　：
'*************************************************
Dim i As Integer
Dim ii As Long
Dim Xer As Integer

 'エラー処理の設定
 On Error GoTo Ers_Com_MC
 '戻り値の設定
 Xer = 1
 '開始ｱﾄﾞﾚｽの算出
 If (Trim(NowRamClearAddress) = "") Then
  StartRamClearAddress = Mid$(SqDTmp.Snd_D, 3, 6)
  EndRamClearAddress = Mid$(SqDTmp.Snd_D, 9, 6)
  NowRamClearAddress = StartRamClearAddress
  '開始ｱﾄﾞﾚｽの保存
  ModelSaveDB.RamClrAdrStart = NowRamClearAddress
  '開始/終了ｱﾄﾞﾚｽの確認
  If (RamClearStartAdr <> NowRamClearAddress) Or (EndRamClearAddress <> RamClearEndAdr) Then
   Xer = -4
   GoTo EXXD
  End If
 End If
 '開始ｱﾄﾞﾚｽのﾁｪｯｸ
 If (CLng("&H" + NowRamClearAddress) > (CLng("&H" + EndRamClearAddress) - 120)) Or (CLng("&H" + StartRamClearAddress) > CLng("&H" + NowRamClearAddress)) Then
  Xer = -1
  GoTo EXXD
 End If
 LK_Send.Header = Trim(SqDTmp.SND_HD) + Space(8)
 LK_Send.Length = "126"
 'OP部の設定
 LK_Send.OPCode = "37"
 'LK_Send.D()からOP部を削除→ﾌｨｰﾙﾄﾞﾃﾞｰﾀのみに変更
 For i = 0 To LK_FieldNoMax
  LK_Send.D(i) = IIf((i <= 124), "00", Space(2))
 Next i
 'ｻﾌﾌﾞｺﾏﾝﾄﾞ
 LK_Send.D(0) = "10"
 '開始ｱﾄﾞﾚｽの設定
 LK_Send.D(1) = Mid$(NowRamClearAddress, 1, 2)
 LK_Send.D(2) = Mid$(NowRamClearAddress, 3, 2)
 LK_Send.D(3) = Mid$(NowRamClearAddress, 5, 2)
 'ﾃﾞｰﾀ長
 '-6:[OP部][D0][D1][D2][D3][D4]のﾃﾞｰﾀ長
 'ﾃﾞｰﾀ長は、120ﾊﾞｲﾄに固定する。
 LK_Send.D(4) = Right$("00" + Hex$(120), 2) 'Right$("00" + Hex$(Val(LK_Send.Length) - 6), 2)
 '送受信データの割り込み処理
 If (Len(Trim(LK_Send.OPCode)) >= 1) Then
  '送受信処理
  LK_Ack = LK_Com.LK_Com_Main(LK_Send)
  '送受信処理の結果確認
  If (LK_Ack.Com_Result = False) Then
   '送受信処理結果が異常の場合、処理を中止する
   Xer = LK_Ack.ErrCode
   GoTo EXXD
  Else
   '一旦、異常設定にする
   LK_Ack.Com_Result = False
   '次の開始ｱﾄﾞﾚｽの設定
   ii = CLng("&H" + NowRamClearAddress) + 120
   '開始ｱﾄﾞﾚｽの修正
   If ((CLng("&H" + EndRamClearAddress) - ii) = 0) Then
    '正常終了
    LK_Ack.Com_Result = True
    '終了ｱﾄﾞﾚｽの保存
    ModelSaveDB.RamClrAdrEnd = Right$("000000" + Hex$(ii), 6) 'EndRamClearAddress
    '変数の初期化
    NowRamClearAddress = Space(6)
    EndRamClearAddress = Space(6)
   ElseIf (CLng("&H" + EndRamClearAddress) < (ii + 120)) Then
    '終了ｱﾄﾞﾚｽを越える場合
    NowRamClearAddress = Right$("000000" + Hex$(CLng("&H" + EndRamClearAddress) - 120), 6)
    'LK_Ack.Com_Result = Falseで、Xer=-1となるが、念のため
    Xer = 0
   Else
    '無修正
    NowRamClearAddress = Right$("000000" + Hex$(ii), 6)
    '念のため
    Xer = 0
   End If
  End If
 Else
  '送信ｺﾏﾝﾄﾞ設定異常
  Xer = -4
 End If
EXXD:
 '戻り値の設定
 Com_MC = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

Ers_Com_MC:
 Xer = -5
 Resume Next

End Function
Public Function LK_RcvDataCmp(ByRef SqDTmp As SqData_DBFormat) As Integer
'*************************************************
'機能説明：LK通信 製品情報の解析処理
'種類　　：関数
'引数　　：無
'戻り値　：
'*************************************************
Dim TmpR As LK_Rcv_FORMAT
Dim Tmp0(0 To LK_FieldNoMax) As String
Dim Ret As Boolean
Dim Xer As Boolean
Dim CmpLen As Integer
Dim i As Integer
Dim j As Integer

 'エラー処理の設定
 On Error GoTo Ers_LK_RcvDataCmp
 '照合ﾃﾞｰﾀの有無確認
 If (Val(SqDTmp.CmpRcv_Len) <= 0) Then
  '照合NG
  Xer = False
  '終了処理へ
  GoTo EXXD
 End If
 '照合結果ﾌﾗｸﾞの初期化(照合OK)
 Xer = True
 '照合ﾃﾞｰﾀ長:-1は受信OP部のﾃﾞｰﾀ長
 CmpLen = CInt(Val(SqDTmp.CmpRcv_Len))
 '照合ﾃﾞｰﾀ長の確認
 If (CmpLen = 0) Then
  '受信ｺﾏﾝﾄﾞ部のみ照合
  '終了処理へ
  GoTo EXXD
 ElseIf (CmpLen < 0) Then
  '照合要求無しの場合
  '照合NG
  Xer = False
  '終了処理へ
  GoTo EXXD
 End If
 '受信ﾃﾞｰﾀ(解析):TmpR(0)～TmpR(41)→D(0)～D(41)
 TmpR = LK_Ack.Ana_RcvData
 '要素分解
 Ret = LK_Com.DividerForLK(Tmp0(), SqDTmp.CmpRcv_D, 2)
 '照合結果ﾌﾗｸﾞの初期化(照合OK)
 Xer = True
 '照合ﾃﾞｰﾀ長：-1は、開始Noを1～(CmpLen) → 0～に変更したために発生した調整値
 For i = 0 To CmpLen - 1
  If (Tmp0(i) <> "  ") Then
   For j = 1 To 2
    If (i = 0) Then
     'OP部の照合
     If (Mid$(Tmp0(i), j, 1) <> Mid$(LK_Ack.Ana_RcvData.OPCode, j, 1)) And (Mid$(Tmp0(0), j, 1) <> "-") Then
      '照合ｴﾗｰに設定
      Xer = False
     End If
    Else
     'ﾃﾞｰﾀﾌｨｰﾙﾄﾞの照合：-1は、ﾃﾞｰﾀﾌｨｰﾙﾄﾞ[D0]の開始位置の調整値( Tmp0(1)→[D0],Ana_RcvData.D(0)→[D0] )
     If (Mid$(Tmp0(i), j, 1) <> Mid$(TmpR.D(i - 1), j, 1)) And (Mid$(Tmp0(i), j, 1) <> "-") And (Tmp0(i) <> "") Then
      '照合ｴﾗｰに設定
      Xer = False
     End If
    End If
   Next j
  End If
  If (Xer = False) Then
   Exit For
  End If
 Next i
EXXD:
 'エラー処理の解除
 On Error GoTo 0
 '戻り値の設定
 If (Xer = True) Then
  LK_RcvDataCmp = 1
 Else
  LK_RcvDataCmp = 0
 End If
 '終了
 Exit Function

'エラー処理ルーチン
Ers_LK_RcvDataCmp:
 Xer = False
 GoTo EXXD

End Function

