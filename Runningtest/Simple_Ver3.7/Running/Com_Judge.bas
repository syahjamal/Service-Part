Attribute VB_Name = "Com_Judge"
'judgement in sequence program

Option Explicit                       'このステートメントを記述した場合、変数は、
                                      'Dim、Private、Public、ReDim、Static などの
                                      '各ステートメントで明示的に宣言する必要があります｡
                                      '宣言されていない変数名を使うと､コンパイル時にエラーが発生します｡

'FanHH_Standard     :ファン電流 基準値 ＨＨ
'FanH_Standard      :ファン電流 基準値 Ｈ
'FanL_Standard      :ファン電流 基準値 Ｌ
'Heater_Standard    :クランクケースヒータ電流値

Public Const FanHH_CheckStepNo = 3
Public Const FanH_CheckStepNo = 4
Public Const FanL_CheckStepNo = 5
Public Const CoolMode_CheckStepNo = 6
Public Const HeatMode_CheckStepNo = 7
Public Const Heater_CheckStepNo = 2
Public Const InitPrs_CheckStepNo = 1

'050407 ファン判定プログラム追加
Public Const H_CheckStepNo = 13
Public Const M_CheckStepNo = 14
Public Const L_CheckStepNo = 15
Public Const LL_CheckStepNo = 16

Public Type JudgeFlg
 CoolRunOK As Boolean
 HotRunOK As Boolean
 FanCurOK As Integer
 BpPrsOK As Integer
 HtCurOK As Integer
End Type
'
Public Type JudgeParameter
 Heater1_Max As Single
 Heater1_Min As Single
 Heater2_Max As Single
 Heater2_Min As Single
 FanHH_Max As Single
 FanHH_Min As Single
 FanH_Max As Single
 FanH_Min As Single
 FanL_Max As Single
 FanL_Min As Single
 
'050407 ファン数追加
 FanLL_Max As Single
 FanLL_Min As Single

 CoolPrs_Max As Single
 CoolPrs_Min As Single
 CoolPwr_Max As Single
 CoolPwr_Min As Single
 CoolCur_Max As Single
 CoolCur_Min As Single
 HotPrs_Max As Single
 HotPrs_Min As Single
 HotPwr_Max As Single
 HotPwr_Min As Single
 HotCur_Max As Single
 HotCur_Min As Single
 MiconID As String
End Type
'
Public JudgePara As JudgeParameter
Public Function Check_Main(ByVal ModeNumber As Integer, ByVal Method As Integer, ByVal FanSel As Integer, Sw As Boolean) As JudgeFlg
'*************************************************
'機能説明：合否判定処理(メイン)
'種類　　：関数
'引数　　：ModeNumber 検査ﾓｰﾄﾞ番号
'　　　　　Method　　 処理方法（1：判定+記録 2:記録のみ 3:判定のみ）
'戻り値　：1:正常　-1:送信異常　0:送信未処理
'*************************************************

'*************************************************
'function illustration：judgement program(main)
'type　　             ：function
'parameter            ：ModeNumber(judge mode),Method(1:judgement and record,2:recode),FanSel,Sw
'return　             ：1:normality,other:abnormality
'*************************************************
Dim Xer As Boolean
Dim Ret As Boolean
Dim Max As Single
Dim Min As Single
Dim BpPrsCh As Integer
Dim TotalCurCh As Integer
Dim Fan1ChkCh As Integer
Dim Fan2ChkCh As Integer
Dim TotalPwrCh As Integer

 'エラー処理の設定
 On Error GoTo Ers_Check_Main
 '毎回、判定フラグを初期化する
 Check_Main.HtCurOK = 0
 Check_Main.FanCurOK = 0
 Check_Main.BpPrsOK = 0
 Check_Main.HotRunOK = 0
 Check_Main.CoolRunOK = 0
 '確認要求がない場合は、全ての判定結果ﾌﾗｸﾞをｸﾘｱして、強制終了する。
 If (Method <= 0) Or (Method > 3) Then
  '判定NGに設定
  Xer = False
  GoTo EXXD
 End If
 'ｻﾝﾌﾟﾘﾝｸﾞ完了ﾌﾗｸﾞのﾘｾｯﾄ：前回の完了ﾌﾗｸﾞが有効のままでは、以下の処理を何回も実行するため
 'CheckStepReq = False
 '各センサ情報の選定
 BpPrsCh = SqDataTbl_Value.BypassCh
 TotalCurCh = SqDataTbl_Value.CurrentCh
 TotalPwrCh = SqDataTbl_Value.PowerCh
 'ファン判定チャンネルの選定
 If (FanSel = 0) Then
  '電流値
  'Fan1ChkCh = SqDataTbl_Value.ClampMeterCh
  Fan1ChkCh = SqDataTbl_Value.CurrentCh
  Fan2ChkCh = -1
 ElseIf (FanSel = 1) Then
  '回転数
  Fan1ChkCh = Fan1InfChNo
  Fan2ChkCh = Fan2InfChNo
 ElseIf (FanSel = 2) Then
  '電流値
  Fan1ChkCh = SqDataTbl_Value.ClampMeterCh
  Fan2ChkCh = -1
 End If
 '判定結果ﾌﾗｸﾞの初期化
 Xer = False
 '処理の分岐
 Select Case ModeNumber
  Case InitPrs_CheckStepNo
   '初期圧力の確認
   If (Method = 1) Or (Method = 3) Then
    Max = 30!
    Min = 4!
    '判定処理
    Xer = Check_Judge(ModeNumber, BpPrsCh, Max, Min)
    '合否判定
    If (Xer = True) Then
     Check_Main.BpPrsOK = 1
    Else
     Check_Main.BpPrsOK = 0
    End If
   End If
   '初期圧力の保存
   If (Method = 1) Or (Method = 2) Then
    If (BpPrsCh < 100) Then
     '圧力センサ値
     ModelSaveDB.InitPress = AdSmpData(BpPrsCh)
    Else
     '製品情報
     ModelSaveDB.InitPress = OutsideSensor(BpPrsCh Mod 100)
    End If
   End If
  Case Heater_CheckStepNo
   'ｸﾗﾝｸｹｰｽﾋｰﾀ1確認
   If (Method = 1) Or (Method = 3) Then
    Max = JudgePara.Heater1_Max
    Min = JudgePara.Heater1_Min
    '判定処理
    Xer = Check_Judge(ModeNumber, TotalCurCh, Max, Min)
    '合否判定
    If (Xer = True) Then
     Check_Main.HtCurOK = 1
    Else
     Check_Main.HtCurOK = 0
    End If
   End If
   'ヒータ電流値の保存
   If (Method = 1) Or (Method = 2) Then
    If (TotalCurCh < 100) Then
     '電流値
     ModelSaveDB.CH1 = AdSmpData(TotalCurCh)
    Else
     '製品情報
     ModelSaveDB.CH1 = OutsideSensor(TotalCurCh)
    End If
   End If
  Case FanHH_CheckStepNo
   'ファンＨＨ確認(回転数の場合は、ﾌｧﾝ1のみ確認)
   If (Method = 1) Or (Method = 3) Then
    Max = JudgePara.FanHH_Max
    Min = JudgePara.FanHH_Min
    Xer = Check_Judge(ModeNumber, Fan1ChkCh, Max, Min)
    If (FanSel = 1) Then
     'ファン２の回転数確認
     Max = JudgePara.FanH_Max
     Min = JudgePara.FanH_Min
     Xer = Xer And Check_Judge(ModeNumber, Fan2ChkCh, Max, Min)
    End If
    '合否判定
    If (Xer = True) Then
     Check_Main.FanCurOK = 1
    Else
     Check_Main.FanCurOK = 0
    End If
   End If
   'ﾌｧﾝ電流値の保存
   If (Method = 1) Or (Method = 2) Then
    If (FanSel = 0) Or (FanSel = 2) Then
     '電流値
     ModelSaveDB.FanHH = AdSmpData(Fan1ChkCh)
    Else
     '回転数
     ModelSaveDB.FanHH = OutsideSensor(Fan1ChkCh Mod 100)
     ModelSaveDB.FanH = OutsideSensor(Fan2ChkCh Mod 100)
    End If
   End If
  Case FanH_CheckStepNo
   'ファンＨ確認(回転数の場合は、ﾌｧﾝ2のみ確認)
   If (Method = 1) Or (Method = 3) Then
    Max = JudgePara.FanH_Max
    Min = JudgePara.FanH_Min
    Xer = Check_Judge(ModeNumber, Fan1ChkCh, Max, Min)
    '合否判定
    If (Xer = True) Then
     Check_Main.FanCurOK = 1
    Else
     Check_Main.FanCurOK = 0
    End If
   End If
   'ﾌｧﾝ電流値の保存
   If (Method = 1) Or (Method = 2) Then
    If (FanSel = 0) Or (FanSel = 2) Then
     '電流値
     ModelSaveDB.FanH = AdSmpData(Fan1ChkCh)
    Else
     '回転数
     ModelSaveDB.FanH = OutsideSensor(Fan1ChkCh Mod 100)
    End If
   End If
  Case FanL_CheckStepNo
   'ファンＬ確認
   Max = JudgePara.FanL_Max
   Min = JudgePara.FanL_Min
   If (FanSel = 0) Or (FanSel = 2) Then
    '判定処理
    If (Method = 1) Or (Method = 3) Then
      Xer = Check_Judge(ModeNumber, Fan1ChkCh, Max, Min)
    End If
    'ﾌｧﾝ電流値の保存
    If (Method = 1) Or (Method = 2) Then
     ModelSaveDB.FanL = AdSmpData(Fan1ChkCh)
    End If
   Else
    '回転数指示の際は、判定NG(無効)とする
    Xer = False
   End If
   '合否判定
   If (Xer = True) And ((Method = 1) Or (Method = 3)) Then
    Check_Main.FanCurOK = 1
   Else
    Check_Main.FanCurOK = 0
   End If
  Case CoolMode_CheckStepNo
   '冷房運転
   If (Method = 1) Or (Method = 3) Then
    '運転電流値
    Xer = True
    Max = JudgePara.CoolCur_Max
    Min = JudgePara.CoolCur_Min
    Ret = Check_Judge(ModeNumber, TotalCurCh, Max, Min)
    Xer = Xer And Ret
    '運転電力値
    Max = JudgePara.CoolPwr_Max
    Min = JudgePara.CoolPwr_Min
    Ret = Check_Judge(ModeNumber, TotalPwrCh, Max, Min)
    Xer = Xer And Ret
    '冷房圧力値
    Max = JudgePara.CoolCur_Max
    Min = JudgePara.CoolCur_Min
    Ret = Check_Judge(ModeNumber, BpPrsCh, Max, Min)
    Xer = Xer And Ret
    '合否判定
    If (Xer = True) Then
     Check_Main.CoolRunOK = 1
    Else
     Check_Main.CoolRunOK = 0
    End If
   End If
   '保存
   If (Method = 1) Or (Method = 2) Then
    '電流値
    If (TotalCurCh < 100) Then
     'ADﾎﾞｰﾄﾞ
     ModelSaveDB.CoolCur = AdSmpData(TotalCurCh)
    Else
     '製品情報
     ModelSaveDB.CoolCur = OutsideSensor(TotalCurCh Mod 100)
    End If
    '電力値
    If (TotalPwrCh < 100) Then
     'ADﾎﾞｰﾄﾞ
     ModelSaveDB.CoolPower = AdSmpData(TotalPwrCh)
    Else
     '製品情報
     ModelSaveDB.CoolPower = OutsideSensor(TotalPwrCh Mod 100)
    End If
    '圧力値
    If (BpPrsCh < 100) Then
     'ADﾎﾞｰﾄﾞ
     ModelSaveDB.CoolPrs = AdSmpData(BpPrsCh)
    Else
     '製品情報
     ModelSaveDB.CoolPrs = OutsideSensor(BpPrsCh Mod 100)
    End If
   End If
  Case HeatMode_CheckStepNo
   '暖房運転
   If (Method = 1) Or (Method = 3) Then
    '運転電流値
    Xer = True
    Max = JudgePara.HotCur_Max
    Min = JudgePara.HotCur_Min
    Ret = Check_Judge(ModeNumber, TotalCurCh, Max, Min)
    Xer = Xer And Ret
    '運転電力値
    Max = JudgePara.HotPwr_Max
    Min = JudgePara.HotPwr_Min
    Ret = Check_Judge(ModeNumber, TotalPwrCh, Max, Min)
    Xer = Xer And Ret
    '暖房圧力値
    Max = JudgePara.HotPrs_Max
    Min = JudgePara.HotPrs_Min
    Ret = Check_Judge(ModeNumber, BpPrsCh, Max, Min)
    Xer = Xer And Ret
    '合否判定
    If (Xer = True) Then
     Check_Main.HotRunOK = 1
    Else
     Check_Main.HotRunOK = 0
    End If
   End If
   '保存
   If (Method = 1) Or (Method = 2) Then
    '電流値
    If (TotalCurCh < 100) Then
     'ADﾎﾞｰﾄﾞ
     ModelSaveDB.HotCur = AdSmpData(TotalCurCh)
    Else
     '製品情報
     ModelSaveDB.HotCur = OutsideSensor(TotalCurCh Mod 100)
    End If
    '電力値
    If (TotalPwrCh < 100) Then
     'ADﾎﾞｰﾄﾞ
     ModelSaveDB.HotPower = AdSmpData(TotalPwrCh)
    Else
     '製品情報
     ModelSaveDB.HotPower = OutsideSensor(TotalPwrCh Mod 100)
    End If
    '圧力値
    If (BpPrsCh < 100) Then
     'ADﾎﾞｰﾄﾞ
     ModelSaveDB.HotPrs = AdSmpData(BpPrsCh)
    Else
     '製品情報
     ModelSaveDB.HotPrs = OutsideSensor(BpPrsCh Mod 100)
    End If
   End If
  Case H_CheckStepNo
   'ファンＨＨ確認(回転数の場合は、ﾌｧﾝ1のみ確認)
   If (Method = 1) Or (Method = 3) Then
    Max = JudgePara.FanHH_Max
    Min = JudgePara.FanHH_Min
    Xer = Check_Judge(ModeNumber, Fan1ChkCh, Max, Min)
    If (FanSel = 1) Then
     'ファン２の回転数確認
     Max = JudgePara.FanH_Max
     Min = JudgePara.FanH_Min
     Xer = Xer And Check_Judge(ModeNumber, Fan2ChkCh, Max, Min)
    End If
    '合否判定
    If (Xer = True) Then
     Check_Main.FanCurOK = 1
    Else
     Check_Main.FanCurOK = 0
    End If
   End If
   'ﾌｧﾝ電流値の保存
   If (Method = 1) Or (Method = 2) Then
    If (FanSel = 0) Or (FanSel = 2) Then
     '電流値
     ModelSaveDB.FanHH = AdSmpData(Fan1ChkCh)
    Else
     '回転数
     ModelSaveDB.FanHH = OutsideSensor(Fan1ChkCh Mod 100)
     ModelSaveDB.FanH = OutsideSensor(Fan2ChkCh Mod 100)
    End If
   End If
  Case M_CheckStepNo
   'ファンＨ確認(回転数の場合は、ﾌｧﾝ2のみ確認)
   If (Method = 1) Or (Method = 3) Then
    Max = JudgePara.FanH_Max
    Min = JudgePara.FanH_Min
    Xer = Check_Judge(ModeNumber, Fan1ChkCh, Max, Min)
    '合否判定
    If (Xer = True) Then
     Check_Main.FanCurOK = 1
    Else
     Check_Main.FanCurOK = 0
    End If
   End If
   'ﾌｧﾝ電流値の保存
   If (Method = 1) Or (Method = 2) Then
    If (FanSel = 0) Or (FanSel = 2) Then
     '電流値
     ModelSaveDB.FanH = AdSmpData(Fan1ChkCh)
    Else
     '回転数
     ModelSaveDB.FanH = OutsideSensor(Fan1ChkCh Mod 100)
    End If
   End If
  Case L_CheckStepNo
   'ファンＬ確認
   Max = JudgePara.FanL_Max
   Min = JudgePara.FanL_Min
   If (FanSel = 0) Or (FanSel = 2) Then
    '判定処理
    If (Method = 1) Or (Method = 3) Then
      Xer = Check_Judge(ModeNumber, Fan1ChkCh, Max, Min)
    End If
    'ﾌｧﾝ電流値の保存
    If (Method = 1) Or (Method = 2) Then
     ModelSaveDB.FanL = AdSmpData(Fan1ChkCh)
    End If
   Else
    '回転数指示の際は、判定NG(無効)とする
    Xer = False
   End If
   '合否判定
   If (Xer = True) And ((Method = 1) Or (Method = 3)) Then
    Check_Main.FanCurOK = 1
   Else
    Check_Main.FanCurOK = 0
   End If
  Case LL_CheckStepNo
   'ファンＬＬ確認
   Max = JudgePara.FanLL_Max
   Min = JudgePara.FanLL_Min
   If (FanSel = 0) Or (FanSel = 2) Then
    '判定処理
    If (Method = 1) Or (Method = 3) Then
      Xer = Check_Judge(ModeNumber, Fan1ChkCh, Max, Min)
    End If
    'ﾌｧﾝ電流値の保存
    If (Method = 1) Or (Method = 2) Then
     ModelSaveDB.FanLL = AdSmpData(Fan1ChkCh)
    End If
   Else
    '回転数指示の際は、判定NG(無効)とする
    Xer = False
   End If
   '合否判定
   If (Xer = True) And ((Method = 1) Or (Method = 3)) Then
    Check_Main.FanCurOK = 1
   Else
    Check_Main.FanCurOK = 0
   End If
  Case Else
   '特に何もしない
 End Select
EXXD:
 '戻り値の設定
 If (Xer = False) Then
  'エラーが発生した場合は、全てクリアする
  Check_Main.HtCurOK = 0
  Check_Main.FanCurOK = 0
  Check_Main.BpPrsOK = 0
  Check_Main.HotRunOK = 0
  Check_Main.CoolRunOK = 0
 End If
 '終了
 Exit Function

'エラー処理ルーチン
Ers_Check_Main:
 Xer = False
 GoTo EXXD

End Function
Private Function Check_Judge(ByVal ModeNo As Integer, ByVal Chanel As Integer, ByVal StandradMax As Single, ByVal StandradMin As Single) As Boolean
'*************************************************
'機能説明：電流値の合否判定処理
'種類　　：関数
'引数　　：Chanel   ADﾁｬﾝﾈﾙNo
'　　　　　StandradMax 基準値
'　　　　　StandradMin 基準値
'戻り値　：True 合格　False 不合格
'*************************************************

'*************************************************
'function illustration：judgement program(Current value)
'type　　             ：function
'parameter            ：ModeNo(judge mode),Chanel,StandradMax,StandradMin
'return　             ：true:normality,false:abnormality
'*************************************************
Dim SensorValue As Single
Dim OkNgFlg As Boolean
Dim Mode As Integer
Dim Xer As Boolean

 'エラー処理の設定
 On Error GoTo Ers_Check_Judge
 '戻り値の設定
 Xer = True
 'チャンネル指示の確認
 If (Chanel < 0) Or (Chanel >= 200) Then
  Xer = False
  GoTo EXXD
 End If
 'ｾﾝｻｰ値の選定
 If (Chanel < 100) Then
  'ADﾎﾞｰﾄﾞ
  SensorValue = AdSmpData(Chanel)
 Else
  '製品情報
  SensorValue = OutsideSensor(Chanel Mod 100)
 End If
 '判定方法の選定
 If (StandradMax > StandradMin) And ((StandradMax > 0) And (StandradMin >= 0)) Then
  '上下限の設定が有る場合
  Mode = 1
 ElseIf (StandradMax <= 0) And (StandradMin > 0) Then
  '下限のみ設定が有る場合
  Mode = 2
 ElseIf (StandradMax = 0) And (StandradMin = 0) Then
  '下限のみ設定が有る場合
  Mode = 3
 Else
  '上下限の設定が異常の場合
  Mode = 4
 End If
 '各モードによる分岐
 Select Case Mode
  Case 1
   '基準値がある場合は、電流値が範囲内であるか確認する
   If (SensorValue >= StandradMin) And (SensorValue <= StandradMax) Then
    '判定 OK
    OkNgFlg = True
   Else
    '判定 NG
    OkNgFlg = False
   End If
  Case 2
   '基準値がある場合は、電流値が下限以上であるか確認する
   If (SensorValue >= StandradMin) Then
    '判定 OK
    OkNgFlg = True
   Else
    '判定 NG
    OkNgFlg = False
   End If
  Case 3
   '上下限値が設定されていない場合は、判定 OKにする。
   OkNgFlg = True
  Case Else
   'その他の判定方法時は異常判断とする
   OkNgFlg = False
 End Select
EXXD:
 '戻り値の設定：合否判定結果
 Check_Judge = OkNgFlg And Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_Check_Judge:
 Xer = False
 GoTo EXXD

End Function

