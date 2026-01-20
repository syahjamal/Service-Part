VERSION 5.00
Begin VB.Form Form_TM 
   Caption         =   "TimerForm(Sampling/NormalTimer)"
   ClientHeight    =   1005
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   1440
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1005
   ScaleWidth      =   1440
   StartUpPosition =   3  'Windows の既定値
   Begin VB.Timer TmSky63Rcv 
      Enabled         =   0   'False
      Interval        =   600
      Left            =   960
      Top             =   480
   End
   Begin VB.Timer TmSky63Snd 
      Enabled         =   0   'False
      Interval        =   500
      Left            =   480
      Top             =   0
   End
   Begin VB.Timer Timer1 
      Interval        =   200
      Left            =   0
      Top             =   0
   End
   Begin VB.Timer Timer_AD 
      Interval        =   200
      Left            =   480
      Top             =   480
   End
   Begin VB.Timer Timer_PLC 
      Interval        =   300
      Left            =   0
      Top             =   480
   End
End
Attribute VB_Name = "Form_TM"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit                      'このステートメントを記述した場合、変数は、
                                     'Dim、Private、Public、ReDim、Static などの
                                     '各ステートメントで明示的に宣言する必要があります｡
                                     '宣言されていない変数名を使うと､コンパイル時にエラーが発生します｡
Dim TimerBak As Long
Private Sub Form_Load()
'*************************************************
'機能説明：ﾌｫｰﾑのﾛｰﾄﾞ時の処理
'種類　　：ｻﾌﾞﾙｰﾁﾝ
'引数　　：無
'戻り値　：無
'*************************************************
 
'*************************************************
'function illustration：form start sequence
'type　　             ：subroutine
'parameter            ：nothing
'return　             ：nothing
'*************************************************

 'フォームを隠す
 Form_TM.Hide
 '起動時、時間（秒）のﾊﾞｯｸｱｯﾌﾟ変数の初期化
 TimerBak = -1

End Sub
Private Sub Form_Unload(Cancel As Integer)
'*************************************************
'機能説明：サンプリング処理
'種類　　：関数
'引数　　：無
'戻り値　：
'*************************************************
 
'*************************************************
'function illustration：form end sequence
'type　　             ：subroutine
'parameter            ：nothing
'return　             ：nothing
'*************************************************
 
 PLC_Com.PLC_RcvWaitTimer = 0
 EX4_Com.EX4_RcvWaitTimer = 0
 SP_Com.SP_RcvWaitTimer = 0
 NSKY_Com.NSKY_RcvWaitTimer = 0
 QA_Com.QA_RcvWaitTimer = 0

End Sub
Private Sub Timer_PLC_Timer()
'*************************************************
'機能説明：タイマー処理(300msec)
'種類　　：ｻﾌﾞﾙｰﾁﾝ
'引数　　：無
'戻り値　：無
'*************************************************

'*************************************************
'function illustration：timer sequence(for PLC):300ms
'type　　             ：subroutine
'parameter            ：nothing
'return　             ：nothing
'*************************************************

Dim Xer As Boolean

 'ﾀｲﾏｰを無効にする
 Timer_PLC.Enabled = False
 'PLC通信処理
 Xer = Plc_MainCom()
 'ﾀｲﾏｰを有効にする
 Timer_PLC.Enabled = True
 
End Sub
Private Sub Timer1_Timer()
'*************************************************
'機能説明：タイマー処理(200msec)
'種類　　：ｻﾌﾞﾙｰﾁﾝ
'引数　　：無
'戻り値　：無
'*************************************************

'*************************************************
'function illustration：timer sequence(other):200ms
'type　　             ：subroutine
'parameter            ：nothing
'return　             ：nothing
'*************************************************

Dim Ret As Integer
Dim Tmp1 As String
Dim Tmp2 As Long
Dim Tmp3 As Long
Dim tmp4 As Long
Dim tmp5 As Long
Dim Delt As Integer
Dim Delt2 As Integer
 'タイマー処理の停止
 Timer1.Enabled = False
 'エラー処理の設定
 On Error GoTo Ers
 '時間（秒）のﾊﾞｯｸｱｯﾌﾟ変数の初期化
 If (TimerBak < 0) Then
  TimerBak = CLng(Val(Mid$(Time$, 4, 2))) * 60 + CLng(Val(Mid$(Time$, 7, 2)))
 End If
 '+1は、この処理時間に100ms必要と想定してTimer1.Intervalの値を100減らしているため
 Delt2 = (CInt(Timer1.Interval) \ 100) + 1
 Delt = CInt(CLng(Val(Mid$(Time$, 4, 2))) * 60 + CLng(Val(Mid$(Time$, 7, 2))) - TimerBak)
 If (Delt < 0) Then
  Delt = Delt + 3600
 End If
 'ﾀｲﾏｰ設定値は100ms単位→Deltを100ms単位に換算する
 Delt = Delt * 10
 'Delt*100msecタイマー処理
 '汎用タイマー処理(*90)
 If (SysTm100(0) > 0) Then
  SysTm100(0) = SysTm100(0) - Delt
 Else
  SysTm100(0) = 0
 End If
 '汎用タイマー処理(*91)
 If (SysTm100(1) > 0) Then
  SysTm100(1) = SysTm100(1) - Delt
 Else
  SysTm100(1) = 0
 End If
 '汎用タイマー処理(*92)
 If (SysTm100(2) > 0) Then
  SysTm100(2) = SysTm100(2) - Delt
 Else
  SysTm100(2) = 0
 End If
 '汎用タイマー処理(*93)
 If (SysTm100(3) > 0) Then
  SysTm100(3) = SysTm100(3) - Delt
 Else
  SysTm100(3) = 0
 End If
 '汎用タイマー処理(*94)
 If (SysTm100(4) > 0) Then
  SysTm100(4) = SysTm100(4) - Delt
 Else
  SysTm100(4) = 0
 End If
 '汎用タイマー処理(*95)
 If SysTm100(5) > 0 Then
  SysTm100(5) = SysTm100(5) - Delt
 Else
  SysTm100(5) = 0
 End If
 '汎用タイマー処理(*96)
 If SysTm100(6) > 0 Then
  SysTm100(6) = SysTm100(6) - Delt
 Else
  SysTm100(6) = 0
 End If
 '汎用タイマー処理(*97)
 If SysTm100(7) > 0 Then
  SysTm100(7) = SysTm100(7) - Delt
 Else
  SysTm100(7) = 0
 End If
 '汎用タイマー処理(*98)
 If SysTm100(8) > 0 Then
  SysTm100(8) = SysTm100(8) - Delt
 Else
  SysTm100(8) = 0
 End If
 '汎用タイマー処理(*99)
 If SysTm100(9) > 0 Then
  SysTm100(9) = SysTm100(9) - Delt
 Else
  SysTm100(9) = 0
 End If
 'サンプリングタイマー処理(*50)
 If SysTm100(10) > 0 Then
  SysTm100(10) = SysTm100(10) - Delt
 Else
  SysTm100(10) = 0
 End If
 '
 If (SysTm100(15) > 0) Then
  SysTm100(15) = SysTm100(15) - Delt2
 Else
  SysTm100(15) = 0
 End If
 '63ﾁｪｯｶｰ受信ﾀｲﾑｱｳﾄ用ﾀｲﾏｰ
 If (Sky63_RcvWaitTimer > 0) Then
  Sky63_RcvWaitTimer = Sky63_RcvWaitTimer - Delt
 Else
  Sky63_RcvWaitTimer = 0
 End If
 'SPｺﾝﾊﾞｰﾀ受信ﾀｲﾑｱｳﾄ用ﾀｲﾏｰ
 If (SP_Com.SP_RcvWaitTimer > 0) Then
  SP_Com.SP_RcvWaitTimer = SP_Com.SP_RcvWaitTimer - Delt
 Else
  SP_Com.SP_RcvWaitTimer = 0
 End If
 '新伝送ﾁｪｯｶｰ受信ﾀｲﾑｱｳﾄ用ﾀｲﾏｰ
 If (NSKY_Com.NSKY_RcvWaitTimer > 0) Then
  NSKY_Com.NSKY_RcvWaitTimer = NSKY_Com.NSKY_RcvWaitTimer - Delt
 Else
  NSKY_Com.NSKY_RcvWaitTimer = 0
 End If
 'EX4ﾁｪｯｶｰ受信ﾀｲﾑｱｳﾄ用ﾀｲﾏｰ
 If (EX4_Com.EX4_RcvWaitTimer > 0) Then
  EX4_Com.EX4_RcvWaitTimer = EX4_Com.EX4_RcvWaitTimer - Delt
 Else
  EX4_Com.EX4_RcvWaitTimer = 0
 End If
 'QA伝送ﾁｪｯｶｰ受信ﾀｲﾑｱｳﾄ用ﾀｲﾏｰ
 If (QA_Com.QA_RcvWaitTimer > 0) Then
  QA_Com.QA_RcvWaitTimer = QA_Com.QA_RcvWaitTimer - Delt
 Else
  QA_Com.QA_RcvWaitTimer = QA_Com.QA_RcvWaitTimer - Delt
 End If
 'ｼｰｹﾝｻ受信ﾀｲﾑｱｳﾄ用ﾀｲﾏｰ
 If (PLC_Com.PLC_RcvWaitTimer > 0) Then
  '-3:このタイマーは300msに設定してあり、イベントが発生するたびに、
  'RcvWaitTimer設定値から300msを減算する（イベント発生時間に誤差がある）。
  PLC_Com.PLC_RcvWaitTimer = PLC_Com.PLC_RcvWaitTimer - Delt2 'CInt(Timer1.Interval \ 100) 'Delt
 Else
  PLC_Com.PLC_RcvWaitTimer = 0
 End If
 'エラー処理の解除
 On Error GoTo 0
 '時間（秒）の保存
 TimerBak = CLng(Val(Mid$(Time$, 4, 2))) * 60 + CLng(Val(Mid$(Time$, 7, 2)))
 'タイマー処理の開始
 Timer1.Enabled = True
 '終了
 Exit Sub

'エラー処理ルーチン
Ers:
 Resume Next

End Sub
Private Sub Timer_AD_Timer()
'*************************************************
'機能説明：タイマー処理(AD読込処理)
'種類　　：ｻﾌﾞﾙｰﾁﾝ
'引数　　：無
'戻り値　：無
'*************************************************

'*************************************************
'function illustration：timer sequence(for AD board):200ms
'type　　             ：subroutine
'parameter            ：nothing
'return　             ：nothing
'*************************************************

Dim Xer As Boolean
Dim i As Integer
Dim j As Integer
Dim Tmp1 As Single
Dim Tmp2 As Single
Dim Tmp3 As Single

 'タイマーを無効にする
 Timer_AD.Enabled = False
 'エラー処理の設定
 On Error GoTo Ers
 'ＡＤボードからデータ取得
 Xer = AIO_Transfar()
 'ＡＤ入力値の表示
 For i = 0 To AdBoardChMax - 1
  Select Case GraphSpec(i).GraphAdCh
   Case Is < 100
    '設備に内蔵されている場合
    If (GraphSpec(i).GraphAdCh >= 0) And (GraphSpec(i).GraphAdCh < AdBoardChMax) Then
     'ﾁｬﾝﾈﾙ番号が有効な場合
     Graph_Data(i) = AdSmpData(GraphSpec(i).GraphAdCh)
    Else
     'ﾁｬﾝﾈﾙ番号が無効な場合
     Graph_Data(i) = 0
    End If
   Case Is >= 100
    '製品に内蔵されている場合
    If (GraphSpec(i).GraphAdCh < 200) Then
     'ﾁｬﾝﾈﾙ番号が有効な場合
     j = GraphSpec(i).GraphAdCh Mod 100
     Graph_Data(i) = OutsideSensor(j)
    Else
     'ﾁｬﾝﾈﾙ番号が無効な場合
     Graph_Data(i) = 0
    End If
   Case Else
    '特に何もしない
  End Select
 Next i
 'ADｾﾝｻ値の常時監視処理
 AdSensorEmergency = Ad_AllTimeCheck()
 'エラー処理の解除
 On Error GoTo 0
 'タイマーを有効にする
 Timer_AD.Enabled = True
 '終了
 Exit Sub

'エラー処理ルーチン
Ers:
 Resume Next

End Sub

Private Sub TmSky63Rcv_Timer()
'*************************************************
'function illustration：timer sequence(for 63Checker Receiving):600ms
'type　　             ：subroutine
'parameter            ：nothing
'return　             ：nothing
'*************************************************

    SKY63_Com.Sky63_Rcv_Com

End Sub

Private Sub TmSky63Snd_Timer()
'*************************************************
'function illustration：timer sequence(for 63checker Sending):500ms
'type　　             ：subroutine
'parameter            ：nothing
'return　             ：nothing
'*************************************************

    Sky63_SndCounter = Sky63_SndCounter + 1

End Sub
