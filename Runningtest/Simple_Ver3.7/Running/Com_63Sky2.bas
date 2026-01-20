Attribute VB_Name = "Com_63SKY2"
'63 checker communication (for Comminication port)
Option Explicit

Public SKY63_Com As New SKY63_Com

Public Function SKY63_Main_RS232C(ByRef SqDTmp As SqData_DBFormat, ByRef OpcAck As OpcAckInf) As Integer
'*************************************************
'機能説明：EX4ﾁｪｯｶｰ通信処理(メイン)
'種類　　：関数
'引数　　：無
'戻り値　：処理結果　True:送信異常　False:送信未処理
'*************************************************

'*************************************************
'function illustration：63 checker communication(main program)
'type　　             ：function
'parameter            ：SqDTmp(SqData_DBFormat),OpcAck(OpcAckInf)
'return　             ：1:normality,other:abnormality
'*************************************************

Dim i As Integer
Dim Xer As Integer
Dim Ret As Boolean

 'エラー処理の設定
 On Error GoTo Ers_SKY63_Main_RS232C
 '初期化処理
 If (InsideSenInit = False) Then
  '製品情報の初期化
  InsideSenInit = OpcInfClear(OpcAck)
 End If
 '初期化が完了していない場合は、以降の処理は実行しない。
 If (SKY63_Com.SKY63_InitialFlg = False) Then
  Xer = -1
  GoTo EXXD
 Else
  '戻り値の初期化
  Xer = 1
 End If
 
 Select Case Trim(SqDTmp.SND_MD)
  Case "SA"
 End Select
 '送受信データの割り込み処理
 If (Len(Trim(SqDTmp.SND_MD)) >= 1) Then
  '送受信処理
  Ret = SKY63_Com.SKY63_Com_Main(SqDTmp)
  '送受信処理の結果確認
  If (Ret = False) Then
   '送受信処理結果が異常の場合、処理を中止する
   Xer = -1
   GoTo EXXD
  Else
   '受信ﾃﾞｰﾀの解析
   Ret = SKY63_Analysis_Main_RS232C()
  End If
 Else
  '送信ｺﾏﾝﾄﾞ設定異常
  Xer = -4
 End If
EXXD:
 '戻り値の設定
 SKY63_Main_RS232C = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_SKY63_Main_RS232C:
 '送受信ﾌﾟﾛｸﾞﾗﾑ異常
 Xer = -5
 GoTo EXXD

End Function
Public Function SKY63_Analysis_Main_RS232C() As Boolean
'*************************************************
'機能説明：EX4ﾁｪｯｶｰ 製品情報の解析処理
'種類　　：関数
'引数　　：無
'戻り値　：
'*************************************************

'*************************************************
'function illustration：63checker receive data analysis(main program)
'type　　             ：function
'parameter            ：nothing
'return　             ：true:normality,false:abnormality
'*************************************************

Dim i As Integer
Dim Xer As Boolean
Dim Ret As Boolean

 'エラー処理の設定
 On Error GoTo Ers_SKY63_Analysis_Main_RS232C

 If (Sky63_SndOK = True) Then
  Sky63_RcvStr = "*"
  Ret = True
  Xer = True
  Sky63_SndOK = False
  GoTo EXXD
 ElseIf (Sky63_SndOK = False) Then
  Sky63_RcvStr = "?"
  Sky63_SndOK = False
  GoTo EXXD
 End If
 
 Xer = True
 
EXXD:
 '戻り値の設定
 SKY63_Analysis_Main_RS232C = Ret And Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_SKY63_Analysis_Main_RS232C:
 Xer = False
 Resume Next

End Function
Public Function SKY63_RcvDataCmp_RS232C(ByRef SqDTmp As SqData_DBFormat, ByRef OpcAck As OpcAckInf) As Integer
'*************************************************
'機能説明：EX4ﾁｪｯｶｰ 製品情報の解析処理
'種類　　：関数
'引数　　：無
'戻り値　：
'*************************************************

'*************************************************
'function illustration：63checker receive data compare
'type　　             ：function
'parameter            ：SqDTmp(SqData_DBFormat),OpcAck(OpcAckInf)
'return　             ：true:normality,false:abnormality
'*************************************************

Dim TmpC As String
Dim TmpR As String
Dim Ret As Boolean
Dim Xer As Boolean
Dim CmpLen As Integer
Dim i As Integer
Dim j As Integer

 'エラー処理の設定
 On Error GoTo Ers_SKY63_RcvDataCmp_RS232C
 '照合ﾃﾞｰﾀの有無確認
 If (Trim(SqDTmp.CmpRcv_MD) = "") Then
  '照合NG
  'Xer = False
  TmpR = SKY63_Com.Sky63_Rcv_Com
  Xer = True
  '終了処理へ
  GoTo EXXD
 End If
 '照合結果ﾌﾗｸﾞの初期化(照合OK)
 Xer = True
 '受信ｺﾏﾝﾄﾞ
 CmpLen = CInt(Val("&H" + SqDTmp.CmpRcv_Len))
 '受信ｺﾏﾝﾄﾞ部の照合
 '照合ﾃﾞｰﾀ長の確認
 If (CmpLen = 0) Then
  '受信ｺﾏﾝﾄﾞ部のみ照合
  
  TmpR = SKY63_Com.Sky63_Rcv_Com
  
  '終了処理へ
  GoTo EXXD
 ElseIf (CmpLen < 0) Then
  '照合要求無しの場合
  '照合NG
  Xer = False
  '終了処理へ
  GoTo EXXD
 End If
 
 TmpC = SqDTmp.CmpRcv_D
 
 TmpR = SKY63_Com.Sky63_Rcv_Com
 
 Xer = True
 
 For i = 1 To (CmpLen * 2)
  If (Mid$(TmpC, i, 1) <> Mid$(TmpR, i, 1)) And ((Mid$(TmpC, i, 1) <> "-") And (Trim(TmpC) <> "")) Then
   '照合ｴﾗｰに設定
   Xer = False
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
  Xer = Xer And SKY63_Analysis_RS232C(TmpR, OpcAck)
  If Xer = True Then
   SKY63_RcvDataCmp_RS232C = 1
  End If
 Else
  SKY63_RcvDataCmp_RS232C = 0
 End If
 '終了
 Exit Function

'エラー処理ルーチン
Ers_SKY63_RcvDataCmp_RS232C:
 Xer = False
 GoTo EXXD

End Function

Private Function SKY63_Analysis_RS232C(RcvTmp As String, ByRef OpcAck As OpcAckInf) As Boolean
'*************************************************
'機能説明：63ﾁｪｯｶｰ 製品情報の解析処理
'種類　　：関数
'引数　　：無
'戻り値　：True→正常　False→異常
'備考　　：
'*************************************************

'*************************************************
'function illustration：63checker receive data analysis
'type　　             ：function
'parameter            ：SqDTmp(SqData_DBFormat),OpcAck(OpcAckInf)
'return　             ：true:normality,false:abnormality
'*************************************************

Dim Xer As Boolean
Dim thm As Single
Dim str1 As String

    Xer = True

    On Error GoTo Ers_SKY63_Analysis_RS232C

    str1 = Left$(RcvTmp, 2)
    
    Select Case str1
    Case "22"
        OpcAck.ErrCode = Val("&H" + Right$(RcvTmp, 2))
        'OpcInfTmp.ErrCode = DTB_TMP(17)
    Case "90"
        If Right$(RcvTmp, 2) <> "00" Then
            thm = Val("&H" + Right$(RcvTmp, 2))
    
            Select Case Sky63_ThSndMode
            Case 1
                DTB_TMP(75) = CNV_THM_SKY1(thm)
            Case 2
                DTB_TMP(76) = CNV_THM_SKY1(thm)
            Case 3
                DTB_TMP(77) = CNV_THM_SKY(thm)
            Case 4
                DTB_TMP(78) = CNV_THM_SKY1(thm)
            Case 5
                DTB_TMP(79) = CNV_THM_SKY(thm)
            Case Else
                DTB_TMP(75) = CNV_THM_SKY1(thm)
            End Select
        End If
    End Select

EXXD:

    SKY63_Analysis_RS232C = Xer
    
    On Error GoTo 0

    Exit Function

Ers_SKY63_Analysis_RS232C:
    Xer = False
    Resume Next

End Function

Private Function CNV_THM_SKY(ByRef thm As Single) As Single

'*************************************************
'function illustration：calculate data to thermistor
'type　　             ：function
'parameter            ：thm(receive data)
'return　             ：thermistor temperature
'*************************************************

Dim a As Single
Dim b As Single
Dim NUM As Single
    
    If thm <= 0 Then
        CNV_THM_SKY = 0
        GoTo CNV_THM_SKY_EXIT
    End If
    
    NUM = thm
 
    If NUM < &HF0 Then
        a = 246.8
        b = 1.028125
    Else
        a = 453
        b = 1.8875
    End If
    
    If NUM < &HE0 Then
        a = 171.65
        b = 0.69375
    End If
    
    If NUM < &HD0 Then
        a = 142.5
        b = 0.553125
    End If
    
    If NUM < &HC0 Then
        a = 136.6
        b = 0.51875
    End If
    
    If NUM < &HB0 Then
        a = 120.16
        b = 0.425
    End If
    
    If NUM < &HA0 Then
        a = 122.72
        b = 0.440625
    End If
    
    If NUM < &H90 Then
        a = 122.77
        b = 0.44375
    End If
    
    If NUM < &H80 Then
        a = 124.87
        b = 0.45625
    End If
    
    If NUM < &H70 Then
        a = 128.36
        b = 0.486875
    End If
    
    If NUM < &H60 Then
        a = 133.63
        b = 0.540625
    End If
    
    If NUM < &H50 Then
        a = 140.5
        b = 0.625
    End If
    
    If NUM < &H40 Then
        a = 150.03
        b = 0.775
    End If
    
    If NUM < &H30 Then
        a = 164.35
        b = 1.075
    End If
 
    If NUM < &H20 Then
        a = 189.7
        b = 1.8625
    End If
    
    If NUM < &H10 Then
        a = 222.4
        b = 3.90625
    End If
    
    CNV_THM_SKY = (a - b * thm)
 
CNV_THM_SKY_EXIT:

End Function

Private Function CNV_THM_SKY1(ByRef thm As Single) As Single

'*************************************************
'function illustration：calculate data to thermistor
'type　　             ：function
'parameter            ：thm(receive data)
'return　             ：thermistor temperature
'*************************************************

Dim a As Single
Dim b As Single
Dim NUM As Single
    
    If thm <= 0 Then
        CNV_THM_SKY1 = 0
        GoTo CNV_THM_SKY1_EXIT
    End If
    
    NUM = thm
 
    If NUM < &HF0 Then
        a = 180.6
        b = 0.85
    Else
        a = 288.4
        b = 1.3
    End If
    
    If NUM < &HE0 Then
        a = 119.44
        b = 0.575
    End If
    
    If NUM < &HD0 Then
        a = 95.11
        b = 0.459375
    End If
    
    If NUM < &HC0 Then
        a = 85.35
        b = 0.40625
    End If
    
    If NUM < &HB0 Then
        a = 79.9
        b = 0.378125
    End If
    
    If NUM < &HA0 Then
        a = 78.07
        b = 0.365625
    End If
    
    If NUM < &H90 Then
        a = 78.1
        b = 0.365625
    End If
    
    If NUM < &H80 Then
        a = 79.67
        b = 0.378125
    End If
    
    If NUM < &H70 Then
        a = 83.15
        b = 0.40625
    End If
    
    If NUM < &H60 Then
        a = 86.93
        b = 0.446875
    End If
    
    If NUM < &H50 Then
        a = 93.05
        b = 0.521875
    End If
    
    If NUM < &H40 Then
        a = 1010.55
        b = 0.653125
    End If
    
    If NUM < &H30 Then
        a = 112.62
        b = 0.08875
    End If
 
    If NUM < &H20 Then
        a = 134.2
        b = 1.5625
    End If
    
    If NUM < &H10 Then
        a = 167.36
        b = 3.76
    End If
    
    CNV_THM_SKY1 = (a - b * thm)
 
CNV_THM_SKY1_EXIT:

End Function

