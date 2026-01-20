Attribute VB_Name = "Com_Relay"
'now no use
Option Explicit

Public RelayToPLC As String
Public RelaySndReq As Boolean
Public Function RelayControl_MainCom(ByRef SqDTmp As SqData_DBFormat) As Integer
'*************************************************
'機能説明：
'種類　　：関数
'引数　　：
'戻り値　：
'*************************************************
Dim i As Long
Dim jj As Integer
Dim Xer As Integer
Dim Ret As Boolean
Dim CR(10) As String

 '送信コマンドの確認
 If (SqDTmp.SND_MD <> "TL") Or (RelaySndReq = True) Then
  Xer = -1
  GoTo EXXD
 End If
 Xer = 1
 'エラー処理の設定
 On Error GoTo Ers
 'ﾘﾚｰ情報の分割
 Ret = DividerArray(CR(), SqDTmp.Snd_D, 1)
 'ﾘﾚｰ情報の更新
 jj = 0
 For i = 0 To 6
  If (CR(i) = "1") Then
   jj = jj Or 2 ^ i
  End If
 Next i
 'ﾘﾚｰ回路の制御ﾌﾗｸﾞの設定
 RelayToPLC = Right$("0000" + Trim(Hex$(jj)), 4)
 '送信要求ﾌﾗｸﾞの設定
 RelaySndReq = True
EXXD:
 '戻り値の設定
 RelayControl_MainCom = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers:
 Xer = -4
 GoTo EXXD

End Function

