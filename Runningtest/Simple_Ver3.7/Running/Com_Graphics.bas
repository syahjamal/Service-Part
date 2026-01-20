Attribute VB_Name = "Com_Graphics"
'drawing in graph porgram
Option Explicit                      'このステートメントを記述した場合、変数は、
                                     'Dim、Private、Public、ReDim、Static などの
                                     '各ステートメントで明示的に宣言する必要があります。
                                     '宣言されていない変数名を使うと、コンパイル時にエラーが発生します。
Option Base 0

'ｸﾞﾗﾌ ﾁｬﾝﾈﾙ番号(最大)
'graph channel number
'070517 グラフ表示数変更
Public Const GraphChMax = 32
'Public Const GraphChMax = 16

'ｸﾞﾗﾌ関連の情報
Public Type GraphLayout
 GraphAdCh As Integer
 GraphDispFormat As String
 GraphScaleFormat As String
 GraphDispTitle As String
 GraphKeyWord As String
End Type

'ｾﾝｻ種別毎のｸﾞﾗﾌ番号情報
Public Type SensorGraphInf
 PowerInfCh As Integer ' 0:ｸﾞﾗﾌ ﾁｬﾝﾈﾙ番号 1:ADﾁｬﾝﾈﾙ番号
 CurrentInfCh As Integer
 BypassInfCh As Integer
 InjInfCh(1 To 2) As Integer
 ClampMeterInfCh(1 To 2) As Integer
 ThInfCh(1 To 6) As Integer
 PSInfCh(1 To 3) As Integer
 Fan1InfCh As Integer
 Fan2InfCh As Integer
 TaInfCh As Integer
 Tb1InfCh As Integer
 Tb2InfCh As Integer
 TdiInfCh As Integer
 Tds1InfCh As Integer
 Tds2InfCh As Integer
 Hp1InfCh As Integer
 Hp2InfCh As Integer
 LpInfCh As Integer
 InvHzInfCh As Integer
 InvCTInfCh As Integer
 CT1InfCh As Integer
 CT2InfCh As Integer
 EISInfCh As Integer
 EOSInfCh As Integer
 AMBInfCh As Integer
 DCHSInfCh As Integer
 SSInfCh As Integer
 DSSInfCh As Integer
 RSInfCh As Integer
 DRSInfCh As Integer
 SGSInfCh As Integer
 PTInfCh As Integer
End Type
'
Public Const Fan1InfChNo = 150
Public Const Fan2InfChNo = 151
Public Const TaInfChNo = 110
Public Const Tb1InfChNo = 115
Public Const Tb2InfChNo = 116
Public Const TdiInfChNo = 120
Public Const Tds1InfChNo = 121
Public Const Tds2InfChNo = 122
Public Const Hp1InfChNo = 101
Public Const Hp2InfChNo = 102
Public Const LpInfChNo = 100
Public Const InvHzInfChNo = 105
Public Const InvCTInfChNo = 106
Public Const CT1InfChNo = 107
Public Const CT2InfChNo = 108
Public Const EISInfChNo = 160
Public Const EOSInfChNo = 161
Public Const AMBInfChNo = 110
Public Const DCHSInfChNo = 121
Public Const SSInfChNo = 162
Public Const DSSInfChNo = 163
Public Const RSInfChNo = 164
Public Const DRSInfChNo = 165
Public Const SGSInfChNo = 136
Public Const SMVInfChNo = 170
Public Const EVInfChNo = 171
Public Const PTInfChNo = 172
Public Const FlowVolInfChNo = 173
'ﾃﾝｷｰﾌｫｰﾑ関連
Public OutPutValObject As Object
Public OutPutValIndex As Integer
Public TenKeyForm As Object
'
Public Graph_Data(GraphChMax) As Single
'GraphMarkMsg()   :グラフ上のマーキング時のメッセージ
'GraphMarkCh()    :グラフ上のマーキング時の場所指示
'WindowScale        :画面サイズの倍率(Width:16000  Height:10000 を １ とする)
'GRAPH_X()          :棒グラフ枠の表示位置
'GRAPH_Y()          :棒グラフ枠の表示位置
'GRAPH_TxOld()      :折れ線グラフ枠の時間軸座標
'GRAPH_Height()     :棒グラフ枠の大きさ
'GRAPH_Width()      :棒グラフ枠の大きさ
'GRAPH_Haba()       :棒グラフの大きさ
'GRAPH_XyOld()      :表示されているグラフの右端位置（ＸまたはＹ方向）
'GRAPH_Color()      :棒グラフの色
'GRAPH_Visual()     :棒グラフの表示／非表示
'GRAPH_Max()        :棒グラフ枠の上限
'GRAPH_Min()        :棒グラフ枠の下限
'X_Scale()          :横棒グラフのスケール
'Y_Scale()          :縦棒グラフのスケール
'GRAPH_SameFlg()    :グラフの重複フラグ
Public Graph_X(GraphChMax) As Integer, Graph_Y(GraphChMax) As Integer, Graph_Width(GraphChMax) As Integer
Public Graph_Height(GraphChMax) As Integer, Graph_Color(GraphChMax) As Integer
Public Graph_Max(GraphChMax) As Single, Graph_Min(GraphChMax) As Single, Graph_ChKeyWord(GraphChMax) As String
Public Graph_Haba(GraphChMax) As Integer, Graph_Visual(GraphChMax) As Integer
Public WindowScale As Single
Public GraphCheckTimes As Long
Public SqDebugReq As Boolean
Public GraphSpec(GraphChMax) As GraphLayout
Public SensorGraphChInf As SensorGraphInf
Public DispRefreshReq As Boolean
Public GraphValueUpData(GraphChMax) As Single
Public GraphValueLowData(GraphChMax) As Single
Public GraphValueDispObject As Object

Public DispJa(1 To 3) As Single
Public DispJb(1 To 3) As Single
Public DispJc(1 To 3) As Single

Public DispJd(1 To 3) As String
Public DispJe(1 To 3) As String
Public DispJf(1 To 3) As String

'MsgPositionX()     :
'MsgPositionY()     :
'DisplayDataStopFlg :表示の保持フラグ(ＮＧの場合、作業者がその場を離れても、後で何がＮＧなのかを明確にするため、表示を保持しておく)
'DrawMarkPosBackUp() :画面中のサンプリング値のバックアップ
Dim Graph_XyOld(GraphChMax) As Integer, X_Scale(GraphChMax) As Single, Y_Scale(GraphChMax) As Single
Dim Graph_SameFlg(GraphChMax) As Integer, Graph_TxOld(GraphChMax) As Integer
Dim MsgPositionX(GraphChMax) As Integer, MsgPositionY(GraphChMax) As Integer, DisplayDataStopFlg As Integer
Dim Graph_XOrignal(GraphChMax) As Integer
Dim Graph_YOrignal(GraphChMax) As Integer
Dim Graph_MaxOrignal(GraphChMax) As Single
Dim Graph_MinOrignal(GraphChMax) As Single
Dim DrawMarkPosBackUp(GraphChMax) As Integer
Dim GraphValueDispPosX(GraphChMax) As Integer
Dim GraphValueDispPosY(GraphChMax) As Integer
Dim GraphMarkCh(Mode_Max, GraphChMax) As Integer
Dim GraphMarkMsg(Mode_Max) As String
'
Dim GraphForm As Object, StatusObject As Object, ModeNoObject As Object
Dim GraphObject As Object, ChkTmObject As Object, MdNameObject As Object, CpNoObject As Object
Dim GraphValueUpDispObject As Object, GraphValueLowDispObject As Object
Dim ErrNoObject As Object, SndDaObject As Object, RcvDaObject As Object
Dim SysNoObject As Object, PlcRs232cDisp As Object, CheckerRs232cDisp As Object
Dim PioInDisp As Object, PioOutDisp As Object, SqDebugDisp As Object
Dim PlcForm As Object, CheckerForm As Object
Dim SetDataObj As Object

Public Function Graph_AioDisplayInitialize() As Boolean
'*************************************************
'機能説明：ＡＤ値の表示位置等の初期化
'種類　　：ｻﾌﾞﾙｰﾁﾝ
'引数　　：無
'戻り値　：無
'*************************************************

'*************************************************
'function illustration：graph data initialized
'type　　             ：function
'parameter            ：nothing
'return　             ：true:normality,false:abnormality
'*************************************************

Dim i As Integer
Dim ii As Integer
Dim j As Integer
Dim jj As Integer
Dim k(3) As Integer
'Dim n As Integer
Dim m As Single
Dim Xer As Boolean
Dim count As Integer

 'エラー処理の設定
 On Error GoTo Ers_Graph_AioDisplayInitialize
 '戻り値の初期設定
 Xer = True
 count = 0
Start:
 'ｸﾞﾗﾌ ﾁｬﾝﾈﾙ全てを不可視設定にする。
 For i = 0 To GraphChMax - 1
  GraphValueDispObject(i).Visible = False
  GraphValueUpDispObject(i).Visible = False
  GraphValueLowDispObject(i).Visible = False
 Next i
 'GraphChMaxは、ｸﾞﾗﾌ表示の指示ができる番号の最大値を表す。
 '現状は、ADﾁｬﾝﾈﾙの最大ﾁｬﾝﾈﾙ数=ｸﾞﾗﾌ表示の最大数となっているので
 '注意する（混乱しやすい）
 '将来的には、ADﾁｬﾝﾈﾙの最大ﾁｬﾝﾈﾙ数≠ｸﾞﾗﾌ表示の最大数となる。
 'その際は、下記のChannel_Max → Graph_Channel_Max となる。
 For i = GraphChMax - 1 To 0 Step -1
  '表示されるｸﾞﾗﾌ番号の設定
  ii = GraphSpec(i).GraphAdCh
  'ｸﾞﾗﾌ表示のADﾁｬﾝﾈﾙの有効性を確認する
  If (ii >= 0) Then
   'ｸﾞﾗﾌのｾﾝｻﾁｬﾝﾈﾙ指示が有効の場合のみ､表示枠を可視設定にする｡
   GraphValueDispObject(i).Visible = True
   GraphValueUpDispObject(i).Visible = True
   GraphValueLowDispObject(i).Visible = True
  Else
   'ｸﾞﾗﾌのｾﾝｻﾁｬﾝﾈﾙ指示が無効時は、以降の処理は実施しない
   GoTo Jmp
  End If
  
  '測定値の表示枠の高さ
  'Heightプロパティは、Picture オブジェクトの場合、ScaleX メソッドおよび ScaleY メソッドを使って、0.01 ミリメートル単位 (HiMetric) から必要なスケールに変換します。
  '下記のTextHeightﾒｿﾞｯﾄとHeightﾌﾟﾛﾊﾟﾃｨは同じ値（ただし、TextHeightﾒｿﾞｯﾄは負値となる）を示したので、Heightﾌﾟﾛﾊﾟﾃｨに変更する。
  'TextHeight(高さ)は、参照する object の ScaleMode プロパティの設定値、または Scale メソッドで設定されている座標系で表されます。
  'Height/Widthプロパティは設定するコントロールが配置されているｵﾌﾞｼﾞｪｸﾄ(コンテナ)のスケール単位を使用します。
  Select Case Graph_Visual(i)
   Case 1
    'ﾌｫﾝﾄｻｲｽﾞの設定
    GraphValueDispObject(i).FontSize = CInt(12! * WindowScale)
    GraphValueUpDispObject(i).FontSize = GraphValueDispObject(i).FontSize - 2
    GraphValueLowDispObject(i).FontSize = GraphValueDispObject(i).FontSize - 2
    'k(0) = GraphValueDispObject(i).Height
    'k(1) = GraphValueUpDispObject(i).Height
    'k(2) = GraphValueLowDispObject(i).Height
    'Ａ/Ｄ値の表示位置の設定(横棒グラフ)
    'nは固有ｸﾞﾗﾌ位置 -10は調整値
    GraphValueDispPosX(i) = Graph_X(i) - 50 '- n
    'k(0):AD測定表示枠(高さ) k(1):上限値表示枠(高さ)，ただし、k()は正値である
    '+10は調整値
    GraphValueDispPosY(i) = Graph_Y(i) + 10 '+ GRAPH_Height(i)  - k(0) * 2 - k(1)
   Case 2
    'ﾌｫﾝﾄｻｲｽﾞの設定
    GraphValueDispObject(i).FontSize = CInt(12! * WindowScale)
    GraphValueUpDispObject(i).FontSize = GraphValueDispObject(i).FontSize - 2
    GraphValueLowDispObject(i).FontSize = GraphValueDispObject(i).FontSize - 2
    'k(0) = GraphValueDispObject(i).Height
    k(1) = GraphValueUpDispObject(i).Height
    'k(2) = GraphValueLowDispObject(i).Height
    'Ａ/Ｄ値の表示位置の設定(縦棒グラフ)
    GraphValueDispPosX(i) = Graph_X(i) + 5
    'k(0):AD測定表示枠(高さ)，-5は調整値（ただし、kは正値である）
    GraphValueDispPosY(i) = Graph_Y(i) + Graph_Height(i) - k(1)
   Case 3
    'ﾌｫﾝﾄｻｲｽﾞの設定
    GraphValueDispObject(i).FontSize = CInt(10! * WindowScale)
    GraphValueUpDispObject(i).FontSize = GraphValueDispObject(i).FontSize - 2
    GraphValueLowDispObject(i).FontSize = GraphValueDispObject(i).FontSize - 2
    'Ａ/Ｄ値の表示位置の設定(折れ線グラフ)
    j = Graph_SameFlg(i)
    If (j = 0) Then
     '重複しない／重複ｸﾞﾗﾌの先頭 の場合の処理
     'k(0) = GraphValueDispObject(i).Height
     k(1) = GraphValueUpDispObject(i).Height
     'k(2) = GraphValueLowDispObject(i).Height
     '-70：調整値
     GraphValueDispPosX(i) = Graph_X(i) + Graph_Width(i) - 70
     'k(1)：上限値の表示高さ
     GraphValueDispPosY(i) = Graph_Y(i) + Graph_Height(i) - k(1)
    Else
     '重複する場合の処理
     k(0) = GraphValueDispObject(j).Height
     'k(1) = GraphValueUpDispObject(j).Height
     k(2) = GraphValueLowDispObject(j).Height
     GraphValueDispPosX(i) = GraphValueDispPosX(j)
     'k(1)：上限値の表示高さ，-5：調整値
     GraphValueDispPosY(i) = GraphValueDispPosY(j) - k(1) - k(0) - k(2) - 5
    End If
   Case 4
    'Ａ/Ｄ値の表示位置の設定(値のみ)
    'ﾌｫﾝﾄｻｲｽﾞの変更
    GraphValueDispObject(i).FontSize = CInt(14! * WindowScale)
    'GraphObject.TextWidth()での計算精度を上げるため、ﾌｫﾝﾄｻｲｽﾞを変更する。
    GraphObject.FontSize = GraphValueDispObject(i).FontSize
    '表示位置は、関数Graph_Draw()にて実施するため、ここでは削除する
    'GraphValueDispPosX(i) = Graph_X(i) + (Graph_Width(i) - GraphObject.TextWidth(Format(99.99, GraphSpec(i).GraphDispFormat))) / 2
    'GraphValueDispPosY(i) = Graph_Y(i) + (Graph_Height(i) - GraphObject.TextHeight(Format(99.99, GraphSpec(i).GraphDispFormat))) / 2
   Case Else
    GraphValueDispObject(i).Visible = False
    GraphValueUpDispObject(i).Visible = False
    GraphValueLowDispObject(i).Visible = False
  End Select
Jmp:
 Next i

 '電流値,圧力値 等(A/D 0CH～)表示欄位置の初期化
 '将来的には、ADﾁｬﾝﾈﾙの最大ﾁｬﾝﾈﾙ数≠ｸﾞﾗﾌ表示の最大数となる。
 'その際は、下記のChannel_Max → AD_Channel_Max となる。
 For i = 0 To GraphChMax - 1
  '表示枠の左上の座標（X,Y）=（Left,Top）
  If (GraphValueDispObject(i).Visible = True) Then
   k(0) = GraphValueDispObject(i).Height
   k(2) = GraphValueLowDispObject(i).Height
   '測定値
   GraphValueDispObject(i).Left = GraphValueDispPosX(i)
   GraphValueDispObject(i).Top = GraphValueDispPosY(i)
   '上限値
   GraphValueUpDispObject(i).Left = GraphValueDispPosX(i)
   '測定値の表示位置を基準とする（kは負値である）
   GraphValueUpDispObject(i).Top = GraphValueDispPosY(i) + k(0) ' + 2
   '下限値
   GraphValueLowDispObject(i).Left = GraphValueDispPosX(i)
   '測定値の表示位置を基準とする（kは負値である）
   GraphValueLowDispObject(i).Top = GraphValueDispPosY(i) - k(2) '- 2
  Else
   GraphValueDispObject(i).Left = 0
   GraphValueDispObject(i).Top = -80
   GraphValueUpDispObject(i).Left = 0
   GraphValueUpDispObject(i).Top = -80
   GraphValueLowDispObject(i).Left = 0
   GraphValueLowDispObject(i).Top = -80
  End If
 Next i
EXXD:
 '戻り値の設定
 Graph_AioDisplayInitialize = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_Graph_AioDisplayInitialize:
 Xer = False
 Resume Next

End Function
Public Function Graph_InitilizeWaku() As Boolean
'*************************************************
'機能説明：グラフ枠（目盛りを含む）の描画処理
'種類　　：関数
'引数　　：無
'戻り値　：True→正常　False→異常
'*************************************************

'*************************************************
'function illustration：graph frame data initialized
'type　　             ：function
'parameter            ：nothing
'return　             ：true:normality,false:abnormality
'*************************************************

Dim i As Integer, j As Integer, a As Single, b As Single, c As Single, Tmp As String
Dim dXs As Integer, dYs As Integer, Xs As Integer, Ys As Integer
Dim Xsc(GraphChMax) As Single, Ysc(GraphChMax) As Single
Dim ChkCh As Integer
Dim Color As Integer, Delt As Integer, Msg As String
Dim Max As Single
Dim Min As Single
Dim Xer As Boolean

 'エラー処理の設定
 On Error GoTo Ers_Graph_InitilizeWaku
 '戻り値の初期設定
 Xer = True
 '線の太さの初期設定
 GraphObject.DrawWidth = 1
 'グラフ枠と目盛りを表示
 For i = GraphChMax - 1 To 0 Step -1
  'グラフ表示要求のある場合のみ実行する
  If (Graph_Visual(i) > 0) Then
   'グラフの種類選定
   Select Case Graph_Visual(i)
    Case 1
     '横棒グラフ
     dXs = 1: dYs = 0: Xsc(i) = X_Scale(i): Ysc(i) = 0!
     a = (Graph_Max(i) - Graph_Min(i)) / 5: c = a: b = 0!
    Case 2
     '縦棒グラフ
     dXs = 0: dYs = 1: Xsc(i) = 0!: Ysc(i) = Y_Scale(i)
     b = (Graph_Max(i) - Graph_Min(i)) / 5: c = b: a = 0!
    Case 3
     '折れ線グラフ
     dXs = 0: dYs = 1: Xsc(i) = 0!: Ysc(i) = Y_Scale(i)
     b = (Graph_Max(i) - Graph_Min(i)) / 5: c = b: a = 0!
   End Select
   'グラフ枠の表示処理
   If ((Graph_Visual(i) < 3) Or (Graph_SameFlg(i) = 0)) Then
    '線の太さ設定
    GraphObject.DrawWidth = 2
    '枠線の描画
    GraphObject.Line (Graph_X(i), Graph_Y(i))-Step(Graph_Width(i), Graph_Height(i)), QBColor(7), B
   End If
   'グラフ目盛の表示：（折れ線ｸﾞﾗﾌの場合は、重複するｸﾞﾗﾌの先頭のみ目盛り表示を実施）
   If ((Graph_SameFlg(i) = 0) And (Graph_Visual(i) = 3)) Or (Graph_Visual(i) < 3) Then
    '目盛りは、最大値を５等分にする
    For j = 0 To 5
     GraphObject.DrawWidth = 1
     '目盛値の表示ｻｲｽﾞ
     GraphObject.FontSize = 10
     '目盛値の表示ﾌｫﾝﾄ
     GraphObject.FontName = "Arial"
     '目盛線の表示位置:1 は調整値(上記にてグラフ上下に余裕を持たせたため)
     Xs = Graph_X(i) + CInt(a * CSng(j) * Xsc(i))
     Ys = Graph_Y(i) + CInt(b * CSng(j) * Ysc(i)) + 1
     '目盛値
     Tmp = CStr(Format(Graph_Min(i) + c * CSng(j), GraphSpec(i).GraphScaleFormat))
     '目盛線
     GraphObject.Line (Xs, Ys)-Step(-5 * dYs, 5 * dXs), QBColor(15)
     GraphObject.ForeColor = QBColor(15)
     '目盛値の表示位置
     GraphObject.CurrentX = Xs - 5 * dXs - (GraphObject.TextWidth(Tmp) / 2) * dYs
     GraphObject.CurrentY = Ys - (GraphObject.TextHeight(Tmp) / 2) * dYs
     '目盛値の表示
     GraphObject.Print Tmp
    Next j
   End If
  End If
Skip:
  '表示位置(過去)の初期化
  Select Case Graph_Visual(i)
   Case 1
    Graph_XyOld(i) = Graph_X(i)
   Case 2
    Graph_XyOld(i) = Graph_Y(i)
   Case 3
    Graph_TxOld(i) = Graph_X(i)
   Case Else
    Graph_XyOld(i) = 0
  End Select
 Next i
 '基準範囲の表示
 For i = 0 To GraphChMax - 1
  ChkCh = i
  Select Case GraphSpec(i).GraphKeyWord
   Case ClampJig_1
    
    If ModelBaseDB.InOut = 1 Then
    
     'ﾌｧﾝHHの合格範囲
     Max = JudgePara.FanHH_Max
     Min = JudgePara.FanHH_Min
     Color = 10
     Msg = "HH"
     GoSub DrawRange
     'ﾌｧﾝHの合格範囲
     Max = ModelBaseDB.FanUpH
     Min = ModelBaseDB.FanLowH
     Color = 11
     Msg = "H"
     GoSub DrawRange
     'ﾌｧﾝLの合格範囲
     Max = ModelBaseDB.FanUpL
     Min = ModelBaseDB.FanLowL
     Color = 13
     Msg = "L"
     GoSub DrawRange
     'ﾌｧﾝLLの合格範囲
     Max = ModelBaseDB.FanUpLL
     Min = ModelBaseDB.FanLowLL
     Color = 12
     Msg = "LL"
     GoSub DrawRange
    
    Else
    
     'ﾌｧﾝHHの合格範囲
     Max = JudgePara.FanHH_Max
     Min = JudgePara.FanHH_Min
     Color = 10
     Msg = "H"
     GoSub DrawRange
     'ﾌｧﾝHの合格範囲
     Max = ModelBaseDB.FanUpH
     Min = ModelBaseDB.FanLowH
     Color = 11
     Msg = "M"
     GoSub DrawRange
     'ﾌｧﾝLの合格範囲
     Max = ModelBaseDB.FanUpL
     Min = ModelBaseDB.FanLowL
     Color = 13
     Msg = "L"
     GoSub DrawRange
     'ﾌｧﾝLLの合格範囲
     Max = ModelBaseDB.FanUpLL
     Min = ModelBaseDB.FanLowLL
     Color = 12
     Msg = "LL"
     GoSub DrawRange
    End If
   
   Case ClampJig_2
    'If ModelBaseDB.FanRpm = 2 Then
    ' 'ﾌｧﾝHHの合格範囲
    ' Max = JudgePara.FanHH_Max
    ' Min = JudgePara.FanHH_Min
    ' Color = 10
    ' Msg = "HH"
    ' GoSub DrawRange
    ' 'ﾌｧﾝHの合格範囲
    ' Max = ModelBaseDB.FanUpH
    ' Min = ModelBaseDB.FanLowH
    ' Color = 11
    ' Msg = "H"
    ' GoSub DrawRange
    ' 'ﾌｧﾝLの合格範囲
    ' Max = ModelBaseDB.FanUpL
    ' Min = ModelBaseDB.FanLowL
    ' Color = 13
    ' Msg = "L"
    ' GoSub DrawRange
    'End If
   Case FanRpm1
    'ﾌｧﾝ1の合格範囲
    Max = JudgePara.FanHH_Max
    Min = JudgePara.FanHH_Min
    Color = 10
    Msg = "HH"
    GoSub DrawRange
   Case FanRpm2
    'ﾌｧﾝ2の合格範囲
    Max = JudgePara.FanH_Max
    Min = JudgePara.FanH_Min
    Color = 10
    Msg = "H"
    GoSub DrawRange
   Case BypassJig
    '冷房圧力の合格範囲
    Max = ModelBaseDB.CoolPrsUp
    Min = ModelBaseDB.CoolPrsLow
    Color = 11
    Msg = "Cool"
    GoSub DrawRange
    '暖房圧力の合格範囲
    Max = ModelBaseDB.HotPrsUp
    Min = ModelBaseDB.HotPrsLow
    Color = 10
    Msg = "Heat"
    GoSub DrawRange
   Case PowerJig
    '冷房電力の合格範囲
    Max = ModelBaseDB.CoolPowerUp
    Min = ModelBaseDB.CoolPowerLow
    Color = 11
    Msg = "Cool"
    GoSub DrawRange
    '暖房電力
    Max = ModelBaseDB.HotPowerUp
    Min = ModelBaseDB.HotPowerLow
    Color = 10
    Msg = "Heat"
    GoSub DrawRange
   Case CurrentRJig, CurrentTJig
    '冷房電流の合格範囲
    Max = ModelBaseDB.CoolCurUp
    Min = ModelBaseDB.CoolCurLow
    Color = 11
    Msg = "Cool"
    GoSub DrawRange
    '暖房電流
    Max = ModelBaseDB.HotCurUp
    Min = ModelBaseDB.HotCurLow
    Color = 10
    Msg = "Heat"
    GoSub DrawRange
    
    Max = ModelBaseDB.CH1Up
    Min = ModelBaseDB.CH1Low
    Color = 9
    Msg = "CH"
    GoSub DrawRange
   Case Else
    '特に何もしない
  End Select
 Next i
EXXD:
 '戻り値の設定
 Graph_InitilizeWaku = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'基準範囲の表示処理
DrawRange:
 '合格範囲の表示
 If (Max > 0) And (Max > Min) Then
  Xs = CInt(Min * X_Scale(ChkCh)) + Graph_X(ChkCh)
  '枠幅の算出
  Delt = CInt((Max - Min) * X_Scale(ChkCh))
  Ys = Graph_Y(ChkCh) '+ GRAPH_Height(ChkCh)
  '枠の描画
  GraphObject.Line (Xs, Ys)-Step(Delt, -10), QBColor(Color), B
  '表示書式
  GraphObject.FontSize = 8
  GraphObject.FontBold = True
  '表示ﾌｫﾝﾄ
  GraphObject.FontName = "Arial"
  '表示位置
  GraphObject.CurrentX = Xs + 2
  GraphObject.CurrentY = Ys
  '表示色
  GraphObject.ForeColor = QBColor(Color)
  '表示処理
  GraphObject.Print Msg
  '表示色のﾘｾｯﾄ
  GraphObject.ForeColor = QBColor(15)
 End If
Return

'エラー処理ルーチン
Ers_Graph_InitilizeWaku:
 Xer = False
 Resume Next

End Function
Private Function Graph_InitilizeWakuTittle() As Boolean
'*************************************************
'機能説明：グラフタイトルの表示処理
'種類　　：
'引数　　：
'戻り値　：
'*************************************************

'*************************************************
'function illustration：graph title initialized
'type　　             ：function
'parameter            ：nothing
'return　             ：true:normality,false:abnormality
'*************************************************

Dim i As Integer, j As Integer, k As Integer
Dim WakuTittle(GraphChMax) As String
Dim dXs As Integer, dYs As Integer, dZs As Integer, dWs As Integer
Dim Xs(GraphChMax) As Integer, Ys(GraphChMax) As Integer
Dim Xts(GraphChMax) As Integer, Yts(GraphChMax) As Integer
Dim TittleSub(GraphChMax) As String
Dim CommonPos As Integer
Dim Xer As Boolean
Dim PosAdj_X As Integer
Dim PosAdj_Y As Integer

 'エラー処理の設定
 On Error GoTo Ers_Graph_InitilizeWakuTittle
 '戻り値の設定
 Xer = True
 '線の太さの初期設定
 GraphObject.DrawWidth = 1
 '変数の初期化
 For i = 0 To GraphChMax - 1
  TittleSub(i) = ""
  WakuTittle(i) = GraphSpec(i).GraphDispTitle
  Xts(i) = 0
  Yts(i) = 0
 Next i
 'グラフの枠名(Total Current,Fan Currentなど)を表示
 GraphObject.ForeColor = QBColor(15)
 'タイトル表示
 For i = 0 To GraphChMax - 1
  If (Graph_Visual(i) <= 0) Then
   GoTo Jump1
  End If
  'グラフの種類選定
  Select Case Graph_Visual(i)
   Case 1
    '横棒グラフ
    dXs = 1: dYs = 0: dZs = 0: dWs = 0
   Case 2
    '縦棒グラフ
    dXs = 0: dYs = 1: dZs = 0: dWs = 0
   Case 3
    '折れ線グラフ
    dXs = 0: dYs = 0: dZs = 1: dWs = 0
   Case 4
    '値のみ表示(図は無い)
    dXs = 0: dYs = 0: dZs = 0: dWs = 1
    '共通タイトルは設定しない
    WakuTittle(i) = GraphSpec(i).GraphDispTitle
  End Select
  '値表示 GRAPH_Visual(i) = 4の場合は、共通タイトルは設定しない
  If (Graph_Visual(i) < 4) Then
   '同じグラフ間でタイトル中の共通部分を抜粋する
   j = Graph_SameFlg(i)
   If (j > 0) Then
    '重複するグラフの幅を全て加算する(横連結)
    Xts(j) = Xts(i) + (Graph_Width(i)) * dYs
    '重複するグラフの高さを全て加算する(縦連結)
    Yts(j) = Yts(i) + (Graph_Height(i)) * dXs
    '共通部分の識別
    CommonPos = 0
    Do
     CommonPos = CommonPos + 1
    Loop While (Left$(GraphSpec(i).GraphDispTitle, CommonPos) = Left$(GraphSpec(j).GraphDispTitle, CommonPos) And (CommonPos <= Len(GraphSpec(i).GraphDispTitle)))
    '-1は調整値:全く一致しなくてもＫは最低１となるため（CommonPos=共通文字数+1となる）
    CommonPos = CommonPos - 1
    If (CommonPos > 0) Then
     '共通部分の抜き出し
     TittleSub(j) = Left$(GraphSpec(i).GraphDispTitle, CommonPos)
     'グラフ固有のタイトルの抜き出し
     WakuTittle(i) = Mid$(GraphSpec(i).GraphDispTitle, CommonPos + 1)
    End If
    'もともと共通タイトルがあった場合
    If (Len(TittleSub(i)) > 0) Then
     CommonPos = 0
     Do
      CommonPos = CommonPos + 1
     Loop While (Left$(TittleSub(i), CommonPos) = Left$(TittleSub(j), CommonPos) And (CommonPos <= Len(TittleSub(i))))
     '一致していない文字もカウントに入るため、カウント数を取り消す
     CommonPos = CommonPos - 1
     If (CommonPos > 0) Then
      '共通部分の抜き出し
      TittleSub(j) = Left$(TittleSub(i), CommonPos)
      'GraphSpec(i).GraphDispTitleから元々の共通タイトルと重複部分を削除して、グラフ固有のタイトルを再設定する
      WakuTittle(i) = Mid$(GraphSpec(i).GraphDispTitle, CommonPos + 1, Len(GraphSpec(i).GraphDispTitle) - CommonPos)
     End If
     'もとの共通タイトルを消去する
     TittleSub(i) = ""
    End If
   Else
    '重複がないグラフの固有タイトルを変更
    k = Len(TittleSub(i))
    If (k <= Len(GraphSpec(i).GraphDispTitle)) Then
     WakuTittle(i) = Mid$(GraphSpec(i).GraphDispTitle, k + 1)
    Else
     WakuTittle(i) = ""
    End If
   End If
   '重複するグラフの共通タイトルの表示(値のみ表示する場合は対象外)
   If ((Len(TittleSub(i)) > 0) And (j = 0)) Then
    '表示ﾌｫﾝﾄ
    If (Language = 0) Then
     GraphObject.FontName = "ＭＳ ゴシック"
     PosAdj_Y = -7
    Else
     GraphObject.FontName = "Arial"
     PosAdj_Y = 0
    End If
    '表示ｻｲｽﾞ
    GraphObject.FontSize = CInt(CSng(15 * dXs + 15 * dYs + 15 * dZs) * WindowScale)
    '表示位置
    '横軸が左から右方向で正のため、TTextWidth(WakuTittle(i))は正値となる
    Xts(i) = (Graph_X(i) - Xts(i)) + (Xts(i) + Graph_Width(i) - GraphObject.TextWidth(TittleSub(i))) / 2
    '縦軸が下から上方向で正のため、TextHeight(WakuTittle(i))は負値となる
    Yts(i) = (Graph_Y(i) - Yts(i)) + Yts(i) * dXs + Graph_Height(i) - GraphObject.TextHeight(TittleSub(i))
    '座標の設定
    GraphObject.CurrentX = Xts(i)
    GraphObject.CurrentY = Yts(i) + PosAdj_Y
    '表示色
    GraphObject.ForeColor = QBColor(15)
    '表示処理
    GraphObject.Print TittleSub(i)
   End If
  End If
  'グラフ固有のタイトルの表示
  If (Graph_Visual(i) > 0) Then
   '表示ﾌｫﾝﾄ
    If (Language = 0) Then
     GraphObject.FontName = "ＭＳ ゴシック"
     PosAdj_Y = -7
    Else
     GraphObject.FontName = "Arial"
     PosAdj_Y = 0
    End If
   '表示ｻｲｽﾞ
   GraphObject.FontSize = CInt(CSng(14 * dXs + 12 * dYs + 10 * dZs + 16 * dWs) * WindowScale)
   GraphObject.FontBold = True
   '表示位置
   '横軸が左から右方向で正のため、TextWidth(WakuTittle(i))は正値となる
   Xs(i) = (Graph_X(i) + (Graph_Width(i) * (dYs Or dWs) - GraphObject.TextWidth(WakuTittle(i)) - 5 * (dYs Or dXs)) / (2 ^ (dYs Or dWs))) * (dXs Or dYs Or dWs)
   Xs(i) = Xs(i) + (GraphValueDispPosX(i) - GraphObject.TextWidth(WakuTittle(i)) - 5) * dZs
   '縦軸が下から上方向で正のため、TextHeight(WakuTittle(i))は負値となる
   'Ys(i) = (Graph_Y(i) + GraphObject.TextHeight(WakuTittle(i)) + (Graph_Height(i) + 10) * dXs + 15 * dWs) * (dXs Or dYs Or dWs)
   '値表示の場合、枠タイトルを上に変更する
   Ys(i) = (Graph_Y(i) + (GraphObject.TextHeight(WakuTittle(i)) * (-1 * dWs + 1 * (dXs Or dYs))) + (Graph_Height(i) + (10 * dXs + 7 * dWs)) * (dXs Or dWs)) * (dXs Or dYs Or dWs)
   Ys(i) = Ys(i) + GraphValueDispPosY(i) * dZs
   '座標の設定
   GraphObject.CurrentX = Xs(i)
   GraphObject.CurrentY = Ys(i) + PosAdj_Y
   '表示色
   GraphObject.ForeColor = QBColor(Graph_Color(i))
   '表示色のﾘｾｯﾄ
   If (Graph_Visual(i) = 4) Then
    GraphObject.ForeColor = QBColor(Graph_Color(i))
   Else
    GraphObject.ForeColor = QBColor(15)
   End If
   '表示処理
   GraphObject.Print WakuTittle(i)
   '表示色のﾘｾｯﾄ
   GraphObject.ForeColor = QBColor(15)
  End If
Jump1:
 Next i
EXXD:
 Graph_InitilizeWakuTittle = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_Graph_InitilizeWakuTittle:
 Xer = False
 Resume Next

End Function
Public Function Graph_Draw() As Boolean
'*************************************************
'機能説明：画面グラフの描画処理
'種類　　：関数
'引数　　：無
'戻り値　：True 正常  False 異常
'*************************************************

'*************************************************
'function illustration：drawing in graph
'type　　             ：function
'parameter            ：nothing
'return　             ：true:normality,false:abnormality
'*************************************************

Dim GRAPH_XYposition As Integer
Dim i As Integer, j As Integer
Dim Flg As Integer, Delt As Integer, dXs As Integer, dYs As Integer
Dim X1 As Integer, X2 As Integer, Y1 As Integer, Y2 As Integer
Dim XYsc As Single, XYbase As Integer, XYmin As Integer, XYmax As Integer
Dim Xer As Boolean
Dim SensorValue As Single
Dim DispAdVal As Single
Dim DispAdValUp As Single
Dim DispAdValLow As Single
Dim TmpX As Integer
Dim TmpY As Integer

 '戻り値の初期化
 Xer = True
 'エラー処理の設定
 On Error GoTo Ers_Graph_Draw
 '線の太さの初期設定
 GraphObject.DrawWidth = 1
 '
 For i = 0 To GraphChMax - 1
  '表示データ値の代入
  SensorValue = Graph_Data(i)
  '識別表示処理
  Select Case Graph_Visual(i)
   Case 1
    '横棒グラフ
    dXs = 1
    dYs = 0
    XYsc = X_Scale(i)
    XYmin = Graph_X(i)
    XYmax = Graph_X(i) + Graph_Width(i)
    XYbase = Graph_X(i)
    X1 = 0
    X2 = 0
    '5は棒グラフ描画の調整値
    Y1 = Graph_Y(i) + 5
    Y2 = Graph_Haba(i)
    GoSub BoGraph
    GoSub DispAdValue
   Case 2
    '縦棒グラフ
    dXs = 0
    dYs = 1
    XYsc = Y_Scale(i)
    XYmin = Graph_Y(i)
    XYmax = Graph_Y(i) + Graph_Height(i)
    XYbase = Graph_Y(i)
    '15は棒グラフ描画の調整値
    X1 = Graph_X(i) + Graph_Width(i) - Graph_Haba(i) - 15
    X2 = Graph_Haba(i)
    Y1 = 0
    Y2 = 0
    GoSub BoGraph
    GoSub DispAdValue
   Case 3
    '折れ線グラフ
    dXs = 0
    dYs = 1
    XYsc = Y_Scale(i)
    XYmin = Graph_Y(i)
    XYmax = Graph_Y(i) + Graph_Height(i)
    XYbase = Graph_Y(i)
    X1 = Graph_TxOld(i)
    X2 = CInt(CSng(GraphCheckTimes) * X_Scale(i)) + Graph_X(i)
    Y1 = 0
    Y2 = 0
    '時間軸のチェック
    If (X2 > (Graph_X(i) + Graph_Width(i))) Then
     X2 = Graph_X(i) + Graph_Width(i)
    End If
    If (X1 <= 0) Or (X1 > X2) Then
     X1 = X2
    End If
    GoSub LineGraph
    GoSub DispAdValue
   Case 4
    '値の表示のみ実行する
    GoSub DispAdValue
   Case Else
    '特に何もしない
  End Select
 Next i
EXXD:
 '戻り値の設定
 Graph_Draw = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'棒グラフを表示
BoGraph:
 GoSub ComGraph
 Delt = CInt(GRAPH_XYposition - Graph_XyOld(i))
 If (Delt < 0) Then
  Flg = 1
 Else
  Flg = 0
 End If
 '棒グラフの描画
 If (Flg = 0) Then
  '変化量の分だけ塗り潰す
  GraphObject.Line (Graph_XyOld(i) * dXs + X1, Graph_XyOld(i) * dYs + Y1)-Step(Delt * dXs + X2, Delt * dYs + Y2), QBColor(Graph_Color(i)), BF
 Else
  '変化量の分だけ消去する
  GraphObject.Line (Graph_XyOld(i) * dXs + X1, Graph_XyOld(i) * dYs + Y1)-Step(Delt * dXs + X2, Delt * dYs + Y2), QBColor(0), BF
 End If
 Graph_XyOld(i) = GRAPH_XYposition
Return

'折れ線グラフ
LineGraph:
 GraphObject.DrawWidth = 2
 GoSub ComGraph
 If ((GraphCheckTimes > 0) And (GraphCheckTimes < 1000)) Then
  GraphObject.Line (X1, Graph_XyOld(i))-(X2, GRAPH_XYposition), QBColor(Graph_Color(i))
 End If
 Graph_TxOld(i) = X2
 Graph_XyOld(i) = GRAPH_XYposition
 GraphObject.DrawWidth = 1
Return

'座標の計算
ComGraph:
 '座標計算
 GRAPH_XYposition = CInt((SensorValue - Graph_Min(i)) * XYsc) + (XYbase + 2)
 '表示枠より小さい場合
 If (GRAPH_XYposition < XYmin) Then
  GRAPH_XYposition = XYmin + 2
 '表示枠より大きい場合
 ElseIf (GRAPH_XYposition > XYmax) Then
  GRAPH_XYposition = XYmax - 2
 End If
Return

'AD値の表示
DispAdValue:
 '念のため、別変数に置き換える
 j = GraphSpec(i).GraphAdCh
 If (j >= 0) Then
  '測定値
  If (j < 100) Then
   DispAdVal = AdSmpData(j)
  Else
   DispAdVal = OutsideSensor(j Mod 100)
  End If
  GraphValueDispObject(i).Caption = Format(DispAdVal, GraphSpec(i).GraphDispFormat)
  '値表示位置の修正(Graph_Visual(*) = 4のみ)
  If (Graph_Visual(i) = 4) Then
   'Label(ｺﾝﾄﾛｰﾙ ｵﾌﾞｼﾞｪｸﾄ)のWidth/Heightプロパティは設定するコントロールが配置されているコンテナのスケール単位(ｽｹｰﾘﾝｸﾞされた値)を使用します
   GraphValueDispPosX(i) = Graph_X(i) + (Graph_Width(i) - GraphValueDispObject(i).Width) / 2
   GraphValueDispPosY(i) = Graph_Y(i) + (Graph_Height(i) + GraphValueDispObject(i).Height) / 2
   If ((GraphValueDispObject(i).Left \ 1) <> GraphValueDispPosX(i)) Then GraphValueDispObject(i).Left = GraphValueDispPosX(i)
   If ((GraphValueDispObject(i).Top \ 1) <> GraphValueDispPosY(i)) Then GraphValueDispObject(i).Top = GraphValueDispPosY(i)
  End If
  '上限値
  DispAdValUp = GraphValueUpData(i)
  If (DispAdValUp = 0!) Then
   GraphValueUpDispObject(i).Caption = ""
  Else
   GraphValueUpDispObject(i).Caption = Format(DispAdValUp, GraphSpec(i).GraphDispFormat)
  End If
  '値表示位置の修正(Graph_Visual(*) = 4のみ)
  If (Graph_Visual(i) = 4) Then
   'Label(ｺﾝﾄﾛｰﾙ ｵﾌﾞｼﾞｪｸﾄ)のWidth/Heightプロパティは設定するコントロールが配置されているコンテナのスケール単位(ｽｹｰﾘﾝｸﾞされた値)を使用します
   TmpX = GraphValueDispObject(i).Left
   TmpY = GraphValueDispObject(i).Top + GraphValueUpDispObject(i).Height
   If (TmpX <> (GraphValueUpDispObject(i).Left \ 1)) Then GraphValueUpDispObject(i).Left = TmpX
   If (TmpY <> (GraphValueUpDispObject(i).Top \ 1)) Then GraphValueUpDispObject(i).Top = TmpY
  End If
  '下限値
  DispAdValLow = GraphValueLowData(i)
  If (DispAdValLow = 0!) Then
   GraphValueLowDispObject(i).Caption = ""
  Else
   GraphValueLowDispObject(i).Caption = Format(DispAdValLow, GraphSpec(i).GraphDispFormat)
  End If
  '値表示位置の修正(Graph_Visual(*) = 4のみ)
  If (Graph_Visual(i) = 4) Then
   'Label(ｺﾝﾄﾛｰﾙ ｵﾌﾞｼﾞｪｸﾄ)のWidth/Heightプロパティは設定するコントロールが配置されているコンテナのスケール単位(ｽｹｰﾘﾝｸﾞされた値)を使用します
   TmpX = GraphValueDispObject(i).Left
   TmpY = GraphValueDispObject(i).Top - GraphValueDispObject(i).Height
   If (TmpX <> (GraphValueLowDispObject(i).Left \ 1)) Then GraphValueLowDispObject(i).Left = TmpX
   If (TmpY <> (GraphValueLowDispObject(i).Top \ 1)) Then GraphValueLowDispObject(i).Top = TmpY
  End If
 Else
  'エラー表示
  GraphValueDispObject(i).Caption = "SensorError"
 End If
Return

'エラー処理ルーチン
Ers_Graph_Draw:
 Xer = False
 Resume Next

End Function
Private Function Graph_InitilizeWakuScale() As Boolean
'*************************************************
'機能説明：画面表示のスケーリング初期化処理
'種類　　：関数
'引数　　：無
'戻り値　：
'*************************************************

'*************************************************
'function illustration：graph frame(scale) initialized
'type　　             ：function
'parameter            ：nothing
'return　             ：true:normality,false:abnormality
'*************************************************

Dim i As Integer
Dim j As Integer
Dim Xer As Boolean

 'エラー処理の設定
 On Error GoTo Ers_Graph_InitilizeWakuScale
 '戻り値の初期設定
 Xer = True
 '
 For i = 0 To GraphChMax - 1
  'スケーリングの設定
  Select Case Graph_Visual(i)
   Case 1
    'スケーリングの計算:2 は調整値(枠線が消えてしまうため)
    X_Scale(i) = CSng(Graph_Width(i) - 2) / (Graph_Max(i) - Graph_Min(i))
    Y_Scale(i) = 0
   Case 2
    'スケーリングの計算:2 は調整値(枠線が消えてしまうため)
    X_Scale(i) = 0
    Y_Scale(i) = CSng(Graph_Height(i) - 2) / (Graph_Max(i) - Graph_Min(i))
   Case 3
    'スケーリングの計算:2 は調整値(枠線が消えてしまうため)
    X_Scale(i) = CSng(Graph_Width(i) - 2) / 1000 '時間Max1000秒
    Y_Scale(i) = CSng(Graph_Height(i) - 2) / (Graph_Max(i) - Graph_Min(i))
  End Select
 Next i
EXXD:
 '戻り値の設定
 Graph_InitilizeWakuScale = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_Graph_InitilizeWakuScale:
 Xer = False
 Resume Next

End Function
Public Function Graph_Initilize_Setting(Mode As Integer) As Boolean
'*************************************************
'機能説明：画面表示の初期化（その２）
'種類　　：ｻﾌﾞﾙｰﾁﾝ
'引数　　：ﾓｰﾄﾞ:0 →ｵﾌﾞｼﾞｪｸﾄ変数の設定のみ実施
'　　　　　    :-1→ｵﾌﾞｼﾞｪｸﾄ変数の消去のみ実施
'　　　　　    :1 →検査画面の初期化のみ実施
'戻り値　：無
'*************************************************

'*************************************************
'function illustration：graph data initialized(No.2)
'type　　             ：function
'parameter            ：Mode(Drawing mode)
'return　             ：true:normality,false:abnormality
'*************************************************

Dim i As Integer, j As Single
Dim Xer As Boolean
 
 '戻り値の初期設定
 Xer = True
 'エラー処理の設定
 On Error GoTo Ers_Graph_Initilize_Setting
 'ｵﾌﾞｼﾞｪｸﾄ変数の設定（起動時のみ実行）
 If (Mode = 0) Then
  '対象オブジェクトを変更する場合は、'='以降を変更する
  Set GraphForm = RunningTestForm
  Set GraphObject = GraphForm.Status_Display
  Set ChkTmObject = GraphForm.Label_CheckTime
  Set MdNameObject = GraphForm.Label_Machine
  Set CpNoObject = GraphForm.Label_Compressure
  'Set ModeNoObject = GraphForm.Picture_Mode
  'Set ErrNoObject = GraphForm.Picture_Err
  Set ModeNoObject = GraphForm.Lbl_Mode
  Set ErrNoObject = GraphForm.Lbl_Err
  Set SysNoObject = GraphForm.Picture_Sys
  Set SndDaObject = GraphForm.Label_SND
  Set RcvDaObject = GraphForm.Label_RCV
  Set GraphValueDispObject = GraphForm.Label_VALUE
  Set GraphValueUpDispObject = GraphForm.Label_LimitUp
  Set GraphValueLowDispObject = GraphForm.Label_LimitLow
  Set StatusObject = GraphForm.Label_TestStatus
  Set SqDebugDisp = Form_SqDebug
  Set TenKeyForm = KeyboardForm
  Set OutPutValObject = GraphForm.Text_KeyInp
  
  Set SetDataObj = GraphForm.LblSetData
  
  '変数(配列)の初期化
  For i = 0 To GraphChMax - 1
   Graph_XOrignal(i) = Graph_X(i)
   Graph_YOrignal(i) = Graph_Y(i)
   Graph_MaxOrignal(i) = Graph_Max(i)
   Graph_MinOrignal(i) = Graph_Min(i)
  Next i
  OutPutValIndex = -1
  '終了処理へ
  GoTo EXXD
 End If
 'ｵﾌﾞｼﾞｪｸﾄ変数の消去
 If (Mode < 0) Then
  Set GraphForm = Nothing
  Set GraphObject = Nothing
  Set ChkTmObject = Nothing
  Set MdNameObject = Nothing
  Set CpNoObject = Nothing
  Set ModeNoObject = Nothing
  Set ErrNoObject = Nothing
  Set SysNoObject = Nothing
  Set SndDaObject = Nothing
  Set RcvDaObject = Nothing
  Set GraphValueDispObject = Nothing
  Set GraphValueUpDispObject = Nothing
  Set GraphValueLowDispObject = Nothing
  Set StatusObject = Nothing
  Set PlcForm = Nothing
  Set PlcRs232cDisp = Nothing
  Set PioInDisp = Nothing
  Set PioOutDisp = Nothing
  Set CheckerRs232cDisp = Nothing
  Set SqDebugDisp = Nothing
  Set TenKeyForm = Nothing
  Set OutPutValObject = Nothing
  
  Set SetDataObj = Nothing
  
  '終了処理
  GoTo EXXD
 End If
 '画面のサイズ設定(A4横≒640*480のｻｲｽﾞ比が1.33である)
 j = GraphForm.Width / GraphForm.Height
 If (j <= 1.33) Then
  GraphObject.Height = GraphForm.Width / 1.33 - 160
  GraphObject.Width = GraphForm.Width - 160
 Else
  GraphObject.Height = GraphForm.Height - 160
  GraphObject.Width = GraphForm.Height * 1.33 - 160
 End If
 '初期状態(A4横=640*480)に対する倍率：567Twip=1cm
 WindowScale = (CSng(GraphForm.Width) / (29 * 567)) * (CSng(GraphObject.Height) / (21 * 567))
 '画面の設定
 GraphObject.FontName = "Arial"
 '負の値に設定すると、座標は下から上の方向に増加するようになります
 'GraphObject.ScaleHeight = -480
 '正の値に設定すると、座標は左から右の方向に増加するようになります
 'GraphObject.ScaleWidth = 640
 'GraphObject.ScaleTop = 400
 'GraphObject.ScaleLeft = 0
 
 'Scale メソッドを使うと、ScaleHeight、ScaleWidth、ScaleLeft、ScaleTop の各プロパティを
 '1 行のステートメントで設定できるので、上記の設定を変更する。
 GraphObject.Scale (0, 400)-(640, -80)
 GraphObject.BackColor = &H0
 GraphObject.Top = 0
 GraphObject.Left = 0
 '画面の移動（表示範囲の微調整）
 GraphObject.Move 60, 0

 '背番号,機種名の表示
 MdNameObject.FontName = "Arial"
 MdNameObject.AutoSize = True
 MdNameObject.BackStyle = 0
 MdNameObject.BackColor = &H0
 MdNameObject.ForeColor = QBColor(15)
 MdNameObject.FontSize = CInt(30! * WindowScale)
 MdNameObject.Left = 10
 MdNameObject.Top = 400
 '圧縮機 機番他の表示
 CpNoObject.FontName = "Arial"
 CpNoObject.AutoSize = True
 CpNoObject.BackStyle = 0
 CpNoObject.BackColor = &H0
 CpNoObject.ForeColor = QBColor(15)
 CpNoObject.FontSize = CInt(20! * WindowScale)
 CpNoObject.Left = 50
 CpNoObject.Top = 375
 'ステップコメントの表示
 ModeNoObject.AutoSize = True
 ModeNoObject.BackColor = &H0
 ModeNoObject.Left = 10
 ModeNoObject.Top = 10
 ModeNoObject.BackColor = 0
 'エラーコメントの表示
 ErrNoObject.AutoSize = True
 ErrNoObject.BackColor = &H0
 ErrNoObject.Left = 330
 ErrNoObject.Top = 10
 'システムコメントの表示
 SysNoObject.AutoSize = True
 SysNoObject.BackColor = &H0
 SysNoObject.Left = 10
 SysNoObject.Top = -40
 'SysNoObject.Top = -30
 SysNoObject.BackColor = 0
 
 SetDataObj.FontName = "Arial"
 SetDataObj.FontSize = CInt(12! * WindowScale)
 SetDataObj.AutoSize = True
 SetDataObj.BackColor = &H0
 SetDataObj.Left = 10
 SetDataObj.Top = 70
 SetDataObj.ForeColor = QBColor(15)
 
 '送信データの表示
 SndDaObject.FontName = "Arial"
 SndDaObject.AutoSize = True
 SndDaObject.BackStyle = 0
 SndDaObject.BackColor = &H0
 SndDaObject.FontSize = CInt(12! * WindowScale)
 SndDaObject.Left = 350
 SndDaObject.Top = 100
 SndDaObject.ForeColor = QBColor(10)
 '受信データの表示
 RcvDaObject.FontName = "Arial"
 RcvDaObject.AutoSize = True
 RcvDaObject.BackStyle = 0
 RcvDaObject.BackColor = &H0
 RcvDaObject.FontSize = CInt(12! * WindowScale)
 RcvDaObject.Left = 50
 RcvDaObject.Top = 80
 RcvDaObject.ForeColor = QBColor(11)
 '電流値,圧力値 等(A/D 1CH～8CH)の表示
 For i = 0 To GraphChMax - 1
  GraphValueDispObject(i).FontName = "Arial"
  GraphValueDispObject(i).FontBold = True
  GraphValueDispObject(i).FontItalic = False
  GraphValueDispObject(i).FontSize = CInt(10! * WindowScale)
  GraphValueDispObject(i).AutoSize = True
  GraphValueDispObject(i).BackStyle = 0
  GraphValueDispObject(i).BackColor = &H0
  GraphValueDispObject(i).ForeColor = QBColor(15)
  If (Graph_Visual(i) = 3) Then
   GraphValueDispObject(i).ForeColor = QBColor(Graph_Color(i))
  End If
  GraphValueUpDispObject(i).FontName = "Arial"
  GraphValueUpDispObject(i).FontSize = CInt(12! * WindowScale)
  GraphValueUpDispObject(i).FontBold = True
  GraphValueUpDispObject(i).FontItalic = False
  GraphValueUpDispObject(i).AutoSize = True
  GraphValueUpDispObject(i).BackStyle = 0
  GraphValueUpDispObject(i).BackColor = &H0
  GraphValueUpDispObject(i).ForeColor = QBColor(15)
  GraphValueLowDispObject(i).FontName = "Arial"
  GraphValueLowDispObject(i).FontBold = True
  GraphValueLowDispObject(i).FontItalic = False
  GraphValueLowDispObject(i).FontSize = CInt(12! * WindowScale)
  GraphValueLowDispObject(i).AutoSize = True
  GraphValueLowDispObject(i).BackStyle = 0
  GraphValueLowDispObject(i).BackColor = &H0
  GraphValueLowDispObject(i).ForeColor = QBColor(15)
 Next i
 '進捗(ステップ)の表示
 StatusObject.FontName = "Arial"
 '2007.9.27 font size,style change
 'StatusObject.FontSize = CInt(18! * WindowScale)
 StatusObject.FontSize = CInt(12! * WindowScale)
 StatusObject.FontBold = True
 
 StatusObject.AutoSize = True
 StatusObject.BackStyle = 0
 StatusObject.BackColor = &H0
 StatusObject.ForeColor = QBColor(15)
 StatusObject.Left = 330
 StatusObject.Top = 50
 '検査時間の表示
 ChkTmObject.FontName = "Arial"
 ChkTmObject.FontSize = CInt(15! * WindowScale)
 ChkTmObject.AutoSize = True
 ChkTmObject.BackStyle = 0
 ChkTmObject.BackColor = &H0
 ChkTmObject.ForeColor = QBColor(15)
 ChkTmObject.Left = 525
 ChkTmObject.Top = 390
EXXD:
 '戻り値の設定
 Graph_Initilize_Setting = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function
 
'エラー処理ルーチン
Ers_Graph_Initilize_Setting:
 Xer = False
 Resume Next
 
End Function
Public Function GraphInitMain(ByVal ByPassNo As Integer, ByVal FanValNo As Integer, ByVal PmNo As Integer) As Boolean
'*************************************************
'機能説明：グラフ表示の初期化(メイン)
'種類　　：関数
'引数　　：ByPassNo:ﾊﾞｲﾊﾟｽ治具選択ﾌﾗｸﾞ
'　　　　　FanValNo:ﾌｧﾝ 回転数/電流値 選択ﾌﾗｸﾞ
'　　　　　PmNo:ﾌｧﾝ 回転数/電流値 選択ﾌﾗｸﾞ
'戻り値　：無
'*************************************************

'*************************************************
'function illustration：graph initialized(main program)
'type　　             ：function
'parameter            ：ByPassNo,FanValNo,PmNo
'return　             ：true:normality,false:abnormality
'*************************************************

Dim i As Integer
Dim j As Integer
Dim dRet(5) As Boolean
Dim Xer As Boolean
 
 'エラー処理の設定
 On Error GoTo Ers_GraphInitMain
 '戻り値の初期設定
 Xer = True
 'ｸﾞﾗﾌ情報の再設定
 For i = 0 To GraphChMax - 1
  Graph_X(i) = Graph_XOrignal(i)
  Graph_Y(i) = Graph_YOrignal(i)
  Graph_Max(i) = Graph_MaxOrignal(i)
  Graph_Min(i) = Graph_MinOrignal(i)
 Next i
 'ｸﾞﾗﾌ仕様の初期化
 GoSub GraphLayout_Init
 'グラフ枠の表示
 dRet(4) = Graph_InitializeType()
 dRet(0) = Graph_InitilizeWakuScale()
 dRet(1) = Graph_InitilizeWaku()
 'Ａ/Ｄボード値の表示設定
 '先にGraph_AioDisplayInitialize()を実行する理由は、ｸﾞﾗﾌのﾚｲｱｳﾄ初期化と
 'Graph_InitilizeWakuTittle()中に、Graph_AioDisplayInitialize()で
 '初期化している変数を使用しているため。
 dRet(3) = Graph_AioDisplayInitialize()
 dRet(2) = Graph_InitilizeWakuTittle()
 '矢印表示の初期化
 For i = 0 To Mode_Max - 1
  GraphMarkMsg(i) = ""
  For j = 0 To GraphChMax - 1
   GraphMarkCh(i, j) = -1
  Next j
 Next i
 '矢印表示時のコメント設定
 GraphMarkMsg(InitPrs_CheckStepNo) = "IP" '初期圧力
 GraphMarkMsg(FanHH_CheckStepNo) = "HH"
 GraphMarkMsg(FanH_CheckStepNo) = "H "
 GraphMarkMsg(FanL_CheckStepNo) = "L "
 
'050407 ファン判定プログラム追加
 GraphMarkMsg(H_CheckStepNo) = "(H)"
 GraphMarkMsg(M_CheckStepNo) = "(M)"
 GraphMarkMsg(L_CheckStepNo) = "(L)"
 GraphMarkMsg(LL_CheckStepNo) = "(LL)"
 
 GraphMarkMsg(Heater_CheckStepNo) = "CH" 'CH1
 '矢印表示のグラフ指定
 For i = 0 To GraphChMax - 1
  Select Case GraphSpec(i).GraphKeyWord
   Case BypassJig
    '初期圧力
    GraphMarkCh(InitPrs_CheckStepNo, i) = 1
   'Case ClampJig_1, ClampJig_2, FanRpm1, FanRpm2
   Case ClampJig_1, FanRpm1, FanRpm2
    'ファンＨＨ
    GraphMarkCh(FanHH_CheckStepNo, i) = 1
    'ファンＨ
    GraphMarkCh(FanH_CheckStepNo, i) = 1
    'ファンＬ
    GraphMarkCh(FanL_CheckStepNo, i) = 1
    '050407 ファン判定プログラム追加
    'ファンＨＨ
    GraphMarkCh(H_CheckStepNo, i) = 1
    'ファンＨ
    GraphMarkCh(M_CheckStepNo, i) = 1
    'ファンＬ
    GraphMarkCh(L_CheckStepNo, i) = 1
    'ファンＬＬ
    GraphMarkCh(LL_CheckStepNo, i) = 1
   Case CurrentRJig, CurrentTJig
    'CH1
    GraphMarkCh(Heater_CheckStepNo, i) = 1
   Case Else
    '特に何もしない
  End Select
 Next i
 '処理結果
 For i = 0 To 4
  If (dRet(i) = False) Then
   Xer = False
   Exit For
  End If
 Next i
 '戻り値の設定
 GraphInitMain = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'ｸﾞﾗﾌの仕様情報を設定
GraphLayout_Init:
 '変数の初期化
 Erase GraphSpec
 GoSub Clear
 'ｸﾞﾗﾌのﾀｲﾄﾙ設定 及び ｸﾞﾗﾌ表示するｾﾝｻのﾁｬﾝﾈﾙ設定
 For i = 0 To GraphChMax - 1
  '目盛りの表示ﾌｫｰﾏｯﾄ
  GraphSpec(i).GraphScaleFormat = "0.0"
  'ｸﾞﾗﾌ識別用のｷｰﾜｰﾄﾞを保存する
  GraphSpec(i).GraphKeyWord = Graph_ChKeyWord(i)
  'グラフとＡＤチャンネルとの関係を設定する。
  Select Case Graph_ChKeyWord(i)
   Case BypassJig
    'ﾌｫｰﾏｯﾄの設定
    GraphSpec(i).GraphDispFormat = "0.00 Kgf"
    'ﾀｲﾄﾙ･ADﾁｬﾝﾈﾙの設定
    Select Case ByPassNo
     'Case 1
     Case 2
      'R407C選択
      GraphSpec(i).GraphDispTitle = "ByPass R407C"
      GraphSpec(i).GraphAdCh = AdSensor.BpR407C
     Case 3
     'Case 4
      'R410A-1選択
      GraphSpec(i).GraphDispTitle = "ByPass R410A"
      GraphSpec(i).GraphAdCh = AdSensor.BpR410A(0)
     Case 4
     'Case 5
      'R410A-2選択
      GraphSpec(i).GraphDispTitle = "ByPass R410A"
      GraphSpec(i).GraphAdCh = AdSensor.BpR410A(1)
     Case Else
      'ﾃﾞﾌｫﾙﾄ設定（R22選択）
      GraphSpec(i).GraphDispTitle = "ByPass R22"
      GraphSpec(i).GraphAdCh = AdSensor.BpR22
    End Select
    'ｸﾞﾗﾌ表示番号(ﾁｬﾝﾈﾙ)の保存
    SensorGraphChInf.BypassInfCh = i
   Case InjJig1
    GraphSpec(i).GraphDispFormat = "0.00 Kgf"
    Select Case ByPassNo
     'Case 1
     Case 2
      'R407C選択
      GraphSpec(i).GraphDispTitle = "Inj1 R407C"
      GraphSpec(i).GraphAdCh = AdSensor.InjR407C(0)
     Case 3, 4
     'Case 4
      'R410A選択
      GraphSpec(i).GraphDispTitle = "Inj1 R410A"
      GraphSpec(i).GraphAdCh = AdSensor.InjR410A(0)
     Case Else
      'ﾃﾞﾌｫﾙﾄ設定（R22選択）
      GraphSpec(i).GraphDispTitle = "Inj1 R22"
      GraphSpec(i).GraphAdCh = AdSensor.InjR22(0)
    End Select
    'ｸﾞﾗﾌ表示番号(ﾁｬﾝﾈﾙ)の保存
    SensorGraphChInf.InjInfCh(1) = i
   Case InjJig2
    GraphSpec(i).GraphDispFormat = "0.00 Kgf"
    Select Case ByPassNo
     'Case 1
     Case 2
      'R407C選択
      GraphSpec(i).GraphDispTitle = "Inj2 R407C"
      GraphSpec(i).GraphAdCh = AdSensor.InjR407C(1)
     Case 3, 4
     'Case 4
      'R410A-1選択
      GraphSpec(i).GraphDispTitle = "Inj2 R410A"
      GraphSpec(i).GraphAdCh = AdSensor.InjR410A(1)
     Case Else
      'ﾃﾞﾌｫﾙﾄ設定（R22選択）
      GraphSpec(i).GraphDispTitle = "Inj2 R22"
      GraphSpec(i).GraphAdCh = AdSensor.InjR22(1)
    End Select
    'ｸﾞﾗﾌ表示番号(ﾁｬﾝﾈﾙ)の保存
    SensorGraphChInf.InjInfCh(2) = i
   Case ClampJig_1
    Select Case FanValNo
     Case 1
      '回転数（製品からの情報）
      GraphSpec(i).GraphKeyWord = FanRpm1
      GraphSpec(i).GraphDispTitle = FanRpm1
      GraphSpec(i).GraphDispFormat = "0 rpm"
      GraphSpec(i).GraphAdCh = Fan1InfChNo
      '目盛りの表示ﾌｫｰﾏｯﾄ
      GraphSpec(i).GraphScaleFormat = "0"
      '最大/最小値の再設定
      '20070822 ﾌｧﾝ回転数フルスケール変更
      'Graph_Max(i) = 1000
      Graph_Max(i) = 1500
      Graph_Min(i) = 0
      'ｸﾞﾗﾌ表示番号(ﾁｬﾝﾈﾙ)の保存
      SensorGraphChInf.Fan1InfCh = i
     Case 0
      'ファン電流（総合電流）
      GraphSpec(i).GraphKeyWord = ClampJig_1
      'GraphSpec(i).GraphDispTitle = "Clamp1"
      
      '20070710 英語の場合の表示修正
      'GraphSpec(i).GraphDispTitle = "ﾌｧﾝ(TCT)"
      If (Language = 0) Then
       GraphSpec(i).GraphDispTitle = "ﾌｧﾝ(TCT)"
      Else
       GraphSpec(i).GraphDispTitle = "Fan(TCT)"
      End If
      
      GraphSpec(i).GraphDispFormat = "0.00 A"
      GraphSpec(i).GraphAdCh = AdSensor.CurrentR
      
      '20070705 powermeter選択指示ある場合の処理を追加
      If PmNo = 0 Then
       GraphSpec(i).GraphAdCh = AdSensor.CurrentR
      End If
      If PmNo = 1 Then
       GraphSpec(i).GraphAdCh = AdSensor.Current1R
      End If
      If PmNo = 2 Then
       GraphSpec(i).GraphAdCh = AdSensor.Current2R
      End If
      
      'ｸﾞﾗﾌ表示番号(ﾁｬﾝﾈﾙ)の保存
      For j = 0 To GraphChMax - 1
       If Graph_ChKeyWord(j) = CurrentRJig Then
        Exit For
       End If
      Next j
      SensorGraphChInf.ClampMeterInfCh(1) = j
     Case Else
      'ｸﾗﾝﾌﾟﾒｰﾀ
      GraphSpec(i).GraphKeyWord = ClampJig_1
      'GraphSpec(i).GraphDispTitle = "Clamp1"
      
      '20070710 英語の場合の表示修正
      'GraphSpec(i).GraphDispTitle = "ﾌｧﾝ(CL1)"
      If (Language = 0) Then
       GraphSpec(i).GraphDispTitle = "ﾌｧﾝ(CL1)"
      Else
       GraphSpec(i).GraphDispTitle = "Fan(CL1)"
      End If
      
      GraphSpec(i).GraphDispFormat = "0.00 A"
      GraphSpec(i).GraphAdCh = AdSensor.CrampMeter(0)
      'ｸﾞﾗﾌ表示番号(ﾁｬﾝﾈﾙ)の保存
      SensorGraphChInf.ClampMeterInfCh(1) = i
    End Select
   Case ClampJig_2
    Select Case FanValNo
     Case 1
      '回転数（製品からの情報）
      GraphSpec(i).GraphKeyWord = FanRpm2
      GraphSpec(i).GraphDispTitle = FanRpm2
      GraphSpec(i).GraphDispFormat = "0 rpm"
      GraphSpec(i).GraphAdCh = Fan2InfChNo
      '目盛りの表示ﾌｫｰﾏｯﾄ
      GraphSpec(i).GraphScaleFormat = "0"
      '最大/最小値の再設定
      '20070822 ﾌｧﾝ回転数フルスケール変更
      'Graph_Max(i) = 1000
      Graph_Max(i) = 1500
      Graph_Min(i) = 0
      'ｸﾞﾗﾌ表示番号(ﾁｬﾝﾈﾙ)の保存
      SensorGraphChInf.Fan2InfCh = i
     Case Else
      'ｸﾗﾝﾌﾟﾒｰﾀ
      GraphSpec(i).GraphKeyWord = ClampJig_2
      GraphSpec(i).GraphDispTitle = "Clamp2"
      GraphSpec(i).GraphDispFormat = "0.00 A"
      GraphSpec(i).GraphAdCh = AdSensor.CrampMeter(1)
      'ｸﾞﾗﾌ表示番号(ﾁｬﾝﾈﾙ)の保存
      SensorGraphChInf.ClampMeterInfCh(2) = i
    End Select
   Case CurrentRJig
    If (Language = 0) Then
     GraphSpec(i).GraphDispTitle = "総合電流"
    Else
     GraphSpec(i).GraphDispTitle = "TotalCurrent"
    End If
    GraphSpec(i).GraphDispFormat = "0.00 A"
    GraphSpec(i).GraphAdCh = AdSensor.CurrentR
    
    '20070705 powermeter選択指示ある場合の処理を追加
    If PmNo = 0 Then
     GraphSpec(i).GraphAdCh = AdSensor.CurrentR
    End If
    If PmNo = 1 Then
     GraphSpec(i).GraphAdCh = AdSensor.Current1R
     GraphSpec(i).GraphDispTitle = GraphSpec(i).GraphDispTitle + "1"
    End If
    If PmNo = 2 Then
     GraphSpec(i).GraphAdCh = AdSensor.Current2R
     GraphSpec(i).GraphDispTitle = GraphSpec(i).GraphDispTitle + "2"
    End If
    
    'ｸﾞﾗﾌ表示番号(ﾁｬﾝﾈﾙ)の保存
    SensorGraphChInf.CurrentInfCh = i
   
   Case CurrentTJig
    If (Language = 0) Then
     GraphSpec(i).GraphDispTitle = "総合電流"
    Else
     GraphSpec(i).GraphDispTitle = "TotalCurrent"
    End If
    GraphSpec(i).GraphDispFormat = "0.00 A"
    GraphSpec(i).GraphAdCh = AdSensor.CurrentT
    
    '20070705 powermeter選択指示ある場合の処理を追加
    If PmNo = 0 Then
     GraphSpec(i).GraphAdCh = AdSensor.CurrentT
    End If
    If PmNo = 1 Then
     GraphSpec(i).GraphAdCh = AdSensor.Current1T
     GraphSpec(i).GraphDispTitle = GraphSpec(i).GraphDispTitle + "1"
    End If
    If PmNo = 2 Then
     GraphSpec(i).GraphAdCh = AdSensor.Current2T
     GraphSpec(i).GraphDispTitle = GraphSpec(i).GraphDispTitle + "2"
    End If
    
    'ｸﾞﾗﾌ表示番号(ﾁｬﾝﾈﾙ)の保存
    SensorGraphChInf.CurrentInfCh = i
   
   Case PowerJig
    If (Language = 0) Then
     GraphSpec(i).GraphDispTitle = "総合電力"
    Else
     GraphSpec(i).GraphDispTitle = "TotalPower"
    End If
    GraphSpec(i).GraphDispFormat = "0.00 KW"
    GraphSpec(i).GraphAdCh = AdSensor.Power
    
    '20070705 powermeter選択指示ある場合の処理を追加
    If PmNo = 0 Then
     GraphSpec(i).GraphAdCh = AdSensor.Power
    End If
    If PmNo = 1 Then
     GraphSpec(i).GraphAdCh = AdSensor.Power1
     GraphSpec(i).GraphDispTitle = GraphSpec(i).GraphDispTitle + "1"
    End If
    If PmNo = 2 Then
     GraphSpec(i).GraphAdCh = AdSensor.Power2
     GraphSpec(i).GraphDispTitle = GraphSpec(i).GraphDispTitle + "2"
    End If
    
    'ｸﾞﾗﾌ表示番号(ﾁｬﾝﾈﾙ)の保存
    SensorGraphChInf.PowerInfCh = i
   
   Case Th1Jig
    If (Language = 0) Then
     GraphSpec(i).GraphDispTitle = "温度 No1"
    Else
     GraphSpec(i).GraphDispTitle = "Temp1"
    End If
    GraphSpec(i).GraphDispFormat = "0.0 deg"
    GraphSpec(i).GraphAdCh = AdSensor.Th(0)
    'ｸﾞﾗﾌ表示番号(ﾁｬﾝﾈﾙ)の保存
    SensorGraphChInf.ThInfCh(1) = i
   Case Th2Jig
    If (Language = 0) Then
     GraphSpec(i).GraphDispTitle = "温度 No2"
    Else
     GraphSpec(i).GraphDispTitle = "Temp2"
    End If
    GraphSpec(i).GraphDispFormat = "0.0 deg"
    GraphSpec(i).GraphAdCh = AdSensor.Th(1)
    'ｸﾞﾗﾌ表示番号(ﾁｬﾝﾈﾙ)の保存
    SensorGraphChInf.ThInfCh(2) = i
   Case Th3Jig
    If (Language = 0) Then
     GraphSpec(i).GraphDispTitle = "温度 No3"
    Else
     GraphSpec(i).GraphDispTitle = "Temp3"
    End If
    GraphSpec(i).GraphDispFormat = "0.0 deg"
    GraphSpec(i).GraphAdCh = AdSensor.Th(2)
    'ｸﾞﾗﾌ表示番号(ﾁｬﾝﾈﾙ)の保存
    SensorGraphChInf.ThInfCh(3) = i
   Case Th4Jig
    If (Language = 0) Then
     GraphSpec(i).GraphDispTitle = "温度 No4"
    Else
     GraphSpec(i).GraphDispTitle = "Temp4"
    End If
    GraphSpec(i).GraphDispFormat = "0.0 deg"
    GraphSpec(i).GraphAdCh = AdSensor.Th(3)
    'ｸﾞﾗﾌ表示番号(ﾁｬﾝﾈﾙ)の保存
    SensorGraphChInf.ThInfCh(4) = i
   Case Th5Jig
    If (Language = 0) Then
     GraphSpec(i).GraphDispTitle = "温度 No5"
    Else
     GraphSpec(i).GraphDispTitle = "Temp5"
    End If
    GraphSpec(i).GraphDispFormat = "0.0 deg"
    GraphSpec(i).GraphAdCh = AdSensor.Th(4)
    'ｸﾞﾗﾌ表示番号(ﾁｬﾝﾈﾙ)の保存
    SensorGraphChInf.ThInfCh(5) = i
   Case Th6Jig
    If (Language = 0) Then
     GraphSpec(i).GraphDispTitle = "温度 No6"
    Else
     GraphSpec(i).GraphDispTitle = "Temp6"
    End If
    GraphSpec(i).GraphDispFormat = "0.0 deg"
    GraphSpec(i).GraphAdCh = AdSensor.Th(5)
    'ｸﾞﾗﾌ表示番号(ﾁｬﾝﾈﾙ)の保存
    SensorGraphChInf.ThInfCh(6) = i
   Case PrsSensor1
    If (Language = 0) Then
     GraphSpec(i).GraphDispTitle = "圧力 No1"
    Else
     GraphSpec(i).GraphDispTitle = "PS No1"
    End If
    GraphSpec(i).GraphDispFormat = "0.000 MPa"
    GraphSpec(i).GraphAdCh = AdSensor.PS(0)
    'ｸﾞﾗﾌ表示番号(ﾁｬﾝﾈﾙ)の保存
    SensorGraphChInf.PSInfCh(1) = i
   Case PrsSensor2
    If (Language = 0) Then
     GraphSpec(i).GraphDispTitle = "圧力 No2"
    Else
     GraphSpec(i).GraphDispTitle = "PS No2"
    End If
    GraphSpec(i).GraphDispFormat = "0.000 MPa"
    GraphSpec(i).GraphAdCh = AdSensor.PS(1)
    'ｸﾞﾗﾌ表示番号(ﾁｬﾝﾈﾙ)の保存
    SensorGraphChInf.PSInfCh(2) = i
   Case PrsSensor3
    If (Language = 0) Then
     GraphSpec(i).GraphDispTitle = "圧力 No3"
    Else
     GraphSpec(i).GraphDispTitle = "PS No3"
    End If
    GraphSpec(i).GraphDispFormat = "0.000 MPa"
    GraphSpec(i).GraphAdCh = AdSensor.PS(2)
    'ｸﾞﾗﾌ表示番号(ﾁｬﾝﾈﾙ)の保存
    SensorGraphChInf.PSInfCh(3) = i
   Case Ta
    GraphSpec(i).GraphDispTitle = "Ta"
    GraphSpec(i).GraphDispFormat = "0 deg"
    GraphSpec(i).GraphAdCh = TaInfChNo
    'ｸﾞﾗﾌ表示番号(ﾁｬﾝﾈﾙ)の保存
    SensorGraphChInf.TaInfCh = i
   Case Tb_1
    GraphSpec(i).GraphDispTitle = "Tb(1)"
    GraphSpec(i).GraphDispFormat = "0 deg"
    GraphSpec(i).GraphAdCh = Tb1InfChNo
    'ｸﾞﾗﾌ表示番号(ﾁｬﾝﾈﾙ)の保存
    SensorGraphChInf.Tb1InfCh = i
   Case Tb_2
    GraphSpec(i).GraphDispTitle = "Tb(2)"
    GraphSpec(i).GraphDispFormat = "0 deg"
    GraphSpec(i).GraphAdCh = Tb2InfChNo
    'ｸﾞﾗﾌ表示番号(ﾁｬﾝﾈﾙ)の保存
    SensorGraphChInf.Tb2InfCh = i
   Case Tdi
    GraphSpec(i).GraphDispTitle = "Tdi"
    GraphSpec(i).GraphDispFormat = "0 deg"
    GraphSpec(i).GraphAdCh = TdiInfChNo
    'ｸﾞﾗﾌ表示番号(ﾁｬﾝﾈﾙ)の保存
    SensorGraphChInf.TdiInfCh = i
   Case Tds_1
    GraphSpec(i).GraphDispTitle = "Tds(1)"
    GraphSpec(i).GraphDispFormat = "0 deg"
    GraphSpec(i).GraphAdCh = Tds1InfChNo
    'ｸﾞﾗﾌ表示番号(ﾁｬﾝﾈﾙ)の保存
    SensorGraphChInf.Tds1InfCh = i
   Case Tds_2
    GraphSpec(i).GraphDispTitle = "Tds(2)"
    GraphSpec(i).GraphDispFormat = "0 deg"
    GraphSpec(i).GraphAdCh = Tds2InfChNo
    'ｸﾞﾗﾌ表示番号(ﾁｬﾝﾈﾙ)の保存
    SensorGraphChInf.Tds2InfCh = i
   Case Hp1
    If (Language = 0) Then
     GraphSpec(i).GraphDispTitle = "HP圧力"
    Else
     GraphSpec(i).GraphDispTitle = "Hp-Sensor"
    End If
    'GraphSpec(i).GraphDispFormat = "0.000 MPa"
    GraphSpec(i).GraphDispFormat = "0.000 Kgf"
    GraphSpec(i).GraphAdCh = Hp1InfChNo
    'ｸﾞﾗﾌ表示番号(ﾁｬﾝﾈﾙ)の保存
    SensorGraphChInf.Hp1InfCh = i
   Case Hp2
    If (Language = 0) Then
     GraphSpec(i).GraphDispTitle = "HP2圧力"
    Else
     GraphSpec(i).GraphDispTitle = "Hp2-Sensor"
    End If
    'GraphSpec(i).GraphDispFormat = "0.000 MPa"
    GraphSpec(i).GraphDispFormat = "0.000 Kgf"
    GraphSpec(i).GraphAdCh = Hp2InfChNo
    'ｸﾞﾗﾌ表示番号(ﾁｬﾝﾈﾙ)の保存
    SensorGraphChInf.Hp2InfCh = i
   Case Lp
    If (Language = 0) Then
     GraphSpec(i).GraphDispTitle = "LP圧力"
    Else
     GraphSpec(i).GraphDispTitle = "Lp-Sensor"
    End If
    'GraphSpec(i).GraphDispFormat = "0.000 MPa"
    GraphSpec(i).GraphDispFormat = "0.000 Kgf"
    GraphSpec(i).GraphAdCh = LpInfChNo
    'ｸﾞﾗﾌ表示番号(ﾁｬﾝﾈﾙ)の保存
    SensorGraphChInf.LpInfCh = i
   Case InvHz
    GraphSpec(i).GraphDispTitle = "Comp(Inv)Freq"
    GraphSpec(i).GraphDispFormat = "0 Hz"
    GraphSpec(i).GraphAdCh = InvHzInfChNo
    'ｸﾞﾗﾌ表示番号(ﾁｬﾝﾈﾙ)の保存
    SensorGraphChInf.InvHzInfCh = i
   Case InvCT
    If (Language = 0) Then
     GraphSpec(i).GraphDispTitle = "CT(INV)"
    Else
     GraphSpec(i).GraphDispTitle = "Comp(Inv) Cur"
    End If
    GraphSpec(i).GraphDispFormat = "0.00 A"
    GraphSpec(i).GraphAdCh = InvCTInfChNo
    'ｸﾞﾗﾌ表示番号(ﾁｬﾝﾈﾙ)の保存
    SensorGraphChInf.InvCTInfCh = i
   Case CT1
    If (Language = 0) Then
     GraphSpec(i).GraphDispTitle = "CT1"
    Else
     GraphSpec(i).GraphDispTitle = "Comp(Std1) Cur"
    End If
    GraphSpec(i).GraphDispFormat = "0.00 A"
    GraphSpec(i).GraphAdCh = CT1InfChNo
    'ｸﾞﾗﾌ表示番号(ﾁｬﾝﾈﾙ)の保存
    SensorGraphChInf.CT1InfCh = i
   Case CT2
    If (Language = 0) Then
     GraphSpec(i).GraphDispTitle = "CT2"
    Else
     GraphSpec(i).GraphDispTitle = "Comp(Std2) Cur"
    End If
    GraphSpec(i).GraphDispFormat = "0.00 A"
    GraphSpec(i).GraphAdCh = CT2InfChNo
    'ｸﾞﾗﾌ表示番号(ﾁｬﾝﾈﾙ)の保存
    SensorGraphChInf.CT2InfCh = i
   Case FanRpm1
    GraphSpec(i).GraphDispTitle = "Fan1 Rpm"
    GraphSpec(i).GraphDispFormat = "0 rpm"
    GraphSpec(i).GraphAdCh = Fan1InfChNo
    'ｸﾞﾗﾌ表示番号(ﾁｬﾝﾈﾙ)の保存
    SensorGraphChInf.Fan1InfCh = i
   Case FanRpm2
    GraphSpec(i).GraphDispTitle = "Fan2 Rpm"
    GraphSpec(i).GraphDispFormat = "0 rpm"
    GraphSpec(i).GraphAdCh = Fan2InfChNo
    'ｸﾞﾗﾌ表示番号(ﾁｬﾝﾈﾙ)の保存
    SensorGraphChInf.Fan2InfCh = i
   Case EIS
    GraphSpec(i).GraphDispTitle = "EIS"
    GraphSpec(i).GraphDispFormat = "0.0 deg"
    GraphSpec(i).GraphAdCh = EISInfChNo
    'ｸﾞﾗﾌ表示番号(ﾁｬﾝﾈﾙ)の保存
    SensorGraphChInf.EISInfCh = i
   Case EOS
    GraphSpec(i).GraphDispTitle = "EOS"
    GraphSpec(i).GraphDispFormat = "0.0 deg"
    GraphSpec(i).GraphAdCh = EOSInfChNo
    'ｸﾞﾗﾌ表示番号(ﾁｬﾝﾈﾙ)の保存
    SensorGraphChInf.EOSInfCh = i
   Case SS
    GraphSpec(i).GraphDispTitle = "SS"
    GraphSpec(i).GraphDispFormat = "0.0 deg"
    GraphSpec(i).GraphAdCh = SSInfChNo
    'ｸﾞﾗﾌ表示番号(ﾁｬﾝﾈﾙ)の保存
    SensorGraphChInf.SSInfCh = i
   Case DSS
    GraphSpec(i).GraphDispTitle = "DSS"
    GraphSpec(i).GraphDispFormat = "0.0 deg"
    GraphSpec(i).GraphAdCh = DSSInfChNo
    'ｸﾞﾗﾌ表示番号(ﾁｬﾝﾈﾙ)の保存
    SensorGraphChInf.DSSInfCh = i
   Case RS
    GraphSpec(i).GraphDispTitle = "RS"
    GraphSpec(i).GraphDispFormat = "0.0 deg"
    GraphSpec(i).GraphAdCh = RSInfChNo
    'ｸﾞﾗﾌ表示番号(ﾁｬﾝﾈﾙ)の保存
    SensorGraphChInf.RSInfCh = i
   Case DRS
    GraphSpec(i).GraphDispTitle = "DRS"
    GraphSpec(i).GraphDispFormat = "0.0 deg"
    GraphSpec(i).GraphAdCh = DRSInfChNo
    'ｸﾞﾗﾌ表示番号(ﾁｬﾝﾈﾙ)の保存
    SensorGraphChInf.DRSInfCh = i
   Case AMB
    GraphSpec(i).GraphDispTitle = "AMB"
    GraphSpec(i).GraphDispFormat = "0.0 deg"
    GraphSpec(i).GraphAdCh = AMBInfChNo
    'ｸﾞﾗﾌ表示番号(ﾁｬﾝﾈﾙ)の保存
    SensorGraphChInf.AMBInfCh = i
   Case DCHS
    GraphSpec(i).GraphDispTitle = "DCHS"
    GraphSpec(i).GraphDispFormat = "0.0 deg"
    GraphSpec(i).GraphAdCh = DCHSInfChNo
   Case SGS
    GraphSpec(i).GraphDispTitle = "SGS"
    GraphSpec(i).GraphDispFormat = "0.0 deg"
    GraphSpec(i).GraphAdCh = SGSInfChNo
    'ｸﾞﾗﾌ表示番号(ﾁｬﾝﾈﾙ)の保存
    SensorGraphChInf.SGSInfCh = i
   Case EV
    GraphSpec(i).GraphDispTitle = "EV"
    GraphSpec(i).GraphDispFormat = "0 %"
    GraphSpec(i).GraphAdCh = EVInfChNo
   Case SMV
    GraphSpec(i).GraphDispTitle = "SMV"
    GraphSpec(i).GraphDispFormat = "0 %"
    GraphSpec(i).GraphAdCh = SMVInfChNo
   Case PT
    GraphSpec(i).GraphDispTitle = "Voltage"
    GraphSpec(i).GraphDispFormat = "0.0 Volt"
    GraphSpec(i).GraphAdCh = PTInfChNo
    'ｸﾞﾗﾌ表示番号(ﾁｬﾝﾈﾙ)の保存
    SensorGraphChInf.PTInfCh = i
   Case Else
    GraphSpec(i).GraphKeyWord = ""
    GraphSpec(i).GraphDispTitle = "None"
    GraphSpec(i).GraphDispFormat = "0.0 deg"
    GraphSpec(i).GraphAdCh = -1
  End Select
 Next i
Return

'変数の初期化
Clear:
 SensorGraphChInf.AMBInfCh = -1
 SensorGraphChInf.BypassInfCh = -1
 SensorGraphChInf.ClampMeterInfCh(1) = -1
 SensorGraphChInf.CT1InfCh = -1
 SensorGraphChInf.CT2InfCh = -1
 SensorGraphChInf.CurrentInfCh = -1
 SensorGraphChInf.DCHSInfCh = -1
 SensorGraphChInf.DRSInfCh = -1
 SensorGraphChInf.DSSInfCh = -1
 SensorGraphChInf.EISInfCh = -1
 SensorGraphChInf.EOSInfCh = -1
 SensorGraphChInf.Fan1InfCh = -1
 SensorGraphChInf.Fan2InfCh = -1
 SensorGraphChInf.Hp1InfCh = -1
 SensorGraphChInf.Hp2InfCh = -1
 SensorGraphChInf.InjInfCh(1) = -1
 SensorGraphChInf.InjInfCh(2) = -1
 SensorGraphChInf.InvCTInfCh = -1
 SensorGraphChInf.InvHzInfCh = -1
 SensorGraphChInf.LpInfCh = -1
 SensorGraphChInf.PowerInfCh = -1
 SensorGraphChInf.PSInfCh(1) = -1
 SensorGraphChInf.PSInfCh(2) = -1
 SensorGraphChInf.PSInfCh(3) = -1
 SensorGraphChInf.PTInfCh = -1
 SensorGraphChInf.RSInfCh = -1
 SensorGraphChInf.SGSInfCh = -1
 SensorGraphChInf.SSInfCh = -1
 SensorGraphChInf.TaInfCh = -1
 SensorGraphChInf.Tb1InfCh = -1
 SensorGraphChInf.Tb2InfCh = -1
 SensorGraphChInf.TdiInfCh = -1
 SensorGraphChInf.Tds1InfCh = -1
 SensorGraphChInf.Tds2InfCh = -1
 SensorGraphChInf.ThInfCh(1) = -1
 SensorGraphChInf.ThInfCh(2) = -1
 SensorGraphChInf.ThInfCh(3) = -1
 SensorGraphChInf.ThInfCh(4) = -1
 SensorGraphChInf.ThInfCh(5) = -1
 SensorGraphChInf.ThInfCh(6) = -1
Return

'エラー処理ルーチン
Ers_GraphInitMain:
 Xer = False
 Resume Next

End Function
Public Function SqDebugStatusDisp(ByRef InfTmp As OpcAckInf, ByVal Ja As String, ByVal Jb As String, ByVal Jc As String, Number As Integer) As Boolean
'*************************************************
'機能説明：デバック画面(ﾌｫｰﾑ SqDebug)の表示処理
'種類　　：関数
'引数　　：Ja 条件式中の第1項目
'　　　　　Jb 条件式中の第2項目
'　　　　　Jc 条件式中の第3項目
'　　　　　Nunber 条件式の番号（0→初期化,1～3→式No,4～→送受信ﾃﾞｰﾀのみ）
'戻り値　：True→正常終了
'　　　　　False→異常終了
'*************************************************

'*************************************************
'function illustration：drawing in form_sqdebug
'type　　             ：function
'parameter            ：InfTmp(OpcAckInf),Ja,Jb,Jc,Number
'return　             ：true:normality,false:abnormality
'*************************************************

Dim i As Integer
Dim j As Integer
Dim k As Integer
Dim Xer As Boolean

 'エラー処理の設定
 On Error GoTo Ers_SqDebugStatusDisp
 '戻り値の初期設定
 Xer = True
 'フォームが表示されていない場合は、実行しない
 If (SqDebugReq = False) Then
  GoTo EXXD
 End If
 'ｼｰｹﾝｽNoの表示
 SqDebugDisp.Label_Number.Caption = Format(Step_Number, "0000")
 '各項目の設定
 Select Case Number
  Case 0
   '
   SqDebugDisp.Label_DeviceInf(0).Caption = ""
   SqDebugDisp.Label_DeviceInf(1).Caption = ""
   SqDebugDisp.Label_DeviceInf(2).Caption = Format(AdSensor.Power, "0")
   SqDebugDisp.Label_DeviceInf(3).Caption = Format(AdSensor.CurrentR, "0")
   SqDebugDisp.Label_DeviceInf(4).Caption = Format(SqDataTbl_Value.BypassCh, "0")
   SqDebugDisp.Label_DeviceInf(5).Caption = Format(SqDataTbl_Value.InjCh(1), "0")
   SqDebugDisp.Label_DeviceInf(6).Caption = Format(AdSensor.Th(0), "0")
   SqDebugDisp.Label_DeviceInf(7).Caption = Format(AdSensor.Th(1), "0")
   SqDebugDisp.Label_DeviceInf(8).Caption = Format(AdSensor.Th(2), "0")
   SqDebugDisp.Label_DeviceInf(9).Caption = Format(AdSensor.Th(3), "0")
   SqDebugDisp.Label_DeviceInf(10).Caption = Format(AdSensor.Th(4), "0")
   '項目のﾘｾｯﾄ
   SqDebugDisp.Text_SndD.Text = ""
   SqDebugDisp.Text_RcvD.Text = ""
   SqDebugDisp.Text_CmpD.Text = ""
   SqDebugDisp.Label_Mode.Caption = ""
   SqDebugDisp.Label_Err.Caption = ""
   SqDebugDisp.Label_Power.Caption = ""
   SqDebugDisp.Label_BpGas.Caption = ""
   SqDebugDisp.Label_BpLeq.Caption = ""
   For i = 1 To 3
    For j = 1 To 6
     k = i * 10 + j
     SqDebugDisp.Label_Val(k).Caption = ""
    Next j
    For j = 1 To 3
     k = i * 10 + j
     SqDebugDisp.Label_VALUE(k).Caption = ""
    Next j
   Next i
  Case 1 To 3, 4
   '各項目へ代入
   Select Case CInt(Val(ModelBaseDB.ChekerFlg))
    Case 1
     SqDebugDisp.Text_SndD.Text = Sky63_Ack.Data_Snd
     SqDebugDisp.Text_RcvD.Text = Sky63_Ack.Data_Rcv
     SqDebugDisp.Text_CmpD.Text = Sqdata(Step_Number).CmpRcv_D
    Case 3
     SqDebugDisp.Text_SndD.Text = EX4_Ack.Data_Snd
     SqDebugDisp.Text_RcvD.Text = EX4_Ack.Data_Rcv
     SqDebugDisp.Text_CmpD.Text = Sqdata(Step_Number).CmpRcv_MD + String(10, "-") + Sqdata(Step_Number).CmpRcv_D
    Case 4
     SqDebugDisp.Text_SndD.Text = SP_Ack.Data_Snd
     SqDebugDisp.Text_RcvD.Text = SP_Ack.Data_Rcv
     SqDebugDisp.Text_CmpD.Text = Sqdata(Step_Number).CmpRcv_MD + Sqdata(Step_Number).CmpRcv_D
    Case 5
     SqDebugDisp.Text_SndD.Text = NSky_Ack.Data_Snd
     SqDebugDisp.Text_RcvD.Text = NSky_Ack.Data_Rcv
     SqDebugDisp.Text_CmpD.Text = Sqdata(Step_Number).CmpRcv_D
    Case 6
     SqDebugDisp.Text_SndD.Text = QA_Ack.Data_Snd
     SqDebugDisp.Text_RcvD.Text = QA_Ack.Data_Rcv
     SqDebugDisp.Text_CmpD.Text = Sqdata(Step_Number).CmpRcv_D
    Case 7
     SqDebugDisp.Text_SndD.Text = LK_Ack.Data_Snd
     SqDebugDisp.Text_RcvD.Text = LK_Ack.Data_Rcv
     SqDebugDisp.Text_CmpD.Text = Sqdata(Step_Number).CmpRcv_D
    Case 8
     SqDebugDisp.Text_SndD.Text = Sqdata(Step_Number).Snd_D
     SqDebugDisp.Text_RcvD.Text = Sky63_RcvStr
     SqDebugDisp.Text_CmpD.Text = Sqdata(Step_Number).CmpRcv_D
   End Select
   SqDebugDisp.Label_Power.Caption = IIf((Val(Sqdata(Step_Number).Vlt_FL) = 0), "OFF", Sqdata(Step_Number).Vlt_FL)
   SqDebugDisp.Label_BpGas.Caption = IIf((Sqdata(Step_Number).BP_GS = "1"), "Open", "Close")
   SqDebugDisp.Label_BpLeq.Caption = IIf((Sqdata(Step_Number).BP_LQ = "1"), "Open", "Close")
   SqDebugDisp.Label_Mode.Caption = IIf((Trim(Sqdata(Step_Number).Mode_No) = ""), "", Sqdata(Step_Number).Mode_No)
   SqDebugDisp.Label_Err.Caption = IIf((Trim(Sqdata(Step_Number).Err_Code) = ""), "", Sqdata(Step_Number).Err_Code)
   If (Number <= 3) Then
    For j = 1 To 6
     k = Number * 10 + j
     If (Trim(Ja + Jb + Jc) <> "") Then
      SqDebugDisp.Label_Val(k).Caption = Sqdata(Step_Number).CMP_JP(j, Number)
     Else
      SqDebugDisp.Label_Val(k).Caption = ""
     End If
    Next j
    SqDebugDisp.Label_VALUE(Number * 10 + 1).Caption = IIf((Trim(Ja) = ""), "", Ja)
    SqDebugDisp.Label_VALUE(Number * 10 + 2).Caption = IIf((Trim(Jb) = ""), "", Jb)
    SqDebugDisp.Label_VALUE(Number * 10 + 3).Caption = IIf((Trim(Jc) = ""), "", Jc)
   End If
  Case Else
   '特に実行しない
 End Select
 'ADﾎﾞｰﾄﾞ入力値の更新
 For i = 0 To AdBoardChMax - 1
  SqDebugDisp.Label_AdValue(i).Caption = Format(AdSmpData(i), " ##0.0")
 Next i
 '製品ｾﾝｻ情報の更新
 SqDebugDisp.Label_SenValue(0).Caption = Format(InfTmp.Ta, "0.0")
 SqDebugDisp.Label_SenValue(1).Caption = Format(InfTmp.Tb(1), "0.0")
 SqDebugDisp.Label_SenValue(2).Caption = Format(InfTmp.Tb(2), "0.0")
 SqDebugDisp.Label_SenValue(3).Caption = Format(InfTmp.Tdi, "0.0")
 SqDebugDisp.Label_SenValue(4).Caption = Format(InfTmp.Tds(1), "0.0")
 SqDebugDisp.Label_SenValue(5).Caption = Format(InfTmp.Tds(2), "0.0")
 SqDebugDisp.Label_SenValue(6).Caption = Format(InfTmp.Ts, "0.0")
 SqDebugDisp.Label_SenValue(7).Caption = Format(InfTmp.Tsh, "0.0")
 SqDebugDisp.Label_SenValue(8).Caption = Format(InfTmp.To, "0.0")
 SqDebugDisp.Label_SenValue(9).Caption = Format(InfTmp.Hp(1), "0.0")
 SqDebugDisp.Label_SenValue(10).Caption = Format(InfTmp.Hp(2), "0.0")
 SqDebugDisp.Label_SenValue(11).Caption = ""
 SqDebugDisp.Label_SenValue(12).Caption = Format(InfTmp.Lp, "0.0")
 SqDebugDisp.Label_SenValue(13).Caption = Format(InfTmp.CT(1), "0.0")
 SqDebugDisp.Label_SenValue(14).Caption = Format(InfTmp.CT(2), "0.0")
 SqDebugDisp.Label_SenValue(15).Caption = Format(InfTmp.FanRpm(1), "0")
 SqDebugDisp.Label_SenValue(16).Caption = Format(InfTmp.FanRpm(2), "0")
 SqDebugDisp.Label_SenValue(17).Caption = Format(InfTmp.MiconVer, ">")
EXXD:
 '戻り値の設定
 SqDebugStatusDisp = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function
 
'エラー処理ルーチン
Ers_SqDebugStatusDisp:
 Xer = False
 Resume Next

End Function
Public Function GRAPH_Draw_Mark(DrawMode As Integer, TestMode As Integer, Channel As Integer) As Boolean
'*************************************************
'機能説明：マーク表示処理
'種類　　：関数
'引数　　：
'戻り値　：
'*************************************************

'*************************************************
'function illustration：graph mark initialized
'type　　             ：function
'parameter            ：DrawMode,TestMode,Channel
'return　             ：true:normality,false:abnormality
'*************************************************

Dim i As Integer
Dim j As Integer
Dim Col As Integer
Dim DrawMarkPos As Integer
Dim Xer As Boolean

 '戻り値の初期化
 Xer = True
 'エラー処理の設定
 On Error GoTo Ers_GRAPH_Draw_Mark
 '矢印処理は横棒グラフのみとする
 '20070710 矢印が表示されないのを修正
 'If (Graph_Visual(i) <> 1) Then
 If (Graph_Visual(Channel) <> 1) Then
  Xer = False
  GoTo EXXD
 End If
 '矢印の描画処理
 i = Channel
 If (GraphMarkCh(TestMode, i) = 1) Then
  Select Case DrawMode
   Case 2
    '矢印の消去処理
    Col = 0
    DrawMarkPos = DrawMarkPosBackUp(i)
    GoSub DrawMark
   Case 1
    '現在値にマーク(矢印)を付ける
    Col = 15
   Case Else
    Col = 11
  End Select
  '表示位置の計算
  If (Graph_Data(i) < Graph_Min(i)) Then
   '表示枠より小さい場合
   DrawMarkPos = Graph_X(i)
  ElseIf (Graph_Data(i) <= Graph_Max(i)) Then
   '表示枠以内の場合
   DrawMarkPos = CInt((Graph_Data(i) - Graph_Min(i)) * X_Scale(i)) + Graph_X(i)
  ElseIf (Graph_Data(i) > Graph_Max(i)) Then
   '表示枠より大きい場合
   DrawMarkPos = Graph_X(i) + Graph_Width(i)
  End If
  '矢印描画
  GoSub DrawMark
  '矢印の更新
 End If
EXXD:
 '戻り値の設定
 GRAPH_Draw_Mark = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'矢印の描画
DrawMark:
 'ﾏｰｸ位置の保存
 DrawMarkPosBackUp(i) = DrawMarkPos
 '横棒ｸﾞﾗﾌの場合のみ有効とする
 If (Graph_Visual(i) = 1) Then
  '次行を実行時、必ずエラーが発生するので同じｺﾏﾝﾄﾞを並べて対応する
  
  GraphObject.DrawWidth = 3
  GraphObject.Line (DrawMarkPos, Graph_Y(i) + 5)-Step(3, -6), QBColor(Col)
  GraphObject.Line (DrawMarkPos, Graph_Y(i) + 5)-Step(3, -6), QBColor(Col)
  GraphObject.Line -Step(-6, 0), QBColor(Col)
  GraphObject.Line -Step(3, 6), QBColor(Col)
  GraphObject.Line -Step(0, -16), QBColor(Col)
  GraphObject.Line -Step(0, 0), QBColor(Col)
  GraphObject.DrawWidth = 1
  '文字表示
  If (GraphMarkMsg(TestMode) <> "") Then
   GraphObject.ForeColor = QBColor(Col)
   'ﾌｫﾝﾄｻｲｽﾞの1/2位が適当
   GraphObject.FontSize = 12
   GraphObject.CurrentX = (DrawMarkPos - 4)
   GraphObject.CurrentY = Graph_Y(i) - 16
   GraphObject.Print GraphMarkMsg(TestMode)
  End If
 End If
Return

'エラー処理ルーチン
Ers_GRAPH_Draw_Mark:
 Xer = False
 Resume Next

End Function
Private Function Graph_InitializeType() As Boolean
'*************************************************
'機能説明：画面種類(ｸﾞﾗﾌ重複情報)の設定処理
'種類　　：関数
'引数　　：無
'戻り値　：
'*************************************************

'*************************************************
'function illustration：graph type initialized
'type　　             ：function
'parameter            ：nothing
'return　             ：true:normality,false:abnormality
'*************************************************

Dim i As Integer, j As Integer
Dim Xer As Boolean

 'エラー処理の設定
 On Error GoTo Ers_Graph_InitializeType
 '戻り値の初期設定
 Xer = True
 '変数の初期化
 For i = 0 To GraphChMax - 1
  Graph_SameFlg(i) = 0
 Next i

 '重複するグラフが３つあった場合、グラフ１はグラフ２と同じ：グラフ２はグラフ５と同じ→グラフ２とグラフ５も同じ
 'とすることで、１元管理を行う
 For i = 0 To GraphChMax - 1
  For j = i + 1 To GraphChMax - 1
   If ((Graph_XOrignal(i) = Graph_XOrignal(j)) And (Graph_YOrignal(i) = Graph_YOrignal(j)) And (Graph_Visual(i) = Graph_Visual(j))) Then
    If (Graph_Visual(i) = 4) Then
     '値のみ表示する場合は対象外
     Exit For
    End If
    Graph_SameFlg(i) = j
    '重複するグラフ間の最大(小)値・表示幅の統一
    Graph_Max(j) = Graph_Max(i)
    Graph_Min(j) = Graph_Min(i)
    Graph_Width(j) = Graph_Width(i)
    'グラフ種類による表示位置の再設定
    Select Case Graph_Visual(j)
     Case 1
      '横棒グラフ(縦軸：無　横軸：AD値)
      '同種の場合、下側へ連結
      Graph_Y(j) = Graph_Y(i) + Graph_Height(i)
     Case 2
      '縦棒グラフ(縦軸：AD値　横軸：無)
      '同種の場合、右側へ連結
      Graph_X(j) = Graph_X(i) + Graph_Width(i)
     Case 3
      '折れ線グラフ(縦軸：AD値　横軸：時間)
      'ここで処理することは、特になし
    End Select
    '検索開始から最初に一致するﾃﾞｰﾀがあったら、検索終了とする
    Exit For
   End If
  Next j
 Next i
EXXD:
 '戻り値の設定
 Graph_InitializeType = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_Graph_InitializeType:
 Xer = False
 Resume Next

End Function
Public Function GraphDispMsg() As Boolean
'*************************************************
'機能説明：画面メッセージの表示処理
'種類　　：ｻﾌﾞﾙｰﾁﾝ
'引数　　：無
'戻り値　：無
'*************************************************

'*************************************************
'function illustration：drawing in graph message
'type　　             ：function
'parameter            ：nothing
'return　             ：true:normality,false:abnormality
'*************************************************

Dim i As Integer
Dim MsgFileName As String
Dim SysMsgNo As Integer
Dim ErrMsgNo As Integer
Dim ModeMsgNo As Integer
Dim Tmp As String

 'エラー処理の設定
 On Error GoTo Ers
SystemMsgDisp:
 '検査中の表示
 If (PlcInp.DoTest = True) Then
  '準備ボタンの状態確認
  SysMsgNo = 3
 ElseIf (PlcInp.ReadySW = True) Then
  If (ReadyFlg = True) Then
   If (RtJudgeOK = True) Then
    '検査正常終了
    SysMsgNo = 4
   ElseIf (RtJudgeNG = True) Then
    '検査異常終了
    SysMsgNo = 5
    
    '20070706 異常圧力・電流 の場合の表示変更
    If AdSensorEmergencyStop Then SysMsgNo = 7
    
   Else
    
    If Retry_Check_F = False Then
     '再検査不可のメッセージ(をだすか？）
     SysMsgNo = 2
    Else
     '20070822 配管治具チェック状態表示追加
     Select Case PlcInp.ChkJig
     Case 1
      '配管治具チェック 未
      SysMsgNo = 8
     Case 2
      '配管治具チェック NG
      SysMsgNo = 9
     Case Else
      '開始ボタンＯＮの要求指示
      SysMsgNo = 2
     End Select
    End If
   
   End If
  Else
   If (RtJudgeOK = True) Then
    '検査正常終了
    SysMsgNo = 4
   ElseIf (RtJudgeNG = True) Then
    '検査異常終了
    SysMsgNo = 5
    
    '20070706 異常圧力・電流 の場合の表示変更
    If AdSensorEmergencyStop Then SysMsgNo = 7
    
   Else
    '070518 ５０Ｈｚ／６０Ｈｚ対応追加
    If HzNG_F = 1 Then
     SysMsgNo = 6
    Else
     'バーコードの読込要求
     SysMsgNo = 1
    End If
   End If
  End If
 Else
  '準備ボタンＯＮの要求指示
  SysMsgNo = 0
 End If
 'ﾌｧｲﾙ名の指定
 MsgFileName = PathDb_SystemMsg + "\PC" + Format(SysMsgNo, "000")
 Select Case Language
  Case 1
   '英語
   MsgFileName = MsgFileName + "E"
  Case 2
   'タイ語
   MsgFileName = MsgFileName + "T"
  Case 3
   '中国語
   MsgFileName = MsgFileName + "C"
 End Select
 MsgFileName = MsgFileName + ".bmp"
 Tmp = Dir(MsgFileName)
 If (Trim(Tmp) <> "") Then
  'ｼｽﾃﾑﾒｯｾｰｼﾞの表示処理
  SysNoObject.Picture = LoadPicture(MsgFileName)
 Else
  'ファイルが無い場合は、何も表示しない
  MsgFileName = PathDb_SystemMsg + "\PC_None.bmp"
  SysNoObject.Picture = LoadPicture(MsgFileName)
 End If

ModeMsgDisp:
 'ﾓｰﾄﾞｺﾒﾝﾄ
 If (Step_Number > 0) Then
  ModeMsgNo = CheckMode
 ElseIf (Step_Number = 0) And (RtJudgeOK = True) Then
  ModeMsgNo = 0
 Else
  '異常終了時に検査項目名を残すため、以降の処理は実行しない
  GoTo ErrMsgDisp
 End If
 'ﾌｧｲﾙ名の指定
 'MsgFileName = PathDb_KensaMsg + "\K" + Format(ModeMsgNo, "000")
 'Select Case Language
 ' Case 1
   '英語
 '  MsgFileName = MsgFileName + "E"
 ' Case 2
   'タイ語
 '  MsgFileName = MsgFileName + "T"
 ' Case 3
   '中国語
 '  MsgFileName = MsgFileName + "C"
 'End Select
 'MsgFileName = MsgFileName + ".bmp"
' Tmp = Dir(MsgFileName)
' If (Trim(Tmp) <> "") Then
'  '検査項目の表示処理
'  ModeNoObject.Picture = LoadPicture(MsgFileName)
' Else
  'ファイルが無い場合は、何も表示しない
'  MsgFileName = PathDb_KensaMsg + "\K000.bmp"
'  ModeNoObject.Picture = LoadPicture(MsgFileName)
' End If
  
  'If ModeMsgNo <> 0 Then
  ' i = ModeMsgNo
  ' ModeNoObject.Caption = CmtDat(i).Mode
  'Else
  ' i = Step_Number
  ' If i <> 0 Then
  '  ModeNoObject.Caption = Sqdata(i).ModeComment
  ' Else
  '  ModeNoObject.Caption = ""
  ' End If
  'End If

  i = Step_Number
  
  If Trim(Sqdata(i).ModeComment) <> "" Then
   ModeNoObject.Caption = Sqdata(i).ModeComment
  Else
   If ModeMsgNo <> 0 Then
    i = ModeMsgNo
    ModeNoObject.Caption = CmtDat(i).Mode
   Else
    ModeNoObject.Caption = ""
   End If
  End If

ErrMsgDisp:
 'ｴﾗｰｺﾒﾝﾄ
 If (Step_Number > 0) Or (RtJudgeNG = True) Then
  'ﾒｯｾｰｼﾞ番号の設定
  ErrMsgNo = Test_ErrCode
  'ｴﾗｰ種別
  If (ErrMsgNo > 0) Then
   Tmp = Trim(OpcInf.KeyWordOfErr)
  Else
   Tmp = ""
  End If
 ElseIf (Step_Number = 0) And (RtJudgeOK = True) Then
  'ﾒｯｾｰｼﾞ番号をﾘｾｯﾄ
  ErrMsgNo = 0
 Else
  '異常終了時に異常内容を残すため、以降の処理は実行しない
  GoTo EXXD
 End If
 'ﾌｧｲﾙ名の指定
 'MsgFileName = PathDb_ErrMsg + "\E" + Tmp + Format(ErrMsgNo, "000")
 'Select Case Language
 ' Case 1
 '  '英語
 '  MsgFileName = MsgFileName + "E"
 ' Case 2
 '  'タイ語
 '  MsgFileName = MsgFileName + "T"
 ' Case 3
 '  '中国語
 '  MsgFileName = MsgFileName + "C"
 'End Select
 'MsgFileName = MsgFileName + ".bmp"
 'Tmp = Dir(MsgFileName)
 'If (Trim(Tmp) <> "") Then
 ' 'ｴﾗｰﾒｯｾｰｼﾞの表示処理
 ' ErrNoObject.Picture = LoadPicture(MsgFileName)
 'Else
 ' 'ファイルが無い場合は、何も表示しない
 ' MsgFileName = PathDb_ErrMsg + "\E000.bmp"
 ' ErrNoObject.Picture = LoadPicture(MsgFileName)
 'End If
  
  If ErrMsgNo <> 0 Then
   i = ErrMsgNo
   ErrNoObject.Caption = CmtDat(i).Error
  Else
   i = Step_Number
   If i <> 0 Then
    ErrNoObject.Caption = Sqdata(i).ErrComment
   Else
    ErrNoObject.Caption = ""
   End If
  End If

  'i = Step_Number
  
  'If Trim(Sqdata(i).ErrComment) <> "" Then
  ' ErrNoObject.Caption = Sqdata(i).ErrComment
  'Else
  ' If ErrMsgNo <> 0 Then
  '  i = ErrMsgNo
  '  ErrNoObject.Caption = CmtDat(i).Error
  ' Else
  '  ErrNoObject.Caption = ""
  ' End If
  'End If
  
  'SetDataObj.Caption = "Ja1:" + CStr(DispJa(1)) + "Jb1:" + CStr(DispJb(1)) + "Jc1:" + CStr(DispJc(1)) _
                      + "Ja2:" + CStr(DispJa(2)) + "Jb2:" + CStr(DispJb(2)) + "Jc2:" + CStr(DispJc(2)) _
                      + "Ja3:" + CStr(DispJa(3)) + "Jb3:" + CStr(DispJa(3)) + "Jc3:" + CStr(DispJc(3))

EXXD:
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers:
 Resume Next

End Function
Public Function DispValueUpLowReset(Req As Boolean) As Boolean
'*************************************************
'機能説明：上下限表示の初期化処理
'種類　　：関数
'引数　　：無
'戻り値　：無
'*************************************************

'*************************************************
'function illustration：display for bound pair
'type　　             ：function
'parameter            ：Req
'return　             ：true:normality,false:abnormality
'*************************************************

Dim i As Integer
Dim Xer As Boolean

 'エラー処理の設定
 On Error GoTo Ers_DispValueUpLowReset
 '戻り値の初期化
 Xer = True
 '上下限値の表示枠関連の初期化
 If (Req = True) Then
  For i = 0 To GraphChMax - 1
  '上下限値のﾘｾｯﾄ
   GraphValueUpData(i) = 0!
   GraphValueLowData(i) = 0!
   '表示色のﾘｾｯﾄ
   GraphValueDispObject(i).ForeColor = QBColor(15)
  Next i
 End If
EXXD:
 '戻り値の設定
 DispValueUpLowReset = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_DispValueUpLowReset:
 Xer = False
 GoTo EXXD

End Function


