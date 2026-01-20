Attribute VB_Name = "MdlFileCMP"
'now no use
Option Explicit

Public Blist_Hata(99) As Integer
Public Blist_Kiban(99) As String
Public Blist_Error(99) As String
Public Blist_Date(99) As String
Public Blist_Time(99) As String

'戻り値はTrue＝検査可能、False＝検査不可
'エラー内容はチェックしない
Public Function CheckNG_Search(seban_data As Integer, kiban_data As String, NGTime As Integer) As Boolean

Dim i As Integer
Dim Ret As Boolean
Dim now_date As Long
Dim now_time As Long
Dim chk_date As Long
Dim chk_time As Long

Dim str1 As String
Dim strTime As String

Dim chk_datetime As Date

    Ret = True

'20070710 日付時刻形式処理改善
'    str1 = Date
'
'
'    strTime = Format(Time, "HH:mm:ss")
'
'    If Left$(str1, 2) = "20" Then
'        now_date = CLng(Left$(Date, 4) + Mid$(Date, 6, 2) + Right$(Date, 2))
'    Else
'        now_date = "20" + CLng(Left$(Date, 2) + Mid$(Date, 4, 2) + Right$(Date, 2))
'    End If
'
'    now_time = CLng(Left$(strTime, 2) + Mid$(strTime, 4, 2))
'
'    NGTime = NGTime * 100
'
'    For i = 0 To 99
'
'        'まず取得した背番号がファイル内に存在しているのか確認
'        If seban_data = Blist_Hata(i) Then
'            '次に機番をチェックする
'            If kiban_data = Blist_Kiban(i) Then
'                '背番号、機番が一致した場合検査した日付をチェックする
'                chk_date = CLng(Left$(Blist_Date(i), 4) + Mid$(Blist_Date(i), 6, 2) + Right$(Blist_Date(i), 2))
'                chk_time = CLng(Left$(Blist_Time(i), 2) + Mid$(Blist_Time(i), 4, 2))
'                If (now_date = chk_date) Or (now_date = chk_date - 1) Or (now_date = chk_date + 1) Then
'                    'NGtime以内の場合再検査不能にする
'                    If (now_time >= chk_time - NGTime) And (now_time <= chk_time + NGTime) Then
'                        Ret = False
'                        Exit For
'                    End If
'                End If
'            End If
'        End If
'    Next i
    
    For i = 0 To 99
        'まず取得した背番号がファイル内に存在しているのか確認
        If seban_data = Blist_Hata(i) Then
            '次に機番をチェックする
            If kiban_data = Blist_Kiban(i) Then
                'NGtime以内の場合再検査不能にする
                chk_datetime = DateValue(Blist_Date(i)) + TimeValue(Blist_Time(i))
                If (DateDiff("n", chk_datetime, Now) < NGTime * 60) Then
                    Ret = False
                    Exit For
                End If
            End If
        End If
    Next i

    CheckNG_Search = Ret

End Function

Public Sub Open_Blist()

Dim i As Integer
    '20070710 ファイルが無いときの処理追加
    On Error GoTo Ers_Open_Blist

    i = 0
    
    Open "C:\Blist\Blist.csv" For Input As #1

    For i = 0 To 99
        If EOF(1) Then
            '20070710 ファイルのクローズ処理追加
            Close #1
            Exit Sub
        End If
    
        Input #1, Blist_Hata(i), Blist_Kiban(i), Blist_Error(i), Blist_Date(i), Blist_Time(i)
    Next i
    
    Close #1
    
    Exit Sub
    
Ers_Open_Blist:

End Sub

Public Sub Save_Blist()

Dim i As Integer
    
    '20070710 ファイルが無いときの処理追加
    On Error GoTo Ers_Save_Blist

    i = 0
    MkDir ("C:\Blist")
    Open "C:\Blist\Blist.csv" For Output As #1

    For i = 0 To 99
        Write #1, Blist_Hata(i), Blist_Kiban(i), Blist_Error(i), Blist_Date(i), Blist_Time(i)
    Next i
    
    Close #1
    
    Exit Sub
Ers_Save_Blist:
    Resume Next
End Sub

'変数（配列）の１番目のデータを削除して２番目以降を１つ上にシフトする
Public Sub Shift_Blist()

Dim i As Integer

    For i = 0 To 98
        Blist_Hata(i) = Blist_Hata(i + 1)
        Blist_Kiban(i) = Blist_Kiban(i + 1)
        Blist_Error(i) = Blist_Error(i + 1)
        Blist_Date(i) = Blist_Date(i + 1)
        Blist_Time(i) = Blist_Time(i + 1)
    Next i

    Blist_Hata(99) = 0
    Blist_Kiban(99) = ""
    Blist_Error(99) = ""
    Blist_Date(99) = ""
    Blist_Time(99) = ""

End Sub

'テストファイル作成用（プログラム上では未使用）
Public Sub TEST_Blist()

Dim i As Integer

    i = 0
    
    For i = 0 To 999
        Blist_Hata(i) = i
        Blist_Kiban(i) = "A" + Format(CStr(i), "000000")
        
        If Left$(Date, 2) = "20" Then
            Blist_Date(i) = Date
        Else
            Blist_Date(i) = "20" + CStr(Date)
        End If
        
        Blist_Time(i) = Left$(Time, 2) + ":" + Mid$(Time, 4, 2)
    Next i
    
    Open "C:\Blist\Blist.csv" For Output As #1

    For i = 0 To 999
        Write #1, Blist_Hata(i), Blist_Kiban(i), Blist_Error(i), Blist_Date(i), Blist_Time(i)
    Next i
    
    Close #1

End Sub

Public Sub LoadErrorList()

Dim i As Integer

    On Error GoTo Ers_LoadErrorList
    
    Open PathDb_SetData + "\" + "ErrorList.csv" For Input As #1
    
    Input #1, ErrorTime
    
    For i = 0 To 255
        Input #1, Error_List(i)
    Next i
    
    Close #1
    
    Exit Sub

Ers_LoadErrorList:
    Resume Next

End Sub

