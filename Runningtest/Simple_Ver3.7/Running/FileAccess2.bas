Attribute VB_Name = "FileAccess2"
'Public Type E2Format
'  Len As Integer
'  CalcData(42) As Integer
'  DataName(42) As String
'End Type

'Public Type E3Format
'  DemandCode As String
'  Len As Integer
'  CalcData(42) As Integer
'  DataName(42) As String
'End Type

Public Type EEPFormat
  Len As Integer
  Data As String
End Type

Public Type CommentFormat
  Number As String
  Mode As String
  Error As String
End Type

'Public Type VariableFormat
'  Number As String
'  Parameter As String
'  Var_Name As String
'End Type

Public WriteEEP(16) As EEPFormat
Public CmpEEP(16) As EEPFormat
Public CmtDat(999) As CommentFormat

'050811 ダイレクトダウンロード対応(とりあえず１０００個バッファを用意する)
'Public WrtDownLoad(99) As String
'Public CmpDownLoad(99) As String
Public WrtDownLoad(999) As String
Public CmpDownLoad(999) As String

'now no use
Public Function LoadE3CmdDB(HataNo As String) As Boolean

'*************************************************
'function illustration：E3 command file read for EX4 checker
'type　　             ：function
'parameter            ：HataNo(Sebango)
'return　             ：true:normality,false:abnormality
'*************************************************

Dim i As Integer
Dim j As Integer
Dim Xer As Boolean
Dim str1 As String

    Xer = True

    On Error GoTo Ers_LoadE3CmdDB

    str1 = Format(HataNo, "0000")

    Open PathDb_SetData + "\E3Cmd" + str1 + ".csv" For Input As #1

    For i = 0 To 255
        Input #1, E3Mem(i).DemandCode
        Input #1, E3Mem(i).Len
        For j = 0 To 41
            Input #1, E3Mem(i).CalcData(j)
            Input #1, E3Mem(i).DataName(j)
        Next j
    Next i

EXXD:
    Close #1
    On Error GoTo 0
    LoadE3CmdDB = Xer
    Exit Function

Ers_LoadE3CmdDB:
    Call MsgBox("Don't Load E3's DataBase!!", vbCritical, "Message Box - LoadE3CmdDB")
    Xer = False

End Function

'now no use
Public Function LoadE2CmdDB(HataNo As String) As Boolean

'*************************************************
'function illustration：E2 command file read for EX4 checker
'type　　             ：function
'parameter            ：HataNo(Sebango)
'return　             ：true:normality,false:abnormality
'*************************************************

Dim i As Integer
Dim Xer As Boolean
Dim str1 As String

    Xer = True

    On Error GoTo Ers_LoadE2CmdDB

    str1 = Format(HataNo, "0000")

    Open PathDb_SetData + "\E2Cmd" + str1 + ".csv" For Input As #1

    Input #1, E2Mem.Len
    For i = 0 To 41
        Input #1, E2Mem.CalcData(i)
        Input #1, E2Mem.DataName(i)
    Next i

EXXD:
    Close #1
    On Error GoTo 0
    LoadE2CmdDB = Xer
    Exit Function

Ers_LoadE2CmdDB:
    Call MsgBox("Don't Load E2's DataBase!!", vbCritical, "Message Box - LoadE2CmdDB")
    Xer = False

End Function

Public Function Load_EEPCmd() As Boolean

'*************************************************
'function illustration：EEPROM data file read
'type　　             ：function
'parameter            ：nothing
'return　             ：true:normality,false:abnormality
'*************************************************

Dim i As Integer
Dim j As Integer
Dim PathTmp As String
Dim Ret As Boolean

    Ret = True
    
    On Error GoTo Ers_Load_EEPCmd
    
    If (Dir(PathDb_SetData + "\EEPDat.csv", vbNormal) <> "") Then
        Open PathDb_SetData + "\EEPDat.csv" For Input As #1

        For i = 1 To 9999
            Input #1, EEPData(i).HataNo
            
            For j = 0 To 15
                Input #1, EEPData(i).WriteLen(j)
                Input #1, EEPData(i).WriteData(j)
                Input #1, EEPData(i).CmpLen(j)
                Input #1, EEPData(i).CmpData(j)
            Next j
        Next i
    
        Close #1
    Else
        Ret = False
    End If

EXXD:
    Load_EEPCmd = Ret
 
    On Error GoTo 0
 
    Exit Function

Ers_Load_EEPCmd:
    Ret = False
    Resume Next

End Function

Public Function LoadComment() As Boolean

'*************************************************
'function illustration：sequence comment file read
'type　　             ：function
'parameter            ：nothing
'return　             ：true:normality,false:abnormality
'*************************************************

Dim i As Integer
Dim j As Integer
Dim PathTmp As String
Dim Ret As Boolean

    Ret = True
    
    On Error GoTo Ers_LoadComment
    
    If (Dir(PathDb_SetData + "\Comment.csv", vbNormal) <> "") Then
        Open PathDb_SetData + "\Comment.csv" For Input As #1
        For i = 1 To 999
            With CmtDat(i)
                Input #1, .Number
                Input #1, .Mode
                Input #1, .Error
            End With
        Next i
        Close #1
    Else
        Ret = False
    End If
    
EXXD:
    LoadComment = Ret
 
    On Error GoTo 0
 
    Exit Function

Ers_LoadComment:
    Ret = False
    Resume Next

End Function

Public Function LoadVarDat() As Boolean

'*************************************************
'function illustration：variable file read
'type　　             ：function
'parameter            ：nothing
'return　             ：true:normality,false:abnormality
'*************************************************

Dim i As Integer
Dim Xer As Boolean

    Xer = True

    On Error GoTo Ers_LoadVarDat

    If (Dir(PathDb_SetData + "\" + "VarDat.csv") <> "") Then
        Open PathDb_SetData + "\" + "VarDat.csv" For Input As #1
    Else
        Call MsgBox("There isn't File of Vairiable Data's DataBase!!", vbCritical, "Message Box - LoadVarDat")
        Xer = False
        GoTo EXXD
    End If
 
    For i = 0 To 199
        Input #1, Var_dat(i).Number
        Input #1, Var_dat(i).Parameter
        Input #1, Var_dat(i).Var_Name
    Next i

Jmp:
    Close #1

EXXD:
    On Error GoTo 0
    LoadVarDat = Xer
    Exit Function

Ers_LoadVarDat:
    Call MsgBox("Don't Load Variable Data!!", vbCritical, "Message Box - LoadVarDat")
    Xer = False
    GoTo Jmp

End Function

Public Function LoadIDFile(FileName As String) As Boolean

'*************************************************
'function illustration：Micon ID file read
'type　　             ：function
'parameter            ：FileName
'return　             ：true:normality,false:abnormality
'*************************************************

Dim i As Integer
Dim Xer As Boolean
Dim FilePath As String

    Xer = True

    On Error GoTo Ers_LoadIDFile
    
    If Trim(FileName) = "" Then
        LoadIDFile = False
        Exit Function
    End If

    FilePath = PathDb_EEprom + "\" + FileName

    Open FilePath For Input As #1

    For i = 1 To 10
        Input #1, MiconID_dat(i).Number, MiconID_dat(i).MiconID
    Next i

    GoTo Jmp

Ers_LoadIDFile:
    Xer = False

Jmp:
    Close #1
    LoadIDFile = Xer

End Function

Public Function ReadModelBaseDB(ByRef TmpFind As String) As Boolean
'*************************************************
'機能説明：処理
'種類　　：関数
'引数　　：TmpFind 検索項目
'　　　　　Mode    検索方法 0:背番号 2:機種名 3:検査ﾊﾟﾀｰﾝ
'戻り値　：無
'*************************************************

'*************************************************
'function illustration：transrlation of Sebango data(hatadata -> execution data)
'type　　             ：function
'parameter            ：TmpFind(Sebango)
'return　             ：true:normality,false:abnormality
'*************************************************

Dim i As Integer
Dim j As Integer
Dim Xer As Boolean

 Xer = True
 
 On Error GoTo Ers_ReadModelBaseDB
 
 '071215
 'Form_TM.Timer_PLC.Enabled = False
 
 i = CInt(TmpFind)
 
 ModelBaseDB.Number = Format(HataData(i).Number, "0000")
 ModelBaseDB.Name = IIf(IsNull(HataData(i).Name), Space(14), Left(HataData(i).Name + Space(14), 14))
 ModelBaseDB.PT = IIf(IsNull(HataData(i).PTFile), "", HataData(i).PTFile)
 
 ModelBaseDB.CH1Low = IIf(IsNull(HataData(i).CTHeater(0)), 0!, HataData(i).CTHeater(0))
 ModelBaseDB.CH1Up = IIf(IsNull(HataData(i).CTHeater(1)), 0!, HataData(i).CTHeater(1))
 ModelBaseDB.CH2Low = IIf(IsNull(HataData(i).CTHeater(2)), 0!, HataData(i).CTHeater(2))
 ModelBaseDB.CH2Up = IIf(IsNull(HataData(i).CTHeater(3)), 0!, HataData(i).CTHeater(3))
 ModelBaseDB.CH3Low = IIf(IsNull(HataData(i).CTHeater(4)), 0!, HataData(i).CTHeater(4))
 ModelBaseDB.CH3Up = IIf(IsNull(HataData(i).CTHeater(5)), 0!, HataData(i).CTHeater(5))
 
 ModelBaseDB.CoolCurLow = IIf(IsNull(HataData(i).CoolCur(0)), 0!, HataData(i).CoolCur(0))
 ModelBaseDB.CoolCurUp = IIf(IsNull(HataData(i).CoolCur(1)), 0!, HataData(i).CoolCur(1))
 ModelBaseDB.CoolPowerLow = IIf(IsNull(HataData(i).CoolPower(0)), 0!, HataData(i).CoolPower(0))
 ModelBaseDB.CoolPowerUp = IIf(IsNull(HataData(i).CoolPower(1)), 0!, HataData(i).CoolPower(1))
 ModelBaseDB.CoolPrsLow = IIf(IsNull(HataData(i).CoolPrs(0)), 0!, HataData(i).CoolPrs(0))
 ModelBaseDB.CoolPrsUp = IIf(IsNull(HataData(i).CoolPrs(1)), 0!, HataData(i).CoolPrs(1))
 
 ModelBaseDB.HotCurLow = IIf(IsNull(HataData(i).HotCur(0)), 0!, HataData(i).HotCur(0))
 ModelBaseDB.HotCurUp = IIf(IsNull(HataData(i).HotCur(1)), 0!, HataData(i).HotCur(1))
 ModelBaseDB.HotPowerLow = IIf(IsNull(HataData(i).HotPower(0)), 0!, HataData(i).HotPower(0))
 ModelBaseDB.HotPowerUp = IIf(IsNull(HataData(i).HotPower(1)), 0!, HataData(i).HotPower(1))
 ModelBaseDB.HotPrsLow = IIf(IsNull(HataData(i).HotPrs(0)), 0!, HataData(i).HotPrs(0))
 ModelBaseDB.HotPrsUp = IIf(IsNull(HataData(i).HotPrs(1)), 0!, HataData(i).HotPrs(1))
 
 ModelBaseDB.WrtEEPFile = IIf(IsNull(Trim(HataData(i).WrtEEPFile)), Space(15), HataData(i).WrtEEPFile)
 ModelBaseDB.CmpEEPFile = IIf(IsNull(Trim(HataData(i).CmpEEPFile)), Space(15), HataData(i).CmpEEPFile)
 
 ModelBaseDB.IDFile = IIf(IsNull(Trim(HataData(i).IDFile)), Space(15), HataData(i).IDFile)
 ModelBaseDB.CmdFile = IIf(IsNull(Trim(HataData(i).CmdFile)), Space(15), HataData(i).CmdFile)
 ModelBaseDB.VoltFlg = IIf(IsNull(HataData(i).VoltFlg), 0, HataData(i).VoltFlg)
 ModelBaseDB.ByPassSel = IIf(IsNull(HataData(i).ByPassSel), 0, HataData(i).ByPassSel)
 ModelBaseDB.UsefulAVR = IIf(IsNull(HataData(i).UsefulAVR), 0, HataData(i).UsefulAVR)
 ModelBaseDB.PowerLine = IIf(IsNull(HataData(i).PowerLine), 1, HataData(i).PowerLine)
 
 '070518 ５０Ｈｚ／６０Ｈｚ対応追加
 
 '2007.09.21
 ModelBaseDB.Freq = IIf(IsNull(HataData(i).Freq), 0, HataData(i).Freq)
 If Plc_UsefulFlg = 2 Then
    If (ModelBaseDB.Freq = 1 And PlcInp.Hz50 = 0) Or (ModelBaseDB.Freq = 2 And PlcInp.Hz60 = 0) Then
        HzNG_F = 1
        Xer = False
        GoTo EXXD
    Else
        HzNG_F = 0
    End If
 End If
 '20070921
 
 ModelBaseDB.Phase = IIf(IsNull(HataData(i).Phase), 1, HataData(i).Phase)
 
 '071215
 'Xer = Plc_MainCom()
 
 '070518 ５０Ｈｚ／６０Ｈｚ対応追加
 '070524 ファンRPMは５０／６０Ｈｚは使用しないよう変更
  
 '20070821 処理位置おかしいのを修正(If文の中からIf文の前に)
 ModelBaseDB.FanRpm = IIf(IsNull(HataData(i).FanRpm), 0!, HataData(i).FanRpm)
 
 '071215
 'If PlcInp.Hz50 = 0 And PlcInp.Hz60 = 1 And ModelBaseDB.FanRpm <> 1 Then   '60Hzの場合
 If (ModelBaseDB.Freq = 2 And ModelBaseDB.FanRpm <> 1) Or _
        (ModelBaseDB.Freq = 0 And PlcInp.Hz60 = 1 And ModelBaseDB.FanRpm <> 1) Then '60Hzの場合
  '20070821 処理位置おかしいのを修正(If文の前が正しい)
  'ModelBaseDB.FanRpm = IIf(IsNull(HataData(i).FanRpm), 0!, HataData(i).FanRpm)
  ModelBaseDB.FanLowHH = IIf(IsNull(HataData(i).Fan(0)), 0!, HataData(i).Fan(8))
  ModelBaseDB.FanUpHH = IIf(IsNull(HataData(i).Fan(1)), 0!, HataData(i).Fan(9))
  ModelBaseDB.FanLowH = IIf(IsNull(HataData(i).Fan(2)), 0!, HataData(i).Fan(10))
  ModelBaseDB.FanUpH = IIf(IsNull(HataData(i).Fan(3)), 0!, HataData(i).Fan(11))
  ModelBaseDB.FanLowL = IIf(IsNull(HataData(i).Fan(4)), 0!, HataData(i).Fan(12))
  ModelBaseDB.FanUpL = IIf(IsNull(HataData(i).Fan(5)), 0!, HataData(i).Fan(13))
  '050407 ファン数追加
  ModelBaseDB.FanLowLL = IIf(IsNull(HataData(i).Fan(6)), 0!, HataData(i).Fan(14))
  ModelBaseDB.FanUpLL = IIf(IsNull(HataData(i).Fan(7)), 0!, HataData(i).Fan(15))
 Else                                           '60Hzではない場合（50Hzの場合を含む）
  '20070821 処理位置おかしいのを修正(If文の前が正しい)
  'ModelBaseDB.FanRpm = IIf(IsNull(HataData(i).FanRpm), 0!, HataData(i).FanRpm)
  ModelBaseDB.FanLowHH = IIf(IsNull(HataData(i).Fan(0)), 0!, HataData(i).Fan(0))
  ModelBaseDB.FanUpHH = IIf(IsNull(HataData(i).Fan(1)), 0!, HataData(i).Fan(1))
  ModelBaseDB.FanLowH = IIf(IsNull(HataData(i).Fan(2)), 0!, HataData(i).Fan(2))
  ModelBaseDB.FanUpH = IIf(IsNull(HataData(i).Fan(3)), 0!, HataData(i).Fan(3))
  ModelBaseDB.FanLowL = IIf(IsNull(HataData(i).Fan(4)), 0!, HataData(i).Fan(4))
  ModelBaseDB.FanUpL = IIf(IsNull(HataData(i).Fan(5)), 0!, HataData(i).Fan(5))
  '050407 ファン数追加
  ModelBaseDB.FanLowLL = IIf(IsNull(HataData(i).Fan(6)), 0!, HataData(i).Fan(6))
  ModelBaseDB.FanUpLL = IIf(IsNull(HataData(i).Fan(7)), 0!, HataData(i).Fan(7))
 End If
 
 If HataData(i).ChkJig1 <> 0 Then
    If HataData(i).ChkJig1 <= 20 Then
        ModelBaseDB.ChkJig1 = HataData(i).ChkJig1
    Else
        ModelBaseDB.ChkJig1 = 0
    End If
 Else
    ModelBaseDB.ChkJig1 = 0
 End If
 
 If HataData(i).ChkJig2 <> 0 Then
    If 21 <= HataData(i).ChkJig2 And HataData(i).ChkJig2 <= 40 Then
        ModelBaseDB.ChkJig2 = HataData(i).ChkJig2
    Else
        ModelBaseDB.ChkJig2 = 0
    End If
 Else
    ModelBaseDB.ChkJig2 = 0
 End If
 
 ModelBaseDB.FanNum = IIf(IsNull(HataData(i).FanNum), 1, HataData(i).FanNum)
   
 ModelBaseDB.CCmdFile = IIf(IsNull(Trim(HataData(i).CCmdFile)), Space(15), HataData(i).CCmdFile)
  
 ModelBaseDB.InOut = IIf(IsNull(HataData(i).InOut), 1, HataData(i).InOut)
  
 If ModelBaseDB.InOut <> 0 Then
  ModelBaseDB.ChekerFlg = IIf(IsNull(HataData(i).ChekerFlg), 0, HataData(i).ChekerFlg)
  PlcOut.TransChecker = 0
 ElseIf ModelBaseDB.InOut = 0 Then
  ModelBaseDB.ChekerFlg = 3
  PlcOut.TransChecker = IIf(IsNull(HataData(i).ChekerFlg), 0, HataData(i).ChekerFlg)
 End If
  
 ModelBaseDB.RefCharge = IIf(IsNull(HataData(i).RefCharge), 0, HataData(i).RefCharge)
  
  If (Xer = False) Then
   Call MsgBox("Don't Read ModelDataBase!!", vbCritical, "Message Box - ReadModelBaseDB")
  End If
EXXD:
 
 ReadModelBaseDB = Xer
 
 On Error GoTo 0
 
 '071215
 'Form_TM.Timer_PLC.Enabled = True
 
 Exit Function

Ers_ReadModelBaseDB:
 Xer = False
 Resume Next

End Function

Public Function LoadEX4Cmd(FileName As String) As Boolean

'*************************************************
'function illustration：E2/E3 command file read for EX4 checker
'type　　             ：function
'parameter            ：FileName
'return　             ：true:normality,false:abnormality
'*************************************************

Dim i As Integer
Dim j As Integer
Dim Xer As Boolean
Dim str1 As String

    Xer = True

    On Error GoTo Ers_LoadEX4Cmd

    If Trim(FileName) = "" Then
        GoTo EXXD
    End If
    
    Open PathDb_SetData + "\" + FileName For Input As #1

    Input #1, E2Mem.Len
    For i = 0 To 41
        Input #1, E2Mem.CalcData(i)
        Input #1, E2Mem.DataName(i)
    Next i
    
    For i = 0 To 255
        Input #1, E3Mem(i).DemandCode
        Input #1, E3Mem(i).Len
        For j = 0 To 41
            Input #1, E3Mem(i).CalcData(j)
            Input #1, E3Mem(i).DataName(j)
        Next j
    Next i

EXXD:
    Close #1
    On Error GoTo 0
    LoadEX4Cmd = Xer
    Exit Function

Ers_LoadEX4Cmd:
    Call MsgBox("Don't Load EX4's Command!!", vbCritical, "Message Box - LoadEX4Cmd")
    Xer = False

End Function

Public Function LoadWriteDownLoadFile(FileName As String) As Boolean

'*************************************************
'function illustration：directdownload file read(write file)
'type　　             ：function
'parameter            ：FileName
'return　             ：true:normality,false:abnormality
'*************************************************

Dim i As Integer
Dim j As Integer
Dim Ret As Boolean
Dim str1 As String
Dim str2 As String
Dim strbuf(1004) As String       '999+5個分
Dim k As Integer
Dim l As Integer
Dim str3 As String
Dim str4 As String

    Ret = True
    
    i = 0

    On Error GoTo Ers_LoadWriteDownLoadFile

    If Trim(FileName) = "" Then
        Ret = True
        GoTo EXXD
    End If
    
    Open Path_Download + "\" + FileName For Input As #2
    
    Do While Not EOF(2)
        Line Input #2, strbuf(i)
        
        If Trim(strbuf(i)) <> "" Then
            i = i + 1
        End If
    Loop

    Close #2

    Select Case DownloadLevel
    Case 1  'おかしい場合は上のファイルリードで引っかかるのでここでは処理無し
    Case 2  'ファイル名と図番のチェック（但し累進は比較しない）
        str1 = Left$(FileName, InStr(FileName, ".") - 1)
        
        str3 = Right(str1, 1)
        
        Select Case str3
        Case "A" To "Z", "a" To "z"
            str1 = Left(str1, Len(str1) - 1)
        End Select
        
        str2 = Mid$(strbuf(2), 8)
    
        str4 = Right(str2, 1)
        
        Select Case str4
        Case "A" To "Z", "a" To "z"
            str2 = Left(str2, Len(str2) - 1)
        End Select
        
        If str1 <> str2 Then
            MsgBox "Read File Error!!", vbCritical, "LoadWriteDownLoadFile"
            Ret = False
            GoTo EXXD
        End If
    Case 3  'ファイル名と図番のチェック
        str1 = Left$(FileName, InStr(FileName, ".") - 1)
    
        str2 = Mid$(strbuf(2), 8)
    
        If str1 <> str2 Then
            MsgBox "Read File Error!!", vbCritical, "LoadWriteDownLoadFile"
            Ret = False
            GoTo EXXD
        End If
    Case Else   'レベル３と同様の処理
        str1 = Left$(FileName, InStr(FileName, ".") - 1)
    
        str2 = Mid$(strbuf(2), 8)
    
        If str1 <> str2 Then
            MsgBox "Read File Error!!", vbCritical, "LoadWriteDownLoadFile"
            Ret = False
            GoTo EXXD
        End If
    End Select
    
    For j = 0 To i - 6
        WrtDownLoad(j) = strbuf(j + 5)
        
        'WrtDownLoad(j) = Mid$(WrtDownLoad(j), 22)
        WrtDownLoad(j) = Left$(WrtDownLoad(j), (Len(WrtDownLoad(j)) - 3))   '-3はFCC
        
        k = Len(WrtDownLoad(j)) \ 3
        
        If k <> 0 Then
        
            str1 = WrtDownLoad(j)
            WrtDownLoad(j) = ""
            
            For l = 0 To k
                WrtDownLoad(j) = WrtDownLoad(j) + Mid$(str1, (l * 3) + 1, 2)
            Next l
        
        End If
        
    Next j
    
EXXD:
    On Error GoTo 0
    LoadWriteDownLoadFile = Ret
    Exit Function

Ers_LoadWriteDownLoadFile:
    Call MsgBox("Don't Load WriteDownLoadFile!!", vbCritical, "Message Box - LoadWriteDownLoadFile")
    Ret = False

End Function

Public Function LoadCompareDownLoadFile(FileName As String) As Boolean

'*************************************************
'function illustration：directdownload file read(compare file)
'type　　             ：function
'parameter            ：FileName
'return　             ：true:normality,false:abnormality
'*************************************************

Dim i As Integer
Dim j As Integer
Dim Ret As Boolean
Dim str1 As String
Dim str2 As String
Dim strbuf(1004) As String       '999+5個分
Dim k As Integer
Dim l As Integer
Dim str3 As String
Dim str4 As String
    
    Ret = True
    
    i = 0

    On Error GoTo Ers_LoadCompareDownLoadFile

    If Trim(FileName) = "" Then
        Ret = True
        GoTo EXXD
    End If
    
    Open Path_Download + "\" + FileName For Input As #2
    
    Do While Not EOF(2)
        Line Input #2, strbuf(i)
        
        If Trim(strbuf(i)) <> "" Then
            i = i + 1
        End If
    Loop

    Close #2

    Select Case DownloadLevel
    Case 1  'おかしい場合は上のファイルリードで引っかかるのでここでは処理無し
    Case 2  'ファイル名と図番のチェック（但し累進は比較しない）
        str1 = Left$(FileName, InStr(FileName, ".") - 1)
        
        str1 = Mid(str1, 2)
        
        str3 = Right(str1, 1)
        
        Select Case str3
        Case "A" To "Z", "a" To "z"
            str1 = Left(str1, Len(str1) - 1)
        End Select
        
        str2 = Mid$(strbuf(2), 8)
    
        str4 = Right(str2, 1)
        
        Select Case str4
        Case "A" To "Z", "a" To "z"
            str2 = Left(str2, Len(str2) - 1)
        End Select
        
        If str1 <> str2 Then
            MsgBox "Read File Error!!", vbCritical, "LoadCompareDownLoadFile"
            Ret = False
            GoTo EXXD
        End If
    Case 3  'ファイル名と図番のチェック
        str1 = Left$(FileName, InStr(FileName, ".") - 1)
    
        str2 = Mid$(strbuf(2), 8)
    
        If str1 <> str2 Then
            MsgBox "Read File Error!!", vbCritical, "LoadCompareDownLoadFile"
            Ret = False
            GoTo EXXD
        End If
    Case Else   'レベル３と同様の処理
        str1 = Left$(FileName, InStr(FileName, ".") - 1)
    
        str2 = Mid$(strbuf(2), 8)
    
        If str1 <> str2 Then
            MsgBox "Read File Error!!", vbCritical, "LoadCompareDownLoadFile"
            Ret = False
            GoTo EXXD
        End If
    End Select
    
    For j = 0 To i - 6
        CmpDownLoad(j) = strbuf(j + 5)
        
        'CmpDownLoad(j) = Mid$(CmpDownLoad(j), 22)
        CmpDownLoad(j) = Left$(CmpDownLoad(j), (Len(CmpDownLoad(j)) - 3))   '-3はFCC
        
        k = Len(CmpDownLoad(j)) \ 3
        
        If k <> 0 Then
        
            str1 = CmpDownLoad(j)
            CmpDownLoad(j) = ""
            
            For l = 0 To k
                CmpDownLoad(j) = CmpDownLoad(j) + Mid$(str1, (l * 3) + 1, 2)
            Next l
        
        End If
    
    Next j

EXXD:
    On Error GoTo 0
    LoadCompareDownLoadFile = Ret
    Exit Function

Ers_LoadCompareDownLoadFile:
    Call MsgBox("Don't Load CompareDownLoadFile!!", vbCritical, "Message Box - LoadCompareDownLoadFile")
    Ret = False

End Function

Public Sub SMPLOG_Save()

'*************************************************
'function illustration：sampling log file save
'type　　             ：subroutine
'parameter            ：nothing
'return　             ：nothing
'*************************************************

Dim i As Integer
Dim j As Integer
Dim FileName As String
Dim str1 As String
Dim str2 As String
    
    On Error GoTo Ers_SMPLOG_Save

'20070710 日付時刻形式処理改善
'    Select Case Language
'    Case 0
'        'If Len(ModelSaveDB.EndDate) > 8 Then
'        '    str1 = Right(ModelSaveDB.EndDate, 2) + Mid(ModelSaveDB.EndDate, 4, 2) + Mid(ModelSaveDB.EndDate, 3, 2)
'        'Else
'        '    str1 = Right(ModelSaveDB.EndDate, 2) + Mid(ModelSaveDB.EndDate, 4, 2) + Left(ModelSaveDB.EndDate, 2)
'        'End If
'        str1 = Left(ModelSaveDB.EndDate, 2) + Mid(ModelSaveDB.EndDate, 4, 2) + Right(ModelSaveDB.EndDate, 4)
'    Case Else
'        If Len(ModelSaveDB.EndDate) > 8 Then
'            str1 = Left(ModelSaveDB.EndDate, 2) + Mid(ModelSaveDB.EndDate, 4, 2) + Mid(ModelSaveDB.EndDate, 9, 2)
'        Else
'            str1 = Left(ModelSaveDB.EndDate, 2) + Mid(ModelSaveDB.EndDate, 4, 2) + Right(ModelSaveDB.EndDate, 2)
'        End If
'    End Select
'
'    str2 = Left(ModelSaveDB.EndTime, 2) + Mid(ModelSaveDB.EndTime, 4, 2) + Right(ModelSaveDB.EndTime, 2)
    Select Case Language
    Case 0
        str1 = Format(EndDateTime, "yyyyMMdd")
        str2 = Format(EndDateTime, "HHmmss")
    Case Else
        str1 = Format(EndDateTime, "ddMMyyyy")
        str2 = Format(EndDateTime, "HHmmss")
    End Select
       
    FileName = ModelSaveDB.Name + "_" + ModelSaveDB.RunNo + "_" + str1 + "_" + str2 + ".CSV"
    
    Open PathDb_SMPLog + "\" + FileName For Output As #1
    
    For i = 1 To SMPLOG_COUNTER
        Write #1, SMPLOG_STEP(i),
        Write #1, SMPLOG_MODE(i),
        
        For j = 1 To 32
            Write #1, SMPLOG_AD(j, i),
        Next j

        Write #1, SMPLOG_RCV(i),
        
        For j = 1 To 199
            Write #1, SMPLOG_VAR(j, i),
        Next j
        
        Write #1, SMPLOG_VAR(200, i)
    
    Next i

    Close #1
EXXD:
    On Error GoTo 0
    
    Exit Sub

Ers_SMPLOG_Save:
    Call MsgBox("Don't Save SMPLOGFiles!!", vbCritical, "Message Box - SMPLOG_Save")

End Sub

Public Function LoadCCmd(FileName As String) As Boolean

'*************************************************
'function illustration：C0~C6 command file read for EX4 checker
'type　　             ：function
'parameter            ：FileName
'return　             ：true:normality,false:abnormality
'*************************************************

Dim i As Integer
Dim j As Integer
Dim Xer As Boolean
Dim str1 As String

    Xer = True

    On Error GoTo Ers_LoadCCmd

    If Trim(FileName) = "" Then
        GoTo EXXD
    End If
    
    Open PathDb_SetData + "\" + FileName For Input As #1

    Input #1, C0Mem.Len
    For i = 0 To 41
        Input #1, C0Mem.CalcData(i)
        Input #1, C0Mem.DataName(i)
    Next i
    
    Input #1, C1Mem.Len
    For i = 0 To 41
        Input #1, C1Mem.CalcData(i)
        Input #1, C1Mem.DataName(i)
    Next i

    '20070821 C2~C6 コマンド追加
    Input #1, C2Mem.Len
    For i = 0 To 41
        Input #1, C2Mem.CalcData(i)
        Input #1, C2Mem.DataName(i)
    Next i

    Input #1, C3Mem.Len
    For i = 0 To 41
        Input #1, C3Mem.CalcData(i)
        Input #1, C3Mem.DataName(i)
    Next i

    Input #1, C4Mem.Len
    For i = 0 To 41
        Input #1, C4Mem.CalcData(i)
        Input #1, C4Mem.DataName(i)
    Next i

    Input #1, C5Mem.Len
    For i = 0 To 41
        Input #1, C5Mem.CalcData(i)
        Input #1, C5Mem.DataName(i)
    Next i

    Input #1, C6Mem.Len
    For i = 0 To 41
        Input #1, C6Mem.CalcData(i)
        Input #1, C6Mem.DataName(i)
    Next i

EXXD:
    Close #1
    On Error GoTo 0
    LoadCCmd = Xer
    Exit Function

Ers_LoadCCmd:
    Call MsgBox("Don't Load C0,C1 Command!!", vbCritical, "Message Box - LoadCCmd")
    Xer = False

End Function

Public Function LoadDownLoadLevel() As Boolean

'*************************************************
'function illustration：directdownload level setting file read
'type　　             ：function
'parameter            ：nothing
'return　             ：true:normality,false:abnormality
'*************************************************

Dim Xer As Boolean
Dim FileName As String

    Xer = True

    On Error GoTo Ers_LoadDownLoadLevel

    FileName = "Downloadlevel.CSV"
    
    Open PathDb_SetData + "\" + FileName For Input As #1

    Input #1, DownloadLevel

EXXD:
    Close #1
    On Error GoTo 0
    LoadDownLoadLevel = Xer
    Exit Function

Ers_LoadDownLoadLevel:
    Xer = False

End Function

Public Function DirectDownload_Save() As Boolean

'*************************************************
'function illustration：directdownload file data of at reading
'type　　             ：function
'parameter            ：nothing
'return　             ：true:normality,false:abnormality
'*************************************************

Dim Xer As Boolean
Dim FileName As String
Dim i As Integer
Dim j As Integer
Dim str1 As String
Dim str2 As String

    Xer = True

    On Error GoTo Ers_DirectDownload_Save

    FileName = "DownloadData.CSV"
    
    Open Path_Download + "\" + FileName For Output As #2

    Write #2, ModelBaseDB.Number
    Write #2, ModelBaseDB.Name
    
    For i = 900 To RT_Step_Max
    
        With Sqdata(i)
        
            If .SND_D_Len <> "00" Then
                str1 = .SND_MD + .SND_D_Len + .Snd_D
            Else
                str1 = .SND_MD
            End If
            
            If .CmpRcv_Len <> "00" Then
                str2 = .CmpRcv_MD + .CmpRcv_Len + .CmpRcv_D
            Else
                str2 = .CmpRcv_MD
            End If
            
            If Trim(.SND_MD) <> "" Then
                'Write #2, .Snd_D
                'Write #2, .CmpRcv_D
                Write #2, str1
                Write #2, str2
            
                For j = 1 To 5
                    Write #2, .CMP_JP(j, 1),
                Next j
                
                Write #2, .CMP_JP(6, 1)
            
            Else
                Exit For
            End If
        
        End With
    Next i

EXXD:
    Close #2
    On Error GoTo 0
    DirectDownload_Save = Xer
    Exit Function

Ers_DirectDownload_Save:
    Xer = False

End Function

Public Function SmpLogSave_Load() As Boolean

'*************************************************
'function illustration：sampling log save enable/disable flag read
'type　　             ：function
'parameter            ：nothing
'return　             ：true:normality,false:abnormality
'*************************************************

Dim Xer As Boolean
    
    Xer = True

    On Error GoTo Ers_SmpLogSave_Load
    
    Open PathDb_SetData + "\" + "SmpLogSave.csv" For Input As #1
    
    Input #1, SmpLogSaveF

EXXD:
    Close #1
    On Error GoTo 0
    SmpLogSave_Load = Xer
    Exit Function

Ers_SmpLogSave_Load:
    Xer = False

End Function
