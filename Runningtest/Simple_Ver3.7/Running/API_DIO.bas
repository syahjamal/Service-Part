Attribute VB_Name = "API_DIO"
'DIO function(Now no use)
Type DINP
     InpPortNo  As Long
     PortNum    As Integer
     Buf        As Long
End Type

Type DINPB
     InpPortNo  As Long
     PortNum    As Integer
     DataNum    As Integer
     Buf        As Long
     Tim        As Integer
End Type

Type DBINP
     InpBitNo   As Long
     BitNum     As Integer
     Buf        As Long
End Type

Type DBINPB
     InpBitNo   As Long
     BitNum     As Integer
     DataNum    As Integer
     Buf        As Long
     Tim        As Integer
End Type

Type DOUT
     OutPortNo  As Long
     PortNum    As Integer
     Buf        As Long
End Type

Type DOUTB
     OutPortNo  As Long
     PortNum    As Integer
     DataNum    As Integer
     Buf        As Long
     Tim        As Integer
End Type

Type DBOUT
     OutBitNo   As Long
     BitNum     As Integer
     Buf        As Long
End Type

Type DBOUTB
     OutBitNo   As Long
     BitNum     As Integer
     DataNum    As Integer
     Buf        As Long
     Tim        As Integer
End Type

Type DIBCD
     InpPortNo  As Integer
     Figure     As Long
     Value      As Long
End Type

Type DOBCD
     OutPortNo  As Integer
     Figure     As Long
     Value      As Long
End Type

Type DPTNSET
     InpPortNo  As Long
     PortNum    As Integer
     StsBuf     As Long
     StsBufNum  As Long
     Tim        As Integer
End Type

Type DTRGSET
     InpBitNo   As Long
     BitNum     As Integer
     Buf        As Long
     TrgBitNo   As Long
     TrgBitNum  As Integer
     TrgKind    As Long
     Tim        As Integer
End Type


'********************************
'  API-DIO(98/PC)NT, W95 FUNCTION
'********************************
Declare Function DioOpen Lib "ApiDio.DLL" (hDrv As Long, ByVal DrvNo As Integer, ByVal GrpNo As Integer) As Long
Declare Function DioOpenEx Lib "ApiDio.DLL" (ByVal DeviceName As String, hDrv As Long) As Long
Declare Function DioClose Lib "ApiDio.DLL" (ByVal hDrv As Long) As Long
Declare Function DioWait Lib "ApiDio.DLL" (ByVal hDrv As Long, ByVal WaitTim As Integer) As Long
Declare Function DioWaitEx Lib "ApiDio.DLL" (ByVal hDrv As Long, ByVal WaitTim As Long) As Long
Declare Function DioSFilter Lib "ApiDio.DLL" (ByVal hDrv As Long, ByVal TimCode As Integer, ByVal InpBitNo As Integer) As Long
Declare Function DioNegative Lib "ApiDio.DLL" (ByVal hDrv As Long, ByVal Flag As Integer) As Long
Declare Function Dio8255Mode Lib "ApiDio.DLL" (ByVal hDrv As Long, ByVal CNx As Integer, ByVal CtrlWord As Integer) As Long
Declare Function DioInp Lib "ApiDio.DLL" (ByVal hDrv As Long, LpDInp As Any) As Long
Declare Function DioInpBack Lib "ApiDio.DLL" (ByVal hDrv As Long, LpDInpB As Any, ByVal hOK As Long, ByVal DMegOK As Integer, ByVal hExcp As Long, ByVal DMegExcp As Integer) As Long
Declare Function DioBitInp Lib "ApiDio.DLL" (ByVal hDrv As Long, LpDBInp As Any) As Long
Declare Function DioBitInpBack Lib "ApiDio.DLL" (ByVal hDrv As Long, LpDBInpB As Any, ByVal hOK As Long, ByVal DMegOK As Integer, ByVal hExcp As Long, ByVal DMegExcp As Integer) As Long
Declare Function DioOut Lib "ApiDio.DLL" (ByVal hDrv As Long, LpDOut As Any) As Long
Declare Function DioOutBack Lib "ApiDio.DLL" (ByVal hDrv As Long, LpDOutB As Any, ByVal hOK As Long, ByVal DMegOK As Integer, ByVal hExcp As Long, ByVal DMegExcp As Integer) As Long
Declare Function DioBitOut Lib "ApiDio.DLL" (ByVal hDrv As Long, LpDBOut As Any) As Long
Declare Function DioBitOutBack Lib "ApiDio.DLL" (ByVal hDrv As Long, LpDBOutB As Any, ByVal hOK As Long, ByVal DMegOK As Integer, ByVal hExcp As Long, ByVal DMegExcp As Integer) As Long
Declare Function DioEchoBack Lib "ApiDio.DLL" (ByVal hDrv As Long, LpDInp As Any) As Long
Declare Function DioBitEchoBack Lib "ApiDio.DLL" (ByVal hDrv As Long, LpDBInp As Any) As Long
Declare Function DioPtnSet Lib "ApiDio.DLL" (ByVal hDrv As Long, LpDPtnSet As Any) As Long
Declare Function DioPtnStart Lib "ApiDio.DLL" (ByVal hDrv As Long, ByVal hOK As Long, ByVal DMegOK As Integer) As Long
Declare Function DioPtnSts Lib "ApiDio.DLL" (ByVal hDrv As Long, PtnSts As Long) As Long
Declare Function DioTrgSet Lib "ApiDio.DLL" (ByVal hDrv As Long, LpDTrgSet As Any) As Long
Declare Function DioTrgStart Lib "ApiDio.DLL" (ByVal hDrv As Long, ByVal hOK As Long, ByVal DMegOK As Integer) As Long
Declare Function DioTrgSts Lib "ApiDio.DLL" (ByVal hDrv As Long, TrgSts As Long) As Long
Declare Function DioInpBCD Lib "ApiDio.DLL" (ByVal hDrv As Long, LpDIBcd As Any) As Long
Declare Function DioOutBCD Lib "ApiDio.DLL" (ByVal hDrv As Long, LpDOBcd As Any) As Long
Declare Function DioNInpBCD Lib "ApiDio.DLL" (ByVal hDrv As Long, LpDIBcd As Any) As Long
Declare Function DioNOutBCD Lib "ApiDio.DLL" (ByVal hDrv As Long, LpDOBcd As Any) As Long
Declare Function DioEvent Lib "ApiDio.DLL" (ByVal hDrv As Long, ByVal SigLog As Integer, ByVal SigCh As Integer, ByVal hWnd As Long, ByVal DMsgNo As Integer) As Long
Declare Function DioIntSence Lib "ApiDio.DLL" (ByVal hDrv As Long, IntSence As Integer) As Long
Declare Function DioIntEnable Lib "ApiDio.DLL" (ByVal hDrv As Long, ByVal IntMask As Integer) As Long
Declare Function DioSts Lib "ApiDio.DLL" (ByVal hDrv As Long, Sts As Integer, Cnt As Integer) As Long
Declare Function DioStop Lib "ApiDio.DLL" (ByVal hDrv As Long) As Long
Declare Function DioInpByte Lib "ApiDio.DLL" (ByVal hDrv As Long, ByVal InpPortNo As Integer, lpBuf As Byte) As Long
Declare Function DioOutByte Lib "ApiDio.DLL" (ByVal hDrv As Long, ByVal OutPortNo As Integer, ByVal Buf As Byte) As Long
Declare Function DioEchoBackByte Lib "ApiDio.DLL" (ByVal hDrv As Long, ByVal OutPortNo As Integer, lpBuf As Byte) As Long
Declare Function DioInpBit Lib "ApiDio.DLL" (ByVal hDrv As Long, ByVal InpBitNo As Integer, lpBuf As Byte) As Long
Declare Function DioOutBit Lib "ApiDio.DLL" (ByVal hDrv As Long, ByVal OutBitNo As Integer, ByVal Buf As Byte) As Long
Declare Function DioEchoBackBit Lib "ApiDio.DLL" (ByVal hDrv As Long, ByVal OutBitNo As Integer, lpBuf As Byte) As Long
Declare Function DioEventEx Lib "ApiDio.DLL" (ByVal hDrv As Long, ByVal SigLog As Integer, ByVal SigCh As Integer, ByVal hWnd As Long, ByVal DMsgNo As Integer) As Long
Declare Function DioIntEnableEx Lib "ApiDio.DLL" (ByVal hDrv As Long, ByVal SigCh As Integer, ByVal IntMask As Integer) As Long
Declare Function DioGet8255Mode Lib "ApiDio.DLL" (ByVal hDrv As Long, ByVal CNx As Integer, CtrlWord As Integer) As Long
Declare Sub DioUseMutex Lib "ApiDio.DLL" (ByVal bSw As Integer)
Declare Function DioSetIoDirection Lib "ApiDio.DLL" (ByVal hDrv As Long, ByVal BoardNo As Integer, ByVal dwDir As Long) As Long
Declare Function DioGetIoDirection Lib "ApiDio.DLL" (ByVal hDrv As Long, ByVal BoardNo As Integer, dwDir As Long) As Long
'*****************************
'  API-TOOL COMMAIN FUNCTION
'*****************************
Declare Function LpByte Lib "VBAdd32.dll" (param As Byte) As Long
Declare Function LpWord Lib "VBAdd32.dll" (param As Integer) As Long
Declare Function LpDWord Lib "VBAdd32.dll" (param As Long) As Long
Declare Function LpStr Lib "VBAdd32.dll" (ByVal param As String) As Long




