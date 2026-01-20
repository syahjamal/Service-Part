VERSION 5.00
Object = "{648A5603-2C6E-101B-82B6-000000000014}#1.1#0"; "MSCOMM32.OCX"
Object = "{6FBA474E-43AC-11CE-9A0E-00AA0062BB4C}#1.0#0"; "SYSINFO.OCX"
Begin VB.Form RunningTestForm 
   Caption         =   "RunningTestForm  Ver3.7-071227"
   ClientHeight    =   4635
   ClientLeft      =   165
   ClientTop       =   450
   ClientWidth     =   11400
   LinkTopic       =   "Form1"
   ScaleHeight     =   4635
   ScaleWidth      =   11400
   StartUpPosition =   3  'Windows の既定値
   Begin SysInfoLib.SysInfo SysInfo1 
      Left            =   6120
      Top             =   3960
      _ExtentX        =   1005
      _ExtentY        =   1005
      _Version        =   393216
   End
   Begin VB.TextBox Text_KeyInp 
      BackColor       =   &H00FFFFFF&
      CausesValidation=   0   'False
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   435
      Left            =   4920
      TabIndex        =   60
      Top             =   3960
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.PictureBox Status_Display 
      ClipControls    =   0   'False
      FillColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Lucida Sans Unicode"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3855
      IMEMode         =   2  'ｵﾌ
      Left            =   120
      Negotiate       =   -1  'True
      ScaleHeight     =   3795
      ScaleWidth      =   10995
      TabIndex        =   0
      Top             =   120
      Width           =   11055
      Begin VB.PictureBox Picture_Sys 
         Appearance      =   0  'ﾌﾗｯﾄ
         BackColor       =   &H00000000&
         BorderStyle     =   0  'なし
         ForeColor       =   &H80000008&
         Height          =   495
         Left            =   480
         ScaleHeight     =   495
         ScaleWidth      =   2535
         TabIndex        =   1
         Top             =   2880
         Width           =   2535
      End
      Begin VB.Timer Main_Timer 
         Interval        =   400
         Left            =   120
         Top             =   120
      End
      Begin VB.Timer Redraw_Timer 
         Interval        =   800
         Left            =   120
         Top             =   480
      End
      Begin VB.Timer Timer_DispTime 
         Interval        =   1000
         Left            =   120
         Top             =   840
      End
      Begin VB.Label Label_VALUE 
         Height          =   255
         Index           =   25
         Left            =   4080
         TabIndex        =   76
         Top             =   240
         Width           =   1455
      End
      Begin VB.Label Label_VALUE 
         Height          =   495
         Index           =   31
         Left            =   9960
         TabIndex        =   75
         Top             =   1800
         Width           =   615
      End
      Begin VB.Label Label_VALUE 
         Height          =   255
         Index           =   30
         Left            =   8280
         TabIndex        =   74
         Top             =   3000
         Width           =   855
      End
      Begin VB.Label Label_VALUE 
         Height          =   495
         Index           =   29
         Left            =   7320
         TabIndex        =   73
         Top             =   2760
         Width           =   615
      End
      Begin VB.Label Label_VALUE 
         Height          =   375
         Index           =   28
         Left            =   6240
         TabIndex        =   72
         Top             =   2880
         Width           =   615
      End
      Begin VB.Label Label_VALUE 
         Height          =   255
         Index           =   27
         Left            =   3480
         TabIndex        =   71
         Top             =   3000
         Width           =   1455
      End
      Begin VB.Label Label_VALUE 
         Height          =   495
         Index           =   26
         Left            =   120
         TabIndex        =   70
         Top             =   1440
         Width           =   975
      End
      Begin VB.Label Label_VALUE 
         Height          =   375
         Index           =   24
         Left            =   1320
         TabIndex        =   69
         Top             =   240
         Width           =   1935
      End
      Begin VB.Label Label_VALUE 
         Height          =   615
         Index           =   23
         Left            =   9600
         TabIndex        =   68
         Top             =   360
         Width           =   1215
      End
      Begin VB.Label Label_VALUE 
         Height          =   375
         Index           =   22
         Left            =   9480
         TabIndex        =   67
         Top             =   2760
         Width           =   1095
      End
      Begin VB.Label Label_VALUE 
         Height          =   495
         Index           =   21
         Left            =   7080
         TabIndex        =   66
         Top             =   2520
         Width           =   1575
      End
      Begin VB.Label Label_VALUE 
         Height          =   375
         Index           =   20
         Left            =   8880
         TabIndex        =   65
         Top             =   480
         Width           =   1815
      End
      Begin VB.Label Label_VALUE 
         Height          =   495
         Index           =   19
         Left            =   7920
         TabIndex        =   64
         Top             =   1920
         Width           =   2175
      End
      Begin VB.Label Label_VALUE 
         Height          =   495
         Index           =   18
         Left            =   8040
         TabIndex        =   63
         Top             =   600
         Width           =   1935
      End
      Begin VB.Label Label_VALUE 
         Height          =   375
         Index           =   17
         Left            =   6240
         TabIndex        =   62
         Top             =   1800
         Width           =   1575
      End
      Begin VB.Label Label_VALUE 
         Height          =   495
         Index           =   16
         Left            =   5040
         TabIndex        =   61
         Top             =   720
         Width           =   2175
      End
      Begin VB.Label Lbl_Mode 
         Appearance      =   0  'ﾌﾗｯﾄ
         BackColor       =   &H80000006&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0000FF00&
         Height          =   495
         Left            =   480
         TabIndex        =   4
         Top             =   2280
         Width           =   2535
      End
      Begin VB.Label Lbl_Err 
         Appearance      =   0  'ﾌﾗｯﾄ
         BackColor       =   &H80000006&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   495
         Left            =   3240
         TabIndex        =   3
         Top             =   2280
         Width           =   2535
      End
      Begin VB.Label LblSetData 
         AutoSize        =   -1  'True
         BackColor       =   &H00000000&
         BeginProperty Font 
            Name            =   "Lucida Sans Unicode"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   4440
         TabIndex        =   2
         Top             =   3360
         Width           =   6225
      End
      Begin VB.Label Label_SND 
         BackStyle       =   0  '透明
         BeginProperty Font 
            Name            =   "Lucida Sans Unicode"
            Size            =   13.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   255
         Left            =   3840
         TabIndex        =   58
         Top             =   2880
         Width           =   2175
      End
      Begin VB.Label Label_Compressure 
         AutoSize        =   -1  'True
         BackStyle       =   0  '透明
         BeginProperty Font 
            Name            =   "Lucida Sans Unicode"
            Size            =   13.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   270
         Left            =   120
         TabIndex        =   56
         Top             =   2640
         Visible         =   0   'False
         Width           =   90
      End
      Begin VB.Label Label_VALUE 
         BackStyle       =   0  '透明
         BeginProperty Font 
            Name            =   "Lucida Sans Unicode"
            Size            =   13.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   0
         Left            =   0
         TabIndex        =   55
         Top             =   1560
         Width           =   975
      End
      Begin VB.Label Label_VALUE 
         BeginProperty Font 
            Name            =   "Lucida Sans Unicode"
            Size            =   13.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   1
         Left            =   0
         TabIndex        =   54
         Top             =   1800
         Width           =   975
      End
      Begin VB.Label Label_VALUE 
         BackStyle       =   0  '透明
         BeginProperty Font 
            Name            =   "Lucida Sans Unicode"
            Size            =   13.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   2
         Left            =   0
         TabIndex        =   53
         Top             =   2520
         Width           =   2000
      End
      Begin VB.Label Label_VALUE 
         BackStyle       =   0  '透明
         BeginProperty Font 
            Name            =   "Lucida Sans Unicode"
            Size            =   13.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   4
         Left            =   5400
         TabIndex        =   51
         Top             =   720
         Width           =   1575
      End
      Begin VB.Label Label_VALUE 
         BackStyle       =   0  '透明
         BeginProperty Font 
            Name            =   "Lucida Sans Unicode"
            Size            =   13.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   6
         Left            =   5280
         TabIndex        =   49
         Top             =   1200
         Width           =   1815
      End
      Begin VB.Label Label_VALUE 
         BackStyle       =   0  '透明
         BeginProperty Font 
            Name            =   "Lucida Sans Unicode"
            Size            =   13.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   7
         Left            =   5160
         TabIndex        =   48
         Top             =   2520
         Width           =   1815
      End
      Begin VB.Label Label_TestStatus 
         BackStyle       =   0  '透明
         BeginProperty Font 
            Name            =   "Lucida Sans Unicode"
            Size            =   14.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   3840
         TabIndex        =   47
         Top             =   3240
         Width           =   3015
      End
      Begin VB.Label Label_VALUE 
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   14.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   8
         Left            =   2400
         TabIndex        =   45
         Top             =   240
         Width           =   1935
      End
      Begin VB.Label Label_VALUE 
         BackStyle       =   0  '透明
         Height          =   375
         Index           =   12
         Left            =   3840
         TabIndex        =   43
         Top             =   2400
         Width           =   975
      End
      Begin VB.Label Label_VALUE 
         Height          =   375
         Index           =   14
         Left            =   1080
         TabIndex        =   42
         Top             =   1800
         Width           =   975
      End
      Begin VB.Label Label_LimitUp 
         Height          =   375
         Index           =   1
         Left            =   0
         TabIndex        =   40
         Top             =   0
         Width           =   1335
      End
      Begin VB.Label Label_LimitUp 
         Height          =   375
         Index           =   2
         Left            =   0
         TabIndex        =   39
         Top             =   0
         Width           =   1335
      End
      Begin VB.Label Label_LimitUp 
         Height          =   375
         Index           =   3
         Left            =   0
         TabIndex        =   38
         Top             =   0
         Width           =   1335
      End
      Begin VB.Label Label_LimitUp 
         Height          =   375
         Index           =   4
         Left            =   0
         TabIndex        =   37
         Top             =   0
         Width           =   1335
      End
      Begin VB.Label Label_LimitUp 
         Height          =   375
         Index           =   5
         Left            =   0
         TabIndex        =   36
         Top             =   0
         Width           =   1335
      End
      Begin VB.Label Label_LimitUp 
         Height          =   375
         Index           =   6
         Left            =   0
         TabIndex        =   35
         Top             =   0
         Width           =   1335
      End
      Begin VB.Label Label_LimitUp 
         Height          =   375
         Index           =   7
         Left            =   0
         TabIndex        =   34
         Top             =   0
         Width           =   1335
      End
      Begin VB.Label Label_LimitUp 
         Height          =   375
         Index           =   8
         Left            =   0
         TabIndex        =   33
         Top             =   0
         Width           =   1335
      End
      Begin VB.Label Label_LimitUp 
         Height          =   375
         Index           =   11
         Left            =   0
         TabIndex        =   32
         Top             =   0
         Width           =   1335
      End
      Begin VB.Label Label_LimitUp 
         Height          =   375
         Index           =   12
         Left            =   0
         TabIndex        =   31
         Top             =   0
         Width           =   1335
      End
      Begin VB.Label Label_LimitUp 
         Height          =   375
         Index           =   13
         Left            =   0
         TabIndex        =   30
         Top             =   0
         Width           =   1335
      End
      Begin VB.Label Label_LimitUp 
         Height          =   375
         Index           =   14
         Left            =   0
         TabIndex        =   29
         Top             =   0
         Width           =   1335
      End
      Begin VB.Label Label_LimitUp 
         Height          =   375
         Index           =   15
         Left            =   0
         TabIndex        =   28
         Top             =   0
         Width           =   1335
      End
      Begin VB.Label Label_LimitLow 
         Height          =   375
         Index           =   1
         Left            =   0
         TabIndex        =   26
         Top             =   0
         Width           =   1215
      End
      Begin VB.Label Label_LimitLow 
         Height          =   375
         Index           =   2
         Left            =   0
         TabIndex        =   25
         Top             =   0
         Width           =   1215
      End
      Begin VB.Label Label_LimitLow 
         Height          =   375
         Index           =   3
         Left            =   0
         TabIndex        =   24
         Top             =   0
         Width           =   1215
      End
      Begin VB.Label Label_LimitLow 
         Height          =   375
         Index           =   4
         Left            =   0
         TabIndex        =   23
         Top             =   0
         Width           =   1215
      End
      Begin VB.Label Label_LimitLow 
         Height          =   375
         Index           =   5
         Left            =   0
         TabIndex        =   22
         Top             =   0
         Width           =   1215
      End
      Begin VB.Label Label_LimitLow 
         Height          =   375
         Index           =   6
         Left            =   0
         TabIndex        =   21
         Top             =   0
         Width           =   1215
      End
      Begin VB.Label Label_LimitLow 
         Height          =   375
         Index           =   7
         Left            =   0
         TabIndex        =   20
         Top             =   0
         Width           =   1215
      End
      Begin VB.Label Label_LimitLow 
         Height          =   375
         Index           =   8
         Left            =   0
         TabIndex        =   19
         Top             =   0
         Width           =   1215
      End
      Begin VB.Label Label_LimitLow 
         Height          =   375
         Index           =   9
         Left            =   0
         TabIndex        =   18
         Top             =   0
         Width           =   1215
      End
      Begin VB.Label Label_LimitLow 
         Height          =   375
         Index           =   10
         Left            =   0
         TabIndex        =   17
         Top             =   0
         Width           =   1215
      End
      Begin VB.Label Label_LimitLow 
         Height          =   375
         Index           =   11
         Left            =   0
         TabIndex        =   16
         Top             =   0
         Width           =   1215
      End
      Begin VB.Label Label_LimitLow 
         Height          =   375
         Index           =   12
         Left            =   0
         TabIndex        =   15
         Top             =   0
         Width           =   1215
      End
      Begin VB.Label Label_LimitLow 
         Height          =   375
         Index           =   13
         Left            =   0
         TabIndex        =   14
         Top             =   0
         Width           =   1215
      End
      Begin VB.Label Label_LimitUp 
         Height          =   375
         Index           =   9
         Left            =   1320
         TabIndex        =   12
         Top             =   960
         Width           =   1335
      End
      Begin VB.Label Label_VALUE 
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   14.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Index           =   9
         Left            =   1680
         TabIndex        =   11
         Top             =   1560
         Width           =   2295
      End
      Begin VB.Label Label_Machine 
         AutoSize        =   -1  'True
         BackStyle       =   0  '透明
         BeginProperty Font 
            Name            =   "Lucida Sans Unicode"
            Size            =   13.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Left            =   1440
         TabIndex        =   10
         Top             =   1440
         Width           =   1995
      End
      Begin VB.Label Label_LimitLow 
         Height          =   375
         Index           =   15
         Left            =   1320
         TabIndex        =   9
         Top             =   0
         Width           =   1215
      End
      Begin VB.Label Label_LimitUp 
         Height          =   375
         Index           =   10
         Left            =   2400
         TabIndex        =   6
         Top             =   1080
         Width           =   1335
      End
      Begin VB.Label Label_VALUE 
         BackStyle       =   0  '透明
         Height          =   375
         Index           =   13
         Left            =   0
         TabIndex        =   5
         Top             =   0
         Width           =   975
      End
      Begin VB.Label Label_VALUE 
         Height          =   375
         Index           =   11
         Left            =   2400
         TabIndex        =   44
         Top             =   2400
         Width           =   855
      End
      Begin VB.Label Label_VALUE 
         Height          =   495
         Index           =   15
         Left            =   2400
         TabIndex        =   41
         Top             =   2400
         Width           =   1455
      End
      Begin VB.Label Label_LimitLow 
         Height          =   375
         Index           =   0
         Left            =   3240
         TabIndex        =   27
         Top             =   2040
         Width           =   1215
      End
      Begin VB.Label Label_LimitLow 
         Height          =   375
         Index           =   14
         Left            =   1560
         TabIndex        =   13
         Top             =   120
         Width           =   1215
      End
      Begin VB.Label Label_LimitUp 
         Height          =   375
         Index           =   0
         Left            =   3120
         TabIndex        =   8
         Top             =   960
         Width           =   1335
      End
      Begin VB.Label Label_VALUE 
         BeginProperty Font 
            Name            =   "Lucida Sans Unicode"
            Size            =   13.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   5
         Left            =   5160
         TabIndex        =   50
         Top             =   1200
         Width           =   1695
      End
      Begin VB.Label Label_VALUE 
         Height          =   495
         Index           =   10
         Left            =   3960
         TabIndex        =   7
         Top             =   1560
         Width           =   1455
      End
      Begin VB.Label Label_RCV 
         BackStyle       =   0  '透明
         BeginProperty Font 
            Name            =   "Lucida Sans Unicode"
            Size            =   13.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   3840
         TabIndex        =   57
         Top             =   3120
         Width           =   2175
      End
      Begin VB.Label Label_KeyInp 
         BackStyle       =   0  '透明
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   375
         Left            =   0
         TabIndex        =   59
         Top             =   2400
         Width           =   1815
      End
      Begin VB.Label Label_VALUE 
         BackStyle       =   0  '透明
         BeginProperty Font 
            Name            =   "Lucida Sans Unicode"
            Size            =   13.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   3
         Left            =   120
         TabIndex        =   52
         Top             =   3120
         Width           =   1215
      End
      Begin VB.Label Label_CheckTime 
         BackStyle       =   0  '透明
         BeginProperty Font 
            Name            =   "Lucida Sans Unicode"
            Size            =   13.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   9360
         TabIndex        =   46
         Top             =   120
         Width           =   1575
      End
   End
   Begin MSCommLib.MSComm MSComm 
      Index           =   0
      Left            =   120
      Top             =   3960
      _ExtentX        =   1005
      _ExtentY        =   1005
      _Version        =   393216
      DTREnable       =   -1  'True
   End
   Begin MSCommLib.MSComm MSComm 
      Index           =   1
      Left            =   720
      Top             =   3960
      _ExtentX        =   1005
      _ExtentY        =   1005
      _Version        =   393216
      CommPort        =   2
      DTREnable       =   -1  'True
   End
   Begin MSCommLib.MSComm MSComm 
      Index           =   2
      Left            =   1320
      Top             =   3960
      _ExtentX        =   1005
      _ExtentY        =   1005
      _Version        =   393216
      CommPort        =   3
      DTREnable       =   -1  'True
   End
   Begin MSCommLib.MSComm MSComm 
      Index           =   3
      Left            =   1920
      Top             =   3960
      _ExtentX        =   1005
      _ExtentY        =   1005
      _Version        =   393216
      CommPort        =   4
      DTREnable       =   -1  'True
   End
   Begin MSCommLib.MSComm MSComm 
      Index           =   4
      Left            =   2520
      Top             =   3960
      _ExtentX        =   1005
      _ExtentY        =   1005
      _Version        =   393216
      CommPort        =   5
      DTREnable       =   -1  'True
   End
   Begin MSCommLib.MSComm MSComm 
      Index           =   5
      Left            =   3120
      Top             =   3960
      _ExtentX        =   1005
      _ExtentY        =   1005
      _Version        =   393216
      CommPort        =   6
      DTREnable       =   -1  'True
   End
   Begin MSCommLib.MSComm MSComm 
      Index           =   6
      Left            =   3720
      Top             =   3960
      _ExtentX        =   1005
      _ExtentY        =   1005
      _Version        =   393216
      CommPort        =   7
      DTREnable       =   -1  'True
   End
   Begin MSCommLib.MSComm MSComm 
      Index           =   7
      Left            =   4320
      Top             =   3960
      _ExtentX        =   1005
      _ExtentY        =   1005
      _Version        =   393216
      CommPort        =   8
      DTREnable       =   -1  'True
   End
End
Attribute VB_Name = "RunningTestForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit                      'このステートメントを記述した場合、変数は、
                                     'Dim、Private、Public、ReDim、Static などの
                                     '各ステートメントで明示的に宣言する必要があります｡
                                     '宣言されていない変数名を使うと､コンパイル時にエラーが発生します｡


'CheckTime_Start    :検査開始時間
'CheckTimes         :検査時間
'Ready_FL           :機種データ(ファン電流 等)のセット完了フラグ(1:完了 0:未)
'Checker_RCV_Data   :伝送チェッカ－からの受信データ
'Checker_SND_Data   :伝送チェッカ－への送信データ
'MachineDataDB()    :検査基準データ
'Data_TBL()         :検査データに使用される変数
'Step_Number        :今の検査データの実行番号
'Next_Step          :次の検査データの実行番号
'Old_Step_Number    :前の検査データの実行番号
'Checker_SND_Data   :伝送チェッカ－への送信データ
'HataNo             :背番号
'HataNo_CHG         :ハタ 読込完了ﾌﾗｸﾞ
Dim Key_Inp_Cnt As Integer
Dim Key_Inp_Str As String * 15
Dim CheckTime_Start As Integer
Dim SMPTimeBackup As Integer
Dim SYSTimeBackup As Integer
Dim WC As Integer
Dim HataNo As Long
Dim HataNo_CHG As Boolean
Dim DoTestOld As Boolean
Dim TestStepNo As Integer
Dim TestErrCode As Integer
Dim MainFormSetFocusReq As Boolean
Dim AppIdOld As Variant
Private Sub Display_State()
'*************************************************
'機能説明：検査中のシステム状態表示
'種類　　：ｻﾌﾞﾙｰﾁﾝ
'引数　　：無
'戻り値　：無
'*************************************************

'*************************************************
'function illustration：state display for running test
'type　　             ：subroutine
'parameter            ：nothing
'return　             ：nothing
'*************************************************

Dim i As Integer, Tmp As String
Dim CoolOnly As Integer, HPower As Integer, PhaseCheck As Integer
Dim OnlyDIT As Integer, SparePCB As Integer, PCBseries As Integer
Dim PCBtype As Integer

'070612 周波数表示追加
Dim strFreq As String
 
 If PlcInp.Hz50 = 1 Then
  strFreq = "50Hz"
 ElseIf PlcInp.Hz60 = 1 Then
  strFreq = "60Hz"
 Else
  strFreq = "??Hz"
 End If
 
 
 '検査時間の表示
 Label_CheckTime.Caption = "CheckTime " & Format(CheckTimes, "000") & " Sec"
 '検査の状態を表示
 If (PlcInp.DoTest = True) Then
  TestStepNo = Step_Number
  TestErrCode = Test_ErrCode
 End If
 Tmp = "PT: " & Format(ModelBaseDB.PT, "000")
 Tmp = Tmp & "  STP: " & Format(TestStepNo, "000")
 If (TestErrCode <= 255) Then
  Tmp = Tmp & "  Err: " & Hex$(TestErrCode) & " h"
 End If
 'Tmp = Tmp & Chr$(13)
 
 Tmp = Tmp & "   " & strFreq & Chr$(13)
 'その他の情報表示
 Select Case ModelBaseDB.ChekerFlg
  Case 3
   'EX4ﾁｪｯｶｰ使用時
   If (EX4_Ack.Ana_RcvData.OPCode = "E3") And (EX4_Ack.Ana_SndData.D(0) = "30") Then
    '冷専か？
    CoolOnly = CInt(Val("&H" & EX4_Ack.Ana_RcvData.D(28))) And &H10
    Tmp = Tmp & "Only Cool:" & Format(CoolOnly, "0")
    '逆相の有無
    PhaseCheck = CInt(Val("&H" & EX4_Ack.Ana_SndData.D(6))) And &H80
    Tmp = Tmp & " / Phase Check:" & Format(PhaseCheck, "0")
    'ＤＩＴ用冷専か？
    OnlyDIT = CInt(Val("&H" & EX4_Ack.Ana_SndData.D(21))) And &H4
    Tmp = Tmp & " / For DIT:" & Format(OnlyDIT, "0")
    '補用Ｐ板か？
    SparePCB = CInt(Val("&H" & EX4_Ack.Ana_SndData.D(21))) And &H8
    Tmp = Tmp & " / SparePCB:" & Format(SparePCB, "0")
    '改行
    Tmp = Tmp & Chr$(13)
    'P板タイプ
    PCBtype = CInt(Val("&H" & EX4_Ack.Ana_SndData.D(21))) And &H1
    Tmp = Tmp & " Ptype:" & Format(PCBtype, "0")
    'P板種別
    PCBseries = CInt(Val("&H" & EX4_Ack.Ana_SndData.D(28))) And &H80
    Tmp = Tmp & " / Pseries:" & Format(PCBseries, "0")
    '馬力データ
    HPower = CInt(Val("&H" & EX4_Ack.Ana_SndData.D(28))) And &H7
    Tmp = Tmp & " / HPower:" & Format(HPower, "0")
   End If
  Case 5, 1, 6
   'ﾏｲｺﾝID
   Tmp = Tmp & "MiconID:" & Format(OpcInf.MiconVer, "0000")
   'EEPROM1
   Tmp = Tmp & " / Capacity :" & OpcInf.CmpEEP1
   'EEPROM2
   Tmp = Tmp & " / Memory2 :" & OpcInf.CmpEEP2 & Chr$(13)
   'ﾃﾞｨｯﾌﾟｽｲｯﾁ
   Tmp = Tmp & "DipSW :" & OpcInf.DipSW
 End Select
 Label_TestStatus.Caption = Tmp

End Sub
Private Sub Form_Load()
'*************************************************
'機能説明：ﾌｫｰﾑ起動時の処理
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

Dim i As Integer
Dim j As Integer
Dim Xer As Boolean
Dim RsTmp(5) As Long

 'Loadｲﾍﾞﾝﾄ処理中にﾀｲﾏｰ処理が実行されると、各ﾊﾟﾗﾒｰﾀが
 '初期化されない状態でﾀｲﾏｰ処理に移行し、正常に動作しなくなる。
 '特に、RS232C関連の動作処理に支障が出るため
 'Loadｲﾍﾞﾝﾄ処理が完了するまで、下記ﾀｲﾏｰを無効にする
 Main_Timer.Enabled = False
 Redraw_Timer.Enabled = False
 Timer_DispTime.Enabled = False
 '初期化完了ﾌﾗｸﾞを未完了に設定
 PLC_Com.PLC_InitialFlg = False
 '関数処理結果ﾌﾗｸﾞの初期化
 Xer = True
 'システムファイル読込
 Xer = Xer And ReadSettingFileSystem()
 'グラフ変数の初期設定値読込
 Xer = Xer And ReadSettingFileGraph()
 '通信設定
 Xer = Xer And ReadSettingCommunication()
 'グラフ変数の初期化
 Xer = Xer And Graph_Initilize_Setting(0)
 
 '20070705 powermeter設定追加
 Xer = Xer And ReadSettingPowermeter()
  
 '20070710 SmpLog 保存するかどうかの設定読み込み追加
 Xer = Xer And SmpLogSave_Load()
 
 If AD_UsefulFlg <> 0 Then
  'ＡＤ変換係数の初期化
  Xer = Xer And AdCnv_Init()
 End If
 '上記の初期化関数に異常があった場合は終了とする
 If (Xer = False) Then
  'Unloadｲﾍﾞﾝﾄ処理を実施
  'Form_Unload 0
  '終了
  'End
 End If
 '画面サイズの初期化
 RunningTestForm.Width = 16000
 RunningTestForm.Height = 10000
 RunningTestForm.Move 0, 1000
 '画面ｻｲｽﾞ最大化表示
 RunningTestForm.WindowState = 2
 If (Xer = False) Then
  'テキストボックスの表示
 End If
 'ｺﾝﾃｯｸ製ﾄﾞﾗｲﾊﾞｰを使用しない場合
 #If (UseApiSio = False) Then
  'Comﾎﾟｰﾄの設定
  For i = 1 To 8
   Set Rs232cPort(i) = RunningTestForm.MSComm(i - 1)
  Next i
 #End If
 'Plc_Pc_Initilize関数にてｼｽﾃﾑﾀｲﾏｰを使用するため、先にLoad処理を実行する。
 '減算ﾀｲﾏｰ等のﾀｲﾏｰﾌｫｰﾑ
 Load Form_TM
 Form_TM.Hide
 'パソコン～ＰＬＣ間の送信モードの初期化
 If (Plc_UsefulFlg = 1) Or (Plc_UsefulFlg = 2) Then
  For i = 0 To 5
   'RsTmp(i) = Rs232C_Pa(Rs232Ch_PLC, i)
   RsTmp(i) = Rs232C_Pa(2, i)
  Next i
  Xer = PLC_Com.PLC_APISIO_Initilize(Rs232Ch_PLC, RsTmp())
  Xer = Plc_Pc_Initilize()
 
  '2007.12.10
  For i = 0 To 1
   Para_SendOLD(i) = "00"
  Next i
  '2007.12.10
 
 '060726
 ElseIf Plc_UsefulFlg = 0 Then
  PlcInp.ReadySW = True
 End If
 '変数の初期化
 Key_Inp_Cnt = 0
 Key_Inp_Str = Space$(15)
 HataNo_CHG = False
 
 Load_HataData
 
 LoadComment
 
 '20070705 Powermeter 選択(背番号との関連付け)追加
 PowermeterSetting

 RtEndClear_F = False

 Xer = LoadDownLoadLevel
 
 If Xer = False Then
  DownloadLevel = 3
 End If
 
 Sky63_ThSndMode = 1
 
 PlcOut.RefCharge = 0
 PlcOut.StopperDown = 0
 
 KensaNG = 0
 
 '検査パターンの解除
 'ModelBaseDB.PT = ""
 
 '20070710 再検査不可（ブラックリスト機能）有効にする
 '重大異常ファイルのオープン
 Open_Blist
 LoadErrorList
 
 'ﾀｲﾏｰの有効設定
 Main_Timer.Enabled = True
 Redraw_Timer.Enabled = True
 Timer_DispTime.Enabled = True

 For i = 1 To 3
  HugouStr(i) = "="
 Next i
 
 GetTickCount_OLD = GetTickCount
 GetTickCount_R1S_OLD = GetTickCount    '060725追加
 GetTickCount_R1R1_OLD = GetTickCount    '061018追加
 
 GetTickCount_SP = GetTickCount    '071205追加

'070517 シーケンサー入出力変数追加
'070908 change
 'For i = 0 To 3
 For i = 0 To 15
  PLCOutForSequence(i) = "00"
 Next i

'070518 ５０Ｈｚ／６０Ｈｚ対応追加
 HzNG_F = 0

'070524 50/60Hzを旗入力後変更禁止にする
 Hz_Back = 0
 Hz_NG = 0

End Sub
Private Sub Form_Paint()
'*************************************************
'機能説明：ﾌｫｰﾑ描画時の処理
'種類　　：ｻﾌﾞﾙｰﾁﾝ
'引数　　：無
'戻り値　：無
'*************************************************
 
'*************************************************
'function illustration：form paint sequence
'type　　             ：subroutine
'parameter            ：nothing
'return　             ：nothing
'*************************************************
 
 '強制的にﾌｫｰｶｽをｺﾝﾄﾛｰﾙ：Status_Displayに移動する。
 MainFormSetFocusReq = True

End Sub
Private Sub Form_Resize()
'*************************************************
'機能説明：ﾌｫｰﾑ再描画時の処理
'種類　　：ｻﾌﾞﾙｰﾁﾝ
'引数　　：無
'戻り値　：無
'*************************************************

'*************************************************
'function illustration：form resize sequence
'type　　             ：subroutine
'parameter            ：nothing
'return　             ：nothing
'*************************************************

Dim i As Integer, j As Single
Dim Xer As Boolean

 'AutoRedraw = Trueにすると、自動的に再描画されます。グラフィックスとテキストは、画面に表示されるだけでなく、
 '同時にメモリ イメージとしても保持されます
 'とりあえず、画面のイメージを保存したいので、下記のようにする。
 Status_Display.AutoRedraw = True
 'ｸﾞﾗﾌの初期化
 Xer = Graph_Initilize_Setting(1)
 '画面の再描画
 Display_Reflesh
 '
 Status_Display.AutoRedraw = False

End Sub
Private Sub Form_Unload(Cancel As Integer)
'*************************************************
'機能説明：タイマー処理（システムメイン処理）
'種類　　：サプルーチン
'引数　　：無
'戻り値　：無
'*************************************************

'*************************************************
'function illustration：form end sequence
'type　　             ：subroutine
'parameter            ：Cancel(system)
'return　             ：nothing
'*************************************************

Dim Xer As Long
Dim Ret As Boolean

 '実行中の関数が終了するまで待つ(10*100ms)
 SysTm100(0) = 10
 Do
  Main_Timer.Enabled = False
  Redraw_Timer.Enabled = False
  Timer_DispTime.Enabled = False
  Form_TM.Timer_AD.Enabled = False
  DoEvents
 Loop Until (SysTm100(0) = 0)
 'RS232Cﾎﾟｰﾄのｸﾛｰｽﾞ
 Xer = EX4_Com.EX4_APISIO_Close()
 Xer = NSKY_Com.NSKY_APISIO_Close()
 Xer = PLC_Com.PLC_APISIO_Close()
 Xer = QA_Com.QA_APISIO_Close()
 Xer = SP_Com.SP_APISIO_Close()
 Xer = SKY63_Com.SKY63_APISIO_Close()
 Xer = ApiAd_Close()
 'フォームをメモリからアンロードするときには､表示されている構成要素だけがアンロードされ､
 'そのフォーム モジュールのコードはメモリに保持されます｡
 'メモリを破棄する場合は Set ﾌｫｰﾑ名 = Nothing を実行する
 'デバック画面ﾌｫｰﾑ
 Unload Form_SqDebug
 Set Form_SqDebug = Nothing
 '減算ﾀｲﾏ-等のﾀｲﾏｰﾌｫｰﾑ
 Unload Form_TM
 Set Form_TM = Nothing
 'ｵﾌﾞｼﾞｪｸﾄ変数のﾒﾓﾘ開放
 Ret = Graph_Initilize_Setting(-1)
 '検査ﾌｫｰﾑ
 Unload RunningTestForm
 Set RunningTestForm = Nothing
 '終了
 End

End Sub

Private Sub Main_Timer_Timer()
'*************************************************
'機能説明：タイマー処理（システムメイン処理）
'種類　　：サプルーチン
'引数　　：無
'戻り値　：無
'*************************************************

'*************************************************
'function illustration：main tiner for running test:400ms
'type　　             ：subroutine
'parameter            ：nothing
'return　             ：nothing
'*************************************************

Dim i As Integer
Dim Xer As Boolean
Dim D_code As Integer

Dim NonChk_F As Boolean

Dim RsTmp(5) As Long
 
 'ﾒｲﾝﾀｲﾏを無効にする
 Main_Timer.Enabled = False
 'エラー処理の設定
 On Error GoTo Ers
 'ﾌｫｰｶｽを再度得た場合、Status_Displayにﾌｫｰｶｽを設定する
 If (Screen.ActiveForm.Name <> RunningTestForm.Name) And (RunningTestForm.WindowState = 2) And (MainFormSetFocusReq = True) Then
  'ﾌｫｰｶｽを強制的に設定する
  Status_Display.SetFocus
 End If
 '機種・機番を読み込んだ場合の処理
 If (HataNo_CHG = True) Then
  '旗 読込ﾌﾗｸﾞのﾘｾｯﾄ
  HataNo_CHG = False
  
  KensaNG = 0
  
  '検査終了ﾌﾗｸﾞのﾘｾｯﾄ
  RtEnd = 0
  '検査結果ﾌﾗｸﾞのﾘｾｯﾄ
  RtJudgeOK = False
  RtJudgeNG = False
  
  '20070706 圧力・電流異常停止ﾌﾗｸﾞのﾘｾｯﾄ
  AdSensorEmergencyStop = False
  
  '基準ﾃﾞｰﾀ等の読込処理
  If (HataNo > 0) Then
   
   '全チェッカーのポートクローズ処理
   Xer = EX4_Com.EX4_APISIO_Close()
   Xer = NSKY_Com.NSKY_APISIO_Close()
   Xer = QA_Com.QA_APISIO_Close()
   Xer = SP_Com.SP_APISIO_Close()
   Xer = SKY63_Com.SKY63_APISIO_Close()
   
   Xer = ReadModelBaseDB(Format(HataNo, "0000"))
   Xer = Xer And Load_EEPCmd

   For i = 0 To 999
    WrtDownLoad(i) = ""
    CmpDownLoad(i) = ""
   Next i
  
   '051114 ダイレクトダウンロードの仕様変更のため位置変更
   
   'If ModelBaseDB.ChekerFlg = 3 Then
   ' Xer = Xer And LoadWriteDownLoadFile(ModelBaseDB.WrtEEPFile)
   ' Xer = Xer And LoadCompareDownLoadFile(ModelBaseDB.CmpEEPFile)
   'End If
    
   Xer = Xer And ReadSequenceDB(Trim(ModelBaseDB.PT), CInt(HataNo))
  Else
   Xer = False
  End If
  
  If ModelBaseDB.ChekerFlg = 3 Then
    Xer = Xer And LoadEX4Cmd(Trim(ModelBaseDB.CmdFile))
    'Xer = LoadE2CmdDB(Format(HataNo, "0000"))
    'For D_code = 0 To 255
     'Xer = LoadE3CmdDB(Hex(D_code), Format(HataNo, "0000"))
     'LoadE3CmdDB Format(HataNo, "0000")
    'Next D_code
    
    Xer = Xer And LoadCCmd(Trim(ModelBaseDB.CCmdFile))
    
    Xer = Xer And LoadVarDat
    'Xer = LoadIDFile(ModelBaseDB.EEpromFile)
    LoadIDFile (ModelBaseDB.IDFile)
  Else
    Xer = Xer And LoadVarDat
  End If
    
  For i = 0 To 100
   OutsideSensor(i) = 0
  Next i
  
  For i = 0 To 100
   Data_TBL(i) = 0
  Next i
  
  For i = 0 To 200
   DTB_TMP(i) = 0
  Next i
  
  Lbl_Mode.Caption = ""
  Lbl_Err.Caption = ""
  
  LblSetData.Caption = "0-0" + "=" + "0" + vbCr _
                        + "0-0" + "=" + "0" + vbCr _
                        + "0-0" + "=" + "0"

  'ﾃﾞｰﾀの更新処理
  If (Xer = True) Then
   '
   JudgePara.FanHH_Max = CSng(Val(ModelBaseDB.FanUpHH))
   JudgePara.FanHH_Min = CSng(Val(ModelBaseDB.FanLowHH))
   JudgePara.FanH_Max = CSng(Val(ModelBaseDB.FanUpH))
   JudgePara.FanH_Min = CSng(Val(ModelBaseDB.FanLowH))
   JudgePara.FanL_Max = CSng(Val(ModelBaseDB.FanUpL))
   JudgePara.FanL_Min = CSng(Val(ModelBaseDB.FanLowL))
   
'050407 ファン数追加
   JudgePara.FanLL_Max = CSng(Val(ModelBaseDB.FanUpLL))
   JudgePara.FanLL_Min = CSng(Val(ModelBaseDB.FanLowLL))

   JudgePara.CoolCur_Max = CSng(Val(ModelBaseDB.CoolCurUp))
   JudgePara.CoolCur_Min = CSng(Val(ModelBaseDB.CoolCurLow))
   JudgePara.CoolPrs_Max = CSng(Val(ModelBaseDB.CoolPrsUp))
   JudgePara.CoolPrs_Min = CSng(Val(ModelBaseDB.CoolPrsLow))
   JudgePara.CoolPwr_Max = CSng(Val(ModelBaseDB.CoolPowerUp))
   JudgePara.CoolPwr_Min = CSng(Val(ModelBaseDB.CoolPowerLow))
   JudgePara.HotCur_Max = CSng(Val(ModelBaseDB.HotCurUp))
   JudgePara.HotCur_Min = CSng(Val(ModelBaseDB.HotCurLow))
   JudgePara.HotPrs_Max = CSng(Val(ModelBaseDB.HotPrsUp))
   JudgePara.HotPrs_Min = CSng(Val(ModelBaseDB.HotPrsLow))
   JudgePara.Heater1_Max = CSng(Val(ModelBaseDB.CH1Up))
   JudgePara.Heater1_Min = CSng(Val(ModelBaseDB.CH1Low))
   JudgePara.Heater2_Max = CSng(Val(ModelBaseDB.CH2Up))
   JudgePara.Heater2_Min = CSng(Val(ModelBaseDB.CH2Low))
   'PLCへの出力設定
   PlcOut.PatternNo = CInt(ModelBaseDB.PT)
   PlcOut.HzSel = CInt(ModelBaseDB.Freq)
   PlcOut.BpSel = CInt(ModelBaseDB.ByPassSel)
   PlcOut.CheckerSel = CInt(ModelBaseDB.ChekerFlg)
   PlcOut.VoltSel = CInt(ModelBaseDB.VoltFlg)
   PlcOut.Phase = CInt(ModelBaseDB.Phase)
   PlcOut.PwJigSel = CInt(ModelBaseDB.PowerLine)
   PlcOut.UseAVR = CInt(ModelBaseDB.UsefulAVR)
   
   PlcOut.FanNum = ModelBaseDB.FanNum
   
   PlcOut.InOut = ModelBaseDB.InOut
   
   PlcOut.RefCharge = ModelBaseDB.RefCharge
   
   If (WC = 999) And (HataNo = 9999) And (KishuRunNo = "9999999") Then
    PlcOut.StopperDown = 1
   Else
    PlcOut.StopperDown = 0
   End If
   
   '電源周波数の設定
   i = CInt(Val(ModelBaseDB.Freq))
   '画面の再描画
   Display_Reflesh
   '運転準備完了ﾌﾗｸﾞの設定
   ReadyFlg = True
   
   If ReadyFlg = True Then
    Hata_ResetF = 1
   End If
 
   PlcOut.ChkJig1 = ModelBaseDB.ChkJig1
   PlcOut.ChkJig2 = ModelBaseDB.ChkJig2
   
   'EX4チェッカーの初期化
   If (EX4_UsefulFlg = 1) And (ModelBaseDB.ChekerFlg = 3) Then
    For i = 0 To 5
     'RsTmp(i) = Rs232C_Pa(Rs232Ch_EX4, i)
     RsTmp(i) = Rs232C_Pa(4, i)
    Next i
    Xer = EX4_Com.EX4_APISIO_Initilize(Rs232Ch_EX4, RsTmp())
   End If
   
   '新伝送チェッカーの初期化
   If (NSKY_UsefulFlg = 1) And (ModelBaseDB.ChekerFlg = 5) Then
    For i = 0 To 5
     'RsTmp(i) = Rs232C_Pa(Rs232Ch_NSky, i)
     RsTmp(i) = Rs232C_Pa(5, i)
    Next i
    Xer = NSKY_Com.NSKY_APISIO_Initilize(Rs232Ch_NSky, RsTmp())
   End If
   
   'QA伝送チェッカーの初期化
   If ((QA_UsefulFlg = 1) And (ModelBaseDB.ChekerFlg = 6)) Or _
    ((EX4_UsefulFlg = 1) And (ModelBaseDB.ChekerFlg = 3) And (PlcOut.TransChecker = 6)) Then
    For i = 0 To 5
     'RsTmp(i) = Rs232C_Pa(Rs232Ch_QA, i)
     RsTmp(i) = Rs232C_Pa(6, i)
    Next i
    Xer = QA_Com.QA_APISIO_Initilize(Rs232Ch_QA, RsTmp())
   End If
   
   'SPｺﾝﾊﾞｰﾀの初期化(現状未使用)
   If (SP_UsefulFlg = 1) Then
    For i = 0 To 5
     'RsTmp(i) = Rs232C_Pa(Rs232Ch_NSky, i)
     RsTmp(i) = Rs232C_Pa(3, i)
    Next i
    Xer = SP_Com.SP_APISIO_Initilize(Rs232Ch_SP, RsTmp())
   End If
   
   '６３チェッカーの初期化処理
   If (SKY63_UsefulFlg = 1) And (ModelBaseDB.ChekerFlg = 8) Then
    For i = 0 To 5
     'RsTmp(i) = Rs232C_Pa(Rs232Ch_SKY63, i)
     RsTmp(i) = Rs232C_Pa(8, i)
    Next i
    Xer = SKY63_Com.SKY63_APISIO_Initilize(Rs232Ch_SKY63, RsTmp())
   End If
  
  Else
   '運転準備ﾌﾗｸﾞのﾘｾｯﾄ
   ReadyFlg = False
   '検査ﾊﾟﾀｰﾝ等のﾘｾｯﾄ
   PlcOut.PatternNo = 0
   PlcOut.VoltSel = 0
   '背番号・機種名のﾘｾｯﾄ
   HataNo = 0
   ModelBaseDB.Name = Space(15)
   ModelBaseDB.PT = ""
   '画面の再描画
   Display_Reflesh
  End If
 End If
 '検査完了時 又は 運転準備がOFFの場合、再検査できないようにする
 'If (RtEnd = 1) Or (RtJudgeOK = True) Or (PlcInp.ReadySW = False) Then
 '異常終了時も再検査できないよう変更
 If (KensaNG = 1) Or (RtJudgeOK = True) Or (PlcInp.ReadySW = False) Then
  '運転準備ﾌﾗｸﾞのﾘｾｯﾄ
  ReadyFlg = False
  '検査ﾊﾟﾀｰﾝ等のﾘｾｯﾄ
  PlcOut.PatternNo = 0
  PlcOut.CheckerSel = 0
  PlcOut.VoltSel = 0
  PlcOut.Phase = 0
  PlcOut.PwJigSel = 0
  '背番号のﾘｾｯﾄ
  HataNo = 0
  'ModelBaseDB.PT = "0"
  ModelBaseDB.PT = ""
 
  '全チェッカーのポートクローズ処理
  Xer = EX4_Com.EX4_APISIO_Close()
  Xer = NSKY_Com.NSKY_APISIO_Close()
  Xer = QA_Com.QA_APISIO_Close()
  Xer = SP_Com.SP_APISIO_Close()
  Xer = SKY63_Com.SKY63_APISIO_Close()
 
  '070517 シーケンサー入出力変数追加
  '070908 change
  'For i = 0 To 3
  For i = 0 To 15
   PLCOutForSequence(i) = "00"
  Next i
 
 End If
 '最新の情報を用いて合否判定を実施するため、このような順序が適切と考える
 '安全基準を超えた場合、異常終了
 If (PlcInp.DoTest = True) And (AdSensorEmergency = True) Then
  
  '20070706 圧力・電流異常停止状態をラッチする
  AdSensorEmergencyStop = True
  
  '20070709 シーケンサなしの場合の運転停止処置追加
  If Plc_UsefulFlg = 0 Then
   PlcInp.DoTest = False
  End If
  
  RtEnd = 2
  RtJudgeNG = False
  ReadyFlg = False
  '検査ﾊﾟﾀｰﾝ等のﾘｾｯﾄ
  PlcOut.PatternNo = 0
  PlcOut.CheckerSel = 0
  PlcOut.VoltSel = 0
  PlcOut.Phase = 0
  PlcOut.PwJigSel = 0
  ModelBaseDB.PT = ""
  '
  'GoTo Main_Jump1
  NonChk_F = True
 
  '070517 シーケンサー入出力変数追加
  '070908 change
  'For i = 0 To 3
  For i = 0 To 15
   PLCOutForSequence(i) = "00"
  Next i
 
 End If

'070524 50/60Hzを旗入力後変更禁止にする
 If Hz_NG = 1 Then
  RtEnd = 2
  RtJudgeNG = False
  ReadyFlg = False
  '検査ﾊﾟﾀｰﾝ等のﾘｾｯﾄ
  PlcOut.PatternNo = 0
  PlcOut.CheckerSel = 0
  PlcOut.VoltSel = 0
  PlcOut.Phase = 0
  PlcOut.PwJigSel = 0
  ModelBaseDB.PT = ""
  '
  'GoTo Main_Jump1
  NonChk_F = True
 
  '070517 シーケンサー入出力変数追加
  '070908 chnage
  'For i = 0 To 3
  For i = 0 To 15
   PLCOutForSequence(i) = "00"
  Next i
  
  Hz_NG = 0
 
 End If
 
 PlcOut.HataReadOK = IIf(ReadyFlg, 1, 0)
 
 If PlcOut.HataReadOK = 0 Then
  'PlcOut.ChkJig1 = 0
  'PlcOut.ChkJig2 = 0
 End If
 
 '検査処理(メイン）
 If NonChk_F = False Then
  'main running test program
  Xer = Main_RunningTest(ModelBaseDB.ChekerFlg, ModelBaseDB.FanRpm)
 Else
  NonChk_F = False
 End If
 
 If Data_TBL(40) = 1 Then
   MainFormSetFocusReq = False
   KeyboardForm.Show
   KeyboardForm.ZOrder
 End If
  
 'PLC通信処理
 'ﾌｫｰﾑ Form_TMにﾀｲﾏｰを設定したため、削除する
 'Xer = Plc_MainCom()
Main_Jump1:
 'PlcOut.HataReadOK = IIf(ReadyFlg, 1, 0)
 
 'ﾒｲﾝﾀｲﾏの有効にする
 Main_Timer.Enabled = True
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Sub

'エラー処理ルーチン
Ers:
 Resume Next

End Sub
Private Sub Redraw_Timer_Timer()
'*************************************************
'機能説明：タイマー処理（システムメイン処理）
'種類　　：サプルーチン
'引数　　：無
'戻り値　：無
'*************************************************

'*************************************************
'function illustration：redraw timer sequence:800ms
'type　　             ：subroutine
'parameter            ：nothing
'return　             ：nothing
'*************************************************
Dim Xer As Boolean

 'ﾀｲﾏｰの無効設定
 Redraw_Timer.Enabled = False
 '
 If (DispRefreshReq = True) Then
  '画面の再描画
  Display_Reflesh
  '再描画要求をﾘｾｯﾄする
  DispRefreshReq = False
 End If
 '描画処理
 Xer = Graph_Draw()
 Xer = GraphDispMsg()
 Display_State
 'ﾀｲﾏｰの有効設定
 Redraw_Timer.Enabled = True

End Sub
Private Sub Status_Display_GotFocus()
'*************************************************
'機能説明：ﾌｫｰﾑ起動時の処理
'種類　　：ｻﾌﾞﾙｰﾁﾝ
'引数　　：無
'戻り値　：無
'*************************************************

'*************************************************
'function illustration：get focus for Status_Display
'type　　             ：subroutine
'parameter            ：nothing
'return　             ：nothing
'*************************************************
 
 'ﾌｫｰﾑForm_SqDebugを隠す
 'Form_SqDebug.Hide
 'SqDebugReq = False
 'Status_Display.AutoRedraw = False
 
 '画面の再描画を要求する。
 DispRefreshReq = True

End Sub
Private Sub Status_Display_KeyPress(KeyAscii As Integer)
'*************************************************
'機能説明：タイマー処理（システムメイン処理）
'種類　　：サプルーチン
'引数　　：無
'戻り値　：無
'*************************************************

'*************************************************
'function illustration：key press for Status_Display
'type　　             ：subroutine
'parameter            ：key ascii(key input)
'return　             ：nothing
'*************************************************

Dim Ret As Boolean
 
Dim str1 As String
Dim Result_Code As Long
 
 'エラー処理の設定
 On Error GoTo Ers_Status_Display_KeyPress
 
 If Plc_UsefulFlg <> 0 Then
  '検査中は入力を無視する
  If (PlcInp.DoTest = True) Then
   GoTo EXXD
  End If
 End If
 
 '入力値の削除
 If (Key_Inp_Cnt > 0 And KeyAscii = 8) Then
  Mid$(Key_Inp_Str, Key_Inp_Cnt, 1) = Space$(1)
  Key_Inp_Cnt = Key_Inp_Cnt - 1
 ElseIf Key_Inp_Cnt < 15 Then
  Key_Inp_Cnt = Key_Inp_Cnt + 1
 End If
 '数値が入力された場合
 If (KeyAscii <> 8) And (KeyAscii <> 13) Then
  Mid$(Key_Inp_Str, Key_Inp_Cnt, 1) = Chr$(KeyAscii)
 End If
 
 '060729
 If Plc_UsefulFlg = 0 Then
  
  'ステップＳＷ（「Ｅｎｔｅｒ」キー、「ＳＰＡＣＥ」キー（運転検査中のみ））
  If ((KeyAscii = 13) Or (KeyAscii = 32)) And (PlcInp.DoTest = True) Then
   PlcInp.StepSW = True
   Key_Inp_Str = Space$(15)
   Key_Inp_Cnt = 0
  End If
  
  '運転開始ＳＷ（「＋」キー）
  If ((KeyAscii = 43) Or (KeyAscii = 32)) And (PlcInp.DoTest = False) And (ReadyFlg = True) Then
   PlcInp.DoTest = True
   PlcInp.RtJudgeNG = False
   Key_Inp_Str = Space$(15)
   Key_Inp_Cnt = 0
  End If
 
  '運転停止ＳＷ（「／」キー、「ＥＳＣ」キー）
  If ((KeyAscii = 47) Or (KeyAscii = 27)) Then
   PlcInp.RtJudgeNG = True
   PlcInp.DoTest = False
   ReadyFlg = False
   Key_Inp_Str = Space$(15)
   Key_Inp_Cnt = 0
  End If
 
 End If
 
 '060729 運転検査中はバーコードは読めないようにする
 '入力が終了した場合
 If (KeyAscii = 13) And (PlcInp.DoTest = False) Then
  
  '060729
  If Plc_UsefulFlg = 0 Then
   PlcInp.RtJudgeNG = True
  
   '070612 周波数追加
   
   'If Len(Trim(Key_Inp_Str)) = 2 Then
   ' str1 = Left(StrConv(Key_Inp_Str, vbUpperCase), 2)
   '
   ' If str1 = "H5" Then
   '  PlcInp.Hz50 = 1
   '  PlcInp.Hz60 = 0
   ' ElseIf str1 = "H6" Then
   '  PlcInp.Hz50 = 0
   '  PlcInp.Hz60 = 1
   ' End If
   'End If
  End If
  '060729
  If Plc_UsefulFlg = 0 Or Hz_KeyInp_F = 1 Then
   If Len(Trim(Key_Inp_Str)) = 2 Then
    str1 = Left(StrConv(Key_Inp_Str, vbUpperCase), 2)
  
    If str1 = "H5" Then
     PlcInp.Hz50 = 1
     PlcInp.Hz60 = 0
    ElseIf str1 = "H6" Then
     PlcInp.Hz50 = 0
     PlcInp.Hz60 = 1
    End If
   End If
  End If
  
  str1 = Left(StrConv(Key_Inp_Str, vbUpperCase), 8)
  
  If str1 = "SHUTDOWN" Then
   
   If SysInfo1.OSPlatform = 2 Then
    Result_Code = sShutdown(EWX_POWEROFF)
   Else
    Result_Code = sShutdown(EWX_SHUTDOWN)
   End If

   If Result_Code <> 0 Then
    Unload Me
    End
   Else
    MsgBox "終了失敗"
   End If
            
   Exit Sub
  End If
  
  If (Len(Trim(Key_Inp_Str)) > 11) Then
   WC = CInt(Val(Mid$(Key_Inp_Str, 1, 3)))
   JudgeWC = WC
   'HataNo = CInt(Val(Mid$(Key_Inp_Str, 5, 3)))
   HataNo = CInt(Val(Mid$(Key_Inp_Str, 4, 4)))
   KishuRunNo = Mid$(Key_Inp_Str, 8, 7)
  Else
   WC = 0
   HataNo = CInt(Val(Mid$(Key_Inp_Str, 1, 4)))
   KishuRunNo = Mid$(Key_Inp_Str, 5, 7)
  End If
  
  '入力した旗データ、機番がNGリストに引っかかっているかをチェックする
  Ret = CheckNG_Search(CInt(HataNo), KishuRunNo, ErrorTime)
  
  If Ret = False Then
   '変数の初期化
   Key_Inp_Str = Space$(15)
   Key_Inp_Cnt = 0
   
   '再検査不可フラグ（表示用）→現在はメッセージをそのままにしている
   Retry_Check_F = False
   
   '再検査不可の場合はHataNo_CHGはFalseにしておく
   HataNo_CHG = False
   'バーコードの値の表示
   Text_KeyInp.Text = Key_Inp_Str
   
   GoTo EXXD
  Else
   Retry_Check_F = True
  End If
  
  If PlcInp.StpLock = 1 Then
   If (WC = 999) And (HataNo = 9999) And (KishuRunNo = "9999999") Then
    'この場合は正常なので何もしない
   ElseIf KensaNG = 1 Then
    If (WC_OLD <> WC) Or (HataNo_OLD <> HataNo) Or (KishuRunNo_OLD <> KishuRunNo) Then
     '変数の初期化
     Key_Inp_Str = Space$(15)
     Key_Inp_Cnt = 0
   
     '再検査不可の場合はHataNo_CHGはFalseにしておく
     HataNo_CHG = False
     'バーコードの値の表示
     Text_KeyInp.Text = Key_Inp_Str
   
     GoTo EXXD
    End If
   Else
    '変数の初期化
    Key_Inp_Str = Space$(15)
    Key_Inp_Cnt = 0
   
    '再検査不可の場合はHataNo_CHGはFalseにしておく
    HataNo_CHG = False
    'バーコードの値の表示
    Text_KeyInp.Text = Key_Inp_Str
   
    GoTo EXXD
   End If
  Else
   WC_OLD = WC
   HataNo_OLD = HataNo
   KishuRunNo_OLD = KishuRunNo
  End If
  
  '20070705 powermeter選択処理追加 ,HataNo_CHG = True の位置変更
  '機種ﾌﾟﾛｸﾞﾗﾑの切換要求
  HataNo_CHG = True
  
  PmNumber = Powermeter(HataNo)
   
  If Len(Trim(Key_Inp_Str)) = 3 Then
   str1 = Left(StrConv(Key_Inp_Str, vbUpperCase), 3)
 
   If str1 = "PM0" Then
    PmNumber = 0
    HataNo_CHG = False
    Display_Reflesh
   End If
   If str1 = "PM1" Then
    PmNumber = 1
    HataNo_CHG = False
    Display_Reflesh
   End If
   If str1 = "PM2" Then
    PmNumber = 2
    HataNo_CHG = False
    Display_Reflesh
   End If
  End If
  
  '変数の初期化
  Key_Inp_Str = Space$(15)
  Key_Inp_Cnt = 0
  '機種ﾌﾟﾛｸﾞﾗﾑの切換要求
  'HataNo_CHG = True
 End If
 'バーコードの値の表示
 Text_KeyInp.Text = Key_Inp_Str
EXXD:
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Sub

'エラー処理ルーチン
Ers_Status_Display_KeyPress:
 Resume Next

End Sub
Private Sub Display_Reflesh()
'*************************************************
'機能説明：ﾌｫｰﾑ起動時の処理
'種類　　：ｻﾌﾞﾙｰﾁﾝ
'引数　　：無
'戻り値　：無
'*************************************************

'*************************************************
'function illustration：display reflesh
'type　　             ：subroutine
'parameter            ：nothing
'return　             ：nothing
'*************************************************

Dim i As Integer, Machine_Name As String
Dim a As Single, b As Single
Dim Xer As Boolean

 'AutoRedraw = Trueにすると、自動的に再描画されます。グラフィックスとテキストは、画面に表示されるだけでなく、
 '同時にメモリ イメージとしても保持されます
 Status_Display.AutoRedraw = True
 '画面のクリア
 Status_Display.Cls
 '機種名の表示
 Machine_Name = IIf(IsNull(ModelBaseDB.Name), RtDeviceName, ModelBaseDB.Name)
 'Label_Machine.Caption = CStr(WC) & Right$("000" & CStr(HataNo), 3) & " : " & Machine_Name & "RunNo." & KishuRunNo
 Label_Machine.Caption = "WC:" & CStr(WC) & "Hata:" & Right$("0000" & CStr(HataNo), 4) & ":" & Machine_Name & "RunNo." & KishuRunNo
 'グラフ枠とＡ/Ｄボード値の表示
 '20070705 引数にpowermeter選択を追加
 Xer = GraphInitMain(ModelBaseDB.ByPassSel, ModelBaseDB.FanRpm, PmNumber)
 Status_Display.AutoRedraw = False
 
End Sub
Private Sub Status_Display_KeyUp(KeyCode As Integer, Shift As Integer)
'*************************************************
'機能説明：ﾌｫｰﾑ起動時の処理
'種類　　：ｻﾌﾞﾙｰﾁﾝ
'引数　　：無
'戻り値　：無
'*************************************************

'*************************************************
'function illustration：key up for Status_Display
'type　　             ：subroutine
'parameter            ：KeyCode,Shift(key input)
'return　             ：nothing
'*************************************************

Dim i As Integer
Dim Xer As Boolean
Dim Ret As Boolean
Dim Tmp As Variant
Dim FTmp As String
Dim DTmp As String
 
 'エラー処理の設定
 On Error GoTo Ers_Status_Display_KeyUp
 '初期化
 Xer = True
 '
 Select Case KeyCode
  Case 112
   'Ｆ１キー
   MainFormSetFocusReq = False
   'ファイル名の検索
   FTmp = Dir(App.Path + "\R1_Mente*.EXE", vbNormal)
   DTmp = ""
   If (FTmp <> "") Then
    '最新のﾌｧｲﾙを検索
    Do
     DTmp = App.Path + "\" + FTmp
     FTmp = Dir
    Loop While (FTmp <> "")
   Else
    FTmp = Dir(PathDb_SetData + "\R1_Mente*.EXE", vbNormal)
    If (FTmp <> "") Then
     '最新のﾌｧｲﾙを検索
     Do
      DTmp = PathDb_SetData + "\" + FTmp
      FTmp = Dir
     Loop While (FTmp <> "")
    Else
     FTmp = Dir(PathDb_SetData + "\Mentenance\R1_Mente*.EXE", vbNormal)
     If (FTmp <> "") Then
      '最新のﾌｧｲﾙを検索
      Do
       DTmp = PathDb_SetData + "\Mentenance\" + FTmp
       FTmp = Dir
      Loop While (FTmp <> "")
     End If
    End If
   End If
   'プログラムの実行
   If (DTmp <> "") Then
    'ﾒﾝﾃﾅﾝｽﾌﾟﾛｸﾞﾗﾑをｱｸﾃｨﾌﾞにする。
    AppActivate AppIdOld
    'ﾒﾝﾃﾅﾝｽﾌﾟﾛｸﾞﾗﾑが起動していない場合は、再度起動させる
    If (Xer = False) Then
     'ﾒﾝﾃﾅﾝｽﾌﾟﾛｸﾞﾗﾑの実行
     Tmp = Shell(DTmp, vbNormalFocus)
     AppIdOld = Tmp
    End If
   End If
  Case 113
   'Ｆ２キー
  Case 114
   'Ｆ３キー
  Case 115
   'AutoRedraw = Trueにすると、自動的に再描画されます。グラフィックスとテキストは、画面に表示されるだけでなく、
   '同時にメモリ イメージとしても保持されます
   'Status_Display.AutoRedraw = True
   'DoEvents
   'Ｆ４キー
   MainFormSetFocusReq = False
   Form_SqDebug.Show
   Form_SqDebug.ZOrder
   SqDebugReq = True
   'デバック画面の初期化
   Ret = SqDebugStatusDisp(OpcInf, "", "", "", 0)
  Case 116
   'Ｆ５キー
  Case 121
   'Ｆ１０キー
   i = MsgBox("Shut Down RunningTestSystem", vbQuestion, "Message Box - RunningTestSystem")
   Unload Me
  Case Else
   '特に何もしない
 End Select
EXXD:
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Sub

'エラー処理ルーチン
Ers_Status_Display_KeyUp:
 Xer = False
 Resume Next

End Sub
Private Sub Text_KeyInp_Change()
'*************************************************
'機能説明：Text_KeyInpのChangeｲﾍﾞﾝﾄ処理
'種類　　：ｻﾌﾞﾙｰﾁﾝ
'引数　　：無
'戻り値　：無
'*************************************************

'*************************************************
'function illustration：change for Text_Key_Inp
'type　　             ：subroutine
'parameter            ：nothing
'return　             ：nothing
'*************************************************
 
 '入力ﾃﾞｰﾀの表示
 'KeyboardFormでは、Textｵﾌﾞｼﾞｪｸﾄに限定しているので、一旦、
 'Text_KeyInpで受けて、表示用としてLabel_KeyInpに代入する。
 Label_KeyInp.Caption = Text_KeyInp.Text

End Sub
Private Sub Timer_DispTime_Timer()
'*************************************************
'機能説明：ﾌｫｰﾑ起動時の処理
'種類　　：ｻﾌﾞﾙｰﾁﾝ
'引数　　：無
'戻り値　：無
'*************************************************

'*************************************************
'function illustration：display timer sequence:1000ms
'type　　             ：subroutine
'parameter            ：nothing
'return　             ：nothing
'*************************************************

Dim TimeNowTmp As Long

 'ﾀｲﾏｰの無効設定
 Timer_DispTime.Enabled = False
 'エラー処理の設定
 On Error GoTo Ers
 'テスト中のみ検査時間を更新していく
 If (PlcInp.DoTest = True) Then
  '検査開始直後時、時間をﾘｾｯﾄする
  If (DoTestOld = False) Then
   '
   CheckTimes = 0
  End If
  '運転検査時間の算出
'20070710 検査時間算出処理の改善（検査時間が１時間以上の場合を正しく処理）
'  TimeNowTmp = CLng(Val(Mid$(Time$, 4, 2))) * 60& + CLng(Val(Mid$(Time$, 7, 2)))
'  CheckTimes = TimeNowTmp - StartTimeSec
'  If (CheckTimes < 0) Then
'   CheckTimes = CheckTimes + 3600&
'  End If
  CheckTimes = DateDiff("s", StartDateTime, Now)
  
  '折れ線ｸﾞﾗﾌの時間軸設定
  GraphCheckTimes = CheckTimes
 End If
 '運転中ﾌﾗｸﾞの保存
 DoTestOld = PlcInp.DoTest
EXXD:
 'エラー処理の解除
 On Error GoTo 0
 'ﾀｲﾏｰの有効設定
 Timer_DispTime.Enabled = True
 '終了
 Exit Sub

'エラー処理ルーチン
Ers:
 Resume Next

End Sub

Private Sub PowermeterSetting()
'*************************************************
'function illustration：Powermeter set
'type　　             ：subroutine
'parameter            ：nothing
'return　             ：nothing
'*************************************************

Dim i As Integer

 Powermeter(0) = 0

 Select Case PmSel.PmSelMetod
  
  Case 1    '電圧でパワーメータ選択
   For i = 1 To 9999
    Powermeter(i) = PmSel.PmSel_Vol(HataData(i).VoltFlg)
   Next i
  
  Case 2    'Jigでパワーメータ選択
   For i = 1 To 9999
    Powermeter(i) = PmSel.PmSel_Jig(HataData(i).PowerLine)
   Next i

  Case Else    'パワーメータ選択しない
   For i = 1 To 9999
    Powermeter(i) = 0
   Next i
 End Select

End Sub


