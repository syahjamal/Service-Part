VERSION 5.00
Begin VB.Form Form_SqDebug 
   Caption         =   "DebugSequenceForm  Ver3.5-071222"
   ClientHeight    =   11010
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   15240
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   11010
   ScaleWidth      =   15240
   StartUpPosition =   2  '画面の中央
   WindowState     =   2  '最大化
   Begin VB.Frame Frame1 
      BackColor       =   &H80000004&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   10215
      Left            =   120
      TabIndex        =   94
      Top             =   0
      Width           =   7695
      Begin VB.PictureBox Picture1 
         AutoSize        =   -1  'True
         Height          =   615
         Left            =   0
         ScaleHeight     =   555
         ScaleWidth      =   75
         TabIndex        =   100
         Top             =   7200
         Visible         =   0   'False
         Width           =   135
      End
      Begin VB.TextBox Text_SndD 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   240
         TabIndex        =   99
         Top             =   1440
         Width           =   7215
      End
      Begin VB.TextBox Text_RcvD 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   240
         TabIndex        =   98
         Top             =   2160
         Width           =   7215
      End
      Begin VB.TextBox Text_CmpD 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   240
         TabIndex        =   97
         Top             =   2520
         Width           =   7215
      End
      Begin VB.PictureBox Picture2 
         AutoSize        =   -1  'True
         Height          =   615
         Left            =   0
         ScaleHeight     =   555
         ScaleWidth      =   75
         TabIndex        =   96
         Top             =   8160
         Visible         =   0   'False
         Width           =   135
      End
      Begin VB.PictureBox Picture3 
         AutoSize        =   -1  'True
         Height          =   615
         Left            =   240
         ScaleHeight     =   555
         ScaleWidth      =   7155
         TabIndex        =   95
         Top             =   9120
         Width           =   7215
      End
      Begin VB.Label Label_Checker 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0C0C0&
         BorderStyle     =   1  '実線
         Caption         =   "QA"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   6
         Left            =   6600
         TabIndex        =   173
         Top             =   840
         Width           =   855
      End
      Begin VB.Label Label_Checker 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0C0C0&
         BorderStyle     =   1  '実線
         Caption         =   "NewSky"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   5
         Left            =   5760
         TabIndex        =   172
         Top             =   840
         Width           =   855
      End
      Begin VB.Label Label_Checker 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0C0C0&
         BorderStyle     =   1  '実線
         Caption         =   "SP"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   4
         Left            =   4920
         TabIndex        =   171
         Top             =   840
         Width           =   855
      End
      Begin VB.Label Label_Checker 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0C0C0&
         BorderStyle     =   1  '実線
         Caption         =   "EX4"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   3
         Left            =   4080
         TabIndex        =   170
         Top             =   840
         Width           =   855
      End
      Begin VB.Label Label_Checker 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0C0C0&
         BorderStyle     =   1  '実線
         Caption         =   "Relay"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   2
         Left            =   3240
         TabIndex        =   169
         Top             =   840
         Width           =   855
      End
      Begin VB.Label Label_Checker 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0C0C0&
         BorderStyle     =   1  '実線
         Caption         =   "63Sky"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   1
         Left            =   2400
         TabIndex        =   168
         Top             =   840
         Width           =   855
      End
      Begin VB.Label Label_Checker 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0C0C0&
         BorderStyle     =   1  '実線
         Caption         =   "Parallel"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   0
         Left            =   1560
         TabIndex        =   167
         Top             =   840
         Width           =   855
      End
      Begin VB.Label Label_Item 
         Alignment       =   2  '中央揃え
         BackColor       =   &H0000C000&
         BorderStyle     =   1  '実線
         Caption         =   "ErrCd"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   22
         Left            =   2040
         TabIndex        =   166
         Top             =   3960
         Width           =   735
      End
      Begin VB.Label Label_Item 
         Alignment       =   2  '中央揃え
         BackColor       =   &H0000C000&
         BorderStyle     =   1  '実線
         Caption         =   "Mode"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   21
         Left            =   1200
         TabIndex        =   165
         Top             =   3960
         Width           =   735
      End
      Begin VB.Label Label_Err 
         Alignment       =   2  '中央揃え
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   2040
         TabIndex        =   164
         Top             =   4200
         Width           =   735
      End
      Begin VB.Label Label_Mode 
         Alignment       =   2  '中央揃え
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1200
         TabIndex        =   163
         Top             =   4200
         Width           =   735
      End
      Begin VB.Label Label_Power 
         Alignment       =   2  '中央揃え
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   240
         TabIndex        =   162
         Top             =   3360
         Width           =   735
      End
      Begin VB.Label Label_SqDgTitle 
         AutoSize        =   -1  'True
         BackStyle       =   0  '透明
         Caption         =   "Snd Data"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Index           =   1
         Left            =   240
         TabIndex        =   161
         Top             =   1200
         Width           =   990
      End
      Begin VB.Label Label_SqDgTitle 
         AutoSize        =   -1  'True
         BackStyle       =   0  '透明
         Caption         =   "Compare Rcv Data"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Index           =   2
         Left            =   240
         TabIndex        =   160
         Top             =   1920
         Width           =   2010
      End
      Begin VB.Label Label_Item 
         Alignment       =   2  '中央揃え
         BackColor       =   &H0000C000&
         BorderStyle     =   1  '実線
         Caption         =   "Power"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   20
         Left            =   240
         TabIndex        =   159
         Top             =   3120
         Width           =   735
      End
      Begin VB.Label Label_BpLeq 
         Alignment       =   2  '中央揃え
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   2040
         TabIndex        =   158
         Top             =   3360
         Width           =   735
      End
      Begin VB.Label Label_BpGas 
         Alignment       =   2  '中央揃え
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1200
         TabIndex        =   157
         Top             =   3360
         Width           =   735
      End
      Begin VB.Label Label_Item 
         Alignment       =   2  '中央揃え
         BackColor       =   &H0000C000&
         BorderStyle     =   1  '実線
         Caption         =   "BpLeq"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   19
         Left            =   2040
         TabIndex        =   156
         Top             =   3120
         Width           =   735
      End
      Begin VB.Label Label_Item 
         Alignment       =   2  '中央揃え
         BackColor       =   &H0000C000&
         BorderStyle     =   1  '実線
         Caption         =   "BpGas"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   18
         Left            =   1200
         TabIndex        =   155
         Top             =   3120
         Width           =   735
      End
      Begin VB.Label Label_Number 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFC0&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   240
         TabIndex        =   154
         Top             =   720
         Width           =   975
      End
      Begin VB.Label Label_SqDgTitle 
         AutoSize        =   -1  'True
         BackStyle       =   0  '透明
         Caption         =   "Debuger For SequenceData"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Index           =   0
         Left            =   2040
         TabIndex        =   153
         Top             =   240
         Width           =   4185
      End
      Begin VB.Label Label_Val 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   36
         Left            =   6720
         TabIndex        =   152
         Top             =   6000
         Width           =   735
      End
      Begin VB.Label Label_Val 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   35
         Left            =   6000
         TabIndex        =   151
         Top             =   6000
         Width           =   735
      End
      Begin VB.Label Label_Val 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   34
         Left            =   5280
         TabIndex        =   150
         Top             =   6000
         Width           =   735
      End
      Begin VB.Label Label_Val 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   33
         Left            =   4440
         TabIndex        =   149
         Top             =   6000
         Width           =   735
      End
      Begin VB.Label Label_Val 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   32
         Left            =   3720
         TabIndex        =   148
         Top             =   6000
         Width           =   735
      End
      Begin VB.Label Label_Val 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   31
         Left            =   3000
         TabIndex        =   147
         Top             =   6000
         Width           =   735
      End
      Begin VB.Label Label_Value 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   31
         Left            =   3000
         TabIndex        =   146
         Top             =   6360
         Width           =   735
      End
      Begin VB.Label Label_Item 
         Alignment       =   2  '中央揃え
         BackColor       =   &H0000C000&
         BorderStyle     =   1  '実線
         Caption         =   "If <"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   17
         Left            =   6720
         TabIndex        =   145
         Top             =   5760
         Width           =   735
      End
      Begin VB.Label Label_Item 
         Alignment       =   2  '中央揃え
         BackColor       =   &H0000C000&
         BorderStyle     =   1  '実線
         Caption         =   "If ="
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   16
         Left            =   6000
         TabIndex        =   144
         Top             =   5760
         Width           =   735
      End
      Begin VB.Label Label_Item 
         Alignment       =   2  '中央揃え
         BackColor       =   &H0000C000&
         BorderStyle     =   1  '実線
         Caption         =   "If >"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   15
         Left            =   5280
         TabIndex        =   143
         Top             =   5760
         Width           =   735
      End
      Begin VB.Label Label_Item 
         Alignment       =   2  '中央揃え
         BackColor       =   &H0000C000&
         BorderStyle     =   1  '実線
         Caption         =   "C3"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   14
         Left            =   4440
         TabIndex        =   142
         Top             =   5760
         Width           =   735
      End
      Begin VB.Label Label_Item 
         Alignment       =   2  '中央揃え
         BackColor       =   &H0000C000&
         BorderStyle     =   1  '実線
         Caption         =   "B3"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   13
         Left            =   3720
         TabIndex        =   141
         Top             =   5760
         Width           =   735
      End
      Begin VB.Label Label_Item 
         Alignment       =   2  '中央揃え
         BackColor       =   &H0000C000&
         BorderStyle     =   1  '実線
         Caption         =   "A3"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   12
         Left            =   3000
         TabIndex        =   140
         Top             =   5760
         Width           =   735
      End
      Begin VB.Label Label_Val 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   26
         Left            =   6720
         TabIndex        =   139
         Top             =   4680
         Width           =   735
      End
      Begin VB.Label Label_Val 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   25
         Left            =   6000
         TabIndex        =   138
         Top             =   4680
         Width           =   735
      End
      Begin VB.Label Label_Val 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   24
         Left            =   5280
         TabIndex        =   137
         Top             =   4680
         Width           =   735
      End
      Begin VB.Label Label_Val 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   23
         Left            =   4440
         TabIndex        =   136
         Top             =   4680
         Width           =   735
      End
      Begin VB.Label Label_Val 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   22
         Left            =   3720
         TabIndex        =   135
         Top             =   4680
         Width           =   735
      End
      Begin VB.Label Label_Val 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   21
         Left            =   3000
         TabIndex        =   134
         Top             =   4680
         Width           =   735
      End
      Begin VB.Label Label_Value 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   21
         Left            =   3000
         TabIndex        =   133
         Top             =   5040
         Width           =   735
      End
      Begin VB.Label Label_Item 
         Alignment       =   2  '中央揃え
         BackColor       =   &H0000C000&
         BorderStyle     =   1  '実線
         Caption         =   "If <"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   11
         Left            =   6720
         TabIndex        =   132
         Top             =   4440
         Width           =   735
      End
      Begin VB.Label Label_Item 
         Alignment       =   2  '中央揃え
         BackColor       =   &H0000C000&
         BorderStyle     =   1  '実線
         Caption         =   "If ="
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   10
         Left            =   6000
         TabIndex        =   131
         Top             =   4440
         Width           =   735
      End
      Begin VB.Label Label_Item 
         Alignment       =   2  '中央揃え
         BackColor       =   &H0000C000&
         BorderStyle     =   1  '実線
         Caption         =   "If >"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   9
         Left            =   5280
         TabIndex        =   130
         Top             =   4440
         Width           =   735
      End
      Begin VB.Label Label_Val 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   16
         Left            =   6720
         TabIndex        =   129
         Top             =   3360
         Width           =   735
      End
      Begin VB.Label Label_Val 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   15
         Left            =   6000
         TabIndex        =   128
         Top             =   3360
         Width           =   735
      End
      Begin VB.Label Label_Val 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   14
         Left            =   5280
         TabIndex        =   127
         Top             =   3360
         Width           =   735
      End
      Begin VB.Label Label_Val 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   13
         Left            =   4440
         TabIndex        =   126
         Top             =   3360
         Width           =   735
      End
      Begin VB.Label Label_Val 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   12
         Left            =   3720
         TabIndex        =   125
         Top             =   3360
         Width           =   735
      End
      Begin VB.Label Label_Item 
         Alignment       =   2  '中央揃え
         BackColor       =   &H0000C000&
         BorderStyle     =   1  '実線
         Caption         =   "C2"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   8
         Left            =   4440
         TabIndex        =   124
         Top             =   4440
         Width           =   735
      End
      Begin VB.Label Label_Item 
         Alignment       =   2  '中央揃え
         BackColor       =   &H0000C000&
         BorderStyle     =   1  '実線
         Caption         =   "B2"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   7
         Left            =   3720
         TabIndex        =   123
         Top             =   4440
         Width           =   735
      End
      Begin VB.Label Label_Item 
         Alignment       =   2  '中央揃え
         BackColor       =   &H0000C000&
         BorderStyle     =   1  '実線
         Caption         =   "A2"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   6
         Left            =   3000
         TabIndex        =   122
         Top             =   4440
         Width           =   735
      End
      Begin VB.Label Label_Item 
         Alignment       =   2  '中央揃え
         BackColor       =   &H0000C000&
         BorderStyle     =   1  '実線
         Caption         =   "If <"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   5
         Left            =   6720
         TabIndex        =   121
         Top             =   3120
         Width           =   735
      End
      Begin VB.Label Label_Item 
         Alignment       =   2  '中央揃え
         BackColor       =   &H0000C000&
         BorderStyle     =   1  '実線
         Caption         =   "If ="
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   4
         Left            =   6000
         TabIndex        =   120
         Top             =   3120
         Width           =   735
      End
      Begin VB.Label Label_Item 
         Alignment       =   2  '中央揃え
         BackColor       =   &H0000C000&
         BorderStyle     =   1  '実線
         Caption         =   "If  >"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   3
         Left            =   5280
         TabIndex        =   119
         Top             =   3120
         Width           =   735
      End
      Begin VB.Label Label_Item 
         Alignment       =   2  '中央揃え
         BackColor       =   &H0000C000&
         BorderStyle     =   1  '実線
         Caption         =   "C1"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   2
         Left            =   4440
         TabIndex        =   118
         Top             =   3120
         Width           =   735
      End
      Begin VB.Label Label_Item 
         Alignment       =   2  '中央揃え
         BackColor       =   &H0000C000&
         BorderStyle     =   1  '実線
         Caption         =   "B1"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   1
         Left            =   3720
         TabIndex        =   117
         Top             =   3120
         Width           =   735
      End
      Begin VB.Label Label_Val 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   11
         Left            =   3000
         TabIndex        =   116
         Top             =   3360
         Width           =   735
      End
      Begin VB.Label Label_Item 
         Alignment       =   2  '中央揃え
         BackColor       =   &H0000C000&
         BorderStyle     =   1  '実線
         Caption         =   "A1"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   0
         Left            =   3000
         TabIndex        =   115
         Top             =   3120
         Width           =   735
      End
      Begin VB.Label Label_Value 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   11
         Left            =   3000
         TabIndex        =   114
         Top             =   3720
         Width           =   735
      End
      Begin VB.Label Label_Value 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   13
         Left            =   4440
         TabIndex        =   113
         Top             =   3720
         Width           =   735
      End
      Begin VB.Label Label_Value 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   12
         Left            =   3720
         TabIndex        =   112
         Top             =   3720
         Width           =   735
      End
      Begin VB.Label Label_Value 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   22
         Left            =   3720
         TabIndex        =   111
         Top             =   5040
         Width           =   735
      End
      Begin VB.Label Label_Value 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   23
         Left            =   4440
         TabIndex        =   110
         Top             =   5040
         Width           =   735
      End
      Begin VB.Label Label_Value 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   32
         Left            =   3720
         TabIndex        =   109
         Top             =   6360
         Width           =   735
      End
      Begin VB.Label Label_Value 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   33
         Left            =   4440
         TabIndex        =   108
         Top             =   6360
         Width           =   735
      End
      Begin VB.Label Label_SqDgTitle 
         AutoSize        =   -1  'True
         BackStyle       =   0  '透明
         Caption         =   "Mode Comments"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Index           =   3
         Left            =   240
         TabIndex        =   107
         Top             =   6960
         Width           =   1935
      End
      Begin VB.Label Label_SqDgTitle 
         AutoSize        =   -1  'True
         BackStyle       =   0  '透明
         Caption         =   "Error Comments"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Index           =   4
         Left            =   240
         TabIndex        =   106
         Top             =   7920
         Width           =   1890
      End
      Begin VB.Label Label_Sagyo 
         Alignment       =   2  '中央揃え
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1200
         TabIndex        =   105
         Top             =   5040
         Width           =   735
      End
      Begin VB.Label Label_Item 
         Alignment       =   2  '中央揃え
         BackColor       =   &H0000C000&
         BorderStyle     =   1  '実線
         Caption         =   "Sagyo"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   23
         Left            =   1200
         TabIndex        =   104
         Top             =   4800
         Width           =   735
      End
      Begin VB.Label Label_SqDgTitle 
         AutoSize        =   -1  'True
         BackStyle       =   0  '透明
         Caption         =   "Sagyo Comments"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Index           =   5
         Left            =   240
         TabIndex        =   103
         Top             =   8850
         Width           =   2040
      End
      Begin VB.Label LblMode 
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   240
         TabIndex        =   102
         Top             =   7200
         Width           =   7215
      End
      Begin VB.Label LblError 
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   240
         TabIndex        =   101
         Top             =   8160
         Width           =   7215
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H80000004&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   10215
      Left            =   11520
      TabIndex        =   23
      Top             =   0
      Width           =   3615
      Begin VB.Label Label4 
         Alignment       =   2  '中央揃え
         BackColor       =   &H0000C000&
         BorderStyle     =   1  '実線
         Caption         =   "AD Bord"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   240
         TabIndex        =   93
         Top             =   360
         Width           =   1935
      End
      Begin VB.Label Label_ChNo 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFC0&
         BorderStyle     =   1  '実線
         Caption         =   "0Ch"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   92
         Top             =   600
         Width           =   855
      End
      Begin VB.Label Label_AdValue 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   0
         Left            =   1080
         TabIndex        =   91
         Top             =   600
         Width           =   1095
      End
      Begin VB.Label Label7 
         Alignment       =   2  '中央揃え
         BackColor       =   &H0000C000&
         BorderStyle     =   1  '実線
         Caption         =   "Product Inf"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   240
         TabIndex        =   90
         Top             =   4800
         Width           =   3015
      End
      Begin VB.Label Label_Sensor 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFC0&
         BorderStyle     =   1  '実線
         Caption         =   "Ta"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   89
         Top             =   5040
         Width           =   1335
      End
      Begin VB.Label Label_SenValue 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   0
         Left            =   1560
         TabIndex        =   88
         Top             =   5040
         Width           =   1695
      End
      Begin VB.Label Label_ChNo 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFC0&
         BorderStyle     =   1  '実線
         Caption         =   "1Ch"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   87
         Top             =   840
         Width           =   855
      End
      Begin VB.Label Label_AdValue 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   1
         Left            =   1080
         TabIndex        =   86
         Top             =   840
         Width           =   1095
      End
      Begin VB.Label Label_ChNo 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFC0&
         BorderStyle     =   1  '実線
         Caption         =   "2Ch"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   2
         Left            =   240
         TabIndex        =   85
         Top             =   1080
         Width           =   855
      End
      Begin VB.Label Label_AdValue 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   2
         Left            =   1080
         TabIndex        =   84
         Top             =   1080
         Width           =   1095
      End
      Begin VB.Label Label_ChNo 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFC0&
         BorderStyle     =   1  '実線
         Caption         =   "3Ch"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   3
         Left            =   240
         TabIndex        =   83
         Top             =   1320
         Width           =   855
      End
      Begin VB.Label Label_AdValue 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   3
         Left            =   1080
         TabIndex        =   82
         Top             =   1320
         Width           =   1095
      End
      Begin VB.Label Label_ChNo 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFC0&
         BorderStyle     =   1  '実線
         Caption         =   "4Ch"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   4
         Left            =   240
         TabIndex        =   81
         Top             =   1560
         Width           =   855
      End
      Begin VB.Label Label_AdValue 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   4
         Left            =   1080
         TabIndex        =   80
         Top             =   1560
         Width           =   1095
      End
      Begin VB.Label Label_ChNo 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFC0&
         BorderStyle     =   1  '実線
         Caption         =   "5Ch"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   5
         Left            =   240
         TabIndex        =   79
         Top             =   1800
         Width           =   855
      End
      Begin VB.Label Label_AdValue 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   5
         Left            =   1080
         TabIndex        =   78
         Top             =   1800
         Width           =   1095
      End
      Begin VB.Label Label_ChNo 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFC0&
         BorderStyle     =   1  '実線
         Caption         =   "6Ch"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   6
         Left            =   240
         TabIndex        =   77
         Top             =   2040
         Width           =   855
      End
      Begin VB.Label Label_AdValue 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   6
         Left            =   1080
         TabIndex        =   76
         Top             =   2040
         Width           =   1095
      End
      Begin VB.Label Label_ChNo 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFC0&
         BorderStyle     =   1  '実線
         Caption         =   "7Ch"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   7
         Left            =   240
         TabIndex        =   75
         Top             =   2280
         Width           =   855
      End
      Begin VB.Label Label_AdValue 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   7
         Left            =   1080
         TabIndex        =   74
         Top             =   2280
         Width           =   1095
      End
      Begin VB.Label Label_ChNo 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFC0&
         BorderStyle     =   1  '実線
         Caption         =   "8Ch"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   8
         Left            =   240
         TabIndex        =   73
         Top             =   2520
         Width           =   855
      End
      Begin VB.Label Label_AdValue 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   8
         Left            =   1080
         TabIndex        =   72
         Top             =   2520
         Width           =   1095
      End
      Begin VB.Label Label_ChNo 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFC0&
         BorderStyle     =   1  '実線
         Caption         =   "9Ch"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   9
         Left            =   240
         TabIndex        =   71
         Top             =   2760
         Width           =   855
      End
      Begin VB.Label Label_AdValue 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   9
         Left            =   1080
         TabIndex        =   70
         Top             =   2760
         Width           =   1095
      End
      Begin VB.Label Label_ChNo 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFC0&
         BorderStyle     =   1  '実線
         Caption         =   "10Ch"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   10
         Left            =   240
         TabIndex        =   69
         Top             =   3000
         Width           =   855
      End
      Begin VB.Label Label_AdValue 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   10
         Left            =   1080
         TabIndex        =   68
         Top             =   3000
         Width           =   1095
      End
      Begin VB.Label Label_ChNo 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFC0&
         BorderStyle     =   1  '実線
         Caption         =   "11Ch"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   11
         Left            =   240
         TabIndex        =   67
         Top             =   3240
         Width           =   855
      End
      Begin VB.Label Label_AdValue 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   11
         Left            =   1080
         TabIndex        =   66
         Top             =   3240
         Width           =   1095
      End
      Begin VB.Label Label_ChNo 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFC0&
         BorderStyle     =   1  '実線
         Caption         =   "12Ch"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   12
         Left            =   240
         TabIndex        =   65
         Top             =   3480
         Width           =   855
      End
      Begin VB.Label Label_AdValue 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   12
         Left            =   1080
         TabIndex        =   64
         Top             =   3480
         Width           =   1095
      End
      Begin VB.Label Label_ChNo 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFC0&
         BorderStyle     =   1  '実線
         Caption         =   "13Ch"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   13
         Left            =   240
         TabIndex        =   63
         Top             =   3720
         Width           =   855
      End
      Begin VB.Label Label_AdValue 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   13
         Left            =   1080
         TabIndex        =   62
         Top             =   3720
         Width           =   1095
      End
      Begin VB.Label Label_ChNo 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFC0&
         BorderStyle     =   1  '実線
         Caption         =   "14Ch"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   14
         Left            =   240
         TabIndex        =   61
         Top             =   3960
         Width           =   855
      End
      Begin VB.Label Label_AdValue 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   14
         Left            =   1080
         TabIndex        =   60
         Top             =   3960
         Width           =   1095
      End
      Begin VB.Label Label_ChNo 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFC0&
         BorderStyle     =   1  '実線
         Caption         =   "15Ch"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   15
         Left            =   240
         TabIndex        =   59
         Top             =   4200
         Width           =   855
      End
      Begin VB.Label Label_AdValue 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   15
         Left            =   1080
         TabIndex        =   58
         Top             =   4200
         Width           =   1095
      End
      Begin VB.Label Label_Sensor 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFC0&
         BorderStyle     =   1  '実線
         Caption         =   "Tb1"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   57
         Top             =   5280
         Width           =   1335
      End
      Begin VB.Label Label_SenValue 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   1
         Left            =   1560
         TabIndex        =   56
         Top             =   5280
         Width           =   1695
      End
      Begin VB.Label Label_Sensor 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFC0&
         BorderStyle     =   1  '実線
         Caption         =   "Tb2"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   2
         Left            =   240
         TabIndex        =   55
         Top             =   5520
         Width           =   1335
      End
      Begin VB.Label Label_SenValue 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   2
         Left            =   1560
         TabIndex        =   54
         Top             =   5520
         Width           =   1695
      End
      Begin VB.Label Label_Sensor 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFC0&
         BorderStyle     =   1  '実線
         Caption         =   "Tdi"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   3
         Left            =   240
         TabIndex        =   53
         Top             =   5760
         Width           =   1335
      End
      Begin VB.Label Label_SenValue 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   3
         Left            =   1560
         TabIndex        =   52
         Top             =   5760
         Width           =   1695
      End
      Begin VB.Label Label_Sensor 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFC0&
         BorderStyle     =   1  '実線
         Caption         =   "Tds1"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   4
         Left            =   240
         TabIndex        =   51
         Top             =   6000
         Width           =   1335
      End
      Begin VB.Label Label_SenValue 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   4
         Left            =   1560
         TabIndex        =   50
         Top             =   6000
         Width           =   1695
      End
      Begin VB.Label Label_Sensor 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFC0&
         BorderStyle     =   1  '実線
         Caption         =   "Tds2"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   5
         Left            =   240
         TabIndex        =   49
         Top             =   6240
         Width           =   1335
      End
      Begin VB.Label Label_SenValue 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   5
         Left            =   1560
         TabIndex        =   48
         Top             =   6240
         Width           =   1695
      End
      Begin VB.Label Label_Sensor 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFC0&
         BorderStyle     =   1  '実線
         Caption         =   "Ts"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   6
         Left            =   240
         TabIndex        =   47
         Top             =   6480
         Width           =   1335
      End
      Begin VB.Label Label_SenValue 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   6
         Left            =   1560
         TabIndex        =   46
         Top             =   6480
         Width           =   1695
      End
      Begin VB.Label Label_Sensor 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFC0&
         BorderStyle     =   1  '実線
         Caption         =   "Tsh"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   7
         Left            =   240
         TabIndex        =   45
         Top             =   6720
         Width           =   1335
      End
      Begin VB.Label Label_SenValue 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   7
         Left            =   1560
         TabIndex        =   44
         Top             =   6720
         Width           =   1695
      End
      Begin VB.Label Label_Sensor 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFC0&
         BorderStyle     =   1  '実線
         Caption         =   "To"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   8
         Left            =   240
         TabIndex        =   43
         Top             =   6960
         Width           =   1335
      End
      Begin VB.Label Label_SenValue 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   8
         Left            =   1560
         TabIndex        =   42
         Top             =   6960
         Width           =   1695
      End
      Begin VB.Label Label_Sensor 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFC0&
         BorderStyle     =   1  '実線
         Caption         =   "HighPrs(1)"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   9
         Left            =   240
         TabIndex        =   41
         Top             =   7200
         Width           =   1335
      End
      Begin VB.Label Label_SenValue 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   9
         Left            =   1560
         TabIndex        =   40
         Top             =   7200
         Width           =   1695
      End
      Begin VB.Label Label_Sensor 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFC0&
         BorderStyle     =   1  '実線
         Caption         =   "HighPrs(2)"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   10
         Left            =   240
         TabIndex        =   39
         Top             =   7440
         Width           =   1335
      End
      Begin VB.Label Label_SenValue 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   10
         Left            =   1560
         TabIndex        =   38
         Top             =   7440
         Width           =   1695
      End
      Begin VB.Label Label_Sensor 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFC0&
         BorderStyle     =   1  '実線
         Caption         =   "HighPrs(3)"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   11
         Left            =   240
         TabIndex        =   37
         Top             =   7680
         Width           =   1335
      End
      Begin VB.Label Label_SenValue 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   11
         Left            =   1560
         TabIndex        =   36
         Top             =   7680
         Width           =   1695
      End
      Begin VB.Label Label_Sensor 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFC0&
         BorderStyle     =   1  '実線
         Caption         =   "LowPrs"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   12
         Left            =   240
         TabIndex        =   35
         Top             =   7920
         Width           =   1335
      End
      Begin VB.Label Label_SenValue 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   12
         Left            =   1560
         TabIndex        =   34
         Top             =   7920
         Width           =   1695
      End
      Begin VB.Label Label_Sensor 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFC0&
         BorderStyle     =   1  '実線
         Caption         =   "Current(1)"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   13
         Left            =   240
         TabIndex        =   33
         Top             =   8160
         Width           =   1335
      End
      Begin VB.Label Label_SenValue 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   13
         Left            =   1560
         TabIndex        =   32
         Top             =   8160
         Width           =   1695
      End
      Begin VB.Label Label_Sensor 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFC0&
         BorderStyle     =   1  '実線
         Caption         =   "Current(2)"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   14
         Left            =   240
         TabIndex        =   31
         Top             =   8400
         Width           =   1335
      End
      Begin VB.Label Label_SenValue 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   14
         Left            =   1560
         TabIndex        =   30
         Top             =   8400
         Width           =   1695
      End
      Begin VB.Label Label_Sensor 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFC0&
         BorderStyle     =   1  '実線
         Caption         =   "Fan(1)"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   15
         Left            =   240
         TabIndex        =   29
         Top             =   8640
         Width           =   1335
      End
      Begin VB.Label Label_SenValue 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   15
         Left            =   1560
         TabIndex        =   28
         Top             =   8640
         Width           =   1695
      End
      Begin VB.Label Label_Sensor 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFC0&
         BorderStyle     =   1  '実線
         Caption         =   "Fan(2)"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   16
         Left            =   240
         TabIndex        =   27
         Top             =   8880
         Width           =   1335
      End
      Begin VB.Label Label_SenValue 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   16
         Left            =   1560
         TabIndex        =   26
         Top             =   8880
         Width           =   1695
      End
      Begin VB.Label Label_Sensor 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFC0&
         BorderStyle     =   1  '実線
         Caption         =   "MiconID"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   17
         Left            =   240
         TabIndex        =   25
         Top             =   9120
         Width           =   1335
      End
      Begin VB.Label Label_SenValue 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   17
         Left            =   1560
         TabIndex        =   24
         Top             =   9120
         Width           =   1695
      End
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H80000004&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   10215
      Left            =   7920
      TabIndex        =   0
      Top             =   0
      Width           =   3495
      Begin VB.Label Label_SysInfTitle 
         BackStyle       =   0  '透明
         Caption         =   "Soft Version"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   0
         Left            =   240
         TabIndex        =   22
         Top             =   360
         Width           =   1455
      End
      Begin VB.Label Label_SysInfTitle 
         BackStyle       =   0  '透明
         Caption         =   "Language"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   1
         Left            =   240
         TabIndex        =   21
         Top             =   720
         Width           =   1455
      End
      Begin VB.Label Label_SysInfTitle 
         BackStyle       =   0  '透明
         Caption         =   "Power"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   2
         Left            =   240
         TabIndex        =   20
         Top             =   1200
         Width           =   1455
      End
      Begin VB.Label Label_SysInfTitle 
         BackStyle       =   0  '透明
         Caption         =   "Current"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   3
         Left            =   240
         TabIndex        =   19
         Top             =   1560
         Width           =   1455
      End
      Begin VB.Label Label_SysInfTitle 
         BackStyle       =   0  '透明
         Caption         =   "ByPass"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   4
         Left            =   240
         TabIndex        =   18
         Top             =   1920
         Width           =   1455
      End
      Begin VB.Label Label_SysInfTitle 
         BackStyle       =   0  '透明
         Caption         =   "INJ"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   5
         Left            =   240
         TabIndex        =   17
         Top             =   2280
         Width           =   1455
      End
      Begin VB.Label Label_SysInfTitle 
         BackStyle       =   0  '透明
         Caption         =   "Temperature1"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   6
         Left            =   240
         TabIndex        =   16
         Top             =   2640
         Width           =   1455
      End
      Begin VB.Label Label_SysInfTitle 
         BackStyle       =   0  '透明
         Caption         =   "Temperature2"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   7
         Left            =   240
         TabIndex        =   15
         Top             =   3000
         Width           =   1455
      End
      Begin VB.Label Label_SysInfTitle 
         BackStyle       =   0  '透明
         Caption         =   "Temperature3"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   8
         Left            =   240
         TabIndex        =   14
         Top             =   3360
         Width           =   1455
      End
      Begin VB.Label Label_SysInfTitle 
         BackStyle       =   0  '透明
         Caption         =   "Temperature4"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   9
         Left            =   240
         TabIndex        =   13
         Top             =   3720
         Width           =   1455
      End
      Begin VB.Label Label_SysInfTitle 
         BackStyle       =   0  '透明
         Caption         =   "Temperature5"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   10
         Left            =   240
         TabIndex        =   12
         Top             =   4080
         Width           =   1455
      End
      Begin VB.Label Label_DeviceInf 
         Alignment       =   2  '中央揃え
         BackStyle       =   0  '透明
         BorderStyle     =   1  '実線
         Caption         =   "- - -"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   0
         Left            =   1920
         TabIndex        =   11
         Top             =   360
         Width           =   1335
      End
      Begin VB.Label Label_DeviceInf 
         Alignment       =   2  '中央揃え
         BackStyle       =   0  '透明
         BorderStyle     =   1  '実線
         Caption         =   "- - -"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   1
         Left            =   1920
         TabIndex        =   10
         Top             =   720
         Width           =   1335
      End
      Begin VB.Label Label_DeviceInf 
         Alignment       =   2  '中央揃え
         BackStyle       =   0  '透明
         BorderStyle     =   1  '実線
         Caption         =   "- - -"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   2
         Left            =   1920
         TabIndex        =   9
         Top             =   1200
         Width           =   975
      End
      Begin VB.Label Label_DeviceInf 
         Alignment       =   2  '中央揃え
         BackStyle       =   0  '透明
         BorderStyle     =   1  '実線
         Caption         =   "- - -"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   3
         Left            =   1920
         TabIndex        =   8
         Top             =   1560
         Width           =   975
      End
      Begin VB.Label Label_DeviceInf 
         Alignment       =   2  '中央揃え
         BackStyle       =   0  '透明
         BorderStyle     =   1  '実線
         Caption         =   "- - -"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   4
         Left            =   1920
         TabIndex        =   7
         Top             =   1920
         Width           =   975
      End
      Begin VB.Label Label_DeviceInf 
         Alignment       =   2  '中央揃え
         BackStyle       =   0  '透明
         BorderStyle     =   1  '実線
         Caption         =   "- - -"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   5
         Left            =   1920
         TabIndex        =   6
         Top             =   2280
         Width           =   975
      End
      Begin VB.Label Label_DeviceInf 
         Alignment       =   2  '中央揃え
         BackStyle       =   0  '透明
         BorderStyle     =   1  '実線
         Caption         =   "- - -"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   6
         Left            =   1920
         TabIndex        =   5
         Top             =   2640
         Width           =   975
      End
      Begin VB.Label Label_DeviceInf 
         Alignment       =   2  '中央揃え
         BackStyle       =   0  '透明
         BorderStyle     =   1  '実線
         Caption         =   "- - -"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   7
         Left            =   1920
         TabIndex        =   4
         Top             =   3000
         Width           =   975
      End
      Begin VB.Label Label_DeviceInf 
         Alignment       =   2  '中央揃え
         BackStyle       =   0  '透明
         BorderStyle     =   1  '実線
         Caption         =   "- - -"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   8
         Left            =   1920
         TabIndex        =   3
         Top             =   3360
         Width           =   975
      End
      Begin VB.Label Label_DeviceInf 
         Alignment       =   2  '中央揃え
         BackStyle       =   0  '透明
         BorderStyle     =   1  '実線
         Caption         =   "- - -"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   9
         Left            =   1920
         TabIndex        =   2
         Top             =   3720
         Width           =   975
      End
      Begin VB.Label Label_DeviceInf 
         Alignment       =   2  '中央揃え
         BackStyle       =   0  '透明
         BorderStyle     =   1  '実線
         Caption         =   "- - -"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   10
         Left            =   1920
         TabIndex        =   1
         Top             =   4080
         Width           =   975
      End
   End
End
Attribute VB_Name = "Form_SqDebug"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit                      'このステートメントを記述した場合、変数は、
                                     'Dim、Private、Public、ReDim、Static などの
                                     '各ステートメントで明示的に宣言する必要があります｡
                                     '宣言されていない変数名を使うと､コンパイル時にエラーが発生します｡

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
'*************************************************
'機能説明：ﾌｫｰﾑ起動時の処理
'種類　　：ｻﾌﾞﾙｰﾁﾝ
'引数　　：無
'戻り値　：無
'*************************************************

'*************************************************
'function illustration：form keyup sequence
'type　　             ：subroutine
'parameter            ：keyCode,Shift(keyInput)
'return　             ：nothing
'*************************************************
Dim Xer As Boolean

 '
 Select Case KeyCode
  Case 112
   'Ｆ１キー
  Case 113
   'Ｆ２キー
  Case 114
   'Ｆ３キー
  Case 115
   'Ｆ４キー
  Case 116
   'Ｆ５キー
   Unload Me
  Case Else
   '
 End Select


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
 'ﾌｫｰﾑを隠す
 'Form_SqDebug.Hide
 '
 SqDebugReq = True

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
Dim i As Integer

 '描画位置の設定
 'Form_SqDebug.Move 400, 400
 '背景色の初期化
 For i = 0 To 6
  Label_Checker(i).BackColor = &HC0C0C0
 Next i
 '選択されたﾁｪｯｶｰの色別
 i = CInt(Val(ModelBaseDB.ChekerFlg))
 If (i > 0) And (i <= 6) Then
  Label_Checker(i).BackColor = &HC000&
 End If

End Sub
Private Sub Form_Unload(Cancel As Integer)
'*************************************************
'機能説明：ﾌｫｰﾑ描画時の処理
'種類　　：ｻﾌﾞﾙｰﾁﾝ
'引数　　：無
'戻り値　：無
'*************************************************
 
'*************************************************
'function illustration：form end sequence
'type　　             ：subroutine
'parameter            ：Cancel(events)
'return　             ：nothing
'*************************************************
 SqDebugReq = False
 Unload Me
 'Set Form_SqDebug = Nothing

End Sub
Private Sub Label_Err_Change()
'*************************************************
'機能説明：画面メッセージの表示処理
'種類　　：ｻﾌﾞﾙｰﾁﾝ
'引数　　：無
'戻り値　：無
'*************************************************

'*************************************************
'function illustration：Change processing of screen message(Error)
'type　　             ：subroutine
'parameter            ：nothing
'return　             ：nothing
'*************************************************
Dim i As Integer
Dim MsgFileName As String
Dim ErrMsgNo As Integer
Dim Tmp As String

 'エラー処理の設定
 On Error GoTo Ers_Label_Err_Change
ErrMsgDisp:
 'ｴﾗｰｺﾒﾝﾄ
 If (CInt(Val(Label_Err.Caption)) > 0) Then
  ErrMsgNo = CInt(Val(Label_Err.Caption))
 Else
  ErrMsgNo = 0
 End If
 'ﾌｧｲﾙ名の指定
 'MsgFileName = PathDb_ErrMsg + "\E" + Format(ErrMsgNo, "000")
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
 'Tmp = Dir(MsgFileName)
 'If (Trim(Tmp) <> "") Then
  'ｴﾗｰﾒｯｾｰｼﾞの表示処理
 ' Picture2.Picture = LoadPicture(MsgFileName)
 'Else
  'ファイルが無い場合は、何も表示しない
 ' MsgFileName = PathDb_ErrMsg + "\E000.bmp"
 ' Picture2.Picture = LoadPicture(MsgFileName)
 'End If
  If ErrMsgNo <> 0 Then
   i = ErrMsgNo
   LblError.Caption = CmtDat(i).Error
  Else
   i = Step_Number
   If i <> 0 Then
    LblError.Caption = Sqdata(i).ErrComment
   Else
    LblError.Caption = ""
   End If
  End If

EXXD:
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Sub

'エラー処理ルーチン
Ers_Label_Err_Change:
 Resume Next

End Sub
Private Sub Label_Mode_Change()
'*************************************************
'機能説明：画面メッセージの表示処理
'種類　　：ｻﾌﾞﾙｰﾁﾝ
'引数　　：無
'戻り値　：無
'*************************************************

'*************************************************
'function illustration：Change processing of screen message(Mode)
'type　　             ：subroutine
'parameter            ：nothing
'return　             ：nothing
'*************************************************
Dim i As Integer
Dim MsgFileName As String
Dim ModeMsgNo As Integer
Dim Tmp As String

 'エラー処理の設定
 On Error GoTo Ers_Label_Mode_Change
ModeMsgDisp:
 'ﾓｰﾄﾞｺﾒﾝﾄ
 If (CInt(Val(Label_Mode.Caption)) > 0) Then
  ModeMsgNo = CInt(Val(Label_Mode.Caption))
 Else
  ModeMsgNo = 0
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
 'Tmp = Dir(MsgFileName)
 'If (Trim(Tmp) <> "") Then
  '検査項目の表示処理
 ' Picture1.Picture = LoadPicture(MsgFileName)
 'Else
 ' 'ファイルが無い場合は、何も表示しない
 ' MsgFileName = PathDb_KensaMsg + "\K000.bmp"
 ' Picture1.Picture = LoadPicture(MsgFileName)
 'End If
  
  'If ModeMsgNo <> 0 Then
  ' i = ModeMsgNo
  ' LblMode.Caption = CmtDat(i).Mode
  'Else
  ' i = Step_Number
  ' If i <> 0 Then
  '  LblMode.Caption = Sqdata(i).ModeComment
  ' Else
  '  LblMode.Caption = ""
  ' End If
  'End If

  i = Step_Number
  
  If Trim(Sqdata(i).ModeComment) <> "" Then
   LblMode.Caption = Sqdata(i).ModeComment
  Else
   If ModeMsgNo <> 0 Then
    i = ModeMsgNo
    LblMode.Caption = CmtDat(i).Mode
   Else
    LblMode.Caption = ""
   End If
  End If

EXXD:
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Sub

'エラー処理ルーチン
Ers_Label_Mode_Change:
 Resume Next

End Sub

Private Sub Label_Sagyo_Change()
'*************************************************
'機能説明：画面メッセージの表示処理
'種類　　：ｻﾌﾞﾙｰﾁﾝ
'引数　　：無
'戻り値　：無
'*************************************************

'*************************************************
'function illustration：Change processing of screen message(Sagyo)
'type　　             ：subroutine
'parameter            ：nothing
'return　             ：nothing
'*************************************************
Dim i As Integer
Dim MsgFileName As String
Dim SagyoMsgNo As Integer
Dim Tmp As String

 'エラー処理の設定
 On Error GoTo Ers_Label_Sagyo_Change
SagyoMsgDisp:
 'ﾓｰﾄﾞｺﾒﾝﾄ
 If (CInt(Val(Label_Sagyo.Caption)) > 0) Then
  SagyoMsgNo = CInt(Val(Label_Sagyo.Caption))
 Else
  SagyoMsgNo = 0
 End If
 'ﾌｧｲﾙ名の指定
 MsgFileName = PathDb_SystemMsg + "\PC" + Format(SagyoMsgNo, "000")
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
  Picture3.Picture = LoadPicture(MsgFileName)
 Else
  'ファイルが無い場合は、何も表示しない
  MsgFileName = PathDb_SystemMsg + "\PC_None.bmp"
  Picture.Picture = LoadPicture(MsgFileName)
 End If
EXXD:
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Sub

'エラー処理ルーチン
Ers_Label_Sagyo_Change:
 Resume Next

End Sub

