VERSION 5.00
Begin VB.Form KeyboardForm 
   Caption         =   "KeyInputMenu"
   ClientHeight    =   6525
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7185
   LinkTopic       =   "Form1"
   ScaleHeight     =   6525
   ScaleWidth      =   7185
   StartUpPosition =   3  'Windows の既定値
   Begin VB.Timer Timer1 
      Interval        =   100
      Left            =   600
      Top             =   1080
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H80000004&
      Height          =   5655
      Left            =   2880
      TabIndex        =   4
      Top             =   720
      Width           =   4215
      Begin VB.CommandButton Command_TenKey 
         BackColor       =   &H00C0C0FF&
         Caption         =   "0"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   24
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Index           =   0
         Left            =   240
         Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
         TabIndex        =   16
         Top             =   4560
         Width           =   855
      End
      Begin VB.CommandButton Command_TenKey 
         BackColor       =   &H00C0C0FF&
         Caption         =   "1"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   24
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Index           =   1
         Left            =   240
         Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
         TabIndex        =   15
         Top             =   3240
         Width           =   855
      End
      Begin VB.CommandButton Command_TenKey 
         BackColor       =   &H00C0C0FF&
         Caption         =   "2"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   24
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Index           =   2
         Left            =   1680
         Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
         TabIndex        =   14
         Top             =   3240
         Width           =   855
      End
      Begin VB.CommandButton Command_TenKey 
         BackColor       =   &H00C0C0FF&
         Caption         =   "3"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   24
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Index           =   3
         Left            =   3120
         Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
         TabIndex        =   13
         Top             =   3240
         Width           =   855
      End
      Begin VB.CommandButton Command_TenKey 
         BackColor       =   &H00C0C0FF&
         Caption         =   "4"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   24
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Index           =   4
         Left            =   240
         Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
         TabIndex        =   12
         Top             =   1800
         Width           =   855
      End
      Begin VB.CommandButton Command_TenKey 
         BackColor       =   &H00C0C0FF&
         Caption         =   "5"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   24
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Index           =   5
         Left            =   1680
         Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
         TabIndex        =   11
         Top             =   1800
         Width           =   855
      End
      Begin VB.CommandButton Command_TenKey 
         BackColor       =   &H00C0C0FF&
         Caption         =   "6"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   24
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Index           =   6
         Left            =   3120
         Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
         TabIndex        =   10
         Top             =   1800
         Width           =   855
      End
      Begin VB.CommandButton Command_TenKey 
         BackColor       =   &H00C0C0FF&
         Caption         =   "7"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   24
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Index           =   7
         Left            =   240
         Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
         TabIndex        =   9
         Top             =   360
         Width           =   855
      End
      Begin VB.CommandButton Command_TenKey 
         BackColor       =   &H00C0C0FF&
         Caption         =   "8"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   24
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Index           =   8
         Left            =   1680
         MaskColor       =   &H8000000F&
         Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
         TabIndex        =   8
         Top             =   360
         Width           =   855
      End
      Begin VB.CommandButton Command_TenKey 
         BackColor       =   &H00C0C0FF&
         Caption         =   "9"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   24
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Index           =   9
         Left            =   3120
         Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
         TabIndex        =   7
         Top             =   360
         Width           =   855
      End
      Begin VB.CommandButton Command_Dot 
         BackColor       =   &H00C0C0FF&
         Caption         =   "."
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Left            =   3120
         Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
         TabIndex        =   6
         Top             =   4560
         Width           =   855
      End
      Begin VB.CommandButton Command_Mynace 
         BackColor       =   &H00C0C0FF&
         Caption         =   "-"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   2520
         Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
         TabIndex        =   5
         Top             =   3240
         Visible         =   0   'False
         Width           =   615
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00C0C0C0&
      Height          =   4815
      Left            =   2880
      TabIndex        =   17
      Top             =   840
      Visible         =   0   'False
      Width           =   3975
      Begin VB.CommandButton Command_MojiKey 
         BackColor       =   &H00C0E0FF&
         Caption         =   "A"
         Height          =   615
         Index           =   0
         Left            =   240
         Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
         TabIndex        =   43
         Top             =   240
         Width           =   615
      End
      Begin VB.CommandButton Command_MojiKey 
         BackColor       =   &H00C0E0FF&
         Caption         =   "B"
         Height          =   615
         Index           =   1
         Left            =   960
         Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
         TabIndex        =   42
         Top             =   240
         Width           =   615
      End
      Begin VB.CommandButton Command_MojiKey 
         BackColor       =   &H00C0E0FF&
         Caption         =   "C"
         Height          =   615
         Index           =   2
         Left            =   1680
         Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
         TabIndex        =   41
         Top             =   240
         Width           =   615
      End
      Begin VB.CommandButton Command_MojiKey 
         BackColor       =   &H00C0E0FF&
         Caption         =   "D"
         Height          =   615
         Index           =   3
         Left            =   2400
         Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
         TabIndex        =   40
         Top             =   240
         Width           =   615
      End
      Begin VB.CommandButton Command_MojiKey 
         BackColor       =   &H00C0E0FF&
         Caption         =   "E"
         Height          =   615
         Index           =   4
         Left            =   3120
         Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
         TabIndex        =   39
         Top             =   240
         Width           =   615
      End
      Begin VB.CommandButton Command_MojiKey 
         BackColor       =   &H00C0E0FF&
         Caption         =   "F"
         Height          =   615
         Index           =   5
         Left            =   240
         Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
         TabIndex        =   38
         Top             =   960
         Width           =   615
      End
      Begin VB.CommandButton Command_MojiKey 
         BackColor       =   &H00C0E0FF&
         Caption         =   "G"
         Height          =   615
         Index           =   6
         Left            =   960
         Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
         TabIndex        =   37
         Top             =   960
         Width           =   615
      End
      Begin VB.CommandButton Command_MojiKey 
         BackColor       =   &H00C0E0FF&
         Caption         =   "H"
         Height          =   615
         Index           =   7
         Left            =   1680
         Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
         TabIndex        =   36
         Top             =   960
         Width           =   615
      End
      Begin VB.CommandButton Command_MojiKey 
         BackColor       =   &H00C0E0FF&
         Caption         =   "I"
         Height          =   615
         Index           =   8
         Left            =   2400
         Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
         TabIndex        =   35
         Top             =   960
         Width           =   615
      End
      Begin VB.CommandButton Command_MojiKey 
         BackColor       =   &H00C0E0FF&
         Caption         =   "J"
         Height          =   615
         Index           =   9
         Left            =   3120
         Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
         TabIndex        =   34
         Top             =   960
         Width           =   615
      End
      Begin VB.CommandButton Command_MojiKey 
         BackColor       =   &H00C0E0FF&
         Caption         =   "K"
         Height          =   615
         Index           =   10
         Left            =   240
         Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
         TabIndex        =   33
         Top             =   1680
         Width           =   615
      End
      Begin VB.CommandButton Command_MojiKey 
         BackColor       =   &H00C0E0FF&
         Caption         =   "L"
         Height          =   615
         Index           =   11
         Left            =   960
         Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
         TabIndex        =   32
         Top             =   1680
         Width           =   615
      End
      Begin VB.CommandButton Command_MojiKey 
         BackColor       =   &H00C0E0FF&
         Caption         =   "M"
         Height          =   615
         Index           =   12
         Left            =   1680
         Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
         TabIndex        =   31
         Top             =   1680
         Width           =   615
      End
      Begin VB.CommandButton Command_MojiKey 
         BackColor       =   &H00C0E0FF&
         Caption         =   "N"
         Height          =   615
         Index           =   13
         Left            =   2400
         Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
         TabIndex        =   30
         Top             =   1680
         Width           =   615
      End
      Begin VB.CommandButton Command_MojiKey 
         BackColor       =   &H00C0E0FF&
         Caption         =   "O"
         Height          =   615
         Index           =   14
         Left            =   240
         Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
         TabIndex        =   29
         Top             =   2400
         Width           =   615
      End
      Begin VB.CommandButton Command_MojiKey 
         BackColor       =   &H00C0E0FF&
         Caption         =   "P"
         Height          =   615
         Index           =   15
         Left            =   960
         Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
         TabIndex        =   28
         Top             =   2400
         Width           =   615
      End
      Begin VB.CommandButton Command_MojiKey 
         BackColor       =   &H00C0E0FF&
         Caption         =   "Q"
         Height          =   615
         Index           =   16
         Left            =   1680
         Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
         TabIndex        =   27
         Top             =   2400
         Width           =   615
      End
      Begin VB.CommandButton Command_MojiKey 
         BackColor       =   &H00C0E0FF&
         Caption         =   "R"
         Height          =   615
         Index           =   17
         Left            =   2400
         Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
         TabIndex        =   26
         Top             =   2400
         Width           =   615
      End
      Begin VB.CommandButton Command_MojiKey 
         BackColor       =   &H00C0E0FF&
         Caption         =   "S"
         Height          =   615
         Index           =   18
         Left            =   3120
         Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
         TabIndex        =   25
         Top             =   2400
         Width           =   615
      End
      Begin VB.CommandButton Command_MojiKey 
         BackColor       =   &H00C0E0FF&
         Caption         =   "T"
         Height          =   615
         Index           =   19
         Left            =   240
         Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
         TabIndex        =   24
         Top             =   3120
         Width           =   615
      End
      Begin VB.CommandButton Command_MojiKey 
         BackColor       =   &H00C0E0FF&
         Caption         =   "U"
         Height          =   615
         Index           =   20
         Left            =   960
         Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
         TabIndex        =   23
         Top             =   3120
         Width           =   615
      End
      Begin VB.CommandButton Command_MojiKey 
         BackColor       =   &H00C0E0FF&
         Caption         =   "V"
         Height          =   615
         Index           =   21
         Left            =   1680
         Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
         TabIndex        =   22
         Top             =   3120
         Width           =   615
      End
      Begin VB.CommandButton Command_MojiKey 
         BackColor       =   &H00C0E0FF&
         Caption         =   "W"
         Height          =   615
         Index           =   22
         Left            =   2400
         Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
         TabIndex        =   21
         Top             =   3120
         Width           =   615
      End
      Begin VB.CommandButton Command_MojiKey 
         BackColor       =   &H00C0E0FF&
         Caption         =   "X"
         Height          =   615
         Index           =   23
         Left            =   3120
         Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
         TabIndex        =   20
         Top             =   3120
         Width           =   615
      End
      Begin VB.CommandButton Command_MojiKey 
         BackColor       =   &H00C0E0FF&
         Caption         =   "Y"
         Height          =   615
         Index           =   24
         Left            =   240
         Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
         TabIndex        =   19
         Top             =   3840
         Width           =   615
      End
      Begin VB.CommandButton Command_MojiKey 
         BackColor       =   &H00C0E0FF&
         Caption         =   "Z"
         Height          =   615
         Index           =   25
         Left            =   960
         Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
         TabIndex        =   18
         Top             =   3840
         Width           =   615
      End
   End
   Begin VB.CommandButton Command2 
      BackColor       =   &H00FF8080&
      Caption         =   "BS"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   120
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   3
      Top             =   3000
      Width           =   1215
   End
   Begin VB.TextBox Text_InpVal 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   27.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   120
      MaxLength       =   15
      TabIndex        =   2
      Top             =   120
      Width           =   6975
   End
   Begin VB.CommandButton Command3 
      BackColor       =   &H000080FF&
      Caption         =   "Enter"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1455
      Left            =   120
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   1
      Top             =   4920
      Width           =   1215
   End
   Begin VB.CommandButton Command4 
      BackColor       =   &H00FF8080&
      Caption         =   "CLS"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   120
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   0
      Top             =   1800
      Width           =   1215
   End
End
Attribute VB_Name = "KeyboardForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command_Dot_Click()
'*************************************************
'機能説明：FIXキーを押した場合
'種類　　：ｻﾌﾞﾙｰﾁﾝ
'引数　　：無
'戻り値　：無
'*************************************************
 
'*************************************************
'function illustration：dot(.) key click
'type　　             ：subroutine
'parameter            ：nothing
'return　             ：nothing
'*************************************************
 
 '小数点(.)を追加する
 Text_InpVal.Text = Trim(Text_InpVal.Text) + "."

End Sub

Private Sub Command_MojiKey_Click(Index As Integer)
'*************************************************
'機能説明：FIXキーを押した場合
'種類　　：ｻﾌﾞﾙｰﾁﾝ
'引数　　：無
'戻り値　：無
'*************************************************

'*************************************************
'function illustration：alphabet key click(Now no use)
'type　　             ：subroutine
'parameter            ：index(alphabet key)
'return　             ：nothing
'*************************************************

Dim i As Integer

 '文字Aのｱｽｷｰｺｰﾄﾞ=65
 i = 65 + Index
 'A～Zのいずれかを文字を追加
 Text_InpVal.Text = Trim(Text_InpVal.Text) + Chr$(i)

End Sub
Private Sub Command_Mynace_Click()
'*************************************************
'機能説明：マイナス(-)キーを押した場合
'種類　　：ｻﾌﾞﾙｰﾁﾝ
'引数　　：無
'戻り値　：無
'*************************************************

'*************************************************
'function illustration：minus(-) key click
'type　　             ：subroutine
'parameter            ：nothing
'return　             ：nothing
'*************************************************
 
 'マイナス記号を追加する
 Text_InpVal.Text = Trim(Text_InpVal.Text) + "-"

End Sub
Private Sub Command_TenKey_Click(Index As Integer)
'*************************************************
'機能説明：FIXキーを押した場合
'種類　　：ｻﾌﾞﾙｰﾁﾝ
'引数　　：無
'戻り値　：無
'*************************************************
 
'*************************************************
'function illustration：ten key click
'type　　             ：subroutine
'parameter            ：index
'return　             ：nothing
'*************************************************
 
 '0～9のいずれかをを追加する
 Text_InpVal.Text = Trim(Text_InpVal.Text) + Trim(Str(Index))

End Sub
Private Sub Command2_Click()
'*************************************************
'機能説明：BackSpaceキーを押した場合
'種類　　：ｻﾌﾞﾙｰﾁﾝ
'引数　　：無
'戻り値　：無
'*************************************************

'*************************************************
'function illustration：backspace key click
'type　　             ：subroutine
'parameter            ：nothing
'return　             ：nothing
'*************************************************

Dim i As Integer

 '文字列のﾃﾞｰﾀ長を算出
 i = Len(Text_InpVal.Text)
 '最後尾の１文字を消去する
 If (i > 1) Then
  Text_InpVal.Text = Left$(Trim(Text_InpVal.Text), i - 1)
 Else
  Text_InpVal.Text = ""
 End If
 
End Sub
Private Sub Command3_Click()
'*************************************************
'機能説明：Enterキーを押した場合
'種類　　：ｻﾌﾞﾙｰﾁﾝ
'引数　　：無
'戻り値　：無
'*************************************************

'*************************************************
'function illustration：enter key click
'type　　             ：subroutine
'parameter            ：nothing
'return　             ：nothing
'*************************************************
 '入力値の出力
 'If (OutPutValIndex >= 0) Then
 ' OutPutValObject(OutPutValIndex).Text = Text_InpVal.Text
 'Else
 ' OutPutValObject.Text = Text_InpVal.Text
 'End If
 '入力欄のﾘｾｯﾄ
 'Text_InpVal.Text = ""
 'ﾌｫｰﾑをｱﾝﾛｰﾄﾞする
 
 If Trim(Text_InpVal.Text) = "" Then
  Data_TBL(41) = 0
  DTB_TMP(141) = 0
 Else
  Data_TBL(41) = CSng(Text_InpVal.Text)
  DTB_TMP(141) = CSng(Text_InpVal.Text)
 End If

 Data_TBL(40) = 0
 DTB_TMP(140) = 0
 Unload Me
 'Set OutPutValObject = Nothing

End Sub
Private Sub Command4_Click()
'*************************************************
'機能説明：CLSキーを押した場合
'種類　　：ｻﾌﾞﾙｰﾁﾝ
'引数　　：無
'戻り値　：無
'*************************************************

'*************************************************
'function illustration：CLS key click
'type　　             ：subroutine
'parameter            ：nothing
'return　             ：nothing
'*************************************************
 
 '全ての文字を消去する
 Text_InpVal.Text = ""

End Sub
Private Sub Form_Load()
'*************************************************
'機能説明：Loadイベントの処理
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
 
 'ﾌｫｰﾑの移動
 KeyboardForm.Move 100, 100
 '入力値のﾘｾｯﾄ
 'If (OutPutValIndex >= 0) Then
 ' OutPutValObject(OutPutValIndex).Text = ""
 'Else
 ' OutPutValObject.Text = ""
 'End If

 KeyboardForm.Show
 Text_InpVal.SetFocus

End Sub

Private Sub Text_InpVal_KeyDown(KeyCode As Integer, Shift As Integer)

'*************************************************
'function illustration：key down sequence for Text_InpVal
'type　　             ：subroutine
'parameter            ：Keycode,Shift(key input)
'return　             ：nothing
'*************************************************
 
 If KeyCode = vbKeyReturn Then
  Command3_Click
 End If

End Sub

Private Sub Timer1_Timer()

'*************************************************
'function illustration：calculator display end sequence
'type　　             ：subroutine
'parameter            ：nothing
'return　             ：nothing
'*************************************************
 
 If Data_TBL(40) = 0 Then
  Data_TBL(40) = 0
  DTB_TMP(140) = 0
  Data_TBL(41) = 0
  DTB_TMP(141) = 0
  Unload Me
 End If

End Sub
