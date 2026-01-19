VERSION 5.00
Begin VB.Form frmopt2 
   BackColor       =   &H00808000&
   Caption         =   "Form3"
   ClientHeight    =   3855
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6615
   LinkTopic       =   "Form3"
   ScaleHeight     =   3855
   ScaleWidth      =   6615
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command2 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Cancel"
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
      Left            =   3720
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   3240
      Width           =   1575
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "OK"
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
      Left            =   720
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   3240
      Width           =   1575
   End
   Begin VB.OptionButton Option4 
      BackColor       =   &H00808000&
      Caption         =   "Fraction reacted Vs Radius/Angle"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   960
      TabIndex        =   4
      Top             =   2640
      Width           =   5535
   End
   Begin VB.OptionButton Option3 
      BackColor       =   &H00808000&
      Caption         =   "Fraction reacted Vs Time"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   960
      TabIndex        =   3
      Top             =   2040
      Width           =   3135
   End
   Begin VB.OptionButton Option2 
      BackColor       =   &H00808000&
      Caption         =   "Temperature Vs Radius/Angle"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   960
      TabIndex        =   2
      Top             =   1320
      Width           =   5415
   End
   Begin VB.OptionButton Option1 
      BackColor       =   &H00808000&
      Caption         =   "Temperature Vs Time "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   960
      TabIndex        =   1
      Top             =   720
      Width           =   2775
   End
   Begin VB.Label Label3 
      BackColor       =   &H00808000&
      Caption         =   "(view core,periphery,middle,end)"
      Height          =   495
      Left            =   4080
      TabIndex        =   6
      Top             =   2160
      Width           =   2775
   End
   Begin VB.Label Label2 
      BackColor       =   &H00808000&
      Caption         =   "(view core,periphery,middle,end)"
      Height          =   495
      Left            =   3960
      TabIndex        =   5
      Top             =   840
      Width           =   2895
   End
   Begin VB.Label Label1 
      BackColor       =   &H00808000&
      Caption         =   "Graphs for both theoretical and experimental datas:-"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   6615
   End
End
Attribute VB_Name = "frmopt2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
If (Option1.Value = True) Then
graexpi = 1
gratype = 1
fractu = 0
'Unload Me
Load Form2
Form2.Show
ElseIf (Option2.Value = True) Then
graexpi = 2
gratype = 6
fractu = 0
'Unload Me
Load Form2
Form2.Show
ElseIf (Option3.Value = True) Then
graexpi = 3
gratype = 1
fractu = 1
'Unload Me
Load Form2
Form2.Show
ElseIf (Option4.Value = True) Then
graexpi = 4
gratype = 6
fractu = 1
'Unload Me
Load Form2
Form2.Show
Else
MsgBox "Graph type not selected!", vbExclamation
fractu = 0
End If
End Sub

Private Sub Command2_Click()
Unload Me
End Sub
