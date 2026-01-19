VERSION 5.00
Begin VB.Form usergra 
   BackColor       =   &H00808000&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Users input graph...."
   ClientHeight    =   3195
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4680
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3195
   ScaleWidth      =   4680
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command2 
      Caption         =   "Cancel"
      Height          =   495
      Left            =   2400
      TabIndex        =   8
      Top             =   2640
      Width           =   1215
   End
   Begin VB.CommandButton Command1 
      Caption         =   "OK"
      Height          =   495
      Left            =   480
      TabIndex        =   7
      Top             =   2640
      Width           =   1215
   End
   Begin VB.TextBox Text3 
      Height          =   315
      Left            =   3120
      TabIndex        =   4
      Top             =   2040
      Width           =   975
   End
   Begin VB.TextBox Text2 
      Height          =   375
      Left            =   3120
      TabIndex        =   3
      Top             =   1440
      Width           =   975
   End
   Begin VB.TextBox Text1 
      Height          =   375
      Left            =   3120
      TabIndex        =   2
      Top             =   840
      Width           =   975
   End
   Begin VB.Label Label4 
      BackColor       =   &H00808000&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   120
      TabIndex        =   6
      Top             =   1920
      Width           =   2655
   End
   Begin VB.Label Label3 
      BackColor       =   &H00808000&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   120
      TabIndex        =   5
      Top             =   1320
      Width           =   2775
   End
   Begin VB.Label Label2 
      BackColor       =   &H00808000&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   120
      TabIndex        =   1
      Top             =   720
      Width           =   2535
   End
   Begin VB.Label Label1 
      BackColor       =   &H00808000&
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   4335
   End
End
Attribute VB_Name = "usergra"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
Dim st1, st2, st3 As String
Dim kil As Integer
st1 = Text1.Text
st2 = Text2.Text
st3 = Text3.Text
If (st1 = "" Or st2 = "" Or st3 = "") Then
MsgBox "Provide input in all the boxes!", vbInformation
Else
si1 = CDbl(st1)
si2 = CDbl(st2)
si3 = CDbl(st3)
If (gratype = 5 And (si1 > 500 Or si2 > 500 Or si3 > 500)) Then
kil = 1
MsgBox "Entered value exceeds the specified limit,input again!", vbCritical
Else
kil = 0
Unload Me
Load Form2
Form2.Show
End If
If (kil = 0) Then
Unload Me
Load Form2
Form2.Show
End If
End If
End Sub

Private Sub Command2_Click()
Unload Me
End Sub

Private Sub Form_Load()
If (gratype = 2) Then
Label1.Caption = "Input various initial SiC contents(%age)"
Label2.Caption = "First value:"
Label3.Caption = "Second value:"
Label4.Caption = "Third value:"
ElseIf (gratype = 3) Then
Label1.Caption = "Input various initial Porosity values"
Label2.Caption = "First value:"
Label3.Caption = "Second value:"
Label4.Caption = "Third value:"
ElseIf (gratype = 4) Then
Label1.Caption = "Input various Power energy values(MWh)"
Label2.Caption = "First value:"
Label3.Caption = "Second value:"
Label4.Caption = "Third value:"
ElseIf (gratype = 5) Then
Label1.Caption = "Input various Grid values(max=500)"
Label2.Caption = "First value:"
Label3.Caption = "Second value:"
Label4.Caption = "Third value:"
Else
MsgBox "Select one of the options provided!", vbExclamation
End If
End Sub
