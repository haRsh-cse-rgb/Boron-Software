VERSION 5.00
Begin VB.Form graphopt 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Options for viweing Graphs...."
   ClientHeight    =   3195
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   PaletteMode     =   2  'Custom
   ScaleHeight     =   3195
   ScaleWidth      =   4680
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton Command2 
      Caption         =   "Cancel"
      Height          =   495
      Left            =   2760
      TabIndex        =   3
      Top             =   2400
      Width           =   1215
   End
   Begin VB.CommandButton Command1 
      Caption         =   "OK"
      Height          =   495
      Left            =   480
      TabIndex        =   2
      Top             =   2400
      Width           =   1095
   End
   Begin VB.OptionButton Option2 
      Caption         =   "Create Graphs"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   18
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   120
      TabIndex        =   1
      Top             =   1320
      Width           =   4095
   End
   Begin VB.OptionButton Option1 
      Caption         =   "Available Graphs"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   18
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   240
      TabIndex        =   0
      Top             =   360
      Width           =   3975
   End
End
Attribute VB_Name = "graphopt"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
If (Option1.Value = True) Then
Unload Me
Load frmopt1
frmopt1.Show
ElseIf (Option2.Value = True) Then
Unload Me
Load frmopt2
frmopt2.Show
Else
MsgBox "Please select an Option for Graphs!!", vbExclamation
End If
End Sub

Private Sub Command2_Click()
Unload Me
End Sub
