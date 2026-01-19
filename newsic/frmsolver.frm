VERSION 5.00
Begin VB.Form frmsolver 
   BackColor       =   &H00FFC0C0&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Computational variables..."
   ClientHeight    =   2790
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   3225
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2790
   ScaleWidth      =   3225
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
   Begin VB.TextBox Text1 
      Height          =   285
      Left            =   2280
      TabIndex        =   7
      Top             =   1080
      Width           =   615
   End
   Begin VB.CommandButton Command2 
      Cancel          =   -1  'True
      Caption         =   "&Cancel"
      Height          =   495
      Left            =   1800
      TabIndex        =   5
      Top             =   2040
      Width           =   1215
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "&OK"
      Default         =   -1  'True
      Height          =   495
      Left            =   240
      TabIndex        =   4
      Top             =   2040
      Width           =   1215
   End
   Begin VB.TextBox txtp 
      Height          =   285
      Left            =   2280
      TabIndex        =   3
      Text            =   "200"
      Top             =   585
      Width           =   615
   End
   Begin VB.TextBox txtm 
      Height          =   285
      Left            =   2280
      TabIndex        =   2
      Text            =   "500"
      Top             =   120
      Width           =   615
   End
   Begin VB.Label Label1 
      BackColor       =   &H00FFC0C0&
      Caption         =   "   Angle (in radians)"
      Height          =   375
      Left            =   120
      TabIndex        =   6
      Top             =   1080
      Width           =   1935
   End
   Begin VB.Label lblp 
      BackColor       =   &H00FFC0C0&
      Caption         =   "Number of Timesteps"
      Height          =   255
      Left            =   120
      TabIndex        =   1
      Top             =   600
      Width           =   1935
   End
   Begin VB.Label lblm 
      BackColor       =   &H00FFC0C0&
      Caption         =   "Number of Nodes"
      Height          =   255
      Left            =   120
      TabIndex        =   0
      Top             =   135
      Width           =   1935
   End
End
Attribute VB_Name = "frmsolver"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Sub cmdOK_Click()
    m = Val(txtm.Text)
    p = Val(txtp.Text)
    If (direct = 2) Then
    angl = Val(Text1.Text)
    ElseIf (direct = 1) Then
    
    Else
    MsgBox "The Dimesion Selected is Radial only...!!,won't accept angle entered", vbCritical
    direct = 1
    End If
    Unload Me
End Sub

Private Sub Command2_Click()
Unload Me
End Sub

Private Sub Form_Load()
    'Me.Left = Screen.Width * 1 / 5
    'Me.Top = Screen.Height * 1 / 5
    'Show
End Sub

