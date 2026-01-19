VERSION 5.00
Begin VB.Form frmprocess 
   BackColor       =   &H00FFC0C0&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Process"
   ClientHeight    =   2595
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   3480
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2595
   ScaleWidth      =   3480
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
   Begin VB.CommandButton cmdcancel 
      Cancel          =   -1  'True
      Caption         =   "&Cancel"
      Height          =   495
      Left            =   1920
      TabIndex        =   9
      Top             =   2040
      Width           =   1215
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      Default         =   -1  'True
      Height          =   495
      Left            =   360
      TabIndex        =   8
      Top             =   2040
      Width           =   1215
   End
   Begin VB.TextBox txtta 
      Height          =   285
      Left            =   2280
      TabIndex        =   7
      Text            =   "298"
      ToolTipText     =   "in kelvin"
      Top             =   1560
      Width           =   855
   End
   Begin VB.TextBox txttss 
      Height          =   285
      Left            =   2280
      TabIndex        =   6
      Text            =   "323"
      ToolTipText     =   "in Kelvin"
      Top             =   1080
      Width           =   855
   End
   Begin VB.TextBox txtp 
      Height          =   285
      Left            =   2280
      TabIndex        =   5
      Text            =   "85.668421"
      ToolTipText     =   "in MWH"
      Top             =   600
      Width           =   855
   End
   Begin VB.TextBox txtt 
      Height          =   285
      Left            =   2280
      TabIndex        =   4
      Text            =   "40"
      ToolTipText     =   "in hours"
      Top             =   120
      Width           =   855
   End
   Begin VB.Label lblta 
      BackColor       =   &H00FFC0C0&
      Caption         =   "Room Temp. (K)"
      Height          =   255
      Left            =   120
      TabIndex        =   3
      Top             =   1575
      Width           =   1815
   End
   Begin VB.Label lbltss 
      BackColor       =   &H00FFC0C0&
      Caption         =   "Steel Shell Temp. (K)"
      Height          =   255
      Left            =   120
      TabIndex        =   2
      Top             =   1095
      Width           =   1935
   End
   Begin VB.Label lblP 
      BackColor       =   &H00FFC0C0&
      Caption         =   "Power Energy (MWh)"
      Height          =   255
      Left            =   120
      TabIndex        =   1
      Top             =   615
      Width           =   1935
   End
   Begin VB.Label lblt 
      BackColor       =   &H00FFC0C0&
      Caption         =   "Process Time (hrs)"
      Height          =   255
      Left            =   120
      TabIndex        =   0
      Top             =   135
      Width           =   1935
   End
End
Attribute VB_Name = "frmprocess"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdcancel_Click()
Unload Me
End Sub

Private Sub cmdOK_Click()
    t = Val(txtt.Text)
    power = Val(txtp.Text)
    dtempss = Val(txttss.Text)
    dtempi = Val(txtta.Text)
    Unload Me
End Sub
Private Sub Form_Load()
    Me.Left = Screen.Width * 1 / 5
    Me.Top = Screen.Height * 1 / 5
    Show
End Sub
