VERSION 5.00
Begin VB.Form frmmatls 
   BackColor       =   &H00FFC0C0&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Materials"
   ClientHeight    =   2130
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   3225
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2130
   ScaleWidth      =   3225
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "&Cancel"
      Height          =   495
      Left            =   1680
      TabIndex        =   7
      Top             =   1560
      Width           =   1215
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      Default         =   -1  'True
      Height          =   495
      Left            =   120
      TabIndex        =   6
      Top             =   1560
      Width           =   1215
   End
   Begin VB.TextBox txtsic 
      Height          =   285
      Left            =   1920
      TabIndex        =   5
      Text            =   "21.3"
      Top             =   1065
      Width           =   855
   End
   Begin VB.TextBox txtwsio2 
      Height          =   285
      Left            =   1920
      TabIndex        =   4
      Text            =   "58160"
      ToolTipText     =   "in KGS"
      Top             =   600
      Width           =   855
   End
   Begin VB.TextBox txtwc 
      Height          =   285
      Left            =   1920
      TabIndex        =   3
      Text            =   "36840"
      ToolTipText     =   "in KGS"
      Top             =   120
      Width           =   855
   End
   Begin VB.Label lblSiC 
      BackColor       =   &H00FFC0C0&
      Caption         =   "Initial SiC %"
      Height          =   255
      Left            =   120
      TabIndex        =   2
      Top             =   1080
      Width           =   1695
   End
   Begin VB.Label lblSiO2wt 
      BackColor       =   &H00FFC0C0&
      Caption         =   "Weight of Silica (Kg)"
      Height          =   255
      Left            =   120
      TabIndex        =   1
      Top             =   600
      Width           =   1695
   End
   Begin VB.Label lblcwt 
      BackColor       =   &H00FFC0C0&
      Caption         =   "Weight of Charcoal (Kg)"
      Height          =   255
      Left            =   120
      TabIndex        =   0
      Top             =   135
      Width           =   1935
   End
End
Attribute VB_Name = "frmmatls"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdcancel_Click()
Unload Me
End Sub

Private Sub cmdOK_Click()
    Dim siccon As Double
    wc = Val(txtwc.Text)
    wsio2 = Val(txtwsio2.Text)
    siccon = Val(txtsic.Text)
    sicon = (siccon / 100)
   
    Unload Me
End Sub
Private Sub Form_Load()
    Me.Left = Screen.Width * 1 / 5
    Me.Top = Screen.Height * 1 / 5
    Show
End Sub

