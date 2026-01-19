VERSION 5.00
Begin VB.Form frmfce 
   BackColor       =   &H00FFC0C0&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Furnace"
   ClientHeight    =   3090
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   3345
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3090
   ScaleWidth      =   3345
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "&Cancel"
      Height          =   495
      Left            =   2040
      TabIndex        =   11
      Top             =   2520
      Width           =   1215
   End
   Begin VB.CommandButton cmdok 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      Caption         =   "&OK"
      Default         =   -1  'True
      Height          =   495
      Left            =   120
      MaskColor       =   &H00C0E0FF&
      TabIndex        =   10
      Top             =   2520
      UseMaskColor    =   -1  'True
      Width           =   1215
   End
   Begin VB.TextBox txtl 
      Height          =   285
      Left            =   2040
      TabIndex        =   9
      Text            =   "9.14"
      ToolTipText     =   "in Meters"
      Top             =   2040
      Width           =   1215
   End
   Begin VB.TextBox txttref 
      Height          =   285
      Left            =   2040
      TabIndex        =   7
      Text            =   "0.1"
      ToolTipText     =   "in Meters"
      Top             =   1080
      Width           =   1215
   End
   Begin VB.TextBox txttss 
      Height          =   285
      Left            =   2040
      TabIndex        =   6
      Text            =   "0.01"
      ToolTipText     =   "in Meters"
      Top             =   1560
      Width           =   1215
   End
   Begin VB.TextBox txtr2 
      Height          =   285
      Left            =   2040
      TabIndex        =   5
      Text            =   "1.6346485"
      ToolTipText     =   "in Meters"
      Top             =   600
      Width           =   1215
   End
   Begin VB.TextBox txtr1 
      Height          =   285
      Left            =   2040
      TabIndex        =   4
      Text            =   "0.0848566545"
      ToolTipText     =   "in Meters"
      Top             =   120
      Width           =   1215
   End
   Begin VB.Label lbll 
      BackColor       =   &H00FFC0C0&
      Caption         =   "Length (mts)"
      Height          =   255
      Left            =   120
      TabIndex        =   8
      Top             =   2055
      Width           =   1695
   End
   Begin VB.Label lbltref 
      BackColor       =   &H00FFC0C0&
      Caption         =   "Refractory Thickness(mts)"
      Height          =   255
      Left            =   120
      TabIndex        =   3
      Top             =   1095
      Width           =   2055
   End
   Begin VB.Label lbltss 
      BackColor       =   &H00FFC0C0&
      Caption         =   "Steel Shell Thickness(mts)"
      Height          =   255
      Left            =   120
      TabIndex        =   2
      Top             =   1575
      Width           =   2055
   End
   Begin VB.Label lblr2 
      BackColor       =   &H00FFC0C0&
      Caption         =   "Furnace Inradius(mts)"
      Height          =   255
      Left            =   120
      TabIndex        =   1
      Top             =   615
      Width           =   1935
   End
   Begin VB.Label lblr1 
      BackColor       =   &H00FFC0C0&
      Caption         =   "Electrode Radius(mts)"
      Height          =   255
      Left            =   120
      TabIndex        =   0
      Top             =   135
      Width           =   1935
   End
End
Attribute VB_Name = "frmfce"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdcancel_Click()
Unload Me
End Sub

'Option Explicit
Private Sub cmdOK_Click()
    r1 = Val(txtr1.Text)
    r2 = Val(txtr2.Text)
    dr3 = Val(txttref.Text)
    dr4 = Val(txttss.Text)
    l = Val(txtl.Text)
    epsln0 = 0.39
    Unload Me
End Sub

Private Sub Form_Load()
    Show
End Sub
