VERSION 5.00
Begin VB.Form frmhis 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "History"
   ClientHeight    =   3060
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   2850
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3060
   ScaleWidth      =   2850
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
   Begin VB.ListBox lstnodes 
      Height          =   1620
      ItemData        =   "frmhis.frx":0000
      Left            =   1440
      List            =   "frmhis.frx":0002
      MultiSelect     =   2  'Extended
      TabIndex        =   5
      Top             =   600
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "&Cancel"
      Height          =   495
      Left            =   1560
      TabIndex        =   3
      Top             =   2400
      Width           =   1215
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "&OK"
      Default         =   -1  'True
      Height          =   495
      Left            =   120
      TabIndex        =   2
      Top             =   2400
      Width           =   1215
   End
   Begin VB.OptionButton opnX 
      Caption         =   "SiC Fraction"
      Height          =   255
      Left            =   1560
      TabIndex        =   1
      Top             =   120
      Width           =   1215
   End
   Begin VB.OptionButton opnT 
      Caption         =   "Temparature"
      Height          =   255
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   1215
   End
   Begin VB.Label lbl 
      Caption         =   "Select Nodes:"
      Height          =   255
      Left            =   120
      TabIndex        =   4
      Top             =   600
      Width           =   1095
   End
End
Attribute VB_Name = "frmhis"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim selnodes(), selcount As Single
Private Sub cmdOk_Click()
   ' nodcount = lstnodes.selcount
   ' ReDim selnodes(selcount) As Single
   ' Dim i, count As Single
   ' boolt = opnT.Value
   ' boolx = opnX.Value
   ' For i = 0 To lstnodes.selcount - 1
   '     nodes(i) = lstnodes.ItemData(i)
   ' Next
   ' Unload Me
   ' Load frmgph
End Sub
Private Sub Form_Load()
    Dim i As Single
    For i = 1 To p + 1
        lstnodes.AddItem (i)
    Next
    Show
End Sub
