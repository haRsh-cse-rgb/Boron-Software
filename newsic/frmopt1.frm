VERSION 5.00
Begin VB.Form frmopt1 
   BackColor       =   &H00FFC0C0&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Graph Options"
   ClientHeight    =   7275
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   6720
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7275
   ScaleWidth      =   6720
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.OptionButton Option10 
      BackColor       =   &H00FFC0C0&
      Caption         =   "Fraction Vs Radius/Angle"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   120
      TabIndex        =   15
      Top             =   5760
      Width           =   3615
   End
   Begin VB.OptionButton Option9 
      BackColor       =   &H00FFC0C0&
      Caption         =   "View for different Grid Points"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   1680
      TabIndex        =   14
      Top             =   5280
      Width           =   3375
   End
   Begin VB.OptionButton Option8 
      BackColor       =   &H00FFC0C0&
      Caption         =   "Effect Of Average Power Input"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   1680
      TabIndex        =   13
      Top             =   4920
      Width           =   3495
   End
   Begin VB.OptionButton Option7 
      BackColor       =   &H00FFC0C0&
      Caption         =   "Effect Of Initial Porosity"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   1680
      TabIndex        =   12
      Top             =   4560
      Width           =   2895
   End
   Begin VB.OptionButton Option6 
      BackColor       =   &H00FFC0C0&
      Caption         =   "Effect Of Silicon Carbide (SiC)"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   1680
      TabIndex        =   11
      Top             =   4200
      Width           =   3735
   End
   Begin VB.OptionButton Option5 
      BackColor       =   &H00FFC0C0&
      Caption         =   "Temperature Vs Radius/Angle"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   0
      TabIndex        =   10
      Top             =   2760
      Width           =   4215
   End
   Begin VB.OptionButton Option4 
      BackColor       =   &H00FFC0C0&
      Caption         =   "View for different Grid Points"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   1800
      TabIndex        =   9
      Top             =   2160
      Width           =   3495
   End
   Begin VB.OptionButton Option3 
      BackColor       =   &H00FFC0C0&
      Caption         =   "Effect Of Average Power Input"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   1800
      TabIndex        =   8
      Top             =   1800
      Width           =   3495
   End
   Begin VB.OptionButton Option2 
      BackColor       =   &H00FFC0C0&
      Caption         =   "Effect Of Initial Porosity"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   1800
      TabIndex        =   7
      Top             =   1440
      Width           =   3015
   End
   Begin VB.OptionButton Option1 
      BackColor       =   &H00FFC0C0&
      Caption         =   "Effect Of Silicon Carbide (SiC)"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   1800
      TabIndex        =   6
      Top             =   960
      Width           =   4455
   End
   Begin VB.OptionButton opnCvsT 
      BackColor       =   &H00FFC0C0&
      Caption         =   "View  Core , Periphery , Middle , End"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   1680
      TabIndex        =   3
      Top             =   3720
      Width           =   4455
   End
   Begin VB.OptionButton opnCvsD 
      BackColor       =   &H00FFC0C0&
      Caption         =   "View  Core , Periphery , Middle , End"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   1800
      TabIndex        =   2
      Top             =   600
      Width           =   4335
   End
   Begin VB.CommandButton CancelButton 
      BackColor       =   &H00FF8080&
      Caption         =   "Cancel"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   3720
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   6240
      Width           =   1455
   End
   Begin VB.CommandButton OKButton 
      BackColor       =   &H00FF8080&
      Caption         =   "OK"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   960
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   6240
      Width           =   1335
   End
   Begin VB.Label Label2 
      BackColor       =   &H00FFC0C0&
      Caption         =   "FRACTION  Vs  TIME"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   120
      TabIndex        =   5
      Top             =   3240
      Width           =   5655
   End
   Begin VB.Label Label1 
      BackColor       =   &H00FFC0C0&
      Caption         =   "TEMPERATURE  Vs  TIME ::-"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   120
      TabIndex        =   4
      Top             =   0
      Width           =   5775
   End
End
Attribute VB_Name = "frmopt1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub CancelButton_Click()
Unload Me
End Sub



Private Sub OKButton_Click()
  
    If (opnCvsD.Value = True) Then
    gratype = 1
    fractu = 0
    'Unload Me
   Load Form2
    Form2.Show
    ElseIf (opnCvsT.Value = True) Then
    gratype = 1
    fractu = 1
    'Unload Me
    Load Form2
    Form2.Show
    ElseIf (Option1.Value = True) Then
   gratype = 2
   fractu = 0
   'Unload Me
    intra = 1
  Load usergra
  usergra.Show
'  Load Form2
 ' Form2.Show
   ElseIf (Option2.Value = True) Then
   gratype = 3
   pora = 1
  fractu = 0
 Load usergra
  usergra.Show
 ' Unload Me
 ' Load Form2
  'Form2.Show
   
     ElseIf (Option3.Value = True) Then
   gratype = 4
   powr = 1
    fractu = 0
  Load usergra
  usergra.Show
  '  Unload Me
    'Load Form2
    'Form2.Show
    
    ElseIf (Option4.Value = True) Then
   gratype = 5
   gred = 1
     fractu = 0
   '  Unload Me
  Load usergra
  usergra.Show
  ' Load Form2
   'Form2.Show
    ElseIf (Option5.Value = True) Then
  gratype = 6
fractu = 0
' Unload Me
  Load Form2
  Form2.Show
    ElseIf (Option6.Value = True) Then
   gratype = 2
    fractu = 1
    intra = 1
 '  Unload Me
  Load usergra
  usergra.Show
'  Load Form2
 '   Form2.Show
    ElseIf (Option7.Value = True) Then
   gratype = 3
   fractu = 1
     pora = 1
  '   Unload Me
  Load usergra
  usergra.Show
'   Load Form2
 '  Form2.Show
    ElseIf (Option8.Value = True) Then
   gratype = 4
     fractu = 1
     powr = 1
   '  Unload Me
  Load usergra
  usergra.Show
'    Load Form2
 '   Form2.Show
    ElseIf (Option9.Value = True) Then
      gratype = 5
    fractu = 1
    gred = 1
   Load usergra
  usergra.Show
    'Unload Me
   ' Load Form2
    'Form2.Show
    ElseIf (Option10.Value = True) Then
  gratype = 6
  fractu = 1
   ' Unload Me
   Load Form2
   Form2.Show
    Else
    MsgBox ("Please Select the type of Graph!")
    End If
    'Unload Me
    'Load frmgph

End Sub


