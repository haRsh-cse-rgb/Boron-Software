VERSION 5.00
Begin VB.Form list1 
   BackColor       =   &H00808000&
   Caption         =   "View..."
   ClientHeight    =   4695
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8460
   LinkTopic       =   "Form1"
   ScaleHeight     =   4695
   ScaleWidth      =   8460
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command4 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Close"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   15.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   6240
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   3720
      Width           =   1695
   End
   Begin VB.CommandButton Command3 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Delete File"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   15.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   6000
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   2760
      Width           =   2175
   End
   Begin VB.CommandButton Command2 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Load File"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   15.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   6000
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   1680
      Width           =   2175
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "View File"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   18
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   6000
      MaskColor       =   &H00C000C0&
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   600
      Width           =   2175
   End
   Begin VB.ListBox List1 
      BackColor       =   &H00FFFFC0&
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2055
      ItemData        =   "list1.frx":0000
      Left            =   2520
      List            =   "list1.frx":0002
      TabIndex        =   2
      Top             =   2160
      Width           =   2175
   End
   Begin VB.TextBox Text1 
      BackColor       =   &H00FFFFC0&
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   1800
      TabIndex        =   1
      Top             =   600
      Width           =   3735
   End
   Begin VB.Label Label2 
      BackColor       =   &H00808000&
      Caption         =   "Click to Open:-"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   20.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   120
      TabIndex        =   3
      Top             =   1560
      Width           =   3375
   End
   Begin VB.Label Label1 
      BackColor       =   &H00808000&
      Caption         =   "File:-"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   26.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   480
      TabIndex        =   0
      Top             =   0
      Width           =   1815
   End
End
Attribute VB_Name = "list1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
Dim del As Integer

del = List1.ListCount
For i = 0 To del - 1
If (List1.Selected(i)) Then
fil = List1.List(i)
End If
Next i
path1 = App.Path & "\" & fil
If (path1 = App.Path & "\") Then
MsgBox "Please Select a File from List below!", vbExclamation
Else
Text1.Text = path1
Open path1 For Input As #111
Input #111, mode
Close #111
If (mode = 1) Then
view = 1
'Unload Me
Load frminpy
frminpy.Show
ElseIf (mode = 2) Then
view = 1
'Unload Me
Load inputt
inputt.Show
ElseIf (mode = 3) Then
view = 1
'Unload Me
Load frminpy
frminpy.Show
Else
MsgBox "The file type is not supported by the module", vbCritical
End If
End If
End Sub

Private Sub Command2_Click()
Dim msg, style, nextfile As String
Dim del As Integer
msg = "LOAD the clicked file,to view graphs?"
style = vbYesNo + vbQuestion
del = List1.ListCount
For i = 0 To del - 1
If (List1.Selected(i)) Then
fil = List1.List(i)
End If
Next i
path1 = App.Path & "\" & fil
If (path1 = App.Path & "\") Then
MsgBox "Please select a File from the List below!", vbExclamation
Else
Text1.Text = path1
Response = MsgBox(msg, style)
If Response = vbYes Then
Open path1 For Input As #101
Input #101, mode
Open App.Path & "\mt19808.txt" For Output As #199
If (mode = 1) Then
Line Input #101, tempra
For i = 0 To 49
Input #101, temper(i + 1)
Print #199, temper(i + 1)
Next i
Line Input #101, fracta
For i = 0 To 49
Input #101, fracti(i + 1)
Print #199, fracti(i + 1)
Next i
Line Input #101, tima
For i = 0 To 49
Input #101, timer(i + 1)
Print #199, timer(i + 1)
Next i
Close #199
Close #101
ElseIf (mode = 2) Then
    Line Input #101, tempra
    For i = 0 To 34
    Input #101, temper1(i + 1)
    Print #199, temper1(i + 1)
    Next i
    Line Input #101, fracta
    For i = 0 To 34
    Input #101, fracti1(i + 1)
Print #199, fracti1(i + 1)
Next i
Line Input #101, dista
For i = 0 To 34
Input #101, radii(i + 1)
Print #199, radii(i + 1)
Next i
Close #199
Close #101
ElseIf (mode = 3) Then
    Line Input #101, tempra
    For i = 0 To 49
Input #101, temper(i + 1)
Print #199, temper(i + 1)
Next i
Line Input #101, fracta
For i = 0 To 49
Input #101, fracti(i + 1)
Print #199, fracti(i + 1)
Next i
Line Input #101, tima
For i = 0 To 49
Input #101, timer(i + 1)
Print #199, timer(i + 1)
Next i
 Line Input #101, tempra
 For i = 0 To 34
    Input #101, temper1(i + 1)
    Print #199, temper1(i + 1)
    Next i
    Line Input #101, fracta
    For i = 0 To 34
    Input #101, fracti1(i + 1)
Print #199, fracti1(i + 1)
Next i
Line Input #101, dista
For i = 0 To 34
Input #101, radii(i + 1)
Print #199, radii(i + 1)
Next i
Close #199
Close #101
End If
Unload Me
Load frmopt2
frmopt2.Show
End If
End If
End Sub

Private Sub Command3_Click()
Dim msg, style, nextfile As String
Dim del As Integer
msg = "Are you sure,to delete the clicked file and its contents?"
style = vbYesNo + vbQuestion
del = List1.ListCount
For i = 0 To del - 1
If (List1.Selected(i)) Then
fil = List1.List(i)
End If
Next i
path1 = App.Path & "\" & fil
If (path1 = App.Path & "\") Then
MsgBox "Please select a File from the List below!", vbExclamation
Else
Text1.Text = path1
Response = MsgBox(msg, style)
If Response = vbYes Then
Kill path1
List1.Clear
Text1.Text = App.Path & "\*.dat"
nextfile = Dir$(App.Path & "\*.dat")
While nextfile <> ""
List1.AddItem nextfile
nextfile = Dir$
Wend
End If
End If
End Sub

Private Sub Command4_Click()
Unload Me
End Sub

Private Sub Form_Load()
Dim nextfile As String
Text1.Text = App.Path & "\*.dat"
nextfile = Dir$(App.Path & "\*.dat")
While nextfile <> ""
List1.AddItem nextfile
nextfile = Dir$
Wend
graexpi = 0
End Sub
