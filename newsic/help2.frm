VERSION 5.00
Begin VB.Form help2 
   BackColor       =   &H80000013&
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Help to proceed...."
   ClientHeight    =   1710
   ClientLeft      =   45
   ClientTop       =   285
   ClientWidth     =   6135
   BeginProperty Font 
      Name            =   "Times New Roman"
      Size            =   11.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1710
   ScaleWidth      =   6135
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox Text1 
      BackColor       =   &H00FFC0C0&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1695
      Left            =   0
      MultiLine       =   -1  'True
      ScrollBars      =   3  'Both
      TabIndex        =   0
      Top             =   0
      Width           =   6135
   End
End
Attribute VB_Name = "help2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
  Dim txtstr As String
  txtstr = "1)The core radius and furnace radius for theoretical datas are used here to provide" _
          & vbCrLf & "furnace cross section view and angle is taken with respect to vertical." _
          & vbCrLf & "2)By clicking at various points on the figure,corresponding distance and " _
          & vbCrLf & " angle values (w.r.t Vertical) can be obtained. " _
          & vbCrLf & "3)Mouse Click for regions outside the furnace cross section is deactivated." _
          & vbCrLf & "4)On click,a message will appear asking to proceed to Graphs for the various parameters,to proceed click YES." _
          & vbCrLf & "5)Temperature and Fraction reacted Contours can be seen on clicking VIEW menuitem of the menu above."
  
  Text1.Text = txtstr
End Sub

