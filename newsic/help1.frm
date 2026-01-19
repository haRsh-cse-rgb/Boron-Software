VERSION 5.00
Begin VB.Form help1 
   BackColor       =   &H80000013&
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Tips for Data input...."
   ClientHeight    =   1710
   ClientLeft      =   45
   ClientTop       =   285
   ClientWidth     =   6135
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1710
   ScaleWidth      =   6135
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox Text1 
      BackColor       =   &H00FFFFC0&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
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
Attribute VB_Name = "help1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
  Dim txtstr As String
  txtstr = "1)A minimum of 3 Data sets of values for Process time mode and Distance mode can be provided. " _
          & vbCrLf & "2)A maximum of 50 Data sets of values for Process time mode and " _
          & vbCrLf & "   35 Data sets for Distance mode can be provided as experimental input. " _
          & vbCrLf & "3)The input datas will be stored in files with extension .dat" _
          & vbCrLf & "   which can be further used for editing and viewing Operations." _
          & vbCrLf & "4)The values input will be stored in a temporary file input.dat" _
          & vbCrLf & "   incase some mishandling during input occurs,it can be retrieved."
          
  
  Text1.Text = txtstr
End Sub

