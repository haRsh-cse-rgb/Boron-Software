VERSION 5.00
Begin VB.Form frmfig1 
   AutoRedraw      =   -1  'True
   BackColor       =   &H00FFC0C0&
   Caption         =   "View of Heat Resistance Furnace"
   ClientHeight    =   3195
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
   DrawWidth       =   3
   BeginProperty Font 
      Name            =   "Times New Roman"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   PaletteMode     =   2  'Custom
   ScaleHeight     =   213
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   312
   WindowState     =   2  'Maximized
   Begin VB.CommandButton Command1 
      BackColor       =   &H00FFC0C0&
      Caption         =   "Print"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   0
      MaskColor       =   &H00C00000&
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   0
      Width           =   735
   End
End
Attribute VB_Name = "frmfig1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub draw()
    Dim CX, CY, frag, frag1, frag2, p11 As Double ' Declare variable.
    Dim aplus As Integer
    
    ScaleMode = 3  ' Set scale to pixels.
  'BackColor = RGB(214, 216, 246)
    BackColor = rgb(252, 242, 248)
    CX = ScaleWidth / 2   ' Set X position.
    CY = ScaleHeight / 2   ' Set Y position.
   clx = ScaleWidth
   cly = ScaleHeight
    sysy = 652
    sysx = 1020
    Me.DrawWidth = 4
   ' FillColor = RGB(0, 0, 0)
 FillStyle = 0
   'FillColor = RGB(158, 103, 6)
 FillColor = rgb(149, 7, 101)
 Line (200 * (clx / sysx), 150 * (cly / sysy))-(700 * (clx / sysx), 450 * (cly / sysy)), rgb(123, 9, 76), B
Me.DrawWidth = 2
Line (700 * (clx / sysx), 160 * (cly / sysy))-(795 * (clx / sysx), 160 * (cly / sysy)), rgb(0, 0, 0)
Line (795 * (clx / sysx), 160 * (cly / sysy))-(790 * (clx / sysx), 155 * (cly / sysy)), rgb(0, 0, 0)
Line (795 * (clx / sysx), 160 * (cly / sysy))-(790 * (clx / sysx), 165 * (cly / sysy)), rgb(0, 0, 0)
Me.ForeColor = rgb(123, 9, 76)
    Me.Font = Bold
    Me.FontSize = 12
     CurrentX = 800 * (clx / sysx)
    CurrentY = 150 * (cly / sysy)
    Print "Steel Shell"
' Line (200, 150)-(200, 285), RGB(123, 9, 76)
' Line (200, 315)-(200, 450), RGB(123, 9, 76)
'Line (200, 450)-(700, 450), RGB(123, 9, 76)
'Line (700, 450)-(700, 315), RGB(123, 9, 76)
'Line (700, 150)-(700, 285), RGB(123, 9, 76)
FillStyle = 0
   FillColor = rgb(252, 242, 248)
Line (220 * (clx / sysx), 170 * (cly / sysy))-(680 * (clx / sysx), 430 * (cly / sysy)), rgb(123, 9, 76), B
Me.DrawWidth = 1
For i = 0 To 50
Line ((220 + 9.2 * i) * (clx / sysx), 170 * (cly / sysy))-(220 * (clx / sysx), (170 + 5.2 * i) * (cly / sysy)), rgb(123, 9, 76)
Line ((220 + 9.2 * i) * (clx / sysx), 430 * (cly / sysy))-(220 * (clx / sysx), (430 - 5.2 * i) * (cly / sysy)), rgb(123, 9, 76)
Next i
For i = 50 To 0 Step -1
Line ((680 - 9.2 * i) * (clx / sysx), 430 * (cly / sysy))-(680 * (clx / sysx), (430 - 5.2 * i) * (cly / sysy)), rgb(123, 9, 76)
Line ((680 - 9.2 * i) * (clx / sysx), 170 * (cly / sysy))-(680 * (clx / sysx), (170 + 5.2 * i) * (cly / sysy)), rgb(123, 9, 76)
Next i
Me.DrawWidth = 2
Line (680 * (clx / sysx), 180 * (cly / sysy))-(795 * (clx / sysx), 180 * (cly / sysy)), rgb(0, 0, 0)
Line (795 * (clx / sysx), 180 * (cly / sysy))-(790 * (clx / sysx), 175 * (cly / sysy)), rgb(0, 0, 0)
Line (795 * (clx / sysx), 180 * (cly / sysy))-(790 * (clx / sysx), 185 * (cly / sysy)), rgb(0, 0, 0)
Me.ForeColor = rgb(123, 9, 76)
    Me.Font = Bold
    Me.FontSize = 12
     CurrentX = 800 * (clx / sysx)
    CurrentY = 170 * (cly / sysy)
    Print "Refractory Lining"
'Line (220, 170)-(220, 285), RGB(123, 9, 76)
' Line (220, 315)-(220, 430), RGB(123, 9, 76)
' Line (220, 430)-(680, 430), RGB(123, 9, 76)
' Line (680, 430)-(680, 315), RGB(123, 9, 76)
' Line (680, 285)-(680, 170), RGB(123, 9, 76)
FillStyle = 0
   FillColor = rgb(255, 255, 255)
   Line (250 * (clx / sysx), 200 * (cly / sysy))-(650 * (clx / sysx), 400 * (cly / sysy)), rgb(123, 9, 76), B
 Me.DrawWidth = 1
  For i = 0 To 99 Step 2
 For j = 1 To 100
   PSet ((250 + 4 * j) * (clx / sysx), (200 + 2 * i) * (cly / sysy)), rgb(123, 9, 76)
        Next j
        Next i
 For i = 1 To 100 Step 2
 For j = 0 To 99
      PSet ((250 + 4 * j) * (clx / sysx), (200 + 2 * i) * (cly / sysy)), rgb(123, 9, 76)
        Next j
        Next i
Me.DrawWidth = 2
Line (620 * (clx / sysx), 230 * (cly / sysy))-(795 * (clx / sysx), 230 * (cly / sysy)), rgb(0, 0, 0)
Line (795 * (clx / sysx), 230 * (cly / sysy))-(790 * (clx / sysx), 225 * (cly / sysy)), rgb(0, 0, 0)
Line (795 * (clx / sysx), 230 * (cly / sysy))-(790 * (clx / sysx), 235 * (cly / sysy)), rgb(0, 0, 0)
Me.ForeColor = rgb(123, 9, 76)
    Me.Font = Bold
    Me.FontSize = 12
     CurrentX = 800 * (clx / sysx)
    CurrentY = 220 * (cly / sysy)
    Print "Charge (SiO2 + C)"
Me.DrawWidth = 4
 ' Line (250, 200)-(250, 285), RGB(23, 25, 27)
  ' Line (250, 315)-(250, 400), RGB(23, 25, 27)
   ' Line (250, 400)-(650, 400), RGB(23, 25, 27)
    ' Line (650, 400)-(650, 315), RGB(23, 25, 27)
     ' Line (650, 285)-(650, 200), RGB(23, 25, 27)
      
 Line (170 * (clx / sysx), 285 * (cly / sysy))-(280 * (clx / sysx), 315 * (cly / sysy)), rgb(123, 9, 76), B
Line (620 * (clx / sysx), 285 * (cly / sysy))-(730 * (clx / sysx), 315 * (cly / sysy)), rgb(123, 9, 76), B
 Me.DrawWidth = 1
  For i = 0 To 5
 For j = 1 To 107
 PSet ((170 + j) * (clx / sysx), (285 + 5 * i) * (cly / sysy)), rgb(0, 0, 0)
PSet ((620 + j) * (clx / sysx), (285 + 5 * i) * (cly / sysy)), rgb(0, 0, 0)
        Next j
        Next i
Me.DrawWidth = 2
Line (730 * (clx / sysx), 300 * (cly / sysy))-(795 * (clx / sysx), 300 * (cly / sysy)), rgb(0, 0, 0)
Line (795 * (clx / sysx), 300 * (cly / sysy))-(790 * (clx / sysx), 295 * (cly / sysy)), rgb(0, 0, 0)
Line (795 * (clx / sysx), 300 * (cly / sysy))-(790 * (clx / sysx), 305 * (cly / sysy)), rgb(0, 0, 0)
Me.ForeColor = rgb(123, 9, 76)
    Me.Font = Bold
    Me.FontSize = 12
     CurrentX = 800 * (clx / sysx)
    CurrentY = 290 * (cly / sysy)
    Print "Graphite Terminal Block"
Me.DrawWidth = 4

Line (170 * (clx / sysx), 300 * (cly / sysy))-(130 * (clx / sysx), 300 * (cly / sysy)), rgb(123, 9, 76)
Line (130 * (clx / sysx), 300 * (cly / sysy))-(130 * (clx / sysx), 550 * (cly / sysy)), rgb(123, 9, 76)
Line (130 * (clx / sysx), 550 * (cly / sysy))-(350 * (clx / sysx), 550 * (cly / sysy)), rgb(123, 9, 76)
Me.ForeColor = rgb(123, 9, 76)
    Me.Font = Bold
    Me.FontSize = 14
     CurrentX = 360 * (clx / sysx)
    CurrentY = 535 * (cly / sysy)
    Print "Power Supply"
Line (500 * (clx / sysx), 550 * (cly / sysy))-(770 * (clx / sysx), 550 * (cly / sysy)), rgb(123, 9, 76)
Line (770 * (clx / sysx), 550 * (cly / sysy))-(770 * (clx / sysx), 300 * (cly / sysy)), rgb(123, 9, 76)
Line (770 * (clx / sysx), 300 * (cly / sysy))-(730 * (clx / sysx), 300 * (cly / sysy)), rgb(123, 9, 76)

FillStyle = 0
   FillColor = rgb(255, 255, 255)
Line (280 * (clx / sysx), 295 * (cly / sysy))-(620 * (clx / sysx), 305 * (cly / sysy)), rgb(123, 9, 76), B

For i = 0 To 15
Line ((280 + 22 * i) * (clx / sysx), 295 * (cly / sysy))-((285 + 22 * i) * (clx / sysx), 305 * (cly / sysy)), rgb(123, 9, 76)
Next i
Me.DrawWidth = 2
Line (520 * (clx / sysx), 305 * (cly / sysy))-(520 * (clx / sysx), 350 * (cly / sysy)), rgb(0, 0, 0)
Line (520 * (clx / sysx), 350 * (cly / sysy))-(795 * (clx / sysx), 350 * (cly / sysy)), rgb(0, 0, 0)
Line (795 * (clx / sysx), 350 * (cly / sysy))-(790 * (clx / sysx), 345 * (cly / sysy)), rgb(0, 0, 0)
Line (795 * (clx / sysx), 350 * (cly / sysy))-(790 * (clx / sysx), 355 * (cly / sysy)), rgb(0, 0, 0)
Me.ForeColor = rgb(123, 9, 76)
    Me.Font = Bold
    Me.FontSize = 12
     CurrentX = 800 * (clx / sysx)
    CurrentY = 340 * (cly / sysy)
    Print "Resistor Core"

Me.ForeColor = rgb(79, 11, 75)
    Me.Font = Bold
    Me.FontSize = 22
    Me.FontName = "times new roman"
     CurrentX = 200 * (clx / sysx)
    CurrentY = 40 * (cly / sysy)
    Print "SCHEMATIC OF THE ACHESON PROCESS"
    
    Me.Font = Bold
    Me.FontName = "times new roman"
    Me.FontSize = 16
    Me.FontItalic = True
     CurrentX = 125 * (clx / sysx)
    CurrentY = 85 * (cly / sysy)
    Print "(Schematic of Heat Resistance Furnace used for manufacturing Silicon Carbide)"


  
End Sub



Private Sub Command1_Click()
Me.PrintForm
End Sub

Private Sub Form_Load()
   Me.Height = ScaleHeight
   Me.Width = ScaleWidth
    Show
    draw
Depth = n2
End Sub
Private Sub Form_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
Dim msg, style, Title, Ctxt, Response, help, MyString As String

Close #111
Close #112
Close #100
 
cox = X
coy = Y

 onlytheo = 0
onlyexpi = 0
expitheo = 0
graphcou = 0
formnum = 0
 
 If (cox >= 195 And cox <= 230 And (2 * cox + coy - 485) >= 0 And (16 * cox + 7 * coy - 4130) <= 0) Then
  n1 = ((50 - ((145 - coy) - 2 * (cox - 195))) * Depth) / 50
  'MsgBox (cox & "," & coy)
  ' MsgBox ("n1==" & n1)
   'MsgBox ("To Input Thickness value,Click the red line")
    msg = "Proceed to the various profiles at the Clicked (thickness=" & n1 & ") value!"
    style = vbYesNo + vbQuestion   ' Define buttons.
    Title = ""
    help = "demo.hlp"
    Ctxt = 1000
    Response = MsgBox(msg, style, Title, help, Ctxt)
If Response = vbYes Then
     MyString = "Yes"
    Load select1
     select1.Show
   Else
   MyString = "No"
   End If
ElseIf (cox >= 229 And cox <= 231 And coy >= 25 And coy <= 65) Then
n1 = ((coy - 25) / 40) * Depth
msg = "Proceed to the various profiles at the Clicked (thickness=" & n1 & ") value!"
style = vbYesNo + vbQuestion   ' Define buttons.
Title = ""
help = "demo.hlp"
Ctxt = 1000
Response = MsgBox(msg, style, Title, help, Ctxt)
If Response = vbYes Then
  MyString = "Yes"
   Load select1
  select1.Show
   Else
   MyString = "No"
   End If
   End If
 
 


If (coy >= 95 And coy <= 145 And cox >= 65 And cox <= 195) Then
n1 = ((coy - 95) / 50) * Depth
'MsgBox (cox & "," & coy)
'MsgBox ("the corresponding value is" & n1)

msg = "Proceed to the various profiles at the clicked (thickness=" & n1 & ") value!"
style = vbYesNo + vbQuestion   ' Define buttons.
Title = ""
help = "demo.hlp"
Ctxt = 1000
Response = MsgBox(msg, style, Title, help, Ctxt)
If Response = vbYes Then
   MyString = "Yes"
   Load select1
   select1.Show
   'Else
   'MyString = "No"
   End If
   End If
End Sub

