VERSION 5.00
Begin VB.Form frmfig3 
   AutoRedraw      =   -1  'True
   BackColor       =   &H00FFC0C0&
   Caption         =   "Form3"
   ClientHeight    =   3195
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
   LinkTopic       =   "Form3"
   MDIChild        =   -1  'True
   ScaleHeight     =   3195
   ScaleWidth      =   4680
End
Attribute VB_Name = "frmfig3"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub draw()
    Dim CX, CY, Radius, X(201), res1, res2 As Double ' Declare variable.
   Dim X1, y1 As Double
    ScaleMode = 3  ' Set scale to MM.
    BackColor = rgb(229, 233, 249)
    CX = ScaleWidth / 2   ' Set X position.
    CY = ScaleHeight / 2   ' Set Y position.
   clx = ScaleWidth
   cly = ScaleHeight
    sysy = 652
    sysx = 1020
    res1 = clx / sysx
    res2 = cly / sysy
   FillStyle = 0
       Me.DrawWidth = 2
       FillColor = rgb(79, 11, 75)
   Circle (CX, CY), 260 * res1, rgb(79, 11, 75)
       FillStyle = 0
       Me.DrawWidth = 4
       FillColor = rgb(255, 255, 255)
     Circle (CX, CY), 250 * res1, rgb(12, 15, 130)
     Me.DrawWidth = 6
     FillStyle = 7
    FillColor = rgb(12, 10, 96)
     Circle (CX, CY), 250 * res1, rgb(12, 15, 130)
 
  
     FillStyle = 0
       Me.DrawWidth = 4
       FillColor = rgb(229, 233, 249)
    Circle (CX, CY), 220 * res1, rgb(0, 0, 0)
    Me.DrawWidth = 2
    Circle (CX, CY), 150 * res1, rgb(255, 255, 255) '0.51-0.29
   
   Me.DrawWidth = 2
  For i = 80 To 0 Step -1
  Circle (CX, CY), i * res1, rgb(12, 10, 96 + (80 - i))
  Next i
  FillStyle = 1
   Circle (CX, CY), 80 * res1, rgb(255, 255, 255) '1.0-0.79
Me.DrawWidth = 2
For i = 110 To 82 Step -1
  Circle (CX, CY), i * res1, rgb(17, 15, 175 + (110 - i))
  'Circle (CX, CY), i, rgb(255, 2.7 * i, 0), 0, 3.14
   Next i
    Me.DrawStyle = 2
  FillStyle = 1
   Circle (CX, CY), 110 * res1, rgb(255, 255, 255) '1.0-0.79
  Me.DrawWidth = 2
 a = 40
 For i = 150 To 112 Step -1
  a = a - 1
  Circle (CX, CY), i * res1, rgb(60 - a, 80 - a, 250)
'  Circle (CX, CY), i, rgb((255 - 5 * a), 255, a), 0, 3.14
   Next i
   Me.DrawStyle = 2
 FillStyle = 1
   Circle (CX, CY), 160 * res1, rgb(255, 255, 255) '1.0-0.79
  a = 70
   Me.DrawWidth = 2
  For i = 218 To 152 Step -1
 a = a - 1
   Circle (CX, CY), i * res1, rgb(i - 78, i - 58, 210)
  ' Circle (CX, CY), i, rgb((70 - a), (255 - 3 * a), 3.5 * a), 0, 3.14
   Next i
    Me.DrawStyle = 2
  Me.DrawWidth = 1
  FillStyle = 1
    Circle (CX, CY), 220 * res1, rgb(255, 255, 255) '1.0-0.79
   Me.DrawWidth = 2
FillStyle = 0
FillColor = rgb(0, 0, 255)
Line (80 * res1, 100 * res2)-(120 * res1, 220 * res2), rgb(0, 0, 255), B
 Me.ForeColor = rgb(255, 255, 255)
    Me.Font = Bold
    Me.FontSize = 14
    Me.FontName = "Bookman Old Style"
     CurrentX = 90 * res1
    CurrentY = 120 * res2
    Print "H"
   CurrentX = 90 * res1
    CurrentY = 140 * res2
    Print "E"
   CurrentX = 90 * res1
    CurrentY = 160 * res2
    Print "L"
   CurrentX = 90 * res1
    CurrentY = 180 * res2
    Print "P"
    FillStyle = 7
    FillColor = rgb(255, 255, 255)
    Circle (CX, CY), 25 * res1, rgb(255, 255, 255)
    
Me.ForeColor = rgb(79, 11, 75)
    Me.Font = Bold
    Me.FontSize = 20
    Me.FontName = "Times new roman"
     CurrentX = 150 * res1
    CurrentY = 5 * res2
    Print "GRID POINTS ARRANGEMENT IN THE FURNACE"
Me.DrawWidth = 4
'Line (145 * res1, 45 * res2)-(800 * res1, 45 * res2), rgb(79, 11, 75)
Me.DrawWidth = 1
Me.FontName = "times new roman"
Line (578 * res1, 121 * res2)-(800 * res1, 121 * res2), rgb(0, 0, 0)
Line (800 * res1, 121 * res2)-(795 * res1, 116 * res2), rgb(0, 0, 0)
Line (800 * res1, 121 * res2)-(795 * res1, 126 * res1), rgb(0, 0, 0)
Me.ForeColor = rgb(79, 11, 75)
    Me.Font = Bold
   Me.FontSize = 12
    CurrentX = 805 * res1
    CurrentY = 111 * res2
    Print "Unreacted Charge"
Me.DrawWidth = 1
Me.FontName = "times new roman"
Line (653 * res1, 161 * res2)-(800 * res1, 161 * res2), rgb(0, 0, 0)
Line (800 * res1, 161 * res2)-(795 * res1, 156 * res2), rgb(0, 0, 0)
Line (800 * res1, 161 * res2)-(795 * res1, 166 * res2), rgb(0, 0, 0)
Me.ForeColor = rgb(79, 11, 75)
    Me.Font = Bold
   Me.FontSize = 12
    CurrentX = 805 * res1
    CurrentY = 150 * res2
    Print "Outer Boundary of Charge"

Me.DrawWidth = 1
Me.FontName = "times new roman"
Line (569 * res1, 197 * res2)-(800 * res1, 197 * res2), rgb(0, 0, 0)
Line (800 * res1, 197 * res2)-(795 * res1, 192 * res2), rgb(0, 0, 0)
Line (800 * res1, 197 * res2)-(795 * res1, 202 * res2), rgb(0, 0, 0)
Me.ForeColor = rgb(79, 11, 75)
    Me.Font = Bold
    Me.FontSize = 12
    CurrentX = 805 * res1
   CurrentY = 187 * res2
    Print "Fire Sand"

Me.DrawWidth = 1
Me.FontName = "times new roman"
Line (557 * res1, 244 * res2)-(800 * res1, 244 * res2), rgb(0, 0, 0)
Line (800 * res1, 244 * res2)-(795 * res1, 239 * res2), rgb(0, 0, 0)
Line (800 * res1, 244 * res2)-(795 * res1, 249 * res2), rgb(0, 0, 0)
Me.ForeColor = rgb(79, 11, 75)
    Me.Font = Bold
    Me.FontSize = 12
     CurrentX = 805 * res1
    CurrentY = 234 * res2
    Print "Fine Crystal"
Me.DrawWidth = 1
Me.FontName = "times new roman"
Line (552 * res1, 375 * res2)-(800 * res1, 375 * res2), rgb(0, 0, 0)
Line (800 * res1, 375 * res2)-(795 * res1, 370 * res2), rgb(0, 0, 0)
Line (800 * res1, 375 * res2)-(795 * res1, 380 * res2), rgb(0, 0, 0)
Me.ForeColor = rgb(79, 11, 75)
    Me.Font = Bold
   Me.FontSize = 12
   CurrentX = 805 * res1
    CurrentY = 365 * res2
    Print "Coarse Crystal"
Me.DrawWidth = 1
Me.FontName = "times new roman"
Line (534 * res1, 321 * res2)-(800 * res1, 321 * res2), rgb(0, 0, 0)
Line (800 * res1, 321 * res2)-(795 * res1, 316 * res2), rgb(0, 0, 0)
Line (800 * res1, 321 * res2)-(795 * res1, 326 * res2), rgb(0, 0, 0)
Me.ForeColor = rgb(79, 11, 75)
    Me.Font = Bold
    Me.FontSize = 12
     CurrentX = 805 * res1
    CurrentY = 311 * res2
    Print "Core"

Me.DrawWidth = 1
Me.FontName = "times new roman"
Line (730 * res1, 411 * res2)-(800 * res1, 411 * res2), rgb(0, 0, 0)
Line (800 * res1, 411 * res2)-(795 * res1, 406 * res2), rgb(0, 0, 0)
Line (800 * res1, 411 * res2)-(795 * res1, 416 * res2), rgb(0, 0, 0)
Me.ForeColor = rgb(79, 11, 75)
    Me.Font = Bold
    Me.FontSize = 12
     CurrentX = 805 * res1
    CurrentY = 401 * res2
    Print "Refractory Lining"
    
    Me.DrawWidth = 1
Me.FontName = "times new roman"
Line (745 * res1, 445 * res2)-(800 * res1, 445 * res2), rgb(0, 0, 0)
Line (800 * res1, 445 * res2)-(795 * res1, 440 * res2), rgb(0, 0, 0)
Line (800 * res1, 445 * res2)-(795 * res1, 450 * res2), rgb(0, 0, 0)
Me.ForeColor = rgb(79, 11, 75)
    Me.Font = Bold
    Me.FontSize = 12
     CurrentX = 805 * res1
    CurrentY = 435 * res2
    Print "Steel Shell"
Me.DrawWidth = 2
FillStyle = 0
FillColor = rgb(10, 10, 255)
Line (40 * res1, 455 * res2)-(110 * res1, 490 * res2), rgb(10, 10, 255), B
Me.ForeColor = rgb(255, 255, 255)
    Me.Font = Bold
    Me.FontSize = 14
    CurrentX = 50 * res1
    CurrentY = 460 * res2
    Print "Print"

End Sub
Private Sub Form_Load()
   
 
    Show
    draw
End Sub
Private Sub Form_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
Dim CX, CY, corx, cory, rad1, rad2, diff1, theta, costheta, res1, res2 As Double
Dim msg, style, Title, Ctxt, Response, help, MyString As String
Dim theta1, rad3 As Double
 Close #111
Close #112
Close #100
 graexpi = 0
clx = ScaleWidth
   cly = ScaleHeight
    sysy = 652
    sysx = 1020
    res1 = clx / sysx
    res2 = cly / sysy

If (X > 80 * res1 And X < 120 * res1 And Y > 100 * res2 And Y < 220 * res2) Then
help2.Show
End If
If ((X > (40 * res1) And (X < 110 * res1)) And (Y > 455 * res2 And Y < 490 * res2)) Then
Me.PrintForm
End If
 CX = ScaleWidth / 2   ' Set X position.
    CY = ScaleHeight / 2   ' Set Y position.
'MsgBox ("x==" & X & "y==" & Y)
rad1 = ((X - CX) ^ 2 + (Y - CY) ^ 2) ^ 0.5
'MsgBox (rad1)
diff1 = ((X - CX) ^ 2 + (Y - (CY - rad1)) ^ 2) ^ 0.5
costheta = (2 * (rad1 ^ 2) - diff1 ^ 2) / (2 * (rad1 ^ 2))
theta = 180 * (Atn(-costheta / Sqr(-costheta * costheta + 1)) + 2 * Atn(1)) / 3.14
'theta = 180 * arccos(costheta) / 3.14
'MsgBox ("theta==" & theta)
If (rad1 <= 25) Then
rad2 = (rad1 * 0.0848567 / 25)
MsgBox "Radius of Cross Section=" & CCur(rad2) & "Mts  and  Angle(theta)=" & CCur(theta), vbInformation
msg = "Proceed to Graphical Explanation of the process!!"

style = vbYesNo + vbQuestion   ' Define buttons.
    Title = "Clicked Dimensions...."
    help = "demo.hlp"
    Ctxt = 1000
    Response = MsgBox(msg, style, Title, help, Ctxt)
If Response = vbYes Then
     MyString = "Yes"
    Load dimen
     dimen.Show
   Else
   MyString = "No"
   End If
ElseIf (rad1 > 25 And rad1 <= 220) Then
rad2 = (rad1 * 1.6346485) / 220
MsgBox "Radius of Cross Section=" & CCur(rad2) & "Mts  and  Angle(theta)=" & CCur(theta), vbInformation
msg = "Proceed to Graphical Explanation of the process!!"
style = vbYesNo + vbQuestion  ' Define buttons.
    Title = ""
    help = "demo.hlp"
    Ctxt = 1000
    Response = MsgBox(msg, style, Title, help, Ctxt)
If Response = vbYes Then
     MyString = "Yes"
gratype = 6
    Load dimen
     dimen.Show
   Else
   MyString = "No"
   End If

ElseIf (rad1 > 220 And rad1 <= 250) Then
MsgBox "Refractory Lining", vbInformation
ElseIf (rad1 > 250 And rad1 <= 260) Then
MsgBox "Steel Shell", vbInformation

End If

End Sub

