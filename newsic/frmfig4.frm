VERSION 5.00
Begin VB.Form frmfig4 
   AutoRedraw      =   -1  'True
   BackColor       =   &H00FFC0C0&
   Caption         =   "Form4"
   ClientHeight    =   3195
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
   LinkTopic       =   "Form4"
   MDIChild        =   -1  'True
   ScaleHeight     =   3195
   ScaleWidth      =   4680
   WindowState     =   2  'Maximized
End
Attribute VB_Name = "frmfig4"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub draw()
    Dim CX, CY, Radius, X(201), rse1, res2 As Double ' Declare variable.
   
   Dim X1, y1, tempu, tempu1 As Double
    ScaleMode = 3  ' Set scale to MM.
    BackColor = rgb(221, 241, 247)
    CX = ScaleWidth / 2   ' Set X position.
    CY = ScaleHeight / 2   ' Set Y position.
    clx = ScaleWidth
   cly = ScaleHeight
    sysy = 652
    sysx = 1020
    res1 = clx / sysx
    res2 = cly / sysy
    Me.DrawWidth = 1
    FillStyle = 0
  Me.DrawWidth = 2
    
    FillColor = rgb(221, 241, 247)
     Circle (CX, CY), 230 * res1, rgb(255, 255, 255)
    '0.29-0.213
   ' FillColor = RGB(255, 0, 0)
    Circle (CX, CY), 160 * res1, rgb(255, 0, 0)   '0.51-0.29
  '  FillColor = RGB(0, 255, 0)
   ' Circle (CX, CY), 110, RGB(0, 255, 0)    '0.79-0.51
  '  FillColor = RGB(0, 0, 255)
    Me.DrawWidth = 4
FillColor = rgb(10, 10, 10)
Me.DrawStyle = 0
 Line (340 * res1, 523 * res2)-(678 * res1, 580 * res2), rgb(0, 0, 0), B
' Line (340, 580)-(678, 580), RGB(0, 0, 0)
 Line (678 * res1, 580 * res2)-(678 * res1, 523 * res2), rgb(0, 0, 0)
 Line (720 * res1, 175 * res2)-(701 * res1, 201 * res2), rgb(0, 0, 0)
 Line (320 * res1, 195 * res2)-(302 * res1, 170 * res2), rgb(0, 0, 0)
   Me.DrawWidth = 2
   
   
  For i = 80 To 0 Step -1
  
  Circle (CX, CY), i * res1, rgb(255, 2.3 * i, 0)
 ' Circle (CX, CY), i, rgb(255, 2.7 * i, 0), 0, 3.14
  Me.DrawWidth = 4
  Line (50 * res1, (120 + i) * res2)-(75 * res1, (120 + i) * res2), rgb(255, 2.3 * i, 0)
  Me.DrawWidth = 2
  Next i
    Me.DrawStyle = 2
  Me.DrawWidth = 1
  FillStyle = 1
   Circle (CX, CY), 80 * res1, rgb(0, 0, 0)  '1.0-0.79
Me.DrawWidth = 2

For i = 110 To 82 Step -1
  Circle (CX, CY), i * res1, rgb(255, 2 * i, 0)
 ' Circle (CX, CY), i, rgb(255, 2.7 * i, 0), 0, 3.14
  Me.DrawWidth = 4
  Line (50 * res1, (120 + i) * res2)-(75 * res1, (120 + i) * res2), rgb(255, 2 * i, 0)
   Me.DrawWidth = 2
   Next i
    Me.DrawStyle = 2
  Me.DrawWidth = 1
  FillStyle = 1
   Circle (CX, CY), 110 * res1, rgb(0, 0, 0)  '1.0-0.79
  
  Me.DrawWidth = 2
 a = 50
 For i = 160 To 112 Step -1
  a = a - 1
  Circle (CX, CY), i * res1, rgb((255 - 3 * a), 255, 1.3 * a)
   'Circle (CX, CY), i, rgb((255 - 5 * a), 255, a), 0, 3.14
   Me.DrawWidth = 4
   Line (50 * res1, (120 + i) * res2)-(75 * res1, (120 + i) * res2), rgb((255 - 3 * a), 255, 1.3 * a)
   Me.DrawWidth = 2
   Next i
    Me.DrawStyle = 2
  Me.DrawWidth = 1
  FillStyle = 1
   Circle (CX, CY), 160 * res1, rgb(0, 0, 0)  '1.0-0.79
  a = 70
   Me.DrawWidth = 2
  For i = 228 To 162 Step -1
  a = a - 1
   Circle (CX, CY), i * res1, rgb((100 - a), (255 - 2.3 * a), 2.8 * a)
   'Circle (CX, CY), i, rgb((70 - a), (255 - 3 * a), 3.5 * a), 0, 3.14
   Me.DrawWidth = 4
   Line (50 * res1, (120 + i) * res2)-(75 * res1, (120 + i) * res2), rgb((70 - a), (255 - 3 * a), 3.5 * a)
   Me.DrawWidth = 2
   Next i
    Me.DrawStyle = 2
  Me.DrawWidth = 1
  FillStyle = 1
    Circle (CX, CY), 230 * res1, rgb(0, 0, 0)  '1.0-0.79
   Me.DrawWidth = 2
  
  
  
  
  
  
  '  FillColor = RGB(255, 255, 255)
  '  FillStyle = 7
   ' FillColor = rgb(0, 0, 0)
    'Circle (CX, CY), 25, rgb(0, 0, 0)
    'Line (CX - 30, CY - 20)-(CX + 30, CY + 20), RGB(0, 0, 0), B
  
  Me.DrawWidth = 4
   Me.DrawStyle = 0
  Circle (CX, CY), 230 * res1, rgb(100, 100, 100), 2.87, 0.25
  Circle (CX, CY), 260 * res1, rgb(0, 0, 0), 2.5, 4
  Circle (CX, CY), 260 * res1, rgb(0, 0, 0), 5.43, 6.28
  Circle (CX, CY), 260 * res1, rgb(0, 0, 0), 0, 0.62
Me.DrawWidth = 1
a = 0
FillStyle = 7
For i = 260 To 230 Step -1.5
       Circle (CX, CY), i * res1, rgb(0, 0, 0), 2.5 + 0.002 * a, 4.2
  Circle (CX, CY), i * res1, rgb(0, 0, 0), 5.3, 6.28
  Circle (CX, CY), i * res1, rgb(0, 0, 0), 0, (0.62 - 0.002 * a)
a = a + 1
Next i

Me.ForeColor = rgb(79, 11, 75)
    Me.Font = Bold
    Me.FontSize = 20
    Me.FontName = "times new roman"
     CurrentX = 75 * res1
    CurrentY = 23 * res2
    Print "TEMPERATURE CONTOURS FOR THE ACHESON PROCESS"
Me.DrawWidth = 4
 'Line (60 * res1, 65 * res2)-(780 * res1, 65 * res2), rgb(79, 11, 75)
 
'Me.DrawWidth = 1
'Me.FontName = "times new roman"
'Line (578, 121)-(800, 121), rgb(0, 0, 0)
'Line (800, 121)-(795, 116), rgb(0, 0, 0)
'Line (800, 121)-(795, 126), rgb(0, 0, 0)
Me.ForeColor = rgb(79, 11, 75)
    Me.Font = Bold
     Me.FontName = "Times new roman"
    Me.FontSize = 8
     For i = 0 To 2
     CurrentX = 95 * res1
    CurrentY = (118 + 40 * i) * res2
    Print CInt(temperature(201, 1 + 39 * i)) & "K"
    Next i
 tempu = temperature(201, 81) - temperature(201, 501)
 For i = 1 To 3
     CurrentX = 95 * res1
    CurrentY = (195 + 49 * i) * res2
    tempu1 = temperature(201, 501) + tempu * (148 - (49 * i)) / 148
    Print CInt(tempu1) & "K"
    Next i
tempu = 0
'Me.DrawWidth = 1
'Me.FontName = "times new roman"
'Line (569, 197)-(800, 197), rgb(0, 0, 0)
'Line (800, 197)-(795, 192), rgb(0, 0, 0)
'Line (800, 197)-(795, 202), rgb(0, 0, 0)
'Me.ForeColor = rgb(79, 11, 75)
'    Me.Font = Bold
'    Me.FontSize = 16
'     CurrentX = 805
'    CurrentY = 187
 '   Print "Fire Sand"

'Me.DrawWidth = 1
'Me.FontName = "times new roman"
'Line (557, 244)-(800, 244), rgb(0, 0, 0)
'Line (800, 244)-(795, 239), rgb(0, 0, 0)
'Line (800, 244)-(795, 249), rgb(0, 0, 0)
'Me.ForeColor = rgb(79, 11, 75)
'    Me.Font = Bold
'    Me.FontSize = 16
'     CurrentX = 805
'    CurrentY = 234
'    Print "Fine Crystal"

'Me.DrawWidth = 1
'Me.FontName = "times new roman"
'Line (552, 375)-(800, 375), rgb(0, 0, 0)
'Line (800, 375)-(795, 370), rgb(0, 0, 0)
'Line (800, 375)-(795, 380), rgb(0, 0, 0)
'Me.ForeColor = rgb(79, 11, 75)
'    Me.Font = Bold
'    Me.FontSize = 16
'     CurrentX = 805
'    CurrentY = 365
'    Print "Coarse Crystal"

'Me.DrawWidth = 1
'Me.FontName = "times new roman"
'Line (534, 321)-(800, 321), rgb(0, 0, 0)
'Line (800, 321)-(795, 316), rgb(0, 0, 0)
'Line (800, 321)-(795, 326), rgb(0, 0, 0)
'Me.ForeColor = rgb(79, 11, 75)
'    Me.Font = Bold
'    Me.FontSize = 16
'     CurrentX = 805
'    CurrentY = 311
'    Print "Core"
Me.DrawWidth = 2
FillStyle = 0
FillColor = rgb(10, 255, 10)
Line (40 * res1, 400 * res2)-(110 * res1, 435 * res2), rgb(10, 10, 255), B
Me.ForeColor = rgb(255, 255, 255)
    Me.Font = Bold
    Me.FontSize = 14
    CurrentX = 50 * res1
    CurrentY = 405 * res2
    Print "Close"
Me.DrawWidth = 2
FillStyle = 0
FillColor = rgb(79, 11, 75)
Line (40 * res1, 455 * res2)-(110 * res1, 490 * res2), rgb(79, 11, 75), B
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
Dim contemp1, contemp2 As Double
Dim msg, style, Title, Ctxt, Response, help, MyString As String
Dim theta1, rad3 As Double
 CX = ScaleWidth / 2   ' Set X position.
    CY = ScaleHeight / 2   ' Set Y position.
 clx = ScaleWidth
   cly = ScaleHeight
    sysy = 652
    sysx = 1020
    res1 = clx / sysx
    res2 = cly / sysy
If ((X > (40 * res1) And (X < 110 * res1)) And (Y > 455 * res2 And Y < 490 * res2)) Then
Me.PrintForm
End If
If ((X > (40 * res1) And X < (110 * res1)) And (Y > (400 * res2) And Y < (435 * res2))) Then
Unload Me
End If
rad1 = ((X - CX) ^ 2 + (Y - CY) ^ 2) ^ 0.5
If (rad1 <= 80) Then
contemp1 = temperature(201, 1) - temperature(201, 80)
contemp2 = temperature(201, 1) - (contemp1 * rad1 / 80)
MsgBox "Temperature=" & contemp2 & " k", vbInformation

ElseIf (rad1 > 80 And rad1 <= 230) Then
contemp1 = temperature(201, 80) - temperature(201, 500)
contemp2 = temperature(201, 80) - ((contemp1 * (rad1 - 80)) / 150)
MsgBox "Temperature=" & contemp2 & "K", vbInformation

End If

End Sub


