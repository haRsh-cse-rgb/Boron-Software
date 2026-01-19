VERSION 5.00
Begin VB.Form frmfig2 
   AutoRedraw      =   -1  'True
   BackColor       =   &H00FFC0C0&
   Caption         =   "Cross Sectional View"
   ClientHeight    =   3195
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
   DrawStyle       =   2  'Dot
   FillStyle       =   0  'Solid
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   213
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   312
End
Attribute VB_Name = "frmfig2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub draw()
    Dim CX, CY, Radius, conttemp(250 + 1), difftem, rang, rang1, res1, res2 As Double ' Declare variable.
   Dim r(100), g(100), b(100), a, re, gree, blu As Integer
     Dim X1, y1 As Double
   clx = ScaleWidth
   cly = ScaleHeight
    sysy = 652
    sysx = 1020
    res1 = clx / sysx
    res2 = cly / sysy
   rang = frac(201, 1) - frac(201, 501)
   rang1 = CInt(rang * 100)
 'MsgBox (rang1)
 ' ReDim r(rang), g(rang), b(rang) As Double
    For i = 0 To rang1
    r(i + 1) = 11 + i / 4
    g(i + 1) = 60 + (195 * i / rang1)
    b(i + 1) = 12
    Next i
    ScaleMode = 3  ' Set scale to MM.
    BackColor = rgb(221, 241, 247)
    CX = ScaleWidth / 2   ' Set X position.
    CY = ScaleHeight / 2   ' Set Y position.
    Me.DrawWidth = 1
    'FillStyle = 0
  Me.DrawWidth = 2
  
   a = 0
   'Me.DrawWidth = 1
  For i = 1 To 500 Step 2
  a = a + 1
  conttemp(a) = (frac(201, i) + frac(201, i + 1)) / 2
  Next i


 For i = 249 To 0 Step -1
  If (conttemp(i) = 1) Then
     Circle (CX, CY), i * res1, rgb(141, 54, 7)
   
  ElseIf (conttemp(i) < 1 And conttemp(i) >= 0.6) Then
  Circle (CX, CY), i * res1, rgb(6, 158, 17)
 
  ElseIf (conttemp(i) < 0.6 And conttemp(i) >= 0.22) Then
  Circle (CX, CY), i * res1, rgb(4, 93, 176)
  
ElseIf (conttemp(i) < 0.22) Then
  Circle (CX, CY), i * res1, rgb(175, 196, 245)
 
  End If
  Next i
 PSet (CX, CY), rgb(141, 54, 7)
  
 


'
'  Me.DrawWidth = 4
'   Me.DrawStyle = 0
'  Circle (CX, CY), 230, rgb(100, 100, 100), 2.87, 0.25
'  Circle (CX, CY), 260, rgb(0, 0, 0), 2.5, 4
'  Circle (CX, CY), 260, rgb(0, 0, 0), 5.43, 6.28
'  Circle (CX, CY), 260, rgb(0, 0, 0), 0, 0.62
'Me.DrawWidth = 1
'a = 0
'FillStyle = 7
'For i = 260 To 230 Step -1.5
'       Circle (CX, CY), i, rgb(0, 0, 0), 2.5 + 0.002 * a, 4.2
'  Circle (CX, CY), i, rgb(0, 0, 0), 5.3, 6.28
 ' Circle (CX, CY), i, rgb(0, 0, 0), 0, (0.62 - 0.002 * a)
'a = a + 1
'Next i

Me.ForeColor = rgb(79, 11, 75)
    Me.Font = Bold
    Me.FontSize = 20
    Me.FontName = "times new roman"
     CurrentX = 100 * res1
    CurrentY = 22 * res2
    Print "FRACTION REACTED CONTOURS FOR THE FURNACE"
' Line (85 * res1, 65 * res2)-(750 * res1, 65 * res2), rgb(79, 11, 75)
Me.DrawWidth = 2
FillStyle = 0
FillColor = rgb(141, 54, 7)
Line (40 * res1, 120 * res2)-(70 * res1, 145 * res2), rgb(0, 0, 0), B
Me.ForeColor = rgb(79, 11, 75)
    Me.FontName = "times new roman"
    Me.Font = Bold
    Me.FontSize = 10
    CurrentX = 80 * res1
    CurrentY = 120 * res2
    Print "Fraction reacted = 1"

Me.DrawWidth = 2
FillStyle = 0
FillColor = rgb(6, 158, 17)
Line (40 * res1, 155 * res2)-(70 * res1, 180 * res2), rgb(0, 0, 0), B
Me.ForeColor = rgb(79, 11, 75)
    Me.Font = Bold
    Me.FontSize = 10
    CurrentX = 80 * res1
    CurrentY = 155 * res2
    Print "1 < Fraction Reacted <= 0.6"
 
Me.DrawWidth = 2
FillStyle = 0
FillColor = rgb(4, 93, 176)
Line (40 * res1, 190 * res2)-(70 * res1, 215 * res2), rgb(0, 0, 0), B
Me.ForeColor = rgb(79, 11, 75)
    Me.Font = Bold
    Me.FontSize = 10
    CurrentX = 80 * res1
    CurrentY = 190 * res2
    Print "0.6 < Fraction Reacted <= 0.22"
    'Me.DrawWidth = 1

Me.DrawWidth = 2
FillStyle = 0
FillColor = rgb(175, 196, 245) 'rgb(10, 225, 10)
Line (40 * res1, 225 * res2)-(70 * res1, 250 * res1), rgb(0, 0, 0), B
Me.ForeColor = rgb(79, 11, 75) ' rgb(175, 196, 245)
    Me.Font = Bold
    Me.FontSize = 10
    CurrentX = 80 * res1
    CurrentY = 225 * res1
    Print "Fraction Reacted < 0.22"


Me.DrawWidth = 2
FillStyle = 0
FillColor = rgb(10, 10, 255)
Line (40 * res1, 400 * res2)-(110 * res1, 435 * res2), rgb(10, 10, 255), B
Me.ForeColor = rgb(255, 255, 255)
    Me.Font = Bold
    Me.FontSize = 14
    CurrentX = 50 * res1
    CurrentY = 405 * res2
    Print "Close"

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
'Me.FontName = "times new roman"
'Line (569, 197)-(800, 197), rgb(0, 0, 0)
'Line (800, 197)-(795, 192), rgb(0, 0, 0)
'Line (800, 197)-(795, 202), rgb(0, 0, 0)
'Me.ForeColor = rgb(79, 11, 75)
'    Me.Font = Bold
'    Me.FontSize = 16
'     CurrentX = 805
'    CurrentY = 187
'    Print "Fire Sand"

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
 '   Print "Coarse Crystal"

'Me.DrawWidth = 1
'Me.FontName = "times new roman"
'Line (534, 321)-(800, 321), rgb(0, 0, 0)
'Line (800, 321)-(795, 316), rgb(0, 0, 0)
'Line (800, 321)-(795, 326), rgb(0, 0, 0)
'Me.ForeColor = rgb(79, 11, 75)
'    Me.Font = Bold
'    Me.FontSize = 16
'     CurrentX = 805
 '   CurrentY = 311
 '   Print "Core"'

End Sub
Private Sub Form_Load()
   
 
    Show
    draw
End Sub
Private Sub Form_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
Dim CX, CY, corx, cory, rad1, rad2, a, conttemp(251), res1, res2 As Double
Dim confrac1, confrac2 As Double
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
If ((X > (40 * res1) And X < (110 * res1)) And (Y > (400 * res2) And Y < (435 * res2))) Then
Unload Me
End If
If ((X > (40 * res1) And (X < 110 * res1)) And (Y > 455 * res2 And Y < 490 * res2)) Then
Me.PrintForm
End If
rad1 = ((X - CX) ^ 2 + (Y - CY) ^ 2) ^ 0.5
 For i = 1 To 500 Step 2
  a = a + 1
  conttemp(a) = (frac(201, i) + frac(201, i + 1)) / 2
  Next i


If (rad1 <= 250) Then
confrac1 = conttemp(rad1)
'frac(201, 1) - frac(201, 500)

'confrac2 = frac(201, 1) - (confrac1 * rad1 / 250)
MsgBox "Fraction of Silica reacted =" & CCur(confrac1), vbInformation

'ElseIf (rad1 > 80 And rad1 <= 230) Then
'contemp1 = temperature(201, 80) - temperature(201, 500)
'contemp2 = temperature(201, 80) - ((contemp1 * (rad1 - 80)) / 150)
'MsgBox "Temperature=" & contemp2, vbInformation

End If

End Sub


