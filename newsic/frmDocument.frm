VERSION 5.00
Begin VB.Form frmDocument 
   AutoRedraw      =   -1  'True
   BackColor       =   &H00C0C0C0&
   Caption         =   "frmDocument"
   ClientHeight    =   3195
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   56.356
   ScaleMode       =   6  'Millimeter
   ScaleWidth      =   82.55
   WindowState     =   2  'Maximized
End
Attribute VB_Name = "frmDocument"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim drawn As Single
Private Sub Form_Load()
    drawn = 0
    BackColor = RGB(0, 0, 0)
End Sub
Private Sub Form_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    ScaleMode = 6 'mm mode
    If drawn = 0 Then
        Circle (X, Y), r1 * 15, RGB(255, 0, 0) '0.08485669643 meters
        Circle (X, Y), r2 * 15, RGB(0, 255, 0) '1.634648442 meters
        Circle (X, Y), 1.734648442 * 15, RGB(0, 0, 255) '1.734648442 meters
        Circle (X, Y), 1.744648442 * 15, RGB(255, 255, 255) '1.744648442 meters
        Line (X - (1.744648442 + 9.14 + 1) * 15, Y - 1.744648442 * 15)-Step(9.14 * 15, 1.744648442 * 2 * 15), RGB(255, 255, 255), BF
        Line (X - (1.744648442 + 9.14 + 1) * 15, Y - 1.734648442 * 15)-Step(9.14 * 15, 1.734648442 * 2 * 15), RGB(0, 0, 255), BF
        Line (X - (1.744648442 + 9.14 + 1) * 15, Y - 1.634648442 * 15)-Step(9.14 * 15, 1.634648442 * 2 * 15), RGB(0, 255, 0), BF
        Line (X - (1.744648442 + 9.14 + 1) * 15, Y - 0.08485669643 * 15)-Step(9.14 * 15, 0.08485669643 * 2 * 15), RGB(255, 0, 0), BF
        drawn = drawn + 1
    End If
End Sub
Private Sub Form_Resize()
    On Error Resume Next
End Sub
