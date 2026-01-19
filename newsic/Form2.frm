VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{65E121D4-0C60-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCHRT20.OCX"
Begin VB.Form Form2 
   AutoRedraw      =   -1  'True
   BackColor       =   &H00808000&
   Caption         =   "Graphs"
   ClientHeight    =   3600
   ClientLeft      =   165
   ClientTop       =   345
   ClientWidth     =   4680
   BeginProperty Font 
      Name            =   "Times New Roman"
      Size            =   11.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form2"
   ScaleHeight     =   4000
   ScaleMode       =   0  'User
   ScaleWidth      =   4680
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdtips 
      BackColor       =   &H80000009&
      Caption         =   "Tips"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   120
      Style           =   1  'Graphical
      TabIndex        =   17
      Top             =   360
      Width           =   855
   End
   Begin VB.CommandButton cmdsave 
      BackColor       =   &H00C0FFFF&
      Caption         =   "&Save As"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   630
      Left            =   240
      Picture         =   "Form2.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   16
      ToolTipText     =   "Save as other file"
      Top             =   1560
      Width           =   735
   End
   Begin VB.CommandButton cmdView 
      BackColor       =   &H00FF8080&
      Caption         =   "&Preview"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   4440
      Picture         =   "Form2.frx":0532
      Style           =   1  'Graphical
      TabIndex        =   15
      ToolTipText     =   "Search"
      Top             =   6840
      Width           =   1095
   End
   Begin VB.HScrollBar HScroll1 
      Height          =   255
      Left            =   1560
      Max             =   14
      TabIndex        =   13
      Top             =   6480
      Width           =   7575
   End
   Begin VB.VScrollBar VScroll1 
      Height          =   5055
      Left            =   13080
      Max             =   50
      TabIndex        =   12
      Top             =   0
      Width           =   30
   End
   Begin VB.CommandButton cmdcancel 
      BackColor       =   &H00FFC0C0&
      Caption         =   "&Cancel"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   5760
      Picture         =   "Form2.frx":0A64
      Style           =   1  'Graphical
      TabIndex        =   11
      ToolTipText     =   "Cancel"
      Top             =   6840
      Width           =   1095
   End
   Begin VB.CommandButton cmdshadow 
      BackColor       =   &H80000018&
      Caption         =   "Without Shadow"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Index           =   1
      Left            =   240
      Style           =   1  'Graphical
      TabIndex        =   10
      ToolTipText     =   "Chart Without Shadows"
      Top             =   3240
      Width           =   735
   End
   Begin VB.CommandButton cmdshadow 
      BackColor       =   &H80000018&
      Caption         =   "With Shadow"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Index           =   0
      Left            =   240
      Style           =   1  'Graphical
      TabIndex        =   9
      ToolTipText     =   "Chart With Shadows"
      Top             =   2640
      Width           =   735
   End
   Begin VB.CommandButton cmdborder 
      BackColor       =   &H00C0FFFF&
      Caption         =   " Without Border"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Index           =   1
      Left            =   240
      Style           =   1  'Graphical
      TabIndex        =   8
      ToolTipText     =   "Chart Without Borders"
      Top             =   4320
      Width           =   735
   End
   Begin VB.CommandButton cmdborder 
      BackColor       =   &H00C0FFFF&
      Caption         =   "With Border"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Index           =   0
      Left            =   240
      Style           =   1  'Graphical
      TabIndex        =   7
      ToolTipText     =   "Chart With Borders"
      Top             =   4800
      Width           =   735
   End
   Begin VB.CommandButton cmdch 
      BackColor       =   &H00FFFFFF&
      Caption         =   "2D XY"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Index           =   2
      Left            =   1320
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Two dimensional Pie Chart"
      Top             =   6840
      Width           =   1335
   End
   Begin VB.CommandButton cmdrowcol 
      BackColor       =   &H00FFFF80&
      Caption         =   "Col/Row"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   1
      Left            =   3000
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Columns into Rows"
      Top             =   7200
      Width           =   1215
   End
   Begin VB.CommandButton cmdrowcol 
      BackColor       =   &H00FFFF80&
      Caption         =   "Row/Col"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   0
      Left            =   3000
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Rows into Columns"
      Top             =   6840
      Width           =   1215
   End
   Begin VB.Timer Timer2 
      Enabled         =   0   'False
      Interval        =   100
      Left            =   10920
      Top             =   0
   End
   Begin VB.Timer Timer1 
      Enabled         =   0   'False
      Interval        =   1
      Left            =   7080
      Top             =   -120
   End
   Begin MSComDlg.CommonDialog dlgChart 
      Left            =   7440
      Top             =   -120
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.OptionButton optdef 
      BackColor       =   &H00FFFFFF&
      Caption         =   " Default  Settings"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800080&
      Height          =   735
      Left            =   240
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Default Settings Of Chart"
      Top             =   6720
      Width           =   735
   End
   Begin VB.CommandButton cmdeffect 
      BackColor       =   &H0000FFFF&
      Caption         =   "&Hatched"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   0
      Left            =   240
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Fine Division of Y axis"
      Top             =   6120
      Width           =   735
   End
   Begin VB.CommandButton cmdeffect 
      BackColor       =   &H0000FFFF&
      Caption         =   "&Solid"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   1
      Left            =   240
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Solid Background"
      Top             =   5760
      Width           =   735
   End
   Begin VB.PictureBox Picture1 
      BackColor       =   &H00808000&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6480
      Left            =   1080
      ScaleHeight     =   5000
      ScaleMode       =   0  'User
      ScaleWidth      =   11835
      TabIndex        =   14
      Top             =   0
      Width           =   11894
      Begin MSChart20Lib.MSChart MSChart1 
         Bindings        =   "Form2.frx":0BAE
         Height          =   7005
         Left            =   480
         OleObjectBlob   =   "Form2.frx":0BBE
         TabIndex        =   0
         Top             =   120
         Width           =   8000
      End
   End
End
Attribute VB_Name = "Form2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Option Explicit


Dim ii As Double
Dim iii As Integer
Dim e As Double
Dim r As Double
Public chht As Long
Public chwd As Long
Dim chht1 As Long
Dim chwd1 As Long
 
Private Sub cmdborder_Click(Index As Integer)
  optdef.Value = False
  With MSChart1.Plot.Backdrop
    Select Case Index
      Case 0
        .Frame.style = VtFrameStyleThickOuter
      ' Set style to show a shadow.
      Case 1
        .Frame.style = VtFrameStyleNull
'        .Shadow.Style = VtShadowStyleDrop
    End Select
  End With
End Sub

Private Sub cmdcancel_Click()
graexpi = 0
  Unload Me
End Sub

Private Sub cmdch_Click(Index As Integer)
  optdef.Value = False
  MSChart1.ShowLegend = True
  
  Select Case Index
    'Case 0
     ' MSChart1.chartType = VtChChartType2dBar
   
   ' Case 1
  '    MSChart1.chartType = VtChChartType3dBar
    Case 2
      MSChart1.chartType = VtChChartType2dXY
        intra = 2
        pora = 2
        powr = 2
        gred = 2
        Unload Me
        Form2.Show
    
  '  Case 3
   '   MSChart1.chartType = VtChChartType2dLine
    '  MSChart1.Backdrop.Fill.Style = VtFillStyleNull
   '   MSChart1.Plot.UniformAxis = False
 'For Each serx In MSChart1.Plot.SeriesCollection
  '     serx.SeriesMarker.Show = False
      'to change marker size and color becomes black
   '   serx.SeriesMarker.Auto = False
   ' Next
   '   For i = 1 To MSChart1.Plot.SeriesCollection.Count
    '    With MSChart1.Plot.SeriesCollection.Item(i).Pen
     '       .Style = 1
      '       .Width = 40
       '     .VtColor.Automatic = False
        '    .VtColor.Set 0, 0, 0
         '   End With
   ' Next
    
  End Select
End Sub

Private Sub cmdeffect_Click(Index As Integer)
  optdef.Value = False
  With MSChart1.Plot
    Select Case Index
      Case 0
        ' Set the style to solid.
        .Wall.Brush.style = VtBrushStyleHatched
      Case 1
        .Wall.Brush.style = VtBrushStyleSolid
    End Select
    ' Set the color to white.
    .Wall.Brush.FillColor.Set 255, 255, 255
  End With
End Sub
Private Sub cmdrowcol_Click(Index As Integer)
  optdef.Value = False
  Select Case Index
    Case 0
      MSChart1.Plot.DataSeriesInRow = True
intra = 3
pora = 3
powr = 3
gred = 3
Unload Me
Form2.Show
   Case 1
      MSChart1.Plot.DataSeriesInRow = False
      Select Case gratype
        Case 1
        Call grappp2
        Case 6
            grappp7
        Case 2
         intra = 4
         Call grapsicrev
        Case 3
        pora = 4
        Call grappororev
        Case 4
        powr = 4
        Call grappowerrev
        Case 5
        gred = 4
        Call grapgridrev
        End Select
  End Select
End Sub

Private Sub cmdsave_Click()
  On Error GoTo saverr
  Dim strsavefile As String
  With dlgChart ' CommonDialog object
    .Filter = "Pictures (*.bmp)|*.bmp"
    .DefaultExt = "bmp"
    .CancelError = True
    .ShowSave
    strsavefile = .FileName
    If strsavefile = "" Then Exit Sub
  End With
  MSChart1.EditCopy
  SavePicture Clipboard.GetData, strsavefile
  Exit Sub
saverr:
  MsgBox Err.Description

End Sub

Private Sub cmdshadow_Click(Index As Integer)
  optdef.Value = False
  With MSChart1.Plot.Backdrop
    Select Case Index
      Case 0
        .Shadow.style = VtShadowStyleDrop
      ' Set style to show a shadow.
      Case 1
        .Shadow.style = VtShadowStyleNull
    End Select
  End With
End Sub



Private Sub cmdtips_Click()
  Form1.Show
End Sub

Private Sub cmdView_Click()
  On Error GoTo vierror
  chht = MSChart1.Height
  chwd = MSChart1.Width
  chht1 = chht
  chwd1 = chwd
  Clipboard.Clear
  MSChart1.EditCopy
  graph2.Show
  Exit Sub
vierror:
 MsgBox Err.Description
End Sub



Private Sub Form_Activate()
  If chht1 > 0 Then
    MSChart1.Height = chht1
    MSChart1.Width = chwd1
  End If
End Sub
Private Sub Form_Resize()
   Me.Width = Screen.Width * 0.8
    Me.Height = Screen.Height * 0.9
    MSChart1.Height = Me.Height * 0.6
    MSChart1.Width = Me.Width * 0.8
    
End Sub
Private Sub Form_Load()
    Me.Width = ScreenWidth * 0.8
    Me.Height = ScreenHeight * 0.9
    MSChart1.Height = Me.Height * 0.6
    MSChart1.Width = Me.Width * 0.8
    Me.Show
  Select Case gratype
    Case 1
        Call grappp1
   Case 6
        Call grappp6
   Case 2
        Call grapsic
    Case 3
        Call grapporo
    Case 4
        Call grappower
   Case 5
        Call grapgrid
   End Select
End Sub

' Paste these functions into the Declarations section
' of the Form or Code Module.
Public Function RedFromRGB(ByVal rgb As Long) _
   As Integer
   ' The ampersand after &HFF coerces the number as a
   ' long, preventing Visual Basic from evaluating the
   ' number as a negative value. The logical And is
   ' used to return bit values.
   RedFromRGB = &HFF& And rgb
End Function

Public Function GreenFromRGB(ByVal rgb As Long) _
   As Integer
   ' The result of the And operation is divided by
   ' 256, to return the value of the middle bytes.
   ' Note the use of the Integer divisor.
   GreenFromRGB = (&HFF00& And rgb) \ 256
End Function

Public Function BlueFromRGB(ByVal rgb As Long) _
   As Integer
   ' This function works like the GreenFromRGB above,
   ' except you don't need the ampersand. The
   ' number is already a long. The result divided by
   ' 65536 to obtain the highest bytes.
   BlueFromRGB = (&HFF0000 And rgb) \ 65536
End Function

Private Sub Form_Unload(Cancel As Integer)
  Clipboard.Clear
End Sub

Private Sub MSChart1_SeriesActivated(Series As _
   Integer, MouseFlags As Integer, Cancel As Integer)
On Error GoTo colerr
   ' The CommonDialog control is named dlgChart.
   Dim red, green, blue As Integer
   With dlgChart ' CommonDialog object
      .CancelError = True
      .ShowColor
      red = RedFromRGB(.Color)
      green = GreenFromRGB(.Color)
      blue = BlueFromRGB(.Color)
   End With

   ' NOTE: Only the 2D and 3D line charts use the
   ' Pen object. All other types use the Brush.

   If MSChart1.chartType <> VtChChartType2dLine Or _
   MSChart1.chartType <> VtChChartType3dLine Then
      MSChart1.Plot.SeriesCollection(Series). _
         DataPoints(-1).Brush.FillColor. _
         Set red, green, blue
   Else
      MSChart1.Plot.SeriesCollection(Series).Pen. _
         VtColor.Set red, green, blue
   End If
   Exit Sub
colerr:
  MsgBox Err.Description
End Sub
Private Sub optdef_Click()
  MSChart1.ToDefaults
   MSChart1.Backdrop.Fill.style = VtFillStyleNull
    MSChart1.chartType = VtChChartType2dXY
   MSChart1.Plot.UniformAxis = False
  For Each serx In MSChart1.Plot.SeriesCollection
   serx.SeriesMarker.Show = True
            'to change marker size and color becomes black
      serx.SeriesMarker.Auto = False
    Next
    MSChart1.ShowLegend = False
  For i = 1 To MSChart1.Plot.SeriesCollection.Count
        With MSChart1.Plot.SeriesCollection.Item(i).Pen
            .style = VtPenStyleNull
             .Width = 10
            .VtColor.Automatic = False
            .VtColor.Set 0, 0, 0
            End With
    Next



End Sub

Private Sub Timer1_Timer()
  MSChart1.Plot.View3d.Set r + ii, e
  ii = ii + 1
End Sub
Private Sub VScroll1_Change()
Picture1.Top = 0 - VScroll1.Value * 200
If VScroll1.Value = 0 Then
'  Picture1.Top = Frame1.Top
End If
End Sub
Private Sub HScroll1_Change()
Picture1.Left = 0 - HScroll1.Value * 400
If HScroll1.Value = 0 Then
  Picture1.Left = 840
End If
End Sub

Private Sub Timer2_Timer()
  
  MSChart1.Plot.View3d.Set r, e + iii
  iii = iii + 1
End Sub
Sub grappp1()
Dim i, j, prob1 As Integer
epsln0 = 0.39
  r1 = 0.0848567
    r2 = 1.6346485
    dr3 = 0.1
    dr4 = 0.01
    l = 9.14
  wc = 36840
    wsio2 = 58160
    siccon = 21.3
    sicon = (siccon / 100)
   t = 40
    power = 85.668421
    dtempss = 323
    dtempi = 298
    m = 500
    p = 200
ReDim temperature(p, m) As Double
ReDim frac(p, m) As Double
 For i = 1 To p
 For j = 1 To m
 temperature(i, j) = 0
 frac(i, j) = 0
 Next j
 Next i
 For i = 1 To 500
 X1(j) = 0
 X(j) = 0
 dtemp(j) = 0
 temp(j) = 0
 Next i
 
  MsgBox "The Process may take a few minutes ,  Please wait!!!", vbInformation
   Module2.sic
If (graexpi = 1 Or graexpi = 3) Then
 ReDim gphdata(p, 10) As Double
valcou = 0
For i = 0 To 49
If (temper(i + 1) = 0) Then
Else
valcou = valcou + 1
End If
Next i
Else
 ReDim gphdata(p, 8) As Double
 End If
 Open App.Path & "\TempVsTime.txt" For Output As #30
  Open App.Path & "\FractionVsTime.txt" For Output As #31
  Print #30, "S.No.", "CoreTemp(k) ", "PeripheryTemp ", "MiddleTemp(k) ", "RefractoryTemp(k) ", "Time(hrs)"
 Print #31, "S.No.", "CoreFraction", "PeripheryFraction", "MiddleFraction", "RefractoryFract", "Time(hrs)"
  For i = 1 To p + 1
        gphx(1, i) = t / p * (i - 1)
      Next i
If (fractu = 1) Then
       For i = 1 To p + 1
        gphy(2, i) = frac(i, 48)
        gphy(3, i) = frac(i, 250)
        gphy(4, i) = frac(i, 500)
        Next i
     For i = 1 To p + 1
       gphy(1, i) = frac(i, 1)
          Next i
    ' For i = 70 To 160 Step 1
     '   gphy(1, i) = (temperature(i, 1) + temperature(i + 1, 1) + temperature(i + 2, 1) + temperature(i + 3, 1)) / 4
      '    Next i
   ' For i = 160 To p + 1
   ' gphy(1, i) = temperature(i, 1)
   '        Next i
Else
     For i = 1 To p + 1
        gphy(2, i) = temperature(i, 60)
        gphy(3, i) = temperature(i, 250)
        gphy(4, i) = temperature(i, 500)
        Next i
     For i = 1 To 70
       gphy(1, i) = temperature(i, 1)
          Next i
     For i = 70 To 160 Step 1
        gphy(1, i) = (temperature(i, 1) + temperature(i + 1, 1) + temperature(i + 2, 1) + temperature(i + 3, 1)) / 4
          Next i
    For i = 160 To p + 1
    gphy(1, i) = temperature(i, 1)
           Next i
End If
   For i = 0 To p
       
        gphdata(i, 0) = gphx(1, i + 1)
        gphdata(i, 1) = gphy(1, i + 1)
        gphdata(i, 2) = gphx(1, i + 1)
        gphdata(i, 3) = gphy(2, i + 1)
        gphdata(i, 4) = gphx(1, i + 1)
        gphdata(i, 5) = gphy(3, i + 1)
        gphdata(i, 6) = gphx(1, i + 1)
        gphdata(i, 7) = gphy(4, i + 1)
      If (fractu = 1) Then
      Print #31, i + 1, CCur(gphdata(i, 1)), CCur(gphdata(i, 3)), CCur(gphdata(i, 5)), CCur(gphdata(i, 7)), CCur(gphdata(i, 0))
      ElseIf (fractu = 0) Then
      Print #30, i + 1, CCur(gphdata(i, 1)), CCur(gphdata(i, 3)), CCur(gphdata(i, 5)), CCur(gphdata(i, 7)), CCur(gphdata(i, 0))
      End If
        If (i < valcou And (graexpi = 1 Or graexpi = 3)) Then
        gphdata(i, 8) = (timer(valcou) / valcou) * i
        If (graexpi = 1 And fractu = 0) Then
        gphdata(i, 9) = temper(i + 1)
        ElseIf (graexpi = 3 And fractu = 1) Then
        gphdata(i, 9) = fracti(i + 1)
        End If
        End If
    Next i
    Close #30
    Close #31
  If (fractu = 1) Then
  gphdata(0, 1) = 0
  gphdata(0, 7) = 0
 Else
 gphdata(0, 1) = 0
  gphdata(0, 7) = 0
  End If
 gphdata(200, 1) = gphdata(199, 1)
  gphdata(200, 7) = gphdata(199, 7)
  gphdata(200, 3) = gphdata(199, 3)
 gphdata(200, 5) = gphdata(199, 5)
 MSChart1 = gphdata
    MSChart1.Plot.UniformAxis = False
 MSChart1.ShowLegend = True
 MSChart1.DataGrid.ColumnLabel(1, 1) = "Core"
   MSChart1.DataGrid.ColumnLabel(3, 1) = "Periphery"
   MSChart1.DataGrid.ColumnLabel(5, 1) = "Middle"
   MSChart1.DataGrid.ColumnLabel(7, 1) = "Refractory"
  If (graexpi = 3 Or graexpi = 1) Then
    MSChart1.DataGrid.ColumnLabel(9, 1) = "Expi. Data"
 End If
 If (fractu = 1) Then
 For axisID = VtChAxisIdX To VtChAxisIdZ
      With MSChart1.Plot.Axis(axisID, 1)
        ' .AxisTitle.Font.Bold = True
         .AxisTitle.VtFont.Size = 12
         .AxisTitle.Visible = True
        ' .AxisTitle.Font.Name = "arial black"
          Select Case axisID
            Case 0
               .AxisTitle.Text = "Time(hrs)"
            Case 1
                .AxisTitle.Text = "Fraction of Silica reacted"
         End Select
      End With
      Next
 
 Else
  For axisID = VtChAxisIdX To VtChAxisIdZ
      With MSChart1.Plot.Axis(axisID, 1)
        ' .AxisTitle.Font.Bold = True
         .AxisTitle.VtFont.Size = 12
         .AxisTitle.Visible = True
        ' .AxisTitle.Font.Name = "arial black"
          Select Case axisID
            Case 0
               .AxisTitle.Text = "Time(Hrs)"
            Case 1
                .AxisTitle.Text = "Temperature (Kelvin)"
         End Select
      End With
      Next
 End If
 'For Each serx In MSChart1.Plot.SeriesCollection
      If (graexpi = 1 Or graexpi = 3) Then
   MSChart1.Plot.SeriesCollection(9).SeriesMarker.Show = True
     MSChart1.Plot.SeriesCollection(9).SeriesMarker.Auto = False
     End If
      'to change marker size and color becomes black
    '  serx.SeriesMarker.Auto = False
    'Next
 For i = 1 To MSChart1.Plot.SeriesCollection.Count
        With MSChart1.Plot.SeriesCollection _
            .Item(i).DataPoints.Item(-1).Marker
                   .Size = 75
        End With
Next
 ' MSChart1.Plot.SeriesCollection.Item(1).DataPoints.Item(-1).Marker.style = VtMarkerStyleCircle
  ' MSChart1.Plot.SeriesCollection.Item(3).DataPoints.Item(-1).Marker.style = VtMarkerStyleDiamond
   'MSChart1.Plot.SeriesCollection.Item(5).DataPoints.Item(-1).Marker.style = VtMarkerStyle3dBall
  ' MSChart1.Plot.SeriesCollection.Item(7).DataPoints.Item(-1).Marker.style = VtMarkerStyleSquare
    MSChart1.Plot.SeriesCollection.Item(9).DataPoints.Item(-1).Marker.style = VtMarkerStyleStar
    
    'lines
    For i = 1 To MSChart1.Plot.SeriesCollection.Count
        With MSChart1.Plot.SeriesCollection.Item(i).Pen
            If (i = 9) Then
            .style = VtPenStyleNull
            Else
            .style = i
            End If
            .Width = 75
            .VtColor.Automatic = False
            .VtColor.Set 0, 0, 0
        End With
    Next
     MSChart1.Title.VtFont.Size = 12
 If (fractu = 1) Then
MSChart1.TitleText = "Variation of Fraction reacted with Time at various locations in furnace"
Else
   MSChart1.TitleText = "Variation of Temperature with Time at various locations in furnace"
 End If
End Sub

Sub grappp2()
 
 If (graexpi = 1 Or graexpi = 3) Then
 ReDim gphdata(p, 10) As Double
 Else
 ReDim gphdata(p, 8) As Double
 End If
  
      
      For i = 1 To p + 1
        gphx(1, i) = t / p * (i - 1)
      Next i
     If (fractu = 1) Then
       For i = 1 To p + 1
        gphy(2, i) = frac(i, 48)
        gphy(3, i) = frac(i, 250)
        gphy(4, i) = frac(i, 500)
        Next i
     For i = 1 To p + 1
       gphy(1, i) = frac(i, 1)
          Next i
   Else
    For i = 1 To p + 1
        gphy(2, i) = temperature(i, 60)
        gphy(3, i) = temperature(i, 250)
        gphy(4, i) = temperature(i, 500)
        Next i
     For i = 1 To 70
       gphy(1, i) = temperature(i, 1)
          Next i
     For i = 70 To 160 Step 1
        gphy(1, i) = (temperature(i, 1) + temperature(i + 1, 1) + temperature(i + 2, 1) + temperature(i + 3, 1)) / 4
          Next i
    For i = 160 To p + 1
    gphy(1, i) = temperature(i, 1)
           Next i
   
   End If
       For i = 0 To p
        gphdata(i, 0) = gphy(1, i + 1)
        gphdata(i, 1) = gphx(1, i + 1)
        gphdata(i, 2) = gphy(2, i + 1)
        gphdata(i, 3) = gphx(1, i + 1)
        gphdata(i, 4) = gphy(3, i + 1)
        gphdata(i, 5) = gphx(1, i + 1)
        gphdata(i, 6) = gphy(4, i + 1)
        gphdata(i, 7) = gphx(1, i + 1)
         If (i < valcou And (graexpi = 1 Or graexpi = 3)) Then
        gphdata(i, 9) = (timer(valcou) / valcou) * i
        If (graexpi = 1 And fractu = 0) Then
        gphdata(i, 8) = temper(i + 1)
        ElseIf (graexpi = 3 And fractu = 1) Then
        gphdata(i, 8) = fracti(i + 1)
        End If
        End If
    Next i
  If (fractu = 1) Then
     gphdata(0, 0) = 0
  gphdata(0, 6) = 0
Else
     gphdata(0, 0) = 323
  gphdata(0, 6) = 298
End If
 gphdata(200, 0) = gphdata(199, 0)
  gphdata(200, 6) = gphdata(199, 6)
  gphdata(200, 2) = gphdata(199, 2)
 gphdata(200, 4) = gphdata(199, 4)
 
 MSChart1 = gphdata
     MSChart1.Plot.UniformAxis = False
 MSChart1.ShowLegend = True
 MSChart1.DataGrid.ColumnLabel(1, 1) = "Core"
   MSChart1.DataGrid.ColumnLabel(3, 1) = "Periphery"
   MSChart1.DataGrid.ColumnLabel(5, 1) = "Middle"
   MSChart1.DataGrid.ColumnLabel(7, 1) = "Refractory"
   If (graexpi = 3 Or graexpi = 1) Then
    MSChart1.DataGrid.ColumnLabel(9, 1) = "Expi. Data"
 End If
  If (fractu = 1) Then
  
  For axisID = VtChAxisIdX To VtChAxisIdZ
      With MSChart1.Plot.Axis(axisID, 1)
        ' .AxisTitle.Font.Bold = True
         .AxisTitle.VtFont.Size = 12
         .AxisTitle.Visible = True
        ' .AxisTitle.Font.Name = "arial black"
          Select Case axisID
            Case 0
               .AxisTitle.Text = "Fraction of Silica reacted"
            Case 1
                .AxisTitle.Text = "Time(hrs)"
         End Select
      End With
      Next
 Else
  For axisID = VtChAxisIdX To VtChAxisIdZ
      With MSChart1.Plot.Axis(axisID, 1)
        ' .AxisTitle.Font.Bold = True
         .AxisTitle.VtFont.Size = 12
         .AxisTitle.Visible = True
        ' .AxisTitle.Font.Name = "arial black"
          Select Case axisID
            Case 0
               .AxisTitle.Text = "Temperature (K)"
            Case 1
                .AxisTitle.Text = "Time(hrs)"
         End Select
      End With
      Next
 End If
 For Each serx In MSChart1.Plot.SeriesCollection
       serx.SeriesMarker.Show = True
      'to change marker size and color becomes black
     ' serx.SeriesMarker.Auto = False
   Next
 If (graexpi = 1 Or graexpi = 3) Then
   MSChart1.Plot.SeriesCollection(9).SeriesMarker.Show = True
     MSChart1.Plot.SeriesCollection(9).SeriesMarker.Auto = False
     End If
     
 For i = 1 To MSChart1.Plot.SeriesCollection.Count
        With MSChart1.Plot.SeriesCollection _
            .Item(i).DataPoints.Item(-1).Marker
                   .Size = 100
                   .Pen.Width = 2
        End With
Next
  MSChart1.Plot.SeriesCollection.Item(1).DataPoints.Item(-1).Marker.style = VtMarkerStyleCircle
   MSChart1.Plot.SeriesCollection.Item(3).DataPoints.Item(-1).Marker.style = VtMarkerStyleCircle
   MSChart1.Plot.SeriesCollection.Item(5).DataPoints.Item(-1).Marker.style = VtMarkerStyleFilledSquare
   MSChart1.Plot.SeriesCollection.Item(7).DataPoints.Item(-1).Marker.style = VtMarkerStyleSquare
       MSChart1.Plot.SeriesCollection.Item(9).DataPoints.Item(-1).Marker.style = VtMarkerStyleStar
       
    'lines
    For i = 1 To MSChart1.Plot.SeriesCollection.Count
        With MSChart1.Plot.SeriesCollection.Item(i).Pen
            .style = VtPenStyleNull
            .Width = 0
            '.VtColor.Automatic = False
            '.VtColor.Set 0, 0, 0
        End With
    Next
    
       
    'chart title
   MSChart1.Title.VtFont.Size = 12
   If (fractu = 1) Then
   MSChart1.Title.VtFont.Size = 12
   MSChart1.TitleText = "Variation of Fraction reacted with Time at various locations in furnace"
   Else
   MSChart1.TitleText = "Variation of Temperature with Time at various locations in furnace"
   End If
  
End Sub
Sub grappp6()
epsln0 = 0.39
  r1 = 0.0848567
    r2 = 1.6346485
    dr3 = 0.1
    dr4 = 0.01
    l = 9.14
  wc = 36840
    wsio2 = 58160
    siccon = 21.3
    sicon = (siccon / 100)
   t = 40
    power = 85.668421
    dtempss = 323
    dtempi = 298
    m = 500
    p = 200
ReDim temperature(p, m), frac(p, m) As Double

 For i = 1 To 200
 For j = 1 To 500
 temperature(i, j) = 0
 frac(i, j) = 0
 Next j
 Next i
 For i = 1 To 500
 X1(j) = 0
 X(j) = 0
 dtemp(j) = 0
 temp(j) = 0
 Next i
 
 MsgBox "The Process may take a few minutes ,  Please wait!!!", vbInformation
 
  Module2.sic
If ((graexpi = 2 Or graexpi = 4) And angrad <> 2) Then
 ReDim gphdata(m, 8) As Double
valcou = 0
For i = 0 To 34
If (temper1(i + 1) = 0) Then
Else
valcou = valcou + 1
End If
Next i
Else
ReDim gphdata(m, 6) As Double
End If
    Open App.Path & "\TempVsDist.txt" For Output As #30
  Open App.Path & "\FractionVsDist.txt" For Output As #31
  Print #30, "S.No.", "Temp(40hrs) ", "Temp(20hrs)", "Temp(1hrs) ", "Distance(mts)"
 Print #31, "S.No.", "Fract(40hrs) ", "Fract(20hrs)", "Fract(1hrs) ", "Distance(mts)"
    If (fractu = 1) Then
     For i = 1 To m + 1
        If (angrad = 2) Then
        gphx(1, i) = 180 / m * (i - 1)
        Else
        gphx(1, i) = 0.08486 + (1.63465 - 0.08486) * (i - 1) / m
        End If
        gphy(1, i) = frac(200, i)
        gphy(2, i) = frac(100, i)
        gphy(3, i) = frac(5, i)
        Next i
   ' gphx(1, 500) = 1.63465
    Else
    For i = 1 To m + 1
         If (angrad = 2) Then
        gphx(1, i) = 180 / m * (i - 1)
        Else
        gphx(1, i) = 0.08486 + (1.63465 - 0.08486) * (i - 1) / m
        End If
        gphy(1, i) = temperature(200, i)
        gphy(2, i) = temperature(100, i)
        gphy(3, i) = temperature(5, i)
        Next i
   ' gphx(1, 500) = 1.63465
    End If
   For i = 0 To m
        gphdata(i, 0) = gphx(1, i + 1)
        gphdata(i, 1) = gphy(1, i + 1)
        gphdata(i, 2) = gphx(1, i + 1)
        gphdata(i, 3) = gphy(2, i + 1)
        gphdata(i, 4) = gphx(1, i + 1)
        gphdata(i, 5) = gphy(3, i + 1)
 If (fractu = 1) Then
 Print #31, i + 1, CCur(gphdata(i, 1)), CCur(gphdata(i, 3)), CCur(gphdata(i, 5)), CCur(gphdata(i, 0))
 Else
  Print #30, i + 1, "    ", CCur(gphdata(i, 1)), CCur(gphdata(i, 3)), CCur(gphdata(i, 5)), CCur(gphdata(i, 0))
 End If
 If (i < valcou And (graexpi = 2 Or graexpi = 4) And angrad <> 2) Then
        gphdata(i, 6) = (radii(valcou) / valcou) * i
        If (graexpi = 2 And fractu = 0) Then
        gphdata(i, 7) = temper1(i + 1)
        ElseIf (graexpi = 4 And fractu = 1) Then
        gphdata(i, 7) = fracti1(i + 1)
        End If
        End If
       ' gphdata(i, 6) = (1, i + 1)
       ' gphdata(i, 7) = gphy(4, i + 1)
    Next i
    Close #30
    Close #31
  gphdata(200, 1) = gphdata(199, 1)
   gphdata(200, 3) = gphdata(199, 3)
 gphdata(200, 5) = gphdata(199, 5)
 MSChart1 = gphdata
    MSChart1.Plot.UniformAxis = False
 MSChart1.ShowLegend = True
 MSChart1.DataGrid.ColumnLabel(1, 1) = "40 Hours"
   MSChart1.DataGrid.ColumnLabel(3, 1) = "20 Hours"
   MSChart1.DataGrid.ColumnLabel(5, 1) = "1 Hour"
   If ((graexpi = 2 Or graexpi = 4) And angrad <> 2) Then
   MSChart1.DataGrid.ColumnLabel(7, 1) = "Expi. Data"
    End If
  If (fractu = 1) Then
  For axisID = VtChAxisIdX To VtChAxisIdZ
      With MSChart1.Plot.Axis(axisID, 1)
        ' .AxisTitle.Font.Bold = True
         .AxisTitle.VtFont.Size = 14
         .AxisTitle.Visible = True
        ' .AxisTitle.Font.Name = "arial black"
          Select Case axisID
            
            Case 0
              If (angrad = 2) Then
               .AxisTitle.Text = "Angle (in deg.)"
            Else
                .AxisTitle.Text = "Radius (in mts)"
            End If
            Case 1
                .AxisTitle.Text = "Fraction of Silica reacted"
         End Select
      End With
      Next
   Else
   For axisID = VtChAxisIdX To VtChAxisIdZ
      With MSChart1.Plot.Axis(axisID, 1)
        ' .AxisTitle.Font.Bold = True
         .AxisTitle.VtFont.Size = 14
         .AxisTitle.Visible = True
        ' .AxisTitle.Font.Name = "arial black"
          Select Case axisID
            Case 0
                If (angrad = 2) Then
               .AxisTitle.Text = "Angle (in deg.)"
            Else
               .AxisTitle.Text = "Radius (in mts)"
               End If
            Case 1
                .AxisTitle.Text = "Temperature (K)"
         End Select
      End With
      Next
   End If
 For Each serx In MSChart1.Plot.SeriesCollection
      ' serx.SeriesMarker.Show = True
      'to change marker size and color becomes black
      'serx.SeriesMarker.Auto = False
    Next
  If (graexpi = 2 Or graexpi = 4) Then
   MSChart1.Plot.SeriesCollection(7).SeriesMarker.Show = True
     MSChart1.Plot.SeriesCollection(7).SeriesMarker.Auto = False
     End If
 
 
 For i = 1 To MSChart1.Plot.SeriesCollection.Count
        With MSChart1.Plot.SeriesCollection _
            .Item(i).DataPoints.Item(-1).Marker
                   .Size = 100
        End With
Next
  MSChart1.Plot.SeriesCollection.Item(1).DataPoints.Item(-1).Marker.style = VtMarkerStyleCircle
   MSChart1.Plot.SeriesCollection.Item(3).DataPoints.Item(-1).Marker.style = VtMarkerStyleDiamond
   MSChart1.Plot.SeriesCollection.Item(5).DataPoints.Item(-1).Marker.style = VtMarkerStyleStar
   MSChart1.Plot.SeriesCollection.Item(7).DataPoints.Item(-1).Marker.style = VtMarkerStyleSquare
    'lines
    For i = 1 To MSChart1.Plot.SeriesCollection.Count
        With MSChart1.Plot.SeriesCollection.Item(i).Pen
            If (i = 7) Then
                .style = VtPenStyleNull
            Else
                .style = i
            End If
            .Width = 75
            '.VtColor.Automatic = False
            '.VtColor.Set 0, 0, 0
        End With
    Next
    
If (fractu = 1) Then
 MSChart1.Title.VtFont.Size = 12
   MSChart1.TitleText = "Fraction reacted profiles(for different process time) in furnace"
Else
'chart title
   MSChart1.Title.VtFont.Size = 14
   MSChart1.TitleText = "Temperature Profiles at different time at various locations in the Furnace"
End If
End Sub
Sub grappp7()
  
   If (graexpi = 2 Or graexpi = 4) Then
 ReDim gphdata(m, 8) As Double
 Else
 ReDim gphdata(m, 6) As Double
 End If
  
  If (fractu = 1) Then
     For i = 1 To m + 1
        If (angrad = 2) Then
        gphx(1, i) = 180 / m * (i - 1)
        Else
        gphx(1, i) = 0.08486 + (1.63465 - 0.08486) * (i - 1) / m
        End If
        gphy(1, i) = frac(200, i)
        gphy(2, i) = frac(100, i)
        gphy(3, i) = frac(5, i)
        Next i
   ' gphx(1, 500) = 1.63465
Else
For i = 1 To m + 1
         If (angrad = 2) Then
        gphx(1, i) = 180 / m * (i - 1)
        Else
        gphx(1, i) = 0.08486 + (1.63465 - 0.08486) * (i - 1) / m
        End If
        gphy(1, i) = temperature(200, i)
        gphy(2, i) = temperature(100, i)
        gphy(3, i) = temperature(5, i)
        Next i
   ' gphx(1, 500) = 1.63465
End If
    
   For i = 0 To m
        gphdata(i, 0) = gphy(1, i + 1)
        gphdata(i, 1) = gphx(1, i + 1)
        gphdata(i, 2) = gphy(2, i + 1)
        gphdata(i, 3) = gphx(1, i + 1)
        gphdata(i, 4) = gphy(3, i + 1)
        gphdata(i, 5) = gphx(1, i + 1)
     If (i < valcou And (graexpi = 2 Or graexpi = 4) And angrad <> 2) Then
        gphdata(i, 7) = (radii(valcou) / valcou) * i
        If (graexpi = 2 And fractu = 0) Then
        gphdata(i, 6) = temper1(i + 1)
        ElseIf (graexpi = 4 And fractu = 1) Then
        gphdata(i, 6) = fracti1(i + 1)
        End If
        End If
    
    '    gphdata(i, 6) = gphy(4, i + 1)
     '   gphdata(i, 7) = gphx(1, i + 1)
    Next i
  ' gphdata(0, 0) = 323
 ' gphdata(0, 6) = 298
 gphdata(200, 0) = gphdata(199, 0)
  'gphdata(200, 6) = gphdata(199, 6)
  gphdata(200, 2) = gphdata(199, 2)
 gphdata(200, 4) = gphdata(199, 4)
 MSChart1 = gphdata
     MSChart1.Plot.UniformAxis = False
 MSChart1.ShowLegend = True
 MSChart1.DataGrid.ColumnLabel(1, 1) = "40 Hours"
   MSChart1.DataGrid.ColumnLabel(3, 1) = "20 Hours"
   MSChart1.DataGrid.ColumnLabel(5, 1) = "1 Hours"
    If ((graexpi = 2 Or graexpi = 4) And angrad <> 2) Then
   MSChart1.DataGrid.ColumnLabel(7, 1) = "Expi. Data"
    End If
   'MSChart1.DataGrid.ColumnLabel(7, 1) = "Refractory"
If (fractu = 1) Then
  For axisID = VtChAxisIdX To VtChAxisIdZ
      With MSChart1.Plot.Axis(axisID, 1)
        ' .AxisTitle.Font.Bold = True
         .AxisTitle.VtFont.Size = 12
         .AxisTitle.Visible = True
        ' .AxisTitle.Font.Name = "arial black"
          Select Case axisID
            Case 0
               .AxisTitle.Text = "Fraction of silica reacted"
            Case 1
                If (angrad = 2) Then
                .AxisTitle.Text = "Angle(in deg.)"
                Else
                .AxisTitle.Text = "Radius(in mts)"
                End If
         End Select
      End With
      Next
 Else
 For axisID = VtChAxisIdX To VtChAxisIdZ
      With MSChart1.Plot.Axis(axisID, 1)
        ' .AxisTitle.Font.Bold = True
         .AxisTitle.VtFont.Size = 12
         .AxisTitle.Visible = True
        ' .AxisTitle.Font.Name = "arial black"
          Select Case axisID
            Case 0
               .AxisTitle.Text = "Temperature (K)"
            Case 1
                 If (angrad = 2) Then
               .AxisTitle.Text = "Angle (in deg.)"
            Else
                .AxisTitle.Text = "Radius(in mts)"
                End If
         End Select
      End With
      Next
 End If
 For Each serx In MSChart1.Plot.SeriesCollection
       serx.SeriesMarker.Show = True
      'to change marker size and color becomes black
     ' serx.SeriesMarker.Auto = False
    Next
 If (graexpi = 2 Or graexpi = 4) Then
   MSChart1.Plot.SeriesCollection(7).SeriesMarker.Show = True
     MSChart1.Plot.SeriesCollection(7).SeriesMarker.Auto = False
     End If
 
 For i = 1 To MSChart1.Plot.SeriesCollection.Count - 1
        With MSChart1.Plot.SeriesCollection _
            .Item(i).DataPoints.Item(-1).Marker
                   .Size = 100
            .Pen.Width = 2
                      
        End With
Next
  MSChart1.Plot.SeriesCollection.Item(1).DataPoints.Item(-1).Marker.style = VtMarkerStyleCircle
   MSChart1.Plot.SeriesCollection.Item(3).DataPoints.Item(-1).Marker.style = VtMarkerStyleCircle
   MSChart1.Plot.SeriesCollection.Item(5).DataPoints.Item(-1).Marker.style = VtMarkerStyleFilledSquare
   MSChart1.Plot.SeriesCollection.Item(7).DataPoints.Item(-1).Marker.style = VtMarkerStyleSquare
    'lines
    For i = 1 To MSChart1.Plot.SeriesCollection.Count - 1
        With MSChart1.Plot.SeriesCollection.Item(i).Pen
            .style = VtPenStyleNull
            .Width = 0
            .VtColor.Automatic = False
            .VtColor.Set 0, 0, 0
        End With
    Next
    
   If (fractu = 1) Then
    'chart title
   MSChart1.Title.VtFont.Size = 12
   MSChart1.TitleText = "Fraction reacted profiles (for different process time) in the furnace"
   Else
    'chart title
   MSChart1.Title.VtFont.Size = 12
   MSChart1.TitleText = "Temperature Profiles  (for different process time) in furnace"
    End If
  

End Sub
Sub grapsic()
Dim i, j As Integer

 ReDim gphdata(p, 6) As Double
  If (intra = 1) Then
  For i = 1 To p + 1
        gphx(1, i) = 40 / p * (i - 1)
      Next i
 
  epsln0 = 0.39
  r1 = 0.0848567
    r2 = 1.6346485
    dr3 = 0.1
    dr4 = 0.01
    l = 9.14
  wc = 36840
    wsio2 = 58160
    siccon = si1
    sicon = (siccon / 100)
   t = 40
    power = 85.668421
    dtempss = 323
    dtempi = 298
    m = 500
    p = 200
 For i = 1 To 200
 For j = 1 To 500
 temperature(i, j) = 0
 frac(i, j) = 0
 Next j
 Next i
 For i = 1 To 500
 X1(j) = 0
 X(j) = 0
 dtemp(j) = 0
 temp(j) = 0
 Next i
 
 'SIC=0%
 ' sicon = 0#
 MsgBox "The Process may take a few minutes ,  Please wait!!!", vbInformation
 
  Module2.sic

  If (fractu = 1) Then
  For i = 1 To p + 1
        gphy(1, i) = frac(i, 1)
  Next i
  Else
   For i = 1 To 70
       gphy(1, i) = temperature(i, 1)
         Next i
     For i = 70 To 160 Step 1
        gphy(1, i) = (temperature(i, 1) + temperature(i + 1, 1) + temperature(i + 2, 1) + temperature(i + 3, 1)) / 4
          Next i
    For i = 160 To p + 1
    gphy(1, i) = temperature(i, 1)
           Next i
End If


'SIC=36%
   epsln0 = 0.39
    r1 = 0.0848567
    r2 = 1.6346485
    dr3 = 0.1
    dr4 = 0.01
    l = 9.14
  wc = 36840
    wsio2 = 58160
    siccon = si2
    sicon = (siccon / 100)
   t = 40
    power = 85.668421
    dtempss = 323
    dtempi = 298
    m = 500
    p = 200
 For i = 1 To 200
 For j = 1 To 500
 temperature(i, j) = 0
 frac(i, j) = 0
 Next j
 Next i
 For i = 1 To 500
 X1(j) = 0
 X(j) = 0
 dtemp(j) = 0
 temp(j) = 0
 Next i
   
   
   
   'sicon = 0.36
   Module2.sic
 If (fractu = 1) Then
  For i = 1 To p + 1
        gphy(3, i) = frac(i, 1)
  Next i
  Else
For i = 1 To 70
       gphy(3, i) = temperature(i, 1)
          Next i
     For i = 70 To 160 Step 1
        gphy(3, i) = (temperature(i, 1) + temperature(i + 1, 1) + temperature(i + 2, 1) + temperature(i + 3, 1)) / 4
          Next i
    For i = 160 To p + 1
    gphy(3, i) = temperature(i, 1)
           Next i
  End If
  
  'SIC=21.3%
   epsln0 = 0.39
     r1 = 0.0848567
    r2 = 1.6346485
    dr3 = 0.1
    dr4 = 0.01
    l = 9.14
  wc = 36840
    wsio2 = 58160
    siccon = si3
    sicon = (siccon / 100)
   t = 40
    power = 85.668421
    dtempss = 323
    dtempi = 298
    m = 500
    p = 200
 For i = 1 To 200
 For j = 1 To 500
 temperature(i, j) = 0
 frac(i, j) = 0
 Next j
 Next i
 For i = 1 To 500
 X1(j) = 0
 X(j) = 0
 dtemp(j) = 0
 temp(j) = 0
 Next i
    'sicon = 0.213
   Module2.sic
     MsgBox ("Process complete..,Click to proceed!!")
   If (fractu = 1) Then
  For i = 1 To p + 1
        gphy(2, i) = frac(i, 1)
  Next i
  Else
     For i = 1 To 70
       gphy(2, i) = temperature(i, 1)
          Next i
     For i = 70 To 160 Step 1
        gphy(2, i) = (temperature(i, 1) + temperature(i + 1, 1) + temperature(i + 2, 1) + temperature(i + 3, 1)) / 4
          Next i
    For i = 160 To p + 1
    gphy(2, i) = temperature(i, 1)
           Next i
    End If
 End If
   For i = 0 To p
       
       gphdata(i, 0) = gphx(1, i + 1)
        gphdata(i, 1) = gphy(1, i + 1)
        gphdata(i, 2) = gphx(1, i + 1)
        gphdata(i, 3) = gphy(2, i + 1)
        gphdata(i, 4) = gphx(1, i + 1)
        gphdata(i, 5) = gphy(3, i + 1)
        gphdata(i, 6) = gphx(1, i + 1)
       ' gphdata(i, 7) = gphy(4, i + 1)
    Next i
  If (fractu = 1) Then
  gphdata(0, 1) = 0
  Else
   gphdata(0, 1) = 323
 End If
 ''gphdata(200, 1) = gphdata(199, 1)
 ' gphdata(200, 7) = gphdata(199, 7)
  gphdata(200, 3) = gphdata(199, 3)
 gphdata(200, 5) = gphdata(199, 5)
 MSChart1 = gphdata
    MSChart1.Plot.UniformAxis = False
 MSChart1.ShowLegend = True
 MSChart1.DataGrid.ColumnLabel(1, 1) = "SiC=" & si1 & "%"
   MSChart1.DataGrid.ColumnLabel(3, 1) = "SiC=" & si2 & "% "
   MSChart1.DataGrid.ColumnLabel(5, 1) = "SiC=" & si3 & "%"
   'MSChart1.DataGrid.ColumnLabel(7, 1) = "Refractory"
 If (fractu = 1) Then
  For axisID = VtChAxisIdX To VtChAxisIdZ
      With MSChart1.Plot.Axis(axisID, 1)
        ' .AxisTitle.Font.Bold = True
         .AxisTitle.VtFont.Size = 12
         .AxisTitle.Visible = True
        ' .AxisTitle.Font.Name = "arial black"
          Select Case axisID
            Case 0
               .AxisTitle.Text = "Time(hrs)"
            Case 1
                .AxisTitle.Text = "Fraction of silica reacted"
         End Select
      End With
      Next
  
  Else
  For axisID = VtChAxisIdX To VtChAxisIdZ
      With MSChart1.Plot.Axis(axisID, 1)
        ' .AxisTitle.Font.Bold = True
         .AxisTitle.VtFont.Size = 12
         .AxisTitle.Visible = True
        ' .AxisTitle.Font.Name = "arial black"
          Select Case axisID
            Case 0
               .AxisTitle.Text = "Time(hrs)"
            Case 1
                .AxisTitle.Text = "Temperature (K)"
         End Select
      End With
      Next
 End If
 For Each serx In MSChart1.Plot.SeriesCollection
      ' serx.SeriesMarker.Show = True
      'to change marker size and color becomes black
      'serx.SeriesMarker.Auto = False
    Next
 For i = 1 To MSChart1.Plot.SeriesCollection.Count - 1
        With MSChart1.Plot.SeriesCollection _
            .Item(i).DataPoints.Item(-1).Marker
                   .Size = 200
        End With
Next
  MSChart1.Plot.SeriesCollection.Item(1).DataPoints.Item(-1).Marker.style = VtMarkerStyleCircle
   MSChart1.Plot.SeriesCollection.Item(3).DataPoints.Item(-1).Marker.style = VtMarkerStyleDiamond
   MSChart1.Plot.SeriesCollection.Item(5).DataPoints.Item(-1).Marker.style = VtMarkerStyleStar
   MSChart1.Plot.SeriesCollection.Item(7).DataPoints.Item(-1).Marker.style = VtMarkerStyleSquare
    'lines
    For i = 1 To MSChart1.Plot.SeriesCollection.Count
        With MSChart1.Plot.SeriesCollection.Item(i).Pen
            .style = i
            .Width = 40
            .VtColor.Automatic = False
            .VtColor.Set 0, 0, 0
        End With
    Next
    
       
 If (fractu = 1) Then
 'chart title
   MSChart1.Title.VtFont.Size = 12
   MSChart1.TitleText = "Effect of initial SiC on Fraction reacted profiles"
 Else
 'chart title
   MSChart1.Title.VtFont.Size = 12
   MSChart1.TitleText = "Effect of initial SiC on Core surface temperature"
  End If

End Sub
Sub grapsicrev()
Dim i, j As Integer
 ReDim gphdata(p, 6) As Double
   For i = 0 To p
        gphdata(i, 0) = gphy(1, i + 1)
        gphdata(i, 1) = gphx(1, i + 1)
        gphdata(i, 2) = gphy(2, i + 1)
        gphdata(i, 3) = gphx(1, i + 1)
        gphdata(i, 4) = gphy(3, i + 1)
        gphdata(i, 5) = gphx(1, i + 1)
       ' gphdata(i, 6) = gphy(4, i + 1)
        'gphdata(i, 7) = gphx(1, i + 1)
    Next i
  If (fractu = 1) Then
   gphdata(0, 0) = 0
  Else
   gphdata(0, 0) = 323
   End If
  'gphdata(0, 6) = 298
 gphdata(200, 0) = gphdata(199, 0)
 ' gphdata(200, 6) = gphdata(199, 6)
  gphdata(200, 2) = gphdata(199, 2)
 gphdata(200, 4) = gphdata(199, 4)
 MSChart1 = gphdata
     MSChart1.Plot.UniformAxis = False
 MSChart1.ShowLegend = True
 MSChart1.DataGrid.ColumnLabel(1, 1) = "SiC=" & si1 & "%"
   MSChart1.DataGrid.ColumnLabel(3, 1) = "SiC=" & si2 & "%"
   MSChart1.DataGrid.ColumnLabel(5, 1) = "SiC=" & si3 & "%"
   'MSChart1.DataGrid.ColumnLabel(7, 1) = "Refractory"
 If (fractu = 1) Then
 For axisID = VtChAxisIdX To VtChAxisIdZ
      With MSChart1.Plot.Axis(axisID, 1)
        ' .AxisTitle.Font.Bold = True
         .AxisTitle.VtFont.Size = 12
         .AxisTitle.Visible = True
        ' .AxisTitle.Font.Name = "arial black"
          Select Case axisID
            Case 0
               .AxisTitle.Text = "Fraction of Silica reacted"
            Case 1
                .AxisTitle.Text = "Time (hrs)"
         End Select
      End With
      Next
 Else
 
  For axisID = VtChAxisIdX To VtChAxisIdZ
      With MSChart1.Plot.Axis(axisID, 1)
        ' .AxisTitle.Font.Bold = True
         .AxisTitle.VtFont.Size = 14
         .AxisTitle.Visible = True
        ' .AxisTitle.Font.Name = "arial black"
          Select Case axisID
            Case 0
               .AxisTitle.Text = "Temperature (K)"
            Case 1
                .AxisTitle.Text = "Time (hrs)"
         End Select
      End With
      Next
 End If
 For Each serx In MSChart1.Plot.SeriesCollection
       serx.SeriesMarker.Show = True
      'to change marker size and color becomes black
     ' serx.SeriesMarker.Auto = False
    Next
 For i = 1 To MSChart1.Plot.SeriesCollection.Count - 1
        With MSChart1.Plot.SeriesCollection _
            .Item(i).DataPoints.Item(-1).Marker
                   .Size = 5
            .Pen.Width = 2
                      
        End With
Next
  MSChart1.Plot.SeriesCollection.Item(1).DataPoints.Item(-1).Marker.style = VtMarkerStyleCircle
   MSChart1.Plot.SeriesCollection.Item(3).DataPoints.Item(-1).Marker.style = VtMarkerStyleCircle
   MSChart1.Plot.SeriesCollection.Item(5).DataPoints.Item(-1).Marker.style = VtMarkerStyleFilledSquare
   MSChart1.Plot.SeriesCollection.Item(7).DataPoints.Item(-1).Marker.style = VtMarkerStyleSquare
    'lines
    For i = 1 To MSChart1.Plot.SeriesCollection.Count - 1
        With MSChart1.Plot.SeriesCollection.Item(i).Pen
            .style = VtPenStyleNull
            .Width = 0
            .VtColor.Automatic = False
            .VtColor.Set 0, 0, 0
        End With
    Next
    
       
  If (fractu = 1) Then
 'chart title
   MSChart1.Title.VtFont.Size = 12
   MSChart1.TitleText = "Effect of initial SiC on Fraction reacted profiles"
 Else
 'chart title
   MSChart1.Title.VtFont.Size = 12
   MSChart1.TitleText = "Effect of initial SiC on Core surface temperature"
  End If

End Sub
Sub grapporo()
Dim i, j As Integer

 ReDim gphdata(p, 6) As Double
  If (pora = 1) Then
  For i = 1 To p + 1
        gphx(1, i) = 40 / p * (i - 1)
      Next i
 
  epsln0 = si1
  r1 = 0.0848567
    r2 = 1.6346485
    dr3 = 0.1
    dr4 = 0.01
    l = 9.14
  wc = 36840
    wsio2 = 58160
    siccon = 21.3
    sicon = (siccon / 100)
   t = 40
    power = 85.668421
    dtempss = 323
    dtempi = 298
    m = 500
    p = 200
 For i = 1 To 200
 For j = 1 To 500
 temperature(i, j) = 0
 frac(i, j) = 0
 Next j
 Next i
 For i = 1 To 500
 X1(j) = 0
 X(j) = 0
 dtemp(j) = 0
 temp(j) = 0
 Next i
 
 'poro=0.34
 
 MsgBox "The Process may take a few minutes , Please wait!!!", vbInformation
 
  Module2.sic

    If (fractu = 1) Then
  For i = 1 To p + 1
        gphy(1, i) = frac(i, 1)
  Next i
  Else
   For i = 1 To 70
       gphy(1, i) = temperature(i, 1)
         Next i
     For i = 70 To 160 Step 1
        gphy(1, i) = (temperature(i, 1) + temperature(i + 1, 1) + temperature(i + 2, 1) + temperature(i + 3, 1)) / 4
          Next i
    For i = 160 To p + 1
    gphy(1, i) = temperature(i, 1)
           Next i
End If


'poro=0.44
    epsln0 = si2
    r1 = 0.0848567
    r2 = 1.6346485
    dr3 = 0.1
    dr4 = 0.01
    l = 9.14
  wc = 36840
    wsio2 = 58160
    siccon = 21.3
    sicon = (siccon / 100)
   t = 40
    power = 85.668421
    dtempss = 323
    dtempi = 298
    m = 500
    p = 200
 For i = 1 To 200
 For j = 1 To 500
 temperature(i, j) = 0
 frac(i, j) = 0
 Next j
 Next i
 For i = 1 To 500
 X1(j) = 0
 X(j) = 0
 dtemp(j) = 0
 temp(j) = 0
 Next i
   
   
   'porosity=0.44
   Module2.sic
 If (fractu = 1) Then
  For i = 1 To p + 1
        gphy(3, i) = frac(i, 1)
  Next i
  Else

For i = 1 To 60
       gphy(3, i) = temperature(i, 1)
          Next i
     For i = 60 To 160 Step 1
        gphy(3, i) = (temperature(i, 1) + temperature(i + 1, 1) + temperature(i + 2, 1) + temperature(i + 3, 1)) / 4
          Next i
    For i = 160 To p + 1
    gphy(3, i) = temperature(i, 1)
           Next i
  End If
  'poro=0.39
    epsln0 = si3
   r1 = 0.0848567
    r2 = 1.6346485
    dr3 = 0.1
    dr4 = 0.01
    l = 9.14
  wc = 36840
    wsio2 = 58160
    siccon = 21.3
    sicon = (siccon / 100)
   t = 40
    power = 85.668421
    dtempss = 323
    dtempi = 298
    m = 500
    p = 200
 For i = 1 To 200
 For j = 1 To 500
 temperature(i, j) = 0
 frac(i, j) = 0
 Next j
 Next i
 For i = 1 To 500
 X1(j) = 0
 X(j) = 0
 dtemp(j) = 0
 temp(j) = 0
 Next i
   
   'porosity=0.39
   Module2.sic
 MsgBox ("Process complete..,Click to proceed!!")
   If (fractu = 1) Then
  For i = 1 To p + 1
        gphy(2, i) = frac(i, 1)
  Next i
  Else
  For i = 1 To 70
       gphy(2, i) = temperature(i, 1)
          Next i
     For i = 70 To 160 Step 1
        gphy(2, i) = (temperature(i, 1) + temperature(i + 1, 1) + temperature(i + 2, 1) + temperature(i + 3, 1)) / 4
          Next i
    For i = 160 To p + 1
    gphy(2, i) = temperature(i, 1)
      Next i
    End If
 
 End If
   For i = 0 To p
       
       gphdata(i, 0) = gphx(1, i + 1)
        gphdata(i, 1) = gphy(1, i + 1)
        gphdata(i, 2) = gphx(1, i + 1)
        gphdata(i, 3) = gphy(2, i + 1)
        gphdata(i, 4) = gphx(1, i + 1)
        gphdata(i, 5) = gphy(3, i + 1)
        gphdata(i, 6) = gphx(1, i + 1)
       ' gphdata(i, 7) = gphy(4, i + 1)
    Next i
   If (fractu = 1) Then
   gphdata(0, 1) = 0.213
   Else
   gphdata(0, 1) = 323
   End If
 ''gphdata(200, 1) = gphdata(199, 1)
 ' gphdata(200, 7) = gphdata(199, 7)
  gphdata(200, 3) = gphdata(199, 3)
 gphdata(200, 5) = gphdata(199, 5)
 MSChart1 = gphdata
    MSChart1.Plot.UniformAxis = False
 MSChart1.ShowLegend = True
 MSChart1.DataGrid.ColumnLabel(1, 1) = "Porosity=" & si1
   MSChart1.DataGrid.ColumnLabel(3, 1) = "Porosity=" & si2
   MSChart1.DataGrid.ColumnLabel(5, 1) = "Porosity=" & si3
   'MSChart1.DataGrid.ColumnLabel(7, 1) = "Refractory"
  If (fractu = 1) Then
  For axisID = VtChAxisIdX To VtChAxisIdZ
      With MSChart1.Plot.Axis(axisID, 1)
        ' .AxisTitle.Font.Bold = True
         .AxisTitle.VtFont.Size = 12
         .AxisTitle.Visible = True
        ' .AxisTitle.Font.Name = "arial black"
          Select Case axisID
            Case 0
               .AxisTitle.Text = "Time(hrs)"
            Case 1
                .AxisTitle.Text = "Fraction of Silica reacted"
         End Select
      End With
      Next
  Else
   For axisID = VtChAxisIdX To VtChAxisIdZ
      With MSChart1.Plot.Axis(axisID, 1)
        ' .AxisTitle.Font.Bold = True
         .AxisTitle.VtFont.Size = 12
         .AxisTitle.Visible = True
        ' .AxisTitle.Font.Name = "arial black"
          Select Case axisID
            Case 0
               .AxisTitle.Text = "Time(hrs)"
            Case 1
                .AxisTitle.Text = "Temperature (K)"
         End Select
      End With
      Next
  End If
 For Each serx In MSChart1.Plot.SeriesCollection
      ' serx.SeriesMarker.Show = True
      'to change marker size and color becomes black
      'serx.SeriesMarker.Auto = False
    Next
 For i = 1 To MSChart1.Plot.SeriesCollection.Count - 1
        With MSChart1.Plot.SeriesCollection _
            .Item(i).DataPoints.Item(-1).Marker
                   .Size = 200
        End With
Next
  MSChart1.Plot.SeriesCollection.Item(1).DataPoints.Item(-1).Marker.style = VtMarkerStyleCircle
   MSChart1.Plot.SeriesCollection.Item(3).DataPoints.Item(-1).Marker.style = VtMarkerStyleDiamond
   MSChart1.Plot.SeriesCollection.Item(5).DataPoints.Item(-1).Marker.style = VtMarkerStyleStar
   MSChart1.Plot.SeriesCollection.Item(7).DataPoints.Item(-1).Marker.style = VtMarkerStyleSquare
    'lines
    For i = 1 To MSChart1.Plot.SeriesCollection.Count
        With MSChart1.Plot.SeriesCollection.Item(i).Pen
            .style = i
            .Width = 50
            .VtColor.Automatic = False
            .VtColor.Set 0, 0, 0
        End With
    Next
    
    If (fractu = 1) Then
    MSChart1.Title.VtFont.Size = 12
   MSChart1.TitleText = "Effect of initial porosity on Core Fraction reacted profiles"
    Else
    'chart title
   MSChart1.Title.VtFont.Size = 12
   MSChart1.TitleText = "Effect of initial porosity on Core surface temperature"
  End If

End Sub

Sub grappororev()
Dim i, j As Integer
 ReDim gphdata(p, 6) As Double
   For i = 0 To p
        gphdata(i, 0) = gphy(1, i + 1)
        gphdata(i, 1) = gphx(1, i + 1)
        gphdata(i, 2) = gphy(2, i + 1)
        gphdata(i, 3) = gphx(1, i + 1)
        gphdata(i, 4) = gphy(3, i + 1)
        gphdata(i, 5) = gphx(1, i + 1)
       ' gphdata(i, 6) = gphy(4, i + 1)
        'gphdata(i, 7) = gphx(1, i + 1)
    Next i
  If (fractu = 1) Then
   gphdata(0, 0) = 0.213
   Else
   gphdata(0, 0) = 323
 End If
  'gphdata(0, 6) = 298
 gphdata(200, 0) = gphdata(199, 0)
 ' gphdata(200, 6) = gphdata(199, 6)
  gphdata(200, 2) = gphdata(199, 2)
 gphdata(200, 4) = gphdata(199, 4)
 MSChart1 = gphdata
     MSChart1.Plot.UniformAxis = False
 MSChart1.ShowLegend = True
 MSChart1.DataGrid.ColumnLabel(1, 1) = "Porosity=" & si1
   MSChart1.DataGrid.ColumnLabel(3, 1) = "Porosity=" & si2
   MSChart1.DataGrid.ColumnLabel(5, 1) = "Porosity=" & si3
   'MSChart1.DataGrid.ColumnLabel(7, 1) = "Refractory"
  If (fractu = 1) Then
  
  For axisID = VtChAxisIdX To VtChAxisIdZ
      With MSChart1.Plot.Axis(axisID, 1)
        ' .AxisTitle.Font.Bold = True
         .AxisTitle.VtFont.Size = 12
         .AxisTitle.Visible = True
        ' .AxisTitle.Font.Name = "arial black"
          Select Case axisID
            Case 0
               .AxisTitle.Text = "Fraction of Silica reacted"
            Case 1
                .AxisTitle.Text = "Time (hrs)"
         End Select
      End With
      Next
      Else
      For axisID = VtChAxisIdX To VtChAxisIdZ
      With MSChart1.Plot.Axis(axisID, 1)
        ' .AxisTitle.Font.Bold = True
         .AxisTitle.VtFont.Size = 12
         .AxisTitle.Visible = True
        ' .AxisTitle.Font.Name = "arial black"
          Select Case axisID
            Case 0
               .AxisTitle.Text = "Temperature (K)"
            Case 1
                .AxisTitle.Text = "Time (hrs)"
         End Select
      End With
      Next
      End If
 For Each serx In MSChart1.Plot.SeriesCollection
       serx.SeriesMarker.Show = True
      'to change marker size and color becomes black
     ' serx.SeriesMarker.Auto = False
    Next
 For i = 1 To MSChart1.Plot.SeriesCollection.Count - 1
        With MSChart1.Plot.SeriesCollection _
            .Item(i).DataPoints.Item(-1).Marker
                   .Size = 5
            .Pen.Width = 2
                      
        End With
Next
  MSChart1.Plot.SeriesCollection.Item(1).DataPoints.Item(-1).Marker.style = VtMarkerStyleCircle
   MSChart1.Plot.SeriesCollection.Item(3).DataPoints.Item(-1).Marker.style = VtMarkerStyleCircle
   MSChart1.Plot.SeriesCollection.Item(5).DataPoints.Item(-1).Marker.style = VtMarkerStyleFilledSquare
   MSChart1.Plot.SeriesCollection.Item(7).DataPoints.Item(-1).Marker.style = VtMarkerStyleSquare
    'lines
    For i = 1 To MSChart1.Plot.SeriesCollection.Count - 1
        With MSChart1.Plot.SeriesCollection.Item(i).Pen
            .style = VtPenStyleNull
            .Width = 0
            .VtColor.Automatic = False
            .VtColor.Set 0, 0, 0
        End With
    Next
    
   If (fractu = 1) Then
    MSChart1.Title.VtFont.Size = 12
  
   MSChart1.TitleText = "Effect of initial porosity on Core fraction reacted profiles"
    Else
    'chart title
   MSChart1.Title.VtFont.Size = 12
  
   MSChart1.TitleText = "Effect of initial porosity on Core surface temperature"
End If

End Sub

Sub grappower()
Dim i, j As Integer

 ReDim gphdata(p, 6) As Double
  If (powr = 1) Then
  For i = 1 To p + 1
        gphx(1, i) = 40 / p * (i - 1)
      Next i
 
  epsln0 = 0.39
  r1 = 0.0848567
    r2 = 1.6346485
    dr3 = 0.1
    dr4 = 0.01
    l = 9.14
  wc = 36840
    wsio2 = 58160
    siccon = 21.3
    sicon = (siccon / 100)
   t = 40
    power = si1
    dtempss = 323
    dtempi = 298
    m = 500
    p = 200
 For i = 1 To 200
 For j = 1 To 500
 temperature(i, j) = 0
 frac(i, j) = 0
 Next j
 Next i
 For i = 1 To 500
 X1(j) = 0
 X(j) = 0
 dtemp(j) = 0
 temp(j) = 0
 Next i
 
 'power=82
 
 MsgBox "The Process may take a few minutes , Please wait!!!", vbInformation
 
  Module2.sic
 If (fractu = 1) Then
  For i = 1 To p + 1
        gphy(1, i) = frac(i, 1)
  Next i
  Else
   For i = 1 To 70
       gphy(1, i) = temperature(i, 1)
         Next i
     For i = 70 To 160 Step 1
        gphy(1, i) = (temperature(i, 1) + temperature(i + 1, 1) + temperature(i + 2, 1) + temperature(i + 3, 1)) / 4
          Next i
    For i = 160 To p + 1
    gphy(1, i) = temperature(i, 1)
           Next i
End If


'power=88
    epsln0 = 0.39
    r1 = 0.0848567
    r2 = 1.6346485
    dr3 = 0.1
    dr4 = 0.01
    l = 9.14
  wc = 36840
    wsio2 = 58160
    siccon = 21.3
    sicon = (siccon / 100)
   t = 40
    power = si2
    dtempss = 323
    dtempi = 298
    m = 500
    p = 200
 For i = 1 To 200
 For j = 1 To 500
 temperature(i, j) = 0
 frac(i, j) = 0
 Next j
 Next i
 For i = 1 To 500
 X1(j) = 0
 X(j) = 0
 dtemp(j) = 0
 temp(j) = 0
 Next i
   
   
   'power=88
   Module2.sic
 If (fractu = 1) Then
  For i = 1 To p + 1
        gphy(3, i) = frac(i, 1)
  Next i
  Else
For i = 1 To 45
       gphy(3, i) = temperature(i, 1)
          Next i
     For i = 45 To 160 Step 1
        gphy(3, i) = (temperature(i, 1) + temperature(i + 1, 1) + temperature(i + 2, 1) + temperature(i + 3, 1)) / 4
          Next i
    For i = 160 To p + 1
    gphy(3, i) = temperature(i, 1)
           Next i
  End If
  'poro=0.39
    epsln0 = 0.39
   r1 = 0.0848567
    r2 = 1.6346485
    dr3 = 0.1
    dr4 = 0.01
    l = 9.14
  wc = 36840
    wsio2 = 58160
    siccon = 21.3
    sicon = (siccon / 100)
   t = 40
    power = si3
    dtempss = 323
    dtempi = 298
    m = 500
    p = 200
 For i = 1 To 200
 For j = 1 To 500
 temperature(i, j) = 0
 frac(i, j) = 0
 Next j
 Next i
 For i = 1 To 500
 X1(j) = 0
 X(j) = 0
 dtemp(j) = 0
 temp(j) = 0
 Next i
   
   'porosity=0.39
   Module2.sic
 MsgBox ("Process complete..,Click to proceed!!")
  
   If (fractu = 1) Then
  For i = 1 To p + 1
        gphy(2, i) = frac(i, 1)
  Next i
  Else
  For i = 1 To 70
       gphy(2, i) = temperature(i, 1)
          Next i
     For i = 70 To 160 Step 1
        gphy(2, i) = (temperature(i, 1) + temperature(i + 1, 1) + temperature(i + 2, 1) + temperature(i + 3, 1)) / 4
          Next i
    For i = 160 To p + 1
    gphy(2, i) = temperature(i, 1)
      Next i
 End If
 
 End If
   For i = 0 To p
       
       gphdata(i, 0) = gphx(1, i + 1)
        gphdata(i, 1) = gphy(1, i + 1)
        gphdata(i, 2) = gphx(1, i + 1)
        gphdata(i, 3) = gphy(2, i + 1)
        gphdata(i, 4) = gphx(1, i + 1)
        gphdata(i, 5) = gphy(3, i + 1)
        gphdata(i, 6) = gphx(1, i + 1)
       ' gphdata(i, 7) = gphy(4, i + 1)
    Next i
   If (fractu = 1) Then
   gphdata(0, 1) = 0.213
   Else
   gphdata(0, 1) = 323
   End If
 ''gphdata(200, 1) = gphdata(199, 1)
 ' gphdata(200, 7) = gphdata(199, 7)
  gphdata(200, 3) = gphdata(199, 3)
 gphdata(200, 5) = gphdata(199, 5)
 MSChart1 = gphdata
    MSChart1.Plot.UniformAxis = False
 MSChart1.ShowLegend = True
 MSChart1.DataGrid.ColumnLabel(1, 1) = "Power=" & si1 & "MWh"
   MSChart1.DataGrid.ColumnLabel(3, 1) = "Power=" & si2 & "MWh"
   MSChart1.DataGrid.ColumnLabel(5, 1) = "Power=" & si3 & "MWh"
   'MSChart1.DataGrid.ColumnLabel(7, 1) = "Refractory"
 If (fractu = 1) Then
  For axisID = VtChAxisIdX To VtChAxisIdZ
      With MSChart1.Plot.Axis(axisID, 1)
        ' .AxisTitle.Font.Bold = True
         .AxisTitle.VtFont.Size = 12
         .AxisTitle.Visible = True
        ' .AxisTitle.Font.Name = "arial black"
          Select Case axisID
            Case 0
               .AxisTitle.Text = "Time(hrs)"
            Case 1
                .AxisTitle.Text = "Fraction of Silica reacted"
         End Select
      End With
      Next
 Else
  For axisID = VtChAxisIdX To VtChAxisIdZ
      With MSChart1.Plot.Axis(axisID, 1)
        ' .AxisTitle.Font.Bold = True
         .AxisTitle.VtFont.Size = 14
         .AxisTitle.Visible = True
        ' .AxisTitle.Font.Name = "arial black"
          Select Case axisID
            Case 0
               .AxisTitle.Text = "Time(hrs)"
            Case 1
                .AxisTitle.Text = "Temperature (K)"
         End Select
      End With
      Next
 
 End If
  For Each serx In MSChart1.Plot.SeriesCollection
      ' serx.SeriesMarker.Show = True
      'to change marker size and color becomes black
      'serx.SeriesMarker.Auto = False
    Next
 For i = 1 To MSChart1.Plot.SeriesCollection.Count - 1
        With MSChart1.Plot.SeriesCollection _
            .Item(i).DataPoints.Item(-1).Marker
                   .Size = 200
        End With
Next
  MSChart1.Plot.SeriesCollection.Item(1).DataPoints.Item(-1).Marker.style = VtMarkerStyleCircle
   MSChart1.Plot.SeriesCollection.Item(3).DataPoints.Item(-1).Marker.style = VtMarkerStyleDiamond
   MSChart1.Plot.SeriesCollection.Item(5).DataPoints.Item(-1).Marker.style = VtMarkerStyleStar
   MSChart1.Plot.SeriesCollection.Item(7).DataPoints.Item(-1).Marker.style = VtMarkerStyleSquare
    'lines
    For i = 1 To MSChart1.Plot.SeriesCollection.Count
        With MSChart1.Plot.SeriesCollection.Item(i).Pen
            .style = i
            .Width = 55
            .VtColor.Automatic = False
            .VtColor.Set 0, 0, 0
        End With
    Next
    
   If (fractu = 1) Then
    MSChart1.Title.VtFont.Size = 12
   MSChart1.TitleText = "Effect of power inputs on Core fraction reacted profiles"
   Else
   'chart title
   MSChart1.Title.VtFont.Size = 16
   MSChart1.TitleText = "Effect of power inputs on the Core surface temperature"
  End If

End Sub
Sub grappowerrev()
Dim i, j As Integer
 ReDim gphdata(p, 6) As Double
   For i = 0 To p
        gphdata(i, 0) = gphy(1, i + 1)
        gphdata(i, 1) = gphx(1, i + 1)
        gphdata(i, 2) = gphy(2, i + 1)
        gphdata(i, 3) = gphx(1, i + 1)
        gphdata(i, 4) = gphy(3, i + 1)
        gphdata(i, 5) = gphx(1, i + 1)
       ' gphdata(i, 6) = gphy(4, i + 1)
        'gphdata(i, 7) = gphx(1, i + 1)
    Next i
   If (fractu = 1) Then
       gphdata(0, 0) = 0.213
   Else
      gphdata(0, 0) = 323
   End If
  'gphdata(0, 6) = 298
 gphdata(200, 0) = gphdata(199, 0)
 ' gphdata(200, 6) = gphdata(199, 6)
  gphdata(200, 2) = gphdata(199, 2)
 gphdata(200, 4) = gphdata(199, 4)
 MSChart1 = gphdata
     MSChart1.Plot.UniformAxis = False
 MSChart1.ShowLegend = True
 MSChart1.DataGrid.ColumnLabel(1, 1) = "Power=" & si1 & "MWh"
   MSChart1.DataGrid.ColumnLabel(3, 1) = "Power=" & si2 & "MWh"
   MSChart1.DataGrid.ColumnLabel(5, 1) = "Power=" & si3 & "MWh"
   'MSChart1.DataGrid.ColumnLabel(7, 1) = "Refractory"
 If (fractu = 1) Then
  For axisID = VtChAxisIdX To VtChAxisIdZ
      With MSChart1.Plot.Axis(axisID, 1)
        ' .AxisTitle.Font.Bold = True
         .AxisTitle.VtFont.Size = 12
         .AxisTitle.Visible = True
        ' .AxisTitle.Font.Name = "arial black"
          Select Case axisID
            Case 0
               .AxisTitle.Text = "Fraction of Silica reacted"
            Case 1
                .AxisTitle.Text = "Time (hrs)"
         End Select
      End With
      Next
     Else
     For axisID = VtChAxisIdX To VtChAxisIdZ
      With MSChart1.Plot.Axis(axisID, 1)
        ' .AxisTitle.Font.Bold = True
         .AxisTitle.VtFont.Size = 12
         .AxisTitle.Visible = True
        ' .AxisTitle.Font.Name = "arial black"
          Select Case axisID
            Case 0
               .AxisTitle.Text = "Temperature (K)"
            Case 1
                .AxisTitle.Text = "Time (hrs)"
         End Select
      End With
      Next
      End If
 For Each serx In MSChart1.Plot.SeriesCollection
       serx.SeriesMarker.Show = True
      'to change marker size and color becomes black
     ' serx.SeriesMarker.Auto = False
    Next
 For i = 1 To MSChart1.Plot.SeriesCollection.Count - 1
        With MSChart1.Plot.SeriesCollection _
            .Item(i).DataPoints.Item(-1).Marker
                   .Size = 5
            .Pen.Width = 2
                      
        End With
Next
  MSChart1.Plot.SeriesCollection.Item(1).DataPoints.Item(-1).Marker.style = VtMarkerStyleCircle
   MSChart1.Plot.SeriesCollection.Item(3).DataPoints.Item(-1).Marker.style = VtMarkerStyleCircle
   MSChart1.Plot.SeriesCollection.Item(5).DataPoints.Item(-1).Marker.style = VtMarkerStyleFilledSquare
   MSChart1.Plot.SeriesCollection.Item(7).DataPoints.Item(-1).Marker.style = VtMarkerStyleSquare
    'lines
    For i = 1 To MSChart1.Plot.SeriesCollection.Count - 1
        With MSChart1.Plot.SeriesCollection.Item(i).Pen
            .style = VtPenStyleNull
            .Width = 0
            .VtColor.Automatic = False
            .VtColor.Set 0, 0, 0
        End With
    Next
    
     If (fractu = 1) Then
    MSChart1.Title.VtFont.Size = 12
   MSChart1.TitleText = "Effect of power inputs on the Core fraction reacted profiles"
   Else
    'chart title
   MSChart1.Title.VtFont.Size = 12
  
   MSChart1.TitleText = "Effect of power inputs on the Core surface temperature"

End If
End Sub
Sub grapgrid()
Dim i, j As Integer
ReDim temperature(p, m) As Double
ReDim frac(p, m) As Double


  If (gred = 1) Then
  For i = 1 To p + 1
        gphx(1, i) = t / p * (i - 1)
      Next i
 
  epsln0 = 0.39
  r1 = 0.0848567
    r2 = 1.6346485
    dr3 = 0.1
    dr4 = 0.01
    l = 9.14
  wc = 36840
    wsio2 = 58160
    siccon = 21.3
    sicon = (siccon / 100)
   t = 40
    power = 82
    dtempss = 323
    dtempi = 298
    m = si1
    p = 200
ReDim temperature(p, m) As Double

 
 'grid=40
 
 MsgBox "The Process may take a few minutes , Please wait!!!", vbInformation
 
  Module2.sic
 If (fractu = 1) Then
  For i = 1 To p + 1
        gphy(1, i) = frac(i, 1)
  Next i
  Else
   For i = 1 To 40
       gphy(1, i) = temperature(i, 1)
         Next i
     For i = 40 To 160 Step 1
        gphy(1, i) = (temperature(i, 1) + temperature(i + 1, 1) + temperature(i + 2, 1) + temperature(i + 3, 1)) / 4
          Next i
    For i = 160 To p + 1
    gphy(1, i) = temperature(i, 1)
           Next i

    End If

'grids=200
    epsln0 = 0.39
    r1 = 0.0848567
    r2 = 1.6346485
    dr3 = 0.1
    dr4 = 0.01
    l = 9.14
  wc = 36840
    wsio2 = 58160
    siccon = 21.3
    sicon = (siccon / 100)
   t = 40
    power = 88
    dtempss = 323
    dtempi = 298
    m = si2
    p = 200
ReDim temperature(p, m) As Double

   
   
   
   'grid=200
   Module2.sic

 If (fractu = 1) Then
  For i = 1 To p + 1
        gphy(2, i) = frac(i, 1)
  Next i
  Else
For i = 1 To 45
       gphy(2, i) = temperature(i, 1)
          Next i
     For i = 45 To 160 Step 1
        gphy(2, i) = (temperature(i, 1) + temperature(i + 1, 1) + temperature(i + 2, 1) + temperature(i + 3, 1)) / 4
          Next i
    For i = 160 To p + 1
    gphy(2, i) = temperature(i, 1)
           Next i
  End If
  'grid=500
    epsln0 = 0.39
   r1 = 0.0848567
    r2 = 1.6346485
    dr3 = 0.1
    dr4 = 0.01
    l = 9.14
  wc = 36840
    wsio2 = 58160
    siccon = 21.3
    sicon = (siccon / 100)
   t = 40
    power = 85
    dtempss = 323
    dtempi = 298
    m = si3
    p = 200
 ReDim temperature(p, m) As Double

   
   'porosity=0.39
   Module2.sic
 MsgBox ("Process complete..,Click to proceed!!")
  
   If (fractu = 1) Then
  For i = 1 To p + 1
        gphy(3, i) = frac(i, 1)
  Next i
  Else
  For i = 1 To 60
       gphy(3, i) = temperature(i, 1)
          Next i
     For i = 60 To 160 Step 1
        gphy(3, i) = (temperature(i, 1) + temperature(i + 1, 1) + temperature(i + 2, 1) + temperature(i + 3, 1)) / 4
          Next i
    For i = 160 To p + 1
    gphy(3, i) = temperature(i, 1)
      Next i
 End If
 
 End If
ReDim gphdata(p, 6) As Double
   For i = 0 To p
       
       gphdata(i, 0) = gphx(1, i + 1)
        gphdata(i, 1) = gphy(1, i + 1)
        gphdata(i, 2) = gphx(1, i + 1)
        gphdata(i, 3) = gphy(2, i + 1)
        gphdata(i, 4) = gphx(1, i + 1)
        gphdata(i, 5) = gphy(3, i + 1)
        gphdata(i, 6) = gphx(1, i + 1)
       ' gphdata(i, 7) = gphy(4, i + 1)
    Next i
  If (fractu = 1) Then
   gphdata(0, 1) = 0.213
   Else
   gphdata(0, 1) = 323
   End If
 ''gphdata(200, 1) = gphdata(199, 1)
 ' gphdata(200, 7) = gphdata(199, 7)
  gphdata(200, 3) = gphdata(199, 3)
 gphdata(200, 5) = gphdata(199, 5)
 MSChart1 = gphdata
    MSChart1.Plot.UniformAxis = False
 MSChart1.ShowLegend = True
 MSChart1.DataGrid.ColumnLabel(1, 1) = "Grids=" & si1
   MSChart1.DataGrid.ColumnLabel(3, 1) = "Grids=" & si2
   MSChart1.DataGrid.ColumnLabel(5, 1) = "Grids" & si3
   'MSChart1.DataGrid.ColumnLabel(7, 1) = "Refractory"
  If (fractu = 1) Then
  For axisID = VtChAxisIdX To VtChAxisIdZ
      With MSChart1.Plot.Axis(axisID, 1)
        ' .AxisTitle.Font.Bold = True
         .AxisTitle.VtFont.Size = 12
         .AxisTitle.Visible = True
        ' .AxisTitle.Font.Name = "arial black"
          Select Case axisID
            Case 0
               .AxisTitle.Text = "Time(hrs)"
            Case 1
                .AxisTitle.Text = "Fraction of Silica reacted"
         End Select
      End With
      Next
  Else
  For axisID = VtChAxisIdX To VtChAxisIdZ
      With MSChart1.Plot.Axis(axisID, 1)
        ' .AxisTitle.Font.Bold = True
         .AxisTitle.VtFont.Size = 12
         .AxisTitle.Visible = True
        ' .AxisTitle.Font.Name = "arial black"
          Select Case axisID
            Case 0
               .AxisTitle.Text = "Time(hrs)"
            Case 1
                .AxisTitle.Text = "Temperature (K)"
         End Select
      End With
      Next
 End If
 For Each serx In MSChart1.Plot.SeriesCollection
      ' serx.SeriesMarker.Show = True
      'to change marker size and color becomes black
      'serx.SeriesMarker.Auto = False
    Next
 For i = 1 To MSChart1.Plot.SeriesCollection.Count - 1
        With MSChart1.Plot.SeriesCollection _
            .Item(i).DataPoints.Item(-1).Marker
                   .Size = 200
        End With
Next
  MSChart1.Plot.SeriesCollection.Item(1).DataPoints.Item(-1).Marker.style = VtMarkerStyleCircle
   MSChart1.Plot.SeriesCollection.Item(3).DataPoints.Item(-1).Marker.style = VtMarkerStyleDiamond
   MSChart1.Plot.SeriesCollection.Item(5).DataPoints.Item(-1).Marker.style = VtMarkerStyleStar
   MSChart1.Plot.SeriesCollection.Item(7).DataPoints.Item(-1).Marker.style = VtMarkerStyleSquare
    'lines
    For i = 1 To MSChart1.Plot.SeriesCollection.Count
        With MSChart1.Plot.SeriesCollection.Item(i).Pen
            .style = i
            .Width = 35
            .VtColor.Automatic = False
            .VtColor.Set 0, 0, 0
        End With
    Next
    
 If (fractu = 1) Then
     MSChart1.Title.VtFont.Size = 12
   MSChart1.TitleText = "Effect of Grid points on fraction reacted profiles at Core"
    Else
    'chart title
   MSChart1.Title.VtFont.Size = 12
   MSChart1.TitleText = "Temperature profiles at core for different number of grid points"
  End If

End Sub
Sub grapgridrev()
Dim i, j As Integer
 ReDim gphdata(p, 6) As Double
   For i = 0 To p
        gphdata(i, 0) = gphy(1, i + 1)
        gphdata(i, 1) = gphx(1, i + 1)
        gphdata(i, 2) = gphy(2, i + 1)
        gphdata(i, 3) = gphx(1, i + 1)
        gphdata(i, 4) = gphy(3, i + 1)
        gphdata(i, 5) = gphx(1, i + 1)
       ' gphdata(i, 6) = gphy(4, i + 1)
        'gphdata(i, 7) = gphx(1, i + 1)
    Next i
   If (fractu = 1) Then
   gphdata(0, 0) = 0.213
   Else
   gphdata(0, 0) = 323
   End If
  'gphdata(0, 6) = 298
 gphdata(200, 0) = gphdata(199, 0)
 ' gphdata(200, 6) = gphdata(199, 6)
  gphdata(200, 2) = gphdata(199, 2)
 gphdata(200, 4) = gphdata(199, 4)
 MSChart1 = gphdata
     MSChart1.Plot.UniformAxis = False
 MSChart1.ShowLegend = True
 MSChart1.DataGrid.ColumnLabel(1, 1) = "Grids=" & si1
   MSChart1.DataGrid.ColumnLabel(3, 1) = "Grids" & si2
   MSChart1.DataGrid.ColumnLabel(5, 1) = "Grids=" & si3
   'MSChart1.DataGrid.ColumnLabel(7, 1) = "Refractory"
  If (fractu = 1) Then
  For axisID = VtChAxisIdX To VtChAxisIdZ
      With MSChart1.Plot.Axis(axisID, 1)
        ' .AxisTitle.Font.Bold = True
         .AxisTitle.VtFont.Size = 12
         .AxisTitle.Visible = True
        ' .AxisTitle.Font.Name = "arial black"
          Select Case axisID
            Case 0
               .AxisTitle.Text = "Fraction of Silica reacted"
            Case 1
                .AxisTitle.Text = "Time (hrs)"
         End Select
      End With
      Next
   Else
   For axisID = VtChAxisIdX To VtChAxisIdZ
      With MSChart1.Plot.Axis(axisID, 1)
        ' .AxisTitle.Font.Bold = True
         .AxisTitle.VtFont.Size = 12
         .AxisTitle.Visible = True
        ' .AxisTitle.Font.Name = "arial black"
          Select Case axisID
            Case 0
               .AxisTitle.Text = "Temperature (K)"
            Case 1
                .AxisTitle.Text = "Time (hrs)"
         End Select
      End With
      Next
   End If
 For Each serx In MSChart1.Plot.SeriesCollection
       serx.SeriesMarker.Show = True
      'to change marker size and color becomes black
     ' serx.SeriesMarker.Auto = False
    Next
 For i = 1 To MSChart1.Plot.SeriesCollection.Count - 1
        With MSChart1.Plot.SeriesCollection _
            .Item(i).DataPoints.Item(-1).Marker
                   .Size = 5
            .Pen.Width = 2
                      
        End With
Next
  MSChart1.Plot.SeriesCollection.Item(1).DataPoints.Item(-1).Marker.style = VtMarkerStyleCircle
   MSChart1.Plot.SeriesCollection.Item(3).DataPoints.Item(-1).Marker.style = VtMarkerStyleCircle
   MSChart1.Plot.SeriesCollection.Item(5).DataPoints.Item(-1).Marker.style = VtMarkerStyleFilledSquare
   MSChart1.Plot.SeriesCollection.Item(7).DataPoints.Item(-1).Marker.style = VtMarkerStyleSquare
    'lines
    For i = 1 To MSChart1.Plot.SeriesCollection.Count - 1
        With MSChart1.Plot.SeriesCollection.Item(i).Pen
            .style = VtPenStyleNull
            .Width = 0
            .VtColor.Automatic = False
            .VtColor.Set 0, 0, 0
        End With
    Next
    
   If (fractu = 1) Then
    MSChart1.Title.VtFont.Size = 12
  
   MSChart1.TitleText = "Effect of grid points on fraction reacted profiles at core"
    Else
    'chart title
   MSChart1.Title.VtFont.Size = 12
  
   MSChart1.TitleText = "Temperature profiles at core for different number of grid points"
  End If


End Sub
