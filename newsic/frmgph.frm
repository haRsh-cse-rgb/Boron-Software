VERSION 5.00
Object = "{65E121D4-0C60-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCHRT20.OCX"
Begin VB.Form frmgph 
   AutoRedraw      =   -1  'True
   Caption         =   "Graphs"
   ClientHeight    =   5010
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6450
   BeginProperty Font 
      Name            =   "Times New Roman"
      Size            =   12
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   5010
   ScaleWidth      =   6450
   Begin MSChart20Lib.MSChart chart 
      Bindings        =   "frmgph.frx":0000
      Height          =   4815
      Left            =   120
      OleObjectBlob   =   "frmgph.frx":0010
      TabIndex        =   0
      Top             =   120
      Width           =   6255
   End
End
Attribute VB_Name = "frmgph"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
    'make chart fit to dialog
    chart.Left = Me.Left
    chart.Top = Me.Top
    chart.Height = Me.Height
    chart.Width = Me.Width
    graph
    Show
End Sub
Sub graph()
   
    Dim i, j As Integer

Select Case gratype
    
Case 1
        ReDim gphdata(p, 8) As Double
       Open "d:\hind\project2\sic\gph.txt" For Output As #11
     For i = 1 To p + 1
        gphx(1, i) = t * (i - 1) / p
        gphy(2, i) = temperature(i, 60)
        gphy(3, i) = temperature(i, 250)
        gphy(4, i) = temperature(i, 500)
        Next i
     For i = 1 To 70
       gphy(1, i) = temperature(i, 1)
       Print #11, "i=", i, temperature(i, 1)
     Next i
     For i = 70 To 160 Step 1
        gphy(1, i) = (temperature(i, 1) + temperature(i + 1, 1) + temperature(i + 2, 1) + temperature(i + 3, 1)) / 4
        Print #11, "i=", i, gphy(1, i)
    Next i
    For i = 160 To p + 1
            gphy(1, i) = temperature(i, 1)
           Print #11, "i=", i, temperature(i, 1)
    Next i
   Close #11
    
   For i = 0 To p
        gphdata(i, 0) = gphx(1, i + 1)
        gphdata(i, 1) = gphy(1, i + 1)
        gphdata(i, 2) = gphx(1, i + 1)
        gphdata(i, 3) = gphy(2, i + 1)
        gphdata(i, 4) = gphx(1, i + 1)
        gphdata(i, 5) = gphy(3, i + 1)
        gphdata(i, 6) = gphx(1, i + 1)
        gphdata(i, 7) = gphy(4, i + 1)
    Next i
    'set data
    chart = gphdata
    'make plot constant size
    chart.Plot.UniformAxis = False
    'legend
    chart.DataGrid.ColumnLabel(1, 1) = "CORE"
    chart.DataGrid.ColumnLabel(3, 1) = "PERIPHERY"
    chart.DataGrid.ColumnLabel(5, 1) = "MIDDLE"
    chart.DataGrid.ColumnLabel(7, 1) = "REFRACTORY"
    'axis titles
    For axisID = VtChAxisIdX To VtChAxisIdZ
      With chart.Plot.Axis(axisID, 1)
         .AxisTitle.VtFont.Name = "arial black"
         .AxisTitle.VtFont.Size = 16
         .AxisTitle.Visible = True
                  Select Case axisID
            Case 0
               .AxisTitle.Text = "Time(Hrs)"
            Case 1
                .AxisTitle.Text = "Temperature (Kelvin)"
         End Select
      End With
    Next
    'markers
    For Each serx In chart.Plot.SeriesCollection
      serx.SeriesMarker.Show = True
      'to change marker size and color becomes black
      serx.SeriesMarker.Auto = False
        Next
    'marker size
    For i = 1 To chart.Plot.SeriesCollection.Count
        With chart.Plot.SeriesCollection _
            .Item(i).DataPoints.Item(-1).Marker
                .Size = 120
        End With
    Next i
    'marker style
    chart.Plot.SeriesCollection.Item(1).DataPoints.Item(-1).Marker.style = VtMarkerStyle3dBall
    chart.Plot.SeriesCollection.Item(3).DataPoints.Item(-1).Marker.style = VtMarkerStyleFilledDiamond
    chart.Plot.SeriesCollection.Item(5).DataPoints.Item(-1).Marker.style = VtMarkerStyleStar
    chart.Plot.SeriesCollection.Item(7).DataPoints.Item(-1).Marker.style = VtMarkerStyleSquare
    'lines
    For i = 1 To chart.Plot.SeriesCollection.Count
        With chart.Plot.SeriesCollection.Item(i).Pen
            .style = i
            .VtColor.Automatic = False
            .VtColor.Set 0, 0, 0
        End With
    Next
    'chart title
    chart.Title.VtFont.Size = 20
    chart.Title.VtFont.Effect = Bold
    chart.TitleText = "Variation of Temperature with Time at Various locations in the Furnace"

Case 6
  ReDim gphdata(m, 6) As Double
      ' Open "d:\hind\project2\sic\gph.txt" For Output As #11
        
     For i = 1 To m + 1
        gphx(1, i) = 0.08486 + (1.63465 - 0.08486) * (i - 1) / m
        gphy(1, i) = temperature(200, i)
        gphy(2, i) = temperature(100, i)
        gphy(3, i) = temperature(5, i)
        Next i
    gphx(1, 500) = 1.63465
    ' For i = 1 To 70
      ' gphy(1, i) = temperature(i, 1)
     '  Print #11, "i=", i, temperature(i, 1)
    ' Next i
    ' For i = 70 To 160 Step 1
    '    gphy(1, i) = (temperature(i, 1) + temperature(i + 1, 1) + temperature(i + 2, 1) + temperature(i + 3, 1)) / 4
    '    Print #11, "i=", i, gphy(1, i)
   ' Next i
   ' For i = 160 To p + 1
   '         gphy(1, i) = temperature(i, 1)
   '        Print #11, "i=", i, temperature(i, 1)
   ' Next i
   'Close #11
    
   For i = 0 To m
        gphdata(i, 0) = gphx(1, i + 1)
        gphdata(i, 1) = gphy(1, i + 1)
        gphdata(i, 2) = gphx(1, i + 1)
        gphdata(i, 3) = gphy(2, i + 1)
        gphdata(i, 4) = gphx(1, i + 1)
        gphdata(i, 5) = gphy(3, i + 1)
'        gphdata(i, 6) = (1, i + 1)
 '       gphdata(i, 7) = gphy(4, i + 1)
    Next i
    'set data
    chart = gphdata
    'make plot constant size
    chart.Plot.UniformAxis = False
         
        'legend
    chart.DataGrid.ColumnLabel(1, 1) = "40 HOURS"
    chart.DataGrid.ColumnLabel(3, 1) = "20 HOURS"
    chart.DataGrid.ColumnLabel(5, 1) = "1 HOUR"
       'axis titles
    
   
   
    For axisID = VtChAxisIdX To VtChAxisIdZ
      With chart.Plot.Axis(axisID, 1)
         .AxisTitle.VtFont.Name = "arial black"
         .AxisTitle.VtFont.Size = 16
         .AxisTitle.Visible = True
                  Select Case axisID
            Case 0
               .AxisTitle.Text = "Radius (Mts)"
               .ValueScale.Maximum = 1.63465
               .ValueScale.Minimum = 0.08486
                
                .CategoryScale.DivisionsPerLabel = 10
            Case 1
                .AxisTitle.Text = "Temperature (Kelvin)"
                 .ValueScale.Maximum = 3000
                 .ValueScale.Minimum = 298
         End Select
      End With
    Next
    'markers
 

    
    
    
    For Each serx In chart.Plot.SeriesCollection
      serx.SeriesMarker.Show = True
      'to change marker size and color becomes black
      serx.SeriesMarker.Auto = False
        Next
    'marker size
    For i = 1 To chart.Plot.SeriesCollection.Count - 1
        With chart.Plot.SeriesCollection _
            .Item(i).DataPoints.Item(-1).Marker
                .Size = 100
        End With
    Next i
    'marker style
    chart.Plot.SeriesCollection.Item(1).DataPoints.Item(-1).Marker.style = VtMarkerStyle3dBall
    chart.Plot.SeriesCollection.Item(3).DataPoints.Item(-1).Marker.style = VtMarkerStyleFilledDiamond
    chart.Plot.SeriesCollection.Item(5).DataPoints.Item(-1).Marker.style = VtMarkerStyleStar
    'chart.Plot.SeriesCollection.Item(7).DataPoints.Item(-1).Marker.style = VtMarkerStyleSquare
    'lines
    For i = 1 To chart.Plot.SeriesCollection.Count - 1
        With chart.Plot.SeriesCollection.Item(i).Pen
            .style = i
            .VtColor.Automatic = False
            .VtColor.Set 0, 0, 0
        End With
    Next
    'chart title
    chart.Title.VtFont.Size = 20
    chart.Title.VtFont.Effect = Bold
    chart.TitleText = "Temperature Profiles at different time at various locations in the Furnace"
End Select
End Sub
Private Sub Form_Resize()
    chart.Left = Me.Left
    chart.Top = Me.Top
    chart.Height = Me.Height
    chart.Width = Me.Width
End Sub
