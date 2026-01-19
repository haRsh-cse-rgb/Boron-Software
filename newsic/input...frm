VERSION 5.00
Begin VB.Form frminpy 
   BackColor       =   &H00808000&
   Caption         =   "Experimental Inputs..."
   ClientHeight    =   3195
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
   LinkTopic       =   "Form3"
   MDIChild        =   -1  'True
   ScaleHeight     =   3195
   ScaleWidth      =   4680
   WindowState     =   2  'Maximized
   Begin VB.CommandButton Command4 
      BackColor       =   &H00FFFFC0&
      Caption         =   "CANCEL"
      BeginProperty Font 
         Name            =   "Bookman Old Style"
         Size            =   14.25
         Charset         =   0
         Weight          =   600
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   8880
      Style           =   1  'Graphical
      TabIndex        =   157
      Top             =   3120
      Width           =   1455
   End
   Begin VB.CommandButton Command3 
      BackColor       =   &H00FFFFC0&
      Caption         =   "SAVE"
      BeginProperty Font 
         Name            =   "Bookman Old Style"
         Size            =   14.25
         Charset         =   0
         Weight          =   600
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   8880
      Style           =   1  'Graphical
      TabIndex        =   156
      Top             =   1680
      Width           =   1455
   End
   Begin VB.CommandButton Command2 
      BackColor       =   &H00FFFFFF&
      Caption         =   "TIPS"
      BeginProperty Font 
         Name            =   "Bookman Old Style"
         Size            =   12
         Charset         =   0
         Weight          =   600
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   5880
      Style           =   1  'Graphical
      TabIndex        =   155
      Top             =   2640
      Width           =   735
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "TIPS"
      BeginProperty Font 
         Name            =   "Bookman Old Style"
         Size            =   12
         Charset         =   0
         Weight          =   600
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   2880
      Style           =   1  'Graphical
      TabIndex        =   154
      Top             =   2640
      Width           =   735
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   49
      Left            =   8160
      TabIndex        =   149
      Top             =   6600
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   48
      Left            =   8160
      TabIndex        =   148
      Top             =   6240
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   47
      Left            =   8160
      TabIndex        =   147
      Top             =   5880
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   46
      Left            =   8160
      TabIndex        =   146
      Top             =   5520
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   45
      Left            =   8160
      TabIndex        =   145
      Top             =   5160
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   44
      Left            =   8160
      TabIndex        =   144
      Top             =   4800
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   43
      Left            =   8160
      TabIndex        =   143
      Top             =   4440
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   42
      Left            =   8160
      TabIndex        =   142
      Top             =   4080
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   41
      Left            =   8160
      TabIndex        =   141
      Top             =   3720
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   40
      Left            =   8160
      TabIndex        =   140
      Top             =   3360
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   39
      Left            =   8160
      TabIndex        =   139
      Top             =   3000
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   38
      Left            =   8160
      TabIndex        =   138
      Top             =   2640
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   37
      Left            =   8160
      TabIndex        =   137
      Top             =   2280
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   36
      Left            =   8160
      TabIndex        =   136
      Top             =   1920
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   35
      Left            =   8160
      TabIndex        =   135
      Top             =   1560
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   34
      Left            =   8160
      TabIndex        =   134
      Top             =   1200
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   33
      Left            =   7440
      TabIndex        =   133
      Top             =   6960
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   32
      Left            =   7440
      TabIndex        =   132
      Top             =   6600
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   31
      Left            =   7440
      TabIndex        =   131
      Top             =   6240
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   30
      Left            =   7440
      TabIndex        =   130
      Top             =   5880
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   29
      Left            =   7440
      TabIndex        =   129
      Top             =   5520
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   28
      Left            =   7440
      TabIndex        =   128
      Top             =   5160
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   27
      Left            =   7440
      TabIndex        =   127
      Top             =   4800
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   26
      Left            =   7440
      TabIndex        =   126
      Top             =   4440
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   25
      Left            =   7440
      TabIndex        =   125
      Top             =   4080
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   24
      Left            =   7440
      TabIndex        =   124
      Top             =   3720
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   23
      Left            =   7440
      TabIndex        =   123
      Top             =   3360
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   22
      Left            =   7440
      TabIndex        =   122
      Top             =   3000
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   21
      Left            =   7440
      TabIndex        =   121
      Top             =   2640
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   20
      Left            =   7440
      TabIndex        =   120
      Top             =   2280
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   19
      Left            =   7440
      TabIndex        =   119
      Top             =   1920
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   18
      Left            =   7440
      TabIndex        =   118
      Top             =   1560
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   17
      Left            =   7440
      TabIndex        =   117
      Top             =   1200
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   16
      Left            =   6720
      TabIndex        =   116
      Top             =   6960
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   15
      Left            =   6720
      TabIndex        =   115
      Top             =   6600
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   14
      Left            =   6720
      TabIndex        =   114
      Top             =   6240
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   13
      Left            =   6720
      TabIndex        =   113
      Top             =   5880
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   12
      Left            =   6720
      TabIndex        =   112
      Top             =   5520
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   11
      Left            =   6720
      TabIndex        =   111
      Top             =   5160
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   10
      Left            =   6720
      TabIndex        =   110
      Top             =   4800
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   9
      Left            =   6720
      TabIndex        =   109
      Top             =   4440
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   8
      Left            =   6720
      TabIndex        =   108
      Top             =   4080
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   7
      Left            =   6720
      TabIndex        =   107
      Top             =   3720
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   6
      Left            =   6720
      TabIndex        =   106
      Top             =   3360
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   5
      Left            =   6720
      TabIndex        =   105
      Top             =   3000
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   4
      Left            =   6720
      TabIndex        =   104
      Top             =   2640
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   3
      Left            =   6720
      TabIndex        =   103
      Top             =   2280
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   2
      Left            =   6720
      TabIndex        =   102
      Top             =   1920
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   1
      Left            =   6720
      TabIndex        =   101
      Top             =   1560
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   0
      Left            =   6720
      TabIndex        =   100
      Top             =   1200
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   49
      Left            =   5160
      TabIndex        =   99
      Top             =   6600
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   48
      Left            =   5160
      TabIndex        =   98
      Top             =   6240
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   47
      Left            =   5160
      TabIndex        =   97
      Top             =   5880
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   46
      Left            =   5160
      TabIndex        =   96
      Top             =   5520
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   45
      Left            =   5160
      TabIndex        =   95
      Top             =   5160
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   44
      Left            =   5160
      TabIndex        =   94
      Top             =   4800
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   43
      Left            =   5160
      TabIndex        =   93
      Top             =   4440
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   42
      Left            =   5160
      TabIndex        =   92
      Top             =   4080
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   41
      Left            =   5160
      TabIndex        =   91
      Top             =   3720
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   40
      Left            =   5160
      TabIndex        =   90
      Top             =   3360
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   39
      Left            =   5160
      TabIndex        =   89
      Top             =   3000
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   38
      Left            =   5160
      TabIndex        =   88
      Top             =   2640
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   37
      Left            =   5160
      TabIndex        =   87
      Top             =   2280
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   36
      Left            =   5160
      TabIndex        =   86
      Top             =   1920
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   35
      Left            =   5160
      TabIndex        =   85
      Top             =   1560
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   34
      Left            =   5160
      TabIndex        =   84
      Top             =   1200
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   33
      Left            =   4440
      TabIndex        =   83
      Top             =   6960
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   32
      Left            =   4440
      TabIndex        =   82
      Top             =   6600
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   31
      Left            =   4440
      TabIndex        =   81
      Top             =   6240
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   30
      Left            =   4440
      TabIndex        =   80
      Top             =   5880
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   29
      Left            =   4440
      TabIndex        =   79
      Top             =   5520
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   28
      Left            =   4440
      TabIndex        =   78
      Top             =   5160
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   27
      Left            =   4440
      TabIndex        =   77
      Top             =   4800
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   26
      Left            =   4440
      TabIndex        =   76
      Top             =   4440
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   25
      Left            =   4440
      TabIndex        =   75
      Top             =   4080
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   24
      Left            =   4440
      TabIndex        =   74
      Top             =   3720
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   23
      Left            =   4440
      TabIndex        =   73
      Top             =   3360
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   22
      Left            =   4440
      TabIndex        =   72
      Top             =   3000
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   21
      Left            =   4440
      TabIndex        =   71
      Top             =   2640
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   20
      Left            =   4440
      TabIndex        =   70
      Top             =   2280
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   19
      Left            =   4440
      TabIndex        =   69
      Top             =   1920
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   18
      Left            =   4440
      TabIndex        =   68
      Top             =   1560
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   17
      Left            =   4440
      TabIndex        =   67
      Top             =   1200
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   16
      Left            =   3720
      TabIndex        =   66
      Top             =   6960
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   15
      Left            =   3720
      TabIndex        =   65
      Top             =   6600
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   14
      Left            =   3720
      TabIndex        =   64
      Top             =   6240
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   13
      Left            =   3720
      TabIndex        =   63
      Top             =   5880
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   12
      Left            =   3720
      TabIndex        =   62
      Top             =   5520
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   11
      Left            =   3720
      TabIndex        =   61
      Top             =   5160
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   10
      Left            =   3720
      TabIndex        =   60
      Top             =   4800
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   9
      Left            =   3720
      TabIndex        =   59
      Top             =   4440
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   8
      Left            =   3720
      TabIndex        =   58
      Top             =   4080
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   7
      Left            =   3720
      TabIndex        =   57
      Top             =   3720
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   6
      Left            =   3720
      TabIndex        =   56
      Top             =   3360
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   5
      Left            =   3720
      TabIndex        =   55
      Top             =   3000
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   4
      Left            =   3720
      TabIndex        =   54
      Top             =   2640
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   3
      Left            =   3720
      TabIndex        =   53
      Top             =   2280
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   2
      Left            =   3720
      TabIndex        =   52
      Top             =   1920
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   1
      Left            =   3720
      TabIndex        =   51
      Top             =   1560
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   0
      Left            =   3720
      TabIndex        =   50
      Top             =   1200
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   49
      Left            =   2160
      TabIndex        =   49
      Top             =   6600
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   48
      Left            =   2160
      TabIndex        =   48
      Top             =   6240
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   47
      Left            =   2160
      TabIndex        =   47
      Top             =   5880
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   46
      Left            =   2160
      TabIndex        =   46
      Top             =   5520
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   45
      Left            =   2160
      TabIndex        =   45
      Top             =   5160
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   44
      Left            =   2160
      TabIndex        =   44
      Top             =   4800
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   43
      Left            =   2160
      TabIndex        =   43
      Top             =   4440
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   42
      Left            =   2160
      TabIndex        =   42
      Top             =   4080
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   41
      Left            =   2160
      TabIndex        =   41
      Top             =   3720
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   40
      Left            =   2160
      TabIndex        =   40
      Top             =   3360
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   39
      Left            =   2160
      TabIndex        =   39
      Top             =   3000
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   38
      Left            =   2160
      TabIndex        =   38
      Top             =   2640
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   37
      Left            =   2160
      TabIndex        =   37
      Top             =   2280
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   36
      Left            =   2160
      TabIndex        =   36
      Top             =   1920
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   35
      Left            =   2160
      TabIndex        =   35
      Top             =   1560
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   34
      Left            =   2160
      TabIndex        =   34
      Top             =   1200
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   33
      Left            =   1200
      TabIndex        =   33
      Top             =   6960
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   32
      Left            =   1200
      TabIndex        =   32
      Top             =   6600
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   31
      Left            =   1200
      TabIndex        =   31
      Top             =   6240
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   30
      Left            =   1200
      TabIndex        =   30
      Top             =   5880
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   29
      Left            =   1200
      TabIndex        =   29
      Top             =   5520
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   28
      Left            =   1200
      TabIndex        =   28
      Top             =   5160
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   27
      Left            =   1200
      TabIndex        =   27
      Top             =   4800
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   26
      Left            =   1200
      TabIndex        =   26
      Top             =   4440
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   25
      Left            =   1200
      TabIndex        =   25
      Top             =   4080
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   24
      Left            =   1200
      TabIndex        =   24
      Top             =   3720
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   23
      Left            =   1200
      TabIndex        =   23
      Top             =   3360
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   22
      Left            =   1200
      TabIndex        =   22
      Top             =   3000
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   21
      Left            =   1200
      TabIndex        =   21
      Top             =   2640
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   20
      Left            =   1200
      TabIndex        =   20
      Top             =   2280
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   19
      Left            =   1200
      TabIndex        =   19
      Top             =   1920
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   18
      Left            =   1200
      TabIndex        =   18
      Top             =   1560
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   17
      Left            =   1200
      TabIndex        =   17
      Top             =   1200
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   16
      Left            =   240
      TabIndex        =   16
      Top             =   6960
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   15
      Left            =   240
      TabIndex        =   15
      Top             =   6600
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   14
      Left            =   240
      TabIndex        =   14
      Top             =   6240
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   13
      Left            =   240
      TabIndex        =   13
      Top             =   5880
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   12
      Left            =   240
      TabIndex        =   12
      Top             =   5520
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   11
      Left            =   240
      TabIndex        =   11
      Top             =   5160
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   10
      Left            =   240
      TabIndex        =   10
      Top             =   4800
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   9
      Left            =   240
      TabIndex        =   9
      Top             =   4440
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   8
      Left            =   240
      TabIndex        =   8
      Top             =   4080
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   7
      Left            =   240
      TabIndex        =   7
      Top             =   3720
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   6
      Left            =   240
      TabIndex        =   6
      Top             =   3360
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   5
      Left            =   240
      TabIndex        =   5
      Top             =   3000
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   4
      Left            =   240
      TabIndex        =   4
      Top             =   2640
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   3
      Left            =   240
      TabIndex        =   3
      Top             =   2280
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   2
      Left            =   240
      TabIndex        =   2
      Top             =   1920
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   1
      Left            =   240
      TabIndex        =   1
      Top             =   1560
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   0
      Left            =   240
      TabIndex        =   0
      Top             =   1200
      Width           =   495
   End
   Begin VB.Label Label5 
      BackColor       =   &H00808000&
      Caption         =   "38"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   49
      Left            =   1800
      TabIndex        =   207
      Top             =   2280
      Width           =   495
   End
   Begin VB.Label Label5 
      BackColor       =   &H00808000&
      Caption         =   "39"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   48
      Left            =   1800
      TabIndex        =   206
      Top             =   2640
      Width           =   495
   End
   Begin VB.Label Label5 
      BackColor       =   &H00808000&
      Caption         =   "45"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   47
      Left            =   1800
      TabIndex        =   205
      Top             =   4800
      Width           =   495
   End
   Begin VB.Label Label5 
      BackColor       =   &H00808000&
      Caption         =   "47"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   46
      Left            =   1800
      TabIndex        =   204
      Top             =   5520
      Width           =   495
   End
   Begin VB.Label Label5 
      BackColor       =   &H00808000&
      Caption         =   "48"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   45
      Left            =   1800
      TabIndex        =   203
      Top             =   5880
      Width           =   495
   End
   Begin VB.Label Label5 
      BackColor       =   &H00808000&
      Caption         =   "46"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   44
      Left            =   1800
      TabIndex        =   202
      Top             =   5160
      Width           =   495
   End
   Begin VB.Label Label5 
      BackColor       =   &H00808000&
      Caption         =   "49"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   43
      Left            =   1800
      TabIndex        =   201
      Top             =   6240
      Width           =   495
   End
   Begin VB.Label Label5 
      BackColor       =   &H00808000&
      Caption         =   "50"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   42
      Left            =   1800
      TabIndex        =   200
      Top             =   6600
      Width           =   495
   End
   Begin VB.Label Label5 
      BackColor       =   &H00808000&
      Caption         =   "22"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   41
      Left            =   840
      TabIndex        =   199
      Top             =   2640
      Width           =   495
   End
   Begin VB.Label Label5 
      BackColor       =   &H00808000&
      Caption         =   "21"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   40
      Left            =   840
      TabIndex        =   198
      Top             =   2280
      Width           =   495
   End
   Begin VB.Label Label5 
      BackColor       =   &H00808000&
      Caption         =   "23"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   39
      Left            =   840
      TabIndex        =   197
      Top             =   3000
      Width           =   495
   End
   Begin VB.Label Label5 
      BackColor       =   &H00808000&
      Caption         =   "24"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   38
      Left            =   840
      TabIndex        =   196
      Top             =   3360
      Width           =   495
   End
   Begin VB.Label Label5 
      BackColor       =   &H00808000&
      Caption         =   "25"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   37
      Left            =   840
      TabIndex        =   195
      Top             =   3720
      Width           =   495
   End
   Begin VB.Label Label5 
      BackColor       =   &H00808000&
      Caption         =   "40"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   36
      Left            =   1800
      TabIndex        =   194
      Top             =   3000
      Width           =   495
   End
   Begin VB.Label Label5 
      BackColor       =   &H00808000&
      Caption         =   "41"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   35
      Left            =   1800
      TabIndex        =   193
      Top             =   3360
      Width           =   495
   End
   Begin VB.Label Label5 
      BackColor       =   &H00808000&
      Caption         =   "42"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   34
      Left            =   1800
      TabIndex        =   192
      Top             =   3720
      Width           =   495
   End
   Begin VB.Label Label5 
      BackColor       =   &H00808000&
      Caption         =   "43"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   33
      Left            =   1800
      TabIndex        =   191
      Top             =   4080
      Width           =   495
   End
   Begin VB.Label Label5 
      BackColor       =   &H00808000&
      Caption         =   "44"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   32
      Left            =   1800
      TabIndex        =   190
      Top             =   4440
      Width           =   495
   End
   Begin VB.Label Label5 
      BackColor       =   &H00808000&
      Caption         =   "17"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   31
      Left            =   0
      TabIndex        =   189
      Top             =   6960
      Width           =   495
   End
   Begin VB.Label Label5 
      BackColor       =   &H00808000&
      Caption         =   "18"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   30
      Left            =   840
      TabIndex        =   188
      Top             =   1200
      Width           =   495
   End
   Begin VB.Label Label5 
      BackColor       =   &H00808000&
      Caption         =   "19"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   29
      Left            =   840
      TabIndex        =   187
      Top             =   1560
      Width           =   495
   End
   Begin VB.Label Label5 
      BackColor       =   &H00808000&
      Caption         =   "20"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   28
      Left            =   840
      TabIndex        =   186
      Top             =   1920
      Width           =   495
   End
   Begin VB.Label Label5 
      BackColor       =   &H00808000&
      Caption         =   "26"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   27
      Left            =   840
      TabIndex        =   185
      Top             =   4080
      Width           =   495
   End
   Begin VB.Label Label5 
      BackColor       =   &H00808000&
      Caption         =   "27"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   26
      Left            =   840
      TabIndex        =   184
      Top             =   4440
      Width           =   495
   End
   Begin VB.Label Label5 
      BackColor       =   &H00808000&
      Caption         =   "28"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   25
      Left            =   840
      TabIndex        =   183
      Top             =   4800
      Width           =   495
   End
   Begin VB.Label Label5 
      BackColor       =   &H00808000&
      Caption         =   "29"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   24
      Left            =   840
      TabIndex        =   182
      Top             =   5160
      Width           =   495
   End
   Begin VB.Label Label5 
      BackColor       =   &H00808000&
      Caption         =   "30"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   23
      Left            =   840
      TabIndex        =   181
      Top             =   5520
      Width           =   495
   End
   Begin VB.Label Label5 
      BackColor       =   &H00808000&
      Caption         =   "31"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   22
      Left            =   840
      TabIndex        =   180
      Top             =   5880
      Width           =   495
   End
   Begin VB.Label Label5 
      BackColor       =   &H00808000&
      Caption         =   "32"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   21
      Left            =   840
      TabIndex        =   179
      Top             =   6240
      Width           =   495
   End
   Begin VB.Label Label5 
      BackColor       =   &H00808000&
      Caption         =   "33"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   20
      Left            =   840
      TabIndex        =   178
      Top             =   6600
      Width           =   495
   End
   Begin VB.Label Label5 
      BackColor       =   &H00808000&
      Caption         =   "34"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   19
      Left            =   840
      TabIndex        =   177
      Top             =   6960
      Width           =   495
   End
   Begin VB.Label Label5 
      BackColor       =   &H00808000&
      Caption         =   "35"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   18
      Left            =   1800
      TabIndex        =   176
      Top             =   1200
      Width           =   495
   End
   Begin VB.Label Label5 
      BackColor       =   &H00808000&
      Caption         =   "36"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   17
      Left            =   1800
      TabIndex        =   175
      Top             =   1560
      Width           =   495
   End
   Begin VB.Label Label5 
      BackColor       =   &H00808000&
      Caption         =   "37"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   16
      Left            =   1800
      TabIndex        =   174
      Top             =   1920
      Width           =   495
   End
   Begin VB.Label Label5 
      BackColor       =   &H00808000&
      Caption         =   "14"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   15
      Left            =   0
      TabIndex        =   173
      Top             =   5880
      Width           =   495
   End
   Begin VB.Label Label5 
      BackColor       =   &H00808000&
      Caption         =   "15"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   14
      Left            =   0
      TabIndex        =   172
      Top             =   6240
      Width           =   495
   End
   Begin VB.Label Label5 
      BackColor       =   &H00808000&
      Caption         =   "16"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   13
      Left            =   0
      TabIndex        =   171
      Top             =   6600
      Width           =   495
   End
   Begin VB.Label Label5 
      BackColor       =   &H00808000&
      Caption         =   "13"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   12
      Left            =   0
      TabIndex        =   170
      Top             =   5520
      Width           =   495
   End
   Begin VB.Label Label5 
      BackColor       =   &H00808000&
      Caption         =   "12"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   11
      Left            =   0
      TabIndex        =   169
      Top             =   5160
      Width           =   495
   End
   Begin VB.Label Label5 
      BackColor       =   &H00808000&
      Caption         =   "11"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   10
      Left            =   0
      TabIndex        =   168
      Top             =   4800
      Width           =   495
   End
   Begin VB.Label Label5 
      BackColor       =   &H00808000&
      Caption         =   "10"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   9
      Left            =   0
      TabIndex        =   167
      Top             =   4440
      Width           =   495
   End
   Begin VB.Label Label5 
      BackColor       =   &H00808000&
      Caption         =   "9"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   8
      Left            =   0
      TabIndex        =   166
      Top             =   4080
      Width           =   495
   End
   Begin VB.Label Label5 
      BackColor       =   &H00808000&
      Caption         =   "8"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   7
      Left            =   0
      TabIndex        =   165
      Top             =   3720
      Width           =   495
   End
   Begin VB.Label Label5 
      BackColor       =   &H00808000&
      Caption         =   "7"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   6
      Left            =   0
      TabIndex        =   164
      Top             =   3360
      Width           =   495
   End
   Begin VB.Label Label5 
      BackColor       =   &H00808000&
      Caption         =   "6"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   5
      Left            =   0
      TabIndex        =   163
      Top             =   3000
      Width           =   495
   End
   Begin VB.Label Label5 
      BackColor       =   &H00808000&
      Caption         =   "5"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   4
      Left            =   0
      TabIndex        =   162
      Top             =   2640
      Width           =   495
   End
   Begin VB.Label Label5 
      BackColor       =   &H00808000&
      Caption         =   "4"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   3
      Left            =   0
      TabIndex        =   161
      Top             =   2280
      Width           =   495
   End
   Begin VB.Label Label5 
      BackColor       =   &H00808000&
      Caption         =   "3"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   2
      Left            =   0
      TabIndex        =   160
      Top             =   1920
      Width           =   495
   End
   Begin VB.Label Label5 
      BackColor       =   &H00808000&
      Caption         =   "2"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   1
      Left            =   0
      TabIndex        =   159
      Top             =   1560
      Width           =   495
   End
   Begin VB.Label Label5 
      BackColor       =   &H00808000&
      Caption         =   "1"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   0
      Left            =   0
      TabIndex        =   158
      Top             =   1200
      Width           =   495
   End
   Begin VB.Label Label4 
      BackColor       =   &H00808000&
      Caption         =   "Time (in Hrs)"
      BeginProperty Font 
         Name            =   "Bookman Old Style"
         Size            =   12
         Charset         =   0
         Weight          =   600
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   6720
      TabIndex        =   153
      Top             =   720
      Width           =   2055
   End
   Begin VB.Label Label3 
      BackColor       =   &H00808000&
      Caption         =   "Fraction reacted"
      BeginProperty Font 
         Name            =   "Bookman Old Style"
         Size            =   12
         Charset         =   0
         Weight          =   600
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   3600
      TabIndex        =   152
      Top             =   720
      Width           =   2655
   End
   Begin VB.Label Label2 
      BackColor       =   &H00808000&
      Caption         =   "Temperature (K)"
      BeginProperty Font 
         Name            =   "Bookman Old Style"
         Size            =   12
         Charset         =   0
         Weight          =   600
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   120
      TabIndex        =   151
      Top             =   720
      Width           =   3015
   End
   Begin VB.Label Label1 
      BackColor       =   &H00808000&
      Caption         =   "Experimental inputs with respect to Time(in hrs) for the Acheson process:-"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   240
      TabIndex        =   150
      Top             =   240
      Width           =   14415
   End
End
Attribute VB_Name = "frminpy"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub Command1_Click()
Load help1
help1.Show
End Sub

Private Sub Command2_Click()
Load help1
help1.Show
End Sub

Private Sub Command3_Click()
Dim i As Integer
Command3.Enabled = False
path11 = App.Path + "\input11.dat"
  For i = 0 To 49
 temper(i + 1) = Val(Text1(i).Text)
fracti(i + 1) = Val(Text2(i).Text)
timer(i + 1) = Val(Text3(i).Text)
Next i
If (temper(1) = 0 Or temper(2) = 0 Or temper(3) = 0 Or fracti(1) = 0 Or fracti(2) = 0 Or fracti(3) = 0 Or timer(1) = 0 Or timer(2) = 0 Or timer(3) = 0) Then
MsgBox "Minimum of three sets of data are essential for plotting experimental data!", vbExclamation
Command3.Enabled = True
Else
Command3.Enabled = True
If (mode = 3) Then
Open path11 For Append As #100
Print #100, mode
Else
Open path11 For Output As #100
Print #100, mode
End If
 Print #100, "Temperature values"
 For i = 0 To 49
 Print #100, temper(i + 1)
Next i
 Print #100, "Fraction reacted values"
 For i = 0 To 49
 Print #100, fracti(i + 1)
Next i
 Print #100, "Time values"
 For i = 0 To 49
 Print #100, timer(i + 1)
Next i
Close #100
If (mode = 3) Then
Command3.Enabled = True
Unload frminpy
Load inputt
inputt.Show
Else
Load Save1
Command3.Enabled = True
Save1.Show
End If
End If
End Sub

Private Sub Command4_Click()
Close #111
Unload Me
End Sub

Private Sub Form_Load()
'Me.ScrollBars = True
'ScaleHeight = 0.8 * ScaleHeight
'Me.ScaleWidth = 0.8 * ScaleWidth

Command3.Enabled = True
If (mode = 3) Then
Command3.Caption = "Proceed"
Else
Command3.Caption = "SAVE"
End If
If (view = 1) Then
Command1.Enabled = False
Command2.Enabled = False
Open path1 For Input As #111
Input #111, mode
Line Input #111, tempera
For i = 0 To 49
Input #111, temper(i + 1)
Next i
Line Input #111, fracta
For i = 0 To 49
Input #111, fracti(i + 1)
Next i
Line Input #111, tima
For i = 0 To 49
Input #111, timer(i + 1)
Next i
For i = 0 To 49
Text1(i).Text = temper(i + 1)
Text2(i).Text = fracti(i + 1)
Text3(i).Text = timer(i + 1)
Next i
If (mode = 1) Then
Close #111
End If
Else
Command1.Enabled = True
Command2.Enabled = True
End If
End Sub
