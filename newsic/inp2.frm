VERSION 5.00
Begin VB.Form inputt 
   BackColor       =   &H00808000&
   Caption         =   "Experimental inputs..Distance"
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
      Height          =   735
      Left            =   8280
      Style           =   1  'Graphical
      TabIndex        =   112
      Top             =   3480
      Width           =   1335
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
      Height          =   735
      Left            =   8280
      Style           =   1  'Graphical
      TabIndex        =   111
      Top             =   1680
      Width           =   1335
   End
   Begin VB.CommandButton Command2 
      BackColor       =   &H00FFFFFF&
      Caption         =   "TIPS"
      BeginProperty Font 
         Name            =   "Bookman Old Style"
         Size            =   14.25
         Charset         =   0
         Weight          =   600
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   5400
      Style           =   1  'Graphical
      TabIndex        =   110
      Top             =   2040
      Width           =   855
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "TIPS"
      BeginProperty Font 
         Name            =   "Bookman Old Style"
         Size            =   14.25
         Charset         =   0
         Weight          =   600
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   2280
      Style           =   1  'Graphical
      TabIndex        =   109
      Top             =   2040
      Width           =   855
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   34
      Left            =   8040
      TabIndex        =   104
      Top             =   1080
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   33
      Left            =   7320
      TabIndex        =   103
      Top             =   6840
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   32
      Left            =   7320
      TabIndex        =   102
      Top             =   6480
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   31
      Left            =   7320
      TabIndex        =   101
      Top             =   6120
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   30
      Left            =   7320
      TabIndex        =   100
      Top             =   5760
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   29
      Left            =   7320
      TabIndex        =   99
      Top             =   5400
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   28
      Left            =   7320
      TabIndex        =   98
      Top             =   5040
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   27
      Left            =   7320
      TabIndex        =   97
      Top             =   4680
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   26
      Left            =   7320
      TabIndex        =   96
      Top             =   4320
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   25
      Left            =   7320
      TabIndex        =   95
      Top             =   3960
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   24
      Left            =   7320
      TabIndex        =   94
      Top             =   3600
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   23
      Left            =   7320
      TabIndex        =   93
      Top             =   3240
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   22
      Left            =   7320
      TabIndex        =   92
      Top             =   2880
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   21
      Left            =   7320
      TabIndex        =   91
      Top             =   2520
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   20
      Left            =   7320
      TabIndex        =   90
      Top             =   2160
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   19
      Left            =   7320
      TabIndex        =   89
      Top             =   1800
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   18
      Left            =   7320
      TabIndex        =   88
      Top             =   1440
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   17
      Left            =   7320
      TabIndex        =   87
      Top             =   1080
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   16
      Left            =   6480
      TabIndex        =   86
      Top             =   6840
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   15
      Left            =   6480
      TabIndex        =   85
      Top             =   6480
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   14
      Left            =   6480
      TabIndex        =   84
      Top             =   6120
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   13
      Left            =   6480
      TabIndex        =   83
      Top             =   5760
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   12
      Left            =   6480
      TabIndex        =   82
      Top             =   5400
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   11
      Left            =   6480
      TabIndex        =   81
      Top             =   5040
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   10
      Left            =   6480
      TabIndex        =   80
      Top             =   4680
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   9
      Left            =   6480
      TabIndex        =   79
      Top             =   4320
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   8
      Left            =   6480
      TabIndex        =   78
      Top             =   3960
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   7
      Left            =   6480
      TabIndex        =   77
      Top             =   3600
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   6
      Left            =   6480
      TabIndex        =   76
      Top             =   3240
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   5
      Left            =   6480
      TabIndex        =   75
      Top             =   2880
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   4
      Left            =   6480
      TabIndex        =   74
      Top             =   2520
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   3
      Left            =   6480
      TabIndex        =   73
      Top             =   2160
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   2
      Left            =   6480
      TabIndex        =   72
      Top             =   1800
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   1
      Left            =   6480
      TabIndex        =   71
      Top             =   1440
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Index           =   0
      Left            =   6480
      TabIndex        =   70
      Top             =   1080
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   34
      Left            =   5520
      TabIndex        =   69
      Top             =   1080
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   33
      Left            =   4680
      TabIndex        =   68
      Top             =   6840
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   32
      Left            =   4680
      TabIndex        =   67
      Top             =   6480
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   31
      Left            =   4680
      TabIndex        =   66
      Top             =   6120
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   30
      Left            =   4680
      TabIndex        =   65
      Top             =   5760
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   29
      Left            =   4680
      TabIndex        =   64
      Top             =   5400
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   28
      Left            =   4680
      TabIndex        =   63
      Top             =   5040
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   27
      Left            =   4680
      TabIndex        =   62
      Top             =   4680
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   26
      Left            =   4680
      TabIndex        =   61
      Top             =   4320
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   25
      Left            =   4680
      TabIndex        =   60
      Top             =   3960
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   24
      Left            =   4680
      TabIndex        =   59
      Top             =   3600
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   23
      Left            =   4680
      TabIndex        =   58
      Top             =   3240
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   22
      Left            =   4680
      TabIndex        =   57
      Top             =   2880
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   21
      Left            =   4680
      TabIndex        =   56
      Top             =   2520
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   20
      Left            =   4680
      TabIndex        =   55
      Top             =   2160
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   19
      Left            =   4680
      TabIndex        =   54
      Top             =   1800
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   18
      Left            =   4680
      TabIndex        =   53
      Top             =   1440
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   17
      Left            =   4680
      TabIndex        =   52
      Top             =   1080
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   16
      Left            =   3720
      TabIndex        =   51
      Top             =   6840
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   15
      Left            =   3720
      TabIndex        =   50
      Top             =   6480
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   14
      Left            =   3720
      TabIndex        =   49
      Top             =   6120
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   13
      Left            =   3720
      TabIndex        =   48
      Top             =   5760
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   12
      Left            =   3720
      TabIndex        =   47
      Top             =   5400
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   11
      Left            =   3720
      TabIndex        =   46
      Top             =   5040
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   10
      Left            =   3720
      TabIndex        =   45
      Top             =   4680
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   9
      Left            =   3720
      TabIndex        =   44
      Top             =   4320
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   8
      Left            =   3720
      TabIndex        =   43
      Top             =   3960
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   7
      Left            =   3720
      TabIndex        =   42
      Top             =   3600
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   6
      Left            =   3720
      TabIndex        =   41
      Top             =   3240
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   5
      Left            =   3720
      TabIndex        =   40
      Top             =   2880
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   4
      Left            =   3720
      TabIndex        =   39
      Top             =   2520
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   3
      Left            =   3720
      TabIndex        =   38
      Top             =   2160
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   2
      Left            =   3720
      TabIndex        =   37
      Top             =   1800
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   1
      Left            =   3720
      TabIndex        =   36
      Top             =   1440
      Width           =   495
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Index           =   0
      Left            =   3720
      TabIndex        =   35
      Top             =   1080
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   34
      Left            =   2640
      TabIndex        =   34
      Top             =   1080
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   33
      Left            =   1560
      TabIndex        =   33
      Top             =   6840
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   32
      Left            =   1560
      TabIndex        =   32
      Top             =   6480
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   31
      Left            =   1560
      TabIndex        =   31
      Top             =   6120
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   30
      Left            =   1560
      TabIndex        =   30
      Top             =   5760
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   29
      Left            =   1560
      TabIndex        =   29
      Top             =   5400
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   28
      Left            =   1560
      TabIndex        =   28
      Top             =   5040
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   27
      Left            =   1560
      TabIndex        =   27
      Top             =   4680
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   26
      Left            =   1560
      TabIndex        =   26
      Top             =   4320
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   25
      Left            =   1560
      TabIndex        =   25
      Top             =   3960
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   24
      Left            =   1560
      TabIndex        =   24
      Top             =   3600
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   23
      Left            =   1560
      TabIndex        =   23
      Top             =   3240
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   22
      Left            =   1560
      TabIndex        =   22
      Top             =   2880
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   21
      Left            =   1560
      TabIndex        =   21
      Top             =   2520
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   20
      Left            =   1560
      TabIndex        =   20
      Top             =   2160
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   19
      Left            =   1560
      TabIndex        =   19
      Top             =   1800
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   18
      Left            =   1560
      TabIndex        =   18
      Top             =   1440
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   17
      Left            =   1560
      TabIndex        =   17
      Top             =   1080
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   16
      Left            =   480
      TabIndex        =   16
      Top             =   6840
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   15
      Left            =   480
      TabIndex        =   15
      Top             =   6480
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   14
      Left            =   480
      TabIndex        =   14
      Top             =   6120
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   13
      Left            =   480
      TabIndex        =   13
      Top             =   5760
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   12
      Left            =   480
      TabIndex        =   12
      Top             =   5400
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   11
      Left            =   480
      TabIndex        =   11
      Top             =   5040
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   10
      Left            =   480
      TabIndex        =   10
      Top             =   4680
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   9
      Left            =   480
      TabIndex        =   9
      Top             =   4320
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   8
      Left            =   480
      TabIndex        =   8
      Top             =   3960
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   7
      Left            =   480
      TabIndex        =   7
      Top             =   3600
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   6
      Left            =   480
      TabIndex        =   6
      Top             =   3240
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   5
      Left            =   480
      TabIndex        =   5
      Top             =   2880
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   4
      Left            =   480
      TabIndex        =   4
      Top             =   2520
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   3
      Left            =   480
      TabIndex        =   3
      Top             =   2160
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   2
      Left            =   480
      TabIndex        =   2
      Top             =   1800
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   1
      Left            =   480
      TabIndex        =   1
      Top             =   1440
      Width           =   495
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Index           =   0
      Left            =   480
      TabIndex        =   0
      Top             =   1080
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
      Index           =   34
      Left            =   2280
      TabIndex        =   147
      Top             =   1080
      Width           =   375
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
      Index           =   33
      Left            =   1200
      TabIndex        =   146
      Top             =   6840
      Width           =   375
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
      Index           =   32
      Left            =   1200
      TabIndex        =   145
      Top             =   6480
      Width           =   375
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
      Index           =   31
      Left            =   1200
      TabIndex        =   144
      Top             =   6120
      Width           =   375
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
      Index           =   30
      Left            =   1200
      TabIndex        =   143
      Top             =   5760
      Width           =   375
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
      Index           =   29
      Left            =   1200
      TabIndex        =   142
      Top             =   5400
      Width           =   375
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
      Index           =   28
      Left            =   1200
      TabIndex        =   141
      Top             =   5040
      Width           =   375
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
      Index           =   27
      Left            =   1200
      TabIndex        =   140
      Top             =   4680
      Width           =   375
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
      Left            =   1200
      TabIndex        =   139
      Top             =   4320
      Width           =   375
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
      Index           =   25
      Left            =   1200
      TabIndex        =   138
      Top             =   3960
      Width           =   375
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
      Index           =   24
      Left            =   1200
      TabIndex        =   137
      Top             =   3600
      Width           =   375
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
      Index           =   23
      Left            =   1200
      TabIndex        =   136
      Top             =   3240
      Width           =   375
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
      Index           =   22
      Left            =   1200
      TabIndex        =   135
      Top             =   2880
      Width           =   375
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
      Index           =   21
      Left            =   1200
      TabIndex        =   134
      Top             =   2520
      Width           =   375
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
      Index           =   20
      Left            =   120
      TabIndex        =   133
      Top             =   1440
      Width           =   375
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
      Index           =   19
      Left            =   120
      TabIndex        =   132
      Top             =   1800
      Width           =   375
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
      Index           =   18
      Left            =   120
      TabIndex        =   131
      Top             =   2160
      Width           =   375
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
      Index           =   17
      Left            =   120
      TabIndex        =   130
      Top             =   2520
      Width           =   375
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
      Index           =   16
      Left            =   120
      TabIndex        =   129
      Top             =   2880
      Width           =   375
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
      Index           =   15
      Left            =   120
      TabIndex        =   128
      Top             =   3240
      Width           =   375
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
      Index           =   14
      Left            =   120
      TabIndex        =   127
      Top             =   3600
      Width           =   375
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
      Index           =   13
      Left            =   120
      TabIndex        =   126
      Top             =   3960
      Width           =   375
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
      Index           =   12
      Left            =   120
      TabIndex        =   125
      Top             =   4320
      Width           =   375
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
      Index           =   11
      Left            =   120
      TabIndex        =   124
      Top             =   4680
      Width           =   375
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
      Index           =   10
      Left            =   120
      TabIndex        =   123
      Top             =   5040
      Width           =   375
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
      Index           =   9
      Left            =   120
      TabIndex        =   122
      Top             =   5400
      Width           =   375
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
      Index           =   8
      Left            =   120
      TabIndex        =   121
      Top             =   5760
      Width           =   375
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
      Index           =   7
      Left            =   120
      TabIndex        =   120
      Top             =   6120
      Width           =   375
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
      Index           =   6
      Left            =   120
      TabIndex        =   119
      Top             =   6480
      Width           =   375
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
      Index           =   5
      Left            =   120
      TabIndex        =   118
      Top             =   6840
      Width           =   375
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
      Index           =   4
      Left            =   1200
      TabIndex        =   117
      Top             =   1080
      Width           =   375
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
      Index           =   3
      Left            =   1200
      TabIndex        =   116
      Top             =   1440
      Width           =   375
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
      Index           =   2
      Left            =   1200
      TabIndex        =   115
      Top             =   2160
      Width           =   375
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
      Index           =   1
      Left            =   1200
      TabIndex        =   114
      Top             =   1800
      Width           =   375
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
      Height          =   375
      Index           =   0
      Left            =   120
      TabIndex        =   113
      Top             =   1080
      Width           =   375
   End
   Begin VB.Label Label4 
      BackColor       =   &H00808000&
      Caption         =   "Distance(in mts)"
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
      Left            =   6360
      TabIndex        =   108
      Top             =   720
      Width           =   2535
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
      Left            =   3480
      TabIndex        =   107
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
      Left            =   240
      TabIndex        =   106
      Top             =   720
      Width           =   3015
   End
   Begin VB.Label Label1 
      BackColor       =   &H00808000&
      Caption         =   "Experimental inputs with respect to Radius(mts) for the Acheson process:-"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   480
      TabIndex        =   105
      Top             =   120
      Width           =   14415
   End
End
Attribute VB_Name = "inputt"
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
saviour = saviour + 1
If (saviour = 1) Then
path11 = App.Path + "\input11.dat"
  For i = 0 To 34
 temper(i + 1) = Val(Text1(i).Text)
fracti(i + 1) = Val(Text2(i).Text)
radii(i + 1) = Val(Text3(i).Text)
Next i
If (temper(1) = 0 Or temper(2) = 0 Or temper(3) = 0 Or fracti(1) = 0 Or fracti(2) = 0 Or fracti(3) = 0 Or radii(1) = 0 Or radii(2) = 0 Or radii(3) = 0) Then
MsgBox "Minimum of three sets of data are essential for plotting experimental data!", vbExclamation
Else
If (mode = 3) Then
Open path11 For Append As #100

Else
Open path11 For Output As #100
 Print #100, mode
 End If
 Print #100, "Temperature values"
 For i = 0 To 34
 Print #100, temper(i + 1)
Next i
 Print #100, "Fraction reacted values"
 For i = 0 To 34
 Print #100, fracti(i + 1)
Next i
 Print #100, "Radius values"
 For i = 0 To 34
 Print #100, radii(i + 1)
Next i
Close #100

Load Save1
Save1.Show


End If
Else
MsgBox "Click the SAVE button once!", vbInformation
saviour = 0
End If
End Sub

Private Sub Command4_Click()
Close #111
Unload Me
End Sub

Private Sub Form_Load()
Command3.Enabled = True
If (view = 1 And mode = 3) Then
Command1.Enabled = False
Command2.Enabled = False
Line Input #111, tempera
For i = 0 To 34
Input #111, temper(i + 1)
Next i
Line Input #111, fracta
For i = 0 To 34
Input #111, fracti(i + 1)
Next i
Line Input #111, dista
For i = 0 To 34
Input #111, radii(i + 1)
Next i
Close #111
For i = 0 To 34
Text1(i).Text = temper(i + 1)
Text2(i).Text = fracti(i + 1)
Text3(i).Text = radii(i + 1)
Next i

ElseIf (view = 1 And mode = 2) Then
   Command1.Enabled = False
Command2.Enabled = False
    Open path1 For Input As #112
    Input #112, mode
    Line Input #112, tempera
    For i = 0 To 34
    Input #112, temper(i + 1)
    Next i
    Line Input #112, fracta
For i = 0 To 34
    Input #112, fracti(i + 1)
Next i
Line Input #112, dista
For i = 0 To 34
    Input #112, radii(i + 1)
Next i
For i = 0 To 34
    Text1(i).Text = temper(i + 1)
    Text2(i).Text = fracti(i + 1)
    Text3(i).Text = radii(i + 1)
Next i
Close #112
Else
Command1.Enabled = True
Command2.Enabled = True
End If
End Sub

