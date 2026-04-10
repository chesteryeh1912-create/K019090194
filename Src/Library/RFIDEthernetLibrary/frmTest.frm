VERSION 5.00
Begin VB.Form frmTest 
   BorderStyle     =   1  '固定(実線)
   Caption         =   "RFID Ethernet test Tool"
   ClientHeight    =   8250
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   12015
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8250
   ScaleWidth      =   12015
   StartUpPosition =   3  'Windows の既定値
   Begin VB.TextBox txtTag 
      BackColor       =   &H00C0FFC0&
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Index           =   17
      Left            =   8400
      TabIndex        =   102
      Top             =   4065
      Width           =   3555
   End
   Begin VB.CheckBox Check1 
      Height          =   195
      Index           =   17
      Left            =   6840
      TabIndex        =   101
      Top             =   4125
      Width           =   195
   End
   Begin VB.TextBox txtOther 
      BackColor       =   &H00C0FFC0&
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Index           =   12
      Left            =   8385
      TabIndex        =   100
      Top             =   6330
      Width           =   3555
   End
   Begin VB.TextBox txtOther 
      BackColor       =   &H00C0FFC0&
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Index           =   11
      Left            =   8385
      TabIndex        =   99
      Top             =   5970
      Width           =   3555
   End
   Begin VB.TextBox txtOther 
      BackColor       =   &H00C0FFC0&
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Index           =   10
      Left            =   8385
      TabIndex        =   98
      Top             =   5610
      Width           =   3555
   End
   Begin VB.TextBox txtOther 
      BackColor       =   &H00C0FFC0&
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Index           =   9
      Left            =   3120
      TabIndex        =   97
      Top             =   6360
      Width           =   3555
   End
   Begin VB.TextBox txtOther 
      BackColor       =   &H00C0FFC0&
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Index           =   8
      Left            =   3120
      TabIndex        =   96
      Top             =   6000
      Width           =   3555
   End
   Begin VB.TextBox txtOther 
      BackColor       =   &H00C0FFC0&
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Index           =   7
      Left            =   4020
      TabIndex        =   95
      Top             =   5640
      Width           =   2655
   End
   Begin VB.TextBox txtOther 
      BackColor       =   &H00C0FFC0&
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Index           =   6
      Left            =   3120
      TabIndex        =   94
      Text            =   "01"
      Top             =   5640
      Width           =   855
   End
   Begin VB.TextBox txtOther 
      BackColor       =   &H00C0FFC0&
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Index           =   5
      Left            =   3120
      TabIndex        =   93
      Top             =   5280
      Width           =   3555
   End
   Begin VB.TextBox txtOther 
      BackColor       =   &H00C0FFC0&
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Index           =   4
      Left            =   3120
      TabIndex        =   92
      Text            =   "12345678"
      Top             =   4920
      Width           =   3555
   End
   Begin VB.TextBox txtOther 
      BackColor       =   &H00C0FFC0&
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Index           =   3
      Left            =   3960
      TabIndex        =   91
      Top             =   4560
      Width           =   2715
   End
   Begin VB.TextBox txtOther 
      BackColor       =   &H00C0FFC0&
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Index           =   2
      Left            =   3120
      TabIndex        =   90
      Top             =   4560
      Width           =   795
   End
   Begin VB.TextBox txtOther 
      BackColor       =   &H00C0FFC0&
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Index           =   1
      Left            =   3960
      TabIndex        =   89
      Top             =   4200
      Width           =   2715
   End
   Begin VB.TextBox txtOther 
      BackColor       =   &H00C0FFC0&
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Index           =   0
      Left            =   3120
      TabIndex        =   88
      Top             =   4200
      Width           =   795
   End
   Begin VB.Frame Frame4 
      Caption         =   " Use PortNo "
      Height          =   1485
      Left            =   60
      TabIndex        =   62
      Top             =   5760
      Width           =   1395
      Begin VB.OptionButton Option4 
         Caption         =   "Port-1"
         Height          =   225
         Index           =   0
         Left            =   180
         TabIndex        =   66
         Top             =   240
         Value           =   -1  'True
         Width           =   900
      End
      Begin VB.OptionButton Option4 
         Caption         =   "Port-2"
         Height          =   225
         Index           =   1
         Left            =   180
         TabIndex        =   65
         Top             =   510
         Width           =   900
      End
      Begin VB.OptionButton Option4 
         Caption         =   "Port-3"
         Height          =   225
         Index           =   2
         Left            =   180
         TabIndex        =   64
         Top             =   780
         Width           =   900
      End
      Begin VB.OptionButton Option4 
         Caption         =   "Port-4"
         Height          =   225
         Index           =   3
         Left            =   180
         TabIndex        =   63
         Top             =   1050
         Width           =   900
      End
   End
   Begin VB.CheckBox Check1 
      Height          =   195
      Index           =   16
      Left            =   6840
      TabIndex        =   61
      Top             =   3780
      Width           =   195
   End
   Begin VB.CheckBox Check1 
      Height          =   195
      Index           =   15
      Left            =   6840
      TabIndex        =   60
      Top             =   3420
      Width           =   195
   End
   Begin VB.CheckBox Check1 
      Height          =   195
      Index           =   14
      Left            =   6840
      TabIndex        =   59
      Top             =   3060
      Width           =   195
   End
   Begin VB.CheckBox Check1 
      Height          =   195
      Index           =   13
      Left            =   6840
      TabIndex        =   58
      Top             =   2700
      Width           =   195
   End
   Begin VB.CheckBox Check1 
      Height          =   195
      Index           =   12
      Left            =   6840
      TabIndex        =   57
      Top             =   2340
      Width           =   195
   End
   Begin VB.CheckBox Check1 
      Height          =   195
      Index           =   11
      Left            =   6840
      TabIndex        =   56
      Top             =   1980
      Width           =   195
   End
   Begin VB.CheckBox Check1 
      Height          =   195
      Index           =   10
      Left            =   6840
      TabIndex        =   55
      Top             =   1620
      Width           =   195
   End
   Begin VB.CheckBox Check1 
      Height          =   195
      Index           =   9
      Left            =   6840
      TabIndex        =   54
      Top             =   1260
      Width           =   195
   End
   Begin VB.CheckBox Check1 
      Height          =   195
      Index           =   8
      Left            =   1560
      TabIndex        =   53
      Top             =   3780
      Width           =   195
   End
   Begin VB.CheckBox Check1 
      Height          =   195
      Index           =   7
      Left            =   1560
      TabIndex        =   52
      Top             =   3420
      Width           =   195
   End
   Begin VB.CheckBox Check1 
      Height          =   195
      Index           =   6
      Left            =   1560
      TabIndex        =   51
      Top             =   3060
      Width           =   195
   End
   Begin VB.CheckBox Check1 
      Height          =   195
      Index           =   5
      Left            =   1560
      TabIndex        =   50
      Top             =   2700
      Width           =   195
   End
   Begin VB.CheckBox Check1 
      Height          =   195
      Index           =   4
      Left            =   1560
      TabIndex        =   49
      Top             =   2340
      Width           =   195
   End
   Begin VB.CheckBox Check1 
      Height          =   195
      Index           =   3
      Left            =   1560
      TabIndex        =   48
      Top             =   1980
      Width           =   195
   End
   Begin VB.CheckBox Check1 
      Height          =   195
      Index           =   2
      Left            =   1560
      TabIndex        =   47
      Top             =   1620
      Width           =   195
   End
   Begin VB.CheckBox Check1 
      Height          =   195
      Index           =   1
      Left            =   1560
      TabIndex        =   46
      Top             =   1260
      Width           =   195
   End
   Begin VB.TextBox txtTag 
      BackColor       =   &H00C0FFC0&
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Index           =   16
      Left            =   8400
      TabIndex        =   43
      Top             =   3720
      Width           =   3555
   End
   Begin VB.TextBox txtTag 
      BackColor       =   &H00C0FFC0&
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Index           =   15
      Left            =   8400
      TabIndex        =   41
      Top             =   3360
      Width           =   3555
   End
   Begin VB.TextBox txtTag 
      BackColor       =   &H00C0FFC0&
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Index           =   14
      Left            =   8400
      TabIndex        =   39
      Top             =   3000
      Width           =   3555
   End
   Begin VB.TextBox txtTag 
      BackColor       =   &H00C0FFC0&
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Index           =   13
      Left            =   8400
      TabIndex        =   37
      Top             =   2640
      Width           =   3555
   End
   Begin VB.TextBox txtTag 
      BackColor       =   &H00C0FFC0&
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Index           =   12
      Left            =   8400
      TabIndex        =   35
      Top             =   2280
      Width           =   3555
   End
   Begin VB.TextBox txtTag 
      BackColor       =   &H00C0FFC0&
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Index           =   11
      Left            =   8400
      TabIndex        =   33
      Top             =   1920
      Width           =   3555
   End
   Begin VB.TextBox txtTag 
      BackColor       =   &H00C0FFC0&
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Index           =   10
      Left            =   8400
      TabIndex        =   31
      Top             =   1560
      Width           =   3555
   End
   Begin VB.TextBox txtTag 
      BackColor       =   &H00C0FFC0&
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Index           =   9
      Left            =   8400
      TabIndex        =   29
      Top             =   1200
      Width           =   3555
   End
   Begin VB.TextBox txtTag 
      BackColor       =   &H00C0FFC0&
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Index           =   8
      Left            =   3120
      TabIndex        =   27
      Top             =   3720
      Width           =   3555
   End
   Begin VB.TextBox txtTag 
      BackColor       =   &H00C0FFC0&
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Index           =   7
      Left            =   3120
      TabIndex        =   25
      Top             =   3360
      Width           =   3555
   End
   Begin VB.TextBox txtTag 
      BackColor       =   &H00C0FFC0&
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Index           =   6
      Left            =   3120
      TabIndex        =   23
      Top             =   3000
      Width           =   3555
   End
   Begin VB.TextBox txtTag 
      BackColor       =   &H00C0FFC0&
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Index           =   5
      Left            =   3120
      TabIndex        =   21
      Top             =   2640
      Width           =   3555
   End
   Begin VB.TextBox txtTag 
      BackColor       =   &H00C0FFC0&
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Index           =   4
      Left            =   3120
      TabIndex        =   19
      Top             =   2280
      Width           =   3555
   End
   Begin VB.TextBox txtTag 
      BackColor       =   &H00C0FFC0&
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Index           =   3
      Left            =   3120
      TabIndex        =   17
      Top             =   1920
      Width           =   3555
   End
   Begin VB.TextBox txtTag 
      BackColor       =   &H00C0FFC0&
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Index           =   2
      Left            =   3120
      TabIndex        =   15
      Top             =   1560
      Width           =   3555
   End
   Begin VB.TextBox txtTag 
      BackColor       =   &H00C0FFC0&
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Index           =   1
      Left            =   3120
      TabIndex        =   13
      Top             =   1200
      Width           =   3555
   End
   Begin VB.Frame Frame3 
      Caption         =   " Read or Write "
      Height          =   4485
      Left            =   60
      TabIndex        =   9
      Top             =   1200
      Width           =   1395
      Begin VB.OptionButton Option3 
         Caption         =   "NETSet"
         Enabled         =   0   'False
         Height          =   225
         Index           =   13
         Left            =   180
         TabIndex        =   77
         Top             =   4080
         Width           =   1140
      End
      Begin VB.OptionButton Option3 
         Caption         =   "WEBPass"
         Enabled         =   0   'False
         Height          =   225
         Index           =   12
         Left            =   180
         TabIndex        =   76
         Top             =   3780
         Width           =   1140
      End
      Begin VB.OptionButton Option3 
         Caption         =   "Reset"
         Height          =   225
         Index           =   11
         Left            =   180
         TabIndex        =   75
         Top             =   3480
         Width           =   1140
      End
      Begin VB.OptionButton Option3 
         Caption         =   "Noise"
         Height          =   225
         Index           =   10
         Left            =   180
         TabIndex        =   74
         Top             =   3180
         Width           =   1140
      End
      Begin VB.OptionButton Option3 
         Caption         =   "ClearHis"
         Height          =   225
         Index           =   9
         Left            =   180
         TabIndex        =   73
         Top             =   2880
         Width           =   1140
      End
      Begin VB.OptionButton Option3 
         Caption         =   "ComHis"
         Height          =   225
         Index           =   8
         Left            =   180
         TabIndex        =   72
         Top             =   2580
         Width           =   1140
      End
      Begin VB.OptionButton Option3 
         Caption         =   "LastCmd"
         Height          =   225
         Index           =   7
         Left            =   180
         TabIndex        =   71
         Top             =   2280
         Width           =   1140
      End
      Begin VB.OptionButton Option3 
         Caption         =   "Param"
         Height          =   225
         Index           =   6
         Left            =   180
         TabIndex        =   70
         Top             =   1980
         Width           =   1140
      End
      Begin VB.OptionButton Option3 
         Caption         =   "NAK"
         Height          =   225
         Index           =   5
         Left            =   180
         TabIndex        =   69
         Top             =   1680
         Width           =   900
      End
      Begin VB.OptionButton Option3 
         Caption         =   "Test"
         Height          =   225
         Index           =   4
         Left            =   180
         TabIndex        =   68
         Top             =   1380
         Width           =   900
      End
      Begin VB.OptionButton Option3 
         Caption         =   "ByteWrite"
         Height          =   225
         Index           =   3
         Left            =   180
         TabIndex        =   67
         Top             =   1080
         Width           =   1140
      End
      Begin VB.OptionButton Option3 
         Caption         =   "SameWrite"
         Height          =   225
         Index           =   2
         Left            =   180
         TabIndex        =   45
         Top             =   780
         Width           =   1140
      End
      Begin VB.OptionButton Option3 
         Caption         =   "Write"
         Height          =   225
         Index           =   1
         Left            =   180
         TabIndex        =   11
         Top             =   510
         Width           =   900
      End
      Begin VB.OptionButton Option3 
         Caption         =   "Read"
         Height          =   225
         Index           =   0
         Left            =   180
         TabIndex        =   10
         Top             =   240
         Value           =   -1  'True
         Width           =   900
      End
   End
   Begin VB.TextBox Text1 
      Alignment       =   1  '右揃え
      BackColor       =   &H00C0FFC0&
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Index           =   1
      Left            =   7020
      TabIndex        =   8
      Text            =   "7090"
      Top             =   90
      Width           =   1065
   End
   Begin VB.TextBox Text1 
      Alignment       =   1  '右揃え
      BackColor       =   &H00FFFFC0&
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Index           =   0
      Left            =   5130
      TabIndex        =   7
      Text            =   "192.168.1.131"
      Top             =   90
      Width           =   1845
   End
   Begin VB.CommandButton Command1 
      Caption         =   "SEND(&S)"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Index           =   2
      Left            =   3390
      TabIndex        =   6
      Top             =   60
      Width           =   1605
   End
   Begin VB.CommandButton Command1 
      Caption         =   "INITIALIZE(&I)"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Index           =   1
      Left            =   1740
      TabIndex        =   5
      Top             =   60
      Width           =   1605
   End
   Begin VB.CommandButton Command1 
      Caption         =   "EXIT(&X)"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Index           =   0
      Left            =   90
      TabIndex        =   4
      Top             =   60
      Width           =   1605
   End
   Begin VB.Timer timSystem 
      Left            =   30
      Top             =   0
   End
   Begin VB.Label Label1 
      Alignment       =   2  '中央揃え
      BackColor       =   &H00FFC0C0&
      BorderStyle     =   1  '実線
      Caption         =   "ID Tag Page17"
      Height          =   315
      Index           =   26
      Left            =   7080
      TabIndex        =   103
      Top             =   4065
      Width           =   1275
   End
   Begin VB.Label Label1 
      Alignment       =   2  '中央揃え
      BackColor       =   &H00FFC0C0&
      BorderStyle     =   1  '実線
      Caption         =   "NetSet"
      Height          =   315
      Index           =   25
      Left            =   7065
      TabIndex        =   87
      Top             =   6330
      Width           =   1275
   End
   Begin VB.Label Label1 
      Alignment       =   2  '中央揃え
      BackColor       =   &H00FFC0C0&
      BorderStyle     =   1  '実線
      Caption         =   "WEBPass"
      Height          =   315
      Index           =   24
      Left            =   7065
      TabIndex        =   86
      Top             =   5970
      Width           =   1275
   End
   Begin VB.Label Label1 
      Alignment       =   2  '中央揃え
      BackColor       =   &H00FFC0C0&
      BorderStyle     =   1  '実線
      Caption         =   "Noise"
      Height          =   315
      Index           =   23
      Left            =   7065
      TabIndex        =   85
      Top             =   5610
      Width           =   1275
   End
   Begin VB.Label Label1 
      Alignment       =   2  '中央揃え
      BackColor       =   &H00FFC0C0&
      BorderStyle     =   1  '実線
      Caption         =   "ComHis"
      Height          =   315
      Index           =   22
      Left            =   1800
      TabIndex        =   84
      Top             =   6360
      Width           =   1275
   End
   Begin VB.Label Label1 
      Alignment       =   2  '中央揃え
      BackColor       =   &H00FFC0C0&
      BorderStyle     =   1  '実線
      Caption         =   "LastCmd"
      Height          =   315
      Index           =   21
      Left            =   1800
      TabIndex        =   83
      Top             =   6000
      Width           =   1275
   End
   Begin VB.Label Label1 
      Alignment       =   2  '中央揃え
      BackColor       =   &H00FFC0C0&
      BorderStyle     =   1  '実線
      Caption         =   "Param"
      Height          =   315
      Index           =   20
      Left            =   1800
      TabIndex        =   82
      Top             =   5640
      Width           =   1275
   End
   Begin VB.Label Label1 
      Alignment       =   2  '中央揃え
      BackColor       =   &H00FFC0C0&
      BorderStyle     =   1  '実線
      Caption         =   "NAK"
      Height          =   315
      Index           =   19
      Left            =   1800
      TabIndex        =   81
      Top             =   5280
      Width           =   1275
   End
   Begin VB.Label Label1 
      Alignment       =   2  '中央揃え
      BackColor       =   &H00FFC0C0&
      BorderStyle     =   1  '実線
      Caption         =   "Test"
      Height          =   315
      Index           =   18
      Left            =   1800
      TabIndex        =   80
      Top             =   4920
      Width           =   1275
   End
   Begin VB.Label Label1 
      Alignment       =   2  '中央揃え
      BackColor       =   &H00FFC0C0&
      BorderStyle     =   1  '実線
      Caption         =   "Byte Write"
      Height          =   315
      Index           =   17
      Left            =   1800
      TabIndex        =   79
      Top             =   4560
      Width           =   1275
   End
   Begin VB.Label Label1 
      Alignment       =   2  '中央揃え
      BackColor       =   &H00FFC0C0&
      BorderStyle     =   1  '実線
      Caption         =   "Same Write"
      Height          =   315
      Index           =   16
      Left            =   1800
      TabIndex        =   78
      Top             =   4200
      Width           =   1275
   End
   Begin VB.Label Label1 
      Alignment       =   2  '中央揃え
      BackColor       =   &H00FFC0C0&
      BorderStyle     =   1  '実線
      Caption         =   "ID Tag Page16"
      Height          =   315
      Index           =   15
      Left            =   7080
      TabIndex        =   44
      Top             =   3720
      Width           =   1275
   End
   Begin VB.Label Label1 
      Alignment       =   2  '中央揃え
      BackColor       =   &H00FFC0C0&
      BorderStyle     =   1  '実線
      Caption         =   "ID Tag Page15"
      Height          =   315
      Index           =   14
      Left            =   7080
      TabIndex        =   42
      Top             =   3360
      Width           =   1275
   End
   Begin VB.Label Label1 
      Alignment       =   2  '中央揃え
      BackColor       =   &H00FFC0C0&
      BorderStyle     =   1  '実線
      Caption         =   "ID Tag Page14"
      Height          =   315
      Index           =   13
      Left            =   7080
      TabIndex        =   40
      Top             =   3000
      Width           =   1275
   End
   Begin VB.Label Label1 
      Alignment       =   2  '中央揃え
      BackColor       =   &H00FFC0C0&
      BorderStyle     =   1  '実線
      Caption         =   "ID Tag Page13"
      Height          =   315
      Index           =   12
      Left            =   7080
      TabIndex        =   38
      Top             =   2640
      Width           =   1275
   End
   Begin VB.Label Label1 
      Alignment       =   2  '中央揃え
      BackColor       =   &H00FFC0C0&
      BorderStyle     =   1  '実線
      Caption         =   "ID Tag Page12"
      Height          =   315
      Index           =   11
      Left            =   7080
      TabIndex        =   36
      Top             =   2280
      Width           =   1275
   End
   Begin VB.Label Label1 
      Alignment       =   2  '中央揃え
      BackColor       =   &H00FFC0C0&
      BorderStyle     =   1  '実線
      Caption         =   "ID Tag Page11"
      Height          =   315
      Index           =   10
      Left            =   7080
      TabIndex        =   34
      Top             =   1920
      Width           =   1275
   End
   Begin VB.Label Label1 
      Alignment       =   2  '中央揃え
      BackColor       =   &H00FFC0C0&
      BorderStyle     =   1  '実線
      Caption         =   "ID Tag Page10"
      Height          =   315
      Index           =   9
      Left            =   7080
      TabIndex        =   32
      Top             =   1560
      Width           =   1275
   End
   Begin VB.Label Label1 
      Alignment       =   2  '中央揃え
      BackColor       =   &H00FFC0C0&
      BorderStyle     =   1  '実線
      Caption         =   "ID Tag Page9"
      Height          =   315
      Index           =   8
      Left            =   7080
      TabIndex        =   30
      Top             =   1200
      Width           =   1275
   End
   Begin VB.Label Label1 
      Alignment       =   2  '中央揃え
      BackColor       =   &H00FFC0C0&
      BorderStyle     =   1  '実線
      Caption         =   "ID Tag Page8"
      Height          =   315
      Index           =   7
      Left            =   1800
      TabIndex        =   28
      Top             =   3720
      Width           =   1275
   End
   Begin VB.Label Label1 
      Alignment       =   2  '中央揃え
      BackColor       =   &H00FFC0C0&
      BorderStyle     =   1  '実線
      Caption         =   "ID Tag Page7"
      Height          =   315
      Index           =   6
      Left            =   1800
      TabIndex        =   26
      Top             =   3360
      Width           =   1275
   End
   Begin VB.Label Label1 
      Alignment       =   2  '中央揃え
      BackColor       =   &H00FFC0C0&
      BorderStyle     =   1  '実線
      Caption         =   "ID Tag Page6"
      Height          =   315
      Index           =   5
      Left            =   1800
      TabIndex        =   24
      Top             =   3000
      Width           =   1275
   End
   Begin VB.Label Label1 
      Alignment       =   2  '中央揃え
      BackColor       =   &H00FFC0C0&
      BorderStyle     =   1  '実線
      Caption         =   "ID Tag Page5"
      Height          =   315
      Index           =   4
      Left            =   1800
      TabIndex        =   22
      Top             =   2640
      Width           =   1275
   End
   Begin VB.Label Label1 
      Alignment       =   2  '中央揃え
      BackColor       =   &H00FFC0C0&
      BorderStyle     =   1  '実線
      Caption         =   "ID Tag Page4"
      Height          =   315
      Index           =   3
      Left            =   1800
      TabIndex        =   20
      Top             =   2280
      Width           =   1275
   End
   Begin VB.Label Label1 
      Alignment       =   2  '中央揃え
      BackColor       =   &H00FFC0C0&
      BorderStyle     =   1  '実線
      Caption         =   "ID Tag Page3"
      Height          =   315
      Index           =   2
      Left            =   1800
      TabIndex        =   18
      Top             =   1920
      Width           =   1275
   End
   Begin VB.Label Label1 
      Alignment       =   2  '中央揃え
      BackColor       =   &H00FFC0C0&
      BorderStyle     =   1  '実線
      Caption         =   "ID Tag Page2"
      Height          =   315
      Index           =   1
      Left            =   1800
      TabIndex        =   16
      Top             =   1560
      Width           =   1275
   End
   Begin VB.Label Label2 
      BackColor       =   &H00FFC0FF&
      BorderStyle     =   1  '実線
      Height          =   1395
      Left            =   1560
      TabIndex        =   14
      Top             =   6780
      Width           =   10395
   End
   Begin VB.Label Label1 
      Alignment       =   2  '中央揃え
      BackColor       =   &H00FFC0C0&
      BorderStyle     =   1  '実線
      Caption         =   "ID Tag Page1"
      Height          =   315
      Index           =   0
      Left            =   1800
      TabIndex        =   12
      Top             =   1200
      Width           =   1275
   End
   Begin VB.Label txtInfos 
      Alignment       =   2  '中央揃え
      BackColor       =   &H0000FFFF&
      BorderStyle     =   1  '実線
      BeginProperty Font 
         Name            =   "ＭＳ ゴシック"
         Size            =   11.25
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Index           =   3
      Left            =   5820
      TabIndex        =   3
      Top             =   600
      Width           =   1815
   End
   Begin VB.Label txtInfos 
      Alignment       =   2  '中央揃え
      BackColor       =   &H0000FFFF&
      BorderStyle     =   1  '実線
      BeginProperty Font 
         Name            =   "ＭＳ ゴシック"
         Size            =   11.25
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Index           =   2
      Left            =   3900
      TabIndex        =   2
      Top             =   600
      Width           =   1815
   End
   Begin VB.Label txtInfos 
      Alignment       =   2  '中央揃え
      BackColor       =   &H0000FFFF&
      BorderStyle     =   1  '実線
      BeginProperty Font 
         Name            =   "ＭＳ ゴシック"
         Size            =   11.25
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Index           =   1
      Left            =   1980
      TabIndex        =   1
      Top             =   600
      Width           =   1815
   End
   Begin VB.Label txtInfos 
      Alignment       =   2  '中央揃え
      BackColor       =   &H0000FFFF&
      BorderStyle     =   1  '実線
      BeginProperty Font 
         Name            =   "ＭＳ ゴシック"
         Size            =   11.25
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Index           =   0
      Left            =   60
      TabIndex        =   0
      Top             =   600
      Width           =   1815
   End
End
Attribute VB_Name = "frmTest"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Type RFIDTestType
    intPortNo   As Integer
    lngSockerNo As Long
    eRFIDCommand  As enumRFIDCommand
    lngPage     As Long
End Type

Private Const MDEF_LOG_FOLDER   As String = "D:\RFIDLog\"

Private m_clsRFID(1 To 4)       As RFIDEthernetClass
Private m_typRFID(1 To 4)       As RFIDTestType

' 呼び出し方（READ、WRITE専用を使う場合は1に設定)
Private Const MDEF_READ_METHOD_USE% = 1
Private Const MDEF_WRITE_METHOD_USE% = 1
Private Const MDEF_READ_RETRY_MAX% = 3

Private Sub Form_Load()

    Dim intLp1 As Integer

    ' ① Class宣言
    For intLp1% = LBound(m_clsRFID()) To UBound(m_clsRFID())

        Set m_clsRFID(intLp1%) = New RFIDEthernetClass
    Next intLp1%
    
    Command1(1).Enabled = True
    Command1(2).Enabled = False

    timSystem.Interval = 100
    timSystem.Enabled = True

End Sub
'----------------------------------------------------------------

Private Sub Form_Unload(Cancel As Integer)

    Dim intLp1 As Integer

    For intLp1% = LBound(m_clsRFID()) To UBound(m_clsRFID())

        If TypeName(m_clsRFID(intLp1%)) <> "Nothing" Then

            ' ⑨ Portを開放
            Call m_clsRFID(intLp1%).subRFIDTerminate
            ' ⑩ Classを開放
            Set m_clsRFID(intLp1%) = Nothing
        End If
    Next intLp1%

    End

End Sub
'----------------------------------------------------------------

Private Sub Command1_Click(Index As Integer)

    Dim blnRet          As Boolean
    Dim intLp1          As Integer
    Dim intLp2          As Integer
    Dim strS1           As String
    Dim strS2           As String
    Dim intI1           As Integer
    Dim intStack        As Integer
    Dim intRead         As Integer
    Dim intPort         As Integer
    Dim intStackNo      As Integer
    Dim lngAdd          As Long
    Dim lngCount        As Long
    Dim strName         As String
    Dim strAdd          As String
    Dim strAddLeft      As String
    Dim strAddSplit()   As String
    Dim strPort         As String
    Dim strCommand      As String
    Dim eRFIDCommand  As enumRFIDCommand
    Dim strIDTag()      As String
    Dim intPageCnt      As Integer

    If Index% = 0 Then
        ' Exit

        Unload Me
    ElseIf Index% = 1 Then
        ' Initialize

        strAdd$ = Trim$(Text1(0).Text)
        strPort$ = Trim$(Text1(1).Text)

        If DegitCheck%(strPort$) = 1 Then

            strAddSplit() = Split(strAdd, ".")
                        
            lngAdd = CLng(strAddSplit(3))
            For intLp1 = 0 To 2
                strAddLeft = strAddLeft & strAddSplit(intLp1) & "."
            Next intLp1

            blnRet = False
            For intLp1% = LBound(m_clsRFID()) To UBound(m_clsRFID())
'            ' とりあえず１だけテスト
'            For intLp1% = 1 To 1

                If TypeName(m_clsRFID(intLp1%)) <> "Nothing" Then
                    
'                    strName$ = "PORT" & Format$(intLp1%, "00")
                    strName$ = Format$(intLp1%, "00")
                    ' ② Portの初期化
                    blnRet _
                        = m_clsRFID(intLp1%).fncRFIDInitialize( _
                         strName$, 1, strPort$, strAddLeft & CStr(lngAdd + CLng(intLp1 - 1)), MDEF_LOG_FOLDER$, MDEF_READ_RETRY_MAX%)
                    
                End If
            Next intLp1%
            
            If blnRet Then
                ' 初期化完了

                Command1(1).Enabled = False
                Command1(2).Enabled = True
            End If
        End If
    ElseIf Index% = 2 Then
        ' Send
        
        intStack% = 0
        For intLp1% = LBound(m_typRFID()) To UBound(m_typRFID())

            If m_typRFID(intLp1%).intPortNo% = 0 Then

                intStack% = intLp1%
                Exit For
            End If
        Next intLp1%

        intRead% = -1
        For intLp1% = Option3.LBound To Option3.UBound
            If Option3(intLp1%).Value Then

                intRead% = intLp1%
                Exit For
            End If
        Next intLp1%

        intPort% = -1
        For intLp1% = Option4.LBound To Option4.UBound
            If Option4(intLp1%).Value Then

                intPort% = intLp1%
                Exit For
            End If
        Next intLp1%

        Select Case (intRead + 1)
            ' Read
            Case 1
                eRFIDCommand = enrcRead
                If MDEF_READ_METHOD_USE% = 0 Then
                ' 通常Coammandで読む
                    lngCount = 0
                    For intLp1 = 1 To 17
                        If Check1(intLp1).Value = 1 Then
                            intPageCnt = intPageCnt + 1
                            If intPageCnt > 16 Then
                                MsgBox "Read Page Max 16", vbOKOnly, "Read Page Error"
                                Exit Sub
                            End If
                            lngCount = LBitOn(lngCount, intLp1 + 1)
                            txtTag(intLp1).Text = ""
                        End If
                    Next intLp1
                    strCommand = Right$("00000000" & Hex$(lngCount), 8)
                Else
                ' 読込専用Commandで読む
                    lngCount = 0
                    For intLp1 = 1 To 17
                        If Check1(intLp1).Value = 1 Then
                            intPageCnt = intPageCnt + 1
                            If intPageCnt > 16 Then
                                MsgBox "Read Page Max 16", vbOKOnly, "Read Page Error"
                                Exit Sub
                            End If
                            lngCount = LBitOn(lngCount, intLp1 - 1)
                            txtTag(intLp1).Text = ""
                        End If
                    Next intLp1
                End If
            ' Write
            Case 2
                eRFIDCommand = enrcWrite
                If MDEF_WRITE_METHOD_USE% = 0 Then
                    ' 通常Coammandで書く
                    lngCount = 0
                    For intLp1 = 1 To 17
                        If Check1(intLp1).Value = 1 Then
                            intPageCnt = intPageCnt + 1
                            If intPageCnt > 16 Then
                                MsgBox "Write Page Max 16", vbOKOnly, "Read Page Error"
                                Exit Sub
                            End If
                            lngCount = LBitOn(lngCount, intLp1 + 1)
                            strS1 = Left$(txtTag(intLp1).Text & Space(8), 8)
                            strS2 = ""
                            For intLp2 = 1 To 8
                                strS2 = strS2 & Right$("00" & Hex$(Asc(Mid$(strS1, intLp2))), 2)
                            Next intLp2
                            strCommand = strCommand & strS2
                        End If
                    Next intLp1
                    strCommand = Right$("00000000" & Hex$(lngCount), 8) & strCommand
                Else
                    ' 書込専用Commandで書く
                    lngCount = 0
                    intI1 = 0
                    ReDim strIDTag(1 To 1)
                    For intLp1 = 1 To 17
                        If Check1(intLp1).Value = 1 Then
                            intPageCnt = intPageCnt + 1
                            If intPageCnt > 16 Then
                                MsgBox "Read Page Max 16", vbOKOnly, "Read Page Error"
                                Exit Sub
                            End If
                            lngCount = LBitOn(lngCount, intLp1 - 1)
                            strS1 = Left$(txtTag(intLp1).Text & Space(8), 8)
                            intI1 = intI1 + 1
                            ReDim Preserve strIDTag(1 To intI1)
                            strIDTag(intI1) = strS1
                        End If
                    Next intLp1
                End If
            Case 3
                ' 同一ライト
                eRFIDCommand = enrcSaWrite&
                strCommand = txtOther(0).Text & txtOther(1).Text
            Case 4
                ' バイトライト
                eRFIDCommand = enrcBWrite&
                strCommand = txtOther(2).Text & txtOther(3).Text
            Case 5
                ' テスト
                eRFIDCommand = enrcTest&
                strCommand = txtOther(4).Text
                txtOther(4).Text = ""
            Case 6
                ' NAK
                eRFIDCommand = enrcNAK&
            Case 7
                ' パラメータ取得
                eRFIDCommand = enrcParaGet&
                strCommand = txtOther(6).Text
                txtOther(7).Text = ""
            Case 8
                ' 直前コマンド取得
                eRFIDCommand = enrcLastCmd&
                txtOther(8).Text = ""
            Case 9
                ' 更新履歴取得
                eRFIDCommand = enrcComHis&
                txtOther(9).Text = ""
            Case 10
                ' 更新履歴クリア
                eRFIDCommand = enrcComHisClr&
            Case 11
                ' ノイズ測定
                eRFIDCommand = enrcNoiseSens&
                txtOther(10).Text = ""
            Case 12
                ' リセット
                eRFIDCommand = enrcReset&
            Case 13
                ' WEBパスワード設定
                eRFIDCommand = enrcPsssSet&
                strCommand = txtOther(11).Text
            Case 14
                ' ネットワーク設定
                eRFIDCommand = enrcNetworkSet&
                strCommand = txtOther(11).Text
        End Select

        If intStack% > 0 Then
        
            If eRFIDCommand = enrcRead Then
                If MDEF_READ_METHOD_USE% <> 0 Then
                    ' ③ 送信Command Set
                    blnRet _
                        = m_clsRFID((intPort% + 1)).fncRFIDReadCommandSet( _
                        intStackNo%, lngCount)
                Else
                    ' ③ 送信Command Set
                    blnRet _
                        = m_clsRFID((intPort% + 1)).fncRFIDCommandSet( _
                        eRFIDCommand, strCommand, intStackNo%)
                End If
            ElseIf eRFIDCommand = enrcWrite Then
                If MDEF_WRITE_METHOD_USE% <> 0 Then
                    ' ③ 送信Command Set
                    blnRet _
                        = m_clsRFID((intPort% + 1)).fncRFIDWriteCommandSet( _
                        intStackNo%, lngCount, strIDTag())
                Else
                    ' ③ 送信Command Set
                    blnRet _
                        = m_clsRFID((intPort% + 1)).fncRFIDCommandSet( _
                        eRFIDCommand, strCommand, intStackNo%)
                End If
            Else
                ' ③ 送信Command Set
                blnRet _
                    = m_clsRFID((intPort% + 1)).fncRFIDCommandSet( _
                    eRFIDCommand, strCommand, intStackNo%)
            End If
                
            If blnRet Then
                m_typRFID(intStack%).intPortNo% = (intPort% + 1)
                m_typRFID(intStack%).lngSockerNo& = CLng(intStackNo%)
                m_typRFID(intStack%).eRFIDCommand = eRFIDCommand
                m_typRFID(intStack%).lngPage = lngCount
            End If
        End If
    End If

End Sub
'----------------------------------------------------------------

Private Sub timSystem_Timer()

    Dim blnRet  As Boolean
    Dim blnErr  As Boolean
    Dim intPort As Integer
    Dim intLp1  As Integer
    Dim intLp2  As Integer
    Dim intLoop As Integer
    Dim intI1   As Integer
    Dim strIDTag() As String
    Dim lngRet  As Long
    Dim strRet  As String
    Dim eErrStatus As enumRFIDErrorStatus
    Dim eStackStatus As enumRFIDBufferStatus

    blnRet = False
    blnErr = False
    intPort% = 0
    For intLp1% = txtInfos.LBound To txtInfos.UBound

        With m_clsRFID(intLp1% + 1)

            If TypeName(m_clsRFID(intLp1% + 1)) <> "Nothing" Then

                ' ④ SockerのConnect Statusを取得
                lngRet& = .fncRFIDPortStatusExGet&()
                ' ⑤ SockerのConnect Status Messageを取得
                strRet$ = .fncRFIDPortErrMesGet$(lngRet&)
            End If

            txtInfos(intLp1%).Caption = strRet$

            For intLp2% = LBound(m_typRFID()) To UBound(m_typRFID())
                If m_typRFID(intLp2%).intPortNo% = (intLp1% + 1) Then
                    ' 受信待ち Port発見！

                    ' ⑥ 受信状況を監視
                    blnRet _
                        = .fncRFIDRecvStatusGet( _
                        CInt(m_typRFID(intLp2%).lngSockerNo&), blnErr)
                    If (blnRet Or blnErr) Then
                        intPort% = (intLp1% + 1)

                        If m_typRFID(intLp2%).eRFIDCommand = enrcRead Then
                            If MDEF_READ_METHOD_USE% <> 0 Then
                                ' ⑦ 受信Dataを取得
                                blnRet _
                                    = .fncRFIDReadDataGet( _
                                    CInt(m_typRFID(intLp2%).lngSockerNo&), blnErr, _
                                    strIDTag(), eStackStatus, eErrStatus)
                            Else
                                ' ⑦ 受信Dataを取得
                                blnRet _
                                    = .fncRFIDRecvDataGet( _
                                    CInt(m_typRFID(intLp2%).lngSockerNo&), blnErr, _
                                    strRet$, eStackStatus, eErrStatus)
                            End If
                        Else
                            ' ⑦ 受信Dataを取得
                            blnRet _
                                = .fncRFIDRecvDataGet( _
                                CInt(m_typRFID(intLp2%).lngSockerNo&), blnErr, _
                                strRet$, eStackStatus, eErrStatus)
                        End If

                        If eStackStatus = erbErrorCode Then
                            ' ⑧ 受信Error Messageを取得
                            strRet$ = .fncRFIDBufferErrMesGet(eErrStatus)
                        Else
                            ' Readの場合はIDTag欄へ表示
                            If m_typRFID(intLp2%).eRFIDCommand = enrcRead Then
                                If MDEF_READ_METHOD_USE% <> 0 Then
                                    intI1 = 0
                                    For intLoop = 1 To 17
                                        If LBitGet(m_typRFID(intLp2%).lngPage, intLoop - 1) <> 0 Then
                                            intI1 = intI1 + 1
                                            If intI1 <= UBound(strIDTag) Then
                                                txtTag(intLoop).Text = strIDTag(intI1)
                                            End If
                                        End If
                                    Next intLoop
                                Else
                                    Call .subConvertIDTagFromResponse(strRet$, strIDTag())
                                    intI1 = 0
                                    For intLoop = 1 To 17
                                        If LBitGet(m_typRFID(intLp2%).lngPage, intLoop + 1) <> 0 Then
                                            intI1 = intI1 + 1
                                            If intI1 <= UBound(strIDTag) Then
                                                txtTag(intLoop).Text = strIDTag(intI1)
                                            End If
                                        End If
                                    Next intLoop
                                End If
                            ' テスト
                            ElseIf m_typRFID(intLp2%).eRFIDCommand = enrcTest& Then
                                txtOther(4).Text = strRet$
                            ' パラメータ取得
                            ElseIf m_typRFID(intLp2%).eRFIDCommand = enrcParaGet& Then
                                txtOther(7).Text = strRet$
                            ' 直前コマンド取得
                            ElseIf m_typRFID(intLp2%).eRFIDCommand = enrcLastCmd& Then
                                txtOther(8).Text = strRet$
                            ' 更新履歴取得
                            ElseIf m_typRFID(intLp2%).eRFIDCommand = enrcComHis& Then
                                txtOther(9).Text = strRet$
                            ' ノイズ測定
                            ElseIf m_typRFID(intLp2%).eRFIDCommand = enrcNoiseSens& Then
                                txtOther(10).Text = strRet$
                            End If
                        End If

                        Label2.Caption = strRet$

                        m_typRFID(intLp2%).intPortNo% = 0
                        m_typRFID(intLp2%).lngSockerNo& = 0&
                        m_typRFID(intLp2%).eRFIDCommand = 0
                        m_typRFID(intLp2%).lngPage = 0
                        Exit For
                    End If
                End If
            Next intLp2%

        End With

        If (blnRet Or blnErr) Then Exit For
    Next intLp1%

End Sub
'----------------------------------------------------------------
