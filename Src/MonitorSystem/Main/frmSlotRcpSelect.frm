VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Begin VB.Form frmSlotRcpSelect 
   BorderStyle     =   3  'Âù½u©T©w¹ï¸Ü¤è¶ô
   Caption         =   "SlotRecipeSelect"
   ClientHeight    =   10140
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   17265
   ControlBox      =   0   'False
   ForeColor       =   &H80000008&
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   2  '¦Û­q½Õ¦â½L
   ScaleHeight     =   10140
   ScaleWidth      =   17265
   Tag             =   "SlotRcpSelectForm"
   Visible         =   0   'False
   Begin VB.Frame frmAll 
      BorderStyle     =   0  '¨S¦³®Ø½u
      Height          =   9195
      Left            =   0
      TabIndex        =   25
      Top             =   960
      Width           =   17340
      Begin VB.Frame frmCas 
         Caption         =   "Casette"
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   15.75
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   8175
         Index           =   0
         Left            =   90
         TabIndex        =   26
         Top             =   0
         Width           =   17055
         Begin VB.CommandButton cmdInspect 
            Caption         =   "----"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Index           =   24
            Left            =   4830
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   83
            Top             =   810
            Width           =   900
         End
         Begin VB.CommandButton cmdInspect 
            Caption         =   "----"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Index           =   23
            Left            =   4830
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   82
            Top             =   1650
            Width           =   900
         End
         Begin VB.CommandButton cmdInspect 
            Caption         =   "----"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Index           =   22
            Left            =   4830
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   81
            Top             =   2490
            Width           =   900
         End
         Begin VB.CommandButton cmdInspect 
            Caption         =   "----"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Index           =   21
            Left            =   4830
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   80
            Top             =   3345
            Width           =   900
         End
         Begin VB.CommandButton cmdInspect 
            Caption         =   "----"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Index           =   20
            Left            =   4830
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   79
            Top             =   4170
            Width           =   900
         End
         Begin VB.CommandButton cmdInspect 
            Caption         =   "----"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Index           =   19
            Left            =   4830
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   78
            Top             =   5025
            Width           =   900
         End
         Begin VB.CommandButton cmdInspect 
            Caption         =   "----"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Index           =   18
            Left            =   4830
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   77
            Top             =   5865
            Width           =   900
         End
         Begin VB.CommandButton cmdInspect 
            Caption         =   "----"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Index           =   17
            Left            =   4830
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   76
            Top             =   6705
            Width           =   900
         End
         Begin VB.CommandButton cmdInspect 
            Caption         =   "----"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Index           =   16
            Left            =   4830
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   75
            Top             =   7530
            Width           =   900
         End
         Begin VB.CommandButton cmdInspect 
            Caption         =   "----"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Index           =   15
            Left            =   10395
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   74
            Top             =   810
            Width           =   900
         End
         Begin VB.CommandButton cmdInspect 
            Caption         =   "----"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Index           =   14
            Left            =   10395
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   73
            Top             =   1650
            Width           =   900
         End
         Begin VB.CommandButton cmdInspect 
            Caption         =   "----"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Index           =   13
            Left            =   10395
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   72
            Top             =   2490
            Width           =   900
         End
         Begin VB.CommandButton cmdInspect 
            Caption         =   "----"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Index           =   12
            Left            =   10395
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   71
            Top             =   3345
            Width           =   900
         End
         Begin VB.CommandButton cmdInspect 
            Caption         =   "----"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Index           =   11
            Left            =   10395
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   70
            Top             =   4170
            Width           =   900
         End
         Begin VB.CommandButton cmdInspect 
            Caption         =   "----"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Index           =   10
            Left            =   10395
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   69
            Top             =   5025
            Width           =   900
         End
         Begin VB.CommandButton cmdInspect 
            Caption         =   "----"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Index           =   9
            Left            =   10395
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   68
            Top             =   5865
            Width           =   900
         End
         Begin VB.CommandButton cmdInspect 
            Caption         =   "----"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Index           =   8
            Left            =   10395
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   67
            Top             =   6705
            Width           =   900
         End
         Begin VB.CommandButton cmdInspect 
            Caption         =   "----"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Index           =   7
            Left            =   10395
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   66
            Top             =   7530
            Width           =   900
         End
         Begin VB.CommandButton cmdInspect 
            Caption         =   "----"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Index           =   6
            Left            =   15960
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   65
            Top             =   810
            Width           =   900
         End
         Begin VB.CommandButton cmdInspect 
            Caption         =   "----"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Index           =   5
            Left            =   15960
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   64
            Top             =   1650
            Width           =   900
         End
         Begin VB.CommandButton cmdInspect 
            Caption         =   "----"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Index           =   4
            Left            =   15960
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   63
            Top             =   2490
            Width           =   900
         End
         Begin VB.CommandButton cmdInspect 
            Caption         =   "----"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Index           =   3
            Left            =   15960
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   62
            Top             =   3345
            Width           =   900
         End
         Begin VB.CommandButton cmdInspect 
            Caption         =   "----"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Index           =   2
            Left            =   15960
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   61
            Top             =   4170
            Width           =   900
         End
         Begin VB.CommandButton cmdInspect 
            Caption         =   "----"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Index           =   1
            Left            =   15960
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   60
            Top             =   5010
            Width           =   900
         End
         Begin VB.CommandButton cmdInspect 
            Caption         =   "----"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Index           =   0
            Left            =   15960
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   59
            Top             =   5850
            Width           =   900
         End
         Begin VB.ComboBox cmbRcpNum 
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   435
            Index           =   24
            Left            =   720
            Style           =   2  '³æ¯Â¤U©Ô¦¡
            TabIndex        =   0
            Top             =   840
            Width           =   4000
         End
         Begin VB.ComboBox cmbRcpNum 
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   435
            Index           =   23
            Left            =   720
            Style           =   2  '³æ¯Â¤U©Ô¦¡
            TabIndex        =   1
            Top             =   1680
            Width           =   4000
         End
         Begin VB.ComboBox cmbRcpNum 
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   435
            Index           =   22
            Left            =   720
            Style           =   2  '³æ¯Â¤U©Ô¦¡
            TabIndex        =   2
            Top             =   2520
            Width           =   4000
         End
         Begin VB.ComboBox cmbRcpNum 
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   435
            Index           =   21
            Left            =   720
            Style           =   2  '³æ¯Â¤U©Ô¦¡
            TabIndex        =   3
            Top             =   3360
            Width           =   4000
         End
         Begin VB.ComboBox cmbRcpNum 
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   435
            Index           =   20
            Left            =   720
            Style           =   2  '³æ¯Â¤U©Ô¦¡
            TabIndex        =   4
            Top             =   4200
            Width           =   4000
         End
         Begin VB.ComboBox cmbRcpNum 
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   435
            Index           =   19
            Left            =   720
            Style           =   2  '³æ¯Â¤U©Ô¦¡
            TabIndex        =   5
            Top             =   5040
            Width           =   4000
         End
         Begin VB.ComboBox cmbRcpNum 
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   435
            Index           =   18
            Left            =   720
            Style           =   2  '³æ¯Â¤U©Ô¦¡
            TabIndex        =   6
            Top             =   5880
            Width           =   4000
         End
         Begin VB.ComboBox cmbRcpNum 
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   435
            Index           =   17
            Left            =   720
            Style           =   2  '³æ¯Â¤U©Ô¦¡
            TabIndex        =   7
            Top             =   6720
            Width           =   4000
         End
         Begin VB.ComboBox cmbRcpNum 
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   435
            Index           =   16
            Left            =   720
            Style           =   2  '³æ¯Â¤U©Ô¦¡
            TabIndex        =   8
            Top             =   7560
            Width           =   4000
         End
         Begin VB.ComboBox cmbRcpNum 
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   435
            Index           =   15
            Left            =   6285
            Style           =   2  '³æ¯Â¤U©Ô¦¡
            TabIndex        =   9
            Top             =   840
            Width           =   4000
         End
         Begin VB.ComboBox cmbRcpNum 
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   435
            Index           =   14
            Left            =   6285
            Style           =   2  '³æ¯Â¤U©Ô¦¡
            TabIndex        =   10
            Top             =   1680
            Width           =   4000
         End
         Begin VB.ComboBox cmbRcpNum 
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   435
            Index           =   13
            Left            =   6285
            Style           =   2  '³æ¯Â¤U©Ô¦¡
            TabIndex        =   11
            Top             =   2520
            Width           =   4000
         End
         Begin VB.ComboBox cmbRcpNum 
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   435
            Index           =   12
            Left            =   6285
            Style           =   2  '³æ¯Â¤U©Ô¦¡
            TabIndex        =   12
            Top             =   3360
            Width           =   4000
         End
         Begin VB.ComboBox cmbRcpNum 
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   435
            Index           =   11
            Left            =   6285
            Style           =   2  '³æ¯Â¤U©Ô¦¡
            TabIndex        =   13
            Top             =   4200
            Width           =   4000
         End
         Begin VB.ComboBox cmbRcpNum 
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   435
            Index           =   10
            Left            =   6285
            Style           =   2  '³æ¯Â¤U©Ô¦¡
            TabIndex        =   14
            Top             =   5040
            Width           =   4000
         End
         Begin VB.ComboBox cmbRcpNum 
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   435
            Index           =   9
            Left            =   6285
            Style           =   2  '³æ¯Â¤U©Ô¦¡
            TabIndex        =   15
            Top             =   5880
            Width           =   4000
         End
         Begin VB.ComboBox cmbRcpNum 
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   435
            Index           =   8
            Left            =   6285
            Style           =   2  '³æ¯Â¤U©Ô¦¡
            TabIndex        =   16
            Top             =   6720
            Width           =   4000
         End
         Begin VB.ComboBox cmbRcpNum 
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   435
            Index           =   7
            Left            =   6285
            Style           =   2  '³æ¯Â¤U©Ô¦¡
            TabIndex        =   17
            Top             =   7560
            Width           =   4000
         End
         Begin VB.ComboBox cmbRcpNum 
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   435
            Index           =   6
            Left            =   11865
            Style           =   2  '³æ¯Â¤U©Ô¦¡
            TabIndex        =   18
            Top             =   840
            Width           =   4000
         End
         Begin VB.ComboBox cmbRcpNum 
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   435
            Index           =   5
            Left            =   11865
            Style           =   2  '³æ¯Â¤U©Ô¦¡
            TabIndex        =   19
            Top             =   1680
            Width           =   4000
         End
         Begin VB.ComboBox cmbRcpNum 
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   435
            Index           =   4
            Left            =   11865
            Style           =   2  '³æ¯Â¤U©Ô¦¡
            TabIndex        =   20
            Top             =   2520
            Width           =   4000
         End
         Begin VB.ComboBox cmbRcpNum 
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   435
            Index           =   3
            Left            =   11865
            Style           =   2  '³æ¯Â¤U©Ô¦¡
            TabIndex        =   21
            Top             =   3360
            Width           =   4000
         End
         Begin VB.ComboBox cmbRcpNum 
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   435
            Index           =   2
            Left            =   11865
            Style           =   2  '³æ¯Â¤U©Ô¦¡
            TabIndex        =   22
            Top             =   4200
            Width           =   4000
         End
         Begin VB.ComboBox cmbRcpNum 
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   435
            Index           =   1
            Left            =   11865
            Style           =   2  '³æ¯Â¤U©Ô¦¡
            TabIndex        =   23
            Top             =   5040
            Width           =   4000
         End
         Begin VB.ComboBox cmbRcpNum 
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   435
            Index           =   0
            Left            =   11865
            Style           =   2  '³æ¯Â¤U©Ô¦¡
            TabIndex        =   24
            Top             =   5880
            Width           =   4000
         End
         Begin VB.Label lblRecipeID 
            Alignment       =   2  '¸m¤¤¹ï»ô
            Caption         =   "25"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   420
            Index           =   24
            Left            =   240
            TabIndex        =   58
            Top             =   840
            Width           =   480
         End
         Begin VB.Label lblRecipeTitle 
            Caption         =   "Slot   Recipe"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Index           =   2
            Left            =   11385
            TabIndex        =   57
            Top             =   360
            Width           =   5490
         End
         Begin VB.Label lblRecipeTitle 
            Caption         =   "Slot   Recipe"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Index           =   1
            Left            =   5835
            TabIndex        =   56
            Top             =   360
            Width           =   5490
         End
         Begin VB.Label lblRecipeID 
            Alignment       =   2  '¸m¤¤¹ï»ô
            Caption         =   "24"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   420
            Index           =   23
            Left            =   240
            TabIndex        =   55
            Top             =   1680
            Width           =   480
         End
         Begin VB.Label lblRecipeID 
            Alignment       =   2  '¸m¤¤¹ï»ô
            Caption         =   "23"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   420
            Index           =   22
            Left            =   240
            TabIndex        =   54
            Top             =   2520
            Width           =   480
         End
         Begin VB.Label lblRecipeID 
            Alignment       =   2  '¸m¤¤¹ï»ô
            Caption         =   "22"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   420
            Index           =   21
            Left            =   240
            TabIndex        =   53
            Top             =   3360
            Width           =   480
         End
         Begin VB.Label lblRecipeID 
            Alignment       =   2  '¸m¤¤¹ï»ô
            Caption         =   "21"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   420
            Index           =   20
            Left            =   240
            TabIndex        =   52
            Top             =   4200
            Width           =   480
         End
         Begin VB.Label lblRecipeID 
            Alignment       =   2  '¸m¤¤¹ï»ô
            Caption         =   "20"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   420
            Index           =   19
            Left            =   240
            TabIndex        =   51
            Top             =   5040
            Width           =   480
         End
         Begin VB.Label lblRecipeID 
            Alignment       =   2  '¸m¤¤¹ï»ô
            Caption         =   "19"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   420
            Index           =   18
            Left            =   240
            TabIndex        =   50
            Top             =   5880
            Width           =   480
         End
         Begin VB.Label lblRecipeID 
            Alignment       =   2  '¸m¤¤¹ï»ô
            Caption         =   "18"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   420
            Index           =   17
            Left            =   240
            TabIndex        =   49
            Top             =   6720
            Width           =   480
         End
         Begin VB.Label lblRecipeID 
            Alignment       =   2  '¸m¤¤¹ï»ô
            Caption         =   "17"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   420
            Index           =   16
            Left            =   240
            TabIndex        =   48
            Top             =   7560
            Width           =   480
         End
         Begin VB.Label lblRecipeID 
            Alignment       =   2  '¸m¤¤¹ï»ô
            Caption         =   "16"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   420
            Index           =   15
            Left            =   5805
            TabIndex        =   47
            Top             =   840
            Width           =   480
         End
         Begin VB.Label lblRecipeID 
            Alignment       =   2  '¸m¤¤¹ï»ô
            Caption         =   "15"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   420
            Index           =   14
            Left            =   5805
            TabIndex        =   46
            Top             =   1680
            Width           =   480
         End
         Begin VB.Label lblRecipeID 
            Alignment       =   2  '¸m¤¤¹ï»ô
            Caption         =   "14"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   420
            Index           =   13
            Left            =   5805
            TabIndex        =   45
            Top             =   2520
            Width           =   480
         End
         Begin VB.Label lblRecipeID 
            Alignment       =   2  '¸m¤¤¹ï»ô
            Caption         =   "13"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   420
            Index           =   12
            Left            =   5805
            TabIndex        =   44
            Top             =   3360
            Width           =   480
         End
         Begin VB.Label lblRecipeID 
            Alignment       =   2  '¸m¤¤¹ï»ô
            Caption         =   "12"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   420
            Index           =   11
            Left            =   5805
            TabIndex        =   43
            Top             =   4200
            Width           =   480
         End
         Begin VB.Label lblRecipeID 
            Alignment       =   2  '¸m¤¤¹ï»ô
            Caption         =   "11"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   420
            Index           =   10
            Left            =   5805
            TabIndex        =   42
            Top             =   5040
            Width           =   480
         End
         Begin VB.Label lblRecipeID 
            Alignment       =   2  '¸m¤¤¹ï»ô
            Caption         =   "10"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   420
            Index           =   9
            Left            =   5805
            TabIndex        =   41
            Top             =   5880
            Width           =   480
         End
         Begin VB.Label lblRecipeID 
            Alignment       =   2  '¸m¤¤¹ï»ô
            Caption         =   "09"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   420
            Index           =   8
            Left            =   5805
            TabIndex        =   40
            Top             =   6720
            Width           =   480
         End
         Begin VB.Label lblRecipeID 
            Alignment       =   2  '¸m¤¤¹ï»ô
            Caption         =   "08"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   420
            Index           =   7
            Left            =   5805
            TabIndex        =   39
            Top             =   7560
            Width           =   480
         End
         Begin VB.Label lblRecipeID 
            Alignment       =   2  '¸m¤¤¹ï»ô
            Caption         =   "07"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   420
            Index           =   6
            Left            =   11385
            TabIndex        =   38
            Top             =   840
            Width           =   480
         End
         Begin VB.Label lblRecipeID 
            Alignment       =   2  '¸m¤¤¹ï»ô
            Caption         =   "06"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   420
            Index           =   5
            Left            =   11385
            TabIndex        =   37
            Top             =   1680
            Width           =   480
         End
         Begin VB.Label lblRecipeID 
            Alignment       =   2  '¸m¤¤¹ï»ô
            Caption         =   "05"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   420
            Index           =   4
            Left            =   11385
            TabIndex        =   36
            Top             =   2520
            Width           =   480
         End
         Begin VB.Label lblRecipeID 
            Alignment       =   2  '¸m¤¤¹ï»ô
            Caption         =   "04"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   420
            Index           =   3
            Left            =   11385
            TabIndex        =   35
            Top             =   3360
            Width           =   480
         End
         Begin VB.Label lblRecipeID 
            Alignment       =   2  '¸m¤¤¹ï»ô
            Caption         =   "03"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   420
            Index           =   2
            Left            =   11385
            TabIndex        =   34
            Top             =   4200
            Width           =   480
         End
         Begin VB.Label lblRecipeID 
            Alignment       =   2  '¸m¤¤¹ï»ô
            Caption         =   "02"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   420
            Index           =   1
            Left            =   11385
            TabIndex        =   33
            Top             =   5040
            Width           =   480
         End
         Begin VB.Label lblRecipeID 
            Alignment       =   2  '¸m¤¤¹ï»ô
            Caption         =   "01"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   420
            Index           =   0
            Left            =   11385
            TabIndex        =   32
            Top             =   5880
            Width           =   480
         End
         Begin VB.Label lblRecipeTitle 
            Caption         =   "Slot   Recipe"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Index           =   0
            Left            =   120
            TabIndex        =   27
            Top             =   360
            Width           =   5595
         End
      End
      Begin Threed.SSCommand CancelButton 
         Height          =   915
         Index           =   0
         Left            =   4320
         TabIndex        =   28
         Top             =   8200
         Width           =   1335
         _Version        =   65536
         _ExtentX        =   2355
         _ExtentY        =   1614
         _StockProps     =   78
         Caption         =   "CANCEL"
         ForeColor       =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   12
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Enabled         =   0   'False
         Font3D          =   2
         Outline         =   0   'False
      End
      Begin Threed.SSCommand OKButton 
         Height          =   915
         Index           =   0
         Left            =   2745
         TabIndex        =   29
         Top             =   8205
         Width           =   1335
         _Version        =   65536
         _ExtentX        =   2355
         _ExtentY        =   1614
         _StockProps     =   78
         Caption         =   "OK"
         ForeColor       =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   12
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Enabled         =   0   'False
         Font3D          =   2
         Outline         =   0   'False
      End
      Begin Threed.SSCommand ExitButton 
         Height          =   915
         Left            =   120
         TabIndex        =   30
         Top             =   8205
         Width           =   1335
         _Version        =   65536
         _ExtentX        =   2355
         _ExtentY        =   1614
         _StockProps     =   78
         Caption         =   "Exit"
         ForeColor       =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   12
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Font3D          =   2
         Outline         =   0   'False
      End
      Begin VB.Label lblChkNoRcp 
         Caption         =   "Please select recipe"
         BeginProperty Font 
            Name            =   "·s²Ó©úÅé"
            Size            =   20.25
            Charset         =   136
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   615
         Left            =   6360
         TabIndex        =   85
         Top             =   8400
         Visible         =   0   'False
         Width           =   3735
      End
   End
   Begin Threed.SSPanel MessagePanel 
      Height          =   900
      Left            =   0
      TabIndex        =   31
      Top             =   0
      Width           =   17190
      _Version        =   65536
      _ExtentX        =   30321
      _ExtentY        =   1587
      _StockProps     =   15
      Caption         =   "Select Recipe"
      ForeColor       =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS PGothic"
         Size            =   15.75
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelWidth      =   2
      BorderWidth     =   2
      BevelInner      =   1
      Font3D          =   4
      Begin VB.CommandButton btnClearRcp 
         Caption         =   "ClearAll"
         Height          =   495
         Left            =   480
         TabIndex        =   84
         Top             =   240
         Width           =   855
      End
      Begin VB.Timer timMain 
         Left            =   0
         Top             =   0
      End
   End
End
Attribute VB_Name = "frmSlotRcpSelect"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'============================================================================
'
'       ƒEƒFƒn[”—£‘•’u
'
'           [ frmSlotRcpSelect ]
'
'
'
'----------------------------------------------------------------------------
'
'                           First-Revision  2010/08/27
'
'============================================================================
Option Explicit

' *** Password”FØ—p
Private Const DEFP_MY_PWFUNCNO  As Integer = 101        ' ƒ‚ƒjƒ^I—¹‚Ì‹@”\”Ô†

Private Const DEFP_LOT_MAX      As Integer = 25         ' Lot Max–‡”
Private Const DEFP_FOCUS_COLOR  As Long = &HFFFFC0      ' Œ»İƒtƒH[ƒJƒX‚Ì‚ ‚éêŠ•\¦F

' Ins. 2015/10/13 by Y.Tanabe ***>
Private Enum E_Inspected
    NotInspected = 0                                    ' 0:ŒŸ¸w’è‰ğœ
    Upper                                               ' 1:ŒŸ¸¶¾¯Äã’i
    Lower                                               ' 2:ŒŸ¸¶¾¯Ä‰º’i
End Enum
' <***

Private WithEvents m_frmPassIn  As frmPasswordInput     ' ƒpƒXƒ[ƒh“ü—ÍƒtƒH[ƒ€‚Ö‚ÌQÆ
Attribute m_frmPassIn.VB_VarHelpID = -1

Private m_hPassIn               As Integer
Private m_intAuthState          As Integer              ' ”FØó‘Ôi0:‚Ü‚¾ 1:”FØ’† 2:”FØÏ‚İ)

Private m_lngNonFocusColor      As Long                 ' ’Êí•\¦F

Private m_clsRcpList            As New StringListClass  ' Œ»İÓ°ÄŞÚ¼ËßØ½Ä

Private m_clsOpal               As New OpalClass        ' ”Ä—p

Private m_intRecipeNo(1 To DEFP_LOT_MAX)    As Integer  ' ƒŒƒVƒsNo
Private m_intCasNo              As Integer  ' ƒJƒZƒbƒgNo
' Ins. 2015/10/06 by Y.Tanabe ***>
Private m_intInspectSlotNo(1 To 2)  As Integer          ' ŒŸ¸¶¾¯Äw’è‚Ì½Û¯Ä”Ô†
' <***

Public Sub DisplayForm(ByVal intCasNo As Integer)

    ' •Ï”éŒ¾
    Dim intLevel        As Integer
    Dim intResult       As Integer

    If m_intAuthState = AUTH_NONE Then

        Me.Enabled = False
        ' PassIn‚ÌV‚µ‚¢ƒnƒ“ƒhƒ‹‚ğæ“¾‚·‚éB
        m_hPassIn = GetNewPassInHandle()
        ' PassInƒtƒH[ƒ€‚Ö‚ÌQÆ‚ğæ“¾‚·‚éB
        Set m_frmPassIn = GetPassInFormInstance(m_hPassIn)
        ' ”FØƒŒƒxƒ‹‚Ìæ“¾
        intLevel% = GetFunctionPasswordLevel(DEFP_MY_PWFUNCNO%)
        ' ƒpƒXƒ[ƒh“ü—Íƒ`ƒFƒbƒN‚ğs‚¤
        intResult% = Password.PasswordCheck(m_hPassIn%, intLevel%, , , , Me)

        If intResult% = 0 Then
            If m_intAuthState = AUTH_NONE Then      ' ”FØ’†‚É
                m_intAuthState = AUTH_NOW
            End If
        Else
            Call m_frmPassIn_AuthTerminate(PASS_AUTH_NG)
        End If
    End If
    
    m_intCasNo% = intCasNo%
    frmCas(0).Caption = "LP" & CStr(m_intCasNo%)
    Call zsubInitRcpCombo
    
    Call CenterMovetoForm(Me)
    Me.Top = 0
    OKButton(0).Enabled = True
    CancelButton(0).Enabled = True

End Sub
'----------------------------------------------------------------------------

Private Sub btnClearRcp_Click()  'steven 20171026
    Dim intMax   As Integer
    Dim intLp    As Integer
    
    intMax% = fncGetMaxWafer(m_intCasNo%)

    For intLp% = 1 To intMax%
        cmbRcpNum(intLp% - 1).ListIndex = 0
    Next intLp%

End Sub

Private Sub CancelButton_Click(Index As Integer)
    
    Call setRcpCombo

End Sub

' Ins. 2015/10/06 by Y.Tanabe ***>
Private Sub Form_Unload(Cancel As Integer)

    Call frmBarcodeRead.FormInputPossible

End Sub
' <***

Private Sub m_frmPassIn_AuthTerminate(intResult As PasswordAuthResultConst)

    'ƒnƒ“ƒhƒ‹‚ÌŠJ•ú
    Call Password.ReleasePassInHandle(m_hPassIn)
    Set m_frmPassIn = Nothing

    Me.Enabled = True

    Select Case intResult
        Case PASS_AUTH_NG
            m_intAuthState = AUTH_NONE
            'I—¹‚·‚é
            Unload Me
            Exit Sub
        Case PASS_AUTH_OK
            m_intAuthState = AUTH_FINISHED

            MessagePanel.ForeColor = RGB(0, 0, 0)

        Case PASS_AUTH_SUPERUSER
            m_intAuthState = AUTH_FINISHED

            MessagePanel.ForeColor = RGB(0, 0, 0)

    End Select

End Sub
'----------------------------------------------------------------------------

Private Sub ExitButton_Click()

    ' I—¹
    timMain.Enabled = False
    Unload Me

End Sub

Private Sub cmbRcpNum_Click(Index As Integer)
    
    ' Del. 2015/10/13 by Y.Tanabe ***>
    'Dim pLine   As New StringListClass
    '
    'Call pLine.Clear
    '
    'pLine.CommaText$ = m_clsRcpList.Strings$(cmbRcpNum(Index%).ListIndex%)
    ' <***
    
    ' Ins. 2015/10/13 by Y.Tanabe ***>
    ' ƒŒƒVƒs‚ª‘I‘ğ‚³‚ê‚Ä‚¢‚È‚¢‚Ì‚ÅAŒŸ¸¶¾¯Äs‚«‚Ì•\¦‚ğæ‚èÁ‚·
    If cmbRcpNum(Index%).ListIndex = 0 Then
        Call SetInspectedSlot(Index%, E_Inspected.NotInspected)
    End If
    ' <***
    
End Sub

Private Sub cmbRcpNum_DropDown(Index As Integer)
    ' ƒtƒH[ƒJƒX•\¦
    If cmbRcpNum(Index%).BackColor = DEFP_FOCUS_COLOR& Then
        Exit Sub    ' Šù‚ÉF‚ª•ÏX‚³‚ê‚Ä‚¢‚é‚Ì‚Å‰½‚à‚µ‚È‚¢
    End If
    m_lngNonFocusColor& = cmbRcpNum(Index%).BackColor
    cmbRcpNum(Index%).BackColor = DEFP_FOCUS_COLOR&
End Sub

Private Sub cmbRcpNum_GotFocus(Index As Integer)
    ' ƒtƒH[ƒJƒX•\¦
    If cmbRcpNum(Index%).BackColor = DEFP_FOCUS_COLOR& Then
        Exit Sub    ' Šù‚ÉF‚ª•ÏX‚³‚ê‚Ä‚¢‚é‚Ì‚Å‰½‚à‚µ‚È‚¢
    End If
    m_lngNonFocusColor& = cmbRcpNum(Index%).BackColor
    cmbRcpNum(Index%).BackColor = DEFP_FOCUS_COLOR&
End Sub

Private Sub cmbRcpNum_LostFocus(Index As Integer)
    ' ƒtƒH[ƒJƒX•\¦‚ğ–ß‚·
    cmbRcpNum(Index%).BackColor = m_lngNonFocusColor&
End Sub

'----------------------------------------------------------------------------

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)

    Call OperationKeyPanelService(KeyCode%, Shift%)

End Sub
'----------------------------------------------------------------------------

Private Sub Form_Load()

    MessagePanel.Caption = "Select Recipe"
    frmCas(0).Caption = "LP1"
    lblRecipeTitle(0) = "Slot Recipe"
    lblRecipeTitle(1) = "Slot Recipe"
    lblRecipeTitle(2) = "Slot Recipe"


    OKButton(0).Picture = LoadPicture(ToolBerBmpData(eTBR_Return).strFilename)
    OKButton(0).ToolTipText = ToolBerBmpData(eTBR_Ok).strText
    CancelButton(0).Picture = LoadPicture(ToolBerBmpData(eTBR_Cancel).strFilename)
    CancelButton(0).ToolTipText = ToolBerBmpData(eTBR_Cancel).strText
    ExitButton.Picture = LoadPicture(ToolBerBmpData(eTBR_ExitSub).strFilename)
    ExitButton.ToolTipText = ToolBerBmpData(eTBR_ExitSub).strText

    ' MassagePanel
    MessagePanel.ForeColor = MessagePanel.BackColor

    ' Button
    OKButton(0).Enabled = False
    CancelButton(0).Enabled = False

    ' ”FØ‚Ü‚¾
    m_intAuthState = AUTH_NONE
End Sub

Private Sub zsubInitRcpCombo()
        
    Dim lngAns      As Long
    Dim intRcpNum   As Integer
    Dim intIndex    As Integer
    Dim strNotSel   As String
    
    ' Rep. 2015/10/06 by Y.Tanabe ***>
    'Call frmBarcodeRead.GetSlotRcpData(m_intRecipeNo(), m_intCasNo%)
    Call frmBarcodeRead.GetSlotRcpData(m_intRecipeNo(), m_intCasNo%, m_intInspectSlotNo())
    ' <***
    
    ' Ú¼ËßºİÎŞ‚Ì±²ÃÑ¾¯Ä
    Call m_clsRcpList.Clear
    lngAns& = fncGetRcpIdList&(g_intWaferMode%, m_clsRcpList)
    If lngAns& <> 0 Then
        ' log
    End If
        strNotSel$ = "0,Not selected recipe,"
   Call m_clsRcpList.Insert(0, strNotSel$)
    Call setRcpCombo(True)
    
End Sub

Private Sub setRcpCombo(Optional ByVal blnInit As Boolean = False)
    
    Dim lngLp       As Long
    Dim intMax      As Integer
    Dim intLp       As Integer
    Dim intPortNum  As Integer
    Dim pLine       As New StringListClass
    
    intMax% = fncGetMaxWafer(m_intCasNo%)
    
    intPortNum% = fncGetLPNumber(m_intCasNo%)
    For intLp% = 1 To intMax%
        cmbRcpNum(intLp% - 1).Clear
        lngLp& = 0
        Do While lngLp& < m_clsRcpList.Count&
            Call pLine.Clear
            pLine.CommaText$ = m_clsRcpList.Strings$(lngLp&)
            cmbRcpNum(intLp% - 1).AddItem Left(pLine.Strings$(1) & Space(25), 21)
            lngLp& = lngLp& + 1
        Loop
        cmbRcpNum(intLp% - 1).ListIndex% = m_intRecipeNo%(intLp%)
        ' Šî”Â‚ª‚È‚¢ƒXƒƒbƒg‚Í‘I‘ğ•s‰Â‚Æ‚·‚é
        If IsExists_PortNum(intPortNum%) Then
            If GetSlotProcStatus(intPortNum%, intLp%) = 0 Then
                cmbRcpNum(intLp% - 1).Enabled = False 'bypassx
                ' Ins. 2015/10/13 by Y.Tanabe ***>
                cmdInspect(intLp% - 1).Visible = False
                cmdInspect(intLp% - 1).Enabled = False
                ' <***
                ' Ins. 2017/04/27 by Y.Tomita ***>
                Call SetInspectedSlot(intLp% - 1, E_Inspected.NotInspected)
                ' <***
            Else
                cmbRcpNum(intLp% - 1).Enabled = True
                ' Ins. 2015/10/13 by Y.Tanabe ***>
                cmdInspect(intLp% - 1).Visible = True
                cmdInspect(intLp% - 1).Enabled = True
                
                If intLp% = m_intInspectSlotNo(E_Inspected.Upper) Then
                    Call SetInspectedSlot(intLp% - 1, E_Inspected.Upper)
                
                ElseIf intLp% = m_intInspectSlotNo(E_Inspected.Lower) Then
                    Call SetInspectedSlot(intLp% - 1, E_Inspected.Lower)
                    
                Else
                    Call SetInspectedSlot(intLp% - 1, E_Inspected.NotInspected)
                End If
                ' <***
            End If
        End If
        
    Next intLp%
    
    If blnInit = True Then
        If DEFP_LOT_MAX% > intMax% Then
            For intLp% = 1 To DEFP_LOT_MAX%
                If intLp% <= intMax% Then
                    lblRecipeID(intLp% - 1).Top = lblRecipeID(intMax% - 1 + intLp% - 1).Top
                    lblRecipeID(intLp% - 1).Left = lblRecipeID(intMax% - 1 + intLp% - 1).Left
                    cmbRcpNum(intLp% - 1).Top = cmbRcpNum(intMax% - 1 + intLp% - 1).Top
                    cmbRcpNum(intLp% - 1).Left = cmbRcpNum(intMax% - 1 + intLp% - 1).Left
                    lblRecipeID(intLp% - 1).Visible = True
                    cmbRcpNum(intLp% - 1).Visible = True
                Else
                    lblRecipeID(intLp% - 1).Visible = False
                    cmbRcpNum(intLp% - 1).Visible = False
                End If
            Next intLp%
            lblRecipeTitle(2).Visible = False
            frmCas(0).Width = 9975
            MessagePanel.Width = 10215
            Me.Width = 10305
        End If
    End If

    ' Ins. 2017/04/27 by Y.Tomita ***>
    For intLp% = 1 To intMax%
        Call SetInspectedSlot(intLp% - 1, E_Inspected.NotInspected)
    Next intLp%
    ' <***

End Sub

Private Sub OKButton_Click(Index As Integer)
    Dim intMax        As Integer
    Dim intLp         As Integer
    Dim intUpper      As Integer
    Dim intLower      As Integer
    Dim intChkNoRcp   As Integer  'steven 20171026 check no recipe
    
    ' Ins. 2015/10/13 by Y.Tanabe **>
    intUpper% = 0
    intLower% = 0
    ' <***
    intChkNoRcp = 0 'steven 20171026 check no recipe
    intMax% = fncGetMaxWafer(m_intCasNo%)
    For intLp% = 1 To intMax%
        m_intRecipeNo%(intLp%) = cmbRcpNum(intLp% - 1).ListIndex%
        ' Ins. 2015/10/13 by Y.Tanabe ***>
        If cmdInspect(intLp% - 1).Tag = "Upper" Then
            intUpper% = intLp%
            
        ElseIf cmdInspect(intLp% - 1).Tag = "Lower" Then
            intLower% = intLp%
        End If
        ' <***
        ' steven 20171026 check no recipe
        If m_intRecipeNo%(intLp) = 0 Then intChkNoRcp = intChkNoRcp + 1
    Next intLp%
    
    ' <-- steven 20171026 check no recipe top
    If intChkNoRcp = intMax Then
        '¨S¿ï¨ìrecipe
        lblChkNoRcp.Visible = True
        Exit Sub
    Else
        lblChkNoRcp.Visible = False
    End If
    ' steven 20171026 down -->
    
    ' Ins. 2015/10/13 by Y.Tanabe ***>
    m_intInspectSlotNo(E_Inspected.Upper) = intUpper%
    m_intInspectSlotNo(E_Inspected.Lower) = intLower%
    ' <***
    
    ' Rep. 2015/10/06 by Y.Tanabe ***>
    'Call frmBarcodeRead.SetSlotRcpData(m_intRecipeNo(), m_intCasNo%)
    Call frmBarcodeRead.SetSlotRcpData(m_intRecipeNo(), m_intCasNo%, m_intInspectSlotNo())
    ' <***
    
    ' ƒGƒ‰[ƒƒbƒZ[ƒWƒNƒŠƒA
    Call frmBarcodeRead.subSetErrMsg("")
    
    Call ExitButton_Click
End Sub


' Ú¼Ëß”Ô†‚ğŒ³‚É,Ú¼Ëß‘I‘ğºİÎŞ‚ÌØ½Ä²İÃŞ¯¸½”Ô†‚ğæ“¾‚·‚é
Private Function zfunGetCmbNum(ByVal intRcpNum As Integer, _
                               ByRef intIndex As Integer) As Long
    
    Dim lngRet      As Long
    Dim lngMax      As Long
    Dim lngLp       As Long
    Dim strLog      As String
    Dim pOpal       As New OpalClass
    Dim pLine       As New StringListClass
    
    Call Err.Clear
    On Error GoTo ErrExit
    
    lngRet& = -1
    strLog$ = "zfunGetCmbNum"
    intIndex% = 0
    
    lngMax& = m_clsRcpList.Count&
    lngLp& = 0
    Do While lngLp& < lngMax&
        pLine.CommaText$ = m_clsRcpList.Strings$(lngLp&)
        If pLine.Strings$(0) = CStr(intRcpNum%) Then
            intIndex% = CInt(lngLp&)
            lngRet& = 0
        End If
        lngLp& = lngLp& + 1
    Loop
    
ExitFunc:
    If lngRet& <> 0 Then
        Call zsubLog(strLog$, "Ret:[" & lngRet& & "], RcpNo:[" & intRcpNum% & "]", True)
    End If
    On Error GoTo 0
    zfunGetCmbNum& = lngRet&
Exit Function
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
GoTo ExitFunc
End Function


' ---------------------------------------------------------------------------
' ŠÖ”–¼FzsubErrLog
' ‹@  ”\FÓ¼Ş­°Ùê—p´×°Û¸Ş×¯Êß°ŠÖ”
' ˆø  ”FString  : Û¸Ş•¶š—ñ(Ó¼Ş­°Ù–¼)
' @  @FBoolean : ´×°—pÌ×¸Ş
' ---------------------------------------------------------------------------
Private Sub zsubErrLog(ByVal strModName As String, _
                       ByVal lngErrNum As Long, _
                       ByVal strErrSrc As String, _
                       ByVal strErrDesc As String)

    Dim strLog  As String
    
    If strModName$ = "" Then Exit Sub          ' ‘ÎÛÃŞ°À–³‚µ
    
        strLog$ = strModName$ & ": Error Occured "
    
    Call GS_LogError("frmSlotRcpSelect." & strLog$, lngErrNum&, strErrSrc$, strErrDesc$)
    
End Sub

' ---------------------------------------------------------------------------
' ŠÖ”–¼FzsubLog
' ‹@  ”\FÓ¼Ş­°Ùê—pÛ¸Ş×¯Êß°ŠÖ”
' ˆø  ”FString  : Û¸Ş•¶š—ñ(Ó¼Ş­°Ù–¼)
' @  @FString  : Û¸Ş•¶š—ñ(Ú×)
' @  @FBoolean : ´×°—pÌ×¸Ş
' ---------------------------------------------------------------------------
Private Sub zsubLog(ByVal strModName As String, _
           Optional ByVal strDesc As String = "", _
           Optional ByVal blnErr As Boolean = False)
    
    Dim strLog  As String
    Dim strFail As String
    
    If strModName$ = "" Then Exit Sub         ' ‘ÎÛÃŞ°À–³‚µ
    
    If blnErr Then
            strFail$ = ": ProcessFail "
    Else
        strFail$ = ""
    End If
    
    strLog$ = strModName$ & strFail$ & strDesc$
    
    Call GS_LogEvt("frmSlotRcpSelect." & strLog$, blnErr)
    
End Sub

Private Function fncGetMaxWafer(ByVal intCasNo As Integer) As Integer
    
    Dim intMax      As Integer
    
    intMax% = g_typSystemParam.typWaferMax.intMaxWafer(intCasNo% - 1)
    If 13 < intMax% Then
        ' 13–‡‚ğ‰z‚¦‚é‚Æ–³ğŒ‚Å25–‡
        intMax% = DEFP_LOT_MAX%
    Else
        ' 13–‡ˆÈ‰º‚Í‘S‚Ä13–‡‚Æ‚İ‚È‚·
        intMax% = 13
    End If
    fncGetMaxWafer% = intMax%

End Function

' Ins. 2015/10/13 by Y.Tanabe ***>
Private Sub cmdInspect_Click(Index As Integer)

    Dim blnUpper        As Boolean
    Dim blnLower        As Boolean
    Dim Lp1             As Integer
    Dim intUpperIndex   As Integer
    Dim intLowerIndex   As Integer
    Dim intMax          As Integer
    Dim intSlotNo       As Integer
        
    ' Šî”Â‚ª‚È‚¢ƒXƒƒbƒg‚ÍŒŸ¸w’è‚µ‚È‚¢
    If Not cmbRcpNum(Index%).Enabled Then
        Exit Sub    ' Šî”Â‚È‚µ
    End If
    
    ' ƒŒƒVƒs‚ª‘I‘ğ‚³‚ê‚Ä‚¢‚È‚¢
    If cmbRcpNum(Index%).ListIndex = 0 Then
        Exit Sub
    End If
        
    intSlotNo% = Index% + 1
    intUpperIndex% = -1
    intLowerIndex% = -1
    blnUpper = False
    blnLower = False
    intMax% = CInt(cmdInspect.UBound)
    
    ' Rep. 2015/10/16 by Y.Tanabe ***>
    'For Lp1% = 0 To intMax%
    '    Select Case cmdInspect(Lp1%).Caption
    '    Case "Upper"
    '        intUpperIndex% = Lp1%
    '        blnUpper = True
    '
    '    Case "Lower"
    '        intLowerIndex% = Lp1%
    '        blnLower = True
    '    End Select
    'Next Lp1%
    '
    '' ŒŸ¸¶¾¯ÄUppers‚«‚ğw’è‚³‚ê‚Ä‚¢‚éê‡‚ÍLowers‚«‚ªw’è‚Å‚«‚é‚©”»’è‚·‚é
    'If Index% = intUpperIndex% Then
    '    If blnLower Then
    '        Call SetInspectedSlot(Index%, E_Inspected.NotInspected) ' ŒŸ¸w’è‰ğœ
    '
    '    Else
    '        Call SetInspectedSlot(Index%, E_Inspected.Lower)        ' ŒŸ¸Upperw’è
    '    End If
    '
    '' ŒŸ¸¶¾¯ÄLowers‚«‚ğw’è‚³‚ê‚Ä‚¢‚éê‡‚ÍŒŸ¸w’è‚ğ‰ğœ‚·‚é
    'ElseIf Index% = intLowerIndex% Then
    '    Call SetInspectedSlot(Index%, E_Inspected.NotInspected)     ' ŒŸ¸w’è‰ğœ
    '
    'Else
    '    ' ŒŸ¸¶¾¯ÄUppers‚«‚ğw’è‚·‚é
    '    If (Not blnUpper) Then
    '        Call SetInspectedSlot(Index%, E_Inspected.Upper)        ' ŒŸ¸Upperw’è
    '
    '    ' ŒŸ¸¶¾¯ÄLowers‚«‚ğw’è‚·‚é
    '    ElseIf (Not blnLower) Then
    '        Call SetInspectedSlot(Index%, E_Inspected.Lower)        ' ŒŸ¸Lowerw’è
    '    End If
    'End If
    
    For Lp1% = 0 To intMax%
        Select Case cmdInspect(Lp1%).Tag
        Case "Upper"
            intUpperIndex% = Lp1%
            blnUpper = True
                    
        Case "Lower"
            intLowerIndex% = Lp1%
            blnLower = True
        End Select
    Next Lp1%
    
    If blnUpper And blnLower Then
        If Index% = intUpperIndex% Then
            ' ŒŸ¸‚P‚Â–Ú‚ğ‰ğœ
            Call SetInspectedSlot(intUpperIndex%, E_Inspected.NotInspected)
            ' ŒŸ¸‚Q‚Â–Ú‚©‚ç‚P‚Â–Ú‚É•ÏX
            Call SetInspectedSlot(intLowerIndex%, E_Inspected.Upper)
        
        ElseIf Index% = intLowerIndex% Then
            ' ŒŸ¸w’è‰ğœ
            Call SetInspectedSlot(intLowerIndex%, E_Inspected.NotInspected)
        End If
    
    ElseIf (Not blnUpper) And (Not blnLower) Then
        ' ŒŸ¸‚P‚Â–Ú‚Éw’è
        Call SetInspectedSlot(Index%, E_Inspected.Upper)
    
    Else
        If blnUpper Then
            If Index% = intUpperIndex% Then
                ' ŒŸ¸w’è‰ğœ
                Call SetInspectedSlot(intUpperIndex%, E_Inspected.NotInspected)
            Else
                If Index% < intUpperIndex% Then
                    ' ‚P‚Â–Ú‚Éw’è
                    Call SetInspectedSlot(Index%, E_Inspected.Upper)
                    ' ‚P‚Â–Ú‚©‚ç‚Q‚Â–Ú‚É•ÏX
                    Call SetInspectedSlot(intUpperIndex%, E_Inspected.Lower)
                Else
                    ' ŒŸ¸‚Q‚Â–Ú‚Éw’è
                    Call SetInspectedSlot(Index%, E_Inspected.Lower)
                End If
            End If
        End If
    
    End If
    ' <***
    
End Sub

Private Sub SetInspectedSlot(ByVal Index As Integer, ByVal eInspected As E_Inspected)

    Select Case eInspected
    Case E_Inspected.NotInspected
        cmdInspect(Index%).Caption = "----"
        cmdInspect(Index%).Tag = ""
        cmdInspect(Index%).BackColor = &H8000000F
        lblRecipeID(Index%).BackColor = &H8000000F
    
    Case E_Inspected.Upper
        ' Rep. 2015/10/16 by Y.Tanabe ***>
        'cmdInspect(Index%).Caption = "Upper"
        cmdInspect(Index%).BackColor = &H80FF80
        lblRecipeID(Index%).BackColor = &H80FF80
        cmdInspect(Index%).Caption = "Inspect"
        cmdInspect(Index%).Tag = "Upper"
'        cmdInspect(Index%).BackColor = &HFFFF80
'        lblRecipeID(Index%).BackColor = &HFFFF80
        ' <***
    
    Case E_Inspected.Lower
        ' Rep. 2015/10/16 by Y.Tanabe ***>
        'cmdInspect(Index%).Caption = "Lower"
        cmdInspect(Index%).Caption = "Inspect"
        ' <***
        cmdInspect(Index%).Tag = "Lower"
        cmdInspect(Index%).BackColor = &HFFFF80
        lblRecipeID(Index%).BackColor = &HFFFF80
    End Select

End Sub
' <***
Private Sub timMain_Timer()

End Sub
