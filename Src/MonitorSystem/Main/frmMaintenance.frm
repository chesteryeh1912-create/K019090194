VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Begin VB.Form frmMaintenance 
   BorderStyle     =   3  '¬˘Ωu©T©wπÔ∏‹§Ë∂Ù
   Caption         =   "Position Status Maintenance"
   ClientHeight    =   9435
   ClientLeft      =   1650
   ClientTop       =   435
   ClientWidth     =   13530
   ControlBox      =   0   'False
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9435
   ScaleWidth      =   13530
   ShowInTaskbar   =   0   'False
   Tag             =   "MaintenanceForm"
   Begin VB.Timer timDataMove 
      Left            =   8070
      Top             =   8745
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   8115
      Left            =   30
      TabIndex        =   2
      Top             =   30
      Width           =   13440
      _ExtentX        =   23707
      _ExtentY        =   14314
      _Version        =   393216
      Tabs            =   2
      TabsPerRow      =   2
      TabHeight       =   882
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS PGothic"
         Size            =   15.75
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   "Status change"
      TabPicture(0)   =   "frmMaintenance.frx":0000
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Command_SAVE"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "sspBase"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).ControlCount=   2
      TabCaption(1)   =   "Position data movement"
      TabPicture(1)   =   "frmMaintenance.frx":001C
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Command_MOVE"
      Tab(1).Control(1)=   "fraDestination"
      Tab(1).Control(2)=   "fraMovement"
      Tab(1).Control(3)=   "Command_DESELECT"
      Tab(1).ControlCount=   4
      Begin Threed.SSCommand Command_MOVE 
         Height          =   915
         Left            =   -68910
         TabIndex        =   40
         Top             =   3330
         Width           =   1335
         _Version        =   65536
         _ExtentX        =   2355
         _ExtentY        =   1614
         _StockProps     =   78
         Caption         =   "MOVE"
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
      End
      Begin VB.Frame fraDestination 
         Caption         =   "Destination"
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   18
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   7380
         Left            =   -67335
         TabIndex        =   39
         Top             =   540
         Width           =   5600
         Begin VB.OptionButton optDestination 
            Height          =   615
            Index           =   17
            Left            =   2865
            Style           =   1  'πœ§˘•~∆[
            TabIndex        =   78
            Top             =   6580
            Width           =   2500
         End
         Begin VB.OptionButton optDestination 
            Height          =   615
            Index           =   16
            Left            =   2865
            Style           =   1  'πœ§˘•~∆[
            TabIndex        =   74
            Top             =   5825
            Width           =   2500
         End
         Begin VB.OptionButton optDestination 
            Height          =   615
            Index           =   15
            Left            =   2865
            Style           =   1  'πœ§˘•~∆[
            TabIndex        =   73
            Top             =   5070
            Width           =   2500
         End
         Begin VB.OptionButton optDestination 
            Height          =   615
            Index           =   14
            Left            =   2865
            Style           =   1  'πœ§˘•~∆[
            TabIndex        =   72
            Top             =   4315
            Width           =   2500
         End
         Begin VB.OptionButton optDestination 
            Height          =   615
            Index           =   13
            Left            =   2865
            Style           =   1  'πœ§˘•~∆[
            TabIndex        =   71
            Top             =   3560
            Width           =   2500
         End
         Begin VB.OptionButton optDestination 
            Height          =   615
            Index           =   12
            Left            =   2865
            Style           =   1  'πœ§˘•~∆[
            TabIndex        =   70
            Top             =   2805
            Width           =   2500
         End
         Begin VB.OptionButton optDestination 
            Height          =   615
            Index           =   11
            Left            =   2865
            Style           =   1  'πœ§˘•~∆[
            TabIndex        =   69
            Top             =   2050
            Width           =   2500
         End
         Begin VB.OptionButton optDestination 
            Height          =   615
            Index           =   10
            Left            =   2865
            Style           =   1  'πœ§˘•~∆[
            TabIndex        =   68
            Top             =   1295
            Width           =   2500
         End
         Begin VB.OptionButton optDestination 
            Height          =   615
            Index           =   9
            Left            =   2865
            Style           =   1  'πœ§˘•~∆[
            TabIndex        =   67
            Top             =   540
            Width           =   2500
         End
         Begin VB.OptionButton optDestination 
            Height          =   615
            Index           =   8
            Left            =   180
            Style           =   1  'πœ§˘•~∆[
            TabIndex        =   66
            Top             =   6580
            Width           =   2500
         End
         Begin VB.OptionButton optDestination 
            Height          =   615
            Index           =   7
            Left            =   180
            Style           =   1  'πœ§˘•~∆[
            TabIndex        =   65
            Top             =   5825
            Width           =   2500
         End
         Begin VB.OptionButton optDestination 
            Height          =   615
            Index           =   6
            Left            =   180
            Style           =   1  'πœ§˘•~∆[
            TabIndex        =   64
            Top             =   5070
            Width           =   2500
         End
         Begin VB.OptionButton optDestination 
            Height          =   615
            Index           =   5
            Left            =   180
            Style           =   1  'πœ§˘•~∆[
            TabIndex        =   63
            Top             =   4315
            Width           =   2500
         End
         Begin VB.OptionButton optDestination 
            Height          =   615
            Index           =   4
            Left            =   180
            Style           =   1  'πœ§˘•~∆[
            TabIndex        =   62
            Top             =   3560
            Width           =   2500
         End
         Begin VB.OptionButton optDestination 
            Height          =   615
            Index           =   3
            Left            =   180
            Style           =   1  'πœ§˘•~∆[
            TabIndex        =   61
            Top             =   2805
            Width           =   2500
         End
         Begin VB.OptionButton optDestination 
            Height          =   615
            Index           =   2
            Left            =   180
            Style           =   1  'πœ§˘•~∆[
            TabIndex        =   60
            Top             =   2050
            Width           =   2500
         End
         Begin VB.OptionButton optDestination 
            Height          =   615
            Index           =   1
            Left            =   180
            Style           =   1  'πœ§˘•~∆[
            TabIndex        =   59
            Top             =   1295
            Width           =   2500
         End
         Begin VB.OptionButton optDestination 
            Height          =   615
            Index           =   0
            Left            =   180
            Style           =   1  'πœ§˘•~∆[
            TabIndex        =   42
            Top             =   540
            Width           =   2500
         End
      End
      Begin VB.Frame fraMovement 
         Caption         =   "Source"
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   18
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   7380
         Left            =   -74775
         TabIndex        =   38
         Top             =   540
         Width           =   5600
         Begin VB.OptionButton optSource 
            Height          =   615
            Index           =   17
            Left            =   2880
            Style           =   1  'πœ§˘•~∆[
            TabIndex        =   77
            Top             =   6580
            Width           =   2500
         End
         Begin VB.OptionButton optSource 
            Height          =   615
            Index           =   16
            Left            =   2880
            Style           =   1  'πœ§˘•~∆[
            TabIndex        =   58
            Top             =   5825
            Width           =   2500
         End
         Begin VB.OptionButton optSource 
            Height          =   615
            Index           =   15
            Left            =   2880
            Style           =   1  'πœ§˘•~∆[
            TabIndex        =   57
            Top             =   5070
            Width           =   2500
         End
         Begin VB.OptionButton optSource 
            Height          =   615
            Index           =   14
            Left            =   2880
            Style           =   1  'πœ§˘•~∆[
            TabIndex        =   56
            Top             =   4315
            Width           =   2500
         End
         Begin VB.OptionButton optSource 
            Height          =   615
            Index           =   13
            Left            =   2880
            Style           =   1  'πœ§˘•~∆[
            TabIndex        =   55
            Top             =   3560
            Width           =   2500
         End
         Begin VB.OptionButton optSource 
            Height          =   615
            Index           =   12
            Left            =   2880
            Style           =   1  'πœ§˘•~∆[
            TabIndex        =   54
            Top             =   2805
            Width           =   2500
         End
         Begin VB.OptionButton optSource 
            Height          =   615
            Index           =   11
            Left            =   2880
            Style           =   1  'πœ§˘•~∆[
            TabIndex        =   53
            Top             =   2050
            Width           =   2500
         End
         Begin VB.OptionButton optSource 
            Height          =   615
            Index           =   10
            Left            =   2880
            Style           =   1  'πœ§˘•~∆[
            TabIndex        =   52
            Top             =   1295
            Width           =   2500
         End
         Begin VB.OptionButton optSource 
            Height          =   615
            Index           =   9
            Left            =   2865
            Style           =   1  'πœ§˘•~∆[
            TabIndex        =   51
            Top             =   540
            Width           =   2500
         End
         Begin VB.OptionButton optSource 
            Height          =   615
            Index           =   8
            Left            =   180
            Style           =   1  'πœ§˘•~∆[
            TabIndex        =   50
            Top             =   6580
            Width           =   2500
         End
         Begin VB.OptionButton optSource 
            Height          =   615
            Index           =   7
            Left            =   180
            Style           =   1  'πœ§˘•~∆[
            TabIndex        =   49
            Top             =   5825
            Width           =   2500
         End
         Begin VB.OptionButton optSource 
            Height          =   615
            Index           =   6
            Left            =   180
            Style           =   1  'πœ§˘•~∆[
            TabIndex        =   48
            Top             =   5070
            Width           =   2500
         End
         Begin VB.OptionButton optSource 
            Height          =   615
            Index           =   5
            Left            =   180
            Style           =   1  'πœ§˘•~∆[
            TabIndex        =   47
            Top             =   4315
            Width           =   2500
         End
         Begin VB.OptionButton optSource 
            Height          =   615
            Index           =   4
            Left            =   180
            Style           =   1  'πœ§˘•~∆[
            TabIndex        =   46
            Top             =   3560
            Width           =   2500
         End
         Begin VB.OptionButton optSource 
            Height          =   615
            Index           =   3
            Left            =   180
            Style           =   1  'πœ§˘•~∆[
            TabIndex        =   45
            Top             =   2805
            Width           =   2500
         End
         Begin VB.OptionButton optSource 
            Height          =   615
            Index           =   2
            Left            =   180
            Style           =   1  'πœ§˘•~∆[
            TabIndex        =   44
            Top             =   2050
            Width           =   2500
         End
         Begin VB.OptionButton optSource 
            Height          =   615
            Index           =   1
            Left            =   180
            Style           =   1  'πœ§˘•~∆[
            TabIndex        =   43
            Top             =   1295
            Width           =   2500
         End
         Begin VB.OptionButton optSource 
            Height          =   615
            Index           =   0
            Left            =   180
            Style           =   1  'πœ§˘•~∆[
            TabIndex        =   41
            Top             =   540
            Width           =   2500
         End
      End
      Begin Threed.SSPanel sspBase 
         Height          =   6015
         Left            =   15
         TabIndex        =   3
         Top             =   690
         Width           =   13350
         _Version        =   65536
         _ExtentX        =   23548
         _ExtentY        =   10610
         _StockProps     =   15
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Begin Threed.SSPanel sspStageSelect 
            Height          =   5745
            Left            =   120
            TabIndex        =   4
            Top             =   120
            Width           =   6450
            _Version        =   65536
            _ExtentX        =   11377
            _ExtentY        =   10134
            _StockProps     =   15
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            BevelOuter      =   1
            Begin VB.Frame famStageSelect 
               Caption         =   "Stage Select"
               Height          =   5475
               Left            =   120
               TabIndex        =   5
               Top             =   120
               Width           =   6135
               Begin VB.OptionButton optStage 
                  Height          =   615
                  Index           =   17
                  Left            =   3135
                  Style           =   1  'πœ§˘•~∆[
                  TabIndex        =   76
                  Top             =   4680
                  Visible         =   0   'False
                  Width           =   2775
               End
               Begin VB.OptionButton optStage 
                  Height          =   615
                  Index           =   0
                  Left            =   195
                  Style           =   1  'πœ§˘•~∆[
                  TabIndex        =   22
                  Top             =   360
                  Visible         =   0   'False
                  Width           =   2775
               End
               Begin VB.OptionButton optStage 
                  Height          =   615
                  Index           =   1
                  Left            =   195
                  Style           =   1  'πœ§˘•~∆[
                  TabIndex        =   21
                  Top             =   1080
                  Visible         =   0   'False
                  Width           =   2775
               End
               Begin VB.OptionButton optStage 
                  Height          =   615
                  Index           =   2
                  Left            =   195
                  Style           =   1  'πœ§˘•~∆[
                  TabIndex        =   20
                  Top             =   1800
                  Visible         =   0   'False
                  Width           =   2775
               End
               Begin VB.OptionButton optStage 
                  Height          =   615
                  Index           =   3
                  Left            =   195
                  Style           =   1  'πœ§˘•~∆[
                  TabIndex        =   19
                  Top             =   2520
                  Visible         =   0   'False
                  Width           =   2775
               End
               Begin VB.OptionButton optStage 
                  Height          =   615
                  Index           =   4
                  Left            =   195
                  Style           =   1  'πœ§˘•~∆[
                  TabIndex        =   18
                  Top             =   3230
                  Visible         =   0   'False
                  Width           =   2775
               End
               Begin VB.OptionButton optStage 
                  Height          =   615
                  Index           =   5
                  Left            =   195
                  Style           =   1  'πœ§˘•~∆[
                  TabIndex        =   17
                  Top             =   3950
                  Visible         =   0   'False
                  Width           =   2775
               End
               Begin VB.OptionButton optStage 
                  Height          =   615
                  Index           =   6
                  Left            =   195
                  Style           =   1  'πœ§˘•~∆[
                  TabIndex        =   16
                  Top             =   4670
                  Visible         =   0   'False
                  Width           =   2775
               End
               Begin VB.OptionButton optStage 
                  Height          =   615
                  Index           =   7
                  Left            =   3135
                  Style           =   1  'πœ§˘•~∆[
                  TabIndex        =   15
                  Top             =   345
                  Visible         =   0   'False
                  Width           =   2775
               End
               Begin VB.OptionButton optStage 
                  Height          =   615
                  Index           =   8
                  Left            =   3135
                  Style           =   1  'πœ§˘•~∆[
                  TabIndex        =   14
                  Top             =   1050
                  Visible         =   0   'False
                  Width           =   2775
               End
               Begin VB.OptionButton optStage 
                  Height          =   615
                  Index           =   9
                  Left            =   3135
                  Style           =   1  'πœ§˘•~∆[
                  TabIndex        =   13
                  Top             =   1800
                  Visible         =   0   'False
                  Width           =   2775
               End
               Begin VB.OptionButton optStage 
                  Height          =   615
                  Index           =   10
                  Left            =   3135
                  Style           =   1  'πœ§˘•~∆[
                  TabIndex        =   12
                  Top             =   2520
                  Visible         =   0   'False
                  Width           =   2775
               End
               Begin VB.OptionButton optStage 
                  Height          =   615
                  Index           =   11
                  Left            =   3135
                  Style           =   1  'πœ§˘•~∆[
                  TabIndex        =   11
                  Top             =   3240
                  Visible         =   0   'False
                  Width           =   2775
               End
               Begin VB.OptionButton optStage 
                  Height          =   615
                  Index           =   12
                  Left            =   3135
                  Style           =   1  'πœ§˘•~∆[
                  TabIndex        =   10
                  Top             =   3960
                  Visible         =   0   'False
                  Width           =   2775
               End
               Begin VB.OptionButton optStage 
                  Height          =   615
                  Index           =   13
                  Left            =   3300
                  Style           =   1  'πœ§˘•~∆[
                  TabIndex        =   9
                  Top             =   6990
                  Visible         =   0   'False
                  Width           =   2775
               End
               Begin VB.OptionButton optStage 
                  Height          =   615
                  Index           =   14
                  Left            =   3300
                  Style           =   1  'πœ§˘•~∆[
                  TabIndex        =   8
                  Top             =   7710
                  Visible         =   0   'False
                  Width           =   2775
               End
               Begin VB.OptionButton optStage 
                  Height          =   615
                  Index           =   15
                  Left            =   3300
                  Style           =   1  'πœ§˘•~∆[
                  TabIndex        =   7
                  Top             =   8430
                  Visible         =   0   'False
                  Width           =   2775
               End
               Begin VB.OptionButton optStage 
                  Height          =   615
                  Index           =   16
                  Left            =   3315
                  Style           =   1  'πœ§˘•~∆[
                  TabIndex        =   6
                  Top             =   9150
                  Visible         =   0   'False
                  Width           =   2775
               End
            End
         End
         Begin Threed.SSPanel sspStageData 
            Height          =   5505
            Left            =   6720
            TabIndex        =   23
            Top             =   120
            Width           =   6510
            _Version        =   65536
            _ExtentX        =   11483
            _ExtentY        =   9710
            _StockProps     =   15
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            BevelOuter      =   1
            Begin VB.Frame famConfiguration 
               Caption         =   "Configuration"
               Height          =   3315
               Left            =   150
               TabIndex        =   26
               Top             =   120
               Width           =   6240
               Begin Threed.SSPanel sspnlWaferID 
                  Height          =   375
                  Left            =   1800
                  TabIndex        =   27
                  Top             =   870
                  Width           =   4000
                  _Version        =   65536
                  _ExtentX        =   7056
                  _ExtentY        =   661
                  _StockProps     =   15
                  Caption         =   "WaferID"
                  BackColor       =   14215660
                  BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "MS PGothic"
                     Size            =   11.25
                     Charset         =   128
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  BevelOuter      =   1
               End
               Begin Threed.SSPanel sspnlRecipeID 
                  Height          =   375
                  Left            =   1800
                  TabIndex        =   28
                  Top             =   1965
                  Width           =   4000
                  _Version        =   65536
                  _ExtentX        =   7056
                  _ExtentY        =   661
                  _StockProps     =   15
                  Caption         =   "RecipeID"
                  BackColor       =   14215660
                  BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "MS PGothic"
                     Size            =   11.25
                     Charset         =   128
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  BevelOuter      =   1
               End
               Begin Threed.SSPanel sspnlStatus 
                  Height          =   375
                  Left            =   1800
                  TabIndex        =   29
                  Top             =   2520
                  Width           =   4000
                  _Version        =   65536
                  _ExtentX        =   7056
                  _ExtentY        =   661
                  _StockProps     =   15
                  Caption         =   "Status"
                  BackColor       =   14215660
                  BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "MS PGothic"
                     Size            =   11.25
                     Charset         =   128
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  BevelOuter      =   1
               End
               Begin Threed.SSPanel sspnlFrameID 
                  Height          =   375
                  Left            =   1800
                  TabIndex        =   30
                  Top             =   330
                  Width           =   4000
                  _Version        =   65536
                  _ExtentX        =   7064
                  _ExtentY        =   661
                  _StockProps     =   15
                  Caption         =   "FrameID"
                  BackColor       =   14215660
                  BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "MS PGothic"
                     Size            =   11.25
                     Charset         =   128
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  BevelOuter      =   1
               End
               Begin Threed.SSPanel sspnlGlassID 
                  Height          =   375
                  Left            =   1800
                  TabIndex        =   31
                  Top             =   1425
                  Width           =   4000
                  _Version        =   65536
                  _ExtentX        =   7056
                  _ExtentY        =   661
                  _StockProps     =   15
                  Caption         =   "GlassID"
                  BackColor       =   14215660
                  BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "MS PGothic"
                     Size            =   11.25
                     Charset         =   128
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  BevelOuter      =   1
               End
               Begin VB.Label lblStatus 
                  Alignment       =   1  'æa•kπÔªÙ
                  Caption         =   "Stage Status :"
                  BeginProperty Font 
                     Name            =   "MS PGothic"
                     Size            =   11.25
                     Charset         =   128
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   255
                  Left            =   120
                  TabIndex        =   36
                  Top             =   2580
                  Width           =   1455
               End
               Begin VB.Label lblWaferID 
                  Alignment       =   1  'æa•kπÔªÙ
                  Caption         =   "Wafer ID :"
                  BeginProperty Font 
                     Name            =   "MS PGothic"
                     Size            =   11.25
                     Charset         =   128
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   255
                  Left            =   120
                  TabIndex        =   35
                  Top             =   915
                  Width           =   1455
               End
               Begin VB.Label lblRecipeID 
                  Alignment       =   1  'æa•kπÔªÙ
                  Caption         =   "Recipe ID :"
                  BeginProperty Font 
                     Name            =   "MS PGothic"
                     Size            =   11.25
                     Charset         =   128
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   255
                  Left            =   120
                  TabIndex        =   34
                  Top             =   2025
                  Width           =   1455
               End
               Begin VB.Label lblFrameID 
                  Alignment       =   1  'æa•kπÔªÙ
                  Caption         =   "Frame ID :"
                  BeginProperty Font 
                     Name            =   "MS PGothic"
                     Size            =   11.25
                     Charset         =   128
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   255
                  Left            =   120
                  TabIndex        =   33
                  Top             =   390
                  Width           =   1455
               End
               Begin VB.Label lblGlassID 
                  Alignment       =   1  'æa•kπÔªÙ
                  Caption         =   "Glass ID :"
                  BeginProperty Font 
                     Name            =   "MS PGothic"
                     Size            =   11.25
                     Charset         =   128
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   255
                  Left            =   105
                  TabIndex        =   32
                  Top             =   1485
                  Width           =   1455
               End
            End
            Begin VB.Frame famStatusChange 
               Caption         =   "Stage Status Change"
               Height          =   1455
               Left            =   150
               TabIndex        =   24
               Top             =   3720
               Width           =   6225
               Begin VB.ComboBox cmbStatusChange 
                  BeginProperty Font 
                     Name            =   "MS PGothic"
                     Size            =   15.75
                     Charset         =   128
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   435
                  Left            =   120
                  Style           =   2  '≥ÊØ¬§U©‘¶°
                  TabIndex        =   25
                  Top             =   600
                  Width           =   5985
               End
            End
         End
      End
      Begin Threed.SSCommand Command_SAVE 
         Height          =   915
         Left            =   1200
         TabIndex        =   37
         Tag             =   "MaintenanceForm"
         Top             =   6960
         Width           =   1335
         _Version        =   65536
         _ExtentX        =   2355
         _ExtentY        =   1614
         _StockProps     =   78
         Caption         =   "SAVE"
         ForeColor       =   -2147483640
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
         AutoSize        =   1
      End
      Begin Threed.SSCommand Command_DESELECT 
         Height          =   915
         Left            =   -68910
         TabIndex        =   75
         Top             =   4575
         Width           =   1335
         _Version        =   65536
         _ExtentX        =   2355
         _ExtentY        =   1614
         _StockProps     =   78
         Caption         =   "DESELECT"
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
      End
   End
   Begin VB.Timer timSysMain 
      Left            =   8820
      Top             =   8730
   End
   Begin VB.Timer timSysExit 
      Enabled         =   0   'False
      Left            =   9240
      Top             =   8745
   End
   Begin Threed.SSCommand Command_EXIT 
      Height          =   915
      Left            =   390
      TabIndex        =   0
      Top             =   8385
      Width           =   1335
      _Version        =   65536
      _ExtentX        =   2355
      _ExtentY        =   1614
      _StockProps     =   78
      Caption         =   "EXIT"
      ForeColor       =   -2147483640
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
      AutoSize        =   1
   End
   Begin VB.Label Label1 
      Caption         =   "Label1"
      Height          =   135
      Left            =   7200
      TabIndex        =   1
      Top             =   5520
      Width           =   15
   End
End
Attribute VB_Name = "frmMaintenance"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'============================================================================
'
'       É|ÉWÉVÉáÉì ÉXÉeÅ[É^ÉXÉfÅ[É^ ÉÅÉìÉeÉiÉìÉX
'
'           [ frmMaintenance ]
'
'
'
'----------------------------------------------------------------------------
'
'                           First-Revision  2009/01/23
'
'============================================================================
Option Explicit

'============================================================================
' íËêîíËã`
'============================================================================
Private Const DEF_FONT_BOLD             As Boolean = True
Private Const DEF_FONT_NAME             As String = "Courier New"    ''''' "ÇlÇr ÉSÉVÉbÉN"
Private Const DEF_FONT_SIZE             As Integer = 12

Private Const FORM_CAPTION_E            As String = "Position Status Maintenance"
Private Const FORM_CAPTION_J            As String = "Position Status Maintenance"    ''  "É|ÉWÉVÉáÉì ÉXÉeÅ[É^ÉX ÉÅÉìÉeÉiÉìÉX"

Private Const CMD_EXIT_E                As String = "Exit Sub"
Private Const CMD_EXIT_J                As String = "Exit Sub"

Private Const CMD_SAVE_E                As String = "Save"
Private Const CMD_SAVE_J                As String = "Save"

' Ins. 2015/12/08 by Y.Tanabe ***>
Private Const CMD_MOVE_E                As String = "Move"
Private Const CMD_MOVE_J                As String = "Move"    ''' "à⁄ìÆ"

Private Const CMD_DESELECT_E                As String = "Deselect"
Private Const CMD_DESELECT_J                As String = "Deselect"    ''' "ëIëâèú"
' <***

Private Const FAM_STSELECT_E            As String = "Stage Select"
Private Const FAM_STSELECT_J            As String = "Stage Select"   '''  "ÉXÉeÅ[ÉWëIë"

Private Const FAM_CONFIG_E              As String = "Configuration"
Private Const FAM_CONFIG_J              As String = "Configuration"    ''''   "ÉRÉìÉtÉBÉMÉÖÉåÅ[ÉVÉáÉì"

Private Const FAM_STCHANGE_E            As String = "Stage Status Change"
Private Const FAM_STCHANGE_J            As String = "Stage Status Change"    '''  "ÉXÉeÅ[ÉWÉXÉeÅ[É^ÉXïœçX"

'============================================================================
' óÒãìå^íËã`
'============================================================================
Private Enum eFunctionType
    eFncNone = 0&
    eFncChange
    eFncSave
    ' Ins. 2015/12/08 by Y.Tanabe ***>
    eFncMove
    ' <***
    eFncExit
End Enum

'============================================================================
' ïœêîíËã`
'============================================================================
Private m_blnIsChange                   As Boolean  ' ïœçXÇ†ÇËãLâØ
Private m_blnIsExit                     As Boolean  ' èIóπämîFçœÇ›ÉtÉâÉO
Private m_intSelectStage                As Integer  ' åªç›ëIëíÜÇÃÉXÉeÅ[ÉW
Private m_strSelectStage                As String   ' åªç›ëIëíÜÇÃÉXÉeÅ[ÉWñºèÃ
Private m_intChoiceStage                As Integer  ' êÿÇËë÷Ç¶ëIëÉXÉeÅ[ÉW
Private m_strChoiceStage                As String   ' êÿÇËë÷Ç¶ëIëÉXÉeÅ[ÉWñºèÃ
Private m_intStatusNo                   As Integer  ' åªç›ëIëÇµÇƒÇ¢ÇÈÉXÉeÅ[É^ÉXî‘çÜÅiÉRÉìÉ{É{ÉbÉNÉXÇÃÉCÉìÉfÉbÉNÉXÅj
Private m_intStatus                     As Integer  ' ÉXÉeÅ[É^ÉXî‘çÜ
Private m_lngFunctionTypeNo             As Long     ' é¿çsó\íËÇÃã@î\î‘çÜ(eFunctionType)

Private WithEvents frmMsgD              As frmMsgDialog
Attribute frmMsgD.VB_VarHelpID = -1
Private frmMsgB                         As frmMsgBox
'----------------------------------------------------------------------------

' ÉXÉeÅ[É^ÉXïœçX
Private Sub cmbStatusChange_Click()
    Dim strData()   As String
    
    If cmbStatusChange.ListIndex% <> m_intStatusNo% Then
        m_intStatusNo% = cmbStatusChange.ListIndex%
        strData() = Split(cmbStatusChange.List(m_intStatusNo%), ":")
        m_intStatus% = CInt("0" & Trim$(strData(0)))
        m_blnIsChange = True
        ' ÉCÉlÅ[ÉuÉãÉ`ÉFÉìÉW
        Call subEnableChange(m_blnIsChange)
    End If
End Sub
'----------------------------------------------------------------------------

' É{É^ÉìÇÃÉCÉlÅ[ÉuÉãÉ`ÉFÉìÉW
Private Sub subEnableChange(ByVal blnEnable As Boolean)
    Command_SAVE.Enabled = blnEnable
End Sub
'----------------------------------------------------------------------------

' Ins. 2015/12/08 by Y.Tanabe ***>
Private Sub Command_DESELECT_Click()

    Dim Lp1                 As Long
    Dim lngStageMax         As Long
    
    lngStageMax& = CLng(g_typSystemParam.typWaferMax.intStageMax%)
    
    For Lp1& = 0 To lngStageMax& - 1
        Me.optSource(Lp1&).Value = False
        Me.optDestination(Lp1&).Value = False
    Next Lp1&
    
    Call subPosMoveDisplay
    
End Sub

Private Sub Command_MOVE_Click()

    Dim strCaption              As String
    Dim strMsg                  As String

    ' “›√≈›Ω”∞ƒﬁ?/éËìÆ”∞ƒﬁ?
    If (g_intEQMode = 1) Or (g_intEQMode = 2) Then
    Else

        strCaption$ = "Impossible of a move"
        strMsg$ = "In the present mode, it isn't possible to change."

        Call frmMsgB.ShowMessageBox(strCaption$, strMsg$, , Me)
        Exit Sub
    End If

    If (g_blnDataLink = False) Or (fncGetDataEntOK() = False) Then
        strCaption$ = "Impossible of a save"
        strMsg$ = "It isn't possible to write at present."
        Call frmMsgB.ShowMessageBox(strCaption$, strMsg$, , Me)
        Exit Sub
    End If

    m_lngFunctionTypeNo& = eFncMove

    strCaption$ = "Confirmation of the move"
    strMsg$ = "Move the position data?"

    Me.Enabled = False
    Call frmMsgD.ShowMessageDialog(strCaption$, strMsg$, eDialogRet.eRetCancel, eButtonType.eBtnOKCancel, Me)
End Sub
' <***

' ÉXÉeÅ[É^ÉXïœçXï€ë∂
Private Sub Command_SAVE_Click()
    Dim strCaption              As String
    Dim strMsg                  As String

    ' “›√≈›Ω”∞ƒﬁíÜ/éËìÆ”∞ƒﬁíÜ
    If (g_intEQMode = 1) Or (g_intEQMode = 2) Then
    Else
            strCaption$ = "Impossible of a save"
            strMsg$ = "In the present mode, it isn't possible to change."
        Call frmMsgB.ShowMessageBox(strCaption$, strMsg$, , Me)
        Exit Sub
    End If

    If (g_blnDataLink = False) Or (fncGetDataEntOK() = False) Then
            strCaption$ = "Impossible of a save"
            strMsg$ = "It isn't possible to write at present."
        Call frmMsgB.ShowMessageBox(strCaption$, strMsg$, , Me)
        Exit Sub
    End If

    m_lngFunctionTypeNo& = eFncSave

        strCaption$ = "Confirmation of the save"
        strMsg$ = "Do you save data?"

    Me.Enabled = False
    Call frmMsgD.ShowMessageDialog(strCaption$, strMsg$, eDialogRet.eRetCancel, eButtonType.eBtnOKCancel, Me)
    
End Sub
'----------------------------------------------------------------------------

' ï€ë∂ëOÉ`ÉFÉbÉN
Private Sub subBeforeSaveCheck()
    Dim intStatus               As Integer
    Dim intLp                   As Integer
    Dim intAns                  As Integer
    Dim intBatNum               As Integer
    Dim intCasNum               As Integer
    Dim intSltNum               As Integer
    Dim intCount                As Integer
    Dim intPortMax              As Integer
    Dim intPortNum              As Integer
    Dim intGropuNum             As Integer
    Dim intPortKind             As Integer
    Dim lngPlcAddr              As Long
    Dim lngAns                  As Long
    Dim lngStatus               As Long
    Dim strCaption              As String
    Dim strMsg                  As String
    Dim strLog                  As String
    Dim strEndData              As String
    Dim strData                 As String
    Dim strPRJobID              As String
    Dim intExistStatus          As Integer
    Dim eStageKind              As E_StageKind
    Dim pData                   As BatDataType
    Dim intSetFlag              As Integer
    '
    strLog$ = "subBeforeSaveCheck"

    intStatus% = GetStageProcStatus(CLng(m_intSelectStage%))

    ' åªç›ÇÃÉXÉeÅ[É^ÉXÇÃÉ`ÉFÉbÉN
    If intStatus% = 0 Then
        ' ÉXÉeÅ[É^ÉXÇ™?Å[ÉNñ≥ÇµÇ»ÇÁÉXÉeÅ[É^ÉXïœçXÇ≈Ç´Ç»Ç¢ÅB
        strCaption$ = "Impossible of a save"
        strMsg$ = "Cannot change status, because there is not work."
        Call frmMsgB.ShowMessageBox(strCaption$, strMsg$, , Me)

        m_intStatusNo% = GetStageStatusIndex(m_intSelectStage%, CLng(intStatus%))
        cmbStatusChange.ListIndex% = m_intStatusNo%

        m_blnIsChange = False
        Call subEnableChange(m_blnIsChange)
    Else
        ' ï€ë∂é¿çs
        Call subStatusSave

        If cmbStatusChange.ListIndex% = 0 Then
            ' ≥™????ÕÃﬂ€æΩ€∏??cÇ∑
            lngAns& = zfunGetSelectPos&(eStageKind)

            If lngAns& <> 0 Then
                ' log
                Call zsubLog(strLog$, "Ans:[" & lngAns& & "], BatNo:[" & intBatNum% & "], SlotNo:[" & intSltNum% & "]", True)
            End If
            
            ' ∂ﬁ◊ΩÇÃÇ›ÇÕïÒ?ÇµÇ»Ç¢(è„à 8bit : 0.óºï˚ 1.≥¥?2.∂ﬁ◊Ω)
            intExistStatus% = GetStageExistStatus(eStageKind)

            If intExistStatus% <> CInt(E_SubstType.Glass) Then
                intBatNum% = GetStageBatchNumber(eStageKind)
                intCasNum% = GetStageLDCarrierNumber(eStageKind)
                intSltNum% = GetStageLDSlotNumber(eStageKind)
                intPortNum% = fncGetLPNumber(intCasNum%)
                
                ' êVãKÉL??Å[ÉIÉtÇ™WaferEndÇæÇ¡ÇΩ
                ' ≥™????????????
                lngAns& = fncSetWaferDate(intBatNum%, intPortNum%, intSltNum%, False)

                If lngAns <> 0 Then
                    Call zsubLog(strLog$, "RobtPos:fncSetWafer[End]Date - Ans:[" & lngAns& & "], BatNo:[" & intBatNum% & "], CasNo:[" & intCasNum% & "], SlotNo:[" & intSltNum% & "]", True)
                End If
                
                If intBatNum < 1 Or intSltNum < 1 Then
                    ' plcÇ≈ùsë¢ÉfÅ[É^?ÇÕà»ç~ÇÃ??Ç∑¨›æ???
                    Exit Sub
                End If

                ' <-- steven 20180116 new change to nowafer(0) waferend status xxx0
                If m_intStatus% = 0 Then

                    Select Case eStageKind
                    
                        Case E_StageKind.Alignment: intSetFlag = DEFP_WPS_06_NG_LDALGN

                        Case E_StageKind.LaserHood: intSetFlag = DEFP_WPS_14_NG_LASER

                        Case E_StageKind.TurnTableLaser: intSetFlag = DEFP_WPS_14_NG_LASER
                        
                    End Select

                    lngAns = SetCurPosStatus&(eStageKind, intSetFlag, intSltNum)
                End If

                ' steven 20180116 -->
                ' WaferStatus Ç WaferEndData Ç÷ïœä∑Ç∑ÇÈ
                lngStatus& = g_typBatData(intBatNum%).typWafer(intSltNum%).lngStatusCode&
                lngAns& = fncConvWaferStatus&(lngStatus&, strEndData$)

                If lngAns& <> 0 Then
                    ' ≥™ ¥›ƒﬁ√ﬁ∞????s
                    Call zsubLog(strLog$, "Ans:[" & lngAns& & "], Status:[" & lngStatus& & "], End:[" & strEndData$ & "]", True)
                End If

                g_typBatData(intBatNum%).typWafer(intSltNum%).strWaferEndData$ = strEndData$
                
                ' Ãﬂ€æΩ€∏ﬁÇ?Ç´?Çﬁ
                g_typBatData(intBatNum%).intProNum2% = fncGetCmpNum%(intPortNum%)
                pData = g_typBatData(intBatNum%)
                intAns% = fncSaveTheLotHistory%(pData, intSltNum%)

                If intAns% <> 0 Then
                    ' log
                    Call zsubLog(strLog$, "Ans:[" & intAns% & "], BatNo:[" & intBatNum% & "], SlotNo:[" & intSltNum% & "]", True)
                End If

                ' log
                Call zsubLog(strLog$, "Wafer End Log, Batch:[" & intBatNum% & "], Cas:[" & intCasNum% & "], Slot:[" & intSltNum% & "], Status:[" & intStatus% & "], Q/R:[" & g_typBatData(intBatNum%).typWafer(intSltNum%).strQRCode$ & "], WaferId:[" & g_typBatData(intBatNum%).typWafer(intSltNum%).strWaferID$ & "]")
                                
                If IsHostSupport() Then
                    ' çÌ??ÇÕUnsetteled?êMÇµÇ»Ç¢
                    
                    ' Rep. 2016/03/23 by Y.Tanabe ***>
                    '' ÉEÉFÉnÅ[??äÆóπÉfÅ[É^ïÒ?
                    'Call g_clsEventCtrl.HostEvent_WaferProcessCompleteData(intCasNum%, intBatNum%, intSltNum%)
                    '
                    '' ÉEÉFÉnÅ[??äÆóπïÒ?
                    'Call g_clsEventCtrl.HostEvent_WaferProcessComplete(intCasNum%, intBatNum%, intSltNum%)
                    
                    strPRJobID$ = g_typBatData(intBatNum%).typWafer(intSltNum%).strPRJobID$
                    
                    ' ÉEÉFÉnÅ[??äÆóπÉfÅ[É^ïÒ?
                    Call g_clsEventCtrl.HostEvent_WaferProcessCompleteData(intCasNum%, intBatNum%, intSltNum%, strPRJobID$)
                    
                    ' ÉEÉFÉnÅ[??äÆóπïÒ?
                    Call g_clsEventCtrl.HostEvent_WaferProcessComplete(intCasNum%, intBatNum%, intSltNum%, strPRJobID$)
                    ' <***
                End If
            End If
        
        End If
    
    End If

End Sub
'----------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ä÷êîñºÅFzfunGetSelectPos
' ã@  î\ÅF”ºﬁ≠∞ŸêÍóp€∏ﬁ◊Ø ﬂ∞ä÷êî
' à¯  êîÅFE_StageKind   : €∏ﬁï∂éöóÒ(”ºﬁ≠∞Ÿñº)
' Å@  Å@ÅFString        : €∏ﬁï∂éöóÒ(è⁄ç◊)
' Å@  Å@ÅFBoolean       : ¥◊∞ópÃ◊∏ﬁ
' ñﬂÇËílÅFLong    : åãâ : ê≥èÌéû:0, é∏îséû:n
' ---------------------------------------------------------------------------
Private Function zfunGetSelectPos(ByRef eStageKind As E_StageKind) As Long

    Dim lngRet      As Long
    Dim Lp1         As Long
    Dim lngStageMax As Long
    
    lngRet& = -1
    
    lngStageMax& = CLng(g_typSystemParam.typWaferMax.intStageMax%)
    
    For Lp1& = 0 To lngStageMax& - 1
        
        If optStage(Lp1&).Value Then
            eStageKind = Lp1&
            lngRet& = 0
            Exit For
        End If
    
    Next Lp1&

ExitFunc:
    zfunGetSelectPos& = lngRet&
End Function

' ---------------------------------------------------------------------------
' ä÷êîñºÅFzsubLog
' ã@  î\ÅF”ºﬁ≠∞ŸêÍóp€∏ﬁ◊Ø ﬂ∞ä÷êî
' à¯  êîÅFString  : €∏ﬁï∂éöóÒ(”ºﬁ≠∞Ÿñº)
' Å@  Å@ÅFString  : €∏ﬁï∂éöóÒ(è⁄ç◊)
' Å@  Å@ÅFBoolean : ¥◊∞ópÃ◊∏ﬁ
' ---------------------------------------------------------------------------
Private Sub zsubLog(ByVal strModName As String, _
           Optional ByVal strDesc As String = "", _
           Optional ByVal blnErr As Boolean = False)
    
    Dim strLog  As String
    Dim strFail As String
    
    If strModName$ = "" Then Exit Sub         ' ëŒè€√ﬁ∞¿ñ≥Çµ
    
    If blnErr Then
            strFail$ = ": ProcessFail "
    Else
        strFail$ = ""
    End If
    
    strLog$ = strModName$ & strFail$ & strDesc$
        
    Call GS_LogEvt("frmMaintenance." & strLog$, blnErr)
    
End Sub

' ÉXÉeÅ[É^ÉXï€ë∂é¿çs
Private Sub subStatusSave()
    
    Dim intRet                  As Integer
    Dim intStatus               As Integer
    Dim strStatus               As String
    Dim lngBackColor            As Long

    ' ç°Ç‹Ç≈í ÇËâ∫à 8BitÇÃÇ›óvãÅÇ∑ÇÈÅAè„à ÇÕPLCÇ…Çƒïtâ¡ÇµäeÉXÉeÅ[É^ÉXÇ…îΩâfÇ∑ÇÈ!!
    intStatus% = m_intStatus%
    strStatus$ = Get_StageStatusName(m_intSelectStage%, intStatus%)
    intRet% = fncWriteOpLog("Maintenance execute", _
                          "Maintenance execute", _
                          m_strSelectStage$ & "(" & sspnlStatus.Caption & "->" & strStatus$ & ")", _
                          m_strSelectStage$ & "(" & sspnlStatus.Caption & "->" & strStatus$ & ")", _
                          "0", GetCurrentLoginUserName$, intNowBilingalFlag%)
                          
    Call SetHostEvent_OperatorCmd(E_OperatorCmd.PositionStatusEdit)

    ' ï€ë∂é¿çs
    g_typWriteReq.intSetStageStatusReqD1% = m_intSelectStage% + 1
    g_typWriteReq.intSetStageStatusReqD2% = intStatus%
    g_typWriteReq.intSetStageStatusReq% = 1

    m_blnIsChange = False
    ' ÉCÉlÅ[ÉuÉãÉ`ÉFÉìÉW
    Call subEnableChange(m_blnIsChange)
End Sub
'----------------------------------------------------------------------------

' ÉtÉHÅ[ÉÄèâä˙âªèàóù
Private Sub Form_Load()
    m_blnIsChange = False
    m_blnIsExit = False
    m_intSelectStage% = 0
    m_intChoiceStage% = 0
    m_intStatusNo% = 0
    m_lngFunctionTypeNo& = eFncNone&

    ' ÉtÉHÅ[ÉÄèâä˙âª
    Call subInitForm
    ' ÉCÉlÅ[ÉuÉãÉ`ÉFÉìÉW
    Call subEnableChange(m_blnIsChange)

    ' ÉXÉeÅ[ÉWëIë
    optStage(m_intSelectStage%).Value = True
    m_strChoiceStage$ = Trim$(optStage(m_intSelectStage%).Caption)

    ' ï\é¶çXêV
    Call subDisplayChange

    ' ÉtÉHÅ[ÉÄà íuê›íË
    Call CenterMovetoForm(Me)

    ' ÉtÉHÅ[ÉÄç≈ëOñ ï\é¶
    Call TopSetWindow(Me)

    Set frmMsgD = New frmMsgDialog
    Set frmMsgB = New frmMsgBox

    timSysMain.Enabled = True
    timSysMain.Interval = 500
    
    ' Ins. 2015/12/08 by Y.Tanabe ***>
    timDataMove.Enabled = True
    timDataMove.Interval = 500
    ' <***

    timSysExit.Enabled = False
    timSysExit.Interval = 100

End Sub
'----------------------------------------------------------------------------

' èIóπèàóù
Private Sub Command_EXIT_Click()
    Dim strCaption              As String
    Dim strMsg                  As String

    ' èIóπñ¢ämîFÇ≈ÅAïœçXÇ™Ç†ÇÍÇŒÅAÉÅÉbÉZÅ[ÉWÇèoóÕÇµÅAämîFÇ∑ÇÈÅB
    If m_blnIsChange And Not m_blnIsExit Then
        ' ïœçXÇ†ÇËÅBÅBÅBèIóπÇµÇƒÇÊÇ¢Ç©ÇÉÅÉbÉZÅ[ÉWèoóÕÇ∑ÇÈ
        m_lngFunctionTypeNo& = eFncExit

            strCaption$ = "Confirmation of the end"
            strMsg$ = "There is a change in status." & vbCrLf & "Do you abandon a change and are finished?"
        
        Me.Enabled = False
        Call frmMsgD.ShowMessageDialog(strCaption$, strMsg$, eDialogRet.eRetCancel, eButtonType.eBtnOKCancel, Me)
    
    Else
        m_blnIsExit = False
        m_blnIsChange = False
        ' ÉCÉlÅ[ÉuÉãÉ`ÉFÉìÉW
        Call subEnableChange(m_blnIsChange)
        'é©ï™ÇÉAÉìÉçÅ[ÉhÇµÇ‹Ç∑ÅB
        Unload Me
    End If
End Sub
'----------------------------------------------------------------------------

' ÉtÉHÅ[ÉÄÇÃÉLÅ[ì¸óÕèàóù
Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)

    Call OperationKeyPanelService(KeyCode%, Shift%)

    If KeyCode = vbKeyEscape Then
        Call Command_EXIT_Click
    End If
End Sub
'----------------------------------------------------------------------------

' ÉtÉHÅ[ÉÄèâä˙âª
Private Sub subInitForm()
    Dim lngLp1              As Long
    Dim lngStageMax         As Long

    Command_EXIT.FontName = DEF_FONT_NAME$
    Command_EXIT.FontSize = DEF_FONT_SIZE%
    Command_EXIT.FontBold = DEF_FONT_BOLD

    Command_SAVE.FontName = DEF_FONT_NAME$
    Command_SAVE.FontSize = DEF_FONT_SIZE%
    Command_SAVE.FontBold = DEF_FONT_BOLD
    
    ' Ins. 2015/12/08 by Y.Tanabe ***>
    Command_SAVE.FontName = DEF_FONT_NAME$
    Command_SAVE.FontSize = DEF_FONT_SIZE%
    Command_SAVE.FontBold = DEF_FONT_BOLD
    ' <***

    ' BMP?Å[Éh
    Command_EXIT.Picture = LoadPicture(ToolBerBmpData(eTBR_ExitSub).strFilename)
    Command_SAVE.Picture = LoadPicture(ToolBerBmpData(eTBR_Save).strFilename)
    ' Ins. 2015/12/08 by Y.Tanabe ***>
    Command_MOVE.Picture = LoadPicture(ToolBerBmpData(eTBR_PosMove).strFilename)
    Command_DESELECT.Picture = LoadPicture(ToolBerBmpData(eTBR_Deselect).strFilename)
    ' <***

    ' English
    Me.Caption = FORM_CAPTION_E
    Command_EXIT.Caption = CMD_EXIT_E
    Command_SAVE.Caption = CMD_SAVE_E
    ' Ins. 2015/12/08 by Y.Tanabe ***>
    Command_MOVE.Caption = CMD_MOVE_E
    Command_DESELECT.Caption = CMD_DESELECT_E
    ' <***
    Command_EXIT.ToolTipText = Command_EXIT.Caption
    Command_SAVE.ToolTipText = Command_SAVE.Caption
    ' Ins. 2015/12/08 by Y.Tanabe ***>
    Command_MOVE.ToolTipText = Command_MOVE.Caption
    Command_DESELECT.ToolTipText = Command_DESELECT.Caption
    ' <***

    ' Ét?Å[?
    With famStageSelect
        .FontName = DEF_FONT_NAME$
        .FontSize = DEF_FONT_SIZE%
        .FontBold = DEF_FONT_BOLD
        .Caption = FAM_STSELECT_E
    End With

    With famConfiguration
        .FontName = DEF_FONT_NAME$
        .FontSize = DEF_FONT_SIZE%
        .FontBold = DEF_FONT_BOLD
        .Caption = FAM_CONFIG_E
    End With

    With famStatusChange
        .FontName = DEF_FONT_NAME$
        .FontSize = DEF_FONT_SIZE%
        .FontBold = DEF_FONT_BOLD
        .Caption = FAM_STCHANGE_E
    End With

    ' ÉXÉeÅ[ÉWëIëÅ@ÉIÉvÉV??É{É^?
    lngStageMax& = CLng(g_typSystemParam.typWaferMax.intStageMax%)

    For lngLp1& = 0 To lngStageMax& - 1

        With optStage(lngLp1&)
            .Visible = True
            .FontName = DEF_FONT_NAME$
            .FontSize = DEF_FONT_SIZE%
            .FontBold = DEF_FONT_BOLD
            .Caption = GetStageName(lngLp1&)
        End With
        
        ' Ins. 2015/12/08 by Y.Tanabe ***>
        With Me.optSource(lngLp1&)
            .Visible = True
            .FontName = DEF_FONT_NAME$
            .FontSize = DEF_FONT_SIZE%
            .FontBold = DEF_FONT_BOLD
            .Caption = GetStageName(lngLp1&)
        End With
        
        With Me.optDestination(lngLp1&)
            .Visible = True
            .FontName = DEF_FONT_NAME$
            .FontSize = DEF_FONT_SIZE%
            .FontBold = DEF_FONT_BOLD
            .Caption = GetStageName(lngLp1&)
        End With

        ' <***
    Next lngLp1&

End Sub
'----------------------------------------------------------------------------

' èIóπèàóù
Private Sub Form_Unload(Cancel As Integer)
    If TypeName(frmMsgD) <> "Nothing" Then
        Set frmMsgD = Nothing
    End If
    If TypeName(frmMsgB) <> "Nothing" Then
        Set frmMsgB = Nothing
    End If
End Sub
'----------------------------------------------------------------------------

' Ins. 2015/12/08 by Y.Tanabe ***>
Private Sub optDestination_Click(Index As Integer)

    Call subPosMoveDisplay

End Sub

Private Sub optSource_Click(Index As Integer)

    Call subPosMoveDisplay

End Sub
' <***

' ÉXÉeÅ[ÉWëIë
Private Sub optStage_Click(Index As Integer)
        '<EhHeader>
        On Error GoTo PROC_ERROR
        '</EhHeader>
        Dim blnIsStChange       As Boolean
        Dim strCaption          As String
        Dim strMsg              As String

100     blnIsStChange = False

        ' åªç›ëIë?ÇÃÉXÉeÅ[ÉWÇ∆à·Ç§èÍ?Ç…ï\é¶çXêV
102     If m_intSelectStage% <> Index Then
104         m_intChoiceStage% = Index%
106         m_strChoiceStage$ = Trim$(optStage(Index%).Caption)
108         If m_blnIsChange Then
                ' ïœçXÇ™?ÇÈÇÃÇ≈ÅAêÿÇËë÷Ç¶ÇÈÇ©Ç«Ç§Ç©ÅBÅBÅB
110             m_lngFunctionTypeNo& = eFncChange
112                 strCaption$ = "Change confirmation of stage"
114                 strMsg$ = "There is a change in status." & vbCrLf & "Do you abandon a change of data" & vbCrLf & "and do change of stage?"
            
116             Me.Enabled = False
118             Call frmMsgD.ShowMessageDialog(strCaption$, strMsg$, eDialogRet.eRetCancel, eButtonType.eBtnOKCancel, Me)

                ' êÿÇËë÷Ç¶ämîF?ÇÃà◊ÅA
                ' êÿÇËë÷Ç¶NG
120             blnIsStChange = False
            Else
                ' ïœçXÇ™Ç»Ç¢ÇÃÇ≈ÅAÇªÇÃÇ‹Ç‹êÿÇËë÷Ç¶ÇÈÅB
                ' êÿÇËë÷Ç¶OK
122             blnIsStChange = True
            End If

            ' ÉXÉeÅ[ÉWêÿÇËë÷Ç¶î≠ê∂
124         If blnIsStChange Then
126             Call subChangeStage
128             blnIsStChange = False
            End If
        End If

    '<EhFooter>
PROC_EXIT:
        Exit Sub

PROC_ERROR:
        Call zsubLog("optStage_Click", " at line " & Erl, True)
        GoTo PROC_EXIT
    '</EhFooter>
End Sub
'----------------------------------------------------------------------------

' ÉXÉeÅ[ÉWêÿÇËë÷Ç¶î≠ê∂
Private Sub subChangeStage()
    m_intSelectStage% = m_intChoiceStage%
    m_strSelectStage$ = m_strChoiceStage$

    If m_blnIsChange Then
        m_blnIsChange = False
        ' ÉCÉlÅ[ÉuÉãÉ`ÉFÉìÉW
        Call subEnableChange(m_blnIsChange)
    End If
    ' ï\é¶çXêV
    Call subDisplayChange
End Sub
'----------------------------------------------------------------------------

' Configï\é¶
Private Sub subConfigDisplay()
    Dim intStatus           As Integer
    Dim intCasNum           As Integer
    Dim intSlotNum          As Integer
    Dim intBatNo            As Integer
    Dim lngBackColor        As Long
    Dim strStatus           As String

    intStatus% = GetStageProcStatus(m_intSelectStage%)          ' Ω√∞¿ΩïœëJ
    intCasNum% = GetStageLDCarrierNumber(m_intSelectStage%)     ' ∂æØƒî‘çÜ
    intSlotNum% = GetStageLDSlotNumber(m_intSelectStage%)       ' Ω€Øƒî‘çÜ
    intBatNo% = GetStageBatchNumber(m_intSelectStage%)          '  ﬁØ¡î‘çÜ
    
    ' IDï\é¶
    sspnlFrameID.Caption = fncGetFrameID(intBatNo%, intCasNum% * 100 + intSlotNum%)
    sspnlWaferID.Caption = fncGetWaferID(intBatNo%, intCasNum% * 100 + intSlotNum%)
    sspnlGlassID.Caption = fncGetGlassID(intBatNo%, intCasNum% * 100 + intSlotNum%)
    
    ' RecipeIDï\é¶
    If 0 < intBatNo% And intBatNo% <= MDEF_BAT_MAX% Then
        sspnlRecipeID.Caption = g_typBatData(intBatNo%).strRecipeID$
    Else
        sspnlRecipeID.Caption = "-----"
    End If

    strStatus$ = GetStageStatusName(m_intSelectStage%)
    lngBackColor& = GetStageStatusBackColor(m_intSelectStage%)
    sspnlStatus.Caption = strStatus$
    sspnlStatus.BackColor = lngBackColor&

End Sub
'----------------------------------------------------------------------------

' ï\é¶çXêV
Private Sub subDisplayChange()
    
    Dim intStatus       As Integer
    Dim lngHandle           As Long
    Dim lngListCount        As Long

    ' Configï\é¶
    Call subConfigDisplay
    
    ' ÉRÉìÉ{É{ÉbÉNÉXÇ…ÉXÉeÅ[É^ÉXñºèÃÇÉZÉbÉgÇ∑ÇÈ
    Call subSetControlStageStatusName(m_intSelectStage%, cmbStatusChange)

    
    intStatus% = GetStageProcStatus(m_intSelectStage%)
    m_intStatusNo% = GetStageStatusIndex(m_intSelectStage%, CLng(intStatus%))
    
    ' Ins. 2015/10/13 by Y.Tanabe ***> Ω∏€∞Ÿ ﬁ∞Çï\é¶ÇµÇ»Ç¢ÇÊÇ§Ç…ïœçX
    lngHandle& = Me.cmbStatusChange.hWnd
    lngListCount& = Me.cmbStatusChange.ListCount
    If lngListCount& > 0 Then
        Call SetComboListDispRows(lngHandle&, lngListCount&)
    End If
    ' <***
    
    ' åªç›ÇÃΩ√∞¿ΩÇï\é¶Ç∑ÇÈ
    cmbStatusChange.ListIndex% = m_intStatusNo%

End Sub
'----------------------------------------------------------------------------

' ÉÅÉbÉZÅ[ÉWÉ_ÉCÉAÉçÉOÇ©ÇÁÇÃÉCÉxÉìÉgéÛêM

Private Sub frmMsgD_ResponseSet(ByVal intResNo As Integer)
    
    Select Case m_lngFunctionTypeNo&
    Case eFncNone
        ' âΩÇ‡Ç»Çµ
    Case eFncChange
        ' êÿÇËë÷Ç¶ämîF
        Select Case intResNo%
        Case eDialogRet.eRetOK
            ' êÿÇËë÷Ç¶é¿çs
            Call subChangeStage
            
        Case eDialogRet.eRetCancel
            ' å≥ÇÃÉ|ÉWÉVÉáÉìÇã≠êßëIë
            optStage(m_intSelectStage%).Value = True
        End Select
        
    Case eFncSave
        ' ï€ë∂ämîF
        Select Case intResNo%
        Case eDialogRet.eRetOK
            ' ï€ë∂ëOämîF
            Call subBeforeSaveCheck
            
        Case eDialogRet.eRetCancel
                ' âΩÇ‡ÇµÇ»Ç¢
        End Select
        
    ' Ins. 2015/12/08 by Y.Tanabe ***>
    Case eFncMove
        Select Case intResNo%
        Case eDialogRet.eRetOK
            ' à⁄ìÆé¿çs
            Call subDataMove
            
        Case eDialogRet.eRetCancel
                ' âΩÇ‡ÇµÇ»Ç¢
        End Select
    ' <***

    Case eFncExit
        ' èIóπämîF
        Select Case intResNo%
        Case eDialogRet.eRetOK
            ' èIóπÇ∑ÇÈ
            m_blnIsExit = True      ' èIóπämîFOK
            timSysExit.Enabled = True
            
        Case eDialogRet.eRetCancel
            ' âΩÇ‡ÇµÇ»Ç¢
        End Select

    End Select

    m_lngFunctionTypeNo& = eFncNone
    ' ÉÅÉbÉZÅ[ÉWÉ_ÉCÉAÉçÉOÇï¬Ç∂ÇÈ
    Call frmMsgD.HideMessageDialog
    
    Me.Enabled = True

End Sub
'----------------------------------------------------------------------------

' Ins. 2015/12/08 by Y.Tanabe ***>
Private Sub timDataMove_Timer()

    Call subPosMoveDisplay
    
End Sub
' <***

' ÉtÉHÅ[ÉÄÇÃèIóπèàóù
Private Sub timSysExit_Timer()
    timSysExit.Enabled = False

    ' èIóπé¿çs
    If m_blnIsExit Then
        Call Command_EXIT_Click
    End If
End Sub
'----------------------------------------------------------------------------

' ï\é¶çXêVèàóù
Private Sub timSysMain_Timer()
    
    ' Configï\é¶
    Call subConfigDisplay

End Sub

' Ins. 2015/12/08 by Y.Tanabe ***>
Private Sub subPosMoveDisplay()
    
    Dim intStatus               As Integer
    Dim Lp1                     As Long
    Dim lngStageMax             As Long
    Dim blnSelectSource         As Boolean
    Dim blnSelecDestination     As Boolean

    lngStageMax& = CLng(g_typSystemParam.typWaferMax.intStageMax%)
    
    For Lp1& = 0 To lngStageMax& - 1
        intStatus% = GetStageProcStatus(Lp1&)
        If intStatus% > 0 Then
            Me.optSource(Lp1&).Enabled = True
        Else
            Me.optSource(Lp1&).Enabled = False
            If Me.optSource(Lp1&).Value Then
                Me.optSource(Lp1&).Value = False
            End If
        End If
        If Me.optSource(Lp1&).Value Then
            Me.optSource(Lp1&).BackColor = vbGreen
        Else
            Me.optSource(Lp1&).BackColor = &H8000000F
        End If
        
        If intStatus% > 0 Then
            Me.optDestination(Lp1&).Enabled = False
            If Me.optDestination(Lp1&).Value Then
                Me.optDestination(Lp1&).Value = False
            End If
        Else
            Me.optDestination(Lp1&).Enabled = True
        End If
        
        If Me.optDestination(Lp1&).Value Then
            Me.optDestination(Lp1&).BackColor = vbCyan
        Else
            Me.optDestination(Lp1&).BackColor = &H8000000F
        End If
        
    Next Lp1&
    
    blnSelectSource = False
    blnSelecDestination = False
    For Lp1& = 0 To lngStageMax& - 1
        If Me.optSource(Lp1&).Value Then
            blnSelectSource = True
        End If
        
        If Me.optDestination(Lp1&).Value Then
            blnSelecDestination = True
        End If
    Next Lp1&
    
    Me.Command_MOVE.Enabled = blnSelectSource And blnSelecDestination

End Sub

' É|ÉWÉVÉáÉìà⁄ìÆé¿çs
Private Sub subDataMove()
    
    Dim intRet              As Integer
    Dim intSource           As Integer
    Dim intDestination      As Integer
    Dim Lp1                 As Long
    Dim lngStageMax         As Long
    Dim strSource           As String
    Dim strDestination      As String
    
    lngStageMax& = CLng(g_typSystemParam.typWaferMax.intStageMax%)
    
    For Lp1& = 0 To lngStageMax& - 1
        If Me.optSource(Lp1&).Value Then
            intSource% = CInt(Lp1& + 1)
            strSource$ = Me.optSource(Lp1&).Caption
        End If
        If Me.optDestination(Lp1&).Value Then
            intDestination% = CInt(Lp1& + 1)
            strDestination$ = Me.optDestination(Lp1&).Caption
        End If
    Next Lp1&
                       
    intRet% = fncWriteOpLog("Maintenance move execute", _
                          "Maintenance move execute", _
                          strSource$ & "->" & strDestination$, _
                          strSource$ & "->" & strDestination$, _
                          "0", GetCurrentLoginUserName$, intNowBilingalFlag%)
                          
    Call SetHostEvent_OperatorCmd(E_OperatorCmd.PositionStatusEdit)

    ' à⁄ìÆé¿çs
    g_typWriteReq.intSetReqSource% = intSource%
    g_typWriteReq.intSetReqDestination% = intDestination%
    g_typWriteReq.intSetDataMoveReq% = 1

End Sub
'----------------------------------------------------------------------------
' <***
