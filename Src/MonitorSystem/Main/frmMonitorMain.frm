VERSION 5.00
Object = "{D76D7130-4A96-11D3-BD95-D296DC2DD072}#1.0#0"; "Vsflex7D.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{248DD890-BB45-11CF-9ABC-0080C7E7B78D}#1.0#0"; "MSWINSCK.ocx"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form frmMonitorMain 
   BorderStyle     =   1  '≥ÊΩu©T©w
   Caption         =   "MONITOR MAIN FORM"
   ClientHeight    =   13950
   ClientLeft      =   -120
   ClientTop       =   7620
   ClientWidth     =   19980
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "MS PGothic"
      Size            =   9.75
      Charset         =   128
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmMonitorMain.frx":0000
   LinkTopic       =   "Form1"
   MinButton       =   0   'False
   PaletteMode     =   2  '¶€≠qΩ’¶‚ΩL
   ScaleHeight     =   930
   ScaleMode       =   3  'π≥Ø¿
   ScaleWidth      =   1332
   Visible         =   0   'False
   Begin MSWinsockLib.Winsock sockCVX 
      Left            =   19290
      Top             =   570
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   393216
   End
   Begin MonitorSystem.uiWfrGls uiWfrGls1 
      Height          =   915
      Index           =   0
      Left            =   9810
      TabIndex        =   315
      Top             =   8640
      Width           =   915
      _ExtentX        =   1614
      _ExtentY        =   1614
   End
   Begin VB.CommandButton cmdGuiS 
      Caption         =   "Up"
      Height          =   645
      Index           =   1
      Left            =   19230
      TabIndex        =   314
      Top             =   5160
      Width           =   675
   End
   Begin VB.CommandButton cmdGuiS 
      Caption         =   "Down"
      Height          =   645
      Index           =   0
      Left            =   19230
      TabIndex        =   313
      Top             =   1410
      Width           =   675
   End
   Begin VB.Frame frmSlotInfo 
      Caption         =   "[ Slot Info ]"
      Height          =   6735
      Left            =   75
      TabIndex        =   9
      Top             =   3150
      Width           =   5055
      Begin VSFlex7DAOCtl.VSFlexGrid VSFlexGrid2 
         Height          =   6390
         Left            =   60
         TabIndex        =   10
         Top             =   300
         Width           =   4920
         _cx             =   8678
         _cy             =   11271
         _ConvInfo       =   1
         Appearance      =   1
         BorderStyle     =   1
         Enabled         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MousePointer    =   0
         BackColor       =   16777215
         ForeColor       =   -2147483640
         BackColorFixed  =   -2147483633
         ForeColorFixed  =   -2147483630
         BackColorSel    =   16777215
         ForeColorSel    =   0
         BackColorBkg    =   -2147483636
         BackColorAlternate=   16777215
         GridColor       =   -2147483633
         GridColorFixed  =   -2147483632
         TreeColor       =   -2147483632
         FloodColor      =   192
         SheetBorder     =   -2147483642
         FocusRect       =   0
         HighLight       =   1
         AllowSelection  =   -1  'True
         AllowBigSelection=   -1  'True
         AllowUserResizing=   0
         SelectionMode   =   1
         GridLines       =   1
         GridLinesFixed  =   2
         GridLineWidth   =   1
         Rows            =   28
         Cols            =   5
         FixedRows       =   1
         FixedCols       =   0
         RowHeightMin    =   0
         RowHeightMax    =   0
         ColWidthMin     =   0
         ColWidthMax     =   0
         ExtendLastCol   =   0   'False
         FormatString    =   $"frmMonitorMain.frx":0442
         ScrollTrack     =   0   'False
         ScrollBars      =   3
         ScrollTips      =   0   'False
         MergeCells      =   0
         MergeCompare    =   0
         AutoResize      =   -1  'True
         AutoSizeMode    =   0
         AutoSearch      =   0
         AutoSearchDelay =   2
         MultiTotals     =   -1  'True
         SubtotalPosition=   1
         OutlineBar      =   0
         OutlineCol      =   0
         Ellipsis        =   0
         ExplorerBar     =   0
         PicturesOver    =   0   'False
         FillStyle       =   0
         RightToLeft     =   0   'False
         PictureType     =   0
         TabBehavior     =   0
         OwnerDraw       =   0
         Editable        =   0
         ShowComboButton =   -1  'True
         WordWrap        =   0   'False
         TextStyle       =   0
         TextStyleFixed  =   0
         OleDragMode     =   0
         OleDropMode     =   0
         DataMode        =   0
         VirtualData     =   -1  'True
         ComboSearch     =   3
         AutoSizeMouse   =   -1  'True
         FrozenRows      =   0
         FrozenCols      =   0
         AllowUserFreezing=   0
         BackColorFrozen =   0
         ForeColorFrozen =   0
         WallPaperAlignment=   9
      End
   End
   Begin VB.Frame fraDoors 
      Caption         =   "[ Doors ]"
      Height          =   4035
      Left            =   30
      TabIndex        =   228
      Top             =   9945
      Width           =   5085
      Begin TabDlg.SSTab tabDoor 
         Height          =   3555
         Left            =   90
         TabIndex        =   240
         Top             =   225
         Width           =   4905
         _ExtentX        =   8652
         _ExtentY        =   6271
         _Version        =   393216
         Tabs            =   5
         TabsPerRow      =   5
         TabHeight       =   520
         TabCaption(0)   =   "Overall"
         TabPicture(0)   =   "frmMonitorMain.frx":053B
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "picOverall"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).ControlCount=   1
         TabCaption(1)   =   "Front"
         TabPicture(1)   =   "frmMonitorMain.frx":0557
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "picFront"
         Tab(1).ControlCount=   1
         TabCaption(2)   =   "Rear"
         TabPicture(2)   =   "frmMonitorMain.frx":0573
         Tab(2).ControlEnabled=   0   'False
         Tab(2).Control(0)=   "picRear"
         Tab(2).ControlCount=   1
         TabCaption(3)   =   "Left"
         TabPicture(3)   =   "frmMonitorMain.frx":058F
         Tab(3).ControlEnabled=   0   'False
         Tab(3).Control(0)=   "picRight"
         Tab(3).ControlCount=   1
         TabCaption(4)   =   "Right"
         TabPicture(4)   =   "frmMonitorMain.frx":05AB
         Tab(4).ControlEnabled=   0   'False
         Tab(4).Control(0)=   "picLeft"
         Tab(4).ControlCount=   1
         Begin VB.PictureBox picRight 
            Height          =   2685
            Left            =   -74400
            Picture         =   "frmMonitorMain.frx":05C7
            ScaleHeight     =   2625
            ScaleWidth      =   3585
            TabIndex        =   245
            Top             =   600
            Width           =   3645
            Begin VB.Shape shpDoor 
               BackColor       =   &H00FFFFFF&
               BorderColor     =   &H00FFFFFF&
               BorderStyle     =   0  '≥z©˙
               DrawMode        =   9  'Not Mask Pen
               FillColor       =   &H00FF00FF&
               FillStyle       =   0  'πÍ§ﬂ
               Height          =   915
               Index           =   2
               Left            =   1635
               Top             =   1305
               Visible         =   0   'False
               Width           =   705
            End
            Begin VB.Shape shpDoor 
               BackColor       =   &H00FFFFFF&
               BorderColor     =   &H00FFFFFF&
               BorderStyle     =   0  '≥z©˙
               DrawMode        =   9  'Not Mask Pen
               FillColor       =   &H000000FF&
               FillStyle       =   0  'πÍ§ﬂ
               Height          =   915
               Index           =   7
               Left            =   945
               Top             =   645
               Visible         =   0   'False
               Width           =   675
            End
            Begin VB.Shape shpDoor 
               BackColor       =   &H00FFFFFF&
               BorderColor     =   &H00FFFFFF&
               BorderStyle     =   0  '≥z©˙
               DrawMode        =   9  'Not Mask Pen
               FillColor       =   &H000000FF&
               FillStyle       =   0  'πÍ§ﬂ
               Height          =   915
               Index           =   8
               Left            =   255
               Top             =   645
               Visible         =   0   'False
               Width           =   690
            End
         End
         Begin VB.PictureBox picRear 
            Height          =   2520
            Left            =   -74820
            Picture         =   "frmMonitorMain.frx":1EA05
            ScaleHeight     =   2460
            ScaleWidth      =   4440
            TabIndex        =   244
            Top             =   600
            Width           =   4500
            Begin VB.Shape shpDoor 
               BackColor       =   &H00FFFFFF&
               BorderColor     =   &H00FFFFFF&
               BorderStyle     =   0  '≥z©˙
               DrawMode        =   9  'Not Mask Pen
               FillColor       =   &H000000FF&
               FillStyle       =   0  'πÍ§ﬂ
               Height          =   915
               Index           =   10
               Left            =   1665
               Top             =   570
               Visible         =   0   'False
               Width           =   465
            End
            Begin VB.Shape shpDoor 
               BackColor       =   &H00FFFFFF&
               BorderColor     =   &H00FFFFFF&
               BorderStyle     =   0  '≥z©˙
               DrawMode        =   9  'Not Mask Pen
               FillColor       =   &H000000FF&
               FillStyle       =   0  'πÍ§ﬂ
               Height          =   915
               Index           =   9
               Left            =   2130
               Top             =   570
               Visible         =   0   'False
               Width           =   645
            End
            Begin VB.Shape shpDoor 
               BackColor       =   &H00FFFFFF&
               BorderColor     =   &H00FFFFFF&
               BorderStyle     =   0  '≥z©˙
               DrawMode        =   9  'Not Mask Pen
               FillColor       =   &H00FF00FF&
               FillStyle       =   0  'πÍ§ﬂ
               Height          =   660
               Index           =   6
               Left            =   2775
               Top             =   1485
               Visible         =   0   'False
               Width           =   540
            End
            Begin VB.Shape shpDoor 
               BackColor       =   &H00FFFFFF&
               BorderColor     =   &H00FFFFFF&
               BorderStyle     =   0  '≥z©˙
               DrawMode        =   9  'Not Mask Pen
               FillColor       =   &H000000FF&
               FillStyle       =   0  'πÍ§ﬂ
               Height          =   915
               Index           =   5
               Left            =   2775
               Top             =   570
               Visible         =   0   'False
               Width           =   540
            End
            Begin VB.Shape shpDoor 
               BackColor       =   &H00FFFFFF&
               BorderColor     =   &H00FFFFFF&
               BorderStyle     =   0  '≥z©˙
               DrawMode        =   9  'Not Mask Pen
               FillColor       =   &H00FF00FF&
               FillStyle       =   0  'πÍ§ﬂ
               Height          =   660
               Index           =   4
               Left            =   3315
               Top             =   1485
               Visible         =   0   'False
               Width           =   585
            End
            Begin VB.Shape shpDoor 
               BackColor       =   &H00FFFFFF&
               BorderColor     =   &H00FFFFFF&
               BorderStyle     =   0  '≥z©˙
               DrawMode        =   9  'Not Mask Pen
               FillColor       =   &H000000FF&
               FillStyle       =   0  'πÍ§ﬂ
               Height          =   495
               Index           =   3
               Left            =   3315
               Top             =   990
               Visible         =   0   'False
               Width           =   600
            End
         End
         Begin VB.PictureBox picFront 
            Height          =   2655
            Left            =   -74760
            Picture         =   "frmMonitorMain.frx":41E3B
            ScaleHeight     =   2595
            ScaleWidth      =   4365
            TabIndex        =   243
            Top             =   600
            Width           =   4425
            Begin VB.Shape shpDoor 
               BackColor       =   &H00FFFFFF&
               BorderColor     =   &H00FFFFFF&
               BorderStyle     =   0  '≥z©˙
               DrawMode        =   9  'Not Mask Pen
               FillColor       =   &H00FF00FF&
               FillStyle       =   0  'πÍ§ﬂ
               Height          =   180
               Index           =   13
               Left            =   705
               Top             =   1380
               Visible         =   0   'False
               Width           =   525
            End
            Begin VB.Shape shpDoor 
               BackColor       =   &H00FFFFFF&
               BorderColor     =   &H00FFFFFF&
               BorderStyle     =   0  '≥z©˙
               DrawMode        =   9  'Not Mask Pen
               FillColor       =   &H000000FF&
               FillStyle       =   0  'πÍ§ﬂ
               Height          =   180
               Index           =   12
               Left            =   735
               Top             =   1200
               Visible         =   0   'False
               Width           =   510
            End
            Begin VB.Shape shpDoor 
               BackColor       =   &H00FFFFFF&
               BorderColor     =   &H00FFFFFF&
               BorderStyle     =   0  '≥z©˙
               DrawMode        =   9  'Not Mask Pen
               FillColor       =   &H000000FF&
               FillStyle       =   0  'πÍ§ﬂ
               Height          =   555
               Index           =   1
               Left            =   2055
               Top             =   1020
               Visible         =   0   'False
               Width           =   810
            End
            Begin VB.Shape shpDoor 
               BackColor       =   &H00FFFFFF&
               BorderColor     =   &H00FFFFFF&
               BorderStyle     =   0  '≥z©˙
               DrawMode        =   9  'Not Mask Pen
               FillColor       =   &H000000FF&
               FillStyle       =   0  'πÍ§ﬂ
               Height          =   555
               Index           =   0
               Left            =   1260
               Top             =   1020
               Visible         =   0   'False
               Width           =   810
            End
         End
         Begin VB.PictureBox picLeft 
            Height          =   2685
            Left            =   -74400
            Picture         =   "frmMonitorMain.frx":68875
            ScaleHeight     =   2625
            ScaleWidth      =   3540
            TabIndex        =   242
            Top             =   600
            Width           =   3600
            Begin VB.Shape shpDoor 
               BackColor       =   &H00FFFFFF&
               BorderColor     =   &H00FFFFFF&
               BorderStyle     =   0  '≥z©˙
               DrawMode        =   9  'Not Mask Pen
               FillColor       =   &H000000FF&
               FillStyle       =   0  'πÍ§ﬂ
               Height          =   1575
               Index           =   11
               Left            =   2280
               Top             =   645
               Visible         =   0   'False
               Width           =   510
            End
         End
         Begin VB.PictureBox picOverall 
            AutoSize        =   -1  'True
            Height          =   3120
            Left            =   210
            Picture         =   "frmMonitorMain.frx":874E7
            ScaleHeight     =   3060
            ScaleWidth      =   4395
            TabIndex        =   241
            Top             =   360
            Width           =   4455
            Begin VB.Shape shpDoorOverall 
               BackColor       =   &H00FFFFFF&
               BorderColor     =   &H00FFFFFF&
               BorderStyle     =   0  '≥z©˙
               DrawMode        =   9  'Not Mask Pen
               FillColor       =   &H00FF00FF&
               FillStyle       =   0  'πÍ§ﬂ
               Height          =   120
               Index           =   13
               Left            =   795
               Shape           =   4  '∂Í®§ØxßŒ
               Top             =   2535
               Visible         =   0   'False
               Width           =   570
            End
            Begin VB.Shape shpDoorOverall 
               BackColor       =   &H00FFFFFF&
               BorderColor     =   &H00FFFFFF&
               BorderStyle     =   0  '≥z©˙
               DrawMode        =   9  'Not Mask Pen
               FillColor       =   &H000000FF&
               FillStyle       =   0  'πÍ§ﬂ
               Height          =   120
               Index           =   12
               Left            =   795
               Shape           =   4  '∂Í®§ØxßŒ
               Top             =   2400
               Visible         =   0   'False
               Width           =   570
            End
            Begin VB.Shape shpDoorOverall 
               BackColor       =   &H00FFFFFF&
               BorderColor     =   &H00FFFFFF&
               BorderStyle     =   0  '≥z©˙
               DrawMode        =   9  'Not Mask Pen
               FillColor       =   &H000000FF&
               FillStyle       =   0  'πÍ§ﬂ
               Height          =   375
               Index           =   11
               Left            =   3990
               Shape           =   4  '∂Í®§ØxßŒ
               Top             =   660
               Visible         =   0   'False
               Width           =   120
            End
            Begin VB.Shape shpDoorOverall 
               BackColor       =   &H00FFFFFF&
               BorderColor     =   &H00FFFFFF&
               DrawMode        =   9  'Not Mask Pen
               FillColor       =   &H000000FF&
               FillStyle       =   0  'πÍ§ﬂ
               Height          =   120
               Index           =   10
               Left            =   2370
               Shape           =   4  '∂Í®§ØxßŒ
               Top             =   15
               Visible         =   0   'False
               Width           =   555
            End
            Begin VB.Shape shpDoorOverall 
               BackColor       =   &H00FFFFFF&
               BorderColor     =   &H00FFFFFF&
               BorderStyle     =   0  '≥z©˙
               DrawMode        =   9  'Not Mask Pen
               FillColor       =   &H000000FF&
               FillStyle       =   0  'πÍ§ﬂ
               Height          =   120
               Index           =   9
               Left            =   1770
               Shape           =   4  '∂Í®§ØxßŒ
               Top             =   15
               Visible         =   0   'False
               Width           =   600
            End
            Begin VB.Shape shpDoorOverall 
               BackColor       =   &H00FFFFFF&
               BorderColor     =   &H00FFFFFF&
               BorderStyle     =   0  '≥z©˙
               DrawMode        =   9  'Not Mask Pen
               FillColor       =   &H000000FF&
               FillStyle       =   0  'πÍ§ﬂ
               Height          =   705
               Index           =   8
               Left            =   1620
               Shape           =   4  '∂Í®§ØxßŒ
               Top             =   195
               Visible         =   0   'False
               Width           =   120
            End
            Begin VB.Shape shpDoorOverall 
               BackColor       =   &H00FFFFFF&
               BorderColor     =   &H000000FF&
               BorderStyle     =   0  '≥z©˙
               DrawMode        =   9  'Not Mask Pen
               FillColor       =   &H000000FF&
               FillStyle       =   0  'πÍ§ﬂ
               Height          =   405
               Index           =   7
               Left            =   1620
               Shape           =   4  '∂Í®§ØxßŒ
               Top             =   915
               Visible         =   0   'False
               Width           =   120
            End
            Begin VB.Shape shpDoorOverall 
               BackColor       =   &H00FFFFFF&
               BorderColor     =   &H00FFFFFF&
               BorderStyle     =   0  '≥z©˙
               DrawMode        =   9  'Not Mask Pen
               FillColor       =   &H00FF00FF&
               FillStyle       =   0  'πÍ§ﬂ
               Height          =   120
               Index           =   6
               Left            =   1380
               Shape           =   4  '∂Í®§ØxßŒ
               Top             =   1215
               Visible         =   0   'False
               Width           =   360
            End
            Begin VB.Shape shpDoorOverall 
               BackColor       =   &H00FFFFFF&
               BorderColor     =   &H00FFFFFF&
               BorderStyle     =   0  '≥z©˙
               DrawMode        =   9  'Not Mask Pen
               FillColor       =   &H000000FF&
               FillStyle       =   0  'πÍ§ﬂ
               Height          =   120
               Index           =   5
               Left            =   1380
               Shape           =   4  '∂Í®§ØxßŒ
               Top             =   1095
               Visible         =   0   'False
               Width           =   360
            End
            Begin VB.Shape shpDoorOverall 
               BackColor       =   &H00FFFFFF&
               BorderColor     =   &H00FFFFFF&
               BorderStyle     =   0  '≥z©˙
               DrawMode        =   9  'Not Mask Pen
               FillColor       =   &H00FF00FF&
               FillStyle       =   0  'πÍ§ﬂ
               Height          =   105
               Index           =   4
               Left            =   780
               Shape           =   4  '∂Í®§ØxßŒ
               Top             =   1215
               Visible         =   0   'False
               Width           =   585
            End
            Begin VB.Shape shpDoorOverall 
               BackColor       =   &H00FFFFFF&
               BorderColor     =   &H00FFFFFF&
               BorderStyle     =   0  '≥z©˙
               DrawMode        =   9  'Not Mask Pen
               FillColor       =   &H000000FF&
               FillStyle       =   0  'πÍ§ﬂ
               Height          =   120
               Index           =   3
               Left            =   780
               Shape           =   4  '∂Í®§ØxßŒ
               Top             =   1095
               Visible         =   0   'False
               Width           =   585
            End
            Begin VB.Shape shpDoorOverall 
               BackColor       =   &H00FFFFFF&
               BorderColor     =   &H00FFFFFF&
               BorderStyle     =   0  '≥z©˙
               DrawMode        =   9  'Not Mask Pen
               FillColor       =   &H00FF00FF&
               FillStyle       =   0  'πÍ§ﬂ
               Height          =   630
               Index           =   2
               Left            =   645
               Shape           =   4  '∂Í®§ØxßŒ
               Top             =   1380
               Visible         =   0   'False
               Width           =   120
            End
            Begin VB.Shape shpDoorOverall 
               BackColor       =   &H00FFFFFF&
               BorderColor     =   &H00FFFFFF&
               BorderStyle     =   0  '≥z©˙
               DrawMode        =   9  'Not Mask Pen
               FillColor       =   &H000000FF&
               FillStyle       =   0  'πÍ§ﬂ
               Height          =   120
               Index           =   1
               Left            =   2070
               Shape           =   4  '∂Í®§ØxßŒ
               Top             =   2925
               Visible         =   0   'False
               Width           =   825
            End
            Begin VB.Shape shpDoorOverall 
               BackColor       =   &H00FFFFFF&
               BorderColor     =   &H00FFFFFF&
               BorderStyle     =   0  '≥z©˙
               DrawMode        =   9  'Not Mask Pen
               FillColor       =   &H000000FF&
               FillStyle       =   0  'πÍ§ﬂ
               Height          =   120
               Index           =   0
               Left            =   1365
               Shape           =   4  '∂Í®§ØxßŒ
               Top             =   2925
               Visible         =   0   'False
               Width           =   675
            End
         End
      End
   End
   Begin VB.Frame fraWaferMode 
      Caption         =   "[ ProcessMode ]"
      Height          =   1110
      Left            =   75
      TabIndex        =   11
      Top             =   1980
      Width           =   5055
      Begin VB.Label lblEQstate1 
         Caption         =   "[WaferSize]"
         Height          =   195
         Index           =   3
         Left            =   120
         TabIndex        =   12
         Top             =   345
         Width           =   1020
      End
      Begin VB.Label lblPeelST1 
         Caption         =   "[Lot ID 2]"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   26
         Top             =   1785
         Visible         =   0   'False
         Width           =   975
      End
      Begin VB.Label lblPeelST2 
         Height          =   465
         Index           =   1
         Left            =   1515
         TabIndex        =   25
         Top             =   1920
         Visible         =   0   'False
         Width           =   1575
      End
      Begin VB.Label lblPeelST1 
         Caption         =   "[Lot ID 1]"
         Height          =   360
         Index           =   0
         Left            =   120
         TabIndex        =   24
         Top             =   2010
         Visible         =   0   'False
         Width           =   975
      End
      Begin VB.Label lblPeelST2 
         Height          =   375
         Index           =   0
         Left            =   1530
         TabIndex        =   23
         Top             =   1650
         Visible         =   0   'False
         Width           =   1575
      End
      Begin VB.Label lblEQstate 
         Caption         =   "--------------------"
         Height          =   255
         Index           =   4
         Left            =   1500
         TabIndex        =   15
         Top             =   735
         Width           =   2460
      End
      Begin VB.Label lblEQstate1 
         Caption         =   "[ParameterID]"
         Height          =   195
         Index           =   4
         Left            =   120
         TabIndex        =   14
         Top             =   735
         Width           =   1230
      End
      Begin VB.Label lblEQstate 
         Caption         =   "-----"
         Height          =   255
         Index           =   3
         Left            =   1500
         TabIndex        =   13
         Top             =   345
         Width           =   1275
      End
   End
   Begin VB.Frame frmEQState 
      BeginProperty Font 
         Name            =   "MS PGothic"
         Size            =   9
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1935
      Left            =   0
      TabIndex        =   70
      Top             =   0
      Width           =   19020
      Begin VB.CommandButton cmdAllen 
         Caption         =   "Allen"
         Height          =   375
         Left            =   8280
         TabIndex        =   358
         Top             =   240
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.CommandButton cmdAlarmReset 
         Caption         =   "AlarmReset"
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   9.75
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   17340
         TabIndex        =   357
         Top             =   135
         Width           =   1575
      End
      Begin VB.CommandButton cmdBuzzerStop 
         Caption         =   "Buzzer Stop"
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   9.75
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   15765
         TabIndex        =   71
         Top             =   135
         Width           =   1575
      End
      Begin VB.CommandButton cmdSgnlRelease 
         Caption         =   "Signal Tower Release"
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   9.75
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   14190
         Style           =   1  'πœ§˘•~∆[
         TabIndex        =   72
         Top             =   135
         Width           =   1575
      End
      Begin VB.CommandButton cmdTapeOnOff 
         Caption         =   "Manual Tape Operation"
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   9.75
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   12615
         Style           =   1  'πœ§˘•~∆[
         TabIndex        =   73
         Top             =   135
         Width           =   1575
      End
      Begin VB.TextBox SetVaule 
         Height          =   285
         Left            =   6990
         TabIndex        =   309
         Text            =   "Vaule"
         Top             =   240
         Visible         =   0   'False
         Width           =   1005
      End
      Begin VB.TextBox Dpos 
         Height          =   285
         Left            =   5760
         TabIndex        =   308
         Text            =   "Dpos"
         Top             =   240
         Visible         =   0   'False
         Width           =   1005
      End
      Begin VB.CommandButton Command1 
         Caption         =   "Set"
         Height          =   285
         Left            =   9330
         TabIndex        =   307
         Top             =   270
         Visible         =   0   'False
         Width           =   945
      End
      Begin VB.CheckBox chkRdata 
         Caption         =   "View R-data"
         Height          =   255
         Left            =   5760
         TabIndex        =   306
         Top             =   510
         Visible         =   0   'False
         Width           =   1695
      End
      Begin VB.PictureBox Picture1 
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1620
         Left            =   70
         Picture         =   "frmMonitorMain.frx":B3269
         ScaleHeight     =   1560
         ScaleWidth      =   1965
         TabIndex        =   74
         Top             =   200
         Width           =   2025
      End
      Begin Threed.SSPanel pnlTime 
         Height          =   480
         Left            =   2100
         TabIndex        =   75
         Top             =   240
         Width           =   3465
         _Version        =   65536
         _ExtentX        =   6112
         _ExtentY        =   847
         _StockProps     =   15
         Caption         =   "0000/00/00 00:00:00"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelOuter      =   0
         BevelInner      =   1
      End
      Begin Threed.SSPanel pnlEQState 
         Height          =   1155
         Left            =   2160
         TabIndex        =   76
         Top             =   720
         Width           =   8235
         _Version        =   65536
         _ExtentX        =   14526
         _ExtentY        =   2037
         _StockProps     =   15
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelOuter      =   0
         BevelInner      =   1
         Begin VB.Label lblMonitor 
            Caption         =   "Label9"
            Height          =   195
            Index           =   2
            Left            =   5490
            TabIndex        =   312
            Top             =   750
            Visible         =   0   'False
            Width           =   2685
         End
         Begin VB.Label lblMonitor 
            Caption         =   "Label9"
            Height          =   195
            Index           =   1
            Left            =   5490
            TabIndex        =   311
            Top             =   420
            Visible         =   0   'False
            Width           =   2625
         End
         Begin VB.Label lblMonitor 
            Caption         =   "Label9"
            Height          =   195
            Index           =   0
            Left            =   5490
            TabIndex        =   310
            Top             =   90
            Visible         =   0   'False
            Width           =   2535
         End
         Begin VB.Label lblEQstate 
            Caption         =   "-----"
            Height          =   255
            Index           =   2
            Left            =   1650
            TabIndex        =   84
            Top             =   600
            Width           =   2355
         End
         Begin VB.Label lblEQstate 
            Caption         =   "-----"
            Height          =   255
            Index           =   1
            Left            =   1650
            TabIndex        =   83
            Top             =   360
            Width           =   2600
         End
         Begin VB.Label lblEQstate 
            Caption         =   "-----"
            Height          =   255
            Index           =   0
            Left            =   1650
            TabIndex        =   82
            Top             =   120
            Width           =   2350
         End
         Begin VB.Label lblEQstate1 
            Caption         =   "[Access Level]"
            Height          =   255
            Index           =   2
            Left            =   120
            TabIndex        =   81
            Top             =   600
            Width           =   1455
         End
         Begin VB.Label lblEQstate1 
            Caption         =   "[Mode]"
            Height          =   195
            Index           =   1
            Left            =   120
            TabIndex        =   80
            Top             =   360
            Width           =   1455
         End
         Begin VB.Label lblEQstate1 
            Caption         =   "[PLC]"
            Height          =   225
            Index           =   0
            Left            =   120
            TabIndex        =   79
            Top             =   120
            Width           =   1455
         End
         Begin VB.Label lblEQstate 
            Caption         =   "-----"
            Height          =   195
            Index           =   5
            Left            =   1650
            TabIndex        =   78
            Top             =   840
            Width           =   2625
         End
         Begin VB.Label lblEQstate1 
            Caption         =   "[Host Mode]"
            Height          =   195
            Index           =   5
            Left            =   120
            TabIndex        =   77
            Top             =   840
            Width           =   1230
         End
      End
      Begin Threed.SSPanel pnlMsg 
         Height          =   1155
         Left            =   10335
         TabIndex        =   85
         Top             =   720
         Width           =   8625
         _Version        =   65536
         _ExtentX        =   15214
         _ExtentY        =   2037
         _StockProps     =   15
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelOuter      =   0
         BevelInner      =   1
         Begin VB.Label lblMsgText 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  '≥z©˙
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   0
            Left            =   120
            TabIndex        =   89
            Top             =   120
            Width           =   8415
         End
         Begin VB.Label lblMsgText 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  '≥z©˙
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   1
            Left            =   120
            TabIndex        =   88
            Top             =   360
            Width           =   8415
         End
         Begin VB.Label lblMsgText 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  '≥z©˙
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   2
            Left            =   120
            TabIndex        =   87
            Top             =   600
            Width           =   8415
         End
         Begin VB.Label lblMsgText 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  '≥z©˙
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   3
            Left            =   120
            TabIndex        =   86
            Top             =   840
            Width           =   8415
         End
      End
   End
   Begin VB.Frame frmMonitor 
      Height          =   12030
      Left            =   5190
      TabIndex        =   0
      Top             =   1980
      Width           =   13860
      Begin VB.CommandButton cmdInspect 
         Caption         =   "Inspect"
         Height          =   570
         Left            =   120
         TabIndex        =   363
         Top             =   1755
         Width           =   1425
      End
      Begin Threed.SSPanel pnlStage 
         Height          =   2445
         Index           =   16
         Left            =   9555
         TabIndex        =   220
         Top             =   1770
         Width           =   2100
         _Version        =   65536
         _ExtentX        =   3704
         _ExtentY        =   4313
         _StockProps     =   15
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   9.75
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelOuter      =   0
         Outline         =   -1  'True
         Alignment       =   6
         Begin MonitorSystem.uiWfrGls uiWfrGls1 
            Height          =   915
            Index           =   6
            Left            =   570
            TabIndex        =   321
            Top             =   630
            Width           =   915
            _ExtentX        =   1614
            _ExtentY        =   1614
         End
         Begin VB.Label lblWaferID1 
            Caption         =   "WaferID"
            Height          =   255
            Index           =   16
            Left            =   120
            TabIndex        =   226
            Top             =   2445
            Visible         =   0   'False
            Width           =   1575
         End
         Begin VB.Label lblWaferID 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Height          =   255
            Index           =   16
            Left            =   90
            TabIndex        =   223
            Top             =   2715
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblSlot 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   6
            Left            =   60
            TabIndex        =   222
            Top             =   2070
            Width           =   495
         End
         Begin VB.Label lblState 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   6
            Left            =   555
            TabIndex        =   221
            Top             =   2070
            Width           =   1395
         End
         Begin VB.Label lblSlot1 
            Caption         =   "Slot   State"
            Height          =   255
            Index           =   6
            Left            =   195
            TabIndex        =   224
            Top             =   1845
            Width           =   1335
         End
         Begin VB.Label lblStageName 
            Alignment       =   2  '∏m§§πÔªÙ
            Caption         =   "Laser Hood"
            Height          =   330
            Index           =   6
            Left            =   60
            TabIndex        =   225
            Top             =   135
            Width           =   1890
         End
      End
      Begin VB.Frame frmPeeling 
         Caption         =   "[ Peeling ]"
         Height          =   1515
         Left            =   2910
         TabIndex        =   16
         Top             =   180
         Width           =   3870
         Begin MSComctlLib.ProgressBar pgbPeel 
            Height          =   240
            Left            =   105
            TabIndex        =   96
            Top             =   1020
            Width           =   3675
            _ExtentX        =   6482
            _ExtentY        =   423
            _Version        =   393216
            Appearance      =   1
            Scrolling       =   1
         End
         Begin VB.Label lblKpa 
            AutoSize        =   -1  'True
            BackStyle       =   0  '≥z©˙
            Caption         =   "M"
            Height          =   195
            Left            =   2400
            TabIndex        =   350
            Top             =   480
            Width           =   150
         End
         Begin VB.Label lblPeelCount1 
            AutoSize        =   -1  'True
            Caption         =   "Peel  tape length"
            Height          =   195
            Index           =   1
            Left            =   120
            TabIndex        =   343
            Top             =   480
            Width           =   1440
         End
         Begin VB.Label lblPeelCount2 
            Alignment       =   1  'æa•kπÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Caption         =   "0"
            Height          =   255
            Left            =   1680
            TabIndex        =   342
            Top             =   480
            Width           =   600
         End
         Begin VB.Shape Shape4 
            BorderWidth     =   2
            Height          =   2865
            Left            =   1740
            Shape           =   3  '∂ÍßŒ
            Top             =   1350
            Width           =   3330
         End
         Begin VB.Label lblPeelCount 
            Alignment       =   1  'æa•kπÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Caption         =   "0"
            Height          =   255
            Left            =   1680
            TabIndex        =   232
            Top             =   210
            Width           =   600
         End
         Begin VB.Label lblPeelCount1 
            AutoSize        =   -1  'True
            Caption         =   "Peel Count"
            Height          =   195
            Index           =   0
            Left            =   120
            TabIndex        =   231
            Top             =   210
            Width           =   960
         End
         Begin VB.Label Label2 
            Caption         =   "Processing"
            Height          =   240
            Left            =   120
            TabIndex        =   97
            Top             =   720
            Width           =   975
         End
         Begin VB.Label lblPeelingTmp 
            Alignment       =   1  'æa•kπÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Height          =   255
            Index           =   0
            Left            =   1950
            TabIndex        =   19
            Top             =   1845
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label lblPeelingTmp2 
            Caption         =   "ﬂC"
            Height          =   255
            Index           =   0
            Left            =   2835
            TabIndex        =   18
            Top             =   1905
            Visible         =   0   'False
            Width           =   495
         End
         Begin VB.Label lblPeelingTmp1 
            Caption         =   "IR Lamp Temperature"
            Height          =   255
            Left            =   60
            TabIndex        =   17
            Top             =   1905
            Visible         =   0   'False
            Width           =   1995
         End
      End
      Begin VB.Frame fraControlJobID 
         Caption         =   "[ LOT ID ]"
         Height          =   1515
         Left            =   150
         TabIndex        =   282
         Top             =   180
         Width           =   2745
         Begin VB.Label lblCJID1 
            Caption         =   "----------------"
            Height          =   240
            Left            =   30
            TabIndex        =   356
            Top             =   1230
            Visible         =   0   'False
            Width           =   1125
         End
         Begin VB.Label lblLOTID 
            Caption         =   "----------------"
            Height          =   240
            Index           =   2
            Left            =   690
            TabIndex        =   355
            Top             =   660
            Width           =   1905
         End
         Begin VB.Label lblLOTID 
            Caption         =   "----------------"
            Height          =   240
            Index           =   1
            Left            =   690
            TabIndex        =   354
            Top             =   390
            Width           =   1905
         End
         Begin VB.Label lbl4 
            Alignment       =   1  'æa•kπÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Caption         =   "0"
            Height          =   255
            Left            =   1470
            TabIndex        =   353
            Top             =   930
            Width           =   870
         End
         Begin VB.Label lbl3 
            Caption         =   "hr"
            Height          =   240
            Index           =   1
            Left            =   2400
            TabIndex        =   352
            Top             =   930
            Width           =   285
         End
         Begin VB.Label lbl3 
            Caption         =   "Peel Idle Time"
            Height          =   240
            Index           =   0
            Left            =   195
            TabIndex        =   351
            Top             =   930
            Width           =   1275
         End
         Begin VB.Label lblCJID2 
            Caption         =   "----------------"
            Height          =   240
            Left            =   1425
            TabIndex        =   285
            Top             =   1215
            Visible         =   0   'False
            Width           =   1125
         End
         Begin VB.Label lblLP2CJID 
            Caption         =   "LP2"
            Height          =   240
            Left            =   195
            TabIndex        =   284
            Top             =   660
            Width           =   645
         End
         Begin VB.Label lblLP1CJID 
            Caption         =   "LP1"
            Height          =   240
            Left            =   195
            TabIndex        =   283
            Top             =   375
            Width           =   705
         End
      End
      Begin VB.Frame Frame3 
         Caption         =   "[ Status ]"
         Height          =   1275
         Left            =   9585
         TabIndex        =   269
         Top             =   10500
         Width           =   4185
         Begin VB.Frame fraStatus 
            Caption         =   "GUP1"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   960
            Index           =   2
            Left            =   60
            TabIndex        =   276
            Top             =   240
            Width           =   2010
            Begin Threed.SSPanel pnlPortTransferState 
               Height          =   255
               Index           =   2
               Left            =   60
               TabIndex        =   277
               Top             =   240
               Width           =   1890
               _Version        =   65536
               _ExtentX        =   3334
               _ExtentY        =   450
               _StockProps     =   15
               Caption         =   "TRANSFER BLOCKED"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS PGothic"
                  Size            =   8.25
                  Charset         =   128
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               BevelOuter      =   1
            End
            Begin Threed.SSPanel pnlReserveState 
               Height          =   210
               Index           =   2
               Left            =   465
               TabIndex        =   278
               Top             =   495
               Width           =   1485
               _Version        =   65536
               _ExtentX        =   2619
               _ExtentY        =   370
               _StockProps     =   15
               Caption         =   "NOT RESERVED"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS PGothic"
                  Size            =   8.25
                  Charset         =   128
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               BevelOuter      =   1
            End
            Begin Threed.SSPanel pnlRFIDMode 
               Height          =   210
               Index           =   2
               Left            =   60
               TabIndex        =   279
               Top             =   705
               Width           =   405
               _Version        =   65536
               _ExtentX        =   714
               _ExtentY        =   370
               _StockProps     =   15
               Caption         =   "RFID"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS PGothic"
                  Size            =   8.25
                  Charset         =   128
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               BevelOuter      =   1
            End
            Begin Threed.SSPanel pnlAccessMode 
               Height          =   210
               Index           =   2
               Left            =   60
               TabIndex        =   280
               Top             =   495
               Width           =   405
               _Version        =   65536
               _ExtentX        =   714
               _ExtentY        =   370
               _StockProps     =   15
               Caption         =   "OHT"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS PGothic"
                  Size            =   8.25
                  Charset         =   128
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               BevelOuter      =   1
            End
            Begin Threed.SSPanel pnlRFIDReadState 
               Height          =   210
               Index           =   2
               Left            =   465
               TabIndex        =   281
               Top             =   705
               Width           =   1485
               _Version        =   65536
               _ExtentX        =   2619
               _ExtentY        =   370
               _StockProps     =   15
               Caption         =   "NOT READ"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS PGothic"
                  Size            =   8.25
                  Charset         =   128
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               BevelOuter      =   1
            End
         End
         Begin VB.Frame fraStatus 
            Caption         =   "GUP2"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   960
            Index           =   3
            Left            =   2115
            TabIndex        =   270
            Top             =   240
            Width           =   2010
            Begin Threed.SSPanel pnlPortTransferState 
               Height          =   255
               Index           =   3
               Left            =   60
               TabIndex        =   271
               Top             =   240
               Width           =   1890
               _Version        =   65536
               _ExtentX        =   3334
               _ExtentY        =   450
               _StockProps     =   15
               Caption         =   "TRANSFER BLOCKED"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS PGothic"
                  Size            =   8.25
                  Charset         =   128
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               BevelOuter      =   1
            End
            Begin Threed.SSPanel pnlReserveState 
               Height          =   210
               Index           =   3
               Left            =   465
               TabIndex        =   272
               Top             =   495
               Width           =   1485
               _Version        =   65536
               _ExtentX        =   2619
               _ExtentY        =   370
               _StockProps     =   15
               Caption         =   "NOT RESERVED"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS PGothic"
                  Size            =   8.25
                  Charset         =   128
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               BevelOuter      =   1
            End
            Begin Threed.SSPanel pnlRFIDMode 
               Height          =   210
               Index           =   3
               Left            =   60
               TabIndex        =   273
               Top             =   705
               Width           =   405
               _Version        =   65536
               _ExtentX        =   714
               _ExtentY        =   370
               _StockProps     =   15
               Caption         =   "RFID"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS PGothic"
                  Size            =   8.25
                  Charset         =   128
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               BevelOuter      =   1
            End
            Begin Threed.SSPanel pnlAccessMode 
               Height          =   210
               Index           =   3
               Left            =   60
               TabIndex        =   274
               Top             =   495
               Width           =   405
               _Version        =   65536
               _ExtentX        =   714
               _ExtentY        =   370
               _StockProps     =   15
               Caption         =   "OHT"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS PGothic"
                  Size            =   8.25
                  Charset         =   128
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               BevelOuter      =   1
            End
            Begin Threed.SSPanel pnlRFIDReadState 
               Height          =   210
               Index           =   3
               Left            =   480
               TabIndex        =   275
               Top             =   705
               Width           =   1470
               _Version        =   65536
               _ExtentX        =   2593
               _ExtentY        =   370
               _StockProps     =   15
               Caption         =   "NOT READ"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS PGothic"
                  Size            =   8.25
                  Charset         =   128
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               BevelOuter      =   1
            End
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "[ Status ]"
         Height          =   1275
         Left            =   3600
         TabIndex        =   256
         Top             =   10500
         Width           =   6000
         Begin VB.Frame fraStatus 
            Caption         =   "LP1"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   960
            Index           =   0
            Left            =   630
            TabIndex        =   263
            Top             =   240
            Width           =   2010
            Begin Threed.SSPanel pnlPortTransferState 
               Height          =   255
               Index           =   0
               Left            =   60
               TabIndex        =   264
               Top             =   240
               Width           =   1890
               _Version        =   65536
               _ExtentX        =   3334
               _ExtentY        =   450
               _StockProps     =   15
               Caption         =   "TRANSFER BLOCKED"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS PGothic"
                  Size            =   8.25
                  Charset         =   128
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               BevelOuter      =   1
            End
            Begin Threed.SSPanel pnlReserveState 
               Height          =   210
               Index           =   0
               Left            =   465
               TabIndex        =   265
               Top             =   495
               Width           =   1485
               _Version        =   65536
               _ExtentX        =   2619
               _ExtentY        =   370
               _StockProps     =   15
               Caption         =   "NOT RESERVED"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS PGothic"
                  Size            =   8.25
                  Charset         =   128
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               BevelOuter      =   1
            End
            Begin Threed.SSPanel pnlRFIDMode 
               Height          =   210
               Index           =   0
               Left            =   60
               TabIndex        =   266
               Top             =   705
               Width           =   405
               _Version        =   65536
               _ExtentX        =   714
               _ExtentY        =   370
               _StockProps     =   15
               Caption         =   "RFID"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS PGothic"
                  Size            =   8.25
                  Charset         =   128
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               BevelOuter      =   1
            End
            Begin Threed.SSPanel pnlAccessMode 
               Height          =   210
               Index           =   0
               Left            =   60
               TabIndex        =   267
               Top             =   495
               Width           =   405
               _Version        =   65536
               _ExtentX        =   714
               _ExtentY        =   370
               _StockProps     =   15
               Caption         =   "OHT"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS PGothic"
                  Size            =   8.25
                  Charset         =   128
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               BevelOuter      =   1
            End
            Begin Threed.SSPanel pnlRFIDReadState 
               Height          =   210
               Index           =   0
               Left            =   465
               TabIndex        =   268
               Top             =   705
               Width           =   1485
               _Version        =   65536
               _ExtentX        =   2619
               _ExtentY        =   370
               _StockProps     =   15
               Caption         =   "NOT READ"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS PGothic"
                  Size            =   8.25
                  Charset         =   128
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               BevelOuter      =   1
            End
         End
         Begin VB.Frame fraStatus 
            Caption         =   "LP2"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   960
            Index           =   1
            Left            =   3585
            TabIndex        =   257
            Top             =   240
            Width           =   2010
            Begin Threed.SSPanel pnlPortTransferState 
               Height          =   255
               Index           =   1
               Left            =   60
               TabIndex        =   258
               Top             =   240
               Width           =   1890
               _Version        =   65536
               _ExtentX        =   3334
               _ExtentY        =   450
               _StockProps     =   15
               Caption         =   "TRANSFER BLOCKED"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS PGothic"
                  Size            =   8.25
                  Charset         =   128
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               BevelOuter      =   1
            End
            Begin Threed.SSPanel pnlReserveState 
               Height          =   210
               Index           =   1
               Left            =   465
               TabIndex        =   259
               Top             =   495
               Width           =   1485
               _Version        =   65536
               _ExtentX        =   2619
               _ExtentY        =   370
               _StockProps     =   15
               Caption         =   "NOT RESERVED"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS PGothic"
                  Size            =   8.25
                  Charset         =   128
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               BevelOuter      =   1
            End
            Begin Threed.SSPanel pnlRFIDMode 
               Height          =   210
               Index           =   1
               Left            =   60
               TabIndex        =   260
               Top             =   705
               Width           =   405
               _Version        =   65536
               _ExtentX        =   714
               _ExtentY        =   370
               _StockProps     =   15
               Caption         =   "RFID"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS PGothic"
                  Size            =   8.25
                  Charset         =   128
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               BevelOuter      =   1
            End
            Begin Threed.SSPanel pnlAccessMode 
               Height          =   210
               Index           =   1
               Left            =   60
               TabIndex        =   261
               Top             =   495
               Width           =   405
               _Version        =   65536
               _ExtentX        =   714
               _ExtentY        =   370
               _StockProps     =   15
               Caption         =   "OHT"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS PGothic"
                  Size            =   8.25
                  Charset         =   128
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               BevelOuter      =   1
            End
            Begin Threed.SSPanel pnlRFIDReadState 
               Height          =   210
               Index           =   1
               Left            =   465
               TabIndex        =   262
               Top             =   705
               Width           =   1485
               _Version        =   65536
               _ExtentX        =   2619
               _ExtentY        =   370
               _StockProps     =   15
               Caption         =   "NOT READ"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS PGothic"
                  Size            =   8.25
                  Charset         =   128
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               BevelOuter      =   1
            End
         End
      End
      Begin VB.Frame fraIDReader 
         Caption         =   "[ ID Reader ]"
         Height          =   3495
         Left            =   105
         TabIndex        =   251
         Top             =   8475
         Width           =   3420
         Begin VB.PictureBox picReader 
            AutoRedraw      =   -1  'True
            BackColor       =   &H00FFFFFF&
            Height          =   1104
            Index           =   1
            Left            =   150
            Picture         =   "frmMonitorMain.frx":B4386
            ScaleHeight     =   70
            ScaleMode       =   3  'π≥Ø¿
            ScaleWidth      =   201
            TabIndex        =   289
            Top             =   2235
            Width           =   3072
         End
         Begin VB.PictureBox picReader 
            AutoRedraw      =   -1  'True
            BackColor       =   &H00FFFFFF&
            Height          =   1104
            Index           =   2
            Left            =   150
            Picture         =   "frmMonitorMain.frx":1107C8
            ScaleHeight     =   70
            ScaleMode       =   3  'π≥Ø¿
            ScaleWidth      =   201
            TabIndex        =   252
            Top             =   615
            Width           =   3072
         End
         Begin VB.Label lblReader 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Caption         =   "------------------"
            Height          =   255
            Index           =   1
            Left            =   990
            TabIndex        =   288
            Top             =   1875
            Width           =   2280
         End
         Begin VB.Label lblReader2 
            AutoSize        =   -1  'True
            Caption         =   "Wafer ID"
            Height          =   195
            Index           =   1
            Left            =   180
            TabIndex        =   287
            Top             =   1905
            Width           =   705
         End
         Begin VB.Label lblReaderResult 
            BackColor       =   &H000000FF&
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   20.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   1215
            Index           =   1
            Left            =   105
            TabIndex        =   286
            Top             =   2175
            Visible         =   0   'False
            Width           =   3180
         End
         Begin VB.Label lblReaderResult 
            BackColor       =   &H000000FF&
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   20.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   1215
            Index           =   2
            Left            =   105
            TabIndex        =   255
            Top             =   555
            Visible         =   0   'False
            Width           =   3180
         End
         Begin VB.Label lblReader2 
            AutoSize        =   -1  'True
            Caption         =   "Frame ID"
            Height          =   195
            Index           =   2
            Left            =   210
            TabIndex        =   254
            Top             =   285
            Width           =   750
         End
         Begin VB.Label lblReader 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Caption         =   "------------------"
            Height          =   255
            Index           =   2
            Left            =   1020
            TabIndex        =   253
            Top             =   255
            Width           =   2280
         End
      End
      Begin VB.Frame fraQRCode 
         Caption         =   "[ QR Reader ]"
         Height          =   2295
         Left            =   105
         TabIndex        =   246
         Top             =   6180
         Width           =   3420
         Begin VB.PictureBox picReader 
            AutoRedraw      =   -1  'True
            BackColor       =   &H00FFFFFF&
            Height          =   1560
            Index           =   0
            Left            =   585
            Picture         =   "frmMonitorMain.frx":16CC0A
            ScaleHeight     =   100
            ScaleMode       =   3  'π≥Ø¿
            ScaleWidth      =   141
            TabIndex        =   250
            Top             =   630
            Width           =   2175
         End
         Begin VB.Label lblReader1 
            AutoSize        =   -1  'True
            Caption         =   "QR Code"
            Height          =   195
            Index           =   1
            Left            =   180
            TabIndex        =   249
            Top             =   255
            Width           =   750
         End
         Begin VB.Label lblReader 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Caption         =   "------------------"
            Height          =   255
            Index           =   0
            Left            =   1035
            TabIndex        =   248
            Top             =   255
            Width           =   2280
         End
         Begin VB.Label lblReaderResult 
            BackColor       =   &H000000FF&
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   20.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   1665
            Index           =   0
            Left            =   540
            TabIndex        =   247
            Top             =   570
            Visible         =   0   'False
            Width           =   2265
         End
      End
      Begin VB.Frame frmLaser 
         Caption         =   "[ Laser ]"
         Height          =   1530
         Left            =   6840
         TabIndex        =   1
         Top             =   165
         Width           =   6930
         Begin MSComctlLib.ProgressBar ProgressBar1 
            Height          =   255
            Left            =   1230
            TabIndex        =   90
            Top             =   1200
            Width           =   5595
            _ExtentX        =   9869
            _ExtentY        =   450
            _Version        =   393216
            Appearance      =   1
            Scrolling       =   1
         End
         Begin VB.Label lblLaserWarning 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H000000FF&
            Caption         =   "The Frequency may cause laser damage!!"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9.75
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   930
            TabIndex        =   227
            Top             =   0
            Visible         =   0   'False
            Width           =   5430
         End
         Begin VB.Label lblInitialPower 
            Alignment       =   1  'æa•kπÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Caption         =   "-------"
            Height          =   255
            Left            =   1230
            TabIndex        =   110
            Top             =   375
            Width           =   855
         End
         Begin VB.Label lblInitialPower2 
            Caption         =   "W"
            Height          =   195
            Left            =   2175
            TabIndex        =   109
            Top             =   420
            Width           =   150
         End
         Begin VB.Label lblInitialPower1 
            AutoSize        =   -1  'True
            Caption         =   "Initial power"
            Height          =   195
            Left            =   160
            TabIndex        =   108
            Top             =   375
            Width           =   975
         End
         Begin VB.Label lblFilename1 
            Caption         =   "File name"
            Height          =   255
            Left            =   3435
            TabIndex        =   95
            Top             =   645
            Width           =   975
         End
         Begin VB.Label lbelExecTime1 
            Caption         =   "Exec time"
            Height          =   255
            Left            =   3435
            TabIndex        =   94
            Top             =   930
            Width           =   975
         End
         Begin VB.Label Label1 
            Caption         =   "Processing"
            Height          =   255
            Left            =   160
            TabIndex        =   93
            Top             =   1185
            Width           =   975
         End
         Begin VB.Label lblFilename 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Height          =   255
            Left            =   4470
            TabIndex        =   92
            Top             =   660
            Width           =   2340
         End
         Begin VB.Label lbelExecTime 
            Alignment       =   1  'æa•kπÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Height          =   255
            Left            =   4470
            TabIndex        =   91
            Top             =   945
            Width           =   855
         End
         Begin VB.Label lblFrequency 
            Alignment       =   1  'æa•kπÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Height          =   255
            Left            =   4470
            TabIndex        =   22
            Top             =   375
            Width           =   855
         End
         Begin VB.Label lblSpeed 
            Alignment       =   1  'æa•kπÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Height          =   255
            Left            =   1230
            TabIndex        =   2
            Top             =   930
            Width           =   855
         End
         Begin VB.Label lblFrequency2 
            Caption         =   "Hz"
            Height          =   195
            Left            =   5430
            TabIndex        =   21
            Top             =   390
            Width           =   210
         End
         Begin VB.Label lblFrequency1 
            Alignment       =   2  '∏m§§πÔªÙ
            Caption         =   "Frequency"
            Height          =   255
            Left            =   3390
            TabIndex        =   20
            Top             =   375
            Width           =   975
         End
         Begin VB.Label lblCurrent1 
            Caption         =   "Current"
            Height          =   255
            Left            =   160
            TabIndex        =   8
            Top             =   675
            Width           =   975
         End
         Begin VB.Label lblSpeed1 
            Caption         =   "Speed"
            Height          =   255
            Left            =   160
            TabIndex        =   7
            Top             =   945
            Width           =   975
         End
         Begin VB.Label lblCurrent2 
            Caption         =   "A"
            Height          =   195
            Left            =   2175
            TabIndex        =   6
            Top             =   690
            Width           =   120
         End
         Begin VB.Label lblSpeed2 
            Caption         =   "mm/sec"
            Height          =   195
            Left            =   2175
            TabIndex        =   5
            Top             =   960
            Width           =   705
         End
         Begin VB.Label lbelExecTime2 
            Caption         =   "sec"
            Height          =   195
            Left            =   5445
            TabIndex        =   4
            Top             =   945
            Width           =   300
         End
         Begin VB.Label lblCurrent 
            Alignment       =   1  'æa•kπÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Height          =   255
            Left            =   1230
            TabIndex        =   3
            Top             =   660
            Width           =   855
         End
      End
      Begin Threed.SSPanel pnlStage 
         Height          =   1605
         Index           =   8
         Left            =   3585
         TabIndex        =   160
         Top             =   6315
         Width           =   2115
         _Version        =   65536
         _ExtentX        =   3731
         _ExtentY        =   2831
         _StockProps     =   15
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   9.75
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelOuter      =   0
         Outline         =   -1  'True
         Alignment       =   6
         Begin VB.Label lblState 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   0
            Left            =   555
            TabIndex        =   161
            Top             =   1290
            Width           =   1500
         End
         Begin VB.Label lblSlot 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   0
            Left            =   60
            TabIndex        =   164
            Top             =   1290
            Width           =   495
         End
         Begin VB.Label lblSlot1 
            Caption         =   "Slot   State"
            Height          =   255
            Index           =   0
            Left            =   180
            TabIndex        =   166
            Top             =   1065
            Width           =   1335
         End
         Begin VB.Label lblStageName 
            Alignment       =   2  '∏m§§πÔªÙ
            Caption         =   "Frame Loader1 (Upper)"
            Height          =   525
            Index           =   0
            Left            =   105
            TabIndex        =   162
            Top             =   60
            Width           =   1335
         End
         Begin VB.Label lblWaferID 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Height          =   255
            Index           =   8
            Left            =   90
            TabIndex        =   165
            Top             =   2235
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblWaferID1 
            Caption         =   "WaferID"
            Height          =   255
            Index           =   8
            Left            =   120
            TabIndex        =   163
            Top             =   1965
            Visible         =   0   'False
            Width           =   1575
         End
      End
      Begin Threed.SSPanel pnlLP1 
         Height          =   1755
         Left            =   3585
         TabIndex        =   61
         Top             =   8640
         Width           =   3090
         _Version        =   65536
         _ExtentX        =   5450
         _ExtentY        =   3096
         _StockProps     =   15
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   9.75
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelOuter      =   0
         Outline         =   -1  'True
         Alignment       =   6
         Begin VB.PictureBox picCasette 
            Appearance      =   0  '•≠≠±
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BorderStyle     =   0  '®S¶≥ÆÿΩu
            ForeColor       =   &H80000008&
            Height          =   450
            Index           =   0
            Left            =   1140
            Picture         =   "frmMonitorMain.frx":1C904C
            ScaleHeight     =   450
            ScaleWidth      =   960
            TabIndex        =   62
            Top             =   450
            Visible         =   0   'False
            Width           =   960
         End
         Begin VB.Label lblCID 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Height          =   255
            Index           =   0
            Left            =   855
            TabIndex        =   69
            Top             =   1440
            Width           =   1500
         End
         Begin VB.Label lblSlotInfo2 
            Alignment       =   2  '∏m§§πÔªÙ
            Appearance      =   0  '•≠≠±
            BackColor       =   &H80000005&
            BorderStyle     =   1  '≥ÊΩu©T©w
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   0
            Left            =   1005
            TabIndex        =   68
            Top             =   1125
            Width           =   1215
         End
         Begin VB.Label lblLUPCover2 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Height          =   255
            Index           =   0
            Left            =   1395
            TabIndex        =   67
            Top             =   105
            Width           =   975
         End
         Begin VB.Label lblSlotInfo1 
            Alignment       =   2  '∏m§§πÔªÙ
            Appearance      =   0  '•≠≠±
            BackColor       =   &H80000005&
            BorderStyle     =   1  '≥ÊΩu©T©w
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   0
            Left            =   1005
            TabIndex        =   66
            Top             =   885
            Width           =   1215
         End
         Begin VB.Label lblLUPCover 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Height          =   255
            Index           =   1
            Left            =   735
            TabIndex        =   65
            Top             =   1800
            Width           =   975
         End
         Begin VB.Label lblLUP 
            Alignment       =   2  '∏m§§πÔªÙ
            Caption         =   "LP1"
            Height          =   255
            Index           =   0
            Left            =   600
            TabIndex        =   64
            Top             =   120
            Width           =   735
         End
         Begin VB.Label lblLUPCover1 
            Caption         =   "Cover"
            Height          =   255
            Index           =   1
            Left            =   135
            TabIndex        =   63
            Top             =   1800
            Width           =   615
         End
         Begin VB.Shape shpCasPosition 
            BackStyle       =   1  '§£≥z©˙
            Height          =   1035
            Index           =   0
            Left            =   855
            Top             =   405
            Width           =   1500
         End
      End
      Begin Threed.SSPanel pnlLP2 
         Height          =   1755
         Left            =   6720
         TabIndex        =   52
         Top             =   8640
         Width           =   2865
         _Version        =   65536
         _ExtentX        =   5054
         _ExtentY        =   3096
         _StockProps     =   15
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   9.75
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelOuter      =   0
         Outline         =   -1  'True
         Alignment       =   6
         Begin VB.PictureBox picCasette 
            Appearance      =   0  '•≠≠±
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BorderStyle     =   0  '®S¶≥ÆÿΩu
            ForeColor       =   &H80000008&
            Height          =   450
            Index           =   1
            Left            =   1035
            Picture         =   "frmMonitorMain.frx":1CA70E
            ScaleHeight     =   450
            ScaleWidth      =   960
            TabIndex        =   53
            Top             =   450
            Visible         =   0   'False
            Width           =   960
         End
         Begin VB.Label lblLUPCover1 
            Caption         =   "Cover"
            Height          =   255
            Index           =   0
            Left            =   135
            TabIndex        =   60
            Top             =   1890
            Width           =   615
         End
         Begin VB.Label lblLUP 
            Alignment       =   2  '∏m§§πÔªÙ
            Caption         =   "LP2"
            Height          =   255
            Index           =   1
            Left            =   510
            TabIndex        =   59
            Top             =   120
            Width           =   735
         End
         Begin VB.Label lblLUPCover 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Height          =   255
            Index           =   0
            Left            =   735
            TabIndex        =   58
            Top             =   1890
            Width           =   975
         End
         Begin VB.Label lblSlotInfo1 
            Alignment       =   2  '∏m§§πÔªÙ
            Appearance      =   0  '•≠≠±
            BackColor       =   &H80000005&
            BorderStyle     =   1  '≥ÊΩu©T©w
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   1
            Left            =   915
            TabIndex        =   57
            Top             =   885
            Width           =   1215
         End
         Begin VB.Label lblLUPCover2 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Height          =   255
            Index           =   1
            Left            =   1305
            TabIndex        =   56
            Top             =   105
            Width           =   975
         End
         Begin VB.Label lblSlotInfo2 
            Alignment       =   2  '∏m§§πÔªÙ
            Appearance      =   0  '•≠≠±
            BackColor       =   &H80000005&
            BorderStyle     =   1  '≥ÊΩu©T©w
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   1
            Left            =   915
            TabIndex        =   55
            Top             =   1125
            Width           =   1215
         End
         Begin VB.Label lblCID 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Height          =   255
            Index           =   1
            Left            =   765
            TabIndex        =   54
            Top             =   1440
            Width           =   1500
         End
         Begin VB.Shape shpCasPosition 
            BackStyle       =   1  '§£≥z©˙
            Height          =   1035
            Index           =   1
            Left            =   765
            Top             =   405
            Width           =   1500
         End
      End
      Begin Threed.SSPanel pnlUP1 
         Height          =   1755
         Left            =   9615
         TabIndex        =   43
         Top             =   8655
         Width           =   2055
         _Version        =   65536
         _ExtentX        =   3625
         _ExtentY        =   3096
         _StockProps     =   15
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   9.75
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelOuter      =   0
         Outline         =   -1  'True
         Alignment       =   6
         Begin VB.PictureBox picCasette 
            Appearance      =   0  '•≠≠±
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BorderStyle     =   0  '®S¶≥ÆÿΩu
            ForeColor       =   &H80000008&
            Height          =   450
            Index           =   2
            Left            =   555
            Picture         =   "frmMonitorMain.frx":1CBDD0
            ScaleHeight     =   450
            ScaleWidth      =   960
            TabIndex        =   44
            Top             =   450
            Visible         =   0   'False
            Width           =   960
         End
         Begin VB.Label lblLUP 
            Alignment       =   2  '∏m§§πÔªÙ
            Caption         =   "GUP1"
            Height          =   255
            Index           =   2
            Left            =   30
            TabIndex        =   50
            Top             =   120
            Width           =   735
         End
         Begin VB.Label lblLUPCover 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Height          =   255
            Index           =   3
            Left            =   735
            TabIndex        =   49
            Top             =   1815
            Visible         =   0   'False
            Width           =   975
         End
         Begin VB.Label lblSlotInfo1 
            Alignment       =   2  '∏m§§πÔªÙ
            Appearance      =   0  '•≠≠±
            BackColor       =   &H80000005&
            BorderStyle     =   1  '≥ÊΩu©T©w
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   2
            Left            =   435
            TabIndex        =   48
            Top             =   885
            Width           =   1215
         End
         Begin VB.Label lblLUPCover2 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Height          =   255
            Index           =   2
            Left            =   825
            TabIndex        =   47
            Top             =   105
            Width           =   975
         End
         Begin VB.Label lblSlotInfo2 
            Alignment       =   2  '∏m§§πÔªÙ
            Appearance      =   0  '•≠≠±
            BackColor       =   &H80000005&
            BorderStyle     =   1  '≥ÊΩu©T©w
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   2
            Left            =   435
            TabIndex        =   46
            Top             =   1125
            Width           =   1215
         End
         Begin VB.Label lblCID 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Height          =   255
            Index           =   2
            Left            =   285
            TabIndex        =   45
            Top             =   1440
            Width           =   1500
         End
         Begin VB.Shape shpCasPosition 
            BackStyle       =   1  '§£≥z©˙
            Height          =   1035
            Index           =   2
            Left            =   285
            Top             =   405
            Width           =   1500
         End
         Begin VB.Label lblLUPCover1 
            Caption         =   "Cover"
            Height          =   255
            Index           =   3
            Left            =   135
            TabIndex        =   51
            Top             =   1860
            Visible         =   0   'False
            Width           =   615
         End
      End
      Begin Threed.SSPanel pnlUP2 
         Height          =   1755
         Left            =   11715
         TabIndex        =   34
         Top             =   8655
         Width           =   2055
         _Version        =   65536
         _ExtentX        =   3625
         _ExtentY        =   3096
         _StockProps     =   15
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   9.75
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelOuter      =   0
         Outline         =   -1  'True
         Alignment       =   6
         Begin VB.PictureBox picCasette 
            Appearance      =   0  '•≠≠±
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BorderStyle     =   0  '®S¶≥ÆÿΩu
            ForeColor       =   &H80000008&
            Height          =   450
            Index           =   3
            Left            =   555
            Picture         =   "frmMonitorMain.frx":1CD492
            ScaleHeight     =   450
            ScaleWidth      =   960
            TabIndex        =   35
            Top             =   450
            Visible         =   0   'False
            Width           =   960
         End
         Begin VB.Label lblLUP 
            Alignment       =   2  '∏m§§πÔªÙ
            Caption         =   "GUP2"
            Height          =   255
            Index           =   3
            Left            =   30
            TabIndex        =   41
            Top             =   120
            Width           =   735
         End
         Begin VB.Label lblLUPCover 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Height          =   255
            Index           =   2
            Left            =   735
            TabIndex        =   40
            Top             =   1860
            Visible         =   0   'False
            Width           =   975
         End
         Begin VB.Label lblSlotInfo1 
            Alignment       =   2  '∏m§§πÔªÙ
            Appearance      =   0  '•≠≠±
            BackColor       =   &H80000005&
            BorderStyle     =   1  '≥ÊΩu©T©w
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   3
            Left            =   435
            TabIndex        =   39
            Top             =   885
            Width           =   1215
         End
         Begin VB.Label lblLUPCover2 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Height          =   255
            Index           =   3
            Left            =   825
            TabIndex        =   38
            Top             =   105
            Width           =   975
         End
         Begin VB.Label lblSlotInfo2 
            Alignment       =   2  '∏m§§πÔªÙ
            Appearance      =   0  '•≠≠±
            BackColor       =   &H80000005&
            BorderStyle     =   1  '≥ÊΩu©T©w
            ForeColor       =   &H80000008&
            Height          =   255
            Index           =   3
            Left            =   435
            TabIndex        =   37
            Top             =   1125
            Width           =   1215
         End
         Begin VB.Label lblCID 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Height          =   255
            Index           =   3
            Left            =   285
            TabIndex        =   36
            Top             =   1425
            Width           =   1500
         End
         Begin VB.Shape shpCasPosition 
            BackStyle       =   1  '§£≥z©˙
            Height          =   1035
            Index           =   3
            Left            =   285
            Top             =   405
            Width           =   1500
         End
         Begin VB.Label lblLUPCover1 
            Caption         =   "Cover"
            Height          =   255
            Index           =   2
            Left            =   135
            TabIndex        =   42
            Top             =   1860
            Visible         =   0   'False
            Width           =   615
         End
      End
      Begin Threed.SSPanel pnlStage 
         Height          =   2010
         Index           =   0
         Left            =   3585
         TabIndex        =   27
         Top             =   4260
         Width           =   3975
         _Version        =   65536
         _ExtentX        =   7011
         _ExtentY        =   3545
         _StockProps     =   15
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   9.75
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelOuter      =   0
         Outline         =   -1  'True
         Alignment       =   6
         Begin MonitorSystem.uiWfrGls uiWfrGls1 
            Height          =   915
            Index           =   2
            Left            =   1500
            TabIndex        =   317
            Top             =   570
            Width           =   915
            _ExtentX        =   1614
            _ExtentY        =   1614
         End
         Begin VB.Shape Shape3 
            BorderWidth     =   2
            Height          =   2865
            Left            =   1020
            Shape           =   3  '∂ÍßŒ
            Top             =   -2700
            Width           =   3330
         End
         Begin VB.Label lblState 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   2
            Left            =   630
            TabIndex        =   28
            Top             =   1620
            Width           =   3300
         End
         Begin VB.Label lblSlot 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   2
            Left            =   135
            TabIndex        =   29
            Top             =   1620
            Width           =   495
         End
         Begin VB.Label lblWaferID 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Height          =   255
            Index           =   0
            Left            =   90
            TabIndex        =   30
            Top             =   2415
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblSlot1 
            Caption         =   "Slot   State"
            Height          =   255
            Index           =   2
            Left            =   240
            TabIndex        =   32
            Top             =   1395
            Width           =   1335
         End
         Begin VB.Label lblStageName 
            Alignment       =   2  '∏m§§πÔªÙ
            Caption         =   "Transfer Robot"
            Height          =   330
            Index           =   2
            Left            =   90
            TabIndex        =   33
            Top             =   285
            Width           =   3615
         End
         Begin VB.Label lblWaferID1 
            Caption         =   "WaferID"
            Height          =   255
            Index           =   0
            Left            =   120
            TabIndex        =   31
            Top             =   2145
            Visible         =   0   'False
            Width           =   1575
         End
      End
      Begin Threed.SSPanel pnlStage 
         Height          =   2010
         Index           =   1
         Left            =   7635
         TabIndex        =   111
         Top             =   4260
         Width           =   3255
         _Version        =   65536
         _ExtentX        =   5741
         _ExtentY        =   3545
         _StockProps     =   15
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   9.75
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelOuter      =   0
         Outline         =   -1  'True
         Alignment       =   6
         Begin VB.Frame fraALOffset 
            Caption         =   "Offset"
            Height          =   1230
            Left            =   1290
            TabIndex        =   233
            Top             =   345
            Width           =   1920
            Begin VB.Label Label12 
               AutoSize        =   -1  'True
               Caption         =   "deg"
               Height          =   195
               Left            =   1455
               TabIndex        =   362
               Top             =   825
               Width           =   285
            End
            Begin VB.Label Label10 
               Caption         =   "Angle"
               Height          =   255
               Left            =   120
               TabIndex        =   360
               Top             =   810
               Width           =   495
            End
            Begin VB.Label ALAngle 
               Alignment       =   1  'æa•kπÔªÙ
               BackColor       =   &H00FFFFFF&
               BorderStyle     =   1  '≥ÊΩu©T©w
               Caption         =   "-9.99"
               Height          =   255
               Left            =   660
               TabIndex        =   359
               Top             =   795
               Width           =   750
            End
            Begin VB.Label lblALOffsetY2 
               AutoSize        =   -1  'True
               Caption         =   "mm"
               Height          =   195
               Left            =   1450
               TabIndex        =   239
               Top             =   555
               Width           =   300
            End
            Begin VB.Label lblALOffsetY 
               Alignment       =   1  'æa•kπÔªÙ
               BackColor       =   &H00FFFFFF&
               BorderStyle     =   1  '≥ÊΩu©T©w
               Caption         =   "-9.99"
               Height          =   255
               Left            =   660
               TabIndex        =   238
               Top             =   525
               Width           =   765
            End
            Begin VB.Label lblALOffsetX2 
               AutoSize        =   -1  'True
               Caption         =   "mm"
               Height          =   195
               Left            =   1450
               TabIndex        =   237
               Top             =   255
               Width           =   300
            End
            Begin VB.Label lblALOffsetX 
               Alignment       =   1  'æa•kπÔªÙ
               BackColor       =   &H00FFFFFF&
               BorderStyle     =   1  '≥ÊΩu©T©w
               Caption         =   "-9.99"
               Height          =   255
               Left            =   660
               TabIndex        =   236
               Top             =   255
               Width           =   750
            End
            Begin VB.Label lblALOffsetY1 
               AutoSize        =   -1  'True
               Caption         =   "Y"
               Height          =   195
               Left            =   480
               TabIndex        =   235
               Top             =   555
               Width           =   120
            End
            Begin VB.Label lblALOffsetX1 
               AutoSize        =   -1  'True
               Caption         =   "X"
               Height          =   195
               Left            =   480
               TabIndex        =   234
               Top             =   255
               Width           =   120
            End
         End
         Begin MonitorSystem.uiWfrGls uiWfrGls1 
            Height          =   915
            Index           =   3
            Left            =   240
            TabIndex        =   318
            Top             =   420
            Width           =   915
            _ExtentX        =   1614
            _ExtentY        =   1614
         End
         Begin VB.Label lblWaferID 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Height          =   255
            Index           =   1
            Left            =   90
            TabIndex        =   116
            Top             =   2670
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblSlot 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   3
            Left            =   105
            TabIndex        =   115
            Top             =   1605
            Width           =   495
         End
         Begin VB.Label lblWaferID1 
            Caption         =   "WaferID"
            Height          =   255
            Index           =   1
            Left            =   120
            TabIndex        =   114
            Top             =   2400
            Visible         =   0   'False
            Width           =   1575
         End
         Begin VB.Label lblStageName 
            Alignment       =   2  '∏m§§πÔªÙ
            Caption         =   "Alignment Stage"
            Height          =   360
            Index           =   3
            Left            =   120
            TabIndex        =   113
            Top             =   105
            Width           =   1935
         End
         Begin VB.Label lblState 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   3
            Left            =   600
            TabIndex        =   112
            Top             =   1605
            Width           =   2550
         End
         Begin VB.Label lblSlot1 
            Caption         =   "Slot   State"
            Height          =   255
            Index           =   3
            Left            =   240
            TabIndex        =   117
            Top             =   1380
            Width           =   1335
         End
      End
      Begin Threed.SSPanel pnlStage 
         Height          =   2415
         Index           =   3
         Left            =   3120
         TabIndex        =   125
         Top             =   1785
         Width           =   3165
         _Version        =   65536
         _ExtentX        =   5583
         _ExtentY        =   4260
         _StockProps     =   15
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   9.75
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelOuter      =   0
         Outline         =   -1  'True
         Alignment       =   6
         Begin MonitorSystem.uiWfrGls uiWfrGls1 
            Height          =   915
            Index           =   5
            Left            =   2040
            TabIndex        =   320
            Top             =   750
            Width           =   915
            _ExtentX        =   1614
            _ExtentY        =   1614
         End
         Begin VB.Label Maxinum 
            Caption         =   "Max"
            Height          =   195
            Left            =   60
            TabIndex        =   338
            Top             =   600
            Width           =   375
         End
         Begin VB.Label lblPeelTorque 
            Caption         =   "Torque"
            Height          =   255
            Left            =   60
            TabIndex        =   337
            Top             =   350
            Width           =   660
         End
         Begin VB.Label lblPres 
            Alignment       =   1  'æa•kπÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Caption         =   "-100.0"
            Height          =   255
            Index           =   7
            Left            =   630
            TabIndex        =   333
            Top             =   600
            Width           =   735
         End
         Begin VB.Label lblPres 
            Alignment       =   1  'æa•kπÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Caption         =   "-100.0"
            Height          =   255
            Index           =   6
            Left            =   700
            TabIndex        =   332
            Top             =   350
            Width           =   735
         End
         Begin VB.Label lblPres 
            Alignment       =   1  'æa•kπÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Caption         =   "-100.0"
            Height          =   255
            Index           =   5
            Left            =   630
            TabIndex        =   302
            Top             =   1350
            Width           =   735
         End
         Begin VB.Label lblPres 
            Alignment       =   1  'æa•kπÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Caption         =   "-100.0"
            Height          =   255
            Index           =   4
            Left            =   630
            TabIndex        =   301
            Top             =   1100
            Width           =   735
         End
         Begin VB.Label lblWaferPress2 
            Caption         =   "Wafer"
            Height          =   240
            Index           =   0
            Left            =   60
            TabIndex        =   300
            Top             =   850
            Width           =   540
         End
         Begin VB.Label lblTapePress2 
            Caption         =   "Tape"
            Height          =   240
            Index           =   0
            Left            =   60
            TabIndex        =   299
            Top             =   1100
            Width           =   540
         End
         Begin VB.Label lblFramePress2 
            Caption         =   "Frame"
            Height          =   240
            Index           =   0
            Left            =   60
            TabIndex        =   298
            Top             =   1350
            Width           =   540
         End
         Begin VB.Label lblState 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   5
            Left            =   555
            TabIndex        =   126
            Top             =   2070
            Width           =   2295
         End
         Begin VB.Label lblPres 
            Alignment       =   1  'æa•kπÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Caption         =   "-100.0"
            Height          =   255
            Index           =   3
            Left            =   630
            TabIndex        =   188
            Top             =   850
            Width           =   735
         End
         Begin VB.Label lblTTID 
            BorderStyle     =   1  '≥ÊΩu©T©w
            Caption         =   "TT-2"
            ForeColor       =   &H80000007&
            Height          =   255
            Index           =   1
            Left            =   2205
            TabIndex        =   190
            Top             =   285
            Width           =   495
         End
         Begin VB.Label lblWaferID 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Height          =   255
            Index           =   3
            Left            =   90
            TabIndex        =   130
            Top             =   2505
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblSlot 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   5
            Left            =   60
            TabIndex        =   129
            Top             =   2070
            Width           =   495
         End
         Begin VB.Label lblWaferID1 
            Caption         =   "WaferID"
            Height          =   255
            Index           =   3
            Left            =   120
            TabIndex        =   128
            Top             =   2505
            Visible         =   0   'False
            Width           =   1575
         End
         Begin VB.Label lblStageName 
            Alignment       =   2  '∏m§§πÔªÙ
            Caption         =   "Peeling Position"
            Height          =   240
            Index           =   5
            Left            =   135
            TabIndex        =   127
            Top             =   75
            Width           =   1710
         End
         Begin VB.Label lblSlot1 
            Caption         =   "Slot   State"
            Height          =   255
            Index           =   5
            Left            =   165
            TabIndex        =   131
            Top             =   1845
            Width           =   1335
         End
         Begin VB.Label Label4 
            Caption         =   "kPa"
            Height          =   195
            Left            =   1425
            TabIndex        =   303
            Top             =   960
            Width           =   345
         End
         Begin VB.Label Label5 
            Caption         =   "kPa"
            Height          =   195
            Left            =   1425
            TabIndex        =   304
            Top             =   1215
            Width           =   345
         End
         Begin VB.Label Label6 
            Caption         =   "kPa"
            Height          =   195
            Left            =   1425
            TabIndex        =   305
            Top             =   1515
            Width           =   345
         End
         Begin VB.Shape Shape2 
            BorderWidth     =   2
            Height          =   2865
            Left            =   1515
            Shape           =   3  '∂ÍßŒ
            Top             =   -240
            Width           =   3330
         End
      End
      Begin Threed.SSPanel pnlStage 
         Height          =   2415
         Index           =   2
         Left            =   6330
         TabIndex        =   118
         Top             =   1785
         Width           =   3135
         _Version        =   65536
         _ExtentX        =   5530
         _ExtentY        =   4260
         _StockProps     =   15
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   9.75
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelOuter      =   0
         Outline         =   -1  'True
         Alignment       =   6
         Begin VB.TextBox Text2 
            Alignment       =   1  'æa•kπÔªÙ
            Height          =   225
            Left            =   1920
            TabIndex        =   348
            Text            =   "0"
            Top             =   1800
            Width           =   735
         End
         Begin VB.TextBox Text1 
            Alignment       =   1  'æa•kπÔªÙ
            Height          =   285
            Left            =   1920
            TabIndex        =   347
            Text            =   "0"
            Top             =   1560
            Width           =   735
         End
         Begin MonitorSystem.uiWfrGls uiWfrGls1 
            Height          =   915
            Index           =   4
            Left            =   120
            TabIndex        =   319
            Top             =   780
            Width           =   915
            _ExtentX        =   1614
            _ExtentY        =   1614
         End
         Begin VB.Label lblTapePress1 
            Caption         =   "Power"
            Height          =   240
            Index           =   3
            Left            =   1320
            TabIndex        =   349
            Top             =   1770
            Width           =   510
         End
         Begin VB.Label lblTapePress1 
            Caption         =   "W"
            Height          =   240
            Index           =   2
            Left            =   2730
            TabIndex        =   346
            Top             =   1830
            Width           =   180
         End
         Begin VB.Label Label3 
            Caption         =   "A"
            Height          =   165
            Index           =   1
            Left            =   2730
            TabIndex        =   345
            Top             =   1620
            Width           =   165
         End
         Begin VB.Label lblTapePress1 
            Caption         =   "Offset"
            Height          =   240
            Index           =   1
            Left            =   1320
            TabIndex        =   344
            Top             =   1560
            Width           =   960
         End
         Begin VB.Label Label8 
            Caption         =   "kPa"
            Height          =   195
            Left            =   2730
            TabIndex        =   297
            Top             =   750
            Width           =   345
         End
         Begin VB.Label Label7 
            Caption         =   "kPa"
            Height          =   195
            Left            =   2730
            TabIndex        =   296
            Top             =   1050
            Width           =   345
         End
         Begin VB.Label lblFramePress1 
            Caption         =   "Frame"
            Height          =   240
            Left            =   1350
            TabIndex        =   295
            Top             =   1290
            Width           =   540
         End
         Begin VB.Label lblTapePress1 
            Caption         =   "Tape"
            Height          =   240
            Index           =   0
            Left            =   1320
            TabIndex        =   294
            Top             =   1020
            Width           =   420
         End
         Begin VB.Label lblWaferPress1 
            Caption         =   "Wafer"
            Height          =   240
            Left            =   1350
            TabIndex        =   293
            Top             =   750
            Width           =   480
         End
         Begin VB.Label Label3 
            Caption         =   "kPa"
            Height          =   195
            Index           =   0
            Left            =   2730
            TabIndex        =   292
            Top             =   1350
            Width           =   345
         End
         Begin VB.Label lblPres 
            Alignment       =   1  'æa•kπÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Caption         =   "-100.0"
            Height          =   255
            Index           =   1
            Left            =   1920
            TabIndex        =   291
            Top             =   990
            Width           =   735
         End
         Begin VB.Label lblPres 
            Alignment       =   1  'æa•kπÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Caption         =   "-100.0"
            Height          =   255
            Index           =   2
            Left            =   1920
            TabIndex        =   290
            Top             =   1320
            Width           =   735
         End
         Begin VB.Label lblLaserONOFF 
            Alignment       =   2  '∏m§§πÔªÙ
            Appearance      =   0  '•≠≠±
            BackColor       =   &H00FF00FF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Caption         =   "Laser ON"
            ForeColor       =   &H80000008&
            Height          =   255
            Left            =   1845
            TabIndex        =   230
            Top             =   375
            Width           =   1050
         End
         Begin VB.Label lblState 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   4
            Left            =   540
            TabIndex        =   124
            Top             =   2070
            Width           =   2295
         End
         Begin VB.Label lblPres 
            Alignment       =   1  'æa•kπÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Caption         =   "-100.0"
            Height          =   255
            Index           =   0
            Left            =   1920
            TabIndex        =   189
            Top             =   720
            Width           =   735
         End
         Begin VB.Label lblTTID 
            BorderStyle     =   1  '≥ÊΩu©T©w
            Caption         =   "TT-1"
            ForeColor       =   &H80000007&
            Height          =   255
            Index           =   0
            Left            =   360
            TabIndex        =   191
            Top             =   285
            Width           =   495
         End
         Begin VB.Label lblStageName 
            Alignment       =   2  '∏m§§πÔªÙ
            Caption         =   "Laser Position"
            Height          =   330
            Index           =   4
            Left            =   1245
            TabIndex        =   123
            Top             =   90
            Width           =   1680
         End
         Begin VB.Label lblWaferID1 
            Caption         =   "WaferID"
            Height          =   255
            Index           =   2
            Left            =   1410
            TabIndex        =   122
            Top             =   2415
            Visible         =   0   'False
            Width           =   1575
         End
         Begin VB.Label lblSlot 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   4
            Left            =   60
            TabIndex        =   121
            Top             =   2070
            Width           =   495
         End
         Begin VB.Label lblWaferID 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Height          =   255
            Index           =   2
            Left            =   1380
            TabIndex        =   120
            Top             =   2490
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblSlot1 
            Caption         =   "Slot   State"
            Height          =   255
            Index           =   4
            Left            =   165
            TabIndex        =   119
            Top             =   1845
            Width           =   1335
         End
         Begin VB.Label lblPress 
            Caption         =   "Press."
            Height          =   255
            Index           =   0
            Left            =   1065
            TabIndex        =   229
            Top             =   510
            Visible         =   0   'False
            Width           =   630
         End
         Begin VB.Shape Shape1 
            BorderWidth     =   2
            Height          =   2865
            Left            =   -1695
            Shape           =   3  '∂ÍßŒ
            Top             =   -225
            Width           =   3330
         End
      End
      Begin Threed.SSPanel pnlStage 
         Height          =   3405
         Index           =   4
         Left            =   10920
         TabIndex        =   132
         Top             =   1770
         Width           =   2850
         _Version        =   65536
         _ExtentX        =   5027
         _ExtentY        =   6006
         _StockProps     =   15
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   9.75
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelOuter      =   0
         Outline         =   -1  'True
         Alignment       =   6
         Begin MonitorSystem.uiWfrGls uiWfrGls1 
            Height          =   915
            Index           =   7
            Left            =   1290
            TabIndex        =   322
            Top             =   720
            Width           =   915
            _ExtentX        =   1614
            _ExtentY        =   1614
         End
         Begin VB.Label GUPDemounter 
            Caption         =   "Max"
            Height          =   225
            Left            =   750
            TabIndex        =   341
            Top             =   3045
            Width           =   405
         End
         Begin VB.Label GUPDemountertorque 
            Caption         =   "Torque"
            Height          =   225
            Left            =   735
            TabIndex        =   340
            Top             =   2835
            Width           =   675
         End
         Begin VB.Label lblPres 
            Alignment       =   1  'æa•kπÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Caption         =   "-100.0"
            Height          =   255
            Index           =   9
            Left            =   1425
            TabIndex        =   339
            Top             =   3060
            Width           =   630
         End
         Begin VB.Label lblPres 
            Alignment       =   1  'æa•kπÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Caption         =   "-100.0"
            Height          =   255
            Index           =   8
            Left            =   1425
            TabIndex        =   334
            Top             =   2805
            Width           =   630
         End
         Begin VB.Label lblWaferID 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Height          =   255
            Index           =   4
            Left            =   765
            TabIndex        =   137
            Top             =   2535
            Visible         =   0   'False
            Width           =   2085
         End
         Begin VB.Label lblSlot 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   7
            Left            =   750
            TabIndex        =   136
            Top             =   2010
            Width           =   495
         End
         Begin VB.Label lblWaferID1 
            Caption         =   "WaferID"
            Height          =   255
            Index           =   4
            Left            =   750
            TabIndex        =   135
            Top             =   2280
            Visible         =   0   'False
            Width           =   1575
         End
         Begin VB.Label lblStageName 
            Alignment       =   2  '∏m§§πÔªÙ
            Caption         =   "Glass Demount"
            Height          =   330
            Index           =   7
            Left            =   735
            TabIndex        =   134
            Top             =   135
            Width           =   2010
         End
         Begin VB.Label lblState 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   7
            Left            =   1260
            TabIndex        =   133
            Top             =   2010
            Width           =   1455
         End
         Begin VB.Label lblSlot1 
            Caption         =   "Slot   State"
            Height          =   255
            Index           =   7
            Left            =   870
            TabIndex        =   138
            Top             =   1770
            Width           =   1335
         End
      End
      Begin Threed.SSPanel pnlStage 
         Height          =   1710
         Index           =   5
         Left            =   9855
         TabIndex        =   139
         Top             =   5190
         Width           =   3915
         _Version        =   65536
         _ExtentX        =   6906
         _ExtentY        =   3016
         _StockProps     =   15
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   9.75
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelOuter      =   0
         Outline         =   -1  'True
         Alignment       =   6
         Begin MonitorSystem.uiWfrGls uiWfrGls1 
            Height          =   915
            Index           =   8
            Left            =   1890
            TabIndex        =   323
            Top             =   300
            Width           =   915
            _ExtentX        =   1614
            _ExtentY        =   1614
         End
         Begin VB.Label lblState 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   8
            Left            =   1575
            TabIndex        =   145
            Top             =   1410
            Width           =   2265
         End
         Begin VB.Label lblSlot 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   8
            Left            =   1080
            TabIndex        =   142
            Top             =   1410
            Width           =   495
         End
         Begin VB.Label lblWaferID 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Height          =   255
            Index           =   5
            Left            =   90
            TabIndex        =   141
            Top             =   2295
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblSlot1 
            Caption         =   "Slot   State"
            Height          =   255
            Index           =   8
            Left            =   1200
            TabIndex        =   140
            Top             =   1170
            Width           =   1335
         End
         Begin VB.Label lblWaferID1 
            Caption         =   "WaferID"
            Height          =   255
            Index           =   5
            Left            =   120
            TabIndex        =   143
            Top             =   2025
            Visible         =   0   'False
            Width           =   1575
         End
         Begin VB.Label lblStageName 
            Alignment       =   2  '∏m§§πÔªÙ
            Caption         =   "Glass Alignment"
            Height          =   330
            Index           =   8
            Left            =   1200
            TabIndex        =   144
            Top             =   60
            Width           =   2250
         End
      End
      Begin Threed.SSPanel pnlStage 
         Height          =   1665
         Index           =   6
         Left            =   9855
         TabIndex        =   146
         Top             =   6930
         Width           =   3915
         _Version        =   65536
         _ExtentX        =   6906
         _ExtentY        =   2937
         _StockProps     =   15
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   9.75
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelOuter      =   0
         Outline         =   -1  'True
         Alignment       =   6
         Begin MonitorSystem.uiWfrGls uiWfrGls1 
            Height          =   915
            Index           =   9
            Left            =   1380
            TabIndex        =   324
            Top             =   300
            Width           =   915
            _ExtentX        =   1614
            _ExtentY        =   1614
         End
         Begin VB.Label lblWaferID 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Height          =   255
            Index           =   6
            Left            =   90
            TabIndex        =   151
            Top             =   2685
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblSlot 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   9
            Left            =   1140
            TabIndex        =   150
            Top             =   1380
            Width           =   495
         End
         Begin VB.Label lblWaferID1 
            Caption         =   "WaferID"
            Height          =   255
            Index           =   6
            Left            =   120
            TabIndex        =   149
            Top             =   2475
            Visible         =   0   'False
            Width           =   1575
         End
         Begin VB.Label lblStageName 
            Alignment       =   2  '∏m§§πÔªÙ
            Caption         =   "Glass Unload Robot"
            Height          =   330
            Index           =   9
            Left            =   270
            TabIndex        =   148
            Top             =   60
            Width           =   3060
         End
         Begin VB.Label lblState 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   9
            Left            =   1635
            TabIndex        =   147
            Top             =   1380
            Width           =   2205
         End
         Begin VB.Label lblSlot1 
            Caption         =   "Slot   State"
            Height          =   255
            Index           =   9
            Left            =   1245
            TabIndex        =   152
            Top             =   1155
            Width           =   1335
         End
      End
      Begin Threed.SSPanel pnlStage 
         Height          =   1665
         Index           =   7
         Left            =   11625
         TabIndex        =   153
         Top             =   1785
         Visible         =   0   'False
         Width           =   2145
         _Version        =   65536
         _ExtentX        =   3784
         _ExtentY        =   2937
         _StockProps     =   15
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   9.75
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelOuter      =   0
         Outline         =   -1  'True
         Alignment       =   6
         Begin MonitorSystem.uiWfrGls uiWfrGls1 
            Height          =   915
            Index           =   10
            Left            =   1000
            TabIndex        =   325
            Top             =   300
            Width           =   915
            _ExtentX        =   1614
            _ExtentY        =   1614
         End
         Begin VB.Label lblState 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   10
            Left            =   555
            TabIndex        =   159
            Top             =   1365
            Width           =   1450
         End
         Begin VB.Label lblSlot 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   10
            Left            =   60
            TabIndex        =   156
            Top             =   1365
            Width           =   495
         End
         Begin VB.Label lblWaferID 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Height          =   255
            Index           =   7
            Left            =   90
            TabIndex        =   155
            Top             =   2250
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblSlot1 
            Caption         =   "Slot   State"
            Height          =   255
            Index           =   10
            Left            =   195
            TabIndex        =   154
            Top             =   1140
            Width           =   1335
         End
         Begin VB.Label lblStageName 
            Alignment       =   2  '∏m§§πÔªÙ
            Caption         =   "Glass Temporary Stage"
            Height          =   255
            Index           =   10
            Left            =   45
            TabIndex        =   158
            Top             =   45
            Width           =   1950
         End
         Begin VB.Label lblWaferID1 
            Caption         =   "WaferID"
            Height          =   255
            Index           =   7
            Left            =   120
            TabIndex        =   157
            Top             =   1980
            Visible         =   0   'False
            Width           =   1575
         End
      End
      Begin Threed.SSPanel pnlStage 
         Height          =   2280
         Index           =   9
         Left            =   3585
         TabIndex        =   167
         Top             =   6315
         Width           =   3090
         _Version        =   65536
         _ExtentX        =   5450
         _ExtentY        =   4022
         _StockProps     =   15
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   9.75
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelOuter      =   0
         Outline         =   -1  'True
         Alignment       =   6
         Begin MonitorSystem.uiWfrGls uiWfrGls1 
            Height          =   915
            Index           =   11
            Left            =   2160
            TabIndex        =   326
            Top             =   840
            Width           =   915
            _ExtentX        =   1614
            _ExtentY        =   1614
         End
         Begin VB.Label lblState 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   11
            Left            =   1620
            TabIndex        =   173
            Top             =   1920
            Width           =   1395
         End
         Begin VB.Label lblSlot 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   11
            Left            =   1110
            TabIndex        =   170
            Top             =   1920
            Width           =   495
         End
         Begin VB.Label lblWaferID 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Height          =   255
            Index           =   9
            Left            =   75
            TabIndex        =   169
            Top             =   2550
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblWaferID1 
            Caption         =   "WaferID"
            Height          =   255
            Index           =   9
            Left            =   150
            TabIndex        =   171
            Top             =   2310
            Visible         =   0   'False
            Width           =   915
         End
         Begin VB.Label lblStageName 
            Alignment       =   2  '∏m§§πÔªÙ
            Caption         =   "Unloader1 (Lower)"
            Height          =   480
            Index           =   11
            Left            =   2160
            TabIndex        =   172
            Top             =   375
            Width           =   900
         End
         Begin VB.Label lblSlot1 
            Caption         =   "Slot   State"
            Height          =   255
            Index           =   11
            Left            =   1230
            TabIndex        =   168
            Top             =   1665
            Width           =   1335
         End
      End
      Begin Threed.SSPanel pnlStage 
         Height          =   1605
         Index           =   10
         Left            =   7695
         TabIndex        =   174
         Top             =   6315
         Width           =   2115
         _Version        =   65536
         _ExtentX        =   3731
         _ExtentY        =   2831
         _StockProps     =   15
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   9.75
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelOuter      =   0
         Outline         =   -1  'True
         Alignment       =   6
         Begin MonitorSystem.uiWfrGls uiWfrGls1 
            Height          =   915
            Index           =   1
            Left            =   1050
            TabIndex        =   316
            Top             =   300
            Width           =   915
            _ExtentX        =   1614
            _ExtentY        =   1614
         End
         Begin VB.Label lblWaferID 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Height          =   255
            Index           =   10
            Left            =   90
            TabIndex        =   179
            Top             =   2190
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblSlot 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   1
            Left            =   60
            TabIndex        =   178
            Top             =   1290
            Width           =   495
         End
         Begin VB.Label lblWaferID1 
            Caption         =   "WaferID"
            Height          =   255
            Index           =   10
            Left            =   120
            TabIndex        =   177
            Top             =   1920
            Visible         =   0   'False
            Width           =   1575
         End
         Begin VB.Label lblStageName 
            Alignment       =   2  '∏m§§πÔªÙ
            Caption         =   "Frame Loader2 (Upper)"
            Height          =   510
            Index           =   1
            Left            =   90
            TabIndex        =   176
            Top             =   45
            Width           =   1320
         End
         Begin VB.Label lblState 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   1
            Left            =   555
            TabIndex        =   175
            Top             =   1290
            Width           =   1500
         End
         Begin VB.Label lblSlot1 
            Caption         =   "Slot   State"
            Height          =   255
            Index           =   1
            Left            =   180
            TabIndex        =   180
            Top             =   1065
            Width           =   1335
         End
      End
      Begin Threed.SSPanel pnlStage 
         Height          =   2280
         Index           =   11
         Left            =   6720
         TabIndex        =   181
         Top             =   6315
         Width           =   3090
         _Version        =   65536
         _ExtentX        =   5450
         _ExtentY        =   4022
         _StockProps     =   15
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   9.75
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelOuter      =   0
         Outline         =   -1  'True
         Alignment       =   6
         Begin MonitorSystem.uiWfrGls uiWfrGls1 
            Height          =   915
            Index           =   12
            Left            =   60
            TabIndex        =   327
            Top             =   840
            Width           =   915
            _ExtentX        =   1614
            _ExtentY        =   1614
         End
         Begin VB.Label lblSlot 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   12
            Left            =   75
            TabIndex        =   184
            Top             =   1935
            Width           =   495
         End
         Begin VB.Label lblState 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   12
            Left            =   570
            TabIndex        =   187
            Top             =   1935
            Width           =   1395
         End
         Begin VB.Label lblSlot1 
            Caption         =   "Slot   State"
            Height          =   255
            Index           =   12
            Left            =   195
            TabIndex        =   182
            Top             =   1695
            Width           =   1335
         End
         Begin VB.Label lblStageName 
            Alignment       =   2  '∏m§§πÔªÙ
            Caption         =   "Unloader2 (Lower)"
            Height          =   555
            Index           =   12
            Left            =   45
            TabIndex        =   186
            Top             =   375
            Width           =   975
         End
         Begin VB.Label lblWaferID1 
            Caption         =   "WaferID"
            Height          =   255
            Index           =   11
            Left            =   135
            TabIndex        =   185
            Top             =   2340
            Visible         =   0   'False
            Width           =   1575
         End
         Begin VB.Label lblWaferID 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Height          =   255
            Index           =   11
            Left            =   105
            TabIndex        =   183
            Top             =   2640
            Visible         =   0   'False
            Width           =   2175
         End
      End
      Begin Threed.SSPanel pnlStage 
         Height          =   975
         Index           =   12
         Left            =   120
         TabIndex        =   192
         Top             =   2700
         Visible         =   0   'False
         Width           =   2895
         _Version        =   65536
         _ExtentX        =   5106
         _ExtentY        =   1720
         _StockProps     =   15
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   9.75
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelOuter      =   0
         Outline         =   -1  'True
         Alignment       =   6
         Begin MonitorSystem.uiWfrGls uiWfrGls1 
            Height          =   915
            Index           =   13
            Left            =   1950
            TabIndex        =   328
            Top             =   60
            Width           =   915
            _ExtentX        =   1614
            _ExtentY        =   1614
         End
         Begin VB.Label lblWaferID 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Height          =   255
            Index           =   12
            Left            =   90
            TabIndex        =   195
            Top             =   2085
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblSlot 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   13
            Left            =   60
            TabIndex        =   194
            Top             =   675
            Width           =   495
         End
         Begin VB.Label lblState 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   13
            Left            =   570
            TabIndex        =   193
            Top             =   675
            Width           =   1300
         End
         Begin VB.Label lblSlot1 
            Caption         =   "Slot   State"
            Height          =   255
            Index           =   13
            Left            =   180
            TabIndex        =   196
            Top             =   450
            Width           =   1335
         End
         Begin VB.Label lblStageName 
            Caption         =   "Inspect Unit1 (Upper)"
            Height          =   300
            Index           =   13
            Left            =   105
            TabIndex        =   198
            Top             =   90
            Width           =   1815
         End
         Begin VB.Label lblWaferID1 
            Caption         =   "WaferID"
            Height          =   255
            Index           =   12
            Left            =   120
            TabIndex        =   197
            Top             =   1815
            Visible         =   0   'False
            Width           =   1575
         End
      End
      Begin Threed.SSPanel pnlStage 
         Height          =   975
         Index           =   13
         Left            =   120
         TabIndex        =   199
         Top             =   2760
         Visible         =   0   'False
         Width           =   2895
         _Version        =   65536
         _ExtentX        =   5115
         _ExtentY        =   1720
         _StockProps     =   15
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   9.75
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelOuter      =   0
         Outline         =   -1  'True
         Alignment       =   6
         Begin MonitorSystem.uiWfrGls uiWfrGls1 
            Height          =   915
            Index           =   14
            Left            =   1950
            TabIndex        =   329
            Top             =   60
            Width           =   915
            _ExtentX        =   1614
            _ExtentY        =   1614
         End
         Begin VB.Label lblState 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   14
            Left            =   540
            TabIndex        =   202
            Top             =   675
            Width           =   1300
         End
         Begin VB.Label lblSlot 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   14
            Left            =   60
            TabIndex        =   201
            Top             =   675
            Width           =   495
         End
         Begin VB.Label lblWaferID 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Height          =   255
            Index           =   13
            Left            =   75
            TabIndex        =   200
            Top             =   1890
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblSlot1 
            Caption         =   "Slot   State"
            Height          =   255
            Index           =   14
            Left            =   180
            TabIndex        =   203
            Top             =   450
            Width           =   1335
         End
         Begin VB.Label lblStageName 
            Caption         =   "Inspect Unit1 (Lower)"
            Height          =   225
            Index           =   14
            Left            =   90
            TabIndex        =   204
            Top             =   90
            Width           =   1815
         End
         Begin VB.Label lblWaferID1 
            Caption         =   "WaferID"
            Height          =   255
            Index           =   13
            Left            =   105
            TabIndex        =   205
            Top             =   1950
            Visible         =   0   'False
            Width           =   1575
         End
      End
      Begin Threed.SSPanel pnlStage 
         Height          =   975
         Index           =   14
         Left            =   180
         TabIndex        =   206
         Top             =   2865
         Visible         =   0   'False
         Width           =   3405
         _Version        =   65536
         _ExtentX        =   6006
         _ExtentY        =   1720
         _StockProps     =   15
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   9.75
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelOuter      =   0
         Outline         =   -1  'True
         Alignment       =   6
         Begin MonitorSystem.uiWfrGls uiWfrGls1 
            Height          =   915
            Index           =   15
            Left            =   1950
            TabIndex        =   330
            Top             =   60
            Width           =   915
            _ExtentX        =   1614
            _ExtentY        =   1614
         End
         Begin VB.Label lblWaferID 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Height          =   255
            Index           =   14
            Left            =   90
            TabIndex        =   212
            Top             =   1890
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblSlot 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   15
            Left            =   75
            TabIndex        =   211
            Top             =   675
            Width           =   495
         End
         Begin VB.Label lblState 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   15
            Left            =   570
            TabIndex        =   210
            Top             =   675
            Width           =   1300
         End
         Begin VB.Label lblSlot1 
            Caption         =   "Slot   State"
            Height          =   255
            Index           =   15
            Left            =   180
            TabIndex        =   209
            Top             =   450
            Width           =   1335
         End
         Begin VB.Label lblStageName 
            Caption         =   "Inspect Unit2 (Upper)"
            Height          =   315
            Index           =   15
            Left            =   90
            TabIndex        =   208
            Top             =   60
            Width           =   1815
         End
         Begin VB.Label lblWaferID1 
            Caption         =   "WaferID"
            Height          =   255
            Index           =   14
            Left            =   120
            TabIndex        =   207
            Top             =   1920
            Visible         =   0   'False
            Width           =   1575
         End
      End
      Begin Threed.SSPanel pnlStage 
         Height          =   975
         Index           =   15
         Left            =   255
         TabIndex        =   213
         Top             =   3135
         Visible         =   0   'False
         Width           =   3405
         _Version        =   65536
         _ExtentX        =   6006
         _ExtentY        =   1720
         _StockProps     =   15
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   9.75
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelOuter      =   0
         Outline         =   -1  'True
         Alignment       =   6
         Begin MonitorSystem.uiWfrGls uiWfrGls1 
            Height          =   915
            Index           =   16
            Left            =   1950
            TabIndex        =   331
            Top             =   60
            Width           =   915
            _ExtentX        =   1614
            _ExtentY        =   1614
         End
         Begin VB.Label lblState 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   16
            Left            =   540
            TabIndex        =   216
            Top             =   675
            Width           =   1300
         End
         Begin VB.Label lblSlot 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   16
            Left            =   60
            TabIndex        =   215
            Top             =   675
            Width           =   495
         End
         Begin VB.Label lblWaferID 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Height          =   255
            Index           =   15
            Left            =   60
            TabIndex        =   214
            Top             =   1920
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblStageName 
            Caption         =   "Inspect Unit2 (Lower)"
            Height          =   255
            Index           =   16
            Left            =   90
            TabIndex        =   218
            Top             =   60
            Width           =   1815
         End
         Begin VB.Label lblWaferID1 
            Caption         =   "WaferID"
            Height          =   255
            Index           =   15
            Left            =   90
            TabIndex        =   219
            Top             =   1965
            Visible         =   0   'False
            Width           =   1575
         End
         Begin VB.Label lblSlot1 
            Caption         =   "Slot   State"
            Height          =   255
            Index           =   16
            Left            =   180
            TabIndex        =   217
            Top             =   450
            Width           =   1335
         End
      End
      Begin VB.Frame Frame1 
         Caption         =   "[Thickness]"
         Height          =   1035
         Left            =   4350
         TabIndex        =   98
         Top             =   135
         Visible         =   0   'False
         Width           =   2040
         Begin VB.Label lblThicknessInner 
            AutoSize        =   -1  'True
            Caption         =   "Inner"
            Height          =   195
            Left            =   160
            TabIndex        =   107
            Top             =   260
            Width           =   435
         End
         Begin VB.Label lblThicknessInnerData 
            Alignment       =   1  'æa•kπÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Height          =   255
            Left            =   700
            TabIndex        =   106
            Top             =   275
            Width           =   855
         End
         Begin VB.Label lblThicknessInnerUnit 
            AutoSize        =   -1  'True
            Caption         =   "um"
            Height          =   195
            Left            =   1640
            TabIndex        =   105
            Top             =   260
            Width           =   255
         End
         Begin VB.Label lblThicknessOuter 
            AutoSize        =   -1  'True
            Caption         =   "Outer"
            Height          =   195
            Left            =   160
            TabIndex        =   104
            Top             =   540
            Width           =   495
         End
         Begin VB.Label lblThicknessOuterData 
            Alignment       =   1  'æa•kπÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Height          =   255
            Left            =   700
            TabIndex        =   103
            Top             =   555
            Width           =   855
         End
         Begin VB.Label lblThicknessOuterUnit 
            AutoSize        =   -1  'True
            Caption         =   "um"
            Height          =   195
            Left            =   1640
            TabIndex        =   102
            Top             =   540
            Width           =   255
         End
         Begin VB.Label lblThicknessGap 
            AutoSize        =   -1  'True
            Caption         =   "Gap"
            Height          =   195
            Left            =   160
            TabIndex        =   101
            Top             =   820
            Width           =   315
         End
         Begin VB.Label lblThicknessGapData 
            Alignment       =   1  'æa•kπÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Height          =   255
            Left            =   700
            TabIndex        =   100
            Top             =   835
            Width           =   855
         End
         Begin VB.Label lblThicknessGapUnit 
            AutoSize        =   -1  'True
            Caption         =   "um"
            Height          =   195
            Left            =   1640
            TabIndex        =   99
            Top             =   820
            Width           =   255
         End
      End
      Begin Threed.SSPanel pnlStage 
         Height          =   1905
         Index           =   17
         Left            =   135
         TabIndex        =   364
         Top             =   4260
         Width           =   3420
         _Version        =   65536
         _ExtentX        =   6032
         _ExtentY        =   3360
         _StockProps     =   15
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   9.75
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelOuter      =   0
         Outline         =   -1  'True
         Alignment       =   6
         Begin VB.Frame Frame5 
            Caption         =   "Offset"
            Height          =   885
            Left            =   1410
            TabIndex        =   365
            Top             =   315
            Visible         =   0   'False
            Width           =   1440
            Begin VB.Label Label20 
               AutoSize        =   -1  'True
               Caption         =   "X"
               Height          =   195
               Left            =   120
               TabIndex        =   371
               Top             =   255
               Width           =   120
            End
            Begin VB.Label Label19 
               AutoSize        =   -1  'True
               Caption         =   "Y"
               Height          =   195
               Left            =   120
               TabIndex        =   370
               Top             =   555
               Width           =   120
            End
            Begin VB.Label Label18 
               Alignment       =   1  'æa•kπÔªÙ
               BackColor       =   &H00FFFFFF&
               BorderStyle     =   1  '≥ÊΩu©T©w
               Caption         =   "-9.99"
               Height          =   255
               Left            =   300
               TabIndex        =   369
               Top             =   255
               Width           =   675
            End
            Begin VB.Label Label17 
               AutoSize        =   -1  'True
               Caption         =   "mm"
               Height          =   195
               Left            =   1005
               TabIndex        =   368
               Top             =   255
               Width           =   300
            End
            Begin VB.Label Label16 
               Alignment       =   1  'æa•kπÔªÙ
               BackColor       =   &H00FFFFFF&
               BorderStyle     =   1  '≥ÊΩu©T©w
               Caption         =   "-9.99"
               Height          =   255
               Left            =   300
               TabIndex        =   367
               Top             =   525
               Width           =   660
            End
            Begin VB.Label Label13 
               AutoSize        =   -1  'True
               Caption         =   "mm"
               Height          =   195
               Left            =   1005
               TabIndex        =   366
               Top             =   555
               Width           =   300
            End
         End
         Begin MonitorSystem.uiWfrGls uiWfrGls1 
            Height          =   915
            Index           =   17
            Left            =   240
            TabIndex        =   372
            Top             =   270
            Width           =   915
            _ExtentX        =   1614
            _ExtentY        =   1614
         End
         Begin VB.Label lblSlot1 
            Caption         =   "Slot   State"
            Height          =   255
            Index           =   17
            Left            =   240
            TabIndex        =   378
            Top             =   1230
            Width           =   1335
         End
         Begin VB.Label lblState 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   17
            Left            =   600
            TabIndex        =   377
            Top             =   1515
            Width           =   2550
         End
         Begin VB.Label lblStageName 
            Alignment       =   2  '∏m§§πÔªÙ
            Caption         =   "Alignment Stage 2"
            Height          =   360
            Index           =   17
            Left            =   660
            TabIndex        =   376
            Top             =   75
            Width           =   1935
         End
         Begin VB.Label lblWaferID1 
            Caption         =   "WaferID"
            Height          =   255
            Index           =   17
            Left            =   120
            TabIndex        =   375
            Top             =   2400
            Visible         =   0   'False
            Width           =   1575
         End
         Begin VB.Label lblSlot 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   17
            Left            =   105
            TabIndex        =   374
            Top             =   1515
            Width           =   495
         End
         Begin VB.Label lblWaferID 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Height          =   255
            Index           =   17
            Left            =   90
            TabIndex        =   373
            Top             =   2670
            Visible         =   0   'False
            Width           =   2175
         End
      End
   End
   Begin VB.Timer timSubMain 
      Interval        =   50
      Left            =   480
      Top             =   0
   End
   Begin VB.Timer timMonitorMain 
      Enabled         =   0   'False
      Left            =   0
      Top             =   0
   End
   Begin VB.Label Label11 
      AutoSize        =   -1  'True
      Caption         =   "mm"
      Height          =   195
      Left            =   0
      TabIndex        =   361
      Top             =   0
      Width           =   300
   End
   Begin VB.Label lbltorque2 
      Caption         =   "Torque2"
      Height          =   240
      Index           =   0
      Left            =   0
      TabIndex        =   336
      Top             =   0
      Width           =   540
   End
   Begin VB.Label lblpeelmax 
      Caption         =   "Peelmax"
      Height          =   240
      Index           =   0
      Left            =   0
      TabIndex        =   335
      Top             =   0
      Width           =   540
   End
   Begin VB.Menu mnuSystems 
      Caption         =   "SYSTEM(&S)"
      Begin VB.Menu mnuSystem 
         Caption         =   "Account Edit"
         Index           =   0
         Shortcut        =   ^O
      End
      Begin VB.Menu mnuSystem 
         Caption         =   "Password"
         Index           =   1
         Begin VB.Menu mnuPassword 
            Caption         =   "Password Edit"
            Index           =   0
            Shortcut        =   ^P
         End
         Begin VB.Menu mnuPassword 
            Caption         =   "Function Level Edit"
            Index           =   1
            Shortcut        =   ^F
         End
      End
      Begin VB.Menu mnuSystem 
         Caption         =   "Clock Setting"
         Index           =   2
         Shortcut        =   ^T
      End
      Begin VB.Menu mnuSystem 
         Caption         =   "-"
         Index           =   3
      End
      Begin VB.Menu mnuSystem 
         Caption         =   "Display Design Setting"
         Index           =   4
         Shortcut        =   ^D
      End
      Begin VB.Menu mnuSystem 
         Caption         =   "Bath Name Setting"
         Index           =   5
         Shortcut        =   {F5}
      End
      Begin VB.Menu mnuSystem 
         Caption         =   "-"
         Index           =   6
      End
      Begin VB.Menu mnuSystem 
         Caption         =   "HSMS Communication Parameter"
         Index           =   7
         Shortcut        =   {F4}
      End
      Begin VB.Menu mnuSystem 
         Caption         =   "-"
         Index           =   8
      End
      Begin VB.Menu mnuLogin 
         Caption         =   "Log-In"
         Index           =   0
         Shortcut        =   +^{F11}
      End
      Begin VB.Menu mnuLogin 
         Caption         =   "Log-Out"
         Index           =   1
      End
      Begin VB.Menu mnuLogin 
         Caption         =   "-"
         Index           =   2
      End
      Begin VB.Menu mnuExitMonitor 
         Caption         =   "Exit Monitor"
         Index           =   0
         Shortcut        =   +^{F1}
      End
   End
   Begin VB.Menu mnuProcesss 
      Caption         =   "PROCESS(&P)"
      Begin VB.Menu mnuProcess 
         Caption         =   "Load-In"
         Index           =   0
         Shortcut        =   ^L
      End
      Begin VB.Menu mnuProcess 
         Caption         =   "Lot-ID Input"
         Index           =   1
         Shortcut        =   {F6}
      End
      Begin VB.Menu mnuProcess 
         Caption         =   "Lot Reserve Maintenance"
         Index           =   2
         Shortcut        =   ^Q
      End
      Begin VB.Menu mnuProcess 
         Caption         =   "Lot Cancel"
         Index           =   3
         Shortcut        =   ^C
      End
      Begin VB.Menu mnuProcess 
         Caption         =   "Lot Out"
         Index           =   4
         Shortcut        =   %{BKSP}
      End
      Begin VB.Menu mnuProcess 
         Caption         =   "Data Maintenance"
         Index           =   5
         Shortcut        =   ^M
      End
      Begin VB.Menu mnuProcess 
         Caption         =   "Positioner Editor"
         Index           =   6
      End
      Begin VB.Menu mnuProcess 
         Caption         =   "Wafer Maintenance"
         Index           =   7
         Shortcut        =   +{F8}
      End
      Begin VB.Menu mnuProcess 
         Caption         =   "Process Glass Information"
         Index           =   8
      End
      Begin VB.Menu mnuProcess 
         Caption         =   "Recipe Table"
         Index           =   9
      End
      Begin VB.Menu mnuProcess 
         Caption         =   "Erase Glass Data Monitor"
         Index           =   10
      End
      Begin VB.Menu mnuProcess 
         Caption         =   "HSMS Communication Monitor"
         Index           =   11
      End
      Begin VB.Menu mnuProcess 
         Caption         =   "EQ Alarm Monitor"
         Index           =   12
      End
      Begin VB.Menu mnuPIOSignalMenu 
         Caption         =   "PIOSignalScreen"
         Begin VB.Menu mnuPIOSignal 
            Caption         =   "Loader"
            Index           =   0
         End
         Begin VB.Menu mnuPIOSignal 
            Caption         =   "Unloader"
            Index           =   1
         End
      End
      Begin VB.Menu mnuPopup 
         Caption         =   "Popup Menu"
         Begin VB.Menu mnuBatch 
            Caption         =   "Batch History"
            Index           =   0
         End
         Begin VB.Menu mnuMaintenances 
            Caption         =   "Data Maintenance"
            Begin VB.Menu mnuMaintenance 
               Caption         =   "Data Erase"
               Index           =   0
            End
            Begin VB.Menu mnuMaintenance 
               Caption         =   "Data Edit"
               Index           =   1
               Begin VB.Menu mnuMaintenanceEdit 
                  Caption         =   "Position Data"
                  Index           =   0
               End
               Begin VB.Menu mnuMaintenanceEdit 
                  Caption         =   "Batch Data"
                  Index           =   1
               End
            End
         End
         Begin VB.Menu mnuLotReserves 
            Caption         =   "Lot Reserve"
            Begin VB.Menu mnuLotReserve 
               Caption         =   "Input Reserve"
               Index           =   0
            End
            Begin VB.Menu mnuLotReserve 
               Caption         =   "Output Reserve"
               Index           =   1
            End
         End
      End
   End
   Begin VB.Menu mnuEqLists 
      Caption         =   "EQLIST(&L)"
      Begin VB.Menu mnuEqList 
         Caption         =   "Parameter List"
         Index           =   0
         Begin VB.Menu mnuParameter 
            Caption         =   "Set-Value List"
            Index           =   0
            Shortcut        =   ^V
         End
         Begin VB.Menu mnuParameter 
            Caption         =   "Equipment List"
            Index           =   1
            Shortcut        =   ^E
         End
         Begin VB.Menu mnuParameter 
            Caption         =   "PsiocsNT List"
            Index           =   2
            Shortcut        =   ^I
         End
      End
      Begin VB.Menu mnuEqList 
         Caption         =   "Etc Monitor"
         Index           =   1
         Begin VB.Menu mnuEtcMonitor 
            Caption         =   "Alarm List"
            Index           =   0
            Shortcut        =   ^A
         End
         Begin VB.Menu mnuEtcMonitor 
            Caption         =   "Rex Analog Information"
            Index           =   1
         End
         Begin VB.Menu mnuEtcMonitor 
            Caption         =   "Flow Analog Information"
            Index           =   2
         End
         Begin VB.Menu mnuEtcMonitor 
            Caption         =   "Other Analog Information"
            Index           =   3
         End
         Begin VB.Menu mnuEtcMonitor 
            Caption         =   "Arm List"
            Index           =   4
         End
         Begin VB.Menu mnuEtcMonitor 
            Caption         =   "-"
            Index           =   5
         End
         Begin VB.Menu mnuEtcMonitor 
            Caption         =   "Slot Information"
            Index           =   6
            Begin VB.Menu mnuSMIFMonitor 
               Caption         =   "LD-OPENNER"
               Index           =   0
               Shortcut        =   ^{F11}
            End
            Begin VB.Menu mnuSMIFMonitor 
               Caption         =   "ULD-OPENNER"
               Index           =   1
               Shortcut        =   ^{F12}
            End
         End
         Begin VB.Menu mnuEtcMonitor 
            Caption         =   "RFID information"
            Index           =   7
            Begin VB.Menu mnuRFIDOperation 
               Caption         =   "Loader"
               Index           =   0
            End
            Begin VB.Menu mnuRFIDOperation 
               Caption         =   "Unloader"
               Index           =   1
            End
         End
         Begin VB.Menu mnuEtcMonitor 
            Caption         =   "-"
            Index           =   8
         End
         Begin VB.Menu mnuEtcMonitor 
            Caption         =   "Graph Monitor"
            Index           =   9
            Shortcut        =   ^G
         End
         Begin VB.Menu mnuEtcMonitor 
            Caption         =   "PipeLine Monitor"
            Index           =   10
            Shortcut        =   {F7}
         End
         Begin VB.Menu mnuEtcMonitor 
            Caption         =   "AGV Monitor"
            Index           =   11
            Shortcut        =   {F8}
         End
         Begin VB.Menu mnuEtcMonitor 
            Caption         =   "IO Monitor"
            Index           =   12
            Shortcut        =   {F9}
         End
         Begin VB.Menu mnuEtcMonitor 
            Caption         =   "FFU Monitor"
            Index           =   13
         End
         Begin VB.Menu mnuEtcMonitor 
            Caption         =   "-"
            Index           =   14
         End
         Begin VB.Menu mnuEtcMonitor 
            Caption         =   "Arm Moving Time"
            Index           =   15
            Shortcut        =   {F11}
         End
         Begin VB.Menu mnuEtcMonitor 
            Caption         =   "Pump Status"
            Index           =   16
            Shortcut        =   {F12}
         End
         Begin VB.Menu mnuEtcMonitor 
            Caption         =   "-"
            Index           =   17
         End
         Begin VB.Menu mnuEtcMonitor 
            Caption         =   "PsiocsNT Schedule"
            Index           =   18
            Shortcut        =   ^U
         End
      End
   End
   Begin VB.Menu mnuModes 
      Caption         =   "MODE(&M)"
      Begin VB.Menu mnuMode 
         Caption         =   "Mode Change"
         Index           =   0
         Shortcut        =   ^N
      End
      Begin VB.Menu mnuMode 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu mnuMode 
         Caption         =   "Bath Chemical Change"
         Index           =   2
         Shortcut        =   ^J
      End
      Begin VB.Menu mnuMode 
         Caption         =   "Bath On/Off Change"
         Index           =   3
         Shortcut        =   ^B
      End
      Begin VB.Menu mnuMode 
         Caption         =   "-"
         Index           =   4
      End
      Begin VB.Menu mnuMode 
         Caption         =   "In-Line Mode"
         Index           =   5
      End
   End
   Begin VB.Menu mnuRecipes 
      Caption         =   "RECIPE(&R)"
      Begin VB.Menu mnuRecipe 
         Caption         =   "Recipe Editer"
         Index           =   0
         Shortcut        =   ^R
      End
      Begin VB.Menu mnuRecipe 
         Caption         =   "StepQDR Editer"
         Index           =   1
         Shortcut        =   ^S
      End
      Begin VB.Menu mnuRecipe 
         Caption         =   "Protection Step Editer"
         Index           =   2
         Shortcut        =   +{F6}
      End
      Begin VB.Menu mnuRecipe 
         Caption         =   "StepFRD Editer"
         Index           =   3
      End
      Begin VB.Menu mnuRecipe 
         Caption         =   "-"
         Index           =   4
      End
      Begin VB.Menu mnuRecipe 
         Caption         =   "Step QDR Viewer"
         Index           =   5
         Shortcut        =   ^K
      End
      Begin VB.Menu mnuRecipe 
         Caption         =   "Protection Step Viewer"
         Index           =   6
         Shortcut        =   +{F7}
      End
   End
   Begin VB.Menu mnuDataBases 
      Caption         =   "DATA-BASE(&D)"
      Begin VB.Menu mnuDataBase 
         Caption         =   "DataBase Utility"
         Index           =   0
         Shortcut        =   ^H
      End
   End
   Begin VB.Menu mnuHosts 
      Caption         =   "HOST MENU(&H)"
      Begin VB.Menu mnuHost 
         Caption         =   "HostRealMessageList"
         Index           =   0
         Shortcut        =   {F2}
      End
      Begin VB.Menu mnuHost 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu mnuHost 
         Caption         =   "HostEventList"
         Index           =   2
         Shortcut        =   ^W
      End
      Begin VB.Menu mnuHost 
         Caption         =   "HostEventEnable"
         Index           =   3
         Shortcut        =   ^X
      End
      Begin VB.Menu mnuHost 
         Caption         =   "HostAlarmEventEnable"
         Index           =   4
         Shortcut        =   ^Y
      End
      Begin VB.Menu mnuHost 
         Caption         =   "-"
         Index           =   5
      End
      Begin VB.Menu mnuHost 
         Caption         =   "HostSpoolData"
         Index           =   6
         Shortcut        =   ^Z
      End
      Begin VB.Menu mnuHost 
         Caption         =   "-"
         Index           =   7
      End
      Begin VB.Menu mnuHost 
         Caption         =   "HostTerminalRequest"
         Index           =   8
         Shortcut        =   {F3}
      End
      Begin VB.Menu mnuHost 
         Caption         =   "HostTerminalViewer"
         Index           =   9
      End
      Begin VB.Menu mnuHost 
         Caption         =   "-"
         Index           =   10
      End
      Begin VB.Menu mnuHost 
         Caption         =   "HostParameterSetting"
         Index           =   11
      End
   End
   Begin VB.Menu mnuKeys 
      Caption         =   "OPERATION KEY(&K)"
      Begin VB.Menu mnuKey 
         Caption         =   "Buzzer Off"
         Index           =   0
         Shortcut        =   {F1}
      End
      Begin VB.Menu mnuKey 
         Caption         =   "Alarm Reset"
         Index           =   1
         Shortcut        =   ^{F2}
      End
      Begin VB.Menu mnuKey 
         Caption         =   "-"
         Index           =   2
      End
      Begin VB.Menu mnuKey 
         Caption         =   "Carrier Stop"
         Index           =   3
         Shortcut        =   ^{F3}
      End
      Begin VB.Menu mnuKey 
         Caption         =   "Input Stop"
         Index           =   4
         Shortcut        =   ^{F4}
      End
      Begin VB.Menu mnuKey 
         Caption         =   "-"
         Index           =   5
         Visible         =   0   'False
      End
      Begin VB.Menu mnuKey 
         Caption         =   "Pause"
         Enabled         =   0   'False
         Index           =   6
         Shortcut        =   ^{F8}
         Visible         =   0   'False
      End
      Begin VB.Menu mnuKey 
         Caption         =   "Buzzer On"
         Enabled         =   0   'False
         Index           =   7
         Shortcut        =   ^{F1}
         Visible         =   0   'False
      End
      Begin VB.Menu mnuKey 
         Caption         =   "-"
         Index           =   8
         Visible         =   0   'False
      End
      Begin VB.Menu mnuKey 
         Caption         =   "Home Return"
         Enabled         =   0   'False
         Index           =   9
         Shortcut        =   +^{F2}
         Visible         =   0   'False
      End
      Begin VB.Menu mnuKey 
         Caption         =   "Stand By Start"
         Enabled         =   0   'False
         Index           =   10
         Shortcut        =   +^{F3}
         Visible         =   0   'False
      End
      Begin VB.Menu mnuKey 
         Caption         =   "Stand By Complete"
         Enabled         =   0   'False
         Index           =   11
         Shortcut        =   +^{F4}
         Visible         =   0   'False
      End
      Begin VB.Menu mnuKey 
         Caption         =   "Auto"
         Enabled         =   0   'False
         Index           =   12
         Shortcut        =   ^{F5}
         Visible         =   0   'False
      End
      Begin VB.Menu mnuKey 
         Caption         =   "Stand By"
         Enabled         =   0   'False
         Index           =   13
         Shortcut        =   ^{F6}
         Visible         =   0   'False
      End
      Begin VB.Menu mnuKey 
         Caption         =   "Manual"
         Enabled         =   0   'False
         Index           =   14
         Shortcut        =   ^{F7}
         Visible         =   0   'False
      End
   End
   Begin VB.Menu mnuScreens 
      Caption         =   "SCREEN(&C)"
      Begin VB.Menu mnuScreen 
         Caption         =   "Reserve Screen 1"
         Checked         =   -1  'True
         Index           =   0
         Shortcut        =   +{F1}
      End
      Begin VB.Menu mnuScreen 
         Caption         =   "Reserve Screen 2"
         Index           =   1
         Shortcut        =   +{F2}
      End
      Begin VB.Menu mnuScreen 
         Caption         =   "Reserve Screen 3"
         Index           =   2
         Shortcut        =   +{F3}
      End
      Begin VB.Menu mnuScreen 
         Caption         =   "Reserve Screen 4"
         Index           =   3
         Shortcut        =   +{F4}
      End
      Begin VB.Menu mnuScreen 
         Caption         =   "Reserve Screen 5"
         Index           =   4
         Shortcut        =   +{F5}
      End
   End
   Begin VB.Menu mnuAbouts 
      Caption         =   "ABOUT(&A)"
      Begin VB.Menu mnuLanguages 
         Caption         =   "Language"
         Begin VB.Menu mnuLanguage 
            Caption         =   "English"
            Index           =   0
            Shortcut        =   +{F11}
         End
         Begin VB.Menu mnuLanguage 
            Caption         =   "Japanese"
            Index           =   1
            Shortcut        =   +{F12}
         End
      End
      Begin VB.Menu mnuAbout 
         Caption         =   "About"
         Index           =   1
         Shortcut        =   +^{F9}
      End
   End
   Begin VB.Menu mnuSysparas 
      Caption         =   "SYSPARA(&Q)"
      Begin VB.Menu mnuSyspara 
         Caption         =   "System Parameter"
         Index           =   0
      End
   End
   Begin VB.Menu mnuDebugs 
      Caption         =   "DEBUG(&B)"
      Begin VB.Menu mnuDebug 
         Caption         =   "S02F41"
         Index           =   0
         Shortcut        =   +{F9}
      End
   End
End
Attribute VB_Name = "frmMonitorMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'============================================================================
'
'       ÉEÉFÉnÅ[îçó£ëïíu
'
'           [ frmMonitorMain ]
'
'
'
'----------------------------------------------------------------------------
'
'                           First-Revision  2008/12/01
'
'============================================================================
Option Explicit

'================================================================
'   íËêîêÈåæ
'================================================================
Private Const SYS_MAIN_ICON         As String = "MONITOR.ICO"

Private Const DEFP_COLOR_LITEPINK   As Long = &HCCCCFF
Private Const DEFP_COLOR_BLACK      As Long = &H0&
Private Const DEFP_GRID_FONT_SIZE   As Integer = 9

' ÉpÉXÉèÅ[Éhä÷åWÇÃèàóù
Private Const DEFP_MY_PWFUNCNO1     As Integer = 720    ' Tape on
' Ins. 2015/11/05 by Y.Tanabe ***>
Private Const DEFP_MY_ACCFUNCNO2    As Integer = 721    ' ÉAÉâÅ[ÉÄÉäÉZÉbÉgâ¬î\
Private Const DEFP_MY_ACCFUNCNO3    As Integer = 722    ' ÉVÉOÉiÉãÉ^ÉèÅ[ÉäÉäÅ[ÉXâ¬î\
' <***
'============================================================================
'   ïœêîíËã`
'============================================================================
Private m_hLogin                    As Integer
Private WithEvents M_LoginForm      As frmAccountInput
Attribute M_LoginForm.VB_VarHelpID = -1
Private m_AttestationNo             As Integer

Private Type LoginDataStruct
    intFunctionNO                   As Integer
    intFunctionCode                 As Integer
    intPageCode                     As Integer
    intLoginFunctionNo              As Integer
    blnMesCode                      As Boolean
End Type
Private m_LoginFunction(DEFP_LOGIN_MAXINST%)    As LoginDataStruct

Private m_LastButton                As Integer
Private m_LastShift                 As Integer
Private m_LastX                     As Single
Private m_LastY                     As Single

Private WithEvents mfrmInformation  As frmInformationForm
Attribute mfrmInformation.VB_VarHelpID = -1
Private m_blnNoScroll               As Boolean
Private WithEvents frmMsgD          As frmMsgDialog
Attribute frmMsgD.VB_VarHelpID = -1
Private WithEvents frmMsgDataClear  As frmMsgDialog
Attribute frmMsgDataClear.VB_VarHelpID = -1

'============================================================================
' óÒãìå^íËã`
'============================================================================
Private Enum enumCommandNo                          ' ÉRÉ}ÉìÉhÉ{É^Éì
    eSeparator1 = 1
    ePrev_L
    ePrev_S
    eSeparator2
    eNext_S
    eNext_L
    eSeparator3
    eCrick
    eFind
    eSeparator4
    eExit
    eReload
End Enum

' ÉRÉ}ÉìÉhÉ{É^Éì        ' frmSystemMenu ì‡ÇÃ enumCommandNo Ç÷Ç‡îΩâfÇ∑ÇÈÇ±Ç∆
Private Enum enumSystemMenuCommandNo
    eEXITMENU = 0&      '"SYSTEMEXIT"   ->"Exit"
    ePROCESSMENU        '"PROCESS"      ->"Job"
    eEQLISTMENU         '"EQLIST"       ->"System"
    eRECIPEMENU         '"RECIPE"       ->"Recipe"
    eDATABASEMENU       '"DATABASE"     ->"Datalog"
    eSYSTEMMENU         '"SYSTEM"       ->"Setup"
    eALARMMENU          '"ALARM"        ->"Alarms"
    eHOSTMENU           '"HOST"         ->"Host"
    eABOUTMENU          '"ABOUT"        ->"About"
    eSYSPARAMENU        '"SYSPARA"      ->"SysPara"
End Enum

Private Enum enmDate
    eStart = 0
    eEnd
End Enum
'20221220 allen add "Alt+F4"
Private WithEvents m_frmMsgDialog   As frmMsgDialog     ' ämîF¿ﬁ≤±€∏
Attribute m_frmMsgDialog.VB_VarHelpID = -1
'----------------------------------------------------------------------------
' Rep. 2016/03/21 by Y.Tanabe ***>
'Private Sub cmdAlarmReset_Click()
'
'    ' Ins. 2015/10/01 by Y.Tanabe ***>
'    ' ÉAÉâÅ[ÉÄÉäÉZÉbÉgâ¬î\å†å¿îªíË
'    If CheckExecutable(DEFP_MY_ACCFUNCNO2%) <> True Then
'        Exit Sub
'    End If
'    ' <***
'
'    ' AlarmReset
'    g_typWriteReq.blnAlarmResetReq = True
'
'End Sub

''
''' >> martin 20170622
''
Private Sub chkRdata_Click()

    If Me.chkRdata.Value Then
        CJPJChk.Show
    Else
        Unload CJPJChk
    End If

End Sub

Private Sub cmdAlarmReset_Click()
        ' ÉAÉâÅ[ÉÄÉäÉZÉbÉgâ¬î\å†å¿îªíË
    If CheckExecutable(DEFP_MY_ACCFUNCNO2%) <> True Then
        Exit Sub
    End If

    ' AlarmReset
    g_typWriteReq.blnAlarmResetReq = True
    
End Sub

Private Sub cmdGuiS_Click(Index As Integer)

    If Index = 0 Then
        frmMonitorMain.Height = 14510
        frmMonitorMain.Top = -3600
    
    Else
    frmMonitorMain.Height = 14510
        frmMonitorMain.Top = 0
    End If

End Sub

Private Sub cmdPJAbort_Click()
Call Set_CJCompleteCondition(1, E_CJCompleteState.Recv_CJAbort)
End Sub

Private Sub cmdInspect_Click()
    frmInspect.Show
End Sub

Private Sub Command1_Click()

    Dim lngValue            As Long
    Dim lngPC_Addr1         As Long
    Dim lngCount            As Long
    Dim strComMsg           As String
    Dim intRet              As Integer

    
    
    lngPC_Addr1& = CLng(Trim(Me.Dpos.Text))
    lngValue& = CLng(Trim(Me.SetVaule))           '''' 23      17
        
    Call subSetMelsecData_Word(lngPC_Addr1&, lngValue&)                         ''' , enumMelsecDevice.emdDeviceR)
                    
    lngCount& = 1    'steven add
    strComMsg$ = "Write To D" & Me.Dpos.Text      'steven add
    intRet% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr1, lngCount&)                   '''', enumMelsecDevice.emdDeviceR)   'steven add

End Sub

Private Sub cmdAllen_Click()
''        If Not Dir("D:\Scientech\" & SYS_SUB_DIR & "INIFILE\MonitorSystem\LIST2\ProcessJob.DAT") = "" Then
''            'file exists so delete it
''            FileCopy "D:\Scientech\" & SYS_SUB_DIR & "INIFILE\MonitorSystem\LIST2\old\ProcessJob.DAT", "D:\Scientech\" & SYS_SUB_DIR & "INIFILE\MonitorSystem\LIST2\ProcessJob.DAT"
''            FileCopy "D:\Scientech\" & SYS_SUB_DIR & "INIFILE\MonitorSystem\LIST2\old\ProcessJob.DAT", "D:\Scientech\" & SYS_SUB_DIR & "INIFILE\MonitorSystem\LIST2\ControlObject.DAT"
''            '                FileCopy "D:\Scientech\" & SYS_SUB_DIR & "NIFILE\MonitorSystem\LIST2\old\ControlObject.DAT", "D:\Scientech\" & SYS_SUB_DIR & "INIFILE\MonitorSystem\LIST2\ControlObject.DAT"
''                PJClearUse = False
''        End If
''
''        Call InitPRJobData
'Dim akk As Boolean
'Dim intPortNum As Integer
'intPortNum = 4
'akk = fncSetCarrierCancelReq(intPortNum%, True)
'Call ClearCJPJ(1)
            ' 20231211 allen add
'             Dim lngPlcAddr As Long
'             Dim lngValue As Long
'            For lngPlcAddr& = 18000 To 18030
'                lngValue& = fncGetMelsecData_Word(lngPlcAddr&)
'                Call zsubLog("CJCompleteDebug2 : " & lngPlcAddr & ", ", lngValue&, True)
'            Next lngPlcAddr&
'            For lngPlcAddr& = 18300 To 18330
'                lngValue& = fncGetMelsecData_Word(lngPlcAddr&)
'                Call zsubLog("CJCompleteDebug2: " & lngPlcAddr & ", ", lngValue&, True)
'            Next lngPlcAddr&


End Sub

'<--- del.2018/12/11 J.Hsieh
'<--- ins. 2018/12/11 J.Hsieh--->
'Private Sub Command2_Click()
'
'    Call frm3ButtonResetTapeLength.frm3ButtonShowMessage
    
'End Sub
'--->

Private Sub lblEQstate1_DblClick(Index As Integer)    'steven [test]
Dim i As Integer
For i = 0 To 2
    If Me.lblMonitor(i).Visible Then
        Me.lblMonitor(i).Caption = "Hello world!"
    End If
    Me.lblMonitor(i).Visible = Not Me.lblMonitor(i).Visible
Next i


End Sub


''
'' << martin 20170622
''


'Private Sub pnlAlarmReset_Click()
'
'    ' ÉAÉâÅ[ÉÄÉäÉZÉbÉgâ¬î\å†å¿îªíË
'    If CheckExecutable(DEFP_MY_ACCFUNCNO2%) <> True Then
'        Exit Sub
'    End If
'
'    ' AlarmReset
'    g_typWriteReq.blnAlarmResetReq = True
'
'End Sub
' <***
Private Sub cmdBuzzerStop_Click()

    ' BuzzerStop
    g_typWriteReq.blnBuzzerStopReq = True

End Sub

Private Sub cmdSgnlRelease_Click()

    ' Ins. 2015/11/05 by Y.Tanabe ***>
    ' å†å¿îªíË
    If CheckExecutable(DEFP_MY_ACCFUNCNO3%) <> True Then
        Exit Sub
    End If
    ' <***
    
    ' Host Control Signal Tower Flag Reset
    g_typWriteReq.blnHostSgnlResetReq = True
    
    Me.cmdSgnlRelease.BackColor = vbButtonFace
    
End Sub

Private Sub cmdTapeOnOff_Click()
    
    Dim blnAns  As Boolean
    Dim strMsg  As String
    
    blnAns = CheckExecuteEnabled(DEFP_MY_PWFUNCNO1%)
    If blnAns Then
    
        ' TapeSw On,Off
        g_typWriteReq.blnTapeSwReq = True
        
    Else
        ' No Account
        strMsg$ = "There is no executed authority."

        Call frmMsgBox.ShowMessageBox(, strMsg$, 5000)
    End If
    
End Sub

' ÉXÉeÅ[ÉVÉáÉìèÓïÒâÊñ ï\é¶(LP/ULP)
Private Sub picCasette_Click(Index As Integer)

End Sub
'----------------------------------------------------------------------------

'' ÉXÉeÅ[ÉVÉáÉìèÓïÒâÊñ ï\é¶(Stage)
'Private Sub picWafer_Click(Index As Integer)
'    Dim intStatus As Integer
'
'    Load frmStationInfo
'    Call frmStationInfo.ShowDialog(Index)
'End Sub
''----------------------------------------------------------------------------
'
'Private Sub picWafer2_Click(Index As Integer)
'    Call picWafer_Click(Index)
'End Sub
''----------------------------------------------------------------------------
'
'Private Sub picGlass_Click(Index As Integer)
'    Call picWafer_Click(Index)
'End Sub
''----------------------------------------------------------------------------
'
'Private Sub picGlass2_Click(Index As Integer)
'    Call picWafer_Click(Index)
'End Sub
''----------------------------------------------------------------------------
'
'Private Sub picWaferGlass_Click(Index As Integer)
'    Call picWafer_Click(Index)
'End Sub
''----------------------------------------------------------------------------
'
'Private Sub picWaferGlass2_Click(Index As Integer)
'    Call picWafer_Click(Index)
'End Sub
'----------------------------------------------------------------------------

Private Sub Form_Activate()

    If Not DebugCheck Then
        Me.Top = 0
        Me.Left = 0
    End If
    
End Sub
'----------------------------------------------------------------------------

' ÉtÉHÅ[ÉÄ ÉçÅ[Éh èàóù
Private Sub Form_Load()

    Dim intIp1          As Integer
    Dim intIp2          As Integer
    Dim intMax          As Integer
    Dim intPortCount    As Integer
    Dim intWaferID      As Integer
    Dim intPosIndex     As Integer
    Dim intPortKind     As Integer
    Dim intPosKind      As Integer
    Dim intGlassIdUse   As Integer
    Dim strModel        As String
    Dim strName         As String
    Dim sngTop          As Single
    Dim sngLeft         As Single
    '20221220 allen add "Alt+F4"
    Set m_frmMsgDialog = New frmMsgDialog
    intPortCount% = g_typSystemParam.typWaferMax.intPortCount%
    intWaferID% = g_typSystemParam.typWaferMax.intWaferIdUse%
    strModel$ = g_typSystemParam.typEquipment.strEquipmentModel$
    intGlassIdUse% = g_typSystemParam.typWaferMax.intGlassIdUse%
    
    ' É^ÉCÉ}Å[ãNìÆ
    timMonitorMain.Interval = 10
    timMonitorMain.Enabled = True
    timSubMain.Interval = 50
    timSubMain.Enabled = True

    ' âÊñ ç≈è¨âªéû ÉLÅ[ëÄçÏóLå˜(F12Keyâüâ∫)
    Me.KeyPreview = True

    ' ÉLÉÉÉvÉVÉáÉìê›íË
    With g_typSystemParam   ' allen new 20191111
'        Me.Caption _
'            = Trim$(.typMonitor.strMonitorName$) _
'            & Space$(1) _
'            & Trim$(.typEquipment.strEquipmentProjectCode$) _
'            & Space$(1) _
'            & "[ " & .typEquipment.strEquipmentName$ & " ]"
            Me.Caption _
            = Trim$(.typMonitor.strMonitorName$) _
            & Space$(1) _
            & App.Major & "." & App.Minor & "." & App.Revision _
            & Space$(1) _
            & "[ " & .typEquipment.strEquipmentName$ & " ]"
    End With

    'ÉtÉHÅ[ÉÄÇÃç≈ëÂâª
    Me.Move 0, 0, m_Screen.sngWidth, m_Screen.sngHeight

    ' åªç›åæåÍÇ…àÛÇïtÇØÇÈ
    mnuLanguage(intNowBilingalFlag%).Checked = True

    Call TopSetWindow(Me, HWND_BOTTOM&)

    lblWaferID1(E_StageKind.TurnTableLaser).Caption = "Press."
    lblWaferID1(E_StageKind.TurnTablePeel).Caption = "Press."
            
    Call subIniCassetteGridStyle(VSFlexGrid2)
    
    If intWaferID% = 0 Then
        For intIp1% = frmMonitorMain.uiWfrGls1.LBound To frmMonitorMain.uiWfrGls1.UBound
            lblWaferID1(intIp1%).Caption = "Substrate ID"
        Next intIp1%
    End If
    
    For intIp1% = 0 To intPortCount% - 1
        intPosKind% = g_typSystemParam.typLoadPort(intIp1% + 1).intPosKind%
        lblLUP(intIp1%).Caption = Get_PortName(intPosKind%)
    Next intIp1%
    
    ' Ins. 2015/12/03 by Y.Tanabe ***>
    For intIp1% = 1 To 3
        Call subClearReaderResult(intIp1%)
    Next intIp1%
    ' <***
    
    If Not IsHostSupport() Then
        ' ŒΩƒÇÃµ›◊≤›ï\é¶Çè¡Ç∑
        lblEQstate(5).Visible = False
        lblEQstate1(5).Visible = False
        cmdSgnlRelease.Visible = False
        cmdSgnlRelease.Visible = False
        cmdTapeOnOff.Left = cmdTapeOnOff.Left + cmdTapeOnOff.Width
    End If
    
    If g_typSystemParam.typFunction.intOHTSupport% = 0 Then
        For intIp1% = 0 To intPortCount% - 1
            pnlAccessMode(intIp1%).Visible = False
        Next intIp1%
    End If
    If g_typSystemParam.typFunction.intRFIDSupport% = 0 Then
        For intIp1% = 0 To intPortCount% - 1
            pnlRFIDReadState(intIp1%).Visible = False
            pnlRFIDMode(intIp1%).Visible = False
        Next intIp1%
    End If

    Set frmMsgD = New frmMsgDialog
    Set frmMsgDataClear = New frmMsgDialog
    
    Call Load(g_frmHostMonitor)


    'akliu20240822 insert a winsock component on form name sockCVX
    'create modCCD(commCCD) and link it
    Set commCCD.Winsock = sockCVX
    Call SetcommCCD
    'set commCCD close when unload form


End Sub
'----------------------------------------------------------------------------

' ÉÅÉjÉÖÅ[ê›íË
Public Property Let MenuSetting(ByVal intBilingal As Integer)
    Call setMenuEnglish
    Call setMenuVisible(SYS_DEBUG_FLAG)

End Property
'----------------------------------------------------------------------------

' ÉÅÉjÉÖÅ[ê›íË
Private Sub setMenuVisible(ByVal blnDebug As Boolean)

    Dim intIp1  As Integer
    Dim intMin  As Integer
    Dim intMax  As Integer

    ' É|ÉbÉvÉAÉbÉvÉÅÉjÉÖÅ[ï\é¶Çè¡Ç∑
    mnuPopup.Visible = False

    ' ÉcÅ[ÉãÉoÅ[ÇÃÉ{É^ÉìäÑÇËìñÇƒ
    If SYS_TOUCH_PANEL_ENABLED Then
        Call subChangeVisibleMenu(False)
    End If

    mnuScreens.Enabled = False
    mnuScreens.Visible = False

    ' AccountîFèÿîªíË
    If g_typSystemParam.typOther.intAccountEnable% = 1 Then
        mnuSystem(1).Visible = False
        mnuSystem(6).Visible = False
        mnuLogin(0).Visible = False
        mnuLogin(1).Visible = False
    End If

End Sub
'----------------------------------------------------------------------------

'Private Sub setMenuJapanese()
'    Dim strModel    As String
'
'    strModel$ = g_typSystemParam.typEquipment.strEquipmentModel$
'
'    ' ì˙ñ{åÍ
'    ' ----- SYSTEM Menu -----
'    mnuSystems.Caption = "ÉVÉXÉeÉÄ(&S)"
'    mnuSystem(0).Caption = "ÉAÉJÉEÉìÉg"
'    mnuSystem(1).Caption = "ÉpÉXÉèÅ[Éh"
'    mnuPassword(0).Caption = "ÉpÉXÉèÅ[Éhê›íË"
'    mnuPassword(1).Caption = "ã@î\ÉåÉxÉãê›íË"
'    mnuSystem(2).Caption = "ÉVÉXÉeÉÄì˙ït/éûçè"
'    mnuSystem(3).Caption = "-"
'    mnuSystem(4).Caption = "âÊñ íËã`ê›íË"
'    mnuSystem(5).Caption = "ëÖñºíËã`ê›íË"
'    mnuSystem(6).Caption = "-"
'    mnuSystem(7).Caption = "ÉzÉXÉgí êMê›íË"
'    mnuLogin(0).Caption = "ÉçÉOÉCÉì"
'    mnuLogin(1).Caption = "ÉçÉOÉAÉEÉg"
'    mnuLogin(2).Caption = "-"
'    mnuExitMonitor(0).Caption = "ÉVÉXÉeÉÄèIóπ"
'
'    ' ----- PROCESS Menu -----
'    mnuProcesss.Caption = "ÉvÉçÉZÉX(&P)"
'    mnuProcess(0).Caption = "ÉçÉbÉgî¿ì¸"
'    mnuProcess(1).Caption = "ÉçÉbÉgÇhÇc ì¸óÕ"
'    mnuProcess(3).Caption = "ÉçÉbÉg ï•Ç¢èoÇµ"
'    mnuProcess(4).Caption = "ÉçÉbÉg ëIëï•Ç¢èoÇµ"
'    mnuProcess(5).Caption = "ÉfÅ[É^ÉÅÉìÉeÉiÉìÉX"
'    mnuProcess(6).Caption = "É|ÉWÉVÉáÉiÅ[ï“èW"
'    mnuProcess(7).Caption = "ÉEÉFÉnÉÅÉìÉeÉiÉìÉX"
'    mnuProcess(8).Caption = "ëïíuèÛë‘ï\é¶"
'    mnuProcess(9).Caption = "ÉåÉVÉsÉeÅ[ÉuÉã"
'    mnuProcess(10).Caption = "è¡ãéÉOÉâÉXèÓïÒï\é¶"
'    mnuProcess(11).Caption = "ÉzÉXÉgâÔòbï\é¶"
'    mnuProcess(12).Caption = "ÉAÉâÅ[ÉÄï\é¶"
'    mnuPIOSignalMenu.Caption = "PIOêMçÜ"
'    mnuPopup.Caption = "É|ÉbÉvÉAÉbÉvÉÅÉjÉÖÅ["
'    mnuBatch(0).Caption = "ÉoÉbÉ`óöó"
'    mnuMaintenances.Caption = "ÉfÅ[É^ÉÅÉìÉeÉiÉìÉX"
'    mnuMaintenance(0).Caption = "ÉfÅ[É^çÌèú"
'    mnuMaintenance(1).Caption = "ÉfÅ[É^ï“èW"
'    mnuMaintenanceEdit(0).Caption = "É|ÉWÉVÉáÉìÉfÅ[É^"
'    mnuMaintenanceEdit(1).Caption = "ÉoÉbÉ`ÉfÅ[É^"
'    mnuLotReserves.Caption = "ÉçÉbÉgÉGÉìÉgÉäÅ["
'    mnuLotReserve(0).Caption = "î¿ì¸ÉGÉìÉgÉäÅ["
'    mnuLotReserve(1).Caption = "î¿èoÉGÉìÉgÉäÅ["
'
'    ' ----- EQLIST Menu -----
'    mnuEqLists.Caption = "ëïíuÉäÉXÉg(&L)"
'    mnuEqList(0).Caption = "ÉpÉâÉÅÅ[É^ÉäÉXÉg"
'    mnuParameter(0).Caption = "ê›íËílÉäÉXÉg"
'    mnuParameter(1).Caption = "ëïíuÉäÉXÉg"
'    mnuParameter(2).Caption = "PsiocsNT ÉäÉXÉg"
'    mnuEqList(1).Caption = "ÇªÇÃëº ï\é¶"
'
'    mnuEtcMonitor(0).Caption = "ÉAÉâÅ[ÉÄï\é¶"
'    mnuEtcMonitor(1).Caption = "â∑í≤ã@èÓïÒï\é¶"
'    mnuEtcMonitor(2).Caption = "ÉAÅ[ÉÄèÓïÒï\é¶"
'    mnuEtcMonitor(4).Caption = "ÉXÉçÉbÉgèÓïÒï\é¶"
'    mnuEtcMonitor(5).Caption = "RFIDèÓïÒï\é¶"
'    mnuEtcMonitor(7).Caption = "ÉOÉâÉtï\é¶"
'    mnuEtcMonitor(8).Caption = "ÉpÉCÉvÉâÉCÉìï\é¶"
'    mnuEtcMonitor(9).Caption = "AGVèÛë‘ï\é¶"
'    mnuEtcMonitor(10).Caption = "IOèÛë‘ï\é¶"
'    mnuEtcMonitor(11).Caption = "FFUèÛë‘ï\é¶"
'    mnuEtcMonitor(13).Caption = "ÉAÅ[ÉÄà⁄ìÆéûä‘ï\é¶"
'    mnuEtcMonitor(14).Caption = "É|ÉìÉvèÛë‘ï\é¶"
'    mnuEtcMonitor(16).Caption = "PsiocsNTèÛë‘ï\é¶"
'
'    ' ----- MODE Menu -----
'    mnuModes.Caption = "êÿë÷Ç¶(&M)"
'    mnuMode(0).Caption = "ÉzÉXÉgÉÇÅ[Éhêÿë÷Ç¶"
'    mnuMode(1).Caption = "-"
'    mnuMode(2).Caption = "âtåä∑ êÿë÷Ç¶"
'    mnuMode(3).Caption = "ëÖ égóp/ïségóp êÿë÷Ç¶"
'    mnuMode(4).Caption = "-"
'    mnuMode(5).Caption = "ÉCÉìÉâÉCÉìÉÇÅ[Éhêÿë÷Ç¶"
'
'    ' ----- RECIPE Menu -----
'    mnuRecipes.Caption = "ÉåÉVÉs(&R)"
'    mnuRecipe(0).Caption = "ÉåÉVÉsï“èW"
'    mnuRecipe(1).Caption = "ÉXÉeÉbÉvÇpÇcÇqï“èW"
'    mnuRecipe(2).Caption = "ÉvÉçÉeÉNÉVÉáÉìÉXÉeÉbÉvï“èW"
'    mnuRecipe(3).Caption = "ÉhÉâÉC ÉvÉçÉOÉâÉÄï“èW"
'    mnuRecipe(4).Caption = "-"
'    mnuRecipe(5).Caption = "ÉXÉeÉbÉvÇpÇcÇqï\é¶"
'    mnuRecipe(6).Caption = "ÉvÉçÉeÉNÉVÉáÉìÉXÉeÉbÉvï\é¶"
'
'    ' ----- DATA-BASE Menu -----
'    mnuDataBases.Caption = "óöó(&D)"
'    mnuDataBase(0).Caption = "óöóï\é¶"
'
'    ' ----- HOST Menu -----
'    mnuHosts.Caption = "ÉzÉXÉg(&H)"
'    mnuHost(0).Caption = "ÉzÉXÉgâÔòbï\é¶"
'    mnuHost(1).Caption = "-"
'    mnuHost(2).Caption = "ÉzÉXÉgÉCÉxÉìÉgÉäÉXÉg"
'    mnuHost(3).Caption = "ÉzÉXÉgÉCÉxÉìÉgïÒçê"
'    mnuHost(4).Caption = "ÉzÉXÉgÉAÉâÅ[ÉÄïÒçê"
'    mnuHost(5).Caption = "-"
'    mnuHost(6).Caption = "ÉzÉXÉgÉXÉvÅ[ÉãÉfÅ[É^"
'    mnuHost(7).Caption = "-"
'    mnuHost(8).Caption = "ÉzÉXÉgÉ^Å[É~ÉiÉãÉÅÉbÉZÅ[ÉW"
'    mnuHost(9).Caption = "ÉzÉXÉgÉÅÉbÉZÅ[ÉWï\é¶"
'    mnuHost(10).Caption = "-"
'    mnuHost(11).Caption = "ÉzÉXÉgí êMê›íË"
'
'
'    ' ----- OPERATION KEY Menu -----
'    mnuKeys.Caption = "ÉIÉyÉåÅ[ÉVÉáÉìÉLÅ[(&K)"
'    mnuKey(0).Caption = "ÉuÉUÅ[í‚é~"
'    mnuKey(1).Caption = "ÉAÉâÅ[ÉÄâèú"
'    mnuKey(2).Caption = "-"
'    mnuKey(3).Caption = "ÉEÉFÉnìäì¸ã÷é~"
'    mnuKey(4).Caption = "ÉçÉbÉgî¿ì¸ã÷é~"
'
'    ' ----- SCREEN Menu -----
'    mnuScreens.Caption = "âÊñ (&C)"
'
'    ' ----- ABOUT Menu -----
'    mnuAbouts.Caption = "ÇªÇÃëº(&A)"
'    mnuLanguages.Caption = "åæåÍ"
'    mnuLanguage(0).Caption = "âpåÍ"
'    mnuLanguage(1).Caption = "ì˙ñ{åÍ"
'    mnuAbout(1).Caption = "ÉoÅ[ÉWÉáÉìèÓïÒ"
'
'    ' ----- DEBUG Menu -----
'    mnuDebugs.Caption = "ÉfÉoÉbÉO"
'
'    frmSlotInfo.Caption = "[ÉXÉçÉbÉgèÓïÒ]"
'
'    frmLaser.Caption = "[ÉåÅ[ÉUÅ[ÉÜÉjÉbÉg]"
'    frmPeeling.Caption = "[ÉsÅ[ÉãÉÜÉjÉbÉg]"
'
'    lblLUPCover1(0).Caption = "ÉJÉoÅ["
'    lblLUPCover1(1).Caption = "ÉJÉoÅ["
'    lblLaserONOFF.Caption = "-----"
'    lblLaserONOFF.BackColor = vbWhite
'
'
'End Sub
'----------------------------------------------------------------------------

Private Sub setMenuEnglish()
    Dim strModel    As String

    strModel$ = g_typSystemParam.typEquipment.strEquipmentModel$
    
    ' âpåÍ
    ' ----- SYSTEM Menu -----
    mnuSystems.Caption = "SYSTEM(&S)"
    mnuSystem(0).Caption = "Account"
    mnuSystem(1).Caption = "Password"
    mnuPassword(0).Caption = "Password Setting"
    mnuPassword(1).Caption = "Function Setting"
    mnuSystem(2).Caption = "System Clock"
    mnuSystem(3).Caption = "-"
    mnuSystem(4).Caption = "Display Design Setting"
    mnuSystem(5).Caption = "BathName Setting"
    mnuSystem(6).Caption = "-"
    mnuSystem(7).Caption = "HSMS Communication Parameter"
    mnuLogin(0).Caption = "Login"
    mnuLogin(1).Caption = "Logout"
    mnuLogin(2).Caption = "-"
    mnuExitMonitor(0).Caption = "System Exit"

    ' ----- PROCESS Menu -----
    mnuProcesss.Caption = "PROCESS(&P)"
    mnuProcess(0).Caption = "Load-In"
    mnuProcess(1).Caption = "Foup-ID Input"
    mnuProcess(3).Caption = "Foup Cancel"
    mnuProcess(4).Caption = "Foup Out Select"
    mnuProcess(5).Caption = "Data Maintenance"
    mnuProcess(6).Caption = "Positioner Editor"
    mnuProcess(7).Caption = "Wafer Maintenance"
    mnuProcess(8).Caption = "Process Glass Information"
    mnuProcess(9).Caption = "Recipe Table"
    mnuProcess(10).Caption = "Erase Glass Data Monitor"
    mnuProcess(11).Caption = "HSMS Communication Monitor"
    mnuProcess(12).Caption = "EQ Alarm Monitor"
    mnuPIOSignalMenu.Caption = "PIO Signal Screen"
    mnuPopup.Caption = "Popup Menu"
    mnuBatch(0).Caption = "Batch History"
    mnuMaintenances.Caption = "Data Maintenance"
    mnuMaintenance(0).Caption = "Data Erase"
    mnuMaintenance(1).Caption = "Data Edit"
    mnuMaintenanceEdit(0).Caption = "Position Data"
    mnuMaintenanceEdit(1).Caption = "Batch Data"
    mnuLotReserves.Caption = "Foup Reserve"
    mnuLotReserve(0).Caption = "Input Reserve"
    mnuLotReserve(1).Caption = "Output Reserve"

    ' ----- EQLIST Menu -----
    mnuEqLists.Caption = "EQLIST(&L)"
    mnuEqList(0).Caption = "Parameter List"
    mnuParameter(0).Caption = "Set-Value List"
    mnuParameter(1).Caption = "Equipment List"
    mnuParameter(2).Caption = "PsiocsNT List"
    mnuEqList(1).Caption = "Etc Monitor"
    mnuEtcMonitor(0).Caption = "Alarm List"
    mnuEtcMonitor(1).Caption = "Rex Analog Information"
    mnuEtcMonitor(2).Caption = "Flow Analog Information"
    mnuEtcMonitor(3).Caption = "Other Analog Information"
    mnuEtcMonitor(4).Caption = "Arm Information"
    mnuEtcMonitor(5).Caption = "-"
    mnuEtcMonitor(6).Caption = "Slot Information"
    mnuEtcMonitor(7).Caption = "RFID Information"
    mnuEtcMonitor(8).Caption = "-"
    mnuEtcMonitor(9).Caption = "Graph Monitor"
    mnuEtcMonitor(10).Caption = "Pipeline Monitor"
    mnuEtcMonitor(11).Caption = "AGV Monitor"
    mnuEtcMonitor(12).Caption = "IO Monitor"
    mnuEtcMonitor(13).Caption = "FFU Monitor"
    mnuEtcMonitor(14).Caption = "-"
    mnuEtcMonitor(15).Caption = "Arm Moving Time"
    mnuEtcMonitor(16).Caption = "Pump Status"
    mnuEtcMonitor(17).Caption = "-"
    mnuEtcMonitor(18).Caption = "PsiocsNT Schedule"
    ' ---

    ' ----- MODE Menu -----
    mnuModes.Caption = "MODE(&M)"
    mnuMode(0).Caption = "HOST Mode"
    mnuMode(1).Caption = "-"
    mnuMode(2).Caption = "Bath Chemical Change"
    mnuMode(3).Caption = "Bath On/Off Change"
    mnuMode(4).Caption = "-"
    mnuMode(5).Caption = "In-Line Mode"

    ' ----- RECIPE Menu -----
    mnuRecipes.Caption = "RECIPE(&R)"
    mnuRecipe(0).Caption = "Recipe Editor"
    mnuRecipe(1).Caption = "Step QDR Editor"
    mnuRecipe(2).Caption = "Protection Step Editor"
    mnuRecipe(3).Caption = "Dry Program Editor"
    mnuRecipe(4).Caption = "-"
    mnuRecipe(5).Caption = "Step QDR Viewer"
    mnuRecipe(6).Caption = "Protection Step Viewer"

    ' ----- DATA-BASE Menu -----
    mnuDataBases.Caption = "DATA-BASE(&D)"
    mnuDataBase(0).Caption = "DataBase Utility"

    ' ----- HOST Menu -----
    mnuHosts.Caption = "HOST MENU(&H)"
    mnuHost(0).Caption = "Host RealMessage List"
    mnuHost(1).Caption = "-"
    mnuHost(2).Caption = "Host Event List"
    mnuHost(3).Caption = "Host Event Enable"
    mnuHost(4).Caption = "Host AlarmEvent Enable"
    mnuHost(5).Caption = "-"
    mnuHost(6).Caption = "Host Spool Data"
    mnuHost(7).Caption = "-"
    mnuHost(8).Caption = "Host Terminal Request"
    mnuHost(9).Caption = "Host Terminal Viewer"
    mnuHost(10).Caption = "-"
    mnuHost(11).Caption = "Host Parameter Setting"


    ' ----- OPERATION KEY Menu -----
    mnuKeys.Caption = "OPERATION KEY(&K)"
    mnuKey(0).Caption = "Buzzer Off"
    mnuKey(1).Caption = "Alarm Reset"
    mnuKey(2).Caption = "-"
    mnuKey(3).Caption = "Foup Stop"
    mnuKey(4).Caption = "Input Stop"

    ' ----- SCREEN Menu -----
    mnuScreens.Caption = "SCREEN(&C)"

    ' ----- ABOUT Menu -----
    mnuAbouts.Caption = "ABOUT(&A)"
    mnuLanguages.Caption = "Language"
    mnuLanguage(0).Caption = "English"
    mnuLanguage(1).Caption = "Japanese"
    mnuAbout(1).Caption = "About"

    ' ----- DEBUG Menu -----
    mnuDebugs.Caption = "DEBUG"

    frmSlotInfo.Caption = "[ SlotInfo ]"
    frmLaser.Caption = "[ Laser ]"
    frmPeeling.Caption = "[ Peeling ]"
    lblLUPCover1(0).Caption = "Cover"
    lblLUPCover1(0).Caption = "Cover"
    lblLaserONOFF.Caption = "-----"
    lblLaserONOFF.BackColor = vbWhite

End Sub
'----------------------------------------------------------------------------

' UPSÉVÉÉÉbÉgÉ_ÉEÉìèàóù
Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
'*** ==================================================================== ***
'*** ÇtÇoÇräƒéãÉ^ÉXÉNÇ©ÇÁèIóπóvãÅÇÇnÇrÇ…ëóÇËÅAÇ±ÇÃÉCÉxÉìÉgÇéÛÇØÇΩèÍçáÅA ***
'*** ãŸã}í‚é~Çé¿é{Ç∑ÇÈÇΩÇﬂÅAÇbÇèÇçÇoÇèÇíÇîÇ…ëŒÇ∑ÇÈÇbÇåÇèÇìÇÖëÄçÏÇÕ       ***
'*** é¿é{ÇµÇ»Ç¢édólÇ∆Ç∑ÇÈ                                                 ***
'*** UnloadMode : vbFormControlMenu  0:’∞ªﬁ∞Ç™Ã´∞—ÇÃ∫›ƒ€∞Ÿ“∆≠∞ÇÃ          ***
'***                                  [ï¬Ç∂ÇÈ]Ç∏ÿØ∏ÇµÇ‹ÇµÇΩÅB            ***
'***              vbAppWindows       2:åªç›ÇÃWindowsæØºÆ›Ç™èIóπÇµÇ‹Ç∑ÅB   ***
'***              vbAppTaskManager   3:WindowsÇÃ¿Ω∏œ»∞ºﬁ¨Ç…ÇÊÇ¡Çƒ         ***
'***                                   ±Ãﬂÿπ∞ºÆ›Ç™ï¬Ç∂ÇÁÇÍÇ‹Ç∑ÅB          ***
'*** ==================================================================== ***
    Dim intRet          As Integer
        ' èIóπóvàˆîªíË(ï¬Ç∂ÇÈ∏ÿØ∏,WindowsæØºÆ›èIóπ,¿Ω∏œ»∞ºﬁ¨Ç©ÇÁÇÃ∏€∞ΩﬁîªíË)
    If UnloadMode = vbFormControlMenu _
    Or UnloadMode = vbAppWindows _
    Or UnloadMode = vbAppTaskManager Then
        '
        Call SysUpsExitMonitorRequest(True) ' *** èIóπéËèáÇì•Ç‹Ç∏èIóπÇ∑ÇÈ
        '
    End If
End Sub
'----------------------------------------------------------------------------

' ÉtÉHÅ[ÉÄÉTÉCÉYç≈ëÂâªÉLÅ[èàóù
Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF12 Then
        Me.WindowState = vbNormal
        Me.Top = 0
        Me.Left = 0
    End If
    ' 20230307 allen alt+F4
        If Shift = 4 And KeyCode = 115 Then
'        Form1.Show
        KeyCode = 0
        'zsubDispDialog
        Call ShowAltF4Dialog("", "Are you sure to shutdown the system?")
    End If
End Sub
'----------------------------------------------------------------------------

Private Sub mfrmInformation_InfoExitEvent()

    ' è⁄ç◊ÉtÉHÅ[ÉÄ èIóπèàóù
    Set mfrmInformation = InformationFormHide(mfrmInformation)

End Sub
'----------------------------------------------------------------------------

Private Sub pnlTitle_Click()

End Sub

Private Sub mnuSyspara_Click(Index As Integer)

    Select Case Index
    Case 0              ' Recipe Editor
        Call ExecuteSubWindow(eSysPara, True)
    End Select

End Sub

' ÉÇÉjÉ^Å[ÉÅÉCÉì É^ÉCÉ}Å[
Private Sub timMonitorMain_Timer()

    '--------------------------billy 0215-------------------------- ' 20230323 allen mark
'    If bCancelJob Then
'        Call CancelJobFinish
'        intCancelJob = intCancelJob + 1
'
'        If intCancelJob = 10 Then
'            intCancelJob = 0
'            bCancelJob = False
'        End If
'    End If

    '--------------------------billy 0215--------------------------
    
    Me.Text1 = g_LaserOffset
    Me.Text2 = g_LaserOffset2

    Dim strTempMess1 As String
    Dim strTempMess2 As String
    Dim lngPortN     As Long
    Static strTempMess3 As String
    strTempMess1$ = ""
    strTempMess2$ = ""

    timMonitorMain.Enabled = False
    
    If fncServiceWatch(1, DEF_SERVICEWATCH) = False Then
        strTempMess1$ = " [" & Format$(Date$, "yyyymmdd") & Format$(time$, "hhmmss") & "]"
        Call ServiceTimeUpWrite("SysMainLoop  Start Timeup", strTempMess3$ & strTempMess1$)
    End If

    strTempMess2$ = " [" & Format$(Date$, "yyyymmdd") & Format$(time$, "hhmmss") & "] -"

    Call SysMainLoop        ' ?ÉjÉ^Å[?ÉC???
    
    strTempMess1$ = " [" & Format$(Date$, "yyyymmdd") & Format$(time$, "hhmmss") & "]"

    If fncServiceWatch(1, DEF_SERVICEWATCH) = False Then
        Call ServiceTimeUpWrite("SysMainLoop    End Timeup", strTempMess2$ & strTempMess1$)
    End If

    strTempMess3$ = " [" & Format$(Date$, "yyyymmdd") & Format$(time$, "hhmmss") & "] -"
    Dim intEMOR As Integer  ' allen 20190826
    ' allen 20190826 add
    Dim lngPlcAddr          As Long
    Dim intWord             As Integer
    Dim intBit              As Integer

    ' ÿ∂ ﬁÿ∞ï\é¶óvãÅ
    lngPlcAddr& = 30032 'R30032 'D21000&
    intBit% = &H1
'    intWord% = fncGetMelsecData_Word(lngPlcAddr&)
    intWord = fncGetMelsecData_Word(lngPlcAddr&, False, enumMelsecDevice.emdDeviceR)
    ' allen 20190826 -----------------------------------------------------------------------------------------
    'steven 20170808 [warning emo] top
    If (Not g_blnDataLink) Then
        If g_lngComError = 0 Then
            If Me.lblState(9).Caption <> "" And Me.lblSlot(9).Caption <> "" Then 'billy 0815
                If fncGetMelsecData_Word(10345&, False, enumMelsecDevice.emdDeviceR) > 0 And (intWord% And intBit%) <> 0 Then ' allen 20190826 modify 'billy 0715
'                   If (intWord% And intBit%) <> 0 Then  ' 20190826 allen add
                    intEMOR = fncGetMelsecData_Word(10345&, False, enumMelsecDevice.emdDeviceR)
                    Call zsubLog("EMOR (R10345) Value", "RValue : " & intEMOR, True)
                    Call frmMsgBox.ShowMessageBox("EMO", "Warning!" & Chr(13) & "Staubli Robot has Glass." & Chr(13) & "Please remove Glass from Robot." & Chr(13) & "Before press EMO reset.", 0)
                    g_lngComError = 1
                End If
            End If
        End If

    Else
        g_lngComError = 0
    End If

    'steven 20170808 [warning emo] down
    'steven 20170814 top
    If g_lngChkAscModeOK(1) = 1 Then Call Check_AcsModeOK(1, g_blnChangeMode(1))
    If g_lngChkAscModeOK(2) = 1 Then Call Check_AcsModeOK(2, g_blnChangeMode(2))
    If g_lngChkAscModeOK(3) = 1 Then Call Check_AcsModeOK(3, g_blnChangeMode(3))
    If g_lngChkAscModeOK(4) = 1 Then Call Check_AcsModeOK(4, g_blnChangeMode(4))
    'steven 20170814 down
    
    ' allen 20190730 GUI CJID -> LOTID reset
    If lblSlotInfo1(0).Caption = "" Then
        frmMonitorMain.lblLotID(1).Caption = "----------------"
    End If

    If lblSlotInfo1(1).Caption = "" Then
        frmMonitorMain.lblLotID(2).Caption = "----------------"
    End If

    ' allen ----------------------------------------------------------
    
    timMonitorMain.Enabled = True


    
End Sub
'----------------------------------------------------------------------------

Private Sub timSubMain_Timer()

    Dim strTempMess1 As String
    Dim strTempMess2 As String

    Static strTempMess3 As String

    strTempMess1$ = ""
    strTempMess2$ = ""

    timSubMain.Enabled = False

    If fncServiceWatch(2, DEF_SERVICEWATCH) = False Then
        strTempMess1$ = " [" & Format$(Date$, "yyyymmdd") & Format$(time$, "hhmmss") & "]"
        Call ServiceTimeUpWrite("HostMainLoop Start Timeup", strTempMess3$ & strTempMess1$)
    End If
    strTempMess2$ = " [" & Format$(Date$, "yyyymmdd") & Format$(time$, "hhmmss") & "] -"
    strTempMess1$ = " [" & Format$(Date$, "yyyymmdd") & Format$(time$, "hhmmss") & "]"

    If fncServiceWatch(2, DEF_SERVICEWATCH) = False Then
        Call ServiceTimeUpWrite("HostMainLoop End   Timeup", strTempMess2$ & strTempMess1$)
    End If

    Call WindowLockProcNormal(0, SYS_MAINMENU_HEIGHT&)

    timSubMain.Enabled = True

    ' É^ÉCÉ}Å[ÇèoÇÈéûÇÃéûä‘ÇãLò^
    strTempMess3$ = " [" & Format$(Date$, "yyyymmdd") & Format$(time$, "hhmmss") & "] -"

End Sub

Private Sub Form_Unload(Cancel As Integer)
    
    Dim intMax  As Integer
    Dim intLp   As Integer
    
    Set frmMsgD = New frmMsgDialog
    If TypeName(frmMsgD) <> "Nothing" Then
        Set frmMsgD = Nothing
    End If

    Set frmMsgDataClear = New frmMsgDialog
    If TypeName(frmMsgDataClear) <> "Nothing" Then
        Set frmMsgDataClear = Nothing
    End If

    ' è⁄ç◊ÉtÉHÅ[ÉÄ èIóπèàóù
    Set mfrmInformation = InformationFormHide(mfrmInformation)
    
        'akliu20240822 insert
    commCCD.Winsock.Close

End Sub
'----------------------------------------------------------------------------

' Systems Menu Click
Private Sub mnuSystems_Click()

    Dim int1        As Integer
    Dim strName     As String
    Dim clsAccount  As CAccount

    Set clsAccount = New CAccount

    Call GetCurrentLoginAccount(clsAccount)     ' åªç›ÉAÉJÉEÉìÉgÇÃéÊìæ

    strName$ = mnuLogin(1).Caption
    int1% = InStr(strName$, " - ")
    If int1% > 0 Then
        strName$ = Left$(strName$, (int1% - 1))
    End If

    If Len(clsAccount.Name) > 0 Then
        ' ÉçÉOÉCÉìíÜ
        mnuLogin(0).Enabled = False
        mnuLogin(1).Enabled = True
        mnuLogin(1).Caption = strName$ & " - " & clsAccount.Name
    Else
        ' ÉçÉOÉCÉìÇµÇƒÇ¢Ç»Ç¢
        mnuLogin(0).Enabled = True
        mnuLogin(1).Enabled = False
        mnuLogin(1).Caption = strName$
    End If

    Set clsAccount = Nothing

End Sub
'----------------------------------------------------------------------------

' LOG-IN and LOG-OUT
' ÉcÅ[ÉãÉoÅ[ÇÃÉ{É^ÉìäÑÇËìñÇƒ
Public Sub mnuLogin_Click(Index As Integer)

    Dim intResult       As Integer
    Dim intTime         As Integer
    Dim strCaption      As String
    Dim strMessage      As String
    Dim strOpENG        As String
    Dim strOpJPN        As String
    Dim strAccountName  As String
    Dim clsAccount      As CAccount

    intTime = 3000

    If Index = 0 Then

        ' LOG-IN
        m_hLogin% = GetNewLoginHandle%()
        If m_hLogin% <> -1 Then
            Set M_LoginForm = GetLoginFormInstance(m_hLogin)
            intResult% = LoginCheck%(m_hLogin)
        End If

    ElseIf Index = 1 Then
        '
        ' LOG-OUT OK?
        If fncGetActivSubWindow() > 1 Then
            '
            ' NG
            strCaption = "LOG-OUT IMPOSSIBLE."
            strMessage = "It is not possible to log out. Please shut all windows."
            '
            ' ÉGÉâÅ[ÉÅÉbÉZÅ[ÉWï\é¶
            Call frmMsgBox.ShowMessageBox(strCaption, strMessage, intTime)
            '
        Else
            '
            Set clsAccount = New CAccount
            '
            Call GetCurrentLoginAccount(clsAccount)     ' åªç›ÉAÉJÉEÉìÉgÇÃéÊìæ
            strAccountName$ = clsAccount.Name
            '
            Set clsAccount = Nothing
            '
            strOpENG$ = "Logout : " & strAccountName$
            strOpJPN$ = "Logout : " & strAccountName$        '"ÉçÉOÉAÉEÉg : " & strAccountName$
            
            intResult% = fncWriteOpLog("LOG OUT", "LOG OUT", _
                strOpENG$, strOpJPN$, "0", _
                GetCurrentLoginUserName$, intNowBilingalFlag%)
                    
            ' ’∞ªﬁÇ…ä÷ÇÌÇÁÇ∏,€∏ﬁ±≥ƒéûÇÕºΩ ﬂ◊Œﬁ¿›ÇîÒï\é¶Ç…Ç∑ÇÈ
            frmSystemMenu.cmdCommand(enumSystemMenuCommandNo.eSYSPARAMENU).Visible = False

            ' OK
            Set clsAccount = New CAccount
            clsAccount.Name = ""
            Call SetCurrentLoginAccount(clsAccount)
            Set clsAccount = Nothing

            ' ’∞ªﬁ⁄ÕﬁŸê›íË
            Call fncSetUserLevel(1)

            If (Not DebugCheck()) Then
                Call SystemWindowLock(True)
            End If

        End If
        '
    End If

End Sub
'----------------------------------------------------------------------------

' System Menu
Private Sub mnuSystem_Click(Index As Integer)
    Select Case Index
    Case 0                  ' Account Edit ãNìÆ
        Call ExecuteSubWindow(eAccountEditor, True)
    Case 2                  ' Clock Setting ãNìÆ
        Call ExecuteSubWindow(eClockSetting, True)
    Case 6
        Call ExecuteSubWindow(eHostParaEditFunc, True)
    End Select
End Sub
'----------------------------------------------------------------------------

' Exit Monitor
Private Sub mnuExitMonitor_Click(Index As Integer)

    ' ÉÇÉjÉ^èIóπ
    Call ExecuteSubWindow(eMonirorExit, True)

End Sub
'----------------------------------------------------------------------------

' Process Menu
Private Sub mnuProcess_Click(Index As Integer)

    Select Case Index
    Case 11
        Call ExecuteSubWindow(eHostRealMesList, True)  ' HSMS Communication Monitor
    Case 12
        Call ExecuteSubWindow(eAlarms, True)        ' Alarms Function
    End Select

End Sub
'----------------------------------------------------------------------------

' ÇªÇÃëº ÉÇÉjÉ^
Private Sub mnuEtcMonitor_Click(Index As Integer)

    Select Case Index
    Case 0              ' Alarms
        Call ExecuteSubWindow(eAlarms, True)

    End Select

End Sub
'----------------------------------------------------------------------------


' Mode Menu
Private Sub mnuMode_Click(Index As Integer)

    Select Case Index
    Case 0              ' Mode Change
        Call ExecuteSubWindow(eModeChange, True)
    Case 4              ' In-Line Mode
        Call ExecuteSubWindow(enumAccountNo.eInlineMode, True)
    End Select

End Sub
'----------------------------------------------------------------------------

' Recipe Menu
Private Sub mnuRecipe_Click(Index As Integer)

    Select Case Index
    Case 0              ' Recipe Editor
        Call ExecuteSubWindow(eRecipeEditor, True)
    End Select

End Sub
'----------------------------------------------------------------------------

' DB Utility Menu
Private Sub mnuDataBase_Click(Index As Integer)

    Select Case Index
    Case 0          ' DBÉÜÅ[ÉeÉBÉäÉeÉBãNìÆ
        Call ExecuteSubWindow(eHistoryUtility, True)
    End Select

End Sub
'----------------------------------------------------------------------------

' Host Menu
Private Sub mnuHost_Click(Index As Integer)

    Select Case Index
        Case 0          ' Real Message List
            Call ExecuteSubWindow(eHostRealMesList, True)
        Case 9          ' Terminal Viewer
            Call ExecuteSubWindow(eHostTerminalView, True)
        Case 11         ' Parameter Setting
            Call ExecuteSubWindow(eHostParaEditFunc, True)
    End Select

End Sub
'----------------------------------------------------------------------------

' Operation Keys
' ÉcÅ[ÉãÉoÅ[ÇÃÉ{É^ÉìäÑÇËìñÇƒ
Public Sub mnuKey_Click(Index As Integer)
    Select Case Index%
        Case 0
            Call OperationKeyPanelService%(vbKeyF1, 0)
        Case 1
            Call OperationKeyPanelService%(vbKeyF2, 2)
        Case 3
            Call OperationKeyPanelService%(vbKeyF3, 2)
        Case 4
            Call OperationKeyPanelService%(vbKeyF4, 2)

        Case 6
            Call OperationKeyPanelService%(vbKeyF8, 2)
        Case 7
            Call OperationKeyPanelService%(vbKeyF1, 2)
        Case 9
            Call OperationKeyPanelService%(vbKeyF2, 3)
        Case 10
            Call OperationKeyPanelService%(vbKeyF3, 3)
        Case 11
            Call OperationKeyPanelService%(vbKeyF4, 3)
        Case 12
            Call OperationKeyPanelService%(vbKeyF5, 2)
        Case 13
            Call OperationKeyPanelService%(vbKeyF6, 2)
        Case 14
            Call OperationKeyPanelService%(vbKeyF7, 2)
    End Select

End Sub
'----------------------------------------------------------------------------


' ÉçÉOÉCÉìéûÇ… "Account" Ç∆ "Password" îFèÿÇ™Ç∑ÇÒÇæÇÁEventÇ™î≠ê∂Ç∑ÇÈ
Private Sub M_LoginForm_AuthTerminate(enmResult As AccountAuthResultConst, _
                                        clsAccount As CAccount)
    Dim Iret                As Integer
    Dim intNo               As Integer
    Dim intSubFuncCode      As Integer
    Dim intSubPageCode      As Integer
    Dim intLoginFunctionNo  As Integer
    Dim blnMessFlag         As Boolean
    Dim blnResult           As Boolean
    Dim bFindResult         As Boolean
    Dim strMsg              As String
    Dim strOpLogENG         As String
    Dim strOpLogJPN         As String

    Call ReleaseLoginHandle(m_hLogin)   ' Handle äJï˙
    Set M_LoginForm = Nothing           ' ÉtÉHÅ[ÉÄÉCÉìÉXÉ^ÉìÉXäJï˙

    Select Case enmResult

        Case AC_AUTH_OK                 ' LOG-IN ê¨å˜
            ' ÉJÉåÉìÉg ÉAÉJÉEÉìÉgÇÃê›íË
            Call SetCurrentLoginAccount(clsAccount)

            If g_typSystemParam.typOther.intAccountEnable% = 1 Then

                With m_LoginFunction(m_hLogin%)
                    intNo% = .intFunctionNO%
                    intSubFuncCode% = .intFunctionCode%
                    intSubPageCode% = .intPageCode%
                    intLoginFunctionNo% = .intLoginFunctionNo%
                    blnMessFlag = .blnMesCode
                End With

                If intLoginFunctionNo% > 0 Then

                    ' ã@î\ñàÇÃÉçÉOÉCÉìÉÜÅ[ÉUÅ[ñºê›íË
                    Call SetFunctionLoginUserName(intNo%, clsAccount.Name)

                    ' äOïîÉÇÉWÉÖÅ[ÉãÇ…îFèÿäÆóπÇí ím
                    Call subFunctionLoginAuthTerminated(intLoginFunctionNo%, True, intSubFuncCode%)
                    ' åªç›AccountÇ…å†å¿Ç™óLÇÈÇ©ÇîFèÿÇ∑ÇÈ
                    blnResult = CheckExecuteEnabled(intNo%)
                    If blnResult Then
                        ' îFèÿê¨å˜
                        Call subFunctionLoginAuthTerminated( _
                            intLoginFunctionNo%, True, intSubFuncCode%)
                    Else

                        strMsg$ = "There is no executed authority."

                        Call subFunctionLoginAuthTerminated( _
                            intLoginFunctionNo%, False, intSubFuncCode%, strMsg$)
                    End If


                Else

                    ' åªç›AccountÇ…å†å¿Ç™óLÇÈÇ©ÇîFèÿÇ∑ÇÈ
                    blnResult = CheckExecuteEnabled(intNo%)

                    If blnResult Then
                        ' ä˘Ç…îFèÿÇ™äÆóπÇµÇƒÇ¢ÇÈÇ©éÊìæ(ÉtÉHÅ[ÉÄÇ™äJÇ¢ÇƒÇ¢ÇÈÇ©)
                        bFindResult = CheckSubWindow(intNo%, intSubFuncCode%, intSubPageCode%, blnMessFlag)
                        ' ÉtÉHÅ[ÉÄÇäJÇ≠
                        strMsg$ = ActivateSubWindow(intNo%, intSubFuncCode%, intSubPageCode%, blnMessFlag, bFindResult)
                    Else
                        If blnMessFlag Then
                        
                            strMsg$ = "There is no executed authority."
                            
                        End If
                    End If

                    ' ÉGÉâÅ[ÉÅÉbÉZÅ[ÉW
                    If LenB(strMsg$) > 0 Then
                        Call frmMsgBox.ShowMessageBox(, strMsg$, 5000)

                    Else
                        ' ã@î\ñàÇÃÉçÉOÉCÉìÉÜÅ[ÉUÅ[ñºê›íË
                        Call SetFunctionLoginUserName(intNo%, clsAccount.Name)
                    End If
                End If
            Else

                If (Not DebugCheck()) Then
                    'Debug Modeà»äOÇ≈Ç‡SuperUserÇÕâèúÇ∑ÇÈ
                    If clsAccount.Name = DEF_SV_ACCOUNT Then
                        Call SystemWindowLock(False)
                    End If
                End If

                If SYS_DEBUG_FLAG Or clsAccount.Name = DEF_SV_ACCOUNT Then
                    mnuMaintenance(1).Enabled = True
                    mnuMaintenance(1).Visible = True
                    mnuSyspara(0).Enabled = True
                    mnuSyspara(0).Visible = True
                    frmSystemMenu.cmdCommand(enumSystemMenuCommandNo.eSYSPARAMENU).Visible = True
                    '
                ElseIf SYS_DEBUG_FLAG Or GetCurrentLoginUserNo% = DEF_MAKER_ACCOUNT Then
                    mnuSyspara(0).Enabled = True
                    mnuSyspara(0).Visible = True
                    frmSystemMenu.cmdCommand(enumSystemMenuCommandNo.eSYSPARAMENU).Visible = True
                    
                Else
                    mnuMaintenance(1).Enabled = False
                    mnuMaintenance(1).Visible = False
                End If

                strOpLogENG$ = "Login name : " & clsAccount.Name
                strOpLogJPN$ = "Login name : " & clsAccount.Name       '"ÉçÉOÉCÉìñº : " & clsAccount.Name
                
                
                Iret% = fncWriteOpLog("LOG IN", "LOG IN", _
                        strOpLogENG$, strOpLogJPN$, "0", _
                        GetCurrentLoginUserName$, intNowBilingalFlag%)

            End If

        Case AC_AUTH_NG                 ' LOG-IN é∏îs

            If g_typSystemParam.typOther.intAccountEnable% = 1 And _
               g_typSystemParam.typOther.intFunctionAccountEnable% = 1 Then
                With m_LoginFunction(m_hLogin%)
                    intNo% = .intFunctionNO%
                    intSubFuncCode% = .intFunctionCode%
                    intSubPageCode% = .intPageCode%
                    intLoginFunctionNo% = .intLoginFunctionNo%
                    blnMessFlag = .blnMesCode
                End With
                If intLoginFunctionNo% > 0 Then

                    ' äOïîÉÇÉWÉÖÅ[ÉãÇ…îFèÿé∏îsÇí ím
                    Call subFunctionLoginAuthTerminated(intLoginFunctionNo%, False, intSubFuncCode%)
                End If
            End If

        Case Else
            ' ó\ä˙ÇπÇ ÉGÉâÅ[
    End Select

End Sub
'----------------------------------------------------------------------------

' Functioné¿çséûîFèÿéûÇ…ÅAÉÜÅ[ÉeÉBÉäÉeÉBÇ…îFèÿäÆóπÇïÒçêÇ∑ÇÈ
Private Sub subFunctionLoginAuthTerminated( _
    ByVal intLoginFunctionNo As Integer, _
    ByVal blnResultFlag As Boolean, _
    Optional ByVal intFunctionCode As Integer = 0, _
    Optional ByVal strErrorMessage As String = "")

    Dim intResult           As Integer
    Dim strFlag             As String
    Dim strCmd              As String

    Select Case blnResultFlag
    Case True
        strFlag$ = "1"
    Case Else
        strFlag$ = "0"
    End Select


    Select Case intLoginFunctionNo%
    Case eParameterSaveFunction.sftFncAuthSaveEq, _
         eParameterSaveFunction.sftFncAuthFileEq, _
         eParameterSaveFunction.sftFncAuthSaveSetValue, _
         eParameterSaveFunction.sftFncAuthFileSetValue, _
         eParameterSaveFunction.sftFncAhthSavePsiocs, _
         eParameterSaveFunction.sftFncAuthFilePsiocs
    End Select

End Sub
'----------------------------------------------------------------------------

' About Menu
' ÉcÅ[ÉãÉoÅ[ÇÃÉ{É^ÉìäÑÇËìñÇƒ
Public Sub mnuAbout_Click(Index As Integer)

    Dim strIconFile As String

    strIconFile$ = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_ICN_DIR$ & SYS_MAIN_ICON$

    Select Case Index
        Case 1
            Set mfrmInformation _
            = fncInformationFormShow(mfrmInformation, strIconFile$, intNowBilingalFlag%, Me)
        Case Else
    End Select

End Sub
'----------------------------------------------------------------------------

' Languege Menu
' ÉcÅ[ÉãÉoÅ[ÇÃÉ{É^ÉìäÑÇËìñÇƒ
Public Sub mnuLanguage_Click(Index As Integer)

    Call SetLanguage(Index)

End Sub
'----------------------------------------------------------------------------

' åæåÍêÿë÷Ç¶
Private Sub SetLanguage(ByVal intBilingal As Integer)

    Dim intLp       As Integer
    Dim intMax      As Integer
    Dim strOpLogENG As String
    Dim strOpLogJPN As String

    intNowBilingalFlag = intBilingal

    '--- Ç∑Ç◊ÇƒÉ`ÉFÉbÉNÇÇÕÇ∏Ç∑
    intMax% = (mnuLanguage.Count - 1)
    For intLp = 0 To intMax%
        mnuLanguage(intLp).Checked = False
    Next intLp

    '--- CheckÇÇ¬ÇØÇÈ
    If intNowBilingalFlag >= 0 And intNowBilingalFlag < mnuLanguage.Count Then
        mnuLanguage(intNowBilingalFlag).Checked = True
    End If

    'ÉÅÉjÉÖÅ[ÇÃçƒï`âÊ
    Me.MenuSetting() = intNowBilingalFlag

    If g_typSystemParam.typOther.intBilingal% <> intNowBilingalFlag% Then
            '*** âpåÍÉÇÅ[Éh
            strOpLogENG$ = "English mode change."
            strOpLogJPN$ = "English mode change."      '''"âpåÍåÍÉÇÅ[ÉhêÿÇËë÷Ç¶"
        intLp% = fncWriteOpLog("LANGUAGE CHANGE", "LANGUAGE CHANGE", _
            strOpLogENG$, strOpLogJPN$, "0", _
            GetCurrentLoginUserName$, intNowBilingalFlag%)
    End If

    ' ÉoÉCÉäÉìÉKÉãÉtÉâÉOê›íË
    g_typSystemParam.typOther.intBilingal = intNowBilingalFlag

    ' âÊñ çƒï`é óvãÅ
    ptySetRedraw = True

End Sub
'----------------------------------------------------------------------------

' Screen Menu
' ÉcÅ[ÉãÉoÅ[ÇÃÉ{É^ÉìäÑÇËìñÇƒ
Public Sub mnuScreen_Click(Index As Integer)
    Call SetScreen(Index)

End Sub
'----------------------------------------------------------------------------

' âÊñ êÿë÷Ç¶
Public Sub SetScreen(ByVal intScreenNo As Integer)
    '
End Sub
'----------------------------------------------------------------------------

' Debug Menu
Public Sub mnuDebug_Click(Index As Integer)

    Dim lngResult               As Long

    Select Case Index
        Case 0
        Case 1
        lngResult = SystemWindowLock(True)
        Case 2
        lngResult = SystemWindowLock(False)
    End Select

End Sub
'----------------------------------------------------------------------------

'============================================================================
'       ÉÅÉjÉÖÅ[èàóù
'============================================================================

' ã@î\ÇÃóLñ≥îªíË
Public Function fncCheckSubWindow(ByVal intNo As Integer) As Boolean

    Dim blnRet As Boolean

    blnRet = False

    With g_typSystemParam.typFunction

        Select Case intNo%
        ' System Menu
        Case enumAccountNo.eHostParaEditFunc
            ' HOST Parameter Edit Function
            If .intHsmsSuport% <> 0 _
            Or .intSecsSuport% <> 0 Then
                blnRet = True
            End If

        Case enumAccountNo.eAccountEditor
            ' Account Editor
            If .intAccountSupport% <> 0 Then
                blnRet = True
            End If
        
        Case enumAccountNo.eClockSetting
            ' Clock Set
            blnRet = True

        ' Step Monitor
        Case enumAccountNo.eDataClear
            ' DataClear
            blnRet = True
            
        Case enumAccountNo.eTest
            blnRet = True
        
        Case enumAccountNo.eMonirorExit
            ' Monitor End Execute
            blnRet = True

        ' Process Menu
        Case enumAccountNo.eRecipeEditor
            ' Recipe Table
            blnRet = True

        Case enumAccountNo.eLotRestart
            ' Lot Restart
            blnRet = True

        Case enumAccountNo.eLotCancel
            ' Lot Cancel
            blnRet = True

        Case enumAccountNo.eDataMainte
            ' Data Mainte
            blnRet = True
            
        Case enumAccountNo.eObjectView
            ' Object View Function
            blnRet = True

        ' Equipment List Menu
        Case enumAccountNo.eAlarms
            ' Alarms Function
            blnRet = True

        ' Signal Tower
        Case enumAccountNo.eSignalTower
            ' Signal Tower
            blnRet = True
            
        ' Step Monitor
        Case enumAccountNo.eStepMonitor
            ' Step Monitor
            blnRet = True

        ' ManualÅ@Operation
        Case enumAccountNo.eManualOperation
            ' ManualÅ@Operation
            blnRet = True

        ' OHT Monitor
        Case enumAccountNo.eOHTMonitor
            ' OHT Monitor
            blnRet = True

        ' Parameter Edit
        Case enumAccountNo.eParameter
            ' Parameter Edit
            blnRet = True

        ' BarcodeRead Menu
        Case enumAccountNo.eBarcodeRead
            ' Barcode Read Function
            blnRet = True
        
        Case enumAccountNo.eSysPara
            ' System Parameter
            blnRet = True

        ' Mode Menu
        Case enumAccountNo.eModeChange
            If .intSecsSuport% <> 0 _
            Or .intHsmsSuport% <> 0 Then
                blnRet = True
            End If

        Case enumAccountNo.eInlineMode
            blnRet = True

        Case enumAccountNo.eHostRealMesList
            ' HOST Real Message List
            If .intHsmsSuport% <> 0 _
            Or .intSecsSuport% <> 0 Then
                blnRet = True
            End If
        
        Case enumAccountNo.eHostTerminalReq
            ' HOST Terminal Request
            If .intHsmsSuport% <> 0 _
            Or .intSecsSuport% <> 0 Then
                blnRet = True
            End If
        
        Case enumAccountNo.eHostTerminalView
            ' HOST Terminal Viewer
            If .intHsmsSuport% <> 0 _
            Or .intSecsSuport% <> 0 Then
                blnRet = True
            End If
        
        Case enumAccountNo.eHostDiagSend
            ' HOST Loopback Send
            If .intHsmsSuport% <> 0 _
            Or .intSecsSuport% <> 0 Then
                blnRet = True
            End If
        
        Case enumAccountNo.eHostTerminalView
            If .intHsmsSuport% <> 0 _
            Or .intSecsSuport% <> 0 Then
                blnRet = True
            End If
        
        Case enumAccountNo.eCarrierIDInput&
            ' Carrier ID Input
            blnRet = True

        Case enumAccountNo.eRFIDControlOperation&
            ' RFID Manual Control
            blnRet = True
            
        Case enumAccountNo.eHostAlarmEnable&
            ' HOST Alarm Enable Setting Function
            If IsHostSupport() Then
                blnRet = True
            End If
        
        Case enumAccountNo.eHostCEIDEnable&
            ' HOST CEID Enable Setting Function
            If IsHostSupport() Then
                blnRet = True
            End If
        
        Case enumAccountNo.eHostEventEnable&
            ' HOST Event List Edit Function
            If IsHostSupport() Then
                blnRet = True
            End If
        
        Case enumAccountNo.eHostOPCall&
            ' HOST Operator Call
            If IsHostSupport() Then
                blnRet = True
            End If
            
        ' Others
        Case enumAccountNo.eHistoryUtility
            ' History Utility Function
            If .intDBSuport% <> 0 Then
                blnRet = True
            End If

    End Select

    End With

    fncCheckSubWindow = blnRet

End Function

' WindowÇÃé¿çs
Public Sub ExecuteSubWindow( _
    ByVal intNo As Integer, ByVal P_MessFlag As Boolean, _
    Optional ByVal intSubFuncCode As Integer = 0, _
    Optional ByVal intSubPageCode As Integer = 0)

    Dim intResult           As Integer
    Dim blnResult           As Boolean
    Dim blnFindResult       As Boolean
    Dim strMsg              As String

    If (Not fncCheckSubWindow(intNo%)) Then Exit Sub

    strMsg$ = ""

    ' AccountîFèÿã@î\óLå¯/ñ≥å¯îªíË
    If g_typSystemParam.typOther.intAccountEnable% = 1 Then

        ' îFèÿÇ™ïKóvÇ»ÉtÉHÅ[ÉÄÇ™äJÇ¢ÇƒÇ¢ÇÈÇ©éÊìæ
        blnFindResult = CheckSubWindow(intNo%, intSubFuncCode%, intSubPageCode%, P_MessFlag)

        ' ä˘Ç…îFèÿÇ™äÆóπÇµÇƒÇ¢ÇÈÇ©îªíË(ÉtÉHÅ[ÉÄÇ™äJÇ¢ÇƒÇ¢ÇÈÇ©)
        If Not blnFindResult Then

            ' ëIëÇµÇΩÉÅÉjÉÖÅ[Ç…Accountã@î\Ç™ïKóvÇ©îªíË
            intResult% = fncCheckAccountEnable%(intNo%)

            ' AccountèÓïÒÇ†ÇË
            If intResult% = 1 Then

                ' åªç›ÉçÉOÉCÉìÉtÉHÅ[ÉÄÇ™ï\é¶Ç≥ÇÍÇƒÇ¢ÇÈÇ©ÇÃÉ`ÉFÉbÉN
                blnResult = fncGetFormLoaded("AccountInputForm")
                If blnResult Then
                    strMsg$ = "At present, It is during an authorizing."

                Else

                    ' LOG-IN
                    m_hLogin% = GetNewLoginHandle%()
                    If m_hLogin% <> -1 Then
                        With m_LoginFunction(m_hLogin%)
                            .intFunctionNO% = intNo%
                            .intFunctionCode% = intSubFuncCode%
                            .intPageCode% = intSubPageCode%
                            .intLoginFunctionNo% = 0
                            .blnMesCode = P_MessFlag
                        End With
                        Set M_LoginForm = GetLoginFormInstance(m_hLogin)
                        intResult% = LoginCheck%(m_hLogin)
                    End If
                End If
            Else
                ' AccountèÓïÒÇ»Çµ
                strMsg$ = ActivateSubWindow(intNo%, intSubFuncCode%, intSubPageCode%, P_MessFlag, blnFindResult)

            End If

        Else
            ' îFèÿçœÇ›(ä˘Ç…ÉtÉHÅ[ÉÄÇ™äJÇ©ÇÍÇƒÇ¢ÇÈ)
            strMsg$ = ActivateSubWindow(intNo%, intSubFuncCode%, intSubPageCode%, P_MessFlag, blnFindResult)

        End If
    Else

        ' åªç›AccountÇ…å†å¿Ç™óLÇÈÇ©ÇîFèÿÇ∑ÇÈ
        blnResult = CheckExecuteEnabled(intNo%)

        If blnResult Then
            ' ä˘Ç…îFèÿÇ™äÆóπÇµÇƒÇ¢ÇÈÇ©éÊìæ(ÉtÉHÅ[ÉÄÇ™äJÇ¢ÇƒÇ¢ÇÈÇ©)
            blnFindResult = CheckSubWindow(intNo%, intSubFuncCode%, intSubPageCode%, P_MessFlag)

            strMsg$ = ActivateSubWindow(intNo%, intSubFuncCode%, intSubPageCode%, P_MessFlag, blnFindResult)

        Else
            If P_MessFlag Then

                strMsg$ = "There is no executed authority."

            End If
        End If

    End If

    ' ÉGÉâÅ[ÉÅÉbÉZÅ[ÉW
        If LenB(strMsg$) > 0 Then _
            Call frmMsgBox.ShowMessageBox(, strMsg$, 5000)

End Sub
'----------------------------------------------------------------------------

Public Sub ExecuteFunctionLevelAccount( _
    ByVal intNo As Integer, _
    ByVal intLoginFunctionNo As Integer, _
    ByVal P_MessFlag As Boolean, _
    Optional ByVal intSubFuncCode As Integer = 0, _
    Optional ByVal intSubPageCode As Integer = 0)

    Dim intResult           As Integer
    Dim blnResult           As Boolean
    Dim blnFindResult       As Boolean
    Dim strMsg              As String

    If (Not fncCheckSubWindow(intNo%)) Then Exit Sub

    strMsg$ = ""

    ' Account/FunctionAccountîFèÿã@î\óLå¯/ñ≥å¯îªíË
    If g_typSystemParam.typOther.intAccountEnable% = 1 And _
       g_typSystemParam.typOther.intFunctionAccountEnable% = 1 Then

        ' ëIëÇµÇΩÉÅÉjÉÖÅ[Ç…Accountã@î\Ç™ïKóvÇ©îªíË
        intResult% = fncCheckAccountEnable%(intNo%)

        ' AccountèÓïÒÇ†ÇË
        If intResult% = 1 Then

            ' åªç›ÉçÉOÉCÉìÉtÉHÅ[ÉÄÇ™ï\é¶Ç≥ÇÍÇƒÇ¢ÇÈÇ©ÇÃÉ`ÉFÉbÉN
            blnResult = fncGetFormLoaded("AccountInputForm")
            If blnResult Then

                strMsg$ = "At presentÅCIt is during an authorizing."

                Call subFunctionLoginAuthTerminated( _
                    intLoginFunctionNo%, False, intSubFuncCode%, strMsg$)

            Else
                ' LOG-IN
                m_hLogin% = GetNewLoginHandle%()
                If m_hLogin% <> -1 Then
                    With m_LoginFunction(m_hLogin%)
                        .intFunctionNO% = intNo%
                        .intFunctionCode% = intSubFuncCode%
                        .intPageCode% = intSubPageCode%
                        .intLoginFunctionNo% = intLoginFunctionNo%
                        .blnMesCode = P_MessFlag
                    End With
                    Set M_LoginForm = GetLoginFormInstance(m_hLogin)
                    intResult% = LoginCheck%(m_hLogin)
                End If
            End If
        Else
            ' AccountèÓïÒÇ»Çµ
            Call subFunctionLoginAuthTerminated(intLoginFunctionNo%, True, intSubFuncCode%)

        End If

    End If


End Sub

' éwíËÇµÇΩã@î\î‘çÜÇÃÉtÉHÅ[ÉÄÇÃîFèÿÇ™ïKóvÇ©îªíËÇ∑ÇÈ
' ñﬂÇËíl:True    îFèÿïsóv(ä˘Ç…ÉtÉHÅ[ÉÄÇ™äJÇ¢ÇƒÇ¢ÇÈ,Ç‹ÇΩÇÕÉAÉJÉEÉìÉgÉ`ÉFÉbÉNïsóv)
'        False  îFèÿïKóv(Ç‹ÇæÉtÉHÅ[ÉÄÇ™äJÇ¢ÇƒÇ¢Ç»Ç¢)
Private Function CheckSubWindow(intNo As Integer, _
                                intSubFuncCode As Integer, _
                                intSubPageCode As Integer, _
                                P_MessFlag As Boolean) As Boolean

    Dim intResult       As Integer
    Dim lngResult       As Integer
    Dim blnResult       As Boolean
    Dim blnFindResult   As Boolean
    Dim strCmd          As String
    Dim strMsg          As String

    Select Case intNo%

    ' SYSTEM Menu
    Case eAccountEditor             ' Account Edit ãNìÆ
        blnFindResult = fncGetFormLoaded("AccountEditForm")

    Case eClockSetting              ' Clock Setting ãNìÆ
        blnFindResult = fncGetFormLoaded("DateTimeForm")
    
    Case eDataClear                 ' Data clear ãNìÆ
        blnFindResult = False
        
    Case eTest                      ' Test ãNìÆ
        blnFindResult = fncGetFormLoaded("TestForm")

    ' Exit Monitor
    Case eMonirorExit               ' ÉÇÉjÉ^èIóπ
        blnFindResult = fncGetFormLoaded("ExitMonitorForm")

    ' ÇªÇÃëº ÉÇÉjÉ^
    Case eAlarms                    ' Alarms
        blnFindResult = fncGetFormLoaded("AlarmsForm")
    
    Case eSignalTower               ' SignalTower
        blnFindResult = fncGetFormLoaded("SignalTowerForm")
    
    Case eStepMonitor               ' StepMonitor
        blnFindResult = fncGetFormLoaded("StepMonitorForm")
    
    Case eManualOperation           ' ManualOperation
        blnFindResult = fncGetFormLoaded("ManualOpeForm")
    
    Case eOHTMonitor                ' OHT Monitor
        blnFindResult = fncGetFormLoaded("OHTForm")

    Case eParameter                 ' Parameter Editor
        blnFindResult = fncGetFormLoaded("ParamEditForm")
    
    Case eBarcodeRead               ' BarcodeRead
        blnFindResult = fncGetFormLoaded("BarcodeReadForm")
    
    Case eSysPara                   ' System Parameter
        blnFindResult = fncGetFormLoaded("SysParaForm")

    ' Mode Menu
    Case eModeChange                ' Mode Change
        blnFindResult = fncGetFormLoaded("EquipmentModeChange")

    ' Recipe Menu
    Case eRecipeEditor              ' Recipe Editor
        blnFindResult = fncGetFormLoaded("RecipeEditForm")
    
    ' Lot Restart
    Case eLotRestart                ' Lot Restart
        blnFindResult = fncGetFormLoaded("LotRestartForm")

    ' Lot Cancel
    Case eLotCancel                 ' Lot Cancel
        blnFindResult = fncGetFormLoaded("LotCancelForm")

    Case eDataMainte                ' Data Maintenance
        If intSubFuncCode = 0 Then
            ' Maintenance Form
            blnFindResult = fncGetFormLoaded("MaintenanceForm")
            If (Not blnResult) Then

            Else
                blnFindResult = False
            End If

        ElseIf intSubFuncCode = 1 Then
            ' Data Erase
        ElseIf intSubFuncCode = 2 Then
            ' Maintenance Position Data
        ElseIf intSubFuncCode = 3 Then
            ' Maintenance Batch Data
        End If
        
    Case eObjectView
        blnFindResult = fncGetFormLoaded("ObjectViewForm")
    
    ' DB Utility Menu
    Case eHistoryUtility            ' Data-Base Utility
        blnFindResult = False

    ' Host Menu
    Case eHostRealMesList           ' Real Message List
        blnFindResult = fncGetFormLoaded("HSMS Communication Monitor")

    Case eHostTerminalView          ' Terminal Viewer
        blnFindResult = fncGetFormLoaded("TermViewForm")
            
    Case eHostTerminalReq
        blnFindResult = fncGetFormLoaded("TermSendForm")
        
    Case eHostDiagSend
        blnFindResult = fncGetFormLoaded("DiagSendForm")

    Case eHostParaEditFunc          ' Parameter Setting
        blnFindResult = fncGetFormLoaded("HSMS Parameter Setting for Host Line")

    Case eHostAlarmEnable&          ' Host Alarm Enable
        blnFindResult = fncGetFormLoaded("HostAlarmEnableSetting")

    Case eHostCEIDEnable&           ' Host CEID Setting
        blnFindResult = fncGetFormLoaded("HostCEIDSetting")

    Case eHostEventEnable&          ' Host Event Report View
        blnFindResult = fncGetFormLoaded("HostEventReportView")
    
    Case eHostOPCall&               ' Host Enginner Call
        blnFindResult = fncGetFormLoaded("EngineerCallForm")

    Case eCarrierIDInput&           ' Carrier ID Input
        blnFindResult = fncGetFormLoaded("InputCarrierIDForm")
    
    Case eRFIDControlOperation&     ' RFID Manual Controll
        blnFindResult = True
    
    Case Else
        blnFindResult = False

    End Select

    CheckSubWindow = blnFindResult

End Function

' ÉtÉHÅ[ÉÄÇäJÇ≠
Private Function ActivateSubWindow(intNo As Integer, _
                                   intSubFuncCode As Integer, _
                                   intSubPageCode As Integer, _
                                   P_MessFlag As Boolean, _
                                   blnActiveFlag As Boolean) As String

    Dim intResult       As Integer
    Dim lngResult       As Integer
    Dim blnResult       As Boolean
    Dim blnFormStatus   As Boolean
    Dim blnFindResult   As Boolean
    Dim strCaption      As String
    Dim strText         As String
    Dim strCmd          As String
    Dim strMsg          As String
    Dim typMin          As POINTAPI
    Dim typMax          As POINTAPI
    Dim typRect         As RECT
    Dim enmState        As E_APPWINDOWPLACE
    Dim lngH            As Long
    Dim lngW            As Long

    strMsg$ = ""

    Select Case intNo%

            ' SYSTEM Menu
        Case eAccountEditor             ' Account Edit ãNìÆ

            If blnActiveFlag Then

            Else
                Load frmAccountEdit
                frmAccountEdit.Show , frmMonitorMain
            End If

        Case eClockSetting              ' Clock Setting ãNìÆ

            If blnActiveFlag Then
                frmDateTime.Show , frmMonitorMain
            Else
                Load frmDateTime
                frmDateTime.Show , frmMonitorMain
            End If

        Case eDataClear               ' DataClear

            If g_intEQMode <> 3 Then
                strCaption$ = "Data Clear"
                strText$ = "Do you want to clear all data" & vbCrLf & "that is wafer and cassette in the tool?"
                Call ShowDataClearDialog(strCaption$, strText$)
            End If
        
        Case eTest

            If blnActiveFlag Then
                frmTest.Show , frmMonitorMain
            Else
                Load frmTest
                frmTest.Show , frmMonitorMain
            End If
        
            ' Exit Monitor
        Case eMonirorExit               ' ?ÉjÉ^èIóπ
        
            ' 20200224 allen add for exit condition ***>

            Dim intMax As Integer
            Dim Lp1 As Integer

            intMax% = g_typSystemParam.typWaferMax.intPortCount%

            For Lp1% = 1 To intMax%

                If fncGetProStart(Lp1%) = True Then
                    Call frmMsgBox.ShowMessageBox("Warning", "Under processing, it isn't possible to exit.", 5000)
                    Exit Function
                End If
            
            Next Lp1%

            ' ***>
        
            If blnActiveFlag Then

            Else
                Load frmExitMonitor
                frmExitMonitor.Show , frmMonitorMain
            End If

            ' Process
            ' Recipe Table
        Case eRecipeEditor

            If blnActiveFlag Then

            Else
                Load frmRecipeEdit
            End If

            frmRecipeEdit.Show , frmMonitorMain
            
        Case eEQInit                    ' EQ Init
            ' Init??

        Case eLotRestart                ' Lot Restart
        
        Case eLotCancel                 ' Lot Cancel

        Case eCarrierIDInput&           ' Carrier ID Input Function

            If blnActiveFlag Then
                frmInputCarrierID.Show
            Else
                Load frmInputCarrierID
                frmInputCarrierID.Show
            End If
    
        Case eRFIDControlOperation&     ' RFID Control Operation
            Call RFIDFormLoad
    
        Case eDataMainte                ' Data Maintenance

            If intSubFuncCode = 0 Then

                ' ??ÉeÉi?ÉXé¿çs?îªíË
                If blnActiveFlag Then
                    frmMaintenance.Show
                Else
                    Load frmMaintenance
                    frmMaintenance.Show
                End If

            ElseIf intSubFuncCode = 1 Then
                ' Data Erase
            ElseIf intSubFuncCode = 2 Then
                ' Maintenance Position Data
            ElseIf intSubFuncCode = 3 Then
                ' Maintenance Batch Data
            End If
        
        Case eObjectView

            If blnActiveFlag Then
                frmObjectView.Show
            Else
                Load frmObjectView
                frmObjectView.Show
            End If
    
        Case eParameter                 ' Parameter

            If Not blnActiveFlag Then
                Load frmParamEdit
            End If

            frmParamEdit.Show , frmMonitorMain

            ' ÇªÇÃëº ?ÉjÉ^
        Case eAlarms                    ' Alarms

            If blnActiveFlag Then
                frmAlarmList.Show , frmMonitorMain
            Else
                Load frmAlarmList
                frmAlarmList.Show , frmMonitorMain
            End If
    
        Case eSignalTower               ' SignalTower

            If Not blnActiveFlag Then
                Load frmSignalTower
            End If

            frmSignalTower.Show , frmMonitorMain

        Case eStepMonitor               ' StepMonitor

            If Not blnActiveFlag Then
                Load frmStepMonitor
            End If

            frmStepMonitor.Show , frmMonitorMain

        Case eManualOperation           ' ManualOperation

            If Not blnActiveFlag Then
                Load frmManualOpe
                Call frmManualOpe.DisplayForm
            End If

            frmManualOpe.Show , frmMonitorMain

        Case eOHTMonitor                ' OHT Monitor

            If Not blnActiveFlag Then
                Load frmOHT
                Call frmOHT.DisplayForm
            End If

            frmOHT.Show , frmMonitorMain
    
        Case eBarcodeRead               ' BarcodeRead

            If blnActiveFlag Then
                frmBarcodeRead.Show , frmMonitorMain
            Else
                Load frmBarcodeRead
                frmBarcodeRead.Show , frmMonitorMain
            End If

            Call frmBarcodeRead.DisplayForm

        Case eSysPara

            If Not blnActiveFlag Then
                Load frmSystemParamater
            End If

            frmSystemParamater.Show , frmMonitorMain

            ' Mode Menu
        Case eModeChange                ' Mode Change

            If Not blnActiveFlag Then
                Load frmModeChange
            End If

            frmModeChange.Show , frmMonitorMain

            ' In-Line Mode
        Case eInlineMode

            If blnActiveFlag Then
            Else
                Load frmInlineMode
                frmInlineMode.Show , frmMonitorMain
            End If

            ' DB Utility Menu
        Case eHistoryUtility            ' Data-Base Utility

            Call SetAppNameActivate(UCase("Database Utility"), 0, blnFindResult)

            If Not blnFindResult Then
                '
                strCmd = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_EXE_DIR$ & SYS_DBUTILITY_NAME$
                Call Shell(strCmd, vbNormalFocus)

                ' ÉtÉHÅ[?Ç™í[Ç…à⁄ìÆÇ≥ÇÍÇΩ?ÅA??Ç…çƒï\é¶ÇçsÇ§
            Else

            End If

            ' Host Menu
        Case eHostRealMesList           ' Real Message List
            ' HOSTí êMâÊñ ÇÕèÌ?å^âÊñ ÇÃà◊ÅAí èÌ?ÇÕï\é¶ÅEîÒï\é¶ÇÃÇ›ÇÃ?çÏÇ≈?ÇÈ
            Call g_frmHostMonitor.ShowDisplay(frmMonitorMain)
    
        Case eHostTerminalView          ' Terminal Viewer

            If blnActiveFlag Then
                frmHostMessage.Show , frmMonitorMain
            Else
                Load frmHostMessage
                Call frmHostMessage.subIniHostMegForm
            End If

        Case eHostParaEditFunc          ' Parameter Setting

            If blnActiveFlag Then
                Call frmHostSetting.Show(, frmMonitorMain)
            Else
                Call Load(frmHostSetting)
                Call frmHostSetting.Show(, frmMonitorMain)
            End If
        
        Case eHostTerminalReq           ' Terminal Request

            If Not blnActiveFlag Then
                Call Load(frmTermSendForm)
            End If

            Call frmTermSendForm.ShowTermDialog("TermSendForm", , , , , eButtonType.eBtnOkSend, frmMonitorMain)
        
        Case eHostDiagSend           ' Terminal Request

            If Not blnActiveFlag Then
                Call Load(frmLoopback)
            End If

            Call frmLoopback.ShowLoopback("", "", frmMonitorMain)
    
        Case eHostAlarmEnable&          ' HOST Alarm Enable Setting Function

            If blnActiveFlag Then
                frmHostAlarmEnableList.Show
            Else
                Load frmHostAlarmEnableList
                frmHostAlarmEnableList.Show
            End If

        Case eHostEventEnable&          ' HOST Event List Edit Function

            If blnActiveFlag Then
                frmHostEventReportView.Show
            Else
                Load frmHostEventReportView
                frmHostEventReportView.Show
            End If
    
        Case eHostCEIDEnable&          ' HOST CEID Enable Setting Function

            If blnActiveFlag Then
                frmHostCEIDSetting.Show
            Else
                Load frmHostCEIDSetting
                frmHostCEIDSetting.Show
            End If

        Case eHostOPCall&               ' HOST Operator Call

            If blnActiveFlag Then
                frmEngineerCall.Show
            Else
                Load frmEngineerCall
                frmEngineerCall.Show
            End If

            ' <===
    
        Case Else

            If P_MessFlag Then

                strMsg$ = "Illigal Function Code."

            End If

    End Select

    If LenB(strMsg$) > 0 Then
        ActivateSubWindow$ = strMsg$
    Else
        ActivateSubWindow$ = ""
    End If

End Function

Private Sub subConnectErrorMessage(ByVal strEngCaption As String, _
                                   ByVal strJpnCaption As String)

    Dim strCaption As String
    Dim strMessage As String

    strCaption$ = strEngCaption$ & " error"
    strMessage$ = "It does not connect with the " & strEngCaption$ & "."
    Call frmMsgBox.ShowMessageBox(UCase(strCaption$), strMessage$, 5000)

End Sub
'----------------------------------------------------------------------------

' Main Window à»äOÇ… ÉAÉNÉeÉBÉuÇ» WindowÇ™óLÇÈÇ©Çí≤Ç◊ÇÈ
Private Function fncGetActivSubWindow() As Integer

    Dim nCount  As Integer
    Dim frm     As Form

    nCount% = 0
    For Each frm In Forms
        If frm.Visible Then

            ' ÉÅÉjÉÖÅ[ÉtÉHÅ[ÉÄÇÕãNìÆíÜÇ…ì¸ÇÍÇ»Ç¢
            If frm.Tag <> CVar(eFRM_SYSTEMMENU) And frm.Tag <> CVar(eFRM_SYSTEMSUBMENU) And frm.Tag <> CVar(eFRM_SYSTEMMENUTIME) Then
                nCount% = nCount% + 1
            End If
        End If
    Next

    fncGetActivSubWindow = nCount%

End Function
'----------------------------------------------------------------------------

' ÉÅÉjÉÖÅ[ÇÃï\é¶êÿë÷
Private Sub subChangeVisibleMenu(ByVal blnVisible As Boolean)

    ' ÉÅÉjÉÖÅ[ÉoÅ[ÇÃï\é¶ê›íË
    mnuSystems.Visible = blnVisible
    mnuProcesss.Visible = blnVisible
    mnuEqLists.Visible = blnVisible
    mnuModes.Visible = blnVisible
    mnuRecipes.Visible = blnVisible
    mnuDataBases.Visible = blnVisible
    mnuHosts.Visible = blnVisible
    mnuKeys.Visible = blnVisible
    mnuScreens.Visible = blnVisible
    mnuDebugs.Visible = blnVisible
    mnuSysparas.Visible = blnVisible
    mnuAbouts.Visible = blnVisible

    ' ÉtÉHÅ[ÉÄÇÃçÇÇ≥ê›íË

    If Not blnVisible Then
        Me.Height = m_Screen.sngHeight - SYS_MAINMENU_HEIGHT
    Else
        Me.Height = m_Screen.sngHeight
    End If

End Sub
'----------------------------------------------------------------------------

' ÉOÉäÉbÉhÉXÉ^ÉCÉãê›íË
Private Sub subIniCassetteGridStyle(ByVal gridCassette As VSFlexGrid)

    Dim intLp1          As Integer
    Dim intLp2          As Integer
    Dim intMax          As Integer
    Dim intRows         As Integer
    Dim intPortCount    As Integer
    Dim intIndex        As Integer
    Dim intPosKind      As Integer
    Dim intPortKind     As Integer
    Dim intGlassRows    As Integer
    Dim intKindNum      As Integer
    
    intPortCount% = g_typSystemParam.typWaferMax.intPortCount%
    For intLp1% = 1 To intPortCount%
        intKindNum% = g_typSystemParam.typLoadPort(intLp1%).intPortKind%
        
        intMax% = g_typSystemParam.typWaferMax.intMaxWafer%(intLp1% - 1)
        If intRows% < intMax% Then
            intRows% = intMax%
        End If
    Next intLp1%
        
    With gridCassette
        .Editable = flexEDNone
        .ScrollBars = flexScrollBarVertical
        .ColAlignment(-1) = flexAlignCenterCenter
        .AllowUserResizing = flexResizeNone
        .ExtendLastCol = False
        .AllowSelection = False
        .SelectionMode = flexSelectionFree
        .BackColorSel = &HFFFFFF    '∂∞øŸæŸÇégópÇµÇ»Ç¢
        .ForeColorSel = &H0&        'DEFP_COLOR_BLACK&
        .FontSize = 9               'DEFP_GRID_FONT_SIZE%
        .Top = 253
        .Height = 6360
        .Left = 60
        .Width = 4950
        .FontBold = False
        .HighLight = flexHighlightAlways
        .FixedCols = 1
        .FixedRows = 1
        .AutoResize = False
        .Rows = 1
        .Rows& = intRows% + 3 ' ◊ÕﬁŸçs(1) + ãÛîíçs(1) + çáåvçs(1) + 1(.Rows)
        
        For intLp1% = 0 To intRows% + 2
            If intLp1% = 0 Then
                .Cell(flexcpText, intLp1%, 0) = "    "
                intIndex = 0
                For intLp2% = 1 To intPortCount%
                    intPosKind% = g_typSystemParam.typLoadPort(intLp2%).intPosKind%
                    intPortKind% = g_typSystemParam.typLoadPort(intLp2%).intPortKind%
                    
                    intIndex = intIndex + 1
                    .Cell(flexcpText, 0, intIndex) = Get_PortName(intPosKind%)
                    
                Next intLp2%
            
            ElseIf intLp1% = intRows% + 2 Then
                    ' âpåÍ
                    .Cell(flexcpText, intLp1%, 0) = "Total"
            ElseIf intLp1% <> intRows% + 1 Then
                ' Ω€Øƒî‘çÜï\é¶
                .Cell(flexcpText, intLp1%, 0) = Format(intRows% + 1 - intLp1%, "00")
            End If
        Next intLp1%
        
        .AutoSize 0
                        
    End With

End Sub
'-----------------------------------------------------------------------

' ÉÅÉbÉZÅ[ÉWÉ_ÉCÉAÉçÉOÇ©ÇÁÇÃÉCÉxÉìÉgéÛêM
Private Sub frmMsgD_ResponseSet(ByVal intResNo As Integer)

    ' ÉGÉâÅ[ÉäÉJÉoÉäï\é¶
    Select Case intResNo%
        Case eDialogRet.eRetOK
            ' ÉGÉâÅ[ÉäÉJÉoÉäï\é¶âûìöê›íË
            Call fncSetErrorRecovery(1)
        Case eDialogRet.eRetCancel
            ' ÉGÉâÅ[ÉäÉJÉoÉäï\é¶âûìöê›íË
            Call fncSetErrorRecovery(2)
    End Select
    ' ÉÅÉbÉZÅ[ÉWÉ_ÉCÉAÉçÉOÇï¬Ç∂ÇÈ
    Call frmMsgD.HideMessageDialog

End Sub
'----------------------------------------------------------------------------

' ÉGÉâÅ[ÉäÉJÉoÉäï\é¶(ÉÅÉbÉZÅ[ÉWÉ{ÉbÉNÉX)Çï\é¶Ç∑ÇÈ
Public Sub ShowErrorRecoveryDialog( _
    Optional ByVal strCaption As String = "", Optional ByVal strMessage As String = "")
    Call frmMsgD.ShowMessageDialog(strCaption$, strMessage$, eDialogRet.eRetCancel, eButtonType.eBtnOKCancel)
End Sub
'----------------------------------------------------------------------------

' ÉfÅ[É^ÉNÉäÉAämîFÉ_ÉCÉAÉçÉOÇ©ÇÁÇÃÉCÉxÉìÉgéÛêM
Private Sub frmMsgDataClear_ResponseSet(ByVal intResNo As Integer)

    Dim intRet      As Integer

    ' ÉfÅ[É^ÉNÉäÉAämîFï\é¶
    Select Case intResNo%
        Case eDialogRet.eRetOK
            ' ÉGÉâÅ[ÉäÉJÉoÉäï\é¶âûìöê›íË
            g_typWriteReq.blnDataClearSetReq = True

            intRet% = fncWriteOpLog("Data Clear", _
                      "Data Clear", _
                      "Wafer and cassette data was cleared.", _
                      "Wafer and cassette data was cleared.", _
                      "0", GetCurrentLoginUserName$, intNowBilingalFlag%)
            '-------------------------billy 0815--------------------------
            If Not Dir("D:\Scientech\" & SYS_SUB_DIR & "INIFILE\MonitorSystem\LIST2\ProcessJob.DAT") = "" Then
                'file exists so delete it
                FileCopy "D:\Scientech\" & SYS_SUB_DIR & "INIFILE\MonitorSystem\LIST2\old\ProcessJob.DAT", "D:\Scientech\" & SYS_SUB_DIR & "INIFILE\MonitorSystem\LIST2\ProcessJob.DAT"
                FileCopy "D:\Scientech\" & SYS_SUB_DIR & "INIFILE\MonitorSystem\LIST2\old\ControlObject.DAT", "D:\Scientech\" & SYS_SUB_DIR & "INIFILE\MonitorSystem\LIST2\ControlObject.DAT"
                
            End If
            Call InitPRJobData
            '-------------------------billy 0815--------------------------
            

        Case eDialogRet.eRetCancel
        
    End Select
    ' ÉÅÉbÉZÅ[ÉWÉ_ÉCÉAÉçÉOÇï¬Ç∂ÇÈ
    Call frmMsgDataClear.HideMessageDialog

End Sub
'----------------------------------------------------------------------------

' ÉfÅ[É^ÉNÉäÉAämîF(ÉÅÉbÉZÅ[ÉWÉ{ÉbÉNÉX)Çï\é¶Ç∑ÇÈ
Public Sub ShowDataClearDialog( _
    Optional ByVal strCaption As String = "", Optional ByVal strMessage As String = "")
    Call frmMsgDataClear.ShowMessageDialog(strCaption$, strMessage$, eDialogRet.eRetCancel, eButtonType.eBtnOKCancel)
End Sub
'----------------------------------------------------------------------------

Private Sub uiWfrGls1_uiClick(Index As Integer)
    Load frmStationInfo
    Call frmStationInfo.ShowDialog(Index)
End Sub

Private Sub VSFlexGrid2_EnterCell()
    ' ëIëÇ≥ÇÍÇΩCellÇÃBackColorÇ™çïÇ≠ï\é¶Ç≥ÇÍï∂éöÇ™å©Ç¶Ç»Ç¢/ÉJÅ[É\ÉãÇ™óLÇÈà íuÇÃÉXÉeÅ[É^ÉXÇ™ïœÇ¡ÇƒÇ‡êFÇ™ïœÇÁÇ»Ç¢ëŒâû!!
    VSFlexGrid2.Row& = -1
    VSFlexGrid2.Col& = -1
End Sub

Private Sub VSFlexGrid2_Click()
    Load frmSlotRcpDisp
    Call frmSlotRcpDisp.ShowDialog
End Sub

' ---------------------------------------------------------------------------
' ä÷êîñºÅFzsubErrLog
' ã@  î\ÅF”ºﬁ≠∞ŸêÍóp¥◊∞€∏ﬁ◊Ø ﬂ∞ä÷êî
' à¯  êîÅFString  : €∏ﬁï∂éöóÒ(”ºﬁ≠∞Ÿñº)
' Å@  Å@ÅFBoolean : ¥◊∞ópÃ◊∏ﬁ
' statusÅFêVãKçÏê¨
' ---------------------------------------------------------------------------
Private Sub zsubErrLog(ByVal strModName As String, _
                       ByVal lngErrNum As Long, _
                       ByVal strErrSrc As String, _
                       ByVal strErrDesc As String)

    Dim strLog  As String
    
    If strModName$ = "" Then Exit Sub          ' ëŒè€√ﬁ∞¿ñ≥Çµ
    
        strLog$ = strModName$ & ": Error Occured "
    
    Call GS_LogError("frmMonitorMain." & strLog$, lngErrNum&, strErrSrc$, strErrDesc$)
    
End Sub

' ---------------------------------------------------------------------------
' ä÷êîñºÅFzsubLog
' ã@  î\ÅF”ºﬁ≠∞ŸêÍóp€∏ﬁ◊Ø ﬂ∞ä÷êî
' à¯  êîÅFString  : €∏ﬁï∂éöóÒ(”ºﬁ≠∞Ÿñº)
' Å@  Å@ÅFString  : €∏ﬁï∂éöóÒ(è⁄ç◊)
' Å@  Å@ÅFBoolean : ¥◊∞ópÃ◊∏ﬁ
' statusÅFêVãKçÏê¨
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
    
    Call GS_LogEvt("frmMonitorMain." & strLog$, blnErr)
    
End Sub

' ÉçÉOÉCÉìÉtÉHÅ[ÉÄÇ™ï\é¶íÜÇ©Ç«Ç§Ç©îªíËÇ∑ÇÈ
Public Function IsViewLoginForm() As Boolean

    If M_LoginForm Is Nothing Then
        IsViewLoginForm = False
    Else
        IsViewLoginForm = True
    End If

End Function
Public Sub test914()
    Dim strAlignmentStartTime As String
    strAlignmentStartTime = Left(GetNowTime_TimeFormat, 14)
'<--- ins. 2018/12/21 Increase DBSVID
    'Call g_clsStatusCtrl.SetSVID_AlignmentAStart(strAlignmentStartTime)
'--- >
    Call g_clsEventCtrl.HostEvent_STEvent(914)
End Sub
'20221220--->Top "Alt+F4" allen add
' ---------------------------------------------------------------------------
' ä÷êîñºÅFzsubDispDialog
' ã@  î\ÅFämîF¿ﬁ≤±€∏ﬁÇï\é¶Ç∑ÇÈ
' à¯  êîÅFenumDlgFuncNum  : ämîF¿ﬁ≤±€∏ﬁã@î\î‘çÜ
' ---------------------------------------------------------------------------
Private Sub zsubDispDialog()
    
    Dim Lp1         As Integer
    Dim intMax      As Integer
    Dim strCaption  As String
    Dim strMsg      As String
    

    strMsg$ = "Are you sure that shutdown system?"

    
    Me.Enabled = False
    Call m_frmMsgDialog.ShowMessageDialog(strCaption$, strMsg$, eDialogRet.eRetCancel, eButtonType.eBtnOKCancel, Me)
        
End Sub
' 20230307 allen alt+F4
' ---------------------------------------------------------------------------
' ä÷êîñºÅFm_frmMsgDialog_ResponseSet
' ã@  î\ÅFämîF¿ﬁ≤±€∏ﬁâûìöèàóùÇçsÇ§
' à¯  êîÅFInteger  : âûìöåãâ î‘çÜ (eDialogRetå^)
'

Public Sub ShowAltF4Dialog( _
    Optional ByVal strCaption As String = "", Optional ByVal strMessage As String = "")
    Call m_frmMsgDialog.ShowMessageDialog(strCaption$, strMessage$, eDialogRet.eRetCancel, eButtonType.eBtnOKCancel)
End Sub

Public Sub m_frmMsgDialog_ResponseSet(ByVal intResNo As Integer)
    
    Select Case intResNo%

        Case eDialogRet.eRetOK
            '        Print "Alt+F4"
            '    Call ExecuteSubWindow(eMonirorExit, True)
            Dim intResult As Integer
            intResult = SysExitMonitor%(0, False, SYS_DEBUG_FLAG)

        Case eDialogRet.eRetCancel
    
'            Unload Me
    End Select
    Call m_frmMsgDialog.HideMessageDialog ' 20230309 allen
End Sub

'akliu20240822 insert receive message from CVX
Private Sub sockCVX_DataArrival(ByVal bytesTotal As Long)
        '<EhHeader>
        On Error GoTo PROC_ERROR
        '</EhHeader>
        Dim strData As String
        Dim strLog As String
    
        Dim CCDData() As String
        Dim DataLen As Integer
    
        Dim lngAns As Long
    
        Dim pList       As New StringListClass
        
        Dim intLastInx As Integer 'akliu20241101 keep last g_typWriteReq.intSetPLC_CCD_FileReq%
        intLastInx% = g_typWriteReq.intSetPLC_CCD_FileReq%
    
100     sockCVX.GetData strData 'test text format like "JPG,0,PA:70.588,PD:1,IA:207.153,DF:2
        
102     DataLen = Len(strData)

104     If DataLen > 10 Then
    
106         strData = Replace$(strData, ",", ":")
108         CCDData() = Split(strData, ":")
 
110         With g_typCVX
112             .Peel3330PA = CCDData(1)    ' 3330: Pos Adj with Pattern Match Match % = 0.000 akliu20241025 change to (1)~(4)
114             .Peel3331PD = CCDData(2)    ' 3331: Profile Defect defect count = 0~120
116             .Peel3332IV = CCDData(3)    ' 3332: Judged with Shading Intensity Average = 0~255 format 0.000
118             .Peel3333DF = CCDData(4)    ' 3333: Detect Flaw with Contrast with Background labels 0~9999
            End With
            'akliu20241213 insert
            Call zsubLog("frmMonitorMain.sockCVX_DataArrival,[port/batch/slot]=[" & modCCD.intPort & "/" & modCCD.intBatch & "/" & modCCD.intSlot & "]" & strData, Erl, True)
120         Call g_clsEventCtrl.HostEvent_PeelImgResult(modCCD.intPort, modCCD.intBatch, modCCD.intSlot)

        End If
    
122     strLog = "[RECV] " & strData
124     Call WriteLogCCD(Replace(strLog, vbCr, vbNullString))
    
126     If Left(strData, 2) = "ER" Then
128         If Left(strData, 8) = "ER,R0,02" Then
130             g_typWriteReq.intSetPLC_CCD_FileReq% = 1
            Else
132             g_typWriteReq.intSetPLC_CCD_FileReq% = 99 'NG without jpg
            End If

134     ElseIf Left(strData, 2) = "R0" Then
136         g_typWriteReq.intSetPLC_CCD_FileReq% = 1
138     ElseIf Left(strData, 3) = "STW" Then
140         g_typWriteReq.intSetPLC_CCD_FileReq% = 2
142     ElseIf Left(strData, 2) = "TA" Then
144         commCCD.lngTimeout = 0
146         g_typWriteReq.intSetPLC_CCD_FileReq% = 9

148     ElseIf (Left(strData, 11) = "JPG,0") And (g_typWriteReq.intSetPLC_CCD_FileReq% = 9) Then
150         commCCD.blnGetBMP = True
152         g_typWriteReq.intSetPLC_CCD_FileReq% = 3
154     ElseIf Left(strData, 2) = "JPG," And (g_typWriteReq.intSetPLC_CCD_FileReq% = 9) Then
156         g_typWriteReq.intSetPLC_CCD_FileReq% = 99 'NG with jpg

        End If
        
        'akliu20241101 insert
        Call zsubLog("frmMonitorMain.sockCVX_DataArrival", "[" & intLastInx% & "] ->[" & g_typWriteReq.intSetPLC_CCD_FileReq% & "]")
        

    '<EhFooter>
PROC_EXIT:
        Exit Sub

PROC_ERROR:
        'Call WriteLogCCD("frmMonitorMain.sockCVX_DataArrival" & Erl)
        Call zsubLog("frmMonitorMain.sockCVX_DataArrival", Erl, True)
        
        
        GoTo PROC_EXIT
    '</EhFooter>
End Sub
