VERSION 5.00
Object = "{D76D7130-4A96-11D3-BD95-D296DC2DD072}#1.0#0"; "Vsflex7D.ocx"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "mscomctl.ocx"
Begin VB.Form frmAccountEdit 
   BorderStyle     =   1  '³æ½u©T©w
   Caption         =   "ACCOUNT EDIT"
   ClientHeight    =   6660
   ClientLeft      =   1230
   ClientTop       =   2250
   ClientWidth     =   11340
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "MS PGothic"
      Size            =   12
      Charset         =   128
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   2  '¦Û­q½Õ¦â½L
   ScaleHeight     =   6660
   ScaleWidth      =   11340
   Tag             =   "AccountEditForm"
   Visible         =   0   'False
   Begin MSComctlLib.ImageList ilsImages 
      Left            =   120
      Top             =   4560
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   16
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmAccountEdit.frx":0000
            Key             =   "DRAG_ICON_ONE"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmAccountEdit.frx":005E
            Key             =   "DRAG_ICON_MULTI"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmAccountEdit.frx":00BC
            Key             =   "BTN_ALL_LEFT_ENABLE"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmAccountEdit.frx":011A
            Key             =   "BTN_ALL_RIGHT_ENABLE"
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmAccountEdit.frx":0178
            Key             =   "BTN_ALL_LEFT_DISABLE"
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmAccountEdit.frx":01D6
            Key             =   "BTN_ALL_RIGHT_DISABLE"
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmAccountEdit.frx":0234
            Key             =   "BTN_ONE_LEFT_ENABLE"
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmAccountEdit.frx":0292
            Key             =   "BTN_ONE_RIGHT_ENABLE"
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmAccountEdit.frx":02F0
            Key             =   "BTN_ONE_LEFT_DISABLE"
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmAccountEdit.frx":034E
            Key             =   "BTN_ONE_RIGHT_DISABLE"
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmAccountEdit.frx":03AC
            Key             =   "BTN_SEL_LEFT_ENABLE"
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmAccountEdit.frx":040A
            Key             =   "BTN_SEL_RIGHT_ENABLE"
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmAccountEdit.frx":0468
            Key             =   "BTN_SEL_LEFT_DISABLE"
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmAccountEdit.frx":04C6
            Key             =   "BTN_SEL_RIGHT_DISABLE"
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmAccountEdit.frx":0524
            Key             =   "BTN_MOVE_UNDO_ENABLE"
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmAccountEdit.frx":0582
            Key             =   "BTN_MOVE_UNDO_DISABLE"
         EndProperty
      EndProperty
   End
   Begin Threed.SSPanel pnlStatus 
      Align           =   2  '¹ï»ôªí³æ¤U¤è
      Height          =   1215
      Left            =   0
      TabIndex        =   7
      Top             =   5445
      Width           =   11340
      _Version        =   65536
      _ExtentX        =   20002
      _ExtentY        =   2143
      _StockProps     =   15
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS PGothic"
         Size            =   12
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelWidth      =   2
      BorderWidth     =   2
      BevelInner      =   1
      Outline         =   -1  'True
      Alignment       =   1
   End
   Begin VB.PictureBox picBase 
      BorderStyle     =   0  '¨S¦³®Ø½u
      BeginProperty Font 
         Name            =   "MS PGothic"
         Size            =   9
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4515
      Index           =   1
      Left            =   120
      ScaleHeight     =   4515
      ScaleWidth      =   11175
      TabIndex        =   10
      TabStop         =   0   'False
      Top             =   900
      Width           =   11175
      Begin VB.CommandButton cmdScroll 
         Caption         =   "È"
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   20.25
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   555
         Index           =   5
         Left            =   10545
         Style           =   1  '¹Ï¤ù¥~Æ[
         TabIndex        =   31
         Top             =   360
         Width           =   555
      End
      Begin VB.CommandButton cmdScroll 
         Caption         =   "É"
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   20.25
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   555
         Index           =   4
         Left            =   10545
         Style           =   1  '¹Ï¤ù¥~Æ[
         TabIndex        =   30
         Top             =   3840
         Width           =   555
      End
      Begin VB.CommandButton cmdScroll 
         Caption         =   "È"
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   20.25
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   555
         Index           =   3
         Left            =   4725
         Style           =   1  '¹Ï¤ù¥~Æ[
         TabIndex        =   28
         Top             =   360
         Width           =   555
      End
      Begin VB.CommandButton cmdScroll 
         Caption         =   "É"
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   20.25
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   555
         Index           =   2
         Left            =   4725
         Style           =   1  '¹Ï¤ù¥~Æ[
         TabIndex        =   27
         Top             =   3840
         Width           =   555
      End
      Begin VB.VScrollBar ListScroll 
         Height          =   3445
         Index           =   2
         Left            =   10545
         TabIndex        =   32
         TabStop         =   0   'False
         Top             =   660
         Width           =   555
      End
      Begin VB.VScrollBar ListScroll 
         Height          =   3445
         Index           =   1
         Left            =   4725
         TabIndex        =   29
         TabStop         =   0   'False
         Top             =   660
         Width           =   555
      End
      Begin Threed.SSCommand cm3Move 
         Height          =   520
         Index           =   0
         Left            =   5340
         TabIndex        =   16
         TabStop         =   0   'False
         Top             =   360
         Width           =   495
         _Version        =   65536
         _ExtentX        =   873
         _ExtentY        =   917
         _StockProps     =   78
      End
      Begin VB.ListBox lstUserFuncList 
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   14.25
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3765
         IMEMode         =   3  '¼È¤î
         Left            =   5880
         MultiSelect     =   1  'Â²©ö¦h­«¿ï¨ú
         Sorted          =   -1  'True
         TabIndex        =   11
         Top             =   360
         Width           =   4935
      End
      Begin VB.ListBox lstFuncList 
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   14.25
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3765
         IMEMode         =   3  '¼È¤î
         Left            =   60
         MultiSelect     =   1  'Â²©ö¦h­«¿ï¨ú
         Sorted          =   -1  'True
         TabIndex        =   12
         Top             =   360
         Width           =   4935
      End
      Begin Threed.SSCommand cm3Move 
         Height          =   520
         Index           =   1
         Left            =   5340
         TabIndex        =   17
         TabStop         =   0   'False
         Top             =   900
         Width           =   495
         _Version        =   65536
         _ExtentX        =   873
         _ExtentY        =   917
         _StockProps     =   78
      End
      Begin Threed.SSCommand cm3Move 
         Height          =   520
         Index           =   2
         Left            =   5340
         TabIndex        =   18
         TabStop         =   0   'False
         Top             =   1440
         Width           =   495
         _Version        =   65536
         _ExtentX        =   873
         _ExtentY        =   917
         _StockProps     =   78
      End
      Begin Threed.SSCommand cm3Move 
         Height          =   520
         Index           =   3
         Left            =   5340
         TabIndex        =   19
         TabStop         =   0   'False
         Top             =   2040
         Width           =   495
         _Version        =   65536
         _ExtentX        =   873
         _ExtentY        =   917
         _StockProps     =   78
      End
      Begin Threed.SSCommand cm3Move 
         Height          =   520
         Index           =   4
         Left            =   5340
         TabIndex        =   20
         TabStop         =   0   'False
         Top             =   2580
         Width           =   495
         _Version        =   65536
         _ExtentX        =   873
         _ExtentY        =   917
         _StockProps     =   78
      End
      Begin Threed.SSCommand cm3Move 
         Height          =   520
         Index           =   5
         Left            =   5340
         TabIndex        =   21
         TabStop         =   0   'False
         Top             =   3120
         Width           =   495
         _Version        =   65536
         _ExtentX        =   873
         _ExtentY        =   917
         _StockProps     =   78
      End
      Begin Threed.SSCommand cm3Move 
         Height          =   520
         Index           =   6
         Left            =   5340
         TabIndex        =   22
         TabStop         =   0   'False
         Top             =   3840
         Width           =   495
         _Version        =   65536
         _ExtentX        =   873
         _ExtentY        =   917
         _StockProps     =   78
      End
      Begin VB.Label lblListTitle 
         Alignment       =   2  '¸m¤¤¹ï»ô
         Caption         =   "g—p‰Â”\‹@”\ƒŠƒXƒg"
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   14.25
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Index           =   1
         Left            =   5940
         TabIndex        =   14
         Top             =   60
         Width           =   4935
      End
      Begin VB.Label lblListTitle 
         Alignment       =   2  '¸m¤¤¹ï»ô
         Caption         =   "‹@”\ƒŠƒXƒg"
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   14.25
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Index           =   0
         Left            =   60
         TabIndex        =   13
         Top             =   60
         Width           =   4935
      End
   End
   Begin VB.PictureBox picBase 
      BorderStyle     =   0  '¨S¦³®Ø½u
      BeginProperty Font 
         Name            =   "MS PGothic"
         Size            =   9
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4515
      Index           =   0
      Left            =   120
      ScaleHeight     =   4515
      ScaleWidth      =   11205
      TabIndex        =   9
      TabStop         =   0   'False
      Top             =   900
      Width           =   11200
      Begin VB.CommandButton cmdScroll 
         Caption         =   "É"
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   20.25
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   555
         Index           =   1
         Left            =   10545
         Style           =   1  '¹Ï¤ù¥~Æ[
         TabIndex        =   24
         Top             =   3885
         Width           =   555
      End
      Begin VB.CommandButton cmdScroll 
         Caption         =   "È"
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   20.25
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   555
         Index           =   0
         Left            =   10545
         Style           =   1  '¹Ï¤ù¥~Æ[
         TabIndex        =   25
         Top             =   0
         Width           =   555
      End
      Begin VB.VScrollBar ListScroll 
         Height          =   3825
         Index           =   0
         Left            =   10545
         TabIndex        =   26
         Top             =   300
         Width           =   555
      End
      Begin VSFlex7DAOCtl.VSFlexGrid fgrdAccount7 
         Height          =   4455
         Left            =   0
         TabIndex        =   33
         Top             =   0
         Width           =   10830
         _cx             =   19103
         _cy             =   7858
         _ConvInfo       =   1
         Appearance      =   1
         BorderStyle     =   1
         Enabled         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   12
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MousePointer    =   0
         BackColor       =   -2147483643
         ForeColor       =   -2147483640
         BackColorFixed  =   -2147483633
         ForeColorFixed  =   -2147483630
         BackColorSel    =   -2147483635
         ForeColorSel    =   -2147483634
         BackColorBkg    =   -2147483636
         BackColorAlternate=   -2147483643
         GridColor       =   -2147483633
         GridColorFixed  =   -2147483632
         TreeColor       =   -2147483632
         FloodColor      =   192
         SheetBorder     =   -2147483642
         FocusRect       =   1
         HighLight       =   1
         AllowSelection  =   -1  'True
         AllowBigSelection=   -1  'True
         AllowUserResizing=   0
         SelectionMode   =   0
         GridLines       =   1
         GridLinesFixed  =   2
         GridLineWidth   =   1
         Rows            =   50
         Cols            =   10
         FixedRows       =   1
         FixedCols       =   1
         RowHeightMin    =   0
         RowHeightMax    =   0
         ColWidthMin     =   0
         ColWidthMax     =   0
         ExtendLastCol   =   0   'False
         FormatString    =   ""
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
         Begin VB.TextBox txtEdit 
            BackColor       =   &H0080FF80&
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            IMEMode         =   2  'Ãö³¬
            Left            =   0
            TabIndex        =   34
            Top             =   0
            Visible         =   0   'False
            Width           =   735
         End
      End
      Begin VB.Timer ScrollTimer 
         Left            =   10440
         Top             =   840
      End
      Begin VB.PictureBox fgrdAccount 
         BackColor       =   &H80000005&
         FillStyle       =   0  '¹ê¤ß
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   12
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   4455
         Left            =   0
         ScaleHeight     =   4395
         ScaleWidth      =   10770
         TabIndex        =   15
         Top             =   0
         Width           =   10830
      End
   End
   Begin MSComctlLib.Toolbar tlbMenu 
      Align           =   1  '¹ï»ôªí³æ¤W¤è
      Height          =   630
      Left            =   0
      TabIndex        =   23
      Top             =   0
      Width           =   11340
      _ExtentX        =   20003
      _ExtentY        =   1111
      ButtonWidth     =   609
      ButtonHeight    =   953
      Appearance      =   1
      _Version        =   393216
      Begin MSComctlLib.ImageList ilsMenu 
         Left            =   0
         Top             =   0
         _ExtentX        =   1005
         _ExtentY        =   1005
         BackColor       =   -2147483643
         MaskColor       =   12632256
         _Version        =   393216
      End
   End
   Begin Threed.SSPanel pnlFuncKeys 
      Height          =   585
      Left            =   0
      TabIndex        =   8
      Top             =   0
      Width           =   10665
      _Version        =   65536
      _ExtentX        =   18812
      _ExtentY        =   1032
      _StockProps     =   15
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS PGothic"
         Size            =   12
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelWidth      =   2
      Outline         =   -1  'True
      Font3D          =   1
      Begin Threed.SSCommand cm3Exec 
         Height          =   495
         Index           =   6
         Left            =   6000
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   60
         Width           =   1275
         _Version        =   65536
         _ExtentX        =   2249
         _ExtentY        =   873
         _StockProps     =   78
         Caption         =   "DELETE"
         Font3D          =   2
      End
      Begin Threed.SSCommand cm3Exec 
         Height          =   495
         Index           =   5
         Left            =   4800
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   60
         Width           =   1275
         _Version        =   65536
         _ExtentX        =   2249
         _ExtentY        =   873
         _StockProps     =   78
         Caption         =   "EDIT"
         Font3D          =   2
      End
      Begin Threed.SSCommand cm3Exec 
         Height          =   495
         Index           =   1
         Left            =   1200
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   60
         Width           =   1155
         _Version        =   65536
         _ExtentX        =   2037
         _ExtentY        =   873
         _StockProps     =   78
         Caption         =   "SAVE"
         Font3D          =   2
      End
      Begin Threed.SSCommand cm3Exec 
         Height          =   495
         Index           =   3
         Left            =   60
         TabIndex        =   0
         TabStop         =   0   'False
         Top             =   60
         Width           =   1155
         _Version        =   65536
         _ExtentX        =   2037
         _ExtentY        =   873
         _StockProps     =   78
         Caption         =   "EXIT"
         Font3D          =   2
      End
      Begin Threed.SSCommand cm3Exec 
         Height          =   495
         Index           =   0
         Left            =   2340
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   60
         Width           =   1155
         _Version        =   65536
         _ExtentX        =   2037
         _ExtentY        =   873
         _StockProps     =   78
         Caption         =   "UNDO"
         Font3D          =   2
      End
      Begin Threed.SSCommand cm3Exec 
         Height          =   495
         Index           =   4
         Left            =   3600
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   60
         Width           =   1275
         _Version        =   65536
         _ExtentX        =   2249
         _ExtentY        =   873
         _StockProps     =   78
         Caption         =   "ADD"
         Font3D          =   2
      End
      Begin Threed.SSCommand cm3Exec 
         Height          =   495
         Index           =   8
         Left            =   9060
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   60
         Width           =   1515
         _Version        =   65536
         _ExtentX        =   2672
         _ExtentY        =   873
         _StockProps     =   78
         Caption         =   "FUNCTION"
         Font3D          =   2
      End
   End
   Begin VB.Menu mnuMenuBar 
      Caption         =   "MENU(&M)"
      Index           =   0
      Begin VB.Menu mnuFile 
         Caption         =   "Undo"
         Index           =   0
         Shortcut        =   ^U
      End
      Begin VB.Menu mnuFile 
         Caption         =   "Save"
         Index           =   1
         Shortcut        =   ^S
      End
      Begin VB.Menu mnuFile 
         Caption         =   "-"
         Index           =   2
      End
      Begin VB.Menu mnuFile 
         Caption         =   "Exit"
         Index           =   3
         Shortcut        =   ^X
      End
   End
   Begin VB.Menu mnuMenuBar 
      Caption         =   "ACCOUNT(&A)"
      Index           =   1
      Begin VB.Menu mnuAccount 
         Caption         =   "Add"
         Index           =   4
         Shortcut        =   ^A
      End
      Begin VB.Menu mnuAccount 
         Caption         =   "Edit"
         Index           =   5
         Shortcut        =   ^E
      End
      Begin VB.Menu mnuAccount 
         Caption         =   "Delete"
         Index           =   6
         Shortcut        =   ^D
      End
      Begin VB.Menu mnuAccount 
         Caption         =   "-"
         Index           =   7
      End
      Begin VB.Menu mnuAccount 
         Caption         =   "Function"
         Index           =   8
         Shortcut        =   ^F
      End
   End
End
Attribute VB_Name = "frmAccountEdit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'============================================================================
'
'       ƒEƒFƒn[”—£‘•’u
'
'           [ frmAccountEdit ]
'
'
'
'----------------------------------------------------------------------------
'
'                           First-Revision  2008/12/01
'
'============================================================================
Option Explicit

Public Enum ActiveModeConst
    AM_ACCOUNTEDIT                              'ƒAƒJƒEƒ“ƒg•ÒWƒ‚[ƒh
    AM_ACFUNCEDIT                               'ƒAƒJƒEƒ“ƒg‘Î‰ƒtƒ@ƒ“ƒNƒVƒ‡ƒ“•ÒWƒ‚[ƒh
End Enum

Private Enum EnumMoveMode
    MOVE_OFF = 0
    MOVE_ONE = 1
    MOVE_SEL = 2
End Enum

Private Enum enumCommandNo                          ' ƒRƒ}ƒ“ƒhƒ{ƒ^ƒ“
    eSeparator1 = 1&
    eExitSub
    eSeparator2
    eEditSave
    eCancel
End Enum

Private Const DEFP_FUNCTION_EDIT = False                ' ƒtƒ@ƒ“ƒNƒVƒ‡ƒ“•ÒW—LŒø(ƒf[ƒ^ì¬—p)

Private Const DEFP_ACCOUNT_DISPROWS     As Integer = 5  ' 1‰æ–Ê‚Å•\¦‚·‚és”
Private Const DEFP_ACNAME_COL           As Integer = 1  ' ƒAƒJƒEƒ“ƒg–¼‚ÌƒJƒ‰ƒ€ˆÊ’u
Private Const DEFP_ACGROUP_COL          As Integer = 2  ' ƒAƒJƒEƒ“ƒgƒOƒ‹[ƒv–¼‚ÌƒJƒ‰ƒ€ˆÊ’u
Private Const DEFP_ACPASS_COL           As Integer = 3  ' ƒAƒJƒEƒ“ƒgƒpƒXƒ[ƒh‚ÌƒJƒ‰ƒ€ˆÊ’u

'ƒ{ƒ^ƒ“‚ÌƒCƒ“ƒfƒBƒNƒX’è”
Private Const BTN_UNDO                  As Integer = 0
Private Const BTN_SAVE                  As Integer = 1
Private Const BTN_EXIT                  As Integer = 3
Private Const BTN_ADD                   As Integer = 4
Private Const BTN_EDIT                  As Integer = 5
Private Const BTN_DELETE                As Integer = 6
Private Const BTN_FUNCTION              As Integer = 8
Private Const BTN_ALL_RIGHT             As Integer = 0
Private Const BTN_SEL_RIGHT             As Integer = 1
Private Const BTN_ONE_RIGHT             As Integer = 2
Private Const BTN_ONE_LEFT              As Integer = 3
Private Const BTN_SEL_LEFT              As Integer = 4
Private Const BTN_ALL_LEFT              As Integer = 5
Private Const BTN_MOVE_UNDO             As Integer = 6

Private Const PAGE_ACCOUNTEDIT          As Integer = 0  'ƒAƒJƒEƒ“ƒg•ÒWƒy[ƒW”Ô†
Private Const PAGE_ACFUNCEDIT           As Integer = 1  'ƒAƒJƒEƒ“ƒg‘Î‰ƒtƒ@ƒ“ƒNƒVƒ‡ƒ“•ÒWƒy[ƒW”Ô†

' *** Password”FØ—p
Private Const DEFP_MY_PWFUNCNO1         As Integer = 11 ' ƒAƒJƒEƒ“ƒg•ÒW‚Ì‹@”\”Ô†

'‹@”\î•ñ\‘¢‘Ì
Private Type AccountFunctionInfoType
    intFuncNo           As Integer              '‹@”\”Ô†
    strFuncNameJ        As String               '‹@”\–¼Ì(“ú–{Œê)
    strFuncNameE        As String               '‹@”\–¼Ì(‰pŒê)
    fEnabled            As Boolean
End Type

'ƒAƒJƒEƒ“ƒg–ˆ—˜—p‰Â”\‹@”\î•ñ\‘¢‘Ì
Private Type AccountFunctionsType
    intFuncNo(1 To DEF_ACCOUNT_FUNCTION_MAX%) _
                        As Integer
End Type

'ƒAƒJƒEƒ“ƒgî•ñ\‘¢‘Ì
Private Type AccountDataType
    intAccountNo        As Integer
    strAccountName      As String
    strGroup            As String
    strPassword         As String
    UseFunctions        As AccountFunctionsType
End Type

Private m_fAcEditMode           As Boolean          '•ÒWó‘Ô‚ğŠi”[‚·‚éƒtƒ‰ƒO
Private m_fUpdatable            As Boolean          'XVó‘Ôƒtƒ‰ƒO
Private m_fFuncListUpdatable    As Boolean          'FuncListXVó‘Ôƒtƒ‰ƒO

Private m_AcFuncList()          As AccountFunctionInfoType

Private m_Accounts()            As AccountDataType  'ƒAƒJƒEƒ“ƒgî•ñ‚ğŠi”[‚·‚éƒ[ƒN

Private m_AcFuncs               As AccountFunctionsType
                                                    'ƒAƒJƒEƒ“ƒg–ˆ‚Ìƒtƒ@ƒ“ƒNƒVƒ‡ƒ“î•ñ
Private m_ActiveMode            As ActiveModeConst  'Œ»İ‚Ì“®ìƒ‚[ƒh‚ğw’è‚µ‚Ü‚·B

Private m_RightMoveMode         As EnumMoveMode
Private m_LeftMoveMode          As EnumMoveMode

Private WithEvents m_frmPassIn  As frmPasswordInput
Attribute m_frmPassIn.VB_VarHelpID = -1
                                                ' ƒpƒXƒ[ƒh“ü—ÍƒtƒH[ƒ€‚Ö‚ÌQÆ
Private m_hPassIn               As Integer
Private m_intPassMode           As Integer      ' FUNC_EXEC:‹N“® FUNC_EDIT:•ÒW
Private m_intAuthState(0 To 1)  As Integer      ' ”FØó‘Ôi0:‚Ü‚¾ 1:”FØ’† 2:”FØÏ‚İ)

'ƒAƒJƒEƒ“ƒg’Ç‰ÁE•ÒW‚Ì‚İTrue
Private Property Let AccountEditMode(ByVal fSw As Boolean)

    m_fAcEditMode = fSw

End Property

'ƒAƒJƒEƒ“ƒg’Ç‰ÁE•ÒW‚Ì‚İTrue
Private Property Get AccountEditMode() As Boolean

    AccountEditMode = m_fAcEditMode

End Property

'XVó‘Ô‚ğİ’è‚µ‚Ü‚·BTrue‚ÅXV—L‚è
Private Property Let Updatable(ByVal fUpdate As Boolean)

    If fUpdate Then
        'ƒ{ƒ^ƒ“‚Ì—LŒ÷‰»
        cm3Exec(BTN_SAVE).Enabled = True
        cm3Exec(BTN_UNDO).Enabled = True
        mnuFile(BTN_SAVE).Enabled = True
        mnuFile(BTN_UNDO).Enabled = True

        ' ƒc[ƒ‹ƒo[‚Ìƒ{ƒ^ƒ“Š„‚è“–‚Ä
        Call subButtonSpotEnable(tlbMenu, eCancel, eEditSave)

    Else
        'ƒ{ƒ^ƒ“‚Ì–³Œø‰»
        cm3Exec(BTN_SAVE).Enabled = False
        cm3Exec(BTN_UNDO).Enabled = False
        mnuFile(BTN_SAVE).Enabled = False
        mnuFile(BTN_UNDO).Enabled = False

        ' ƒc[ƒ‹ƒo[‚Ìƒ{ƒ^ƒ“Š„‚è“–‚Ä
        Call subButtonSpotDisable(tlbMenu, eCancel, eEditSave)

    End If
    m_fUpdatable = fUpdate

End Property

'XVó‘Ô‚ğæ“¾‚µ‚Ü‚·BTrue‚ÅXV—L‚è
Private Property Get Updatable() As Boolean

    Updatable = m_fUpdatable

End Property

Private Property Let FuncListUpdatable(ByVal Update As Boolean)

    Call MoveButtonStateChange(BTN_MOVE_UNDO, Update)

    m_fFuncListUpdatable = Update

End Property

Private Property Get FuncListUpdatable() As Boolean

    FuncListUpdatable = m_fFuncListUpdatable

End Property

Private Sub AcFuncListGet(uAcFuncList() As AccountFunctionInfoType)
    Dim intLp       As Integer
    Dim clsAcFuncs  As CFunctions

    ReDim uAcFuncList(1 To DEF_ACCOUNT_FUNCTION_MAX)

    Set clsAcFuncs = GetAcFunctionInfos()

    For intLp = 1 To clsAcFuncs.FunctionCount
        With clsAcFuncs(intLp)
        uAcFuncList(intLp).intFuncNo = .No
        .Language = "jp":   uAcFuncList(intLp).strFuncNameJ = .Name
        .Language = "us":   uAcFuncList(intLp).strFuncNameE = .Name
        uAcFuncList(intLp).fEnabled = (.No > 0 And .No <> 999)
        End With
    Next intLp

End Sub

Private Sub GetAccountAll(uAccounts() As AccountDataType)
    Dim intLp           As Integer
    Dim intLp2          As Integer
    Dim clsAccounts     As CAccounts

    'ƒoƒbƒtƒ@‚ÌÄŠm•Û
    ReDim uAccounts(1 To DEF_ACCOUNT_MAX)

    Set clsAccounts = GetAccountInfos()

    'ƒAƒJƒEƒ“ƒgî•ñ‚Ì“Ç
    For intLp = 1 To clsAccounts.AccountCount
        With GetAccountInfos(intLp)
        uAccounts(intLp).intAccountNo = intLp
        uAccounts(intLp).strAccountName = .Name
        uAccounts(intLp).strGroup = .Group
        uAccounts(intLp).strPassword = .Password
        For intLp2 = 1 To .UseFunctionsCount
            uAccounts(intLp).UseFunctions.intFuncNo(intLp2) = .UseFunctions(intLp2)
        Next intLp2
        End With
    Next intLp

    'c‚è‚ğ‰Šú‰»
    For intLp = clsAccounts.AccountCount + 1 To DEF_ACCOUNT_MAX
        With uAccounts(intLp)
        .intAccountNo = 0
        .strAccountName = ""
        .strGroup = ""
        .strPassword = ""
        End With
    Next intLp

End Sub

Private Sub PutAccountAll(uAccounts() As AccountDataType)
    Dim intLp           As Integer
    Dim intLp2          As Integer
    Dim clsAccounts     As CAccounts
    Dim clsAccount      As CAccount

    Set clsAccounts = GetAccountInfos()

    'ƒAƒJƒEƒ“ƒg‚Ì‘Síœ
    clsAccounts.ClearAccount

    'ƒAƒJƒEƒ“ƒgî•ñ‚Ì”½‰f
    Dim strName     As String
    For intLp = 1 To DEF_ACCOUNT_MAX
        With uAccounts(intLp)
        strName = .strAccountName
        If strName <> "" Then
            Set clsAccount = clsAccounts.AddAccount(strName)
            clsAccount.Group = .strGroup
            clsAccount.Password = .strPassword
            With .UseFunctions
            For intLp2 = 1 To DEF_ACCOUNT_FUNCTION_MAX
                If .intFuncNo(intLp2) <> 0 Then
                    Call clsAccount.AddUseFunction(.intFuncNo(intLp2))
                End If
            Next intLp2
            End With
        End If
        End With
    Next intLp

    'Ini‚Ö‘‚«o‚µ
    Call clsAccounts.InitialFileSave(SYS_MAIN_DIR & SYS_SUB_DIR & SYS_LIST2_DIR & DEF_ACCOUNT_DATFILE)

End Sub

Private Sub StatusPanelReset()

    Select Case ActiveMode
        Case AM_ACCOUNTEDIT
                cm3Exec(BTN_FUNCTION).Caption = "FUNCTION(&F)"
                If DEFP_FUNCTION_EDIT = True Then
                    'pnlStatus.Caption = vbTab & "[Ins]:Insert [Del]:Delete [Enter]:Edit [Space]:Function Setting)" & vbCrLf & _
                    '                    vbTab & "[Esc]:Exit"
                    pnlStatus.Caption = Space$(4) & "[Ins]:Insert [Del]:Delete [Enter]:Edit [Space]:Function Setting)" & vbCrLf & _
                                        Space$(4) & "[Esc]:Exit"
                End If
        Case AM_ACFUNCEDIT
                cm3Exec(BTN_FUNCTION).Caption = "RETURN(&F)"
                pnlStatus.Caption = Space$(4) & "[Enter]:Set/Reset [A]:All Set/All Reset [M]:Mark Set/Mark Reset" & vbCrLf & _
                                    Space$(4) & "[Space]:Marking [U]:Undo" & vbCrLf & _
                                    Space$(4) & "[Esc],[BS]:Return"
    End Select

End Sub

Public Property Let ActiveMode(ByVal Mode As ActiveModeConst)

    m_ActiveMode = Mode

    Select Case Mode

        Case AM_ACCOUNTEDIT         'ƒAƒJƒE?ƒg•ÒW?[ƒh
            'ƒx[ƒXƒy[ƒW‚ÌØ‚è‘Ö‚¦
            picBase(PAGE_ACCOUNTEDIT).Enabled = True
            picBase(PAGE_ACFUNCEDIT).Enabled = False
            picBase(PAGE_ACCOUNTEDIT).ZOrder
            '•ÒWƒ{ƒ^?‚Ì—LŒ÷–³Œø‰»
            cm3Exec(BTN_ADD).Enabled = True
            cm3Exec(BTN_EDIT).Enabled = True
            cm3Exec(BTN_DELETE).Enabled = True
            mnuAccount(BTN_ADD).Enabled = True
            mnuAccount(BTN_EDIT).Enabled = True
            mnuAccount(BTN_DELETE).Enabled = True

            ' ƒc[?ƒo[‚Ìƒ{ƒ^??‚è?‚Ä
            Call subButtonSpotEnable(tlbMenu)

                cm3Exec(BTN_FUNCTION).Caption = "FUNCTION"

            '
            Call StatusPanelReset

            'Updatable‚Õ‚ë‚Ï‚Ä‚¡‚ÌÄƒZƒbƒgBiƒR?ƒg?[?ó‘Ô‚ÌÄİ’è‚Ì‚½‚ßj
            Updatable = Updatable Or FuncListUpdatable
            'ƒtƒH[ƒJƒX‚ğƒO?ƒbƒh‚É
            fgrdAccount7.SetFocus

        Case AM_ACFUNCEDIT          'ƒAƒJƒE?ƒg‘Î?ƒtƒ@?ƒNƒV??•ÒW?[ƒh

            'ƒAƒJƒE?ƒg‚ª“o˜^‚³‚ê‚Ä‚¢‚È‚¢‚Æ‚±‚ë‚Å‚Í?[ƒh‚ª•Ï‚¦‚ê‚È‚¢
            If m_Accounts(fgrdAccount7.Row).intAccountNo = 0 Then
                Exit Property
            End If

            Call MoveButtonStateChange(BTN_ALL_RIGHT, False)
            Call MoveButtonStateChange(BTN_SEL_RIGHT, False)
            Call MoveButtonStateChange(BTN_ONE_RIGHT, False)
            Call MoveButtonStateChange(BTN_ONE_LEFT, False)
            Call MoveButtonStateChange(BTN_SEL_LEFT, False)
            Call MoveButtonStateChange(BTN_ALL_LEFT, False)
            Call MoveButtonStateChange(BTN_MOVE_UNDO, False)
            cm3Move(BTN_ONE_RIGHT).Visible = False
            cm3Move(BTN_ONE_LEFT).Visible = False

            picBase(PAGE_ACFUNCEDIT).Enabled = True
            picBase(PAGE_ACCOUNTEDIT).Enabled = False
            picBase(PAGE_ACFUNCEDIT).ZOrder
            
            cm3Exec(BTN_SAVE).Enabled = False
            cm3Exec(BTN_UNDO).Enabled = False
            cm3Exec(BTN_ADD).Enabled = False
            cm3Exec(BTN_EDIT).Enabled = False
            cm3Exec(BTN_DELETE).Enabled = False
            mnuAccount(BTN_ADD).Enabled = False
            mnuAccount(BTN_EDIT).Enabled = False
            mnuAccount(BTN_DELETE).Enabled = False

            Call subButtonSpotDisable(tlbMenu, eEditSave, eCancel)

                cm3Exec(BTN_FUNCTION).Caption = "RETURN"

            Call StatusPanelReset

            FuncListUpdatable = False
            '•ÒW—p‚É?ƒXƒg‚Ì•¡»‚ğ‚à‚Â
            m_AcFuncs = m_Accounts(fgrdAccount7.Row).UseFunctions
            Call FuncListsInitialize(m_AcFuncs)

            If lstFuncList.ListCount = 0 Then
                Call MoveButtonStateChange(BTN_ALL_RIGHT, False)
            Else
                Call MoveButtonStateChange(BTN_ALL_RIGHT, True)
                MoveMode(1) = MOVE_ONE
            End If

            If lstUserFuncList.ListCount = 0 Then
                Call MoveButtonStateChange(BTN_ALL_LEFT, False)
            Else
                Call MoveButtonStateChange(BTN_ALL_LEFT, True)
                MoveMode(-1) = MOVE_ONE
            End If

            Call subInitScrollBar(1, lstFuncList, 12)
            Call subInitScrollBar(2, lstUserFuncList, 12)

            lstFuncList.SetFocus

    End Select

End Property

Private Property Get ActiveMode() As ActiveModeConst
    ActiveMode = m_ActiveMode
End Property

Private Property Let MoveMode(ByVal intDir As Integer, ByVal Mode As EnumMoveMode)

    If intDir% > 0 Then
        m_RightMoveMode = Mode
        Select Case m_RightMoveMode
            Case MOVE_OFF
                Call MoveButtonStateChange(BTN_ONE_RIGHT, False)
                Call MoveButtonStateChange(BTN_SEL_RIGHT, False)
                Call MoveButtonStateChange(BTN_ALL_RIGHT, False)
            Case MOVE_ONE
                Call MoveButtonStateChange(BTN_ONE_RIGHT, True)
                Call MoveButtonStateChange(BTN_SEL_RIGHT, False)
                Call MoveButtonStateChange(BTN_ALL_RIGHT, True)
            Case MOVE_SEL
                Call MoveButtonStateChange(BTN_ONE_RIGHT, False)
                Call MoveButtonStateChange(BTN_SEL_RIGHT, True)
                Call MoveButtonStateChange(BTN_ALL_RIGHT, True)
        End Select
    Else
        m_LeftMoveMode = Mode
        Select Case m_LeftMoveMode
            Case MOVE_OFF
                Call MoveButtonStateChange(BTN_ONE_LEFT, False)
                Call MoveButtonStateChange(BTN_SEL_LEFT, False)
                Call MoveButtonStateChange(BTN_ALL_LEFT, False)
            Case MOVE_ONE
                Call MoveButtonStateChange(BTN_ONE_LEFT, True)
                Call MoveButtonStateChange(BTN_SEL_LEFT, False)
                Call MoveButtonStateChange(BTN_ALL_LEFT, True)
            Case MOVE_SEL
                Call MoveButtonStateChange(BTN_ONE_LEFT, False)
                Call MoveButtonStateChange(BTN_SEL_LEFT, True)
                Call MoveButtonStateChange(BTN_ALL_LEFT, True)
        End Select
    End If

End Property

Private Property Get MoveMode(ByVal intDir As Integer) As EnumMoveMode

    If intDir% > 0 Then
        MoveMode = m_RightMoveMode
    Else
        MoveMode = m_LeftMoveMode
    End If

End Property

Private Sub MoveButtonStateChange(Index As Integer, State As Boolean)

    With cm3Move(Index)
        .Enabled = State
        If State Then
            Select Case Index
                Case BTN_ALL_RIGHT
                    .Picture = ilsImages.ListImages("BTN_ALL_RIGHT_ENABLE").Picture
                Case BTN_SEL_RIGHT
                    .Picture = ilsImages.ListImages("BTN_SEL_RIGHT_ENABLE").Picture
                Case BTN_ONE_RIGHT
                    .Picture = ilsImages.ListImages("BTN_ONE_RIGHT_ENABLE").Picture
                Case BTN_ONE_LEFT
                    .Picture = ilsImages.ListImages("BTN_ONE_LEFT_ENABLE").Picture
                Case BTN_SEL_LEFT
                    .Picture = ilsImages.ListImages("BTN_SEL_LEFT_ENABLE").Picture
                Case BTN_ALL_LEFT
                    .Picture = ilsImages.ListImages("BTN_ALL_LEFT_ENABLE").Picture
                Case BTN_MOVE_UNDO
                    .Picture = ilsImages.ListImages("BTN_MOVE_UNDO_ENABLE").Picture
            End Select
        Else
            Select Case Index
                Case BTN_ALL_RIGHT
                    .Picture = ilsImages.ListImages("BTN_ALL_RIGHT_DISABLE").Picture
                Case BTN_SEL_RIGHT
                    .Picture = ilsImages.ListImages("BTN_SEL_RIGHT_DISABLE").Picture
                Case BTN_ONE_RIGHT
                    .Picture = ilsImages.ListImages("BTN_ONE_RIGHT_DISABLE").Picture
                Case BTN_ONE_LEFT
                    .Picture = ilsImages.ListImages("BTN_ONE_LEFT_DISABLE").Picture
                Case BTN_SEL_LEFT
                    .Picture = ilsImages.ListImages("BTN_SEL_LEFT_DISABLE").Picture
                Case BTN_ALL_LEFT
                    .Picture = ilsImages.ListImages("BTN_ALL_LEFT_DISABLE").Picture
                Case BTN_MOVE_UNDO
                    .Picture = ilsImages.ListImages("BTN_MOVE_UNDO_DISABLE").Picture
            End Select
        End If
    End With

End Sub

'ƒtƒH[ƒ€‚Ì‰Šú•`‰æˆ—‚ğ‚µ‚Ü‚·B
Private Sub InitializeForm()

    Dim strTitle        As String
    Dim intLp           As Integer
    Dim sngBaseWidth    As Single
    Dim sngBaseHeight   As Single
    'Dim img             As Image

    strTitle$ = ""
    Me.Caption = "ACCOUNT"

    mnuMenuBar(0).Caption = "MENU(&M)"
    mnuMenuBar(1).Caption = "ACCOUNT(&A)"
    mnuFile(BTN_UNDO).Caption = "Undo"
    mnuFile(BTN_SAVE).Caption = "Save"
    mnuFile(BTN_EXIT).Caption = "Exit"
    mnuAccount(BTN_ADD).Caption = "Add"
    mnuAccount(BTN_EDIT).Caption = "Edit"
    mnuAccount(BTN_DELETE).Caption = "Delete"
    mnuAccount(BTN_FUNCTION).Caption = "FUNCTION(&F)"
    cm3Exec(BTN_EXIT).Caption = "EXIT(&X)"
    cm3Exec(BTN_SAVE).Caption = "SAVE(&S)"
    cm3Exec(BTN_UNDO).Caption = "UNDO(&U)"
    cm3Exec(BTN_ADD).Caption = "ADD(&I)"
    cm3Exec(BTN_EDIT).Caption = "EDIT(&E)"
    cm3Exec(BTN_DELETE).Caption = "DELETE(&D)"
    cm3Exec(BTN_FUNCTION).Caption = "FUNCTION(&F)"
    strTitle$ = strTitle$ & "|^Account Name"
    strTitle$ = strTitle$ & "|^Group"
    strTitle$ = strTitle$ & "|^Password"
    strTitle$ = strTitle$ & ";No."

    For intLp% = 1 To GetCurrentLoginUserNo%
        strTitle$ = strTitle$ & "|" & Format$(intLp%, "00")
    Next intLp%

    lblListTitle(0).Caption = "Function List"
    lblListTitle(1).Caption = "Function List(User Execute)"

    With fgrdAccount7
        's?E??‚Ìİ’è
        .Cols = 4
        .Rows = GetCurrentLoginUserNo% + 1
        .FormatString = strTitle

        .FixedCols = 1
        .FixedRows = 1
        .AllowSelection = False          ' ”ÍˆÍ‘I‘ğ•s‰Â”\
        'ÅIƒJ??‚ÌŠg’£i?ŠÔ–h~j
        .ExtendLastCol = True
        '1•¶??‚½‚è‚Ì?‚³‚Æ?‚ğ?‚ß‚é
        sngBaseWidth = .ClientWidth \ CSng(4 + DEF_ACNAME_CHARNUM + 1 + DEF_ACGROUP_CHARNUM + 1 + DEF_ACPASSWORD_CHARNUM + 1)
        sngBaseHeight = .ClientHeight \ CSng(DEFP_ACCOUNT_DISPROWS + 1)

        'sŠÔE??‚Ìİ’è
        .RowHeight(-1) = sngBaseHeight
        .ColWidth(0) = sngBaseWidth * 4!
        .ColWidth(DEFP_ACNAME_COL) = sngBaseWidth * CSng(DEF_ACNAME_CHARNUM% + 1)
        .ColWidth(DEFP_ACGROUP_COL) = sngBaseWidth * CSng(DEF_ACGROUP_CHARNUM% + 1)
        .ColWidth(DEFP_ACPASS_COL) = sngBaseWidth * CSng(DEF_ACPASSWORD_CHARNUM% + 1)

        '•s‰Â?İ’è(Group‚Íg—p‚µ‚È‚¢)
        .ColHidden(DEFP_ACGROUP_COL) = True

        'ƒA?ƒC??ƒg‚Ìİ’è
        .Col = 0

        For intLp = 0 To .Rows - 1
            .Row = intLp
            .CellAlignment = flexAlignCenterCenter
        Next intLp

        .Select 1, 1

    End With

    ' ƒXƒN?[?ƒo[AƒXƒN?[?ƒ{ƒ^?ˆÊ’u‚Ì?Šú‰»
    Call P_ScrollbarModule.subInitVScrollBarPos(fgrdAccount7, cmdScroll(0), cmdScroll(1), ListScroll(0), 0, -285)
    Call P_ScrollbarModule.subInitVScrollBarPos(lstFuncList, cmdScroll(2), cmdScroll(3), ListScroll(1), 0, -285)
    Call P_ScrollbarModule.subInitVScrollBarPos(lstUserFuncList, cmdScroll(4), cmdScroll(5), ListScroll(2), 0, -285)
    ' ƒXƒN?[?ƒo[‚Ì?Šú‰»
    Call P_ScrollbarModule.subInitVScrollBarValue(ListScroll(0), 1, fgrdAccount7.Rows - 1, 1, 1, 10)
    txtEdit.Font.Size = 12
    txtEdit.Font.Bold = True
End Sub

'ƒ[ƒN•Ï”‚Ö‚ÌXV‚ğ‚µ‚Ü‚·B
Private Sub UpdateWork(ByVal intCol As Integer, ByVal intRow As Integer, ByVal strValue As String)

    Select Case intCol%
        Case DEFP_ACNAME_COL            'ƒAƒJƒEƒ“ƒg–¼Ì
            If Len(Trim$(strValue$)) <= 0 Then
                'ƒAƒJƒEƒ“ƒg–¼Ì‚ª‹ó‚Á‚Û‚È‚çƒf[ƒ^‚ğíœ‚µ‚Ü‚·Bi‚È‚¼Hj
                m_Accounts(intRow%).intAccountNo = 0
            Else
                m_Accounts(intRow%).intAccountNo = intRow%
            End If

            If m_Accounts(intRow%).strAccountName <> strValue$ Then
                m_Accounts(intRow%).strAccountName = strValue$
                Updatable = True
            End If
        Case DEFP_ACGROUP_COL           'ƒAƒJƒEƒ“ƒgƒOƒ‹[ƒv
            If m_Accounts(intRow%).strGroup <> strValue$ Then
                m_Accounts(intRow%).strGroup = strValue$
                Updatable = True
            End If
        Case DEFP_ACPASS_COL            'ƒAƒJƒEƒ“ƒgƒpƒXƒ[ƒh
            'ƒpƒXƒ[ƒhƒtƒB[ƒ‹ƒh‚ÌXV
            If m_Accounts(intRow%).strPassword <> strValue$ Then
                m_Accounts(intRow%).strPassword = strValue$
                Updatable = True
            End If
    End Select

End Sub

'ƒOƒŠƒbƒh‚ÌƒL[ƒR[ƒh‚Ì•ÒW
Private Sub FlexGridEdit(FGrid As VSFlexGrid, Edt As TextBox, ByVal intKeyCode As Integer, ByVal intShift As Integer)

    Dim strTemp     As String
    'Dim intLp       As Integer
    Dim intCol      As Integer
    Dim intRow      As Integer
    Dim sngCLeft    As Single
    Dim sngCTop     As Single
    Dim sngCWidth   As Single
    Dim sngCHeight  As Single

    With FGrid
        strTemp$ = .Text
        intCol% = .Col
        intRow% = .Row
        sngCLeft! = .CellLeft
        sngCTop! = .CellTop
        sngCWidth! = .CellWidth
        sngCHeight! = .CellHeight
    End With

    Select Case intKeyCode%
        Case vbKeyEscape        'ƒGƒXƒP[ƒvƒL[iI—¹j
            'ƒGƒXƒP[ƒvƒL[‰Ÿ‰º
            Unload Me
            Exit Sub
            'ƒvƒƒOƒ‰ƒ€‚ÌI—¹ˆ—‚Ì‚½‚ß‚ÌƒR[ƒh‚ğ‚±‚±‚É‘‚­B
        Case vbKeySpace
            ActiveMode = AM_ACFUNCEDIT
            Exit Sub
        Case 0 To 32            'ƒXƒy[ƒXƒL[‘¼§ŒäƒL[
            'ƒXƒy[ƒXƒL[‰Ÿ‰º
            'ƒJƒ‰ƒ€ˆÊ’u‚É‚æ‚éˆ—‚ÌU‚è•ª‚¯
            Select Case intCol%
                Case DEFP_ACNAME_COL        'ƒAƒJƒEƒ“ƒg–¼Ì
                    If AccountEditMode Then             'ƒAƒJƒEƒ“ƒg•ÒWó‘Ô‚Å‚È‚¢‚Æ•ÒW‚Å‚«‚È‚¢B
                        'Œ»İ‚Ì“à—e‚ğ•¡Ê‚·‚é
                        With Edt
                            ' .IMEMode = vbIMEModeOff
                            .PasswordChar = ""
                            .MaxLength = DEF_ACNAME_CHARNUM
                            .Text = m_Accounts(intRow%).strAccountName
                            .SelStart = Len(strTemp$)
                        End With
                    End If
                Case DEFP_ACGROUP_COL       'ƒAƒJƒEƒ“ƒgƒOƒ‹[ƒv
                    'ƒAƒJƒEƒ“ƒgî•ñ‚Ì‚È‚¢‚Æ‚±‚ë‚Í•ÒW‚Å‚«‚È‚¢
                    If m_Accounts(intRow%).intAccountNo = 0 Then
                        Exit Sub
                    End If
                    'Œ»İ‚Ì“à—e‚ğ•¡Ê‚·‚é
                    With Edt
                        ' .IMEMode = vbIMEModeOff
                        .PasswordChar = ""
                        .MaxLength = DEF_ACGROUP_CHARNUM
                        .Text = m_Accounts(intRow%).strGroup
                        .SelStart = Len(strTemp$)
                    End With
                Case DEFP_ACPASS_COL        'ƒAƒJƒEƒ“ƒgƒpƒXƒ[ƒh
                    'ƒAƒJƒEƒ“ƒgî•ñ‚Ì‚È‚¢‚Æ‚±‚ë‚Í•ÒW‚Å‚«‚È‚¢
                    If m_Accounts(intRow%).intAccountNo = 0 Then
                        Exit Sub
                    End If

                    'Œ»İ‚Ì“à—e‚ğ•¡Ê‚·‚é
                    With Edt
                        ' .IMEMode = vbIMEModeOff
                        .PasswordChar = "*"
                        .MaxLength = DEF_ACPASSWORD_CHARNUM
                        .Text = m_Accounts(intRow%).strPassword
                        .SelStart = Len(strTemp$)
                    End With
            End Select
        Case Else
            '‚»‚Ì‘¼ƒL[‰Ÿ‰º
            Select Case intCol%
                Case DEFP_ACNAME_COL
                Case DEFP_ACGROUP_COL
                    'ƒAƒJƒEƒ“ƒgî•ñ‚Ì‚È‚¢‚Æ‚±‚ë‚Í•ÒW‚Å‚«‚È‚¢
                    If m_Accounts(intRow%).intAccountNo = 0 Then
                        Exit Sub
                    End If
                    Edt.MaxLength = DEF_ACGROUP_CHARNUM
                    Edt.PasswordChar = ""
                    Edt.Text = Chr(intKeyCode)
                    Edt.SelStart = Len(Edt.Text)
                Case DEFP_ACPASS_COL
                    'ƒAƒJƒEƒ“ƒgî•ñ‚Ì‚È‚¢‚Æ‚±‚ë‚Í•ÒW‚Å‚«‚È‚¢
                    If m_Accounts(intRow%).intAccountNo = 0 Then
                        Exit Sub
                    End If
                    Edt.MaxLength = DEF_ACPASSWORD_CHARNUM
                    Edt.PasswordChar = "*"
                    Edt.Text = Chr(intKeyCode)
                    Edt.SelStart = Len(Edt.Text)
            End Select
    End Select

    Select Case intCol%
        Case DEFP_ACNAME_COL            'ƒAƒJƒEƒ“ƒg–¼
            If AccountEditMode Then
                'ƒZƒ‹‚Ìã‚ÖˆÚ“®‚µ‚ÄƒtƒH[ƒJƒX‚ğˆÚ‚·
                Edt.Move sngCLeft!, sngCTop!, sngCWidth!, sngCHeight!
                Edt.Visible = True
                Edt.SetFocus
                AccountEditMode = False
            End If
        Case DEFP_ACGROUP_COL, DEFP_ACPASS_COL            'ƒAƒJƒEƒ“ƒgƒpƒXƒ[ƒh
            'ƒZƒ‹‚Ìã‚ÖˆÚ“®‚µ‚ÄƒtƒH[ƒJƒX‚ğˆÚ‚·
            Edt.Move sngCLeft!, sngCTop!, sngCWidth!, sngCHeight!
            Edt.Visible = True
            Edt.SetFocus
    End Select

End Sub

'ƒeƒLƒXƒgƒ{ƒbƒNƒX‚ÌƒL[ƒR[ƒh‚Ì•ÒW
Private Sub EditKeyCode(FGrid As VSFlexGrid, Edt As TextBox, ByVal intKeyCode As Integer, ByVal intShift As Integer)

    With FGrid
        Select Case intKeyCode%
            Case vbKeyEscape
                'ƒGƒXƒP[ƒvƒL[‰Ÿ‰ºi“ü—ÍƒLƒƒƒ“ƒZƒ‹j
                Edt.Visible = False
                FGrid.SetFocus
            Case vbKeyUp
            'ªƒL[‰Ÿ‰º
                If .Col = DEFP_ACNAME_COL Then
                    If Len(Trim$(Edt.Text)) <= 0 Then
                        Exit Sub
                    End If
                End If
                'ƒtƒH[ƒJƒX‚ğƒOƒŠƒbƒh‚É–ß‚µˆêsã‚ÖˆÚ“®‚µ‚Ü‚·B
                .SetFocus
                If .Row > .FixedRows Then
                    .Row = .Row - 1
                End If
            Case vbKeyDown, vbKeyReturn
                '«ƒL[‰Ÿ‰º
                If .Col = DEFP_ACNAME_COL Then
                    If Len(Trim$(Edt.Text)) <= 0 Then
                        Exit Sub
                    End If
                End If
                'ƒtƒH[ƒJƒX‚ğƒOƒŠƒbƒh‚É–ß‚µˆês‰º‚ÖˆÚ“®‚µ‚Ü‚·B
                .SetFocus
                If .Row < .Rows - 1 Then
                    .Row = .Row + 1
                End If
        End Select
    End With

End Sub

'ƒAƒJƒEƒ“ƒg‚Ì’Ç‰Á
Private Function AddAccount() As Integer
    Dim intLp       As Integer
    Dim intTgt      As Integer
    Dim intRet      As Integer

    intTgt% = 0
    '‹ó‚«ƒXƒy[ƒX‚Ìƒ`ƒFƒbƒN
    For intLp% = 1 To DEF_ACCOUNT_MAX
        If m_Accounts(intLp%).intAccountNo = 0 Then
            intTgt% = intLp%
            Exit For
        End If
    Next intLp%

    If intTgt% <> 0 Then
        '‹ó‚«ƒXƒy[ƒX—L‚è
        'ƒAƒNƒeƒBƒuƒZƒ‹‚ÌˆÚ“®
        With fgrdAccount7
            .Col = DEFP_ACNAME_COL
            .Row = intTgt%
        End With

        AccountEditMode = True          'ƒAƒJƒEƒ“ƒg•ÒWó‘Ô‚É‚·‚é
        '’¼ÚƒL[“ü—Í•”‚ğŒÄ‚Ño‚·B
        Call FlexGridEdit(fgrdAccount7, txtEdit, vbKeyReturn, 0)
        intRet% = 0
    Else
        intRet% = -1
    End If

    AddAccount = intRet%

End Function

'ƒAƒJƒEƒ“ƒg–¼‚Ì•ÒW
Private Function EditAccount(ByVal intAccountNo As Integer) As Integer
    Dim intRet      As Integer

    If m_Accounts(intAccountNo%).intAccountNo <> 0 Then
        'ƒf[ƒ^—L‚èOK
        'ƒAƒNƒeƒBƒuƒZƒ‹‚ÌˆÚ“®
        With fgrdAccount7
            .Col = DEFP_ACNAME_COL
            .Row = intAccountNo%
        End With

        AccountEditMode = True        'ƒAƒJƒEƒ“ƒg•ÒWó‘Ô‚É

        '’¼ÚƒL[“ü—Í•”‚ğŒÄ‚Ño‚·B
        Call FlexGridEdit(fgrdAccount7, txtEdit, vbKeyReturn, 0)
        intRet% = 0
    Else
        intRet% = -1
    End If

    EditAccount = intRet%

End Function

'ƒAƒJƒEƒ“ƒg‚ğíœ‚µ‚Ü‚·B
Private Function DeleteAccount(ByVal intAccountNo As Integer) As Integer

    Dim intRet      As Integer
    Dim intLp1      As Integer

    If m_Accounts(intAccountNo%).intAccountNo <> 0 Then
        'ƒf[ƒ^—L‚èOK
        'ƒf[ƒ^‚ğ1Œ‰Šú‰»
        m_Accounts(intAccountNo%).intAccountNo = 0

        ' ‰Šú‰»‚·‚é‚Æ‚«‚Í‘¼‚Ìî•ñ‚à‚·‚×‚Ä‰Šú‰»‚·‚é
        With m_Accounts(intAccountNo%)
            .strAccountName = ""
            .strGroup = ""
            .strPassword = ""
            For intLp1% = 1 To DEF_ACCOUNT_FUNCTION_MAX%
                .UseFunctions.intFuncNo(intLp1%) = 0
            Next intLp1%
        End With

        'ƒ[ƒN‚ğ®—‚³‚¹AŒ„ŠÔ‚ğ‚Â‚ß‚é
        Call RefreshAccount

        intRet% = 0
    Else
        intRet% = -1
    End If

    DeleteAccount = intRet%

End Function

'ƒAƒJƒEƒ“ƒgî•ñƒ[ƒN‚ğ®—‚µ‚ÄA‹ó‚«‚ª‚Å‚«‚½‚Æ‚±‚ë‚ğ‚Â‚ß‚Ü‚·B
Private Sub RefreshAccount()

    Dim intLp       As Integer
    Dim intLp2      As Integer
    Dim intWpos     As Integer

    'Œ„ŠÔ‚ğ‚Â‚ß‚Ü‚·B
    intWpos = 1
    For intLp% = 1 To DEF_ACCOUNT_MAX
        If m_Accounts(intLp%).intAccountNo <> 0 Then
            If intLp% <> intWpos% Then
                m_Accounts(intWpos%) = m_Accounts(intLp%)
                m_Accounts(intWpos%).intAccountNo = intWpos%
            End If
            intWpos% = intWpos% + 1
        End If
    Next intLp%

    'ã‚É‚¸‚ê‚½•ª‚ğ‚·‚×‚Ä‰Šú‰»‚µ‚Ü‚·B
    For intLp% = intWpos% To DEF_ACCOUNT_MAX
        With m_Accounts(intLp%)
            .intAccountNo = 0
            .strAccountName = ""
            .strGroup = ""
            .strPassword = ""
            With .UseFunctions
                For intLp2% = 1 To DEF_ACCOUNT_FUNCTION_MAX
                    .intFuncNo(intLp2%) = 0
                Next intLp2%
            End With
        End With
    Next intLp%

    '‰æ–Ê‚É”½‰f‚³‚¹‚Ü‚·B
    For intLp% = 1 To DEF_ACCOUNT_MAX
        Call SetAccountInfo(intLp%, m_Accounts(intLp%))
    Next intLp%
End Sub

'ƒAƒJƒEƒ“ƒgî•ñ‚ğ‰æ–Ê‚Ö•\¦‚µ‚Ü‚·B
Private Sub SetAccountInfo(ByVal intRow As Integer, uAccount As AccountDataType)

    With fgrdAccount7
        .TextMatrix(intRow%, DEFP_ACNAME_COL) = uAccount.strAccountName                     'ƒAƒJƒEƒ“ƒg
        .TextMatrix(intRow%, DEFP_ACGROUP_COL) = uAccount.strGroup                          'ƒOƒ‹[ƒv
        If uAccount.strPassword <> "" Then                                                  'ƒpƒXƒ[ƒh
            '“ü—ÍÏ‚İ‚È‚ç–‚ğ‚¢‚Á‚Ï‚¢•\¦‚·‚éB
            .TextMatrix(intRow%, DEFP_ACPASS_COL) = String$(DEF_ACPASSWORD_CHARNUM, "*")
        Else
            '–¢“ü—Í‚È‚ç‰½‚à•\¦‚µ‚È‚¢B
            .TextMatrix(intRow%, DEFP_ACPASS_COL) = ""
        End If
    End With

End Sub
'ƒtƒ“ƒNƒVƒ‡ƒ“ƒŠƒXƒgŠÔ‚Å‚·‚×‚Ä‚ÌƒAƒCƒeƒ€‚ğˆÚ“®‚µ‚Ü‚·
Private Sub FunctionAllMove(ByVal lstSrc As ListBox, ByVal lstdst As ListBox)
    Dim intLp       As Integer

    If lstSrc.ListCount > 0 Then
        With lstSrc
            For intLp% = 0 To .ListCount - 1
                lstdst.AddItem .List(intLp%)
                lstdst.ItemData(lstdst.NewIndex) = .ItemData(intLp%)
            Next intLp%
            .Clear
        End With
        Call UpdateFuncListWork(fgrdAccount7.Row)
        FuncListUpdatable = True
    End If

End Sub

'ƒtƒ“ƒNƒVƒ‡ƒ“ƒŠƒXƒgŠÔ‚Å’Pˆê‚ÌƒAƒCƒeƒ€‚ğˆÚ“®‚µ‚Ü‚·
Private Sub FunctionOneMove(ByVal intIndex%, ByVal lstSrc As ListBox, ByVal lstdst As ListBox)

    With lstSrc
        If intIndex% <> -1 And .ListCount > 0 Then
            lstdst.AddItem .List(intIndex%)
            lstdst.ItemData(lstdst.NewIndex) = .ItemData(intIndex%)
            .RemoveItem intIndex%
            If intIndex% < .ListCount Then
                .ListIndex = intIndex%
            Else
                .ListIndex = .ListCount - 1
            End If
            Call UpdateFuncListWork(fgrdAccount7.Row)
            FuncListUpdatable = True
        End If
    End With

End Sub

Private Sub FunctionMultiMove(ByVal lstSrc As ListBox, ByVal lstdst As ListBox)

    Dim intLp       As Integer
    Dim intMoveCount As Integer

    With lstSrc

        intMoveCount% = 0
        For intLp% = 0 To .ListCount - 1
            '‘I‘ğÏ‚İ‚Ì‚İˆÚ“®
            If .Selected(intLp%) Then
                lstdst.AddItem .List(intLp%)
                lstdst.ItemData(lstdst.NewIndex) = .ItemData(intLp%)
                .ItemData(intLp%) = -1      'íœƒtƒ‰ƒO
                intMoveCount% = intMoveCount% + 1
            End If
        Next intLp%

        'íœƒtƒ‰ƒO‚Ì‚½‚Á‚Ä‚¢‚é•¨‚ğíœ
        For intLp% = .ListCount - 1 To 0 Step -1
            If .ItemData(intLp%) = -1 Then
                .RemoveItem intLp%
            End If
        Next intLp%

        If intMoveCount% <> 0 Then
            Call UpdateFuncListWork(fgrdAccount7.Row)
            FuncListUpdatable = True
        End If
    End With

End Sub

'ƒtƒ@ƒ“ƒNƒVƒ‡ƒ“ƒŠƒXƒgEƒ†[ƒU[ƒtƒ@ƒ“ƒNƒVƒ‡ƒ“ƒŠƒXƒg‚ğ‰Šú‰»‚µ‚Ü‚·B
'
Private Sub FuncListsInitialize(AcFuncs As AccountFunctionsType)
    Dim intLp           As Integer
    Dim intLp2          As Integer

    'ƒtƒ@ƒ“ƒNƒVƒ‡ƒ“ƒŠƒXƒg‚Ìİ’è
    With lstFuncList
        .Clear
        For intLp% = 1 To DEF_ACCOUNT_FUNCTION_MAX
            If m_AcFuncList(intLp%).fEnabled Then
                    .AddItem m_AcFuncList(intLp%).strFuncNameE

                .ItemData(.NewIndex) = m_AcFuncList(intLp%).intFuncNo%
            End If
        Next intLp%
    End With

    Dim intFuncNo       As Integer
    lstUserFuncList.Clear
    With AcFuncs
        For intLp% = 1 To DEF_ACCOUNT_FUNCTION_MAX
            '“o˜^ƒtƒ@ƒ“ƒNƒVƒ‡ƒ“‚©ƒ`ƒFƒbƒN
            If .intFuncNo(intLp%) <> 0 Then
                intFuncNo% = .intFuncNo(intLp%)
                '“o˜^ƒtƒ@ƒ“ƒNƒVƒ‡ƒ“‚ğƒtƒ@ƒ“ƒNƒVƒ‡ƒ“ƒŠƒXƒg‚©‚ç’T‚µo‚µA
                'Œ©‚Â‚©‚Á‚½•¨‚ğƒ†[ƒU[ƒŠƒXƒg‚É’Ç‰Á
                With lstFuncList
                    For intLp2% = 0 To .ListCount - 1
                        If intFuncNo% = .ItemData(intLp2%) Then
                            lstUserFuncList.AddItem .List(intLp2%)
                            lstUserFuncList.ItemData(lstUserFuncList.NewIndex) = .ItemData(intLp2%)
                            .ItemData(intLp2%) = -1         'íœƒtƒ‰ƒO‚ğ—§‚Ä‚é
                            Exit For
                        End If
                    Next intLp2%
                End With
            End If
        Next intLp%
    End With

    'íœƒtƒ‰ƒO‚ª‚½‚Á‚Ä‚¢‚é•¨‚ğÁ‚·
    With lstFuncList
        For intLp% = .ListCount - 1 To 0 Step -1
            If .ItemData(intLp%) = -1 Then
                .RemoveItem intLp%
            End If
        Next intLp%
    End With

End Sub

Private Sub UpdateFuncListWork(ByVal intAcNo As Integer)

    Dim intLp       As Integer
    Dim intPos      As Integer

    With m_Accounts(intAcNo%).UseFunctions
        intPos% = 1
        For intLp% = 0 To lstUserFuncList.ListCount - 1
            .intFuncNo(intPos%) = lstUserFuncList.ItemData(intLp%)
            intPos% = intPos% + 1
        Next intLp%

        For intLp% = intPos% To DEF_ACCOUNT_FUNCTION_MAX
            .intFuncNo(intLp%) = 0
        Next intLp%
    End With

End Sub

Private Sub cm3Exec_Click(Index As Integer)

    Dim Iret        As Integer

    Select Case Index
        Case BTN_EXIT                               'I—¹
            '©•ª‚ğƒAƒ“ƒ[ƒh‚µ‚Ü‚·B
            Unload Me
        Case BTN_SAVE
            Dim intLp       As Integer
            Dim intLp2      As Integer
            Dim strAcName   As String
            Dim strAcName2  As String
            Dim fDuplicate  As Boolean

            'd•¡‚Ìƒ`ƒFƒbƒN
            For intLp% = 1 To DEF_ACCOUNT_MAX
                strAcName$ = m_Accounts(intLp%).strAccountName
                If Len(Trim$(strAcName$)) <= 0 Then Exit For
                For intLp2% = 1 To DEF_ACCOUNT_MAX
                    If intLp2% <> intLp% Then
                        strAcName2$ = m_Accounts(intLp2%).strAccountName
                        If Len(Trim$(strAcName2$)) <= 0 Then Exit For
                        If UCase$(strAcName$) = UCase$(strAcName2$) Then
                            fDuplicate = True
                            Exit For
                        End If
                    End If
                Next intLp2%
            Next intLp%

            If fDuplicate Then
                    pnlStatus.Caption = "Duplicate Accounts. Can't save Account Information."
                Exit Sub
            End If

            Call PutAccountAll(m_Accounts())
            If ActiveMode = AM_ACFUNCEDIT Then
                m_AcFuncs = m_Accounts(fgrdAccount7.Row).UseFunctions
            End If
            Updatable = False
                                
            Iret% = fncWriteOpLog("Account Edit", _
                                  "Account Edit", _
                                  "The edit preservation of the account was done.", _
                                  "The edit preservation of the account was done.", _
                                  "0", GetCurrentLoginUserName$, intNowBilingalFlag%)
                                  
                                  
            ' ƒIƒyƒŒ[ƒ^‘€ìƒCƒxƒ“ƒg•ñ
            Call SetHostEvent_OperatorCmd(E_OperatorCmd.AccountEdit)

        Case BTN_UNDO
            'ƒAƒJƒEƒ“ƒg‚ğƒ[ƒh‚µ‚Ü‚·
            Call GetAccountAll(m_Accounts())
            For intLp% = 1 To GetCurrentLoginUserNo%
                Call SetAccountInfo(intLp%, m_Accounts(intLp%))
            Next intLp%
            If ActiveMode = AM_ACFUNCEDIT Then
                m_AcFuncs = m_Accounts(fgrdAccount7.Row).UseFunctions
                Call FuncListsInitialize(m_AcFuncs)
            End If
            Updatable = False

        Case BTN_FUNCTION
            If m_Accounts(fgrdAccount7.Row).intAccountNo <> 0 Then
                If ActiveMode = AM_ACCOUNTEDIT Then
                    ActiveMode = AM_ACFUNCEDIT
                    mnuAccount(BTN_FUNCTION).Checked = True
                Else
                    ActiveMode = AM_ACCOUNTEDIT
                    mnuAccount(BTN_FUNCTION).Checked = False
                End If
            End If

        Case Else
            If Not txtEdit.Visible Then
                Select Case Index
                    Case BTN_ADD                                '’Ç‰Áƒ{ƒ^ƒ“FƒAƒJƒEƒ“ƒg‚Ì’Ç‰Á
                        Call AddAccount

                    Case BTN_EDIT                               '•ÒWƒ{ƒ^ƒ“FƒAƒJƒEƒ“ƒg–¼‚Ì•ÒW
                        Call EditAccount(fgrdAccount7.Row)

                    Case BTN_DELETE                             'íœƒ{ƒ^ƒ“FƒAƒJƒEƒ“ƒg‚Ìíœ
                        Call DeleteAccount(fgrdAccount7.Row)
                        Updatable = True
                End Select
            End If
    End Select
End Sub


Private Sub cm3Move_Click(Index As Integer)

    Select Case Index
        Case BTN_ALL_RIGHT          '‚·‚×‚Äƒ†[ƒU[‘¤‚ÖˆÚ“®‚µ‚Ü‚·
            Call FunctionAllMove(lstFuncList, lstUserFuncList)
            MoveMode(1) = MOVE_OFF
            If lstUserFuncList.SelCount = 0 Then
                MoveMode(1) = MOVE_ONE
            Else
                MoveMode(1) = MOVE_SEL
            End If
        Case BTN_SEL_RIGHT
            Call FunctionMultiMove(lstFuncList, lstUserFuncList)
            If lstFuncList.ListCount = 0 Then
                MoveMode(1) = MOVE_OFF
            Else
                MoveMode(1) = MOVE_ONE
            End If
        Case BTN_ONE_RIGHT          '1Œ‚ğƒ†[ƒU[ƒŠƒXƒg‚ÖˆÚ“®‚µ‚Ü‚·B
            Call FunctionOneMove(lstFuncList.ListIndex, lstFuncList, lstUserFuncList)
            If lstFuncList.ListCount = 0 Then
                MoveMode(1) = MOVE_OFF
            Else
                MoveMode(1) = MOVE_ONE
            End If
        Case BTN_ONE_LEFT           '1Œ‚ğƒŠƒXƒg‚Ö–ß‚µ‚Ü‚·B
            Call FunctionOneMove(lstUserFuncList.ListIndex, lstUserFuncList, lstFuncList)
            If lstUserFuncList.ListCount = 0 Then
                MoveMode(-1) = MOVE_OFF
            Else
                MoveMode(-1) = MOVE_ONE
            End If
        Case BTN_SEL_LEFT
            Call FunctionMultiMove(lstUserFuncList, lstFuncList)
            If lstUserFuncList.ListCount = 0 Then
                MoveMode(-1) = MOVE_OFF
            Else
                MoveMode(-1) = MOVE_ONE
            End If
        Case BTN_ALL_LEFT           '‚·‚×‚ÄƒŠƒXƒg‚É–ß‚µ‚Ü‚·B
            Call FunctionAllMove(lstUserFuncList, lstFuncList)
            MoveMode(-1) = MOVE_OFF
            If lstFuncList.SelCount = 0 Then
                MoveMode(-1) = MOVE_ONE
            Else
                MoveMode(-1) = MOVE_SEL
            End If

        Case BTN_MOVE_UNDO
            Call FuncListsInitialize(m_AcFuncs)
            If lstFuncList.ListCount = 0 Then
                MoveMode(1) = MOVE_OFF
            Else
                MoveMode(1) = MOVE_ONE
            End If
            If lstUserFuncList.ListCount = 0 Then
                MoveMode(-1) = MOVE_OFF
            Else
                MoveMode(-1) = MOVE_ONE
            End If
            FuncListUpdatable = False

    End Select

    Call subInitScrollBar(1, lstFuncList, 12)
    Call subInitScrollBar(2, lstUserFuncList, 12)

End Sub

Private Sub fgrdAccount7_Click()

    Call StatusPanelReset

    'ƒXƒy[ƒX‚ğ‰Ÿ‚µ‚½‚Ì‚ğƒVƒ…ƒ~ƒŒ[ƒg
    Call FlexGridEdit(fgrdAccount7, txtEdit, vbKeyReturn, 0)

' ‰ŠúÃ·½Ä•\¦‚Ì‚¸‚ê‚ğC³
    txtEdit.SelStart = 0
    txtEdit.SelStart = Len(txtEdit.Text)

    If fgrdAccount7.Col = DEFP_ACPASS_COL Then
        ' ƒtƒH[ƒ€‚ªƒ[ƒh‚³‚ê‚Ä‚¢‚é‚©’²‚×‚é
        If IsLoadForm(dlgKeyBoard) = True Then Unload dlgKeyBoard
        Call InPutKeyBoard(txtEdit, INPUTFLAG_TXT2, DEF_ACPASSWORD_CHARNUM%, True, , True, Me)
    End If

End Sub

Private Sub fgrdAccount7_GotFocus()

    With fgrdAccount7
        'ƒeƒLƒXƒgƒ{ƒbƒNƒX•\¦’†‚È‚ç‚»‚Ì“à—e‚ğƒZƒ‹‚É•¡Ê‚µA”ñ•\¦‚É‚µ‚Ü‚·B
        If txtEdit.Visible Then
            If .Col = DEFP_ACPASS_COL Then
                'ƒpƒXƒ[ƒh‚ª“ü—Í‚³‚ê‚Ä‚¢‚ê‚ÎA–‚ğ‚¢‚Á‚Ï‚¢•\¦‚·‚éB‚È‚¯‚ê‚Î‰½‚à•\¦‚µ‚È‚¢B
                If Len(txtEdit.Text) > 0 Then
                    .Text = String$(DEF_ACPASSWORD_CHARNUM, "*")
                Else
                    .Text = ""
                End If
            Else
                'ƒpƒXƒ[ƒhˆÈŠO‚Í‘f’Ê‚è
                .Text = txtEdit.Text
            End If
            'ƒ[ƒN‚ÌXV
            Call UpdateWork(.Col, .Row, txtEdit.Text)
            'ƒeƒLƒXƒgƒ{ƒbƒNƒX•s‰Â‹
            txtEdit.Visible = False
        End If
    End With

End Sub

Private Sub fgrdAccount7_KeyDown(KeyCode As Integer, Shift As Integer)

    'ƒL[ƒR[ƒhƒ`ƒFƒbƒN
    If fgrdAccount7.Col = DEFP_ACNAME_COL Then
        Select Case KeyCode%
            Case vbKeyInsert                        'ƒCƒ“ƒT[ƒgƒL[ F ƒAƒJƒEƒ“ƒg’Ç‰Á‚ğŒÄ‚Ño‚·
                Call AddAccount
            Case vbKeyDelete                        'ƒfƒŠ[ƒgƒL[   F ƒAƒJƒEƒ“ƒgíœ‚ğŒÄ‚Ño‚·
                Call DeleteAccount(fgrdAccount7.Row)
                Updatable = True
            Case vbKeyReturn                        'ƒŠƒ^[ƒ“F ƒAƒJƒEƒ“ƒg•ÒW‚ğŒÄ‚Ño‚·
                Call EditAccount(fgrdAccount7.Row)

            ' ‰ŠúÃ·½Ä•\¦‚Ì‚¸‚ê‚ğC³
                txtEdit.SelStart = 0
                txtEdit.SelStart = Len(txtEdit.Text)
        End Select
    End If

End Sub

Private Sub fgrdAccount7_KeyPress(KeyAscii As Integer)

    'ƒL[ƒR[ƒhƒ`ƒFƒbƒN‚ğŒÄ‚Ño‚·
    Call FlexGridEdit(fgrdAccount7, txtEdit, KeyAscii, 0)

' ‰ŠúÃ·½Ä•\¦‚Ì‚¸‚ê‚ğC³
    txtEdit.SelStart = 0
    txtEdit.SelStart = Len(txtEdit.Text)

End Sub

'ƒZƒ‹‚ªˆÚ‚é’¼‘O‚É“à—e‚ğ•Û‘¶‚µ‚Ü‚·B
Private Sub fgrdAccount7_LeaveCell()

    With fgrdAccount7
        'ƒeƒLƒXƒgƒ{ƒbƒNƒX•\¦’†‚È‚ç‚»‚Ì“à—e‚ğƒZƒ‹‚É•¡Ê‚µA”ñ•\¦‚É‚µ‚Ü‚·B
        If txtEdit.Visible Then
            If .Col = DEFP_ACPASS_COL Then
                'ƒpƒXƒ[ƒh‚ª“ü—Í‚³‚ê‚Ä‚¢‚ê‚ÎA–‚ğ‚¢‚Á‚Ï‚¢•\¦‚·‚éB‚È‚¯‚ê‚Î‰½‚à•\¦‚µ‚È‚¢B
                If Len(txtEdit.Text) > 0 Then
                    .Text = String$(DEF_ACPASSWORD_CHARNUM, "*")
                Else
                    .Text = ""
                End If
            Else
                'ƒpƒXƒ[ƒhˆÈŠO‚Í‘f’Ê‚è
                .Text = txtEdit.Text
            End If
            'ƒ[ƒN‚ÌXV
            Call UpdateWork(.Col, .Row, txtEdit.Text)
            'ƒeƒLƒXƒgƒ{ƒbƒNƒX•s‰Â‹
            txtEdit.Visible = False
        End If
    End With

End Sub

'ƒXƒNƒ[ƒ‹‚É“ü—ÍƒRƒ“ƒgƒ[ƒ‹‚ğ•s‰Â‹‚É‚µ‚Ü‚·B
Private Sub fgrdAccount7_Scroll()

    'ƒeƒLƒXƒgƒ{ƒbƒNƒXƒRƒ“ƒgƒ[ƒ‹‚ğ”ñ•\¦‚É
    If txtEdit.Visible Then
        txtEdit.Visible = False
    End If

End Sub

Private Sub fgrdAccount7_SelChange()

    ListScroll(0).Value = fgrdAccount7.RowSel

End Sub

Private Sub Form_Activate()

    Dim intLevel        As Integer
    Dim intResult       As Integer

    If m_intPassMode% = DEF_FUNC_EXEC Then

        Select Case m_intAuthState(AUTH_STATUS_EXEC)
            Case AUTH_NONE  '”FØ‘O
                ActiveMode = AM_ACCOUNTEDIT
                Updatable = False

                'ƒRƒ“ƒgƒ[ƒ‹‚Ì–³Œø‰»iŒë“ü—Í–h~‚Ì‚½‚ßj
                Me.Enabled = False

                'PassIn‚ÌV‚µ‚¢ƒnƒ“ƒhƒ‹‚ğæ“¾‚·‚éB
                m_hPassIn = GetNewPassInHandle()
                'PassInƒtƒH[ƒ€‚Ö‚ÌQÆ‚ğæ“¾‚·‚éB
                Set m_frmPassIn = GetPassInFormInstance(m_hPassIn)
                '”FØƒŒƒxƒ‹‚Ìæ“¾
                intLevel% = GetFunctionPasswordLevel(DEFP_MY_PWFUNCNO1)
                'ƒpƒXƒ[ƒh“ü—Íƒ`ƒFƒbƒN‚ğs‚¤
                intResult% = Password.PasswordCheck(m_hPassIn%, intLevel%, , , , Me)
                If intResult% = 0 Then
                    If m_intAuthState(AUTH_STATUS_EXEC) = AUTH_NONE Then    ' ”FØ’†‚É
                        m_intAuthState(AUTH_STATUS_EXEC) = AUTH_NOW
                        Exit Sub
                    End If
                Else
                    Call m_frmPassIn_AuthTerminate(PASS_AUTH_NG)
                End If
                m_intPassMode = 0
            Case AUTH_NOW                           '”FØ’†
                'PassInƒtƒH[ƒ€‘O–Ê‚Ö
                m_frmPassIn.Show
            Case Else
        End Select
    End If

End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)

    Call OperationKeyPanelService(KeyCode%, Shift%)

End Sub

Private Sub Form_Load()

    ' ƒc[ƒ‹ƒo[‚Ìƒ{ƒ^ƒ“Š„‚è“–‚Ä
    Dim lngArrayIndex()     As Long
    Dim strArrayTag()       As String

    If DEFP_FUNCTION_EDIT = True Then
        ReDim lngArrayIndex&(9)
        ReDim strArrayTag$(9)

        lngArrayIndex&(0) = eTBR_Separator
        lngArrayIndex&(1) = eTBR_ExitSub
        lngArrayIndex&(2) = eTBR_Separator
        lngArrayIndex&(3) = eTBR_EditSave
        lngArrayIndex&(4) = eTBR_Cancel
        lngArrayIndex&(5) = eTBR_Separator
        lngArrayIndex&(6) = eTBR_Add
        lngArrayIndex&(7) = eTBR_Edit
        lngArrayIndex&(8) = eTBR_Del
        lngArrayIndex&(9) = eTBR_Separator
    Else
        ReDim lngArrayIndex&(4)
        ReDim strArrayTag$(4)

        lngArrayIndex&(0) = eTBR_Separator
        lngArrayIndex&(1) = eTBR_ExitSub
        lngArrayIndex&(2) = eTBR_Separator
        lngArrayIndex&(3) = eTBR_EditSave
        lngArrayIndex&(4) = eTBR_Cancel
    End If

    ' ƒc[ƒ‹ƒo[‰Šú‰»
    Call subToolbarSet(Me.ilsMenu, Me.tlbMenu, lngArrayIndex&, strArrayTag$)

    '”FØ‚Ü‚¾
    m_intPassMode = DEF_FUNC_EXEC
    m_intAuthState(AUTH_STATUS_EXEC) = AUTH_NONE
    m_intAuthState(AUTH_STATUS_EDIT) = AUTH_NONE
    MoveMode(1) = MOVE_OFF
    MoveMode(-1) = MOVE_OFF

    Updatable = False

    '‰æ–Ê‚ğ‰Šú‰»‚µ‚Ü‚·B
    Call InitializeForm

    ' ƒc[ƒ‹ƒo[‚Ìƒ{ƒ^ƒ“Š„‚è“–‚Ä
    If SYS_TOUCH_PANEL_ENABLED Then _
        Call subChangeVisibleMenu(False)

    Call CenterMovetoForm(Me)       'ƒZƒ“ƒ^ƒŠƒ“ƒO

End Sub

Private Sub lstFuncList_Click()

    Static lstSelCount  As Integer

    If lstFuncList.SelCount <> lstSelCount Then
        lstSelCount = lstFuncList.SelCount

        Select Case lstFuncList.SelCount
            Case 0
                MoveMode(1) = MOVE_ONE
            Case Else
                MoveMode(1) = MOVE_SEL
        End Select
    End If

    Call StatusPanelReset

End Sub

Private Sub lstFuncList_DblClick()

    'ˆÚ“®ƒ{ƒ^ƒ“‚ğƒVƒ…ƒ~ƒŒ[ƒgFˆê‚Â‰E‚Ö
    If lstFuncList.SelCount = 0 Then
        Call cm3Move_Click(BTN_ONE_RIGHT)
    Else
        Call cm3Move_Click(BTN_SEL_RIGHT)
    End If

End Sub

Private Sub lstFuncList_DragDrop(Source As Control, X As Single, Y As Single)

    If Source.Name = "lstUserFuncList" Then
        Call cm3Move_Click(BTN_SEL_LEFT)
    End If

End Sub

Private Sub lstFuncList_GotFocus()

    MoveMode(-1) = MOVE_OFF

    If lstFuncList.ListCount > 0 Then
        If lstFuncList.SelCount = 0 Then
            MoveMode(1) = MOVE_ONE
        Else
            MoveMode(1) = MOVE_SEL
        End If
    Else
        MoveMode(1) = MOVE_OFF
    End If

End Sub

Private Sub lstFuncList_KeyDown(KeyCode As Integer, Shift As Integer)

    Select Case KeyCode
        Case vbKeyReturn
            If lstFuncList.SelCount = 0 Then
                Call cm3Move_Click(BTN_ONE_RIGHT)
            Else
                Call cm3Move_Click(BTN_SEL_RIGHT)
            End If
        Case vbKeyA
            Call cm3Move_Click(BTN_ALL_RIGHT)
        Case vbKeyM
            If lstFuncList.SelCount > 0 Then
                Call cm3Move_Click(BTN_SEL_RIGHT)
            End If
        Case vbKeyU
            Call cm3Move_Click(BTN_MOVE_UNDO)
        Case vbKeyEscape, vbKeyBack
            ActiveMode = AM_ACCOUNTEDIT
    End Select

End Sub

Private Sub lstFuncList_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)

    'ƒhƒ‰ƒbƒO•ƒhƒƒbƒv‚Ì€”õ
    If (Button And vbLeftButton) = vbLeftButton Then
        With lstFuncList
            If .SelCount = 0 Then
                Exit Sub
            Else
                If .SelCount = 1 Then
                    .DragIcon = ilsImages.ListImages("DRAG_ICON_ONE").Picture
                Else
                    .DragIcon = ilsImages.ListImages("DRAG_ICON_MULTI").Picture
                End If
                .Drag
            End If
        End With
    End If

End Sub

Private Sub lstUserFuncList_Click()

    Static lstSelCount  As Integer

    If lstUserFuncList.SelCount <> lstSelCount Then
        lstSelCount = lstUserFuncList.SelCount

        Select Case lstUserFuncList.SelCount
        Case 0
            MoveMode(-1) = MOVE_ONE
        Case Else
            MoveMode(-1) = MOVE_SEL
        End Select
    End If

    Call StatusPanelReset

End Sub

Private Sub lstUserFuncList_DblClick()

    'ˆÚ“®ƒ{ƒ^ƒ“‚ğƒVƒ…ƒ~ƒŒ[ƒgF1‚Â¶‚Ö
    If lstUserFuncList.SelCount = 0 Then
        Call cm3Move_Click(BTN_ONE_LEFT)
    Else
        Call cm3Move_Click(BTN_SEL_LEFT)
    End If

End Sub

Private Sub lstUserFuncList_DragDrop(Source As Control, X As Single, Y As Single)

    If Source.Name = "lstFuncList" Then
        Call cm3Move_Click(BTN_SEL_RIGHT)
    End If

End Sub

Private Sub lstUserFuncList_GotFocus()

    MoveMode(1) = MOVE_OFF

    If lstUserFuncList.ListCount > 0 Then
        If lstUserFuncList.SelCount = 0 Then
            MoveMode(-1) = MOVE_ONE
        Else
            MoveMode(-1) = MOVE_SEL
        End If
    Else
        MoveMode(-1) = MOVE_OFF
    End If

End Sub

Private Sub lstUserFuncList_KeyDown(KeyCode As Integer, Shift As Integer)

    Select Case KeyCode
        Case vbKeyReturn
            If lstUserFuncList.SelCount = 0 Then
                Call cm3Move_Click(BTN_ONE_LEFT)
            Else
                Call cm3Move_Click(BTN_SEL_LEFT)
            End If
        Case vbKeyA
            Call cm3Move_Click(BTN_ALL_LEFT)
        Case vbKeyM
            If lstUserFuncList.SelCount > 0 Then
                Call cm3Move_Click(BTN_SEL_LEFT)
            End If
        Case vbKeyU
            Call cm3Move_Click(BTN_MOVE_UNDO)
        Case vbKeyEscape, vbKeyBack
            ActiveMode = AM_ACCOUNTEDIT
    End Select

End Sub

Private Sub lstUserFuncList_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)

    'ƒhƒ‰ƒbƒO•ƒhƒƒbƒv‚Ì€”õ
    If (Button And vbLeftButton) = vbLeftButton Then
        With lstUserFuncList
            If .SelCount = 0 Then
                Exit Sub
            Else
                If .SelCount = 1 Then
                    .DragIcon = ilsImages.ListImages("DRAG_ICON_ONE").Picture
                Else
                    .DragIcon = ilsImages.ListImages("DRAG_ICON_MULTI").Picture
                End If
                .Drag
            End If
        End With
    End If

End Sub

Private Sub m_frmPassIn_AuthTerminate(intResult As PasswordAuthResultConst)

    Dim intLp       As Integer

    Call Password.ReleasePassInHandle(m_hPassIn)
    Set m_frmPassIn = Nothing

    Me.Enabled = True

    If m_intPassMode = DEF_FUNC_EXEC Then
        Select Case intResult
            Case PASS_AUTH_NG      '”FØ¸”s
                m_intAuthState(AUTH_STATUS_EXEC) = AUTH_NONE
                Unload Me
            Case PASS_AUTH_OK, PASS_AUTH_SUPERUSER   'ƒm[ƒ}ƒ‹ƒ†[ƒU[
                'ƒtƒ@ƒ“ƒNƒVƒ‡ƒ“ƒŠƒXƒg‚Ì“Ç‚İ
                Call AcFuncListGet(m_AcFuncList())
                'ƒAƒJƒEƒ“ƒgî•ñ‚ğ“Ç‚İ‚İ‚Ü‚·B
                Call GetAccountAll(m_Accounts())
                '‰æ–Ê‚É”½‰f‚³‚¹‚Ü‚·B
'                For intLp% = 1 To DEF_ACCOUNT_MAX
                For intLp% = 1 To GetCurrentLoginUserNo%
                    Call SetAccountInfo(intLp%, m_Accounts(intLp%))
                Next intLp%
                'ƒRƒ“ƒgƒ[ƒ‹‚Ì—LŒ÷‰»
                fgrdAccount7.SetFocus
                m_intAuthState(AUTH_STATUS_EXEC) = AUTH_FINISHED
        End Select
    ElseIf m_intPassMode = DEF_FUNC_EDIT Then
        '•ÒWÊß½Ü°ÄŞ
    End If

    m_intPassMode = 0

End Sub

'•ÒWƒƒjƒ…[‚Ìˆ—
Private Sub mnuAccount_Click(Index As Integer)

    Select Case Index
        Case BTN_ADD                                'ƒAƒJƒEƒ“ƒg’Ç‰Á
            cm3Exec(BTN_ADD).Value = True
        Case BTN_EDIT                               'ƒAƒJƒEƒ“ƒg•ÒW
            cm3Exec(BTN_EDIT).Value = True

        ' ‰ŠúÃ·½Ä•\¦‚Ì‚¸‚ê‚ğC³
            txtEdit.SelStart = 0
            txtEdit.SelStart = Len(txtEdit.Text)

        Case BTN_DELETE                             'ƒAƒJƒEƒ“ƒgíœ
            cm3Exec(BTN_DELETE).Value = True
        Case BTN_FUNCTION                           'ƒAƒJƒEƒ“ƒg‹@”\•ÒW
            cm3Exec(BTN_FUNCTION).Value = True
    End Select

End Sub

'ƒtƒ@ƒCƒ‹ƒƒjƒ…[‚Ìˆ—
Private Sub mnuFile_Click(Index As Integer)

    Select Case Index
        Case BTN_UNDO                           'Œ³‚É–ß‚·
            txtEdit.Visible = False
            cm3Exec(BTN_UNDO).Value = True
            fgrdAccount7.SetFocus
        Case BTN_SAVE                           '•Û‘¶
            cm3Exec(BTN_SAVE).Value = True
        Case BTN_EXIT                           'I—¹
            cm3Exec(BTN_EXIT).Value = True
    End Select

End Sub

'
' ƒc[ƒ‹ƒo[‚Ìƒ{ƒ^ƒ“Š„‚è“–‚Ä
Private Sub tlbMenu_ButtonClick(ByVal Button As MSComctlLib.Button)

    Select Case Button.Tag
        Case eTBR_ExitSub                   ' I—¹(Exit)
            Call mnuFile_Click(3)
        Case eTBR_Cancel                     ' ’†~(Undo)
            Call mnuFile_Click(0)
        Case eTBR_EditSave                  ' •Û‘¶(Save)
            Call mnuFile_Click(1)
        Case eTBR_Add                       ' ’Ç‰Á(Add)
            Call mnuAccount_Click(4)
        Case eTBR_Edit                      ' •ÒW(Edit)
            Call mnuAccount_Click(5)
        Case eTBR_Del                       ' íœ(Delete)
            Call mnuAccount_Click(6)
    End Select

End Sub

Private Sub txtEdit_KeyDown(KeyCode As Integer, Shift As Integer)

    'ƒL[ƒR[ƒh•ÒW
    Call EditKeyCode(fgrdAccount7, txtEdit, KeyCode, Shift)

End Sub

Private Sub txtEdit_KeyPress(KeyAscii As Integer)

    'ƒeƒLƒXƒgƒ{ƒbƒNƒX‚Ö‚Ì•¡”s“ü—Í‚ğ‹Ö~‚·‚éB
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
    End If
    If Not CheckAsciiInput(Chr$(KeyAscii)) Then
        KeyAscii = 0
    End If

End Sub

'
' ƒc[ƒ‹ƒo[‚Ìƒ{ƒ^ƒ“Š„‚è“–‚Ä
Private Sub subToolBarEnableChange(ByVal blnEnabled As Boolean)

    With tlbMenu
        .Buttons(2).Enabled = blnEnabled    ' I—¹(Exit)
        .Buttons(4).Enabled = blnEnabled    ' ’†~(Undo)
        .Buttons(5).Enabled = blnEnabled    ' •Û‘¶(Save)
        .Buttons(7).Enabled = blnEnabled    ' ’Ç‰Á(Add)
        .Buttons(8).Enabled = blnEnabled    ' •ÒW(Edit)
        .Buttons(9).Enabled = blnEnabled    ' íœ(Delete)
        .Buttons(11).Enabled = blnEnabled   ' ƒtƒ@ƒ“ƒNƒVƒ‡ƒ“(Function)
    End With

End Sub
' ***

' ƒƒjƒ…[‚Ì•\¦Ø‘Ö
Private Sub subChangeVisibleMenu(ByVal blnVisible As Boolean)

    ' ƒƒjƒ…[ƒo[‚Ì•\¦İ’è
    mnuMenuBar(0).Visible = blnVisible
    mnuMenuBar(1).Visible = blnVisible

    ' ƒtƒH[ƒ€‚Ì‚‚³İ’è
    If Not blnVisible Then
        Me.Height = Me.Height - 285
    Else
        Me.Height = Me.Height + 285
    End If

End Sub

' ƒXƒNƒ[ƒ‹ƒ{ƒ^ƒ“ƒNƒŠƒbƒN(‰Ÿ‰ºAƒ^ƒCƒ}‰Šú‰»Aƒ^ƒCƒ}AŠJ•ú‚ÌƒCƒxƒ“ƒg‚Ì‘ã‘Ö)
Private Sub cmdScroll_Click(Index As Integer)

    Select Case Index
        Case 0, 1
            Call P_ScrollbarModule.subChangeVScrollBarValue(Index, ListScroll(0))
        Case 2, 3
            Call P_ScrollbarModule.subChangeVScrollBarValue(Index - 2, ListScroll(1))
        Case 4, 5
            Call P_ScrollbarModule.subChangeVScrollBarValue(Index - 4, ListScroll(2))
    End Select

End Sub

' ƒXƒNƒ[ƒ‹ƒo[—LŒøƒ`ƒFƒbƒN
' ˆø”  FintIndex  FƒXƒNƒ[ƒ‹ƒo[‚ÌƒCƒ“ƒfƒbƒNƒX”Ô†
' @@  FobjListBoxFƒ`ƒFƒbƒNæ‚ÌƒŠƒXƒgƒ{ƒbƒNƒX–¼
' @@  FintCount  FƒXƒNƒ[ƒ‹ƒo[‚ğ–³Œø‚É‚·‚éè‡’l
Private Sub subInitScrollBar( _
                        ByVal intIndex As Integer, _
                        ByVal objListBox As ListBox, _
                        ByVal intCount As Integer)

    ' ƒŠƒXƒgƒ{ƒbƒNƒX‚ÌƒAƒCƒeƒ€”‚ğ.Max‚Éæ“¾
    ListScroll(intIndex).Max = objListBox.ListCount

    ' .Max‚ğ‚à‚Æ‚ÉEnabledØ‘Ö(Enable‚Ì‚İ‰Šú‰»)
    If intCount < ListScroll(intIndex).Max Then
        ListScroll(intIndex).SmallChange = 1
        ListScroll(intIndex).LargeChange = intCount * 2
        ListScroll(intIndex).Enabled = True
        cmdScroll(intIndex * 2).Enabled = True
        cmdScroll(intIndex * 2 + 1).Enabled = True
    Else
        ListScroll(intIndex).Enabled = False
        cmdScroll(intIndex * 2).Enabled = False
        cmdScroll(intIndex * 2 + 1).Enabled = False
    End If

End Sub

Private Sub ListScroll_Change(Index As Integer)

    Dim lngRow As Long

    Select Case Index
        Case 0
            Call P_ScrollbarModule.subVScrollGrid(fgrdAccount7, ListScroll(0))
        Case 1
            Call P_ScrollbarModule.subVScrollListBox(lstFuncList, ListScroll(1))
        Case 2
            Call P_ScrollbarModule.subVScrollListBox(lstUserFuncList, ListScroll(2))
    End Select

End Sub

Private Sub ListScroll_Scroll(Index As Integer)

    Dim lngRow As Long

    Select Case Index
        Case 0
            fgrdAccount7.Row = ListScroll(0).Value
        Case 1
            Call P_ScrollbarModule.subVScrollListBox(lstFuncList, ListScroll(1))
        Case 2
            Call P_ScrollbarModule.subVScrollListBox(lstUserFuncList, ListScroll(2))
    End Select

End Sub
