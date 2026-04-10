VERSION 5.00
Object = "{D76D7130-4A96-11D3-BD95-D296DC2DD072}#1.0#0"; "Vsflex7D.ocx"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form frmRecipeEdit 
   BorderStyle     =   1  '³æ½u©T©w
   Caption         =   "Recipe Edit"
   ClientHeight    =   8925
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   14835
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Courier New"
      Size            =   12
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8925
   ScaleWidth      =   14835
   StartUpPosition =   3  '¨t²Î¹w³]­È
   Tag             =   "RecipeEditForm"
   Begin VB.PictureBox picSetvalue 
      Height          =   375
      Left            =   120
      ScaleHeight     =   315
      ScaleWidth      =   315
      TabIndex        =   14
      Top             =   720
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.Timer timDataRefresh 
      Left            =   780
      Top             =   180
   End
   Begin Threed.SSPanel pnlGridFrame 
      Height          =   8055
      Left            =   0
      TabIndex        =   0
      Top             =   870
      Width           =   14835
      _Version        =   65536
      _ExtentX        =   26167
      _ExtentY        =   14208
      _StockProps     =   15
      BackColor       =   12648384
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelWidth      =   2
      BorderWidth     =   1
      BevelInner      =   1
      RoundedCorners  =   0   'False
      FloodShowPct    =   -1  'True
      Begin VB.CommandButton cmdTip0 
         Caption         =   "È"
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   12
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   555
         Index           =   0
         Left            =   3340
         Style           =   1  '¹Ï¤ù¥~Æ[
         TabIndex        =   26
         Top             =   735
         Width           =   555
      End
      Begin VB.CommandButton cmdTip1 
         Caption         =   "É"
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   12
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   555
         Index           =   0
         Left            =   3340
         Style           =   1  '¹Ï¤ù¥~Æ[
         TabIndex        =   25
         Top             =   3510
         Width           =   555
      End
      Begin VB.CommandButton cmdPage0 
         Caption         =   "È"
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   12
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   555
         Index           =   0
         Left            =   3340
         Style           =   1  '¹Ï¤ù¥~Æ[
         TabIndex        =   24
         ToolTipText     =   "Page Up"
         Top             =   1290
         Width           =   555
      End
      Begin VB.CommandButton cmdPage1 
         Caption         =   "É"
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   12
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   555
         Index           =   0
         Left            =   3340
         Style           =   1  '¹Ï¤ù¥~Æ[
         TabIndex        =   23
         Top             =   2955
         Width           =   555
      End
      Begin VB.ComboBox CmbRecipeType 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   435
         Left            =   120
         Style           =   2  '³æ¯Â¤U©Ô¦¡
         TabIndex        =   17
         Top             =   240
         Visible         =   0   'False
         Width           =   2895
      End
      Begin VB.CommandButton cmdScroll1 
         Caption         =   "É"
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   12
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   555
         Index           =   0
         Left            =   3340
         Style           =   1  '¹Ï¤ù¥~Æ[
         TabIndex        =   5
         Top             =   2415
         Width           =   555
      End
      Begin VB.CommandButton cmdScroll0 
         Caption         =   "È"
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   12
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   555
         Index           =   0
         Left            =   3340
         Style           =   1  '¹Ï¤ù¥~Æ[
         TabIndex        =   4
         Top             =   1860
         Width           =   555
      End
      Begin VB.VScrollBar ListScroll 
         Height          =   1095
         Index           =   0
         Left            =   2460
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   1200
         Visible         =   0   'False
         Width           =   555
      End
      Begin Threed.SSPanel pnlTitle 
         Height          =   7815
         Left            =   3930
         TabIndex        =   1
         Top             =   120
         Width           =   10800
         _Version        =   65536
         _ExtentX        =   19050
         _ExtentY        =   13785
         _StockProps     =   15
         ForeColor       =   32768
         BackColor       =   12648384
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelWidth      =   2
         BorderWidth     =   1
         BevelInner      =   1
         RoundedCorners  =   0   'False
         FloodShowPct    =   -1  'True
         Font3D          =   2
         Alignment       =   6
         Begin VB.CommandButton cmdTip0 
            Caption         =   "È"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   555
            Index           =   1
            Left            =   10095
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   22
            Top             =   600
            Width           =   555
         End
         Begin VB.CommandButton cmdTip1 
            Caption         =   "É"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   555
            Index           =   1
            Left            =   10095
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   21
            Top             =   3375
            Width           =   555
         End
         Begin VB.CommandButton cmdPage1 
            Caption         =   "É"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   555
            Index           =   1
            Left            =   10095
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   20
            Top             =   2820
            Width           =   555
         End
         Begin VB.CommandButton cmdPage0 
            Caption         =   "È"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   555
            Index           =   1
            Left            =   10095
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   19
            ToolTipText     =   "Page Up"
            Top             =   1155
            Width           =   555
         End
         Begin VB.TextBox txtRecipeID 
            BackColor       =   &H00FFFFFF&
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
            IMEMode         =   2  'Ãö³¬
            Left            =   3840
            MaxLength       =   20
            TabIndex        =   9
            Top             =   120
            Visible         =   0   'False
            Width           =   4095
         End
         Begin VB.CommandButton cmdScroll1 
            Caption         =   "É"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   555
            Index           =   1
            Left            =   10095
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   12
            Top             =   2265
            Width           =   555
         End
         Begin VB.CommandButton cmdScroll0 
            Caption         =   "È"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   555
            Index           =   1
            Left            =   10095
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   11
            Top             =   1710
            Width           =   555
         End
         Begin VB.VScrollBar ListScroll 
            Height          =   975
            Index           =   1
            Left            =   9645
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   1125
            Visible         =   0   'False
            Width           =   555
         End
         Begin VB.ComboBox CmbRecipeTop 
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   15.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   435
            Left            =   120
            Style           =   2  '³æ¯Â¤U©Ô¦¡
            TabIndex        =   7
            Top             =   120
            Width           =   2055
         End
         Begin VSFlex7DAOCtl.VSFlexGrid gridRecipeOffLine 
            Height          =   7065
            Index           =   1
            Left            =   120
            TabIndex        =   10
            Top             =   600
            Width           =   9965
            _cx             =   17577
            _cy             =   12462
            _ConvInfo       =   1
            Appearance      =   1
            BorderStyle     =   1
            Enabled         =   -1  'True
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            MousePointer    =   0
            BackColor       =   12648447
            ForeColor       =   -2147483640
            BackColorFixed  =   -2147483633
            ForeColorFixed  =   -2147483630
            BackColorSel    =   65280
            ForeColorSel    =   0
            BackColorBkg    =   -2147483636
            BackColorAlternate=   8454143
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
            SelectionMode   =   1
            GridLines       =   1
            GridLinesFixed  =   2
            GridLineWidth   =   1
            Rows            =   51
            Cols            =   4
            FixedRows       =   1
            FixedCols       =   1
            RowHeightMin    =   0
            RowHeightMax    =   0
            ColWidthMin     =   0
            ColWidthMax     =   0
            ExtendLastCol   =   0   'False
            FormatString    =   $"frmRecipeEdit.frx":0000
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
               Index           =   1
               Left            =   0
               TabIndex        =   16
               Top             =   0
               Visible         =   0   'False
               Width           =   735
            End
         End
         Begin VB.Label lblDate 
            Alignment       =   1  '¾a¥k¹ï»ô
            Appearance      =   0  '¥­­±
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  '³z©ú
            Caption         =   "Label1"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   270
            Left            =   9885
            TabIndex        =   18
            Top             =   120
            Width           =   720
         End
         Begin VB.Label lblRecipeID 
            BorderStyle     =   1  '³æ½u©T©w
            Caption         =   "RecipeID"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   420
            Left            =   2400
            TabIndex        =   8
            Top             =   120
            Width           =   1455
         End
      End
      Begin VSFlex7DAOCtl.VSFlexGrid gridRecipeOffLine 
         Height          =   7185
         Index           =   0
         Left            =   120
         TabIndex        =   3
         Top             =   720
         Width           =   3210
         _cx             =   5662
         _cy             =   12674
         _ConvInfo       =   1
         Appearance      =   1
         BorderStyle     =   1
         Enabled         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   12
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MousePointer    =   0
         BackColor       =   12648447
         ForeColor       =   -2147483640
         BackColorFixed  =   -2147483633
         ForeColorFixed  =   -2147483630
         BackColorSel    =   65280
         ForeColorSel    =   0
         BackColorBkg    =   -2147483636
         BackColorAlternate=   8454143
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
         SelectionMode   =   1
         GridLines       =   1
         GridLinesFixed  =   2
         GridLineWidth   =   1
         Rows            =   101
         Cols            =   2
         FixedRows       =   1
         FixedCols       =   1
         RowHeightMin    =   0
         RowHeightMax    =   0
         ColWidthMin     =   0
         ColWidthMax     =   0
         ExtendLastCol   =   0   'False
         FormatString    =   $"frmRecipeEdit.frx":0082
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
            Index           =   0
            Left            =   0
            TabIndex        =   15
            Top             =   0
            Visible         =   0   'False
            Width           =   735
         End
      End
   End
   Begin MSComctlLib.ImageList ilsMenu 
      Left            =   0
      Top             =   0
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      MaskColor       =   12632256
      _Version        =   393216
   End
   Begin MSComctlLib.Toolbar tlbMenu 
      Align           =   1  '¹ï»ôªí³æ¤W¤è
      Height          =   630
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   14835
      _ExtentX        =   26167
      _ExtentY        =   1111
      ButtonWidth     =   609
      ButtonHeight    =   953
      Appearance      =   1
      _Version        =   393216
   End
End
Attribute VB_Name = "frmRecipeEdit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'============================================================================
'
'       ƒEƒFƒn[”—£‘•’u
'
'           [ frmRecipeEdit ]
'
'           Recipe‰æ–ÊƒtƒH[ƒ€
'
'----------------------------------------------------------------------------
'
'                           First-Revision  2008/12/01
'                           Rev 01          2009/02/10 By H.Tokieda •¡”Ú¼Ëß‘Î‰
'
' ===========================================================================
'
' +--------------------------------------------------------------------+
' |                                                                    |
' | ‚±‚Ìƒ\ƒtƒgƒEƒFƒA‚Ì’˜ìŒ ‚ÍAƒZƒtƒ@ƒeƒNƒmƒƒW[Š”®‰ïĞ‚É‚ ‚è‚Ü‚·B |
' | ƒZƒtƒ@ƒeƒNƒmƒƒW[Š”®‰ïĞ‚Ì‘–Ê‚É‚æ‚é‹–‘ø‚ğó‚¯‚é‚±‚Æ‚È‚­A       |
' | •¡ÊE“]ÚE“]—p‚·‚é‚±‚ÆA•¡»‚·‚é–A‹y‚Ñ”z•z‚·‚é–‚Í‹Ö~‚µ‚Ü‚·B |
' | ‚±‚Ìƒ\ƒtƒgƒEƒFƒA‚É“‹Ú‚³‚ê‚½‹@”\Eî•ñ‚Ìg—p‚É‚æ‚é‘æOÒ‚Ì         |
' | “Á‹–Œ EÀ—pVˆÄŒ EˆÓ Œ E’˜ìŒ ‚ÌNŠQ‚É‚Â‚¢‚ÄA                 |
' | •¾Ğ‚Í‚»‚ÌÓ”C‚ğ•‰‚¢‚Ü‚¹‚ñB                                       |
' | ‚±‚Ìƒ\ƒtƒgƒEƒFƒA‚É“‹Ú‚³‚ê‚½‹@”\E“à—e‚ÍA“Á‚É——R‚ğ’è‚ß‚é–‚â A  |
' | —\‚·‚é–‚È‚­«—ˆ•ÏX‚·‚éê‡‚ª‚ ‚è‚Ü‚·B                         |
' |                                                                    |
' +--------------------------------------------------------------------+
'
Option Explicit
'================================================================
'   ’è”éŒ¾
'================================================================
' ƒƒOFunction–¼
Private Const FUNCTION_NAME_E           As String = "RecipeEdit"                ' ‘€ìƒƒOƒtƒ@ƒ“ƒNƒVƒ‡ƒ“–¼ English
Private Const FUNCTION_NAME_J           As String = "RecipeEdit"     '' "ƒŒƒVƒs•ÒW"                ' ‘€ìƒƒOƒtƒ@ƒ“ƒNƒVƒ‡ƒ“–¼ Japanese
'   Gridƒ^ƒCƒgƒ‹İ’è
Private Const GRID_TITLE0_E             As String = "No.|RecipeID"
Private Const GRID_TITLE0_J             As String = "No.|RecipeID"    ''  "”Ô†|ƒŒƒVƒsID"

Private Const GRID_TITLE1_E             As String = "No.|ParameterName|Range|Data|FileNo|Pos"
Private Const GRID_TITLE1_J             As String = "No.|ParameterName|Range|Data|FileNo|Pos"     ''  "”Ô†|ƒpƒ‰ƒ[ƒ^|”ÍˆÍ|ƒf[ƒ^|FileNo|Pos"

Private Const GRID_TITLE2_E             As String = "No.|ProductName"
Private Const GRID_TITLE2_J             As String = "No.|ProductName"     '' "”Ô†|•i–¼"

Private Const DEFP_INTERVAL                 As Integer = 5000
Private Const DEFP_GRID_FONT_SIZE           As Integer = 9
'
Private Const DEFP_COLOR_LITEPINK           As Long = &HCCCCFF
Private Const DEFP_COLOR_BLACK              As Long = &H0&

' ƒpƒXƒ[ƒhŠÖŒW‚Ìˆ—
Private Const DEFP_MY_PWFUNCNO              As Integer = 411    ' •ÒW

Private blnFormActivateFlag     As Boolean              ' ƒtƒH[ƒ€—LŒøó‘Ô (True : ƒtƒH[ƒ€—LŒø False : ƒtƒH[ƒ€–³Œø)
Private Const DEFP_DISP_DATETIME            As Boolean = False  ' Date/Time True:•\¦/Fasle:”ñ•\¦

Private Const GRID_VALINPUTLEN          As Integer = 7                          ' 7Œ… “ü—Í‰Â”\Œ…”
Private Const GRID_SETVALCOL            As Integer = 3                          ' İ’è’l
Private strOriginalRecipe               As String
'================================================================
'   enuméŒ¾
'================================================================
Private Enum enumCommandNo                              ' ƒRƒ}ƒ“ƒhƒ{ƒ^ƒ“
    eSeparator1 = 1
    eExit
    eSeparator2
    eEdit
    eSave
    eCancel
    eSeparator3
    eSend
    eCopy
    ePaste
    eDel
    eSeparator4
    eCSV
    eLoad
    eSeparator5
    eHelp
    eRemove
    eSeparator6
    eGraph
End Enum

Private Enum enumGridCol
    eGridNo = 0
    eGridRecipeID
    eGridEquipment
End Enum

Private Enum enumDlgFuncNum ' Šm”FÀŞ²±Û¸Ş‚Ì‹@”\—ñ‹“’l
    edfn_Void = 0           ' –³Œø’l
    edfn_Save               ' Save‹@”\
    edfn_Delete             ' Delete‹@”\
End Enum

'================================================================
'   \‘¢‘ÌéŒ¾
'================================================================

'================================================================
'   •Ï”éŒ¾
'================================================================
Private m_hPassIn                   As Integer
Private m_intAuthState              As Integer          ' ”FØó‘Ôi0:‚Ü‚¾ 1:”FØ’† 2:”FØÏ‚İ)
Private WithEvents m_frmPassIn      As frmPasswordInput ' ƒpƒXƒ[ƒh“ü—ÍƒtƒH[ƒ€‚Ö‚ÌQÆ
Attribute m_frmPassIn.VB_VarHelpID = -1

Private m_blnNoScroll               As Boolean
Private m_blnEditMode               As Boolean          ' Edit Mode :True = Edit Mode
Private m_lngCopyRecipe             As Long             ' ºËß°—pÚ¼Ëß”Ô†(Œ^•ÏX)
Private m_lngCurRcpType             As Long             ' Ú¼Ëßí•Ê
Private m_lngCurRcpRowPos           As Long             ' Ú¼Ëßs”Ô†
Private m_clsEditItem               As New StringListClass
Private m_blnCopy                   As Boolean
Private m_typRecipeData             As RecipeDataType

Private WithEvents m_frmCSVSelect   As frmCSVSelect
Attribute m_frmCSVSelect.VB_VarHelpID = -1
Private WithEvents m_frmMsgDialog   As frmMsgDialog     ' Šm”FÀŞ²±Û¸Ş(“¯g—p•s‰Â)
Attribute m_frmMsgDialog.VB_VarHelpID = -1
Private m_enmFuncNum                As enumDlgFuncNum   ' Šm”FÀŞ²±Û¸Ş‚Ì‹@”\”Ô†
Private m_intCSV_Flag               As Integer

' KeyBoardŠÖŒW
Private m_lngKeyBoard_Row           As Long
Private m_lngKeyBoard_TopRow        As Long
'-----------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FCmbRecipeTop_Click
' ‹@  ”\FCmbRecipeTop¸Ø¯¸²ÍŞİÄ
' ˆø  ”F–³‚µ
' statusFºİÎŞÎŞ¯¸½‚Ì²İÃŞ¯¸½”Ô†‚Ì•ÏŠ·‘Î‰
' ---------------------------------------------------------------------------
Private Sub CmbRecipeTop_Click()

    Dim intSel              As Integer
    Dim lngAns              As Long
    Dim lngTypePos          As Long
    Dim strLog              As String
    '
    Call Err.Clear
    On Error GoTo ErrExit
    
    strLog$ = "CmbRecipeTop_Click"
    
    intSel% = CmbRecipeTop.ListIndex + 1
    If (1 <= intSel%) And (intSel% <= m_typRecipeListIndex.intFileMaxCount%) Then
        ' ƒŒƒVƒs•\¦
        lngAns& = RecipeTypeGetByRcpTopID&(intSel%, lngTypePos&)
        If lngAns& <> 0 Then
            Call zsubLog(strLog$, "Ans:[" & lngAns& & "]", True)
            GoTo ExitSub
        End If
        Call RecipeDisp(gridRecipeOffLine(1), lngTypePos&)
    End If
    
    Call subChangeScrollbar(1)

ExitSub:
    On Error GoTo 0
Exit Sub
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
GoTo ExitSub
End Sub

' ---------------------------------------------------------------------------
' ŠÖ”–¼FCmbRecipeType_Click
' ‹@  ”\FCmbRecipeType¸Ø¯¸²ÍŞİÄ
' ˆø  ”F–³‚µ
' statusFV‹Kì¬
' ---------------------------------------------------------------------------
Private Sub CmbRecipeType_Click()
    
    Dim intPos      As Integer
    Dim lngRcpNum   As Long
    Dim lngRowPos   As Long
    Dim lngAns      As Long
    Dim lngRowCount As Long
    Dim lngSetRows  As Long
    Dim strLog      As String
    
    Call Err.Clear
    On Error GoTo ErrExit
    
    strLog$ = "CmbRecipeType_Click"
    
    intPos% = Me.CmbRecipeType.ListIndex%
    If -1 < intPos% Then
        ' s”¾¯Ä
        lngSetRows& = 0
        lngRowCount& = gridRecipeOffLine(0).Rows&
        If intPos% = 0 Then
            If lngRowCount& = g_typSystemParam.typRecipe.intRecipeTypeCount% * DEFP_RECIPE_MAX% + 1 Then
                ' •\¦•ÏX–³(All to All)
                Exit Sub
            End If
            ' grid‚Ìs”‚ªAll•ª•K—v‚É‚È‚Á‚½
            lngSetRows& = 1
            GoSub SetGridRows
            ' Ú¼ËßID‚ğÄ•\¦‚·‚é
            Call subIniGridStyle(0, gridRecipeOffLine(0))
        ElseIf DEFP_RECIPE_MAX% + 1 < lngRowCount& Then
            ' grid‚Ìs”‚ªDEFP_RECIPE_MAX%•ª‚É‚È‚Á‚½
            lngSetRows& = DEFP_RECIPE_MAX% + 1
            GoSub SetGridRows
        End If
        '
        ' ºİÎŞ‚Ì²İÃŞ¯¸½‚ğŒ³‚ÉÚ¼Ëßí•Ê”Ô†‚ğ¾¯Ä(RecipeIDDisp“à‚Åg—p‚·‚é‚½‚ß)
        If m_lngCurRcpType& <> intPos% Then
            If 0 < intPos% Then
                ' Ú¼Ëßí•Ê‚ª•Ï‚í‚Á‚½
                m_lngCurRcpType& = intPos%
            End If
            ' ƒŒƒVƒsID•\¦
            Call RecipeIDDisp(gridRecipeOffLine(0))
            '
            ' 1s–Ú‚ÌÃŞ°À‚ğ¾¯Ä,Ú¼Ëß”Ô†‚É•ÏŠ·‚·‚é
            lngRowPos& = 1
            lngAns& = RecipeNumGetByRowPos&(lngRowPos&, lngRcpNum&)
            If lngAns& <> 0 Then
                Call zsubLog(strLog$, "RecipeNumGetByRowPos: Ans:[" & lngAns& & "], RowPos:[" & lngRowPos& & "]", True)
                GoTo ExitSub
            End If
            ' •ÛÃŞ°ÀXV!!
            m_typRecipeData = g_typRecipeData(lngRcpNum&)
            g_typRecipeGraph = m_typRecipeData
            gridRecipeOffLine(0).TopRow = lngRowPos&
            gridRecipeOffLine(0).Row& = lngRowPos&
            
            ' •\¦‚ğXV
            Call subUpdateCmbRecipeTop
        End If
        
        Call subChangeScrollbar(0)
    End If

ExitSub:
    On Error GoTo 0
Exit Sub
SetGridRows:
    gridRecipeOffLine(0).Rows& = lngSetRows&
Return
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
GoTo ExitSub
End Sub

Private Sub Form_Activate()
    
    If Not blnFormActivateFlag Then
        '
        ' ƒtƒH[ƒ€‚ğˆê”Ôè‘O‚Éo‚·
        Call TopSetWindow(Me)

        blnFormActivateFlag = True                                          ' ƒtƒH[ƒ€ƒAƒNƒeƒBƒuƒtƒ‰ƒOOn

    End If

End Sub

' ---------------------------------------------------------------------------
' ŠÖ”–¼FForm_Load
' ‹@  ”\FForm“Ç²ÍŞİÄ(‰Šúİ’è)
' ˆø  ”F–³‚µ
' statusF•¡”Ú¼Ëß(6inch,8inch)‘Î‰C³
' ---------------------------------------------------------------------------
Private Sub Form_Load()

    Dim intLp1              As Integer
    Dim intMax              As Integer
    Dim lngArrayIndex()     As Long
    Dim lngRcpNum           As Long
    Dim lngRcpType          As Long
    Dim lngAns              As Long
    Dim strArrayTag()       As String
    Dim strLog              As String
    Dim strLogDesc          As String
    Dim strTypeName         As String
    
    Call Err.Clear
    On Error GoTo ErrExit
    '
    strLog$ = "Form_Load"
    
    Set m_frmCSVSelect = New frmCSVSelect
    Set m_frmMsgDialog = New frmMsgDialog

        Me.Caption$ = FUNCTION_NAME_E$
        Me.lblRecipeID.Caption = "RecipeID"
        strTypeName$ = "All Recipe"
    m_blnEditMode = False
    m_blnCopy = False

    ReDim lngArrayIndex&(18)
    ReDim strArrayTag$(18)
    
    lngArrayIndex&(0) = eTBR_Separator
    lngArrayIndex&(1) = eTBR_ExitSub
    lngArrayIndex&(2) = eTBR_Separator
    lngArrayIndex&(3) = eTBR_Edit
    lngArrayIndex&(4) = eTBR_Save
    lngArrayIndex&(5) = eTBR_Cancel
    lngArrayIndex&(6) = eTBR_Separator
    lngArrayIndex&(7) = eTBR_Send
    lngArrayIndex&(8) = eTBR_Copy
    lngArrayIndex&(9) = eTBR_Paste
    lngArrayIndex&(10) = eTBR_Del
    lngArrayIndex&(11) = eTBR_Separator
    lngArrayIndex&(12) = eTBR_CSV
    lngArrayIndex&(13) = eTBR_Load
    lngArrayIndex&(14) = eTBR_Separator
    lngArrayIndex&(15) = eTBR_Help
    lngArrayIndex&(16) = eTBR_Remove
    lngArrayIndex&(17) = eTBR_Separator
    lngArrayIndex&(18) = eTBR_Graph

    ' ƒc[ƒ‹ƒo[‰Šú‰»
    Call subToolbarSet(Me.ilsMenu, Me.tlbMenu, lngArrayIndex&, strArrayTag$)
    Call subEnableChange(0)

    ' ƒOƒŠƒbƒhƒXƒ^ƒCƒ‹İ’è
    Call subIniGridStyle(0, gridRecipeOffLine(0))
    Call subIniGridStyle(1, gridRecipeOffLine(1))

    'ƒŒƒVƒs‘I‘ğƒvƒ‹ƒ_ƒEƒ“ƒƒjƒ…[ì¬
    lngRcpNum& = 1
    m_typRecipeData = g_typRecipeData(lngRcpNum&)
    g_typRecipeGraph = m_typRecipeData

    lngAns& = RecipeFileControl.RecipeTypeGetByRcpNum&(lngRcpNum&, lngRcpType&)
    If lngAns& <> 0 Then
        strLogDesc$ = "RecipeTypeGetByRcpNum: Ans:[" & lngAns& & "], RcpNum:[" & lngRcpNum& & "]"
        GoTo ExitSub
    End If
    m_lngCurRcpType& = lngRcpType&
    '
    ' Ú¼Ëßí•ÊÌßÙÀŞ³İÒÆ­°ì¬
    CmbRecipeType.Clear
    '
    ' •¡”Ú¼Ëßí•Ê‘I‘ğ”»’è
    intMax% = g_typSystemParam.typRecipe.intRecipeTypeCount%
    If 1 < intMax% Then
        ' 2í—ŞˆÈã‚ÌƒŒƒVƒs‚ª‚ ‚é‚ÍALL‚ğ’Ç‰Á‚·‚é
        Call Me.CmbRecipeType.AddItem(strTypeName$)
    End If
    '
    For intLp1% = 1 To intMax%
        ' g—pE–¢g—p‚ÉŠÖ‚í‚ç‚¸¾¯Ä
        strTypeName$ = m_typRecipeListIndex.strTypeName$(intLp1%)
        If strTypeName$ = "" Then
            strTypeName$ = "Type-" & Format(intLp1%, "00")
        End If
        Call Me.CmbRecipeType.AddItem(strTypeName$)
    Next intLp1%
    Me.CmbRecipeType.ListIndex% = 0
    '
    ' ƒŒƒVƒsID•\¦
    Call RecipeIDDisp(gridRecipeOffLine(0))
    
    Call subUpdateCmbRecipeTop(0) ' æ“ª(ListIndex:0)‚ğƒZƒbƒg
    Call P_ScrollbarModule.subInitPos(gridRecipeOffLine(0), _
                                      cmdScroll0(0), cmdScroll1(0), _
                                      cmdPage0(0), cmdPage1(0), _
                                      cmdTip0(0), cmdTip1(0), _
                                      0, -10 _
                                     )
    Call subChangeScrollbar(0)
    Call P_ScrollbarModule.subInitPos(gridRecipeOffLine(1), _
                                      cmdScroll0(1), cmdScroll1(1), _
                                      cmdPage0(1), cmdPage1(1), _
                                      cmdTip0(1), cmdTip1(1), _
                                      0, -10 _
                                     )
    Call subChangeScrollbar(1)

    Call CenterMovetoForm(Me)
    
    timDataRefresh.Interval = DEFP_INTERVAL%
    timDataRefresh.Enabled = True

    ' ”FØ‚Ü‚¾
    m_intAuthState = AUTH_NONE

ExitSub:
    On Error GoTo 0
Exit Sub
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
GoTo ExitSub
End Sub
'-----------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FForm_QueryUnload
' ‹@  ”\FFormI—¹‘O²ÍŞİÄ(I—¹ˆ—)
' ˆø  ”F–³‚µ
' statusFÁª¯¸Ï
' ---------------------------------------------------------------------------
Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)

    timDataRefresh.Enabled = False
    Set m_frmMsgDialog = Nothing
    Set m_frmCSVSelect = Nothing

End Sub
'-----------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FRecipeIDDisp
' ‹@  ”\FƒŒƒVƒsID•\¦
' ˆø  ”FVSFlexGrid : ‘ÎÛ¸ŞØ¯ÄŞ
' statusFÁª¯¸Ï
' ---------------------------------------------------------------------------
Private Sub RecipeIDDisp(ByRef gridRecipe As VSFlexGrid)

    Dim intIp1 As Integer
    Dim intCount    As Integer
    Dim intStart    As Integer
    Dim intMax      As Integer
    Dim intRcpNo    As Integer
    Dim lngBackClr  As Long
    Dim strLog      As String
    '
    Call Err.Clear
    On Error GoTo ErrExit
    '
    strLog$ = "RecipeIDDisp"

    If Me.CmbRecipeType.ListIndex% < 1 Then
        ' All•\¦‚Ì(Å‘ås”‚Ì”{”‚ğæ“¾)
        intStart% = 0
        intCount% = g_typSystemParam.typRecipe.intRecipeTypeCount%
    Else
        ' ŠJnˆÊ’u‚ğ’²®(ŠJnˆÊ’u‚Ìˆê‚Â‘O‚É¾¯Ä)
        intStart% = (m_lngCurRcpType& - 1) * DEFP_RECIPE_MAX%
        intCount% = 1
    End If
    intMax% = DEFP_RECIPE_MAX% * intCount%
    For intIp1% = 1 To intMax%
        intRcpNo% = intStart% + intIp1%
        ' Ú¼Ëß–¼‚ğ¸ŞØ¯ÄŞ‚É¾¯Ä
        gridRecipe.Cell(flexcpText&, intIp1%, 0) = intRcpNo%
        gridRecipe.Cell(flexcpText&, intIp1%, 1) = g_typRecipeData(intRcpNo%).strRecipeID$
        If DEFP_RECIPE_MAX% < intRcpNo% Then
            ' ƒŒƒVƒsí•Ê‚ª•Ï‚í‚éê‡‚ÍF‚ğ•Ï‚¦‚é
            If intIp1% Mod 2 = 0 Then
                ' ‹ô”s—p¶×°(µÙÀÅs—p”Z‚¢‚ß)
                lngBackClr& = RGB(128, 255, 255)
            Else
                ' Šï”s—p¶×°(µÙÀÅs—p”–‚ß)
                lngBackClr& = RGB(192, 255, 255)
            End If
        Else
            If intIp1% Mod 2 = 0 Then
                ' ‹ô”s—p¶×°(ÃŞÌ«ÙÄs—p”Z‚¢‚ß)
                lngBackClr& = gridRecipe.BackColorAlternate&
            Else
                ' Šï”s—p¶×°(ÃŞÌ«ÙÄs—p”–‚ß)
                lngBackClr& = gridRecipe.BackColor&
            End If
        End If
        gridRecipe.Cell(flexcpBackColor&, intIp1%, 1) = lngBackClr&
    Next intIp1%
    
ExitSub:
    On Error GoTo 0
Exit Sub
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
GoTo ExitSub
End Sub
'----------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FRecipeDisp
' ‹@  ”\FƒŒƒVƒs•\¦
' ˆø  ”FVSFlexGrid : ‘ÎÛ¸ŞØ¯ÄŞ
' @  @FInteger    : Ì§²Ù”Ô†
' statusFÁª¯¸Ï
' ---------------------------------------------------------------------------
Private Sub RecipeDisp(ByRef gridRecipe As VSFlexGrid, _
                       ByVal intFileNo As Integer)

    Dim intIp1      As Integer
    Dim intCount    As Integer
    Dim intMin      As Integer
    Dim intMax      As Integer
    Dim intPos      As Integer      ' m_typRecipeData —p”z—ñ”Ô?
    Dim lngAns      As Long
    Dim strLog      As String
    
    Call Err.Clear
    On Error GoTo ErrExit
    '
    strLog$ = "RecipeDisp"

    intCount% = 0
    gridRecipe.Rows = intCount% + 1
    lngAns& = RecipeTopIdGetByRcpType&(intFileNo%, intPos%)

    If lngAns& <> 0 Then
        ' •ÏŠ·¸”s
        Call zsubLog(strLog$, "Ans:[" & lngAns& & "]", True)
        GoTo ExitSub
    End If

    '
    ' Å‘å,Å¬’l‚ğæ“¾
    intMin% = RecipeFileControl.RecipeLimitGet%(False, e_RcpLimitType.elt_RcpTextLine)
    intMax% = RecipeFileControl.RecipeLimitGet%(True, e_RcpLimitType.elt_RcpTextLine)

    For intIp1% = intMin% To intMax%

        If m_typRecipeListText(intFileNo%, intIp1%).strNo$ = "" Then
            Exit For
        End If

        If m_typRecipeListText(intFileNo%, intIp1%).strAt$ <> "@" Then

            With m_typRecipeListText(intFileNo%, intIp1%)
                intCount% = intCount% + 1
                gridRecipe.Rows = intCount% + 1
                gridRecipe.Cell(flexcpAlignment, intCount%, 0) = flexAlignRightCenter
                gridRecipe.Cell(flexcpAlignment, intCount%, 1) = flexAlignLeftCenter

                If (.intSetUAddr% = 1) Or (.intSetUAddr% = 2) Then
                    gridRecipe.Cell(flexcpAlignment, intCount%, 2) = flexAlignLeftCenter
                Else
                    gridRecipe.Cell(flexcpAlignment, intCount%, 2) = flexAlignLeftCenter
                End If

                gridRecipe.Cell(flexcpAlignment, intCount%, 3) = flexAlignRightCenter
                gridRecipe.TextMatrix(intCount%, 0) = .strNo$
                gridRecipe.TextMatrix(intCount%, 1) = .strOtherTextE$
                gridRecipe.TextMatrix(intCount%, 2) = .strRange$
                gridRecipe.TextMatrix(intCount%, 3) = m_typRecipeData.strRecipeData$(intPos%, intIp1%)
                gridRecipe.TextMatrix(intCount%, 4) = CStr(intFileNo%)
                gridRecipe.TextMatrix(intCount%, 5) = CStr(intIp1%)

                gridRecipe.RowHeight&(intCount%) = gridRecipe.RowHeight&(intCount%) * 2
            End With

        End If

    Next intIp1%

    '
    If gridRecipe.Rows& > 1 Then
        gridRecipe.Row& = 1
        gridRecipe.TopRow& = gridRecipe.Row&
    End If
    
    Call frmRecipeEdit.RecipeDataRefresh

ExitSub:
    On Error GoTo 0
    Exit Sub
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
    GoTo ExitSub
End Sub
'----------------------------------------------------------------------------

'
' ---------------------------------------------------------------------------
' ŠÖ”–¼FtlbMenu_ButtonClick
' ‹@  ”\FÂ°ÙÊŞ°¸Ø¯¸²ÍŞİÄ
' ˆø  ”FButton : ‘ÎÛÎŞÀİ
' statusFÁª¯¸Ï
' ---------------------------------------------------------------------------
Private Sub tlbMenu_ButtonClick(ByVal Button As MSComctlLib.Button)

    Select Case Button.Index
        Case eEdit                                  ' Edit
            ' •ÒWˆ—
            Call subEditFunction
        Case eSave                                  ' Save
            ' ƒZ[ƒuˆ—‚ÌŠm”FÀŞ²±Û¸Ş‚ğ•\¦‚·‚é
            Call zsubDispDialog(enumDlgFuncNum.edfn_Save)

        Case eCancel                                ' Cancel
            ' ƒLƒƒƒ“ƒZƒ‹ˆ—
            Call subCancelFunction

        Case eSend                                  ' Send
            ' ‘—Mˆ—
            Call subSendFunction

        Case eCopy                                  ' Copy
            ' ƒŒƒVƒsƒRƒs[
            Call subRecipeTableCopy

        Case ePaste                                 ' Paste
            ' ƒŒƒVƒsƒy[ƒXƒg
            Call subRecipeTablePaste

        Case eDel                                   ' Delete
            ' íœˆ—‚ÌŠm”FÀŞ²±Û¸Ş‚ğ•\¦‚·‚é
            Call zsubDispDialog(enumDlgFuncNum.edfn_Delete)

        Case eCSV                                   ' CSV
            ' ƒŒƒVƒso—Í
            Call subRecipeTableCSV

        Case eLoad                                  ' Load
            ' ƒŒƒVƒs“Ç‚İ
            Call subRecipeTableLoad

        Case eHelp                                  ' Help
            ' ƒŒƒVƒsHelp
            Load frmRecipeHelp
            frmRecipeHelp.Show , Me

        Case eExit                                  ' Exit
        
        g_typWriteReq.intSetRecipeReq% = 0              ''' for test
            Unload Me
        
        Case eRemove
            Call subRecipeTableRemove
        
        Case eGraph                                 'Graph
            Call subRecipeTableGraph
        
    End Select

End Sub
'-----------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FsubSetPassword
' ‹@  ”\FƒpƒXƒ[ƒh“ü—Í
' ˆø  ”F–³‚µ
' statusFÁª¯¸Ï
' ---------------------------------------------------------------------------
Private Sub subSetPassword()
    Dim intResult       As Integer
    Dim intLevel        As Integer

    If m_intAuthState = AUTH_NONE Then
        Me.Enabled = False

        ' PassIn‚ÌV‚µ‚¢ƒnƒ“ƒhƒ‹‚ğæ“¾‚·‚éB
        m_hPassIn = GetNewPassInHandle()
        ' PassInƒtƒH[ƒ€‚Ö‚ÌQÆ‚ğæ“¾‚·‚éB
        Set m_frmPassIn = GetPassInFormInstance(m_hPassIn)
        ' ”FØƒŒƒxƒ‹‚Ìæ“¾
        intLevel% = GetFunctionPasswordLevel(DEFP_MY_PWFUNCNO%)
        ' ƒpƒXƒ[ƒh“ü—Íƒ`ƒFƒbƒN‚ğs‚¤
        intResult% = password.PasswordCheck(m_hPassIn%, intLevel%)
        If intResult% = 0 Then
            m_intAuthState = AUTH_NOW    ' ”FØ’†‚É
        Else
            Me.Enabled = True
            Call password.ReleasePassInHandle(m_hPassIn%)
            Set m_frmPassIn = Nothing
            m_intAuthState = AUTH_FINISHED    '”FØÏ‚İ‚É
        End If
    End If

End Sub
'-----------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FsubEditFunction
' ‹@  ”\F•ÒWˆ—
' ˆø  ”F–³‚µ
' statusFÁª¯¸Ï
' ---------------------------------------------------------------------------
Private Sub subEditFunction()
    Dim strMessage      As String
    Dim intLp           As Integer
    Dim intMax          As Integer
    
    If Not zfncRecipeEditEnable() Then
            strMessage$ = "Selected recipe is under processing"
        Call frmMsgBox.ShowMessageBox("Edit Failure", strMessage$, 5000)
        Exit Sub
    End If
        
    With gridRecipeOffLine(0)
        txtRecipeID.Text = .TextMatrix(.Row&, 1)    ' RecipeID
    End With
    
    With gridRecipeOffLine(1)
        .Col = GRID_SETVALCOL
    End With
    
    m_blnEditMode = True
    subChangeEditMode
    Call subEnableChange(1)
    
End Sub
'-----------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FsubSaveFunction
' ‹@  ”\FƒZ[ƒuˆ—
' ˆø  ”F–³‚µ
' statusF•¡”Ú¼Ëß(6inch,8inch)‘Î‰C³
' ---------------------------------------------------------------------------
Private Sub subSaveFunction()
    Dim lngAns          As Long
    Dim lngRcpNum       As Long
    Dim lngRowPos       As Long
    Dim strLog          As String
    Dim pErrInfo        As RecipeErrInfo
    
    Call Err.Clear
    On Error GoTo ErrExit
    '
    strLog$ = "subSaveFunction"

    ' ƒZ[ƒuƒ`ƒFƒbƒNˆ—
    lngRowPos& = Me.gridRecipeOffLine(0).Row&
    lngAns& = RecipeNumGetByRowPos&(lngRowPos&, lngRcpNum&)
    If lngAns& <> 0 Then
        Call zsubLog(strLog$, "Ans:[" & lngAns& & "]", True)
        Exit Sub
    End If
    If Not fncSaveCheckPpid(txtRecipeID.Text$, pErrInfo, lngRcpNum&) Then
        ' ƒGƒ‰[ƒƒbƒZ[ƒW•\¦
        Call frmMsgBox.ShowMessageBox("Save Failure", pErrInfo.strErrMessage$, 5000)
        Exit Sub
    End If
    ' ƒŒƒVƒsƒf[ƒ^ƒ`ƒFƒbƒN
    If Not fncRecipeDataCheck(m_lngCurRcpType&, m_typRecipeData, pErrInfo, GRID_VALINPUTLEN%) Then
'add. 2014/07/14 K.Kimura ’Ç‰Á --->
        ' •s“KêŠ‚ÖˆÚ“®
        m_blnCopy = True
        CmbRecipeTop.ListIndex = pErrInfo.intTopIndex
        ' Del. 2015/08/25 by Y.Tanabe ***> ‚±‚±‚ÅƒGƒ‰[‚É‚È‚é‚Ì‚Åíœ
        'gridRecipeOffLine(1).Row = pErrInfo.lngErrRowPos
        ' <***
        gridRecipeOffLine(1).TopRow = pErrInfo.lngErrRowPos
'<--- add. 2014/07/14 K.Kimura ’Ç‰Á
        Call frmMsgBox.ShowMessageBox("Save Failure", pErrInfo.strErrMessage$, 5000)
        Exit Sub
    End If
    
    ' ƒIƒyƒŒ[ƒ^‘€ìƒCƒxƒ“ƒg•ñ
    Call SetHostEvent_OperatorCmd(E_OperatorCmd.RecipeEdit)

    With gridRecipeOffLine(0)
        .TextMatrix(.Row&, 1) = txtRecipeID.Text    ' RecipeID
    End With
    m_typRecipeData.strRecipeID$ = txtRecipeID.Text
    lngAns& = RecipeDataSaveFunction&(lngRcpNum&, m_typRecipeData)
    m_blnCopy = False
    If lngAns& <> 0 Then
        Call zsubLog(strLog$, "RecipeDataSaveFunction-NG, Ans:[" & lngAns& & "]", True)
    End If
    Me.Enabled = True

    m_blnEditMode = False
    subChangeEditMode
    Call subEnableChange(0)
    
    Exit Sub
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
End Sub
'-----------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FsubCancelFunction
' ‹@  ”\FƒLƒƒƒ“ƒZƒ‹ˆ—
' ˆø  ”F–³‚µ
' statusFÁª¯¸Ï
' ---------------------------------------------------------------------------
Private Sub subCancelFunction()
    
    Dim lngAns          As Long
    Dim lngRcpNum       As Long
    Dim lngRowPos       As Long
    Dim lngTypePos      As Long
    Dim intRcpTop       As Integer  ' cmbRcpTop‚Ì²İÃŞ¯¸½”Ô†
    Dim strLog          As String
    '
    Call Err.Clear
    On Error GoTo ErrExit
    '
    strLog$ = "subCancelFunction"
    lngRowPos& = gridRecipeOffLine(0).Row&
    '
    lngAns& = RecipeNumGetByRowPos(lngRowPos&, lngRcpNum&)
    If lngAns& <> 0 Then
        Call zsubLog(strLog$, "Ans:[" & lngAns& & "]", True)
        Exit Sub
    End If
    m_typRecipeData = g_typRecipeData(lngRcpNum&)
    g_typRecipeGraph = m_typRecipeData

    ' ƒŒƒVƒs•\¦
    intRcpTop% = Me.CmbRecipeTop.ListIndex%
    If -1 < intRcpTop% Then
        intRcpTop% = intRcpTop% + 1
    Else
        intRcpTop% = 1
    End If
    lngAns& = RecipeTypeGetByRcpTopID&(intRcpTop%, lngTypePos&)
    If lngAns& <> 0 Then
        Call zsubLog(strLog$, "Ans:[" & lngAns& & "]", True)
        Exit Sub
    End If
    Call RecipeDisp(gridRecipeOffLine(1), lngTypePos&)
    Me.Enabled = True
    m_blnCopy = False
    m_blnEditMode = False
    subChangeEditMode
    Call subEnableChange(0)
    Exit Sub
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
End Sub
'-----------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FsubSendFunction
' ‹@  ”\F‘—Mˆ—
' ˆø  ”F–³‚µ
' statusFÁª¯¸Ï
' ---------------------------------------------------------------------------
Private Sub subSendFunction()
    
    Dim intPortNo       As Integer
    Dim intRet          As Integer
    Dim intLp           As Integer
    Dim intMax          As Integer
    Dim lngRowPos       As Long
    Dim lngRcpNum       As Long
    Dim lngAns          As Long
    Dim strMessage      As String
    Dim strLog          As String
    Dim strCaption      As String
    Dim blnAns          As Boolean
    '
    Call Err.Clear
    On Error GoTo ErrExit
    '
    strLog$ = "subSendFunction"

    ' ƒf[ƒ^‘‚«‚İ‹–‰Âæ“¾
    If (g_blnDataLink = False) Or (fncGetDataEntOK() = False) Or _
    Not ((g_typWriteReq.intSetRecipeReq% = 0) Or (g_typWriteReq.intSetRecipeReq% = 9999)) Then
            strMessage$ = "It isn't possible to write at present."
        Call frmMsgBox.ShowMessageBox("Send Failure", strMessage$, 5000)
        Call zsubLog(strLog$, strMessage$)
        Exit Sub
    End If
    
    lngRowPos& = gridRecipeOffLine(0).Row&
    lngAns& = RecipeNumGetByRowPos&(lngRowPos&, lngRcpNum&)
    If lngAns& <> 0 Then
        ' Ú¼Ëß”Ô†•ÏŠ·´×°
        Call zsubLog(strLog$, "RecipeNumGetByRowPos:Ans:[" & lngAns& & "], RowPos:[" & lngRcpNum& & "]", True)
    End If
    If Trim$(g_typRecipeData(lngRcpNum&).strRecipeID$) = "" Then
            strMessage$ = "A recipe isn't set."
        Call frmMsgBox.ShowMessageBox("Send Failure", strMessage$, 5000)
        Call zsubLog(strLog$, strMessage$)
        Exit Sub
    End If

    ' ’…H’†æ“¾
    intMax% = g_typSystemParam.typWaferMax.intPortCount%
    For intLp% = 1 To intMax%
        If fncGetProStart(intLp%) = True Then
                strMessage$ = "Under processing, it isn't possible to transmit."
            Call frmMsgBox.ShowMessageBox("Send Failure", strMessage$, 5000)
            Call zsubLog(strLog$, strMessage$)
            Exit Sub
        End If
    Next intLp%
    
    intPortNo% = 1
    ' PLCƒGƒŠƒA‚ÉƒŒƒVƒsƒf[ƒ^ƒZƒbƒg
    Call SetRecipeData(lngRcpNum&, intPortNo%)
    
    blnAns = fncSetRecipeID(CInt(lngRcpNum&))
    If Not blnAns Then
        Call zsubLog(strLog$, "RecipeID set error", True)
        Exit Sub
    End If
    strMessage$ = "Recipe ID:" & lngRcpNum & vbCrLf & _
                  "Recipe Name:" & Trim$(g_typRecipeData(lngRcpNum&).strRecipeID$) & vbCrLf & _
                  "has been sent to PLC"
    ' ƒƒbƒZ[ƒW•\¦
    Call frmMsgBox.ShowMessageBox("Send Complete", strMessage$, 5000)
    intRet% = fncWriteOpLog("Recipe send operation", _
                          "Recipe send operation", _
                          "A recipe send to PLC.(" & g_typRecipeData(lngRcpNum&).strRecipeID$ & ")", _
                          "A recipe send to PLC.(" & g_typRecipeData(lngRcpNum&).strRecipeID$ & ")", _
                          "0", GetCurrentLoginUserName$, intNowBilingalFlag%)
                          
                          
                          
        
    strCaption$ = "Recipe Send Complete"
        strMessage$ = "Recipe No." & CStr(lngRcpNum&) & " have been sent to PLC"
    Call frmMsgBox.ShowMessageBox(strCaption$, strMessage$, 5000)

    g_typWriteReq.intSetRecipeReq% = 1
    
    On Error GoTo 0
    Exit Sub
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
End Sub
'-----------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FsubRecipeTableCopy
' ‹@  ”\FRecipe‚ÌCopy
' ˆø  ”F–³‚µ
' statusF•¡”Ú¼Ëß(6inch,8inch)‘Î‰C³
' ---------------------------------------------------------------------------
Private Sub subRecipeTableCopy()
    
    Dim strMessage      As String
    Dim lngAns          As Long
    Dim lngRowPos       As Long     ' Ú¼Ëßs”Ô†(Œ^•ÏX)
    Dim lngRcpNum       As Long     ' Ú¼Ëß”Ô†
    Dim intLp           As Integer
    Dim intMax          As Integer
    Dim strLog          As String
    '
    Call Err.Clear
    On Error GoTo ErrExit
    '
    strLog$ = "subRecipeTableCopy"

    lngRowPos& = gridRecipeOffLine(0).Row&
    lngAns& = RecipeNumGetByRowPos&(lngRowPos&, lngRcpNum&)
    If lngAns& <> 0 Then
        ' Ú¼Ëß”Ô†•ÏŠ·¸”s
        Call zsubLog(strLog$, "Ans:[" & lngAns& & "]", True)
        Exit Sub
    End If
    If Trim$(g_typRecipeData(lngRcpNum&).strRecipeID$) = "" Then
            strMessage$ = "A recipe isn't set."
        Call frmMsgBox.ShowMessageBox("Copy Failure", strMessage$, 5000)
        Exit Sub
    End If
    
    ' s”Ô†‚Å‚Í‚È‚­Ú¼Ëß”Ô†‚ğ•Û‘¶‚µ‚Ä‚¨‚­
    m_lngCopyRecipe& = lngRcpNum&
    m_blnCopy = True

    With gridRecipeOffLine(0)
        txtRecipeID.Text = .TextMatrix(.Row&, 1)    ' RecipeID
    End With
    
    Call subEnableChange(2)
    
    Exit Sub
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
End Sub
'-----------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FsubRecipeTablePaste
' ‹@  ”\FRecipe‚ÌPaste
' ˆø  ”F–³‚µ
' statusF•¡”Ú¼Ëß(6inch,8inch)‘Î‰C³
' ---------------------------------------------------------------------------
Private Sub subRecipeTablePaste()
    Dim strMessage      As String
    Dim lngAns          As Long
    Dim lngRowPos       As Long     ' Ú¼Ëßs”Ô†(Œ^•ÏX)
    Dim lngTypeNum      As Long     ' Ú¼Ëßí•Ê”Ô†
    Dim lngCopySrcType  As Long
    Dim strLog          As String
    Dim intLp           As Integer
    Dim intMax          As Integer
    '
    Call Err.Clear
    On Error GoTo ErrExit
    '
    strLog$ = "subRecipeTablePaste"
    '
    If Not zfncRecipeEditEnable() Then
            strMessage$ = "Under processing, it isn't possible to paste."
        Call frmMsgBox.ShowMessageBox("Paste Failure", strMessage$, 5000)
        Exit Sub
    End If
    
    lngRowPos& = gridRecipeOffLine(0).Row&
    lngAns& = RecipeFileControl.RecipeTypeGetByRcpNum(m_lngCopyRecipe&, lngCopySrcType&)
    If lngAns& <> 0 Then
        Call zsubLog(strLog$, "Ans:[" & lngAns& & "]", True)
        Exit Sub
    End If
    If m_lngCopyRecipe& = lngRowPos& Or lngCopySrcType& <> m_lngCurRcpType& Then
            strMessage$ = "It isn't possible to paste on this position."
        Call frmMsgBox.ShowMessageBox("Paste Failure", strMessage$, 5000)
        Call zsubLog(strLog$, strMessage$)
        Exit Sub
    End If
    
    ' ƒŒƒVƒs•\¦
    m_typRecipeData = g_typRecipeData(m_lngCopyRecipe&)
    g_typRecipeGraph = m_typRecipeData
    
    ' ƒŒƒVƒs•\¦
    lngAns& = RecipeFileControl.RecipeTypeGetByRcpNum(m_lngCopyRecipe&, lngTypeNum&)
    If lngAns& <> 0 Then
        ' Ú¼ËßÀ²Ìß”Ô†æ“¾¸”s
        Call zsubLog(strLog$, "Ans:[" & lngAns& & "]", True)
        Exit Sub
    End If
    Call RecipeDisp(gridRecipeOffLine(1), lngTypeNum&)

    ' •ÒWˆ—(Copy‚ğs‚¤‚ÆRecipeID/•i–¼‚ªd•¡‚·‚é‚Ì‚Å•ÒWˆ—‚ÉˆÚs‚·‚é)
    txtRecipeID.Text = m_typRecipeData.strRecipeID$ ' RecipeID
    m_blnEditMode = True
    subChangeEditMode
    Call subEnableChange(1)
    Exit Sub
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
End Sub
'-----------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FsubRecipeTableDelete
' ‹@  ”\FRecipe‚Ìíœ
' ˆø  ”F–³‚µ
' statusFÁª¯¸Ï
' ---------------------------------------------------------------------------
Private Sub subRecipeTableDelete()
    Dim strMessage      As String
    Dim lngAns          As Long
    Dim lngRowPos       As Long     ' Ú¼Ëßs”Ô†(Œ^•ÏX)
    Dim lngRcpNum       As Long     ' Ú¼Ëß”Ô†
    Dim lngTypeNum      As Long     ' Ú¼Ëßí•Ê”Ô†
    Dim intLp           As Integer
    Dim intMax          As Integer
    Dim strVid          As String
    Dim strLog          As String
    Dim strLogDesc      As String
    Dim pList           As New StringListClass
    '
    Call Err.Clear
    On Error GoTo ErrExit
    '
    strLog$ = "subRecipeTableDelete"
    
    If Not zfncRecipeEditEnable() Then
            strMessage$ = "Selected recipe is under processing."
        Call frmMsgBox.ShowMessageBox("Delete Failure", strMessage$, 5000)
        Exit Sub
    End If
   
    ' s”Ô†‚ğÚ¼Ëß”Ô†‚Ö•ÏŠ·
    lngRowPos& = Me.gridRecipeOffLine(0).Row&
    lngAns& = RecipeNumGetByRowPos&(lngRowPos&, lngRcpNum&)
    If lngAns& <> 0 Then
        strLogDesc$ = "Ans:[" & lngAns& & "]"
        Exit Sub
    End If
    lngAns& = RecipeFileControl.RecipeTypeGetByRcpNum&(lngRcpNum&, lngTypeNum)
    If lngAns& <> 0 Then
        strLogDesc$ = "Ans:[" & lngAns& & "]"
        Exit Sub
    End If
    
    ' ƒIƒyƒŒ[ƒ^‘€ìƒCƒxƒ“ƒg•ñ
    Call SetHostEvent_OperatorCmd(E_OperatorCmd.RecipeEdit)
    
    ' ƒŒƒVƒsƒf[ƒ^íœ
    Call RecipeDataFileDelete(lngRcpNum&)
        
    m_typRecipeData = g_typRecipeData(lngRcpNum&)   ' RecipeDataFileDelete“à‚Å‰Šú‰»Ï
    g_typRecipeGraph = m_typRecipeData
    
    gridRecipeOffLine(0).TextMatrix(lngRowPos&, 1) = ""
    ' ƒŒƒVƒs•\¦
    Call RecipeDisp(gridRecipeOffLine(1), CmbRecipeTop.ListIndex + 1)
    
    Exit Sub
    '
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
End Sub
'-----------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FsubRecipeTableCSV
' ‹@  ”\FRecipe‚ÌCSVo—Í
' ˆø  ”F–³‚µ
' statusFÁª¯¸Ï
' ---------------------------------------------------------------------------
Private Sub subRecipeTableCSV()
    Dim strMessage      As String

    ' RecipeID—LŒø
    If gridRecipeOffLine(0).TextMatrix(gridRecipeOffLine(0).Row&, 1) = "" Then
            strMessage$ = "There is not data."
        Call frmMsgBox.ShowMessageBox("CSV Output Failure", strMessage$, 5000)
        Exit Sub
    End If

    m_frmCSVSelect.Title$ = "CSV Output"
    m_intCSV_Flag% = 1
    Load m_frmCSVSelect
    Call TopSetWindow(m_frmCSVSelect)
    '
    Me.Enabled = False
    m_frmCSVSelect.Show , Me

End Sub
'-----------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FsubRecipeTableLoad
' ‹@  ”\FRecipe‚ÌLoad
' ˆø  ”F–³‚µ
' statusFÁª¯¸Ï
' ---------------------------------------------------------------------------
Private Sub subRecipeTableLoad()
    Dim strMessage      As String
    Dim intLp           As Integer
    Dim intMax          As Integer

    intMax% = g_typSystemParam.typWaferMax.intPortCount%

    For intLp% = 1 To intMax%

        ' ?H?æ“¾
        If fncGetProStart(intLp%) = True Then
            strMessage$ = "Under processing, it isn't possible to load."
            Call frmMsgBox.ShowMessageBox("CSV Input Failure", strMessage$, 5000)
            Exit Sub
        End If

    Next intLp%

    m_frmCSVSelect.Title$ = "CSV Input"
    m_intCSV_Flag% = 2
    Load m_frmCSVSelect
    Call TopSetWindow(m_frmCSVSelect)
    '
    Me.Enabled = False
    m_frmCSVSelect.Show , Me

End Sub
'-----------------------------------------------------------------------

Private Sub subRecipeTableRemove()
    '
    Call Shell("Rundll32.exe shell32.dll,Control_RunDLL hotplug.dll")
    '
    Call TopSetWindow(Me, HWND_BOTTOM&)
    blnFormActivateFlag = False
    '
End Sub

'Ú¼Ëß‚ğ¸Ş×Ì•\¦‚·‚é³¨İÄŞ³‚ğ’Ç‰Á
Private Sub subRecipeTableGraph()
            
    g_typRecipeGraph = m_typRecipeData
        
    Load frmRecipeGraph
    frmRecipeGraph.Show , Me

End Sub

' ---------------------------------------------------------------------------
' ŠÖ”–¼Fm_frmCSVSelect_cmdExec
' ‹@  ”\FCSV“ü—Í/o—Í
' ˆø  ”F–³‚µ
' –ß‚è’lFBoolean : ¬Œ÷:True, ¸”s:False
' statusFÁª¯¸Ï
' ---------------------------------------------------------------------------
Private Sub m_frmCSVSelect_cmdExec(ByVal intExec As Integer, ByVal strFile As String)
    Dim strRecipeNo     As String
    Dim intRet          As Integer
    Dim strMessage      As String
    Dim lngRcpNum       As Long
    Dim lngRowPos       As Long
    Dim lngAns          As Long
    Dim strLog          As String
    Dim pErrInfo        As RecipeErrInfo
    '
    strLog$ = "m_frmCSVSelect_cmdExec"
    Call Err.Clear
    '
    On Error GoTo m_frmCSVSelect_cmdExec_Err
    '
    If intExec% = 1 Then
    ' CSV“ü—Í/o—Í Às
        '
        lngRowPos& = gridRecipeOffLine(0).Row&
        lngAns& = RecipeNumGetByRowPos&(lngRowPos&, lngRcpNum&)
        If lngAns& <> 0 Then
            ' Ú¼Ëß”Ô†‚Ö‚Ì•ÏŠ·´×°
            Call zsubLog(strLog$, "RecipeNumGetByRowPos:Ans[" & lngAns& & "], RcpNo:[" & lngRowPos& & "]", True)
        End If
        
        If m_intCSV_Flag% = 1 Then
            ' CSVo—Í
            If Len(Trim$(Dir$(strFile$))) > 0 Then
                Kill strFile$
            End If
            ' ƒŒƒVƒsƒf[ƒ^‘
            If RecipeDataCSVWrite(lngRcpNum&, strFile$) = False Then
                    strMessage$ = "The file writing malfunction"
                Call frmMsgBox.ShowMessageBox("File Failure", strMessage$, 5000)
                Me.Enabled = True
                Exit Sub
            End If
            strRecipeNo$ = Right$(String$(3, "0") & CStr(lngRcpNum&), 3)
            intRet% = fncWriteOpLog("Recipe Output", _
                                  "ƒŒƒVƒso—Í", _
                                  "A recipe was Output.(" & strFile$ & "/" & strRecipeNo$ & "/" & m_typRecipeData.strRecipeID$ & ")", _
                                  "A recipe was Output.(" & strFile$ & "/" & strRecipeNo$ & "/" & m_typRecipeData.strRecipeID$ & ")", _
                                  "0", GetCurrentLoginUserName$, intNowBilingalFlag%)
                                  
        Else
            ' CSV“ü—Í
            ' ƒŒƒVƒsƒf[ƒ^“Ç
            If RecipeDataCSVRead(strFile$) = False Then
                    strMessage$ = "The file reading malfunction"
                Call frmMsgBox.ShowMessageBox("File Failure", strMessage$, 5000)
                Me.Enabled = True
                Exit Sub
            End If

            Me.Enabled = True
            m_blnEditMode = True
            subChangeEditMode
            Call subEnableChange(1)
            
            ' ƒŒƒVƒs•\¦
            Call RecipeDisp(gridRecipeOffLine(1), CmbRecipeTop.ListIndex + 1)
            ' •ÒWˆ—(RecipeID/•i–¼‚ªd•¡‚·‚é‰Â”\«‚ª‚ ‚éˆ×A•ÒWˆ—‚ÉˆÚs‚·‚é)
            txtRecipeID.Text = m_typRecipeData.strRecipeID$ ' RecipeID

            ' ƒZ[ƒuƒ`ƒFƒbƒNˆ—
            If Not fncSaveCheckPpid(txtRecipeID.Text$, pErrInfo, lngRcpNum&) Then
                txtRecipeID.SetFocus
                ' ƒGƒ‰[ƒƒbƒZ[ƒW•\¦
                Call frmMsgBox.ShowMessageBox("Save Failure", pErrInfo.strErrMessage$, 5000)
                Exit Sub
            End If
            ' ƒŒƒVƒsƒf[ƒ^ƒ`ƒFƒbƒN
            If Not fncRecipeDataCheck(m_lngCurRcpType&, m_typRecipeData, pErrInfo) Then
'add. 2014/07/14 K.Kimura ’Ç‰Á --->
                ' •s“KêŠ‚ÖˆÚ“®
                CmbRecipeTop.ListIndex = pErrInfo.intTopIndex
                gridRecipeOffLine(1).Row = pErrInfo.lngErrRowPos
                gridRecipeOffLine(1).TopRow = pErrInfo.lngErrRowPos
                ' ƒGƒ‰[ƒƒbƒZ[ƒW•\¦
                Call frmMsgBox.ShowMessageBox("Save Failure", pErrInfo.strErrMessage$, 5000)
'<--- add. 2014/07/14 K.Kimura ’Ç‰Á
                Exit Sub
            End If

            ' OK‚Å‚ ‚ê‚ÎAƒZ[ƒuˆ—
            With gridRecipeOffLine(0)
                ' RecipeID
                .TextMatrix(lngRowPos&, 1) = m_typRecipeData.strRecipeID$
            End With
            g_typRecipeData(lngRcpNum&) = m_typRecipeData
            strRecipeNo$ = Right$(String$(3, "0") & CStr(lngRcpNum&), 3)
            intRet% = fncWriteOpLog("Recipe Input", _
                                  "ƒŒƒVƒs“ü—Í", _
                                  "A recipe was Input.(" & strFile$ & "/" & strRecipeNo$ & "/" & m_typRecipeData.strRecipeID$ & ")", _
                                  "A recipe was Input.(" & strFile$ & "/" & strRecipeNo$ & "/" & m_typRecipeData.strRecipeID$ & ")", _
                                  "0", GetCurrentLoginUserName$, intNowBilingalFlag%)
                                  
                                  
            ' ƒŒƒVƒsƒf[ƒ^‘
            Call RecipeDataFileWrite(lngRcpNum&, m_lngCurRcpType&)
            
            m_blnEditMode = False
            subChangeEditMode
            Call subEnableChange(0)
        End If
    End If
    '
m_frmCSVSelect_cmdExec_Exit:
    '
    Me.Enabled = True
    '
Exit Sub
'
m_frmCSVSelect_cmdExec_Err:
    '
    On Error Resume Next
    '
    Resume m_frmCSVSelect_cmdExec_Exit
    '
End Sub
'------------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FRecipeDataCSVRead
' ‹@  ”\FƒŒƒVƒsƒf[ƒ^“Ç
' ˆø  ”FString  : Ì§²Ù–¼
' –ß‚è’lFBoolean : Œ‹‰Ê : ¬Œ÷:True, ¸”s:False
' statusF•¡”Ú¼Ëß(6inch,8inch)‘Î‰C³
' ---------------------------------------------------------------------------
Private Function RecipeDataCSVRead(ByVal strFileName As String) As Boolean
    
    Dim blnRet              As Boolean
    Dim blnAns              As Boolean
    Dim blnFileOpen         As Boolean
    Dim intIp2              As Integer
    Dim intIp3              As Integer
    Dim intFreeFile         As Integer              ' ƒtƒ@ƒCƒ‹”Ô†Ši”[—p
    Dim intPeriodLoc        As Integer              ' ¬”“_İ’èêŠ‹L‰¯—p
    Dim intMax              As Integer
    Dim intMin              As Integer
    Dim intRcpListColNum    As Integer
    Dim intDataPos          As Integer
    Dim lngValue            As Long
    Dim lngAns              As Long
    Dim lngBoundNum         As Long
    Dim strTemp             As String
    Dim strValue            As String               ' •\¦’lƒ[ƒN
    Dim strWriteData()      As String               ' ‘Data‹L‰¯—p
    Dim strLog              As String
    Dim strLogDesc          As String
    Dim typRecipeData       As RecipeDataType
    Dim pOpal               As New OpalClass
    '
    Call Err.Clear
    '
    strLog$ = "RecipeDataCSVRead"
    blnRet = False

    blnFileOpen = False
    On Error GoTo RecipeDataCSVRead_Err

    RecipeDataCSVRead = True
        Call RecipeDataInit(typRecipeData)
        
        intMin% = RecipeFileControl.RecipeLimitGet(False, e_RcpLimitType.elt_RcpTextLine)
        intMax% = RecipeFileControl.RecipeLimitGet(True, e_RcpLimitType.elt_RcpTextLine)
        intRcpListColNum% = RecipeFileControl.RecipeLimitGet(True, e_RcpLimitType.elt_RcpListTextEnumEnd)
        
        ' ƒeƒLƒXƒgƒtƒ@ƒCƒ‹ƒI[ƒvƒ“
        If Len(Trim$(Dir$(strFileName$, 0))) > 0 Then
            intFreeFile% = FreeFile()
            Open strFileName$ For Input As #intFreeFile

            ' ƒ^ƒCƒgƒ‹“ü—Í
            If EOF(intFreeFile%) <> True Then
                Line Input #intFreeFile, strTemp$
                If strTemp$ = "RecipeData" Then
                    ' RecipeID“Ç
                    Line Input #intFreeFile, strTemp$
                    strWriteData$ = Split(strTemp$, ",")
                    typRecipeData.strRecipeID$ = strWriteData$(1)

                    ' RecipeData“Ç
                    Do While (EOF(intFreeFile%) <> True)
                        Line Input #intFreeFile, strTemp$
                        strWriteData$ = Split(strTemp$, ",")
                        
                        If pOpal.CheckArray(strWriteData$) Then
                            lngBoundNum& = UBound(strWriteData$)
                        Else
                            ' ±Ú²NG
                            strLogDesc$ = "pOpal.CheckArray: LineData:[" & strTemp$ & "]"
                        End If
                        If lngBoundNum& = intRcpListColNum% Then
                            If DegitCheck(strWriteData$(0)) = 1 Then
                                intIp2% = pOpal.CIntDef(strWriteData$(0))
                                If intIp2% < 1 Or m_typRecipeListIndex.intFileMaxCount% < intIp2% Then
                                    ' intIp2:”ÍˆÍ´×°
                                    strLogDesc$ = "pOpal.CIntDef Ip2:[" & intIp2% & "]"
                                    GoTo ExitFunc
                                End If
                                
                                If m_typRecipeListIndex.intTypeNo%(intIp2%) <> m_lngCurRcpType& Then
                                    ' í•Ê•sˆê’v
                                    strLogDesc$ = "RcpType no match: LoadRcpType:[" & m_typRecipeListIndex.intTypeNo%(intIp2%) & "], GridPosType:[" & m_lngCurRcpType& & "] "
                                    GoTo ExitFunc
                                End If
                                
                                ' ¸ŞÛ°ÊŞÙ‚Ìí•Ê”Ô†²İÃŞ¯¸½‚ğÛ°¶Ù—p‚É•ÏŠ·
                                lngAns& = RecipeTopIdGetByRcpType&(intIp2%, intDataPos%)
                                If lngAns& <> 0 Then
                                    ' Ú¼Ëßí•Ê”Ô†•ÏŠ·´×°
                                    strLogDesc$ = "RecipeTopIdGetByRcpType: Ans:[" & lngAns& & "], RcpType:[" & intIp2% & "]"
                                    GoTo ExitFunc
                                End If
                                
                                    blnAns = False
                                    For intIp3% = intMin% To intMax%
                                        With m_typRecipeListText(intIp2%, intIp3%)
                                            ' –¢g—pƒ‰ƒCƒ“/'@'”»’è
                                            If Len(Trim$(.strNo$)) > 0 And .strAt$ <> "@" Then
                                                If strWriteData$(1) = .strNo$ Then
                                                    ' ‘ƒf[ƒ^ƒZƒbƒg
                                                    strValue$ = Trim$(strWriteData$(5))
                                                    If (.intSetUAddr% = 1) Or (.intSetUAddr% = 2) Then
                                                        intPeriodLoc% = InStr(strValue$, ".")                               ' ¬”“_ˆÊ’uæ“¾
                                                        If intPeriodLoc% <> 0 Then
                                                            strValue$ = Left$(strValue$, intPeriodLoc% - 1) & Mid$(strValue$, intPeriodLoc% + 1)
                                                        End If
                                                        If strValue$ = "" Then
                                                            strValue$ = "0"
                                                        End If
                                                        
                                                        'ƒ}ƒCƒiƒX‚àƒ`ƒFƒbƒN‚·‚é
                                                        If DegitCheck2(strValue$) = 1 Then
                                                            lngValue& = CLng(strValue$)
                                                        Else
                                                            lngValue& = 0
                                                        End If
                                                        If .intDigit% = 0 Then
                                                            strValue$ = CStr(lngValue&)
                                                        Else
                                                            If lngValue& >= 0 Then
                                                                strValue$ = Trim$(CStr(lngValue& \ (10 ^ .intDigit%))) & "." _
                                                                    & Right$(String$(.intDigit%, "0") & Trim$(CStr(lngValue& Mod (10 ^ .intDigit%))), .intDigit%)
                                                            Else
                                                                lngValue& = Abs(lngValue&)
                                                                strValue$ = "-" & Trim$(CStr(lngValue& \ (10 ^ .intDigit%))) & "." _
                                                                    & Right$(String$(.intDigit%, "0") & Trim$(CStr(lngValue& Mod (10 ^ .intDigit%))), .intDigit%)
                                                            End If
                                                        End If
                                                    Else
                                                        strValue$ = Trim$(strValue$)
                                                        If Len(strValue$) > (.intSetUAddr% * 4) Then
                                                            strValue$ = Left$(strValue$, .intSetUAddr% * 4)
                                                        End If
                                                    End If
                                                    typRecipeData.strRecipeData$(intDataPos%, intIp3%) = strValue$
                                                    blnAns = True
                                                End If
                                            End If
                                        End With
                                        If blnAns = True Then Exit For
                                    Next intIp3%
                            End If
                        ElseIf lngBoundNum& = 2 Then
                            ' ÅIXV“ú“Ç
                            typRecipeData.strRecipeEntDate$ = strWriteData$(1)
                        End If
                    Loop
                Else
                    RecipeDataCSVRead = False
                End If
            Else
                RecipeDataCSVRead = False
            End If
            Close #intFreeFile
        Else
            RecipeDataCSVRead = False
        End If

        m_typRecipeData = typRecipeData
        g_typRecipeGraph = m_typRecipeData
        
        blnRet = True
        
ExitFunc:
    On Error GoTo 0
    If Not blnRet Then
        Call zsubLog(strLog$, strLogDesc$, True)
    End If
    RecipeDataCSVRead = blnRet
Exit Function
RecipeDataCSVRead_Err:
    If blnFileOpen = True Then
        Close #intFreeFile
    End If
    RecipeDataCSVRead = False
GoTo ExitFunc
End Function
'----------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FRecipeDataCSVWrite
' ‹@  ”\FƒŒƒVƒsƒf[ƒ^‘
' ˆø  ”FInteger : Ú¼Ëß”Ô†
' @  @FString  : Ì§²Ù–¼
' –ß‚è’lFBoolean : Œ‹‰Ê , ¬Œ÷:True,¸”s:False
' statusFÁª¯¸Ï
' ---------------------------------------------------------------------------
Public Function RecipeDataCSVWrite(ByVal intRecipeNo As Integer, _
                                   ByVal strFileName As String) As Boolean

    Dim blnFileOpen         As Boolean
    Dim blnRet              As Boolean
    Dim intIp1              As Integer
    Dim intIp2              As Integer
    Dim intIp3              As Integer
    Dim intDataPos          As Integer
    Dim intFreeFile         As Integer              ' ƒtƒ@ƒC?”Ô?Ši”[—p
    Dim intMax              As Integer
    Dim intMin              As Integer
    Dim lngAns              As Long
    Dim lngMax              As Long
    Dim strTemp             As String
    Dim strLog              As String
    Dim strLogDesc          As String
    Dim typRecipeData       As RecipeDataType

    blnFileOpen = False
    On Error GoTo RecipeDataCSVWrite_Err

    blnRet = False
    strLog$ = "RecipeDataCSVWrite"
    '
    lngMax& = fncGetMaxRecipeCount&

    If (intRecipeNo% < 1) Or (lngMax& < intRecipeNo%) Then
        strLogDesc$ = "Out of range, RcpNo:[" & intRecipeNo% & "]"
        RecipeDataCSVWrite = blnRet
        GoTo ExitFunc
    End If
    
    intMin% = RecipeFileControl.RecipeLimitGet(False, e_RcpLimitType.elt_RcpTextLine)
    intMax% = RecipeFileControl.RecipeLimitGet(True, e_RcpLimitType.elt_RcpTextLine)
    
    intIp1% = intRecipeNo%
    typRecipeData = g_typRecipeData(intIp1%)

    ' ƒeƒLƒXƒgƒtƒ@ƒC?ƒI[ƒv?
    intFreeFile% = FreeFile()
    Open strFileName$ For Output As #intFreeFile
    blnFileOpen = True

    ' ƒ^ƒCƒg?o—Í
    If LOF(intFreeFile%) = 0 Then
        Print #intFreeFile, "RecipeData"
    End If

    ' RecipeID•Û‘¶
        Print #intFreeFile, "RecipeID" & "," & typRecipeData.strRecipeID$
    ' RecipeData•Û‘¶
    For intIp2% = 1 To m_typRecipeListIndex.intFileMaxCount%

        ' Ú¼ËßÀ²Ìß”Ô?‚Ìˆê’v‚·‚éÃŞ°À‚ª‘ÎÛ
        If m_lngCurRcpType& = m_typRecipeListIndex.intTypeNo%(intIp2%) Then
            ' ¸ŞÛ°ÊŞ?????†²İÃŞ¯¸½‚ğÛ°¶Ù—p‚É•ÏŠ·
            lngAns& = RecipeTopIdGetByRcpType&(intIp2%, intDataPos%)

            If lngAns& <> 0 Then
                strLogDesc$ = "RecipeTopIdGetByRcpType: Ans:[" & lngAns& & "]"
                GoTo ExitFunc
            End If

            For intIp3% = intMin% To intMax%

                With m_typRecipeListText(intIp2%, intIp3%)

                    If Len(Trim$(.strNo$)) > 0 And .strAt$ <> "@" Then
                        Print #intFreeFile, Format$(intIp2%, "00") & "," & .strNo$ & "," & .strNameTextE$ & "," & .strOtherTextE$ & "," & .strUnit$ & "," & typRecipeData.strRecipeData$(intDataPos%, intIp3%)
                    End If

                End With

            Next intIp3%
            
        End If
            
    Next intIp2%
        
    ' ÅIXV“ú•Û‘¶
    strTemp$ = typRecipeData.strRecipeEntDate$

        Print #intFreeFile, "UpdateDay" & "," & strTemp$
    Close #intFreeFile
    
    blnRet = True
    '
ExitFunc:
    On Error GoTo 0

    If Not blnRet Then
        Call zsubLog(strLog$, "RcpNum:[" & intRecipeNo% & "], FileName[" & strFileName$ & "]", True)
    End If

    RecipeDataCSVWrite = blnRet
    Exit Function

RecipeDataCSVWrite_Err:

    If blnFileOpen = True Then
        Close #intFreeFile
    End If

    RecipeDataCSVWrite = False
    GoTo ExitFunc
End Function
'----------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FsubEnableChange
' ‹@  ”\FEnableChange(ˆ—“à—e‚É‚æ‚èƒRƒ“ƒgƒ[ƒ‹•\¦ó‘Ô‚ğ•ÏX‚·‚é)
' ˆø  ”FInteger : Ó°ÄŞ”Ô†
' statusFÁª¯¸Ï
' ---------------------------------------------------------------------------
Private Sub subEnableChange(intMode As Integer)
    Dim blnResult               As Boolean

    Select Case intMode%
    Case 0
        ' ’Êíó‘Ô
        gridRecipeOffLine(0).Enabled = True         ' RecipeID Gridg—p‰Â
        gridRecipeOffLine(1).Enabled = True         ' RecipeData Gridg—p‰Â
        If 1 < g_typSystemParam.typRecipe.intRecipeTypeCount% Then
            CmbRecipeType.Enabled = True            ' RecipeType‘I‘ğºİÎŞg—p‰Â
        End If
        lblRecipeID.Visible = False                 ' RecipeID“ü—Í•s‰Â
        txtRecipeID.Visible = False                 ' RecipeID“ü—Í•s‰Â
        txtRecipeID.Enabled = False                 ' RecipeID“ü—Í•s‰Â
        
        ' Œ»İAccount‚ÉŒ ŒÀ‚ª—L‚é‚©‚ğ”FØ‚·‚é
        blnResult = CheckExecuteEnabled(DEFP_MY_PWFUNCNO%)
        
        If blnResult Then
            Call subButtonEnable(tlbMenu, eExit, eEdit, eSend, eCopy, eDel, eCSV, eLoad, eHelp, eRemove, eGraph)
        Else
            Call subButtonEnable(tlbMenu, eExit, eCSV, eHelp, eRemove, eGraph)
        End If
        
        If gridRecipeOffLine(0).Visible And gridRecipeOffLine(0).Enabled Then gridRecipeOffLine(0).SetFocus
        
    Case 1
        ' •ÒWó‘Ô
        gridRecipeOffLine(0).Enabled = False        ' RecipeID Gridg—p•s‰Â
        gridRecipeOffLine(1).Enabled = True         ' RecipeData Gridg—p‰Â
        lblRecipeID.Visible = True                  ' RecipeID“ü—Í‰Â
        txtRecipeID.Visible = True                  ' RecipeID“ü—Í‰Â
        txtRecipeID.Enabled = True                  ' RecipeID“ü—Í‰Â
        If 1 < g_typSystemParam.typRecipe.intRecipeTypeCount% Then
            CmbRecipeType.Enabled = False           ' RecipeType‘I‘ğºİÎŞg—p•s‰Â
        End If
        Call subButtonEnable(tlbMenu, eSave, eCancel, eHelp)
        If txtRecipeID.Visible And txtRecipeID.Enabled Then txtRecipeID.SetFocus

    Case 2
        ' Copyó‘Ô
        gridRecipeOffLine(0).Enabled = True         ' RecipeID Gridg—p‰Â
        gridRecipeOffLine(1).Enabled = False        ' RecipeData Gridg—p•s‰Â
        lblRecipeID.Visible = True                  ' RecipeID“ü—Í‰Â
        txtRecipeID.Visible = True                  ' RecipeID“ü—Í‰Â
        txtRecipeID.Enabled = False                 ' RecipeID“ü—Í•s‰Â
        If 1 < g_typSystemParam.typRecipe.intRecipeTypeCount% Then
            CmbRecipeType.Enabled = False           ' RecipeType‘I‘ğºİÎŞg—p•s‰Â
        End If
        Call subButtonEnable(tlbMenu, eCancel, ePaste, eHelp)
        If txtRecipeID.Visible And txtRecipeID.Enabled Then txtRecipeID.SetFocus

    End Select
    ' ƒXƒNƒ[ƒ‹ƒo[‚àƒOƒŠƒbƒh‚É˜A“®‚³‚¹‚é
    If gridRecipeOffLine(0).Enabled = True Then
        Call P_ScrollbarModule.subChangeEnabled( _
                                gridRecipeOffLine(0).Rows, ListScroll(0).LargeChange, _
                                cmdScroll0(0), cmdScroll1(0), _
                                cmdPage0(0), cmdPage1(0), _
                                cmdTip0(0), cmdTip1(0) _
                                           )
    Else
        Call subScrollDisEnable(0)
    End If
    If gridRecipeOffLine(1).Enabled = True Then
        Call P_ScrollbarModule.subChangeEnabled( _
                                gridRecipeOffLine(1).Rows, ListScroll(1).LargeChange, _
                                cmdScroll0(1), cmdScroll1(1), _
                                cmdPage0(1), cmdPage1(1), _
                                cmdTip0(1), cmdTip1(1) _
                                           )
    Else
        Call subScrollDisEnable(1)
    End If    ' ƒtƒH[ƒ€‚ªƒ[ƒh‚³‚ê‚Ä‚¢‚é‚©’²‚×‚é
    If IsLoadForm(dlgKeyBoard) = True Then Unload dlgKeyBoard
End Sub
' ------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FsubChangeEditMode
' ‹@  ”\FEditModeØŠ·ˆ—
' ˆø  ”F–³‚µ
' statusFÁª¯¸Ï
' ---------------------------------------------------------------------------
Private Sub subChangeEditMode()
    If m_blnEditMode Then
        ' Edit mode
        gridRecipeOffLine(1).Editable = True
    Else
        ' Non edit mode
        gridRecipeOffLine(1).Editable = False
    End If
End Sub
' ------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FsubIniGridStyle
' ‹@  ”\FƒOƒŠƒbƒhƒXƒ^ƒCƒ‹İ’è
' ˆø  ”FInteger    : ²İÃŞ¯¸½”Ô†
' @  @FVSFlexGrid : ‘ÎÛ¸ŞØ¯ÄŞ
' statusFÁª¯¸Ï
' ---------------------------------------------------------------------------
Private Sub subIniGridStyle( _
    ByVal intTab As Integer, _
    ByVal gridRecipe As VSFlexGrid)

    Dim intLp1          As Integer
    Dim intCount        As Integer
    Dim intMin          As Integer
    Dim intMax          As Integer
    Dim strLog          As String
    '
    Call Err.Clear
    On Error GoTo ErrExit
    '
    strLog$ = "subIniGridStyle"
    
    With gridRecipe

        .Editable = flexEDNone
        .ScrollBars = flexScrollBarNone 'ƒXƒNƒ[ƒ‹ƒo[‚È‚µ
        .AllowUserResizing = flexResizeColumns
        .ExtendLastCol = False
        .AllowSelection = False
        .SelectionMode = flexSelectionByRow
        .BackColorSel = DEFP_COLOR_LITEPINK&
        .ForeColorSel = DEFP_COLOR_BLACK&
        .FontSize = DEFP_GRID_FONT_SIZE%
        .FontBold = False
        .HighLight = flexHighlightAlways
        .FixedCols = 1
        .FixedRows = 1
        .AutoResize = False
        '
        Select Case intTab
        Case 0
                .FormatString$ = GRID_TITLE0_E$                   ' ‰pŒêƒ^ƒCƒgƒ‹
            .ColWidth&(0) = picSetvalue.TextWidth!(String$(3 + 1, "#"))
            .ColWidth&(1) = picSetvalue.TextWidth!(String$(16 + 1, "#"))

            If Me.CmbRecipeType.ListIndex% < 1 Then
                ' All•\¦(‰‰ñ‹N“®‚ğŠÜ‚Ş)
                intMin% = 1
                intCount% = g_typSystemParam.typRecipe.intRecipeTypeCount%
            Else
                ' Ú¼Ëßí•Ê‘I‘ğ•\¦
                intMin% = (m_lngCurRcpType& - 1) * DEFP_RECIPE_MAX% + 1
                intCount% = 1
            End If
            intMax% = DEFP_RECIPE_MAX% * intCount%
            .Rows& = intMax% + 1
            For intLp1% = intMin% To intMax%
                .Cell(flexcpAlignment, intLp1%, 0) = flexAlignRightCenter
                .Cell(flexcpAlignment, intLp1%, 1) = flexAlignLeftCenter
                .TextMatrix(intLp1%, 0) = Right$(String$(3, "0") & CStr(intLp1%), 3)
                .RowHeight&(intLp1%) = .RowHeight&(intLp1%) * 2
            Next intLp1%
        Case 1
                .FormatString$ = GRID_TITLE1_E$                   ' ‰pŒêƒ^ƒCƒgƒ‹
            .ColWidth&(0) = picSetvalue.TextWidth!(String$(4 + 1, "#"))
            .ColHidden(0) = False
            .ColWidth&(1) = picSetvalue.TextWidth!(String$(29 + 1, "#"))
            .ColHidden(1) = False
            .ColWidth&(2) = picSetvalue.TextWidth!(String$(19 + 1, "#"))
            .ColHidden(2) = False
            .ColWidth&(3) = picSetvalue.TextWidth!(String$(10 + 1, "#"))
            .ColHidden(3) = False
            .ColWidth&(4) = picSetvalue.TextWidth!(String$(4 + 1, "#"))
            .ColHidden(4) = True
            .ColWidth&(5) = picSetvalue.TextWidth!(String$(4 + 1, "#"))
            .ColHidden(5) = True

        Case Else
        End Select

    End With
    
    On Error GoTo 0
    Exit Sub
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
End Sub
'-----------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FtxtRecipeID_Click
' ‹@  ”\FƒtƒH[ƒ€‚ªƒ[ƒh‚³‚ê‚Ä‚¢‚é‚©’²‚×‚é
' ˆø  ”F–³‚µ
' statusFÁª¯¸Ï
' ---------------------------------------------------------------------------
Private Sub txtRecipeID_Click()
    '
    If IsLoadForm(dlgKeyBoard) = True Then Unload dlgKeyBoard
    Call InPutKeyBoard(txtRecipeID, INPUTFLAG_TXT, txtRecipeID.MaxLength, , , True, Me)
End Sub
'-----------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FtxtRecipeID_GotFocus
' ‹@  ”\FÚ¼ËßID“ü—ÍÎŞ¯¸½‚ÌÌ«°¶½²ÍŞİÄ
' ˆø  ”F–³‚µ
' statusFÁª¯¸Ï
' ---------------------------------------------------------------------------
Private Sub txtRecipeID_GotFocus()

    txtRecipeID.SelStart = 0
    txtRecipeID.SelLength = Len(txtRecipeID.Text)

End Sub
'-----------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FtxtEdit_Change
' ‹@  ”\F•ÒWÎŞ¯¸½‚Ì•ÒW²ÍŞİÄ
' ˆø  ”FInteger : ²İÃŞ¯¸½”Ô†
' statusFÁª¯¸Ï
' ---------------------------------------------------------------------------
Private Sub txtEdit_Change(Index As Integer)
    If m_lngKeyBoard_Row& >= 1 Then
        With gridRecipeOffLine(Index%)
            .Row& = m_lngKeyBoard_Row&
            .TopRow& = m_lngKeyBoard_TopRow&
            If .TextMatrix$(.Row&, .Col&) <> txtEdit(Index%).Text Then
                strOriginalRecipe = .TextMatrix$(.Row&, .Col&)
                .TextMatrix$(.Row&, .Col&) = txtEdit(Index%).Text
                Call gridRecipeOffLine_AfterEdit(Index%, .Row&, .Col&)
            End If
        End With
    End If
End Sub
'-----------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FgridRecipeOffLine_BeforeEdit
' ‹@  ”\FƒGƒfƒBƒbƒg‘O‚Ìİ’è
' ˆø  ”FInteger : ²İÃŞ¯¸½”Ô†
' @  @FLong    : s”Ô†
' @  @FLong    : —ñ”Ô†
' @  @FBoolean : ·¬İ¾ÙÌ×¸Ş
' statusFÁª¯¸Ï(intFileNo%‚Í‘S‘ÌˆÊ’u‚ÌÚ¼ËßID)
' ---------------------------------------------------------------------------
Private Sub gridRecipeOffLine_BeforeEdit(Index As Integer, ByVal Row As Long, ByVal Col As Long, Cancel As Boolean)

    ' •Ï”éŒ¾
    Dim intFileNo           As Integer
    Dim intPos              As Integer
    Dim intDigit            As Integer
    Dim intWordNum          As Integer

    With gridRecipeOffLine(Index%)
        Select Case Index%
        Case 0                                      ' RecipeID
        Case 1                                      ' RecipeData
            intFileNo% = CInt("0" & gridRecipeOffLine(Index%).TextMatrix$(.Row&, 4))
            intPos% = CInt("0" & gridRecipeOffLine(Index%).TextMatrix$(.Row&, 5))
            With m_typRecipeListText(intFileNo%, intPos%)
                intDigit% = .intDigit%              ' ¬”“_ˆÈ‰º
                intWordNum% = .intSetUAddr%         ' Word”
            End With
            If (intWordNum% = 1) Or (intWordNum% = 2) Then
                ' “ü—ÍŒ…”İ’è
                If intDigit% = 0 Then
                    .EditMaxLength& = GRID_VALINPUTLEN% - 1
                Else
                    .EditMaxLength& = GRID_VALINPUTLEN%
                End If
            Else
                .EditMaxLength& = intWordNum% * 2
            End If
        Case Else
        End Select
    End With

End Sub
' ------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FgridRecipeOffLine_AfterEdit
' ‹@  ”\FƒGƒfƒBƒbƒgŒã‚Ìİ’è
' ˆø  ”FInteger : ²İÃŞ¯¸½”Ô†
' @  @FLong    : s”Ô†
' @  @FLong    : —ñ”Ô†
' statusFÁª¯¸Ï
' ---------------------------------------------------------------------------
Private Sub gridRecipeOffLine_AfterEdit(Index As Integer, _
                                        ByVal Row As Long, _
                                        ByVal Col As Long)

    ' •Ï?éŒ¾
    Dim lngAns              As Long
    Dim intFileNo           As Integer
    Dim strLog              As String
    Dim intmFileNo          As Integer
    Dim intPos              As Integer
    Dim strInputData        As String           ' “ü—Íƒf[ƒ^ˆê?‹L‰¯
    Dim strDigit            As String           ' ¬?“_ˆÈ‰ºˆê?‹L‰¯(Str)
    Dim strHex              As String           ' HEX?[ƒhˆê?‹L‰¯(Str)
    Dim intWordNum          As Integer          ' Word?ˆê?‹L‰¯(Integer)
    Dim strMin              As String           ' MIN’lˆê?‹L‰¯(Str)
    Dim strMax              As String           ' MAX’lˆê?‹L‰¯(Str)
    Dim strSetData          As String           ' ƒ`ƒFƒbƒNŒã“ü—Íƒf[ƒ^
    Dim strErrMsg           As String
    Dim strData(2)          As String
    Dim intNo               As Integer
    
    strLog$ = "gridRecipeOffLine_AfterEdit"

    With gridRecipeOffLine(Index%)

        If 0& >= .Row& Then
            .Row& = 1&
        End If

        Select Case Index%

            Case 0                                      ' RecipeID

            Case 1                                      ' RecipeData
                strInputData$ = .TextMatrix$(.Row&, .Col&)                          ' “ü—Íƒf[ƒ^ˆê?‹L‰¯
                intFileNo% = CInt("0" & gridRecipeOffLine(Index%).TextMatrix$(.Row&, 4))
                intPos% = CInt("0" & gridRecipeOffLine(Index%).TextMatrix$(.Row&, 5))

                With m_typRecipeListText(intFileNo%, intPos%)
                    strDigit$ = CStr(.intDigit%)                                    ' ¬?“_ˆÈ‰º
                    strHex$ = "0"                                                   ' BCD/HEX
                    strMin$ = CStr(.lngMin&)                                        ' MIN’l
                    strMax$ = CStr(.lngMax&)                                        ' MAX’l
                    intWordNum% = .intSetUAddr%                                     ' Word?
                End With
'                Dim boolOK As Boolean
                ' “ü—Íƒf[ƒ^ƒ`ƒFƒbƒN
                strSetData$ = fncCheckInputRcpData$(strInputData$, strDigit$, strHex$, intWordNum%, strMin$, strMax$, GRID_VALINPUTLEN)  'billy 0215 marked
'                '------------billy 0215---------------
'                Dim tmp11 As Integer
'
'                If InStr(1, strInputData$, ".") <> 0 Then
'                    Dim tmp10() As String
'                    tmp10 = Split(strInputData$, ".")
'                    Select Case Len(tmp10(1))
'
'                        Case 0
'                            tmp11 = 0
'                        Case 1
'                            tmp11 = 1
'                        Case 2
'                            tmp11 = 2
'                        Case Else
'                            tmp11 = 3
'
'                    End Select
'
'                Else
'                    tmp11 = 4
'                End If
'
'                Select Case tmp11
'
'                    Case 0
'                        strSetData$ = strInputData$ & "00"
'                    Case 1
'                        strSetData$ = strInputData$ & "0"
'                    Case 2
'                        strSetData$ = strInputData$
'                    Case 3
'                        strSetData$ = strInputData$
'                    Case 4
'                        strSetData$ = strInputData$ & ".00"
'                End Select
'
''                'ok for me
'                strSetData$ = strInputData$
'
'
'                '------------billy 0215---------------
'                If boolOK = False Then
'                    Call frmMsgBox.ShowMessageBox("Edit Failure", "Check Your Number Length.", 0, Me)
'                End If
                ' “ü—Íƒf[ƒ^”»’è
                If strSetData$ = String$(GRID_VALINPUTLEN%, "-") Then
                    ' ƒf[ƒ^ˆÙí(Œ³‚É–ß‚·)
                    'rep. 2014/07/14 K.Kimura C³ --->
                    '                 strSetData$ = m_typRecipeData.strRecipeData$(intFileNo%, intPos%)
                    intNo = intFileNo Mod CmbRecipeTop.ListCount

                    If intNo = 0 Then
                        intNo = CmbRecipeTop.ListCount
                    End If

                    strSetData$ = m_typRecipeData.strRecipeData$(intNo, intPos)

                    With m_typRecipeListText(intFileNo%, intPos%)

                        If .intDigit% > 0 Then
                            strData(0) = Trim$(CStr(.lngMin& \ (10 ^ .intDigit%))) & "." & Right$(String$(.intDigit%, "0") & Trim$(CStr(.lngMin& Mod (10 ^ .intDigit%))), .intDigit%)
                            strData(1) = Trim$(CStr(.lngMax& \ (10 ^ .intDigit%))) & "." & Right$(String$(.intDigit%, "0") & Trim$(CStr(.lngMax& Mod (10 ^ .intDigit%))), .intDigit%)
                        Else
                            strData(0) = strMin$
                            strData(1) = strMax$
                        End If

                        strErrMsg = "The error in the range " & Trim$(.strOtherTextE$) & vbCrLf & "Input Value = " & strInputData$ & vbCrLf & "Min = " & strData$(0) & " Max = " & strData$(1)
                    End With

                    Call frmMsgBox.ShowMessageBox("Edit Failure", strErrMsg, 0, Me)
                    '<--- rep. 2014/07/14 K.Kimura C³
                    .TextMatrix$(.Row&, .Col&) = strSetData$
                    Exit Sub
                End If

                ' ƒf[ƒ^OK
                .TextMatrix$(.Row&, .Col&) = strSetData$
            
                ' intFileNo%‚ğÛ°¶Ù’l‚Ö•ÏŠ·‚·‚é
                lngAns& = RecipeTopIdGetByRcpType&(intFileNo%, intmFileNo%)

                If lngAns& <> 0 Then
                    ' •ÏŠ·¸”s
                    Call zsubLog(strLog$, "Ans:[" & lngAns& & "]", True)
                End If

                m_typRecipeData.strRecipeData$(intmFileNo%, intPos%) = strSetData$

            Case Else
        End Select

    End With

End Sub
' ------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FgridRecipeOffLine_EnterCell
' ‹@  ”\FƒZƒ‹ƒJ[ƒ\ƒ‹‚Ì•\¦(sƒJ[ƒ\ƒ‹‚Ì•\¦)
' ˆø  ”FInteger : ²İÃŞ¯¸½”Ô†
' statusFÁª¯¸Ï
' ---------------------------------------------------------------------------
Private Sub gridRecipeOffLine_EnterCell(Index As Integer)
    ' ƒJƒŒƒ“ƒgRow‚ª0‚Ì‚ÍƒJ[ƒ\ƒ‹‚ğ•\¦‚µ‚È‚¢
    If gridRecipeOffLine(Index%).Row& <= 0 Then
        Exit Sub
    End If

    Select Case Index%
    Case 0                                          ' RecipeID
    Case 1                                          ' RecipeData
        With gridRecipeOffLine(Index%)
            ' ƒ}ƒEƒXƒNƒŠƒbƒN‚É‚æ‚èƒZƒ‹‚ª‘I‘ğ‚³‚ê‚½‚ÌƒJƒŒƒ“ƒgƒZƒ‹”»’è
            If m_blnEditMode = True Then
                .Col& = GRID_SETVALCOL%
            End If
        End With
    Case Else
    End Select
End Sub
' ------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FgridRecipeOffLine_DblClick
' ‹@  ”\FƒOƒŠƒbƒh€–Úƒ_ƒuƒ‹ƒNƒŠƒbƒN
' ˆø  ”FInteger : ²İÃŞ¯¸½”Ô†
' statusFÁª¯¸Ï
' ---------------------------------------------------------------------------
Private Sub gridRecipeOffLine_DblClick(Index As Integer)
    If m_blnEditMode = True Then
        Select Case Index%
        Case 0                                      ' RecipeID
        Case 1                                      ' RecipeData
            gridRecipeOffLine(Index%).Col = GRID_SETVALCOL
            Call gridRecipeOffLine_BeforeEdit(Index%, gridRecipeOffLine(Index%).Row&, GRID_SETVALCOL%, False)
            m_lngKeyBoard_Row& = gridRecipeOffLine(Index%).Row&
            m_lngKeyBoard_TopRow& = gridRecipeOffLine(Index%).TopRow&
            txtEdit(Index%).Text = gridRecipeOffLine(Index%).TextMatrix$(gridRecipeOffLine(Index%).Row&, GRID_SETVALCOL%)
            ' ƒtƒH[ƒ€‚ªƒ[ƒh‚³‚ê‚Ä‚¢‚é‚©’²‚×‚é
            If IsLoadForm(dlgKeyBoard) = True Then Unload dlgKeyBoard
            Call InPutKeyBoard(txtEdit(Index%), INPUTFLAG_TXT, gridRecipeOffLine(Index%).EditMaxLength&, , , True, Me)
        Case Else
        End Select
    End If

End Sub
'-----------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FgridRecipeOffLine_KeyDown
' ‹@  ”\FƒL[“ü—Íˆ—
' ˆø  ”FInteger : ²İÃŞ¯¸½”Ô†
' @  @FInteger : ·°º°ÄŞ
' @  @FInteger : ¼ÌÄº°ÄŞ
' statusFÁª¯¸Ï
' ---------------------------------------------------------------------------
Private Sub gridRecipeOffLine_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If m_blnEditMode = True Then
        Select Case Index%
        Case 0                                      ' RecipeID
        Case 1                                      ' RecipeData
            With gridRecipeOffLine(Index%)
                Select Case KeyCode%
                Case vbKeyLeft
                    .Col& = GRID_SETVALCOL%
                Case vbKeyRight
                    .Col& = GRID_SETVALCOL%
                Case Else
                End Select
            End With
        Case Else
        End Select
    End If
End Sub
' ------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FgridRecipeOffLine_KeyPress
' ‹@  ”\FNo sound
' ˆø  ”FInteger : ²İÃŞ¯¸½”Ô†
' @  @FInteger : ·°±½·°
' statusFÁª¯¸Ï
' ---------------------------------------------------------------------------
Private Sub gridRecipeOffLine_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii% = vbKeyReturn Then
        KeyAscii% = 0
    End If
End Sub
' ------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FsubChangeScrollbar
' ‹@  ”\F½¸Û°ÙÊŞ°‚Ì’l•ÏX
' ˆø  ”FInteger : ²İÃŞ¯¸½”Ô†
' statusFÁª¯¸Ï
' ---------------------------------------------------------------------------
Private Sub subChangeScrollbar(ByVal intTab As Integer)

    Dim intLp1          As Integer
    Dim lngGridWidth    As Long
    Dim gridRecipe      As VSFlexGrid

    Set gridRecipe = gridRecipeOffLine(intTab%)

    ' ƒXƒNƒ[ƒ‹ƒo[AƒXƒNƒ[ƒ‹ƒ{ƒ^ƒ“ˆÊ’u‚Ì‰Šú‰»
    With gridRecipe
        If .Enabled = True Then
            Call P_ScrollbarModule.subChangeEnabled( _
                                    .Rows, ListScroll(intTab%).LargeChange, _
                                    cmdScroll0(intTab%), cmdScroll1(intTab%), _
                                    cmdPage0(intTab%), cmdPage1(intTab%), _
                                    cmdTip0(intTab%), cmdTip1(intTab%) _
                                               )
        Else
            Call subScrollDisEnable(intTab)
        End If
        Call P_ScrollbarModule.subInitVScrollBarValue(ListScroll(intTab%), 1, .Rows - 1, .Row, 1, .BottomRow - 1)
    End With
    
    Set gridRecipe = Nothing
    
End Sub
'------------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FcmdScroll0_Click
' ‹@  ”\Fã½¸Û°Ù(½¸Û°Ù0)ÎŞÀİ‰Ÿ‰º²ÍŞİÄ
' ˆø  ”FInteger : ²İÃŞ¯¸½”Ô†
' statusFÁª¯¸Ï
' ---------------------------------------------------------------------------
Private Sub cmdScroll0_Click(Index As Integer)
    If m_blnNoScroll Then Exit Sub
    Call P_ScrollbarModule.subChangeVScrollBarValue(0, ListScroll(Index%))
End Sub
'------------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FcmdScroll0_Click
' ‹@  ”\F‰º½¸Û°Ù(½¸Û°Ù1)ÎŞÀİ‰Ÿ‰º²ÍŞİÄ
' ˆø  ”FInteger : ²İÃŞ¯¸½”Ô†
' statusFÁª¯¸Ï
' ---------------------------------------------------------------------------
Private Sub cmdScroll1_Click(Index As Integer)
    If m_blnNoScroll Then Exit Sub
    Call P_ScrollbarModule.subChangeVScrollBarValue(1, ListScroll(Index%))
    If ListScroll(Index%).Value > gridRecipeOffLine(Index%).TopRow + (ListScroll(Index%).LargeChange - 1) Then
        gridRecipeOffLine(Index%).TopRow = gridRecipeOffLine(Index%).TopRow + 1
    End If
End Sub
'------------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FcmdPage0_Click
' ‹@  ”\Fƒy[ƒWup(ƒy[ƒW0)ÎŞÀİ‰Ÿ‰º²ÍŞİÄ
' ˆø  ”FInteger : ²İÃŞ¯¸½”Ô†
' statusFÁª¯¸Ï
' ---------------------------------------------------------------------------
Private Sub cmdPage0_Click(Index As Integer)
    If m_blnNoScroll Then Exit Sub
    Call P_ScrollbarModule.subChangeVScrollBarValuePage(0, gridRecipeOffLine(Index%), ListScroll(Index%))
End Sub
'----------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FcmdPage1_Click
' ‹@  ”\Fƒy[ƒWdown(ƒy[ƒW1)ÎŞÀİ‰Ÿ‰º²ÍŞİÄ
' ˆø  ”FInteger : ²İÃŞ¯¸½”Ô†
' statusFÁª¯¸Ï
' ---------------------------------------------------------------------------
Private Sub cmdPage1_Click(Index As Integer)
    If m_blnNoScroll Then Exit Sub
    Call P_ScrollbarModule.subChangeVScrollBarValuePage(1, gridRecipeOffLine(Index%), ListScroll(Index%))
    If gridRecipeOffLine(Index%).TopRow + ListScroll(Index%).LargeChange > gridRecipeOffLine(Index%).Rows Then
        gridRecipeOffLine(Index%).TopRow = gridRecipeOffLine(Index%).Rows - ListScroll(Index%).LargeChange
    Else
        gridRecipeOffLine(Index%).TopRow = gridRecipeOffLine(Index%).TopRow + ListScroll(Index%).LargeChange
    End If
End Sub
' ---------------------------------------------------------------------------

'----------------------------------------------------------------------------
' ŠÖ”–¼FcmdTip0_Click
' ‹@  ”\Fæ“ªƒ{ƒ^ƒ“‰Ÿ‰º
' ˆø  ”FInteger : ²İÃŞ¯¸½”Ô†
' statusFÁª¯¸Ï
' ---------------------------------------------------------------------------
Private Sub cmdTip0_Click(Index As Integer)
    ListScroll(Index%).Value = 1
End Sub
' ---------------------------------------------------------------------------

'----------------------------------------------------------------------------
' ŠÖ”–¼FcmdTip1_Click
' ‹@  ”\FI’[ƒ{ƒ^ƒ“‰Ÿ‰º
' ˆø  ”FInteger : ²İÃŞ¯¸½”Ô†
' statusFÁª¯¸Ï
' ---------------------------------------------------------------------------
Private Sub cmdTip1_Click(Index As Integer)
    ListScroll(Index%).Value = gridRecipeOffLine(Index%).Rows - ListScroll(Index%).LargeChange
    gridRecipeOffLine(Index%).TopRow = gridRecipeOffLine(Index%).Rows - ListScroll(Index%).LargeChange
End Sub
' ---------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FListScroll_Change
' ‹@  ”\FcƒXƒNƒ[ƒ‹ƒo[•ÏX
' ˆø  ”FInteger : ²İÃŞ¯¸½”Ô†
' statusFÁª¯¸Ï
' ---------------------------------------------------------------------------
Private Sub ListScroll_Change(Index As Integer)
    If m_blnNoScroll Then Exit Sub
    Call P_ScrollbarModule.subVScrollGrid(gridRecipeOffLine(Index%), ListScroll(Index%))
    If gridRecipeOffLine(Index%).TopRow > ListScroll(Index%).Value Then
        gridRecipeOffLine(Index%).TopRow = ListScroll(Index%).Value
    End If
End Sub
'------------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FListScroll_Scroll
' ‹@  ”\FcƒXƒNƒ[ƒ‹ƒo[•ÏX
' ˆø  ”FInteger : ²İÃŞ¯¸½”Ô†
' statusFÁª¯¸Ï
' ---------------------------------------------------------------------------
Private Sub ListScroll_Scroll(Index As Integer)
    If m_blnNoScroll Then Exit Sub
    Call ListScroll_Change(Index%)
End Sub
'------------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FgridRecipeOffLine_SelChange
' ‹@  ”\FƒOƒŠƒbƒhƒZƒ‹•ÏX‚ÌƒXƒNƒ[ƒ‹ƒo[“¯Šú
' ˆø  ”FInteger : ²İÃŞ¯¸½”Ô†
' statusFÁª¯¸Ï
' ---------------------------------------------------------------------------
Private Sub gridRecipeOffLine_SelChange(Index As Integer)

    Dim lngRowPos   As Long
    Dim lngAns      As Long
    Dim lngRcpType  As Long ' Ú¼Ëßí•Ê”Ô†
    Dim lngTypePos  As Long ' Ú¼Ëßí•Ê”z—ñ”Ô†
    Dim lngRcpNum   As Long
    Dim intCmbPos   As Integer
    Dim strLog      As String
    
    Call Err.Clear
    On Error GoTo ErrExit
    
    strLog$ = "gridRecipeOffLine_SelChange"

    ' ƒOƒŠƒbƒhƒZƒ‹•ÏX‚ÌƒXƒNƒ[ƒ‹ƒo[“¯Šú
    m_blnNoScroll = True
    Call P_ScrollbarModule.subGridScrollVScroll(gridRecipeOffLine(Index%), ListScroll(Index%))
    m_blnNoScroll = False

    ' RecipeÄ•\¦
    If Index% = 0 Then
        ' ƒŒƒVƒs•\¦
        ' ¾ÙˆÊ’u‚Ìæ“¾
        lngRowPos& = gridRecipeOffLine(Index%).Row&
        If lngRowPos& < 1 Then
            ' ‘I‘ğ‚³‚ê‚½ƒZƒ‹ˆÊ’u‚ª–³Œø‚ÈÎß¼Ş¼®İ‚¾‚Á‚½
            GoTo ExitSub
        End If
        '
        lngAns& = RecipeNumGetByRowPos&(lngRowPos&, lngRcpNum&)
        If lngAns& <> 0 Then
            GoTo ExitSub
        End If
        
        ' Ú¼Ëßí•Ê‚ª•Ï‚í‚Á‚Ä‚¢‚È‚¢‚©?
        If Me.CmbRecipeType.ListIndex% < 1 Then
            ' All•\¦‚Ìê‡‚ÍÚ¼Ëßí•Ê”Ô†‚ğ‚ğÁª¯¸
            lngAns& = RecipeFileControl.RecipeTypeGetByRcpNum&(lngRcpNum&, lngRcpType&)
            If lngAns& <> 0 Then
                GoTo ExitSub
            End If
            If lngRcpType& <> m_lngCurRcpType& Then
                ' Ú¼Ëßí•Ê•Ï‰»‚ ‚è
                m_lngCurRcpType& = lngRcpType&
                lngAns& = subUpdateCmbRecipeTop&(Me.CmbRecipeTop.ListIndex%)
            End If
        End If
        
        ' ¾ÙˆÊ’u‚ÌÚ¼ËßÃŞ°À‚ğ¾¯Ä
        m_typRecipeData = g_typRecipeData(lngRcpNum&)
        g_typRecipeGraph = m_typRecipeData
        
        intCmbPos% = 1 ' Ú¼Ëßí•Ê‚Ì”z—ñ”Ô†‚Í1‚ªŠî’ê’l
        If Trim(Me.CmbRecipeTop.Text) <> "" Then
            ' Œ»İ‚ÌºİÎŞˆÊ’u”Ô†‚ğæ“¾(Û°¶Ù‚ÌÚ¼Ëßí•Ê²İÃŞ¯¸½ˆÊ’u)
            intCmbPos% = intCmbPos% + CmbRecipeTop.ListIndex%
        End If
        ' RcpTopºİÎŞ‚Ì²İÃŞ¯¸½”Ô†‚ğ‘S‘Ì(•¡”Ú¼Ëßí•Ê‘Î‰)‚Ì”Ô†‚É•ÏŠ·
        lngAns& = RecipeTypeGetByRcpTopID&(intCmbPos%, lngTypePos&)
        If lngAns& <> 0 Then
            GoTo ExitSub
        End If
        ' ƒŒƒVƒs•\¦
        Call RecipeDisp(gridRecipeOffLine(1), lngTypePos&)
    End If

ExitSub:
    On Error GoTo 0
Exit Sub
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
GoTo ExitSub
End Sub
'-----------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FfncChckRcpTypeNum
' ‹@  ”\FÚ¼Ëßí•Ê(6inch,8inch)‚Ì•ÏXŠm”F
' ˆø  ”FLong : Ú¼Ëß¸ŞØ¯ÄŞ‚Ìs”Ô†
' –ß‚è’lF³í:0, ´×°:n
' statusFV‹Kì¬
' ---------------------------------------------------------------------------
Private Function fncChckRcpTypeNum(ByVal lngRowPos As Long) As Long

    Dim lngRet      As Long
    Dim lngRcpType  As Long
    Dim lngAns      As Long
    Dim lngIndex    As Long
    Dim lngMax      As Long
    Dim strLog      As String
    
    Call Err.Clear
    On Error GoTo ErrExit
    
    strLog$ = "fncChckRcpTypeNum: "
    lngRet& = -1
    
    If lngRowPos& < 1 Then
        ' s”Ô†‚ª–³Œø‚¾‚Á‚½
        lngRet& = -2
        GoTo ExitFunc
    End If
    
    lngAns& = RecipeNumGetByRowPos&(lngRowPos&, lngIndex&)
    If lngAns& <> 0 Then
        ' s”Ô†•ÏŠ·¸”s
        lngRet& = -3
        GoTo ExitFunc
    End If
    
    lngMax& = fncGetMaxRecipeCount&
    If lngIndex& < 0 And lngMax& < lngIndex& Then
        ' ²İÃŞ¯¸½”Ô†‚ª–³Œø‚¾‚Á‚½
        lngRet& = -4
        GoTo ExitFunc
    End If
    
    ' s”Ô†‚ğŒ³‚ÉÛ°¶ÙÚ¼Ëßî•ñ‚ğXV‚µ‚Ä‚¨‚­
    m_typRecipeData = g_typRecipeData(lngIndex&)
    g_typRecipeGraph = m_typRecipeData
    
    If Me.CmbRecipeType.ListIndex% < 1 Then
        ' Ú¼Ëßí•Ê‚ª•Ï‚í‚Á‚½‚©Šm”F‚·‚é
        lngAns& = RecipeFileControl.RecipeTypeGetByRcpNum&(lngIndex&, lngRcpType&)
        
        
        If lngRcpType& <> m_lngCurRcpType& Then
            ' Ú¼Ëßí•Ê”Ô†‚ğ•Û‘¶
            m_lngCurRcpType& = lngRcpType&
            ' Ú¼ËßºİÎŞ‚ğXV
            lngAns& = subUpdateCmbRecipeTop&(Me.CmbRecipeTop.ListIndex%)
        End If
    End If
    
    lngRet& = 0
    
ExitFunc:
    On Error GoTo 0
    If lngRet& <> 0 Then
        Call zsubLog(strLog$, "Processing failure Ret:[" & lngRet& & "], Row:[" & lngRowPos& & "], Ans:[" & lngAns& & "]", True)
    End If
    fncChckRcpTypeNum& = lngRet&
Exit Function
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
GoTo ExitFunc
End Function

' ---------------------------------------------------------------------------
' ŠÖ”–¼FfncConvRcpType2RcpIndex
' ‹@  ”\FÚ¼Ëßí•Ê”Ô†‚ğÚ¼Ëß”z—ñ”Ô†‚É•ÏŠ·‚·‚é
' ˆø  ”FInteger : Ú¼Ëß‚Ìí•Ê”Ô†
' @  @FInteger : Ú¼Ëß\‘¢‘Ì‚Ì”z—ñ”Ô†
' –ß‚è’lF³í:0, ´×°:n
' statusFV‹Kì¬
' ---------------------------------------------------------------------------
Private Function fncConvRcpType2RcpIndex(ByVal intRcpType As Integer, _
                                         ByVal intListIndex As Integer) As Integer

    Dim intRet  As Integer
    Dim intMax  As Integer
    Dim intLp1  As Integer
    Dim intPos  As Integer
    
    intRet% = 0
    
    intPos% = 0
    intMax% = m_typRecipeListIndex.intFileMaxCount%
    For intLp1% = 1 To intMax%
        If m_typRecipeListIndex.intTypeNo%(intLp1%) = intRcpType% Then
            intPos = intPos + 1
            If intPos = intListIndex% Then
                intRet% = intLp1%
                Exit For
            End If
        End If
    Next intLp1%
    
    fncConvRcpType2RcpIndex% = intRet%

End Function

' ƒŒƒVƒs”Ô†¨ƒŒƒVƒsí•Ê”Ô†•ÏŠ·
' ---------------------------------------------------------------------------
' ŠÖ”–¼FRecipeNumGetByRowPos
' ‹@  ”\FÚ¼Ëß”z—ñ”Ô†‚ğÚ¼Ëßí•Ê”Ô†‚É•ÏŠ·‚·‚é
' ˆø  ”FLong : Ú¼Ëß‚Ìí•Ê”Ô†
' @  @FLong : Ú¼Ëß\‘¢‘Ì‚Ì”z—ñ”Ô†
' –ß‚è’lF³í:0, ´×°:n
' statusFV‹Kì¬
' ---------------------------------------------------------------------------
Private Function RecipeNumGetByRowPos(ByVal lngRowPos As Long, _
                                      ByRef lngRcpNum As Long) As Long
    
    Dim lngRet  As Long
    Dim lngAdj  As Long
    Dim strLog  As String
    
    Call Err.Clear
    On Error GoTo ErrExit
    
    strLog$ = "RecipeNumGetByRowPos: "
    lngRet& = -1
    
    lngAdj& = 0
    If 0 < Me.CmbRecipeType.ListIndex Then
        ' Ú¼ËßÀ²Ìß‚ªALLˆÈŠO
        If 1 < m_lngCurRcpType& Then
            lngAdj& = (m_lngCurRcpType& - 1) * DEFP_RECIPE_MAX%
        End If
    End If
    ' ‘S•\¦‚Ì‚Ís”Ô†=Ú¼Ëß”Ô†
    lngRcpNum& = lngAdj& + lngRowPos&
    
    lngRet& = 0
    
ExitFunc:
    On Error GoTo 0
    If lngRet& <> 0 Then
        Call zsubLog(strLog$, "Ret:[" & lngRet& & "], Ans:[ & lngans& & ], Row:[ & lngRow& & ]", True)
    End If
    RecipeNumGetByRowPos& = lngRet&
Exit Function
'
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
GoTo ExitFunc
End Function

' ---------------------------------------------------------------------------
' ŠÖ”–¼FRecipeTypeGetByRcpTopID
' ‹@  ”\FÚ¼Ëßí•Ê—p‚Ì”z—ñ”Ô†‚ğcmbRecipeTop‚Ì²İÃŞ¯¸½‚É•ÏŠ·‚·‚é
' ˆø  ”FLong : Ú¼Ëß‚Ìí•Ê”Ô†
' @  @FLong : Ú¼Ëß\‘¢‘Ì‚Ì”z—ñ”Ô†
' –ß‚è’lF³í:0, ´×°:n
' statusFV‹Kì¬
' ---------------------------------------------------------------------------
Private Function RecipeTypeGetByRcpTopID(ByVal intRcpTopIndex As Integer, _
                                         ByRef lngRcpTypeIndex As Long) As Long

    Dim lngRet  As Long
    Dim lngMax  As Long
    Dim lngLp1  As Long
    Dim intPos  As Integer
    Dim intVal  As Integer
    Dim strLog  As String
    
    Call Err.Clear
    On Error GoTo ErrExit
    
    lngRet& = -1
    strLog$ = "RecipeTypeGetByRcpTopID"
    lngRcpTypeIndex& = 0
    intPos% = 0
    
    lngMax& = m_typRecipeListIndex.intFileMaxCount%
    For lngLp1& = 1 To lngMax&
        intVal% = m_typRecipeListIndex.intTypeNo%(lngLp1&)
        If intVal% = m_lngCurRcpType& Then
            intPos% = intPos% + 1
        End If
        If intPos% = intRcpTopIndex% Then
            ' À²Ìß”Ô†‚É‰Á‚¦‚Ä,”z—ñˆÊ’u‚ªºİÎŞ‚ÌØ½Ä²İÃŞ¯¸½‚Æˆê’v‚µ‚½
            lngRcpTypeIndex& = lngLp1&
            Exit For
        End If
    Next lngLp1&
    
    If 0 < lngRcpTypeIndex& Then
        ' Šî’ê‚Í1‚È‚Ì‚Å,0ˆÈ‰º‚Í´×°
        lngRet& = 0
    End If
    
ExitFunc:
    On Error GoTo 0
    If lngRet& <> 0 Then
        Call zsubLog(strLog$, "Ret:[" & lngRet& & "], RcpIndex:[" & intRcpTopIndex% & "]", True)
    End If
    RecipeTypeGetByRcpTopID& = lngRet&
Exit Function
ErrExit:
    lngRet& = Err.Number&
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
GoTo ExitFunc
End Function

' ---------------------------------------------------------------------------
' ŠÖ”–¼FfncConvRowPos2RcpIndex
' ‹@  ”\FƒŒƒVƒsí•Ê‘I‘ğƒRƒ“ƒ{‚ÌXV
' ˆø  ”FInteger : ‘I‘ğ‚³‚ê‚éCmbRecipeTop‚Ì²İÃŞ¯¸½”Ô†
' –ß‚è’lF³í:0, ´×°:n
' statusFV‹Kì¬
' ---------------------------------------------------------------------------
Private Function subUpdateCmbRecipeTop(Optional ByVal intIndex As Integer = -1) As Long
    
    Dim intLp1  As Integer
    Dim lngRet  As Long
    Dim intPos  As Integer
    Dim intNum  As Integer
    Dim strLog  As String
    
    Call Err.Clear
    On Error GoTo ErrExit
    
    strLog$ = "subUpdateCmbRecipeTop"
    
    lngRet = -1
    
    'ƒŒƒVƒs‘I‘ğƒvƒ‹ƒ_ƒEƒ“ƒƒjƒ…[ì¬
    CmbRecipeTop.Clear
    For intLp1% = 1 To m_typRecipeListIndex.intFileMaxCount%
        If Len(Trim$(m_typRecipeListIndex.strFileNames$(intLp1%))) > 0 Then
            If m_typRecipeListIndex.intTypeNo%(intLp1%) = m_lngCurRcpType& Then
                ' ƒŒƒVƒsƒ^ƒCƒv‚ªˆê’v‚·‚é‚à‚Ì‚¾‚¯‚ğ•\¦
                Me.CmbRecipeTop.AddItem Left$(Trim$(m_typRecipeListIndex.strAreaType$(intLp1%)) & Space$(15), 15)
            End If
        End If
    Next intLp1%
    
    ' æ“ª€–Úİ’è
    intPos% = CmbRecipeTop.ListIndex%
    If -1 < intIndex% Or intPos% < 0 Then
        ' •\¦ˆÊ’u‚Ìw’è‚ª‚ ‚Á‚½‚©,Ø½Ä²İÃŞ¯¸½‚ª–¢‘I‘ğ‚¾‚Á‚½
        intNum% = Me.CmbRecipeTop.ListCount%
        If intNum% <= intIndex% Or intPos% < 0 Then
            ' ”ÍˆÍŠO‚É‚È‚Á‚½ê‡‚ÍListIndex:0‚ğ¾¯Ä
            intIndex% = 0
        End If
        If 0 < intNum% And intIndex% < intNum% Then
            ' •\¦ˆÊ’uƒZƒbƒg(intIndex% ‚ª ListIndex“à‚Ì—LŒø”ÍˆÍ‚É‚ ‚Á‚½)
            Me.CmbRecipeTop.ListIndex% = intIndex%
        End If
    End If
    
    lngRet& = 0
    
ExitFunc:
    On Error GoTo 0
    subUpdateCmbRecipeTop = lngRet&
Exit Function
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
GoTo ExitFunc
End Function

' ---------------------------------------------------------------------------
' ŠÖ”–¼FzsubDispDialog
' ‹@  ”\FŠm”FÀŞ²±Û¸Ş‚ğ•\¦‚·‚é
' ˆø  ”FenumDlgFuncNum  : Šm”FÀŞ²±Û¸Ş‹@”\”Ô†
' ---------------------------------------------------------------------------
Private Sub zsubDispDialog(ByVal enmFuncNum As enumDlgFuncNum)
    
    Dim strCaption  As String
    Dim strMsg      As String
    Dim Lp1         As Integer
    Dim intMax      As Integer
    
    ' Šm”Fƒ_ƒCƒAƒƒO•\¦‘O‚Éƒ`ƒFƒbƒN‚ğs‚¢AƒƒbƒZ[ƒW‚ğ•\¦‚·‚é
    Select Case enmFuncNum
    
        Case enumDlgFuncNum.edfn_Delete
            ' RecipeID—LŒø
            If gridRecipeOffLine(0).TextMatrix(gridRecipeOffLine(0).Row&, 1) = "" Then
                    strMsg$ = "There is not data."
                Call frmMsgBox.ShowMessageBox("Delete Failure", strMsg$, 5000)
                Exit Sub
            End If
                    
            If Not zfncRecipeEditEnable() Then
                    strMsg$ = "Selected recipe is under processing."
                Call frmMsgBox.ShowMessageBox("Delete Failure", strMsg$, 5000)
                Exit Sub
            End If
        
        Case enumDlgFuncNum.edfn_Save
                
            If Not zfncRecipeEditEnable() Then
                    strMsg$ = "Selected recipe is under processing."
                Call frmMsgBox.ShowMessageBox("Save Failure", strMsg$, 5000)
                Exit Sub
            End If
        
        End Select
    
    Select Case enmFuncNum
    
        Case enumDlgFuncNum.edfn_Delete
                strCaption$ = "Confirmation of the recipe delete"
                strMsg$ = "Selected recipe will be deleted." & vbCrLf & "Do you continue recipe DELETE operation?"
        Case enumDlgFuncNum.edfn_Save
                strCaption$ = "Confirmation of the recipe save"
                strMsg$ = "Selected recipe will be changed." & vbCrLf & "Do you continue recipe SAVE operation?"
            
        Case Else
            m_enmFuncNum = enumDlgFuncNum.edfn_Void
    
    End Select
    
    m_enmFuncNum = enmFuncNum
    
    Me.Enabled = False
    Call m_frmMsgDialog.ShowMessageDialog(strCaption$, strMsg$, eDialogRet.eRetCancel, eButtonType.eBtnOKCancel, Me)
    
End Sub

' ---------------------------------------------------------------------------
' ŠÖ”–¼Fm_frmMsgDialog_ResponseSet
' ‹@  ”\FŠm”FÀŞ²±Û¸Ş‰“šˆ—‚ğs‚¤
' ˆø  ”FInteger  : ‰“šŒ‹‰Ê”Ô† (eDialogRetŒ^)
' ---------------------------------------------------------------------------
Private Sub m_frmMsgDialog_ResponseSet(ByVal intResNo As Integer)
    
    If intResNo = eDialogRet.eRetOK Then
        ' Dialog‚ÅOK‚ª‘I‘ğ‚³‚ê‚½
        Select Case m_enmFuncNum
            Case enumDlgFuncNum.edfn_Delete
                ' •Ï”“àƒNƒŠƒA
                Call subRecipeTableDelete
                
            Case enumDlgFuncNum.edfn_Save
                ' ƒZ[ƒuˆ—
                Call subSaveFunction
                
        End Select
        
    End If
    
    ' ’l‚ÌØ¾¯Ä
    m_enmFuncNum = enumDlgFuncNum.edfn_Void
    ' ƒƒbƒZ[ƒWƒ_ƒCƒAƒƒO‚ğ•Â‚¶‚é
    Call m_frmMsgDialog.HideMessageDialog
    
    Me.Enabled = True
    
End Sub

' ---------------------------------------------------------------------------
' ŠÖ”–¼FzsubErrLog
' ‹@  ”\FÓ¼Ş­°Ùê—p´×°Û¸Ş×¯Êß°ŠÖ”
' ˆø  ”FString  : Û¸Ş•¶š—ñ(Ó¼Ş­°Ù–¼)
' @  @FBoolean : ´×°—pÌ×¸Ş
' statusFV‹Kì¬
' ---------------------------------------------------------------------------
Private Sub zsubErrLog(ByVal strModName As String, _
                       ByVal lngErrNum As Long, _
                       ByVal strErrSrc As String, _
                       ByVal strErrDesc As String)

    Dim strLog  As String
    
    If strModName$ = "" Then Exit Sub          ' ‘ÎÛÃŞ°À–³‚µ
    
        strLog$ = strModName$ & ": Error Occured "
    Call GS_LogError("frmRecipeEdit." & strLog$, lngErrNum&, strErrSrc$, strErrDesc$)
    
End Sub

' ---------------------------------------------------------------------------
' ŠÖ”–¼FzsubLog
' ‹@  ”\FÓ¼Ş­°Ùê—pÛ¸Ş×¯Êß°ŠÖ”
' ˆø  ”FString  : Û¸Ş•¶š—ñ(Ó¼Ş­°Ù–¼)
' @  @FString  : Û¸Ş•¶š—ñ(Ú×)
' @  @FBoolean : ´×°—pÌ×¸Ş
' statusFV‹Kì¬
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
    
    Call GS_LogEvt("frmRecipeEdit." & strLog$, blnErr)
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ŠÖ”–¼FRecipeDataRefresh
' ‹@  ”\FƒŒƒVƒsƒf[ƒ^XV
' ˆø  ”F‚È‚µ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub RecipeDataRefresh()

    Dim strDate     As String
    Dim strTime     As String
    Dim lngRcpNum   As Long
    Dim lngAns      As Long

    If m_blnCopy = True Or m_blnEditMode = True Then
        Exit Sub
    End If
    
    lngAns& = RecipeNumGetByRowPos&(gridRecipeOffLine(0).Row&, lngRcpNum&)
    If lngAns& <> 0 Then
        Exit Sub
    End If
    m_typRecipeData = g_typRecipeData(lngRcpNum&)

    Me.lblDate.Caption = ""
    If m_typRecipeData.strRecipeEntDate <> "" Then
            strDate$ = CDate(Format$(Left$(m_typRecipeData.strRecipeEntDate, 8), "@@@@/@@/@@"))
            strTime$ = Format$(Right$(m_typRecipeData.strRecipeEntDate, 6), "@@:@@:@@")
        If IsDate(strDate$) Then
                Me.lblDate.Caption = "Last Update: " & Format$(strDate$, "mm/dd/yyyy") & Space$(1) _
                                    & Format$(strTime$, "hh:nn:ss AM/PM")
        End If
    End If

End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ŠÖ”–¼FzfncRecipeEditEnable
' ‹@  ”\FƒŒƒVƒsƒf[ƒ^‚ª•ÒW‰Â”\‚©‚ğ•Ô‚·
'         •ÒW‚·‚éƒŒƒVƒs‚ª’…H’†‚Å‚È‚¢‚©Šm”F‚·‚é
' ˆø  ”F‚È‚µ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Function zfncRecipeEditEnable() As Boolean
    Dim lngEditRcpNum   As Long
    Dim lngCurRcpNum    As Long
    Dim lngAns          As Long
    Dim intPosState     As Integer
    Dim intSlotNum      As Integer
    Dim intBatNum       As Integer
    Dim intLp1          As Integer
    Dim intLp2          As Integer
    Dim typRecipeData   As RecipeDataType
    Dim intMax          As Integer
    Dim intMin          As Integer
    Dim intSlotMax      As Integer
    
    zfncRecipeEditEnable = True
        
    lngAns& = RecipeNumGetByRowPos&(gridRecipeOffLine(0).Row&, lngEditRcpNum&)
    If lngAns& <> 0 Then
        zfncRecipeEditEnable = False
        Exit Function
    End If
        
    ' •ÒW‚·‚éƒŒƒVƒs‚ªƒXƒe[ƒW‚Åg—p’†‚©‚Ç‚¤‚©”»’è‚·‚é
    intMin% = 0
    intMax% = g_typSystemParam.typWaferMax.intStageMax% - 1
    For intLp1% = intMin% To intMax%
    
        intPosState% = GetStageProcStatus(intLp1%)
        intSlotNum% = GetStageLDSlotNumber(intLp1%)
        intBatNum% = GetStageBatchNumber(intLp1%)
            
        If intPosState% <> 0 And intBatNum% <> 0 And 0 < intSlotNum% And intSlotNum% <= 25 Then
            lngCurRcpNum& = g_typBatData(intBatNum%).typWafer(intSlotNum%).intRecipeNo
            If lngEditRcpNum& = lngCurRcpNum& Then
                ' Œ»İƒŒƒVƒsg—p’†
                zfncRecipeEditEnable = False
                Exit Function
            End If
        End If
            
    Next intLp1
    
    ' •ÒW‚·‚éƒŒƒVƒs‚ªƒLƒƒƒŠƒA“à‚É‚ ‚é‚©‚Ç‚¤‚©”»’è‚·‚é
    intMax% = g_typSystemParam.typWaferMax.intPortCount%
    For intLp1% = 1 To intMax%
    
        intSlotMax% = g_typSystemParam.typWaferMax.intMaxWafer(intLp1% - 1)
        For intLp2% = 1 To intSlotMax
            intPosState% = GetSlotProcStatus(intLp1%, intLp2%)
            intSlotNum% = GetSlotLDSlotNumber(intLp1%, intLp2%)
            intBatNum% = GetSlotBatchNumber(intLp1%, intLp2%)
        
            If intPosState% <> 0 And intBatNum% <> 0 And 0 < intSlotNum% And intSlotNum% <= 25 Then
                lngCurRcpNum& = g_typBatData(intBatNum%).typWafer(intSlotNum%).intRecipeNo
                If lngEditRcpNum& = lngCurRcpNum& Then
                    ' Œ»İƒŒƒVƒsg—p’†
                    zfncRecipeEditEnable = False
                    Exit Function
                End If
            End If
        Next intLp2%
    
    Next intLp1

End Function

Private Sub subScrollDisEnable(ByVal intNo As Integer)

    cmdTip0(intNo).Enabled = False
    cmdTip1(intNo).Enabled = False
    cmdPage0(intNo).Enabled = False
    cmdPage1(intNo).Enabled = False
    cmdScroll0(intNo).Enabled = False
    cmdScroll1(intNo).Enabled = False

End Sub
