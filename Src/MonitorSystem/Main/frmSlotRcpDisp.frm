VERSION 5.00
Object = "{D76D7130-4A96-11D3-BD95-D296DC2DD072}#1.0#0"; "Vsflex7D.ocx"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Begin VB.Form frmSlotRcpDisp 
   BorderStyle     =   3  '¬˘Ωu©T©wπÔ∏‹§Ë∂Ù
   Caption         =   "SlotRecipeDisplay"
   ClientHeight    =   8265
   ClientLeft      =   1650
   ClientTop       =   2100
   ClientWidth     =   6015
   ControlBox      =   0   'False
   ForeColor       =   &H80000008&
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   2  '¶€≠qΩ’¶‚ΩL
   ScaleHeight     =   8265
   ScaleWidth      =   6015
   Tag             =   "StationInfoForm"
   Begin VB.Frame frmCas 
      Caption         =   "[Casette]"
      BeginProperty Font 
         Name            =   "MS PGothic"
         Size            =   9.75
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6375
      Index           =   0
      Left            =   120
      TabIndex        =   3
      Top             =   720
      Width           =   5775
      Begin VSFlex7DAOCtl.VSFlexGrid VSFlexGrid2 
         Height          =   5925
         Left            =   150
         TabIndex        =   4
         Top             =   240
         Width           =   5475
         _cx             =   9657
         _cy             =   10451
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
         Rows            =   26
         Cols            =   3
         FixedRows       =   1
         FixedCols       =   0
         RowHeightMin    =   0
         RowHeightMax    =   0
         ColWidthMin     =   0
         ColWidthMax     =   0
         ExtendLastCol   =   0   'False
         FormatString    =   $"frmSlotRcpDisp.frx":0000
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
   Begin VB.Timer tmrMain 
      Enabled         =   0   'False
      Left            =   0
      Top             =   0
   End
   Begin VB.CommandButton DummyCmdCancel 
      Appearance      =   0  '•≠≠±
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   555
      Left            =   4800
      TabIndex        =   0
      Top             =   8280
      Width           =   1035
   End
   Begin Threed.SSPanel lblStation 
      Height          =   555
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   5775
      _Version        =   65536
      _ExtentX        =   10186
      _ExtentY        =   979
      _StockProps     =   15
      Caption         =   "Slot Recipe"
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
   End
   Begin Threed.SSCommand Command_OK 
      Height          =   915
      Left            =   2280
      TabIndex        =   2
      Tag             =   "StationInfoForm"
      Top             =   7200
      Width           =   1335
      _Version        =   65536
      _ExtentX        =   2355
      _ExtentY        =   1614
      _StockProps     =   78
      Caption         =   "OK"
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
End
Attribute VB_Name = "frmSlotRcpDisp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'============================================================================
'
'       ÉEÉFÉnÅ[îçó£ëïíu
'
'           [ frmSlotRcpDisp ]
'
'
'
'----------------------------------------------------------------------------
'
'                           First-Revision  2011/02/24
'
'============================================================================
Option Explicit

Private Const DEF_FONT_BOLD         As Integer = True
Private Const DEF_FONT_NAME         As String = "Courier New"     '''' "ÇlÇr ÉSÉVÉbÉN"
Private Const DEF_FONT_SIZE         As Integer = 12

Private Const FORM_CAPTION_E        As String = "Slot Recipe"
Private Const FORM_CAPTION_J        As String = "Slot Recipe"    '''  "ÉXÉçÉbÉgÉåÉVÉs"

Private Const CMD_OK_E              As String = "OK"
Private Const CMD_OK_J              As String = "OK"

'============================================================================
' ïœêîêÈåæ
'============================================================================


Private Sub Command_OK_Click()

    ' É^ÉCÉ}Å[èIóπ
    tmrMain.Enabled = False
    'é©ï™ÇÉAÉìÉçÅ[ÉhÇµÇ‹Ç∑ÅB
    Unload Me

End Sub
'----------------------------------------------------------------------------

'
Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)

    Call OperationKeyPanelService(KeyCode%, Shift%)

    If KeyCode = vbKeyEscape Then
        Call Command_OK_Click
    End If
End Sub
'----------------------------------------------------------------------------

' É_ÉCÉAÉçÉOÇï\é¶Ç∑ÇÈ
Public Sub ShowDialog()

    Command_OK.FontName = DEF_FONT_NAME$
    Command_OK.FontSize = DEF_FONT_SIZE%
    Command_OK.FontBold = DEF_FONT_BOLD%

    ' ÉtÉHÅ[ÉÄèâä˙âª
    Call subInitForm

    ' ÉtÉHÅ[ÉÄà íuê›íË
    Call CenterMovetoForm(Me)

    ' ÉtÉHÅ[ÉÄç≈ëOñ ï\é¶
    Call TopSetWindow(Me)

    ' ÉtÉHÅ[ÉJÉXÇÃê›íË
    Command_OK.SetFocus

End Sub
'----------------------------------------------------------------------------

'----------------------------------------------------------------------------

' ÉtÉHÅ[ÉÄÉçÅ[Éh
Private Sub Form_Load()

    ' É^ÉCÉ}Å[äJén
    tmrMain.Interval = 500
    tmrMain.Enabled = True

End Sub
'----------------------------------------------------------------------------

' ÉtÉHÅ[ÉÄèâä˙âª
Private Sub subInitForm()
    ' BMPÉçÅ[Éh
    Command_OK.Picture = LoadPicture(ToolBerBmpData(eTBR_Ok).strFilename)

        Me.Caption = FORM_CAPTION_E
        Command_OK.Caption = CMD_OK_E
    Call subIniCassetteGridStyle(VSFlexGrid2)
    
    ' Configï\é¶
    Call subConfigDisplay
    Command_OK.ToolTipText = Command_OK.Caption
End Sub
'----------------------------------------------------------------------------

' ÉtÉHÅ[ÉÄÉNÉçÅ[ÉY
Public Sub subWindowClose()

    Call Command_OK_Click

End Sub
'----------------------------------------------------------------------------

' ÉOÉäÉbÉhÉXÉ^ÉCÉãê›íË
Private Sub subIniCassetteGridStyle( _
    ByVal gridCassette As VSFlexGrid)

    Dim intLp1          As Integer
    Dim intLp2          As Integer
    Dim intMax          As Integer
    Dim intRows         As Integer
    Dim intCol          As Integer
    Dim intPortCount    As Integer
    Dim intPosKind      As Integer

    intMax% = g_typSystemParam.typWaferMax.intMaxWafer%(0)
    intRows% = g_typSystemParam.typWaferMax.intMaxWafer%(1)
    intPortCount% = g_typSystemParam.typWaferMax.intPortCount%
    
    If intRows% < intMax% Then
        ' í∑Ç¢ï˚ÇÃçsÇ…çáÇÌÇπÇÈ
        intRows% = intMax%
    End If
    With gridCassette
        .Editable = flexEDNone
        .ScrollBars = flexScrollBarVertical
        .ColAlignment(-1) = flexAlignCenterCenter
        .AllowUserResizing = flexResizeNone
        .ExtendLastCol = False
        .AllowSelection = False
        .SelectionMode = flexSelectionFree
        .BackColorSel = &HFFFFFF  '∂∞øŸæŸÇégópÇµÇ»Ç¢
        .ForeColorSel = &H0& 'DEFP_COLOR_BLACK&
        .FontSize = 9 'DEFP_GRID_FONT_SIZE%
        .FontBold = False
        .HighLight = flexHighlightAlways
        .FixedCols = 1
        .FixedRows = 1
        .AutoResize = False
        .Rows& = 1
        .Rows& = intRows% + 1 ' ◊ÕﬁŸçs(1)
        
        For intLp1% = 0 To intRows%
            If intLp1% = 0 Then
                intCol% = 0
                .Cell(flexcpText, intLp1%, intCol%) = "     "
                
                For intLp2% = 1 To intPortCount%
                    If g_typSystemParam.typLoadPort(intLp2%).intPortKind% = CInt(E_PortKind.LoadPort) Then
                        intCol% = intCol% + 1
                        intPosKind% = g_typSystemParam.typLoadPort(intLp2%).intPosKind%
                        .Cell(flexcpText, intLp1%, intCol%) = Get_PortName(intPosKind%)
                    End If
                Next intLp2%
            Else
                ' Ω€Øƒî‘çÜï\é¶
                .Cell(flexcpText, intLp1%, 0) = Format(intRows% + 1 - intLp1%, "00")
            End If
        Next intLp1%
        .AutoSize 0
        
        If intPortCount% = 1 Then
            .ColWidth(2) = False
            .ColWidth(1) = .Width - .ColWidth(0)
        End If
                
    End With

End Sub
'-----------------------------------------------------------------------

' Configï\é¶
Private Sub subConfigDisplay()
    Dim intLp1              As Integer
    Dim intLp2              As Integer
    Dim intStatus           As Integer
    Dim intWord             As Integer
    Dim intBatNo            As Integer
    Dim intWaferSlot        As Integer
    Dim intCasNo            As Integer
    Dim intPortMax          As Integer
    Dim intGrpNum           As Integer
    Dim intPortNum          As Integer
    Dim intColNo            As Integer
    Dim lngPlcAddr          As Long
    Dim strRecipeID         As String
    
    intColNo% = 0
    With VSFlexGrid2
        
        intPortMax% = g_typSystemParam.typWaferMax.intPortCount%
        For intLp1% = 1 To intPortMax%

            If g_typSystemParam.typLoadPort(intLp1%).intPortKind% = CInt(E_PortKind.LoadPort) Then
            
                intColNo% = intColNo% + 1
            
                intPortNum = g_typSystemParam.typLoadPort(intLp1%).intPortNum%
                intGrpNum% = g_typSystemParam.typLoadPort(intLp1%).intPortGroup%
                
                For intLp2% = 1 To .Rows& - 1
                    intStatus% = GetSlotProcStatus(intPortNum%, intLp2%)
                    intCasNo% = GetSlotCarrierNumber(intPortNum%, intLp2%)
                    intWaferSlot% = GetSlotLDSlotNumber(intPortNum%, intLp2%)
                    intBatNo% = GetSlotBatchNumber(intPortNum%, intLp2%)
    
                    strRecipeID$ = "-----"
                    If intStatus% <> 0 Then
                        ' RecipeIDï\é¶
                        If 0 < intBatNo% And intBatNo% <= MDEF_BAT_MAX% Then
                            If 0 < intWaferSlot% And intWaferSlot% <= 25 Then
                                strRecipeID$ = g_typBatData(intBatNo%).typWafer(intWaferSlot%).strRecipeID$
                            End If
                        End If
                    End If
                    .Cell(flexcpText, .Rows& - intLp2%, intColNo%) = strRecipeID$
                Next intLp2%
            End If
        Next intLp1%
    
    End With
    
End Sub
'----------------------------------------------------------------------------

Private Sub tmrMain_Timer()
    
    Call subConfigDisplay

End Sub
'----------------------------------------------------------------------------

