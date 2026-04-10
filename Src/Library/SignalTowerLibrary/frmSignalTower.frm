VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form frmSignalTower 
   Appearance      =   0  '¥­­±
   BorderStyle     =   3  'Âù½u©T©w¹ï¸Ü¤è¶ô
   Caption         =   "CLOCK SET"
   ClientHeight    =   5775
   ClientLeft      =   3705
   ClientTop       =   1980
   ClientWidth     =   8955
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
   ForeColor       =   &H80000008&
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   2  '¦Û­q½Õ¦â½L
   ScaleHeight     =   5775
   ScaleWidth      =   8955
   ShowInTaskbar   =   0   'False
   Tag             =   "SignalTowerForm"
   Visible         =   0   'False
   Begin VB.Frame fraBuzzer 
      Caption         =   "Buzzer"
      Height          =   1815
      Left            =   120
      TabIndex        =   10
      Top             =   3840
      Width           =   4275
      Begin VB.Frame fraSignal 
         BackColor       =   &H00FFFFC0&
         Caption         =   "Buzzer"
         Height          =   1335
         Index           =   3
         Left            =   180
         TabIndex        =   11
         Top             =   300
         Width           =   3915
         Begin VB.CommandButton cmdStat2 
            Caption         =   "Flk"
            Height          =   855
            Index           =   3
            Left            =   2760
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   20
            Top             =   300
            Width           =   855
         End
         Begin VB.CommandButton cmdStat1 
            Caption         =   "On"
            Height          =   855
            Index           =   3
            Left            =   1560
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   16
            Top             =   300
            Width           =   855
         End
         Begin VB.CommandButton cmdStat0 
            Caption         =   "Off"
            Height          =   855
            Index           =   3
            Left            =   360
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   12
            Top             =   300
            Width           =   855
         End
      End
   End
   Begin VB.Frame fraState 
      Caption         =   "Status"
      Height          =   2895
      Left            =   120
      TabIndex        =   5
      Top             =   840
      Width           =   4275
      Begin VB.CommandButton cmdScroll1 
         Caption         =   "É"
         Height          =   555
         Left            =   3525
         Style           =   1  '¹Ï¤ù¥~Æ[
         TabIndex        =   22
         Top             =   1680
         Width           =   555
      End
      Begin VB.CommandButton cmdScroll0 
         Caption         =   "È"
         Height          =   555
         Left            =   3525
         Style           =   1  '¹Ï¤ù¥~Æ[
         TabIndex        =   23
         Top             =   435
         Width           =   555
      End
      Begin VB.VScrollBar ListScroll 
         Height          =   1095
         Left            =   3525
         TabIndex        =   24
         TabStop         =   0   'False
         Top             =   840
         Width           =   555
      End
      Begin VB.ListBox lstMap 
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   15.75
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2265
         Left            =   180
         TabIndex        =   21
         Top             =   420
         Width           =   3615
      End
      Begin VB.Label lblStatus 
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   15.75
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   555
         Left            =   180
         TabIndex        =   6
         Top             =   1080
         Width           =   3915
      End
   End
   Begin VB.Frame fraSignalLamp 
      Caption         =   "Lamps"
      Height          =   4815
      Left            =   4560
      TabIndex        =   1
      Top             =   840
      Width           =   4275
      Begin VB.Frame fraSignal 
         BackColor       =   &H008080FF&
         Caption         =   "Red"
         Height          =   1335
         Index           =   0
         Left            =   180
         TabIndex        =   4
         Top             =   300
         Width           =   3915
         Begin VB.CommandButton cmdStat2 
            Caption         =   "Flk"
            Height          =   855
            Index           =   0
            Left            =   2760
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   17
            Top             =   300
            Width           =   855
         End
         Begin VB.CommandButton cmdStat1 
            Caption         =   "On"
            Height          =   855
            Index           =   0
            Left            =   1560
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   13
            Top             =   300
            Width           =   855
         End
         Begin VB.CommandButton cmdStat0 
            Caption         =   "Off"
            Height          =   855
            Index           =   0
            Left            =   360
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   7
            Top             =   300
            Width           =   855
         End
      End
      Begin VB.Frame fraSignal 
         BackColor       =   &H0080FFFF&
         Caption         =   "Yellow"
         Height          =   1335
         Index           =   1
         Left            =   180
         TabIndex        =   3
         Top             =   1800
         Width           =   3915
         Begin VB.CommandButton cmdStat2 
            Caption         =   "Flk"
            Height          =   855
            Index           =   1
            Left            =   2760
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   18
            Top             =   300
            Width           =   855
         End
         Begin VB.CommandButton cmdStat1 
            Caption         =   "On"
            Height          =   855
            Index           =   1
            Left            =   1560
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   14
            Top             =   300
            Width           =   855
         End
         Begin VB.CommandButton cmdStat0 
            Caption         =   "Off"
            Height          =   855
            Index           =   1
            Left            =   360
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   8
            Top             =   300
            Width           =   855
         End
      End
      Begin VB.Frame fraSignal 
         BackColor       =   &H0080FF80&
         Caption         =   "Green"
         Height          =   1335
         Index           =   2
         Left            =   180
         TabIndex        =   2
         Top             =   3300
         Width           =   3915
         Begin VB.CommandButton cmdStat2 
            Caption         =   "Flk"
            Height          =   855
            Index           =   2
            Left            =   2760
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   19
            Top             =   300
            Width           =   855
         End
         Begin VB.CommandButton cmdStat1 
            Caption         =   "On"
            Height          =   855
            Index           =   2
            Left            =   1560
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   15
            Top             =   300
            Width           =   855
         End
         Begin VB.CommandButton cmdStat0 
            Caption         =   "Off"
            Height          =   855
            Index           =   2
            Left            =   360
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   9
            Top             =   300
            Width           =   855
         End
      End
   End
   Begin MSComctlLib.Toolbar tlbMenu 
      Align           =   1  '¹ï»ôªí³æ¤W¤è
      Height          =   630
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   8955
      _ExtentX        =   15796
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
   Begin VB.Menu mnuMenuBar 
      Caption         =   "ÒÆ­°"
      Index           =   0
      Begin VB.Menu mnuMenuItem 
         Caption         =   $"frmSignalTower.frx":0000
         Index           =   0
         Shortcut        =   ^P
      End
      Begin VB.Menu mnuMenuItem 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu mnuMenuItem 
         Caption         =   "I—¹"
         Index           =   2
         Shortcut        =   ^X
      End
   End
End
Attribute VB_Name = "frmSignalTower"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' Ó¼Ş­°Ù–¼ÌFSignal Tower File Control Module (¼¸ŞÅÙÀÜ°§ŒäÌ§²ÙŠÇ—Ó¼Ş­°Ù)
' Ì§²Ù³®–¼FSgnlTowerFileControl.mod
' Ì§²Ù‚Ìà–¾F¼¸ŞÅÙÀÜ°§ŒäÌ§²Ù‚ÌŠÇ—Ó¼Ş­°Ù
'
'                       FirstRev.   2009/02/21 By H.Tokieda İŒv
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

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' “à•”éŒ¾
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

' ’è”
' ‘€ì—š—ğƒtƒ@ƒ“ƒNƒVƒ‡ƒ“–¼
Private Const m_FUNCTION_NAME_ENG   As String = "SIGNAL TOWER"     ' Operation log Ì§İ¸¼®İ–¼
Private Const m_FUNCTION_NAME_JPN   As String = "SIGNAL TOWER"    '''  "ƒVƒOƒiƒ‹ƒ^ƒ[ İ’è"        ' Operation log Ì§İ¸¼®İ–
' *** Password”FØ—p
Private Const DEFP_MY_PWFUNCNO      As Integer = 271             ' ƒVƒOƒiƒ‹ƒ^ƒ[ƒXƒe[ƒ^ƒX •ÒW‚Ì‹@”\”Ô†
Private Const MNU_MENU              As Integer = 0
Private Const MNU_PASSIN            As Integer = 0
Private Const MNU_EXIT              As Integer = 2
'
Private Const DEFP_MY_ACCFUNCNO     As Integer = 270

' —ñ‹“Œ^’è”
Private Enum enumCommandNo                          ' ƒRƒ}ƒ“ƒhƒ{ƒ^ƒ“
    eSeparator1 = 1&
    eExitSub
    eSeparator2
    eEdit
    eSeparator3
    eEditSave
End Enum

Private Const BTN_DEF_COLER         As Long = vbButtonFace  ' ”ñ‘I‘ğF
Private Const BTN_SEL_COLER         As Long = vbCyan        ' ‘I‘ğF

'
' •Ï”
Private WithEvents m_frmPassIn      As frmPasswordInput
Attribute m_frmPassIn.VB_VarHelpID = -1
                                                ' ƒpƒXƒ[ƒh“ü—ÍƒtƒH[ƒ€‚Ö‚ÌQÆ
Private JorEFlag                    As Integer  ' “ú–{Œê‚©‰pŒê‚©H
Private MesFlag                     As Integer  ' ‚Ç‚ÌÒ¯¾°¼Ş‚ğ•\¦‚·‚é‚Ì‚©H
Private m_hPassIn                   As Integer
Private m_intAuthState              As Integer  ' ”FØó‘Ôi0:‚Ü‚¾ 1:”FØ’† 2:”FØÏ‚İ)
Private intNowBilingalFlag          As Integer
Private m_blnNoScroll               As Boolean
Private mclsSigMap                  As New SignalTowerMap

' ---------------------------------------------------------------------------
' ŠÖ”–¼FcmdScroll0_Click
' ‹@  ”\Fã½¸Û°Ù(½¸Û°Ù0)ÎŞÀİ‰Ÿ‰º²ÍŞİÄ
' ˆø  ”F‚È‚µ
' ---------------------------------------------------------------------------
Private Sub cmdScroll0_Click()
    If m_blnNoScroll Then Exit Sub
    Call P_ScrollbarModule.subChangeVScrollBarValue(0, ListScroll)

End Sub

' ---------------------------------------------------------------------------
' ŠÖ”–¼FcmdScroll1_Click
' ‹@  ”\Fã½¸Û°Ù(½¸Û°Ù1)ÎŞÀİ‰Ÿ‰º²ÍŞİÄ
' ˆø  ”F‚È‚µ
' ---------------------------------------------------------------------------
Private Sub cmdScroll1_Click()
    If m_blnNoScroll Then Exit Sub
    Call P_ScrollbarModule.subChangeVScrollBarValue(1, ListScroll)
End Sub

' ---------------------------------------------------------------------------
' ŠÖ”–¼FcmdStat0_Click
' ‹@  ”\FOffÎŞÀİ‰Ÿ‰º²ÍŞİÄ
' ˆø  ”FInteger : ²İÃŞ¯¸½”Ô†=¼¸ŞÅÙ²İÃŞ¯¸½
' ---------------------------------------------------------------------------
Private Sub cmdStat0_Click(Index As Integer)
    Call zsubStatusChange(Index%, E_SignalStatusValue.essv_Void)
End Sub

' ---------------------------------------------------------------------------
' ŠÖ”–¼FcmdStat1_Click
' ‹@  ”\FOnÎŞÀİ‰Ÿ‰º²ÍŞİÄ
' ˆø  ”FInteger : ²İÃŞ¯¸½”Ô†=¼¸ŞÅÙ²İÃŞ¯¸½
' ---------------------------------------------------------------------------
Private Sub cmdStat1_Click(Index As Integer)
    Call zsubStatusChange(Index%, E_SignalStatusValue.essv_On)
End Sub

' ---------------------------------------------------------------------------
' ŠÖ”–¼FcmdStat2_Click
' ‹@  ”\FBlinkÎŞÀİ‰Ÿ‰º²ÍŞİÄ
' ˆø  ”FInteger : ²İÃŞ¯¸½”Ô†=¼¸ŞÅÙ²İÃŞ¯¸½
' ---------------------------------------------------------------------------
Private Sub cmdStat2_Click(Index As Integer)
    Call zsubStatusChange(Index%, E_SignalStatusValue.essv_Blink)
End Sub

' ---------------------------------------------------------------------------
' ŠÖ”–¼FzsubStatusChange
' ‹@  ”\F‘I‘ğs‚Ì•\¦“WŠJ
' ˆø  ”FInteger : ²İÃŞ¯¸½ (-1:‘S‘I‘ğ‰ğœ), E_SignalStatusValue : ½Ã°À½’l
' ---------------------------------------------------------------------------
Private Function zsubStatusChange(ByVal intIndex As Integer, ByVal enmStatus As E_SignalStatusValue) As Long
    
    Dim lngRet      As Long
    Dim intStatNum  As Integer
    Dim intStatus   As Integer
    Dim strLog      As String
    Dim strDesc     As String
    
    Call Err.Clear
    On Error GoTo ErrExit
    
    strLog$ = "zsubStatusChange"
    lngRet& = -1
    
    intStatNum% = mclsSigMap.StatusCount&
    If intStatNum% < 1 Or intStatNum% <= intIndex% Then
        ' ½Ã°À½í•Ê’è‹`ˆÙí
        Exit Function
    End If
    
    intStatus% = lstMap.ListIndex%
    If intStatus% < 0 Then
        ' ½Ã°À½‘I‘ğ²İÃŞ¯¸½ˆÙí
        GoTo ExitFunc
    End If
    
    ' ‘I‘ğ’l‚Ì”½‰f
    mclsSigMap.StatusValue(intStatus%, intIndex%) = enmStatus
    ' •\¦‚Ì”½‰f
    Call zsubListSel(intStatus%, intIndex%)
    
    lngRet& = 0
    
ExitFunc:
    On Error GoTo 0
    zsubStatusChange& = lngRet&
Exit Function
ErrExit:
    
GoTo ExitFunc
End Function

' ---------------------------------------------------------------------------
' ŠÖ”–¼FzsubListSel
' ‹@  ”\F‘I‘ğs‚Ì•\¦“WŠJ
' ˆø  ”FInteger : ²İÃŞ¯¸½ (-1:‘Ss‘I‘ğ‰ğœ) , Integer : ²İÃŞ¯¸½(¼¸ŞÅÙ)
' ---------------------------------------------------------------------------
Private Sub zsubListSel(ByVal intStatus As Integer, _
               Optional ByVal intIndex As Integer = -1)
    
    Dim lngLp   As Long
    Dim lngMax  As Long
    Dim intLp   As Integer
    Dim intNum  As Integer
    Dim lngNum  As Long
    Dim enmVal  As E_SignalStatusValue
    
    lngNum& = mclsSigMap.StatusCount&
    If lngNum& < 1 Then
        ' ƒŠƒXƒg–³‚µ
        Exit Sub
    End If
    
    lngMax& = mclsSigMap.StatusUnit%
    
    If intStatus% < 0 Then
        ' •\¦‚Ì‰Šú‰»
        lngLp& = 0
        Do While (lngLp& < lngMax&)
            cmdStat0(lngLp&).BackColor& = BTN_DEF_COLER&
            cmdStat1(lngLp&).BackColor& = BTN_DEF_COLER&
            cmdStat2(lngLp&).BackColor& = BTN_DEF_COLER&
            lngLp& = lngLp& + 1
        Loop
    Else
        If intIndex% < 0 Then
            ' ‘S¼¸ŞÅÙ•ª
            lngLp& = 0
        Else
            ' 1¼¸ŞÅÙ‚Ì‚İ
            lngLp& = intIndex%
            lngMax& = intIndex% + 1
        End If
        ' •\¦‚Ì”½‰f
        Do While (lngLp& < lngMax&)
            ' ’l‚Ìæ“¾
            enmVal = mclsSigMap.StatusValue(intStatus%, lngLp&)
            
            ' µÌÎŞÀİ
            If enmVal = E_SignalStatusValue.essv_Void Then
                cmdStat0(lngLp&).BackColor& = BTN_SEL_COLER&
            Else
                cmdStat0(lngLp&).BackColor& = BTN_DEF_COLER&
            End If
            
            ' µİÎŞÀİ
            If enmVal = E_SignalStatusValue.essv_On Then
                cmdStat1(lngLp&).BackColor& = BTN_SEL_COLER&
            Else
                cmdStat1(lngLp&).BackColor& = BTN_DEF_COLER&
            End If
            
            ' “_–ÅÎŞÀİ
            If enmVal = E_SignalStatusValue.essv_Blink Then
                cmdStat2(lngLp&).BackColor& = BTN_SEL_COLER&
            Else
                cmdStat2(lngLp&).BackColor& = BTN_DEF_COLER&
            End If
            
            lngLp& = lngLp& + 1
        Loop
    End If
    
End Sub

' ---------------------------------------------------------------------------
' ŠÖ”–¼FForm_KeyDown
' ‹@  ”\FEsc·°‰Ÿ‰º²ÍŞİÄ
' ˆø  ”FInteger : ·°º°ÄŞ ,Integer : ¼ÌÄº°ÄŞ
' ---------------------------------------------------------------------------
Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)

    Call OperationKeyPanelService(KeyCode%, Shift%)

    If KeyCode% = vbKeyEscape Then
        Call zsubFormESC
    End If

End Sub

' ---------------------------------------------------------------------------
' ŠÖ”–¼FForm_Load
' ‹@  ”\FFormLoad²ÍŞİÄ
' ˆø  ”F‚È‚µ
' ---------------------------------------------------------------------------
Private Sub Form_Load()
    '
    Dim S1      As String
    Dim S2      As String
    Dim intWeek As Integer
    Dim strFile As String
    Dim lngAns  As Long
    Dim strLog  As String
    Dim strDesc As String

    ' ƒc[ƒ‹ƒo[‚Ìƒ{ƒ^ƒ“Š„‚è“–‚Ä
    Dim lngArrayIndex()     As Long
    Dim strArrayTag()       As String

    strLog$ = "Form_Load"

    ReDim lngArrayIndex&(5)
    ReDim strArrayTag$(5)
    lngArrayIndex&(0) = eTBR_Separator
    lngArrayIndex&(1) = eTBR_ExitSub    ' Exit
    lngArrayIndex&(2) = eTBR_Separator
    lngArrayIndex&(3) = eTBR_Edit       ' Edit
    lngArrayIndex&(4) = eTBR_Separator
    lngArrayIndex&(5) = eTBR_EditSave   ' EditSave

    ' ƒc[ƒ‹ƒo[‰Šú‰»
    Call subToolbarSet(Me.ilsMenu, Me.tlbMenu, lngArrayIndex&, strArrayTag$)

        JorEFlag% = 1
        Me.Caption = m_FUNCTION_NAME_ENG$
        fraSignalLamp.Caption$ = "Signal lamps"
        fraBuzzer.Caption$ = "Buzzer"
        mnuMenuBar(MNU_MENU).Caption = "Menu(&M)"
        mnuMenuItem(MNU_PASSIN).Caption = "Input Password"
        mnuMenuItem(MNU_EXIT).Caption = "Exit"
        MesFlag% = 0
    Call subEditSaveMenuEnable(False)

    ' MapData‚Ìæ“¾
    Call mclsSigMap.ListClear
    lngAns& = GetSgnlTowerMap&(mclsSigMap)
    If lngAns& <> 0 Then
        ' long
        strDesc$ = "GetSgnlTowerMap - Ans:[" & lngAns& & "]"
        Call zsubLog(strLog$, strDesc$, True)
    End If
    '
    ' ÃŞ°À‚ğ•\¦‚É”½‰f‚·‚é
    Call zsubInitForm
    Call subChangeScrollbar
    lstMap.ListIndex% = -1
    
    ' ƒc[ƒ‹ƒo[‚Ìƒ{ƒ^ƒ“Š„‚è“–‚Ä
    If SYS_TOUCH_PANEL_ENABLED Then _
        Call subChangeVisibleMenu(False)
    Call CenterMovetoForm(Me)

    ' ”FØ‚Ü‚¾
    m_intAuthState = AUTH_NONE
    
End Sub

' ---------------------------------------------------------------------------
' ŠÖ”–¼FzsubFormESC
' ‹@  ”\FI—¹
' ˆø  ”F‚È‚µ
' ---------------------------------------------------------------------------
Private Sub zsubFormESC()
    '
    Unload Me
    '
End Sub

' ---------------------------------------------------------------------------
' ŠÖ”–¼FsubChangeScrollbar
' ‹@  ”\F½¸Û°ÙÊŞ°‚Ì’l•ÏX
' ˆø  ”F‚È‚µ
' ---------------------------------------------------------------------------
Private Sub subChangeScrollbar()

    Dim intLp1          As Integer
    Dim lngGridWidth    As Long
    Dim lstObj          As ListBox

    Set lstObj = lstMap

    ' ƒXƒNƒ[ƒ‹ƒo[AƒXƒNƒ[ƒ‹ƒ{ƒ^ƒ“ˆÊ’u‚Ì‰Šú‰»
    Call P_ScrollbarModule.subInitVScrollBarPos(lstMap, cmdScroll0, cmdScroll1, ListScroll, 0, -270)

    If 7 < lstObj.ListCount% - 1 Then
        Call subChangeEnabledVScrollBar(True, cmdScroll0, cmdScroll1, ListScroll)
        Call subInitVScrollBarValue(ListScroll, 1, lstObj.ListCount%, 1, 1, 6)
    Else
        Call subChangeEnabledVScrollBar(False, cmdScroll0, cmdScroll1, ListScroll)
    End If
    
    Set lstObj = Nothing
    
End Sub
'------------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FzsubListSet
' ‹@  ”\FØ½Ä•\¦‚Ì\’z
' ˆø  ”F‚È‚µ
' ---------------------------------------------------------------------------
Private Sub zsubListSet()

    Dim lngLp   As Long
    Dim strLine As String
    Dim pLine   As New StringListClass
        
    Call lstMap.Clear
    lngLp& = 0
    Do While (lngLp& < mclsSigMap.StatusCount&)
        strLine$ = mclsSigMap.ListSrc$(lngLp&)
        pLine.CommaText$ = strLine$
        strLine$ = pLine.Strings$(1)
        Call lstMap.AddItem(strLine$)
        lngLp& = lngLp& + 1
    Loop
    Call zsubListSel(-1)
    
End Sub

' ---------------------------------------------------------------------------
' ŠÖ”–¼FzsubInitForm
' ‹@  ”\FÌ«°ÑºİÄÛ°Ù‚Ì‰Šú‰»
' ˆø  ”F‚È‚µ
' ---------------------------------------------------------------------------
Private Sub zsubInitForm()

    Dim intLp       As Integer
    Dim intCount    As Integer
    Dim strCaption  As String
    Dim strStatus   As String
    Dim strLog      As String
    Dim strDesc     As String
    
    Call Err.Clear
    On Error GoTo ErrExit
    
    strLog$ = "zsubInitForm"
    
    ' ¼¸ŞÅÙ”‚Ìæ“¾
    intCount% = mclsSigMap.StatusUnit%
    If intCount% < 1 Then
        ' ‰Šú‰»‚¾‚¯‚Å‚à’Ê‚·
        intCount% = cmdStat0.Count%
        Call zsubLog(strLog$, "StatusUnit Count:[" & intCount% & "]", True)
    End If
    
    ' ƒ{ƒ^ƒ“‰æ‘œ/ƒ`ƒbƒvƒeƒLƒXƒg‚Ìƒ[ƒh
    intLp% = 0
    Do While intLp% < intCount%
        ' ±×°ÑµÌ(Á“”)
        strCaption$ = "AlarmOff"
        cmdStat0(intLp%).Picture = LoadPicture(ToolBerBmpData(eTBR_AlarmReset).strFilename)
        cmdStat0(intLp%).ToolTipText = strCaption$
        cmdStat0(intLp%).Caption$ = strCaption$
        cmdStat0(intLp%).FontSize = 9
        ' ±×°Ñµİ(“_“”)
        strCaption$ = ToolBerBmpData(eTBR_AlarmsOn).strText
        cmdStat1(intLp%).Picture = LoadPicture(ToolBerBmpData(eTBR_AlarmsOn).strFilename)
        cmdStat1(intLp%).ToolTipText = strCaption$
        cmdStat1(intLp%).Caption$ = strCaption$
        cmdStat1(intLp%).FontSize = cmdStat0(intLp%).FontSize
        ' ÌØ¯¶°(“_–Å)
        strCaption$ = "Flicker"
        cmdStat2(intLp%).Picture = LoadPicture(ToolBerBmpData(eTBR_Alarms).strFilename)
        cmdStat2(intLp%).ToolTipText = strCaption$
        cmdStat2(intLp%).Caption$ = strCaption$
        cmdStat2(intLp%).FontSize = cmdStat1(intLp%).FontSize
        intLp% = intLp% + 1
    Loop
    
    ' ºİÎŞÎŞ¯¸½‚Ìİ’è
    Call zsubListSet
    
    On Error GoTo 0
    Exit Sub
ErrExit:
    Call zsubLog(strLog$, strDesc$, True)
End Sub

' ---------------------------------------------------------------------------
' ŠÖ”–¼FmnuMenuItem_Click
' ‹@  ”\FÒÆ­°±²ÃÑ‚Ì‰Ÿ‰º²ÍŞİÄ
' ˆø  ”FInteger : ²İÃŞ¯¸½
' ---------------------------------------------------------------------------
Private Sub mnuMenuItem_Click(Index As Integer)

    Dim intResult       As Integer
    Dim intLevel        As Integer

    Select Case Index
        Case 0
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
                    m_intAuthState = AUTH_NOW    ' ”FØ’†‚É
                Else
                    Call PasswordOK
                    Me.Enabled = True

                    Call Password.ReleasePassInHandle(m_hPassIn%)
                    Set m_frmPassIn = Nothing
                    m_intAuthState = AUTH_FINISHED    '”FØÏ‚İ‚É
                End If
            End If
        Case 2
            Call zsubFormESC
    End Select

End Sub

' ---------------------------------------------------------------------------
' ŠÖ”–¼Fm_frmPassIn_AuthTerminate
' ‹@  ”\F”FØI—¹‚Ì²ÍŞİÄ
' ˆø  ”FPasswordAuthResultConst : ”FØŒ‹‰Ê
' ---------------------------------------------------------------------------
Private Sub m_frmPassIn_AuthTerminate(intResult As PasswordAuthResultConst)

    Dim S1 As String
    Dim S2 As String

    ' ƒnƒ“ƒhƒ‹‚ÌŠJ•ú
    Call Password.ReleasePassInHandle(m_hPassIn)
    Set m_frmPassIn = Nothing

    Select Case intResult
        Case PASS_AUTH_NG
            ' ”FØ¸”s
            m_intAuthState = AUTH_NONE

        Case PASS_AUTH_OK, PASS_AUTH_SUPERUSER
            ' ”FØ¬Œ÷
            Call PasswordOK

    End Select

    Me.Enabled = True

    Me.SetFocus

End Sub

' ---------------------------------------------------------------------------
' ŠÖ”–¼FPasswordOK
' ‹@  ”\FÊß½Ü°ÄŞOK‚Ìˆ—‚ğs‚¤
' ˆø  ”F‚È‚µ
' ---------------------------------------------------------------------------
Private Sub PasswordOK()

    Dim intLp1      As Integer

    m_intAuthState = AUTH_FINISHED
    mnuMenuItem(0).Enabled = False

    ' •ÒW‰Â”\
    Call subEditSaveMenuEnable(True)

End Sub

' ---------------------------------------------------------------------------
' ŠÖ”–¼FListScroll_Change
' ‹@  ”\FcƒXƒNƒ[ƒ‹ƒo[•ÏX²ÍŞİÄ
' ˆø  ”F‚È‚µ
' ---------------------------------------------------------------------------
Private Sub ListScroll_Change()
    If m_blnNoScroll Then Exit Sub
    Call P_ScrollbarModule.subVScrollListBox(lstMap, ListScroll)
    If ListScroll.Value < lstMap.ListIndex% Then
        lstMap.ListIndex% = ListScroll.Value - 1
    End If
End Sub

' ---------------------------------------------------------------------------
' ŠÖ”–¼FListScroll_Change
' ‹@  ”\FcƒXƒNƒ[ƒ‹ƒo[½¸Û°Ù²ÍŞİÄ
' ˆø  ”F‚È‚µ
' ---------------------------------------------------------------------------
Private Sub ListScroll_Scroll()
    Call ListScroll_Change
End Sub

' ---------------------------------------------------------------------------
' ŠÖ”–¼FlstMap_Click
' ‹@  ”\FØ½Ä¸Ø¯¸²ÍŞİÄ
' ˆø  ”F‚È‚µ
' ---------------------------------------------------------------------------
Private Sub lstMap_Click()

    Dim intIndex    As Integer
    
    intIndex% = lstMap.ListIndex%
    Call zsubListSel(intIndex%)

    ' ƒXƒNƒ[ƒ‹ƒo[“¯Šú
    m_blnNoScroll = True
    Call P_ScrollbarModule.subListBoxScrollVScroll(lstMap, ListScroll)
    m_blnNoScroll = False

End Sub

' ---------------------------------------------------------------------------
' ŠÖ”–¼FlstMap_Scroll
' ‹@  ”\FØ½Ä½¸Û°Ù²ÍŞİÄ
' ˆø  ”F‚È‚µ
' ---------------------------------------------------------------------------
Private Sub lstMap_Scroll()
    Call lstMap_Click
End Sub

' ---------------------------------------------------------------------------
' ŠÖ”–¼FtlbMenu_ButtonClick
' ‹@  ”\FÂ°ÙÊŞ°ÎŞÀİ¸Ø¯¸²ÍŞİÄ
' ˆø  ”FButton : Â°ÙÊŞ°ãÎŞÀİ
' ---------------------------------------------------------------------------
Private Sub tlbMenu_ButtonClick(ByVal Button As MSComctlLib.Button)

    Dim blnOther    As Boolean
    
    If (Button.Tag = eTBR_ExitSub) Then
        blnOther = True
    Else
        blnOther = False
    End If
    If CheckExecutable(DEFP_MY_ACCFUNCNO%, blnOther) <> True Then
        Exit Sub
    End If
    
    Select Case Button.Tag
        Case eTBR_ExitSub                   ' I—¹(Exit)
            Call zsubFormESC
            Call mnuMenuItem_Click(2)
        Case eTBR_Edit                      ' •ÒW(Edit)¨ƒpƒXƒ[ƒh“ü—Í
            Call mnuMenuItem_Click(0)
        Case eTBR_EditSave                  ' ƒZ[ƒu
        
            Call zsubFileSave
            
            ' ƒIƒyƒŒ[ƒ^‘€ìƒCƒxƒ“ƒg•ñ
            Call SetHostEvent_OperatorCmd(E_OperatorCmd.SignalTowerConfigEdit)
    End Select

End Sub


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ŠÖ”–¼FzsubFileSave
' ‹@  ”\FÏ¯ÌßÃŞ°À‚ÌÌ§²Ù•Û‘¶‚ğs‚¤
' ˆø  ”F‚È‚µ
' –ß‚è’lFLong : Œ‹‰Ê 0:³í n:´×°
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Function zsubFileSave() As Long
    
    Dim lngErr  As Long
    Dim lngAns  As Long
    Dim strFile As String
    Dim strLog  As String
    Dim strDesc As String
    
    Call Err.Clear
    On Error Resume Next
    
    lngErr = Err.Number
    strLog$ = "zsubFileSave"
    
    ' ÃŞ°À¾¯Ä
    lngAns& = SetSgnlTowerMap&(mclsSigMap)
    If lngAns& <> 0 Then
        strDesc$ = "SetSgnlTowerMap - Ans: [" & lngAns& & "]"
    End If
    '
    ' Ì§²Ù‘‚İ
    lngAns& = SaveSgnlTowerMap&
    If lngAns& <> 0 Then
        ' Ì§²Ù‘‚İ¸”s
        strDesc$ = "SaveSgnlTowerMap - Ans: [" & lngAns& & "]"
        GoTo ExitFunc
    End If
    '
    ' PLC‘‚İ
    lngAns& = SendSgnlTowerMap&
    If lngAns& <> 0 Then
        ' PLC‘‚İ¸”s
        strDesc$ = "SendSgnlTowerMap - Ans: [" & lngAns& & "]"
        GoTo ExitFunc
    End If
    
    g_typWriteReq.blnHostSgnlResetReq = True
    
ExitFunc:
    On Error GoTo 0
    If lngAns& <> 0 Then
        Call zsubLog(strLog$, strDesc$, True)
    End If
    zsubFileSave& = lngAns&
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ŠÖ”–¼FzsubSendData
' ‹@  ”\FÏ¯ÌßÃŞ°À‚ÌÌ§²Ù•Û‘¶‚ğs‚¤
' ˆø  ”F‚È‚µ
' –ß‚è’lFLong : Œ‹‰Ê 0:³í n:´×°
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Function zsubSendData() As Long
    
    Dim lngErr  As Long
    Dim lngAns  As Long
    Dim strFile As String
    Dim strLog  As String
    Dim strDesc As String
    
    Call Err.Clear
    On Error Resume Next
    
    lngErr = Err.Number
    strLog$ = "zsubSendData"
    
    On Error GoTo 0
    
    If lngErr <> 0 Then
        Exit Function
    End If
    
    lngAns& = SendSgnlTowerMap&
    If lngAns& <> 0 Then
        strDesc$ = "Ans: [" & lngAns& & "], FileName: [" & strFile$ & "]"
        Exit Function
    End If

End Function

' ---------------------------------------------------------------------------
' ŠÖ”–¼FsubChangeVisibleMenu
' ‹@  ”\FÒÆ­°‚Ì•\¦Ø‘Ö
' ˆø  ”FButton : Â°ÙÊŞ°ãÎŞÀİ
' ---------------------------------------------------------------------------
Private Sub subChangeVisibleMenu(ByVal blnVisible As Boolean)

    ' ƒƒjƒ…[ƒo[‚Ì•\¦İ’è
    mnuMenuBar(0).Visible = blnVisible

    ' ƒtƒH[ƒ€‚Ì‚‚³İ’è
    If Not blnVisible Then
        Me.Height = Me.Height - 285
    Else
        Me.Height = Me.Height + 285
    End If

End Sub

' ---------------------------------------------------------------------------
' ŠÖ”–¼FsubEditSaveMenuEnable
' ‹@  ”\FƒGƒfƒBƒbƒgƒZ[ƒuƒƒjƒ…[•\¦/”ñ•\¦
' ˆø  ”FBoolean : •\¦A”ñ•\¦Ì×¸Ş
' ---------------------------------------------------------------------------
Private Sub subEditSaveMenuEnable(ByVal blnEnable As Boolean)

    Dim lngLp   As Long
    Dim lngMax  As Long

    lngMax& = mclsSigMap.StatusUnit%
    lngLp& = 0
    Do While lngLp& < lngMax&
        fraSignal(lngLp&).Enabled = blnEnable
        cmdStat0(lngLp&).Enabled = blnEnable
        cmdStat1(lngLp&).Enabled = blnEnable
        cmdStat2(lngLp&).Enabled = blnEnable
        lngLp& = lngLp& + 1
    Loop
    
    fraSignalLamp.Enabled = blnEnable
    fraBuzzer.Enabled = blnEnable
    mnuMenuItem(0).Visible = blnEnable
    
    Select Case blnEnable
        Case True
            ' ƒpƒXƒ[ƒhƒ{ƒ^ƒ“‚ğg—p‰Â”\‚É‚µ‚Ä‚¨‚­
            Call subButtonEnable(tlbMenu, eExitSub, eEdit, eEditSave)
            ' ƒpƒXƒ[ƒhƒ{ƒ^ƒ“‚ğg—p•s‰Â‚É‚µ‚Ä‚¨‚­
            Call subButtonSpotDisable(tlbMenu, eEdit)

        Case False
            ' ƒpƒXƒ[ƒhƒ{ƒ^ƒ“‚ğg—p‰Â”\‚É‚µ‚Ä‚¨‚­
            Call subButtonEnable(tlbMenu, eExitSub, eEdit, eEditSave)
            ' ƒpƒXƒ[ƒhƒ{ƒ^ƒ“‚ğg—p•s‰Â‚É‚µ‚Ä‚¨‚­
            Call subButtonSpotDisable(tlbMenu, eEditSave)
    End Select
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
    
    Call GS_LogError("frmSignalTower." & strLog$, lngErrNum&, strErrSrc$, strErrDesc$)
    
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
    
    Call GS_LogEvt("frmSignalTower." & strLog$, blnErr)
    
End Sub


