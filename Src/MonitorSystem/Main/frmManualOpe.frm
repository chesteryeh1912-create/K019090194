VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Begin VB.Form frmManualOpe 
   BorderStyle     =   3  '¬˘Ωu©T©wπÔ∏‹§Ë∂Ù
   Caption         =   "ManualOperation"
   ClientHeight    =   10485
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   14880
   ControlBox      =   0   'False
   ForeColor       =   &H80000008&
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   2  '¶€≠qΩ’¶‚ΩL
   ScaleHeight     =   10485
   ScaleWidth      =   14880
   Tag             =   "ManualOpeForm"
   Visible         =   0   'False
   Begin VB.Timer timMain 
      Left            =   0
      Top             =   0
   End
   Begin VB.Frame frmAll 
      BorderStyle     =   0  '®S¶≥ÆÿΩu
      Height          =   10470
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   14775
      Begin Threed.SSCommand ExitButton 
         Height          =   915
         Left            =   525
         TabIndex        =   3
         Top             =   9285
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
      Begin Threed.SSPanel pnlTitle 
         Height          =   10695
         Left            =   15
         TabIndex        =   1
         Top             =   -240
         Width           =   14775
         _Version        =   65536
         _ExtentX        =   26061
         _ExtentY        =   18865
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
         Begin Threed.SSPanel pnlButton 
            Height          =   7545
            Left            =   300
            TabIndex        =   5
            Top             =   1500
            Width           =   13935
            _Version        =   65536
            _ExtentX        =   24580
            _ExtentY        =   13309
            _StockProps     =   15
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            BevelOuter      =   0
            Begin VB.CommandButton cmdBit 
               Caption         =   "Bit15"
               BeginProperty Font 
                  Name            =   "MS PGothic"
                  Size            =   12
                  Charset         =   128
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   735
               Index           =   15
               Left            =   7290
               Style           =   1  'πœ§˘•~∆[
               TabIndex        =   21
               Top             =   6675
               Width           =   6500
            End
            Begin VB.CommandButton cmdBit 
               Caption         =   "Bit14"
               BeginProperty Font 
                  Name            =   "MS PGothic"
                  Size            =   12
                  Charset         =   128
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   735
               Index           =   14
               Left            =   285
               Style           =   1  'πœ§˘•~∆[
               TabIndex        =   20
               Top             =   6675
               Width           =   6500
            End
            Begin VB.CommandButton cmdBit 
               Caption         =   "Bit13"
               BeginProperty Font 
                  Name            =   "MS PGothic"
                  Size            =   12
                  Charset         =   128
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   735
               Index           =   13
               Left            =   7290
               Style           =   1  'πœ§˘•~∆[
               TabIndex        =   19
               Top             =   5734
               Width           =   6500
            End
            Begin VB.CommandButton cmdBit 
               Caption         =   "Bit12"
               BeginProperty Font 
                  Name            =   "MS PGothic"
                  Size            =   12
                  Charset         =   128
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   735
               Index           =   12
               Left            =   300
               Style           =   1  'πœ§˘•~∆[
               TabIndex        =   18
               Top             =   5734
               Width           =   6500
            End
            Begin VB.CommandButton cmdBit 
               Caption         =   "Bit11"
               BeginProperty Font 
                  Name            =   "MS PGothic"
                  Size            =   12
                  Charset         =   128
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   735
               Index           =   11
               Left            =   7290
               Style           =   1  'πœ§˘•~∆[
               TabIndex        =   17
               Top             =   4795
               Width           =   6500
            End
            Begin VB.CommandButton cmdBit 
               Caption         =   "Bit10"
               BeginProperty Font 
                  Name            =   "MS PGothic"
                  Size            =   12
                  Charset         =   128
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   735
               Index           =   10
               Left            =   300
               Style           =   1  'πœ§˘•~∆[
               TabIndex        =   16
               Top             =   4795
               Width           =   6500
            End
            Begin VB.CommandButton cmdBit 
               Caption         =   "Bit09"
               BeginProperty Font 
                  Name            =   "MS PGothic"
                  Size            =   12
                  Charset         =   128
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   735
               Index           =   9
               Left            =   7290
               Style           =   1  'πœ§˘•~∆[
               TabIndex        =   15
               Top             =   3856
               Width           =   6500
            End
            Begin VB.CommandButton cmdBit 
               Caption         =   "Bit08"
               BeginProperty Font 
                  Name            =   "MS PGothic"
                  Size            =   12
                  Charset         =   128
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   735
               Index           =   8
               Left            =   300
               Style           =   1  'πœ§˘•~∆[
               TabIndex        =   14
               Top             =   3856
               Width           =   6500
            End
            Begin VB.CommandButton cmdBit 
               Caption         =   "Bit07"
               BeginProperty Font 
                  Name            =   "MS PGothic"
                  Size            =   12
                  Charset         =   128
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   735
               Index           =   7
               Left            =   7290
               Style           =   1  'πœ§˘•~∆[
               TabIndex        =   13
               Top             =   2917
               Width           =   6500
            End
            Begin VB.CommandButton cmdBit 
               Caption         =   "Bit06"
               BeginProperty Font 
                  Name            =   "MS PGothic"
                  Size            =   12
                  Charset         =   128
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   735
               Index           =   6
               Left            =   300
               Style           =   1  'πœ§˘•~∆[
               TabIndex        =   12
               Top             =   2917
               Width           =   6500
            End
            Begin VB.CommandButton cmdBit 
               Caption         =   "Bit05"
               BeginProperty Font 
                  Name            =   "MS PGothic"
                  Size            =   12
                  Charset         =   128
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   735
               Index           =   5
               Left            =   7290
               Style           =   1  'πœ§˘•~∆[
               TabIndex        =   11
               Top             =   1978
               Width           =   6500
            End
            Begin VB.CommandButton cmdBit 
               Caption         =   "Bit04"
               BeginProperty Font 
                  Name            =   "MS PGothic"
                  Size            =   12
                  Charset         =   128
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   735
               Index           =   4
               Left            =   300
               Style           =   1  'πœ§˘•~∆[
               TabIndex        =   10
               Top             =   1978
               Width           =   6500
            End
            Begin VB.CommandButton cmdBit 
               Caption         =   "Bit03"
               BeginProperty Font 
                  Name            =   "MS PGothic"
                  Size            =   12
                  Charset         =   128
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   735
               Index           =   3
               Left            =   7290
               Style           =   1  'πœ§˘•~∆[
               TabIndex        =   9
               Top             =   1039
               Width           =   6500
            End
            Begin VB.CommandButton cmdBit 
               Caption         =   "Bit02"
               BeginProperty Font 
                  Name            =   "MS PGothic"
                  Size            =   12
                  Charset         =   128
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   735
               Index           =   2
               Left            =   300
               Style           =   1  'πœ§˘•~∆[
               TabIndex        =   8
               Top             =   1039
               Width           =   6500
            End
            Begin VB.CommandButton cmdBit 
               Caption         =   "Bit01"
               BeginProperty Font 
                  Name            =   "MS PGothic"
                  Size            =   12
                  Charset         =   128
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   735
               Index           =   1
               Left            =   7290
               Style           =   1  'πœ§˘•~∆[
               TabIndex        =   7
               Top             =   100
               Width           =   6500
            End
            Begin VB.CommandButton cmdBit 
               Caption         =   "Bit00"
               BeginProperty Font 
                  Name            =   "MS PGothic"
                  Size            =   12
                  Charset         =   128
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   735
               Index           =   0
               Left            =   300
               Style           =   1  'πœ§˘•~∆[
               TabIndex        =   6
               Top             =   100
               Width           =   6500
            End
         End
         Begin TabDlg.SSTab tabManualOpe 
            Height          =   8925
            Left            =   135
            TabIndex        =   4
            Top             =   300
            Width           =   14565
            _ExtentX        =   25691
            _ExtentY        =   15743
            _Version        =   393216
            Tabs            =   16
            Tab             =   1
            TabsPerRow      =   8
            TabHeight       =   882
            BackColor       =   12648384
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TabCaption(0)   =   "Tab 0"
            TabPicture(0)   =   "frmManualOpe.frx":0000
            Tab(0).ControlEnabled=   0   'False
            Tab(0).ControlCount=   0
            TabCaption(1)   =   "Tab 1"
            TabPicture(1)   =   "frmManualOpe.frx":001C
            Tab(1).ControlEnabled=   -1  'True
            Tab(1).ControlCount=   0
            TabCaption(2)   =   "Tab 2"
            TabPicture(2)   =   "frmManualOpe.frx":0038
            Tab(2).ControlEnabled=   0   'False
            Tab(2).ControlCount=   0
            TabCaption(3)   =   "Tab 3"
            TabPicture(3)   =   "frmManualOpe.frx":0054
            Tab(3).ControlEnabled=   0   'False
            Tab(3).ControlCount=   0
            TabCaption(4)   =   "Tab 4"
            TabPicture(4)   =   "frmManualOpe.frx":0070
            Tab(4).ControlEnabled=   0   'False
            Tab(4).ControlCount=   0
            TabCaption(5)   =   "Tab 5"
            TabPicture(5)   =   "frmManualOpe.frx":008C
            Tab(5).ControlEnabled=   0   'False
            Tab(5).ControlCount=   0
            TabCaption(6)   =   "Tab 6"
            Tab(6).ControlEnabled=   0   'False
            Tab(6).ControlCount=   0
            TabCaption(7)   =   "Tab 7"
            Tab(7).ControlEnabled=   0   'False
            Tab(7).ControlCount=   0
            TabCaption(8)   =   "Tab 8"
            TabPicture(8)   =   "frmManualOpe.frx":00A8
            Tab(8).ControlEnabled=   0   'False
            Tab(8).ControlCount=   0
            TabCaption(9)   =   "Tab 9"
            TabPicture(9)   =   "frmManualOpe.frx":00C4
            Tab(9).ControlEnabled=   0   'False
            Tab(9).ControlCount=   0
            TabCaption(10)  =   "Tab 10"
            TabPicture(10)  =   "frmManualOpe.frx":00E0
            Tab(10).ControlEnabled=   0   'False
            Tab(10).ControlCount=   0
            TabCaption(11)  =   "Tab 11"
            TabPicture(11)  =   "frmManualOpe.frx":00FC
            Tab(11).ControlEnabled=   0   'False
            Tab(11).ControlCount=   0
            TabCaption(12)  =   "Tab 12"
            TabPicture(12)  =   "frmManualOpe.frx":0118
            Tab(12).ControlEnabled=   0   'False
            Tab(12).ControlCount=   0
            TabCaption(13)  =   "Tab 13"
            TabPicture(13)  =   "frmManualOpe.frx":0134
            Tab(13).ControlEnabled=   0   'False
            Tab(13).ControlCount=   0
            TabCaption(14)  =   "Tab 14"
            TabPicture(14)  =   "frmManualOpe.frx":0150
            Tab(14).ControlEnabled=   0   'False
            Tab(14).ControlCount=   0
            TabCaption(15)  =   "Tab 15"
            TabPicture(15)  =   "frmManualOpe.frx":016C
            Tab(15).ControlEnabled=   0   'False
            Tab(15).ControlCount=   0
         End
         Begin VB.ComboBox cmbSelect 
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
            ItemData        =   "frmManualOpe.frx":0188
            Left            =   1680
            List            =   "frmManualOpe.frx":018A
            Style           =   2  '≥ÊØ¬§U©‘¶°
            TabIndex        =   2
            Tag             =   "ManualOpeForm"
            Top             =   360
            Width           =   5535
         End
      End
   End
End
Attribute VB_Name = "frmManualOpe"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


'============================================================================
'
'       ÉEÉFÉnÅ[îçó£ëïíu
'
'           [ frmManualOpe ]
'
'
'
'----------------------------------------------------------------------------
'
'                           First-Revision  2011/01/26
'
'============================================================================
Option Explicit

'============================================================================
' íËêî
'============================================================================
' *** PasswordîFèÿóp
Private Const DEFP_MY_PWFUNCNO  As Integer = 290        ' ÉÇÉjÉ^èIóπÇÃã@î\î‘çÜ
Private Const DEFP_MY_PWFUNCNO2 As Integer = 291        ' ã@î\î‘çÜ

                                                        ' éËìÆëÄçÏFileñº
Private Const DEFP_MANUOPE_FILE  As String = "MANUALOPE.INI"

Private Const DEFP_PC_TOPADDRESS  As Long = &H100       ' PC Top Address
Private Const DEFP_PLC_TOPADDRESS  As Long = &H120&     ' PLC Top Address

'============================================================================
' ç\ë¢ëÃ
'============================================================================
Private Type ManualOpeTextType
    strName                 As String           ' ÉRÉìÉ{ÇÃñºèÃ
    strBitText(0 To 31)     As String           ' äeBitñºèÃ
    blnTabVisible           As Boolean          ' Tabï\é¶
End Type


'============================================================================
' ïœêî
'============================================================================
Private WithEvents m_frmPassIn  As frmPasswordInput     ' ÉpÉXÉèÅ[Éhì¸óÕÉtÉHÅ[ÉÄÇ÷ÇÃéQè∆
Attribute m_frmPassIn.VB_VarHelpID = -1

Private m_hPassIn               As Integer
Private m_intAuthState          As Integer              ' îFèÿèÛë‘Åi0:Ç‹Çæ 1:îFèÿíÜ 2:îFèÿçœÇ›)

Private m_intSelectNo           As Integer              ' ëIëî‘çÜ
Private typManualOpeTextType()  As ManualOpeTextType
Private m_intTabMax             As Integer
Private m_intTabCount           As Integer


Public Sub DisplayForm()

    ' ïœêîêÈåæ
    Dim intLevel        As Integer
    Dim intResult       As Integer

    If m_intAuthState = AUTH_NONE Then

        Me.Enabled = False
        ' PassInÇÃêVÇµÇ¢ÉnÉìÉhÉãÇéÊìæÇ∑ÇÈÅB
        m_hPassIn = GetNewPassInHandle()
        ' PassInÉtÉHÅ[ÉÄÇ÷ÇÃéQè∆ÇéÊìæÇ∑ÇÈÅB
        Set m_frmPassIn = GetPassInFormInstance(m_hPassIn)
        ' îFèÿÉåÉxÉãÇÃéÊìæ
        intLevel% = GetFunctionPasswordLevel(DEFP_MY_PWFUNCNO%)
        ' ÉpÉXÉèÅ[Éhì¸óÕÉ`ÉFÉbÉNÇçsÇ§
        intResult% = Password.PasswordCheck(m_hPassIn%, intLevel%, , , , Me)

        If intResult% = 0 Then
            If m_intAuthState = AUTH_NONE Then      ' îFèÿíÜÇ…
                m_intAuthState = AUTH_NOW
            End If
        Else
            Call m_frmPassIn_AuthTerminate(PASS_AUTH_NG)
        End If
    End If
    
    Call CenterMovetoForm(Me)
    Me.Top = m_Screen.sngHeight - Me.Height - frmSystemMenu.Height
    
    timMain.Interval = 500
    timMain.Enabled = True

End Sub
'----------------------------------------------------------------------------

Private Sub m_frmPassIn_AuthTerminate(intResult As PasswordAuthResultConst)

    'ÉnÉìÉhÉãÇÃäJï˙
    Call Password.ReleasePassInHandle(m_hPassIn)
    Set m_frmPassIn = Nothing

    Me.Enabled = True

    Select Case intResult
        Case PASS_AUTH_NG
            m_intAuthState = AUTH_NONE
            'èIóπÇ∑ÇÈ
            Unload Me
            Exit Sub
        Case PASS_AUTH_OK
            m_intAuthState = AUTH_FINISHED
    
        Case PASS_AUTH_SUPERUSER
            m_intAuthState = AUTH_FINISHED

    End Select

End Sub
'----------------------------------------------------------------------------

Private Sub ExitButton_Click()

    ' èIóπ
    timMain.Enabled = False
    Unload Me

End Sub

Private Sub cmbSelect_Click()
    
    Call zsubInitBitButton
    Call timMain_Timer

End Sub

Private Sub cmdBit_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    
    ' ëÄçÏå†å¿Ç™Ç†ÇÈÇ©îªíËÇ∑ÇÈ
    If CheckExecutable(DEFP_MY_PWFUNCNO2) <> True Then
        Exit Sub
    End If

    If Not fncEnableManualOperation() Then
        Exit Sub
    End If
    Call setBitButton(Index, True)

End Sub

Private Sub cmdBit_KeyUp(Index As Integer, KeyCode As Integer, Shift As Integer)

    Call setBitButton(Index, False)

End Sub

Private Sub cmdBit_MouseDown(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)

    ' ëÄçÏå†å¿Ç™Ç†ÇÈÇ©îªíËÇ∑ÇÈ
    If CheckExecutable(DEFP_MY_PWFUNCNO2) <> True Then
        Exit Sub
    End If
    
    If Not fncEnableManualOperation() Then
        Exit Sub
    End If
    
    Call setBitButton(Index, True)

    ' ÉIÉyÉåÅ[É^ëÄçÏÉCÉxÉìÉgïÒçê
    Call SetHostEvent_OperatorCmd(E_OperatorCmd.ManualTool_OP)

End Sub

Private Sub cmdBit_MouseUp(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)

    Call setBitButton(Index, False)

End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)

    Call OperationKeyPanelService(KeyCode%, Shift%)

End Sub
'----------------------------------------------------------------------------

Private Sub Form_Load()
    Dim intLp       As Integer
        
    For intLp% = 0 To 15
        cmdBit(intLp%).Caption = ""
    Next intLp%

    ExitButton.Picture = LoadPicture(ToolBerBmpData(eTBR_ExitSub).strFilename)
    ExitButton.ToolTipText = ToolBerBmpData(eTBR_ExitSub).strText

    ' INIÃß≤ŸÇ©ÇÁÉeÉLÉXÉgÉfÅ[É^Çì«Ç›çûÇﬁ
    Call fncGetManualOpeTextFileData
    
    m_intTabCount% = 0
    Me.tabManualOpe.Tabs = m_intTabMax%
    For intLp% = 1 To m_intTabMax%
        If typManualOpeTextType(intLp%).blnTabVisible Then
            m_intTabCount% = m_intTabCount% + 1
            Me.tabManualOpe.TabCaption(intLp% - 1) = typManualOpeTextType(intLp%).strName
        Else
            Me.tabManualOpe.TabVisible(intLp% - 1) = False
        End If
    Next intLp%
    Me.tabManualOpe.TabsPerRow = m_intTabCount% / 2 + m_intTabCount% Mod 2
    Call zsubInitBitButton

    ' îFèÿÇ‹Çæ
    m_intAuthState = AUTH_NONE
End Sub

Private Sub zsubInitBitButton()
    
    Dim intLp               As Integer
    Dim strCaption          As String
    
    m_intSelectNo% = tabManualOpe.Tab + 1
    For intLp% = 0 To 15
        strCaption$ = typManualOpeTextType(m_intSelectNo%).strBitText(intLp%)
        cmdBit(intLp%).Caption = strCaption$
        If (strCaption$ = "") Or (Left$(strCaption$, 1) = "@") Then
            cmdBit(intLp%).Enabled = False
        Else
            cmdBit(intLp%).Enabled = True
        End If
    Next intLp%

End Sub

Private Sub zsubEnableBitButton(ByVal blnEnable As Boolean)
    
    Dim intLp               As Integer
    Dim strCaption          As String
    
    m_intSelectNo% = tabManualOpe.Tab + 1
    For intLp% = 0 To 15
        strCaption$ = typManualOpeTextType(m_intSelectNo%).strBitText(intLp%)
        If strCaption$ = "" Or (Left$(strCaption$, 1) = "@") Then
            cmdBit(intLp%).Enabled = False
        Else
            cmdBit(intLp%).Enabled = blnEnable
        End If
    Next intLp%

End Sub

Private Sub getBitButton()
    
    Dim intLp               As Integer
    Dim lngPLC_Addr         As Long
    Dim intWord             As Integer
    
    m_intSelectNo% = tabManualOpe.Tab + 1
    lngPLC_Addr& = DEFP_PLC_TOPADDRESS + m_intSelectNo% - 1
    intWord% = fncGetMelsecData_Word(lngPLC_Addr&, , enumMelsecDevice.emdDeviceW&)
    For intLp% = 0 To 15
        If BitGet(intWord%, intLp%) Then
            cmdBit(intLp%).BackColor = vbYellow
        Else
            cmdBit(intLp%).BackColor = vbButtonFace
        End If
    Next intLp%

End Sub

Private Sub setBitButton(ByVal intBitNo As Integer, ByVal blnON As Boolean)
    
    Dim lngPC_Addr          As Long
    Dim lngDWord            As Long
    
    Dim strComMsg           As String
    Dim lngReadCount        As Long
    Dim intBit              As Integer
    Dim intWord             As Integer
    Dim Iret                As Integer
    Dim strButtonName       As String
    
    m_intSelectNo% = tabManualOpe.Tab + 1
    lngPC_Addr& = DEFP_PC_TOPADDRESS + m_intSelectNo% - 1
    intBit% = BitOn(0, intBitNo%)

    strComMsg$ = "ManualOpeWrite"
    lngReadCount& = 1
    
    intWord% = fncGetMelsecData_Word(lngPC_Addr&, , enumMelsecDevice.emdDeviceW&)
    If blnON Then
        ' Bit ON
        intWord% = intWord% Or (intBit%)
    Else
        ' Bit OFF
        intWord% = intWord% And (Not (intBit%))
    End If
    Call subSetMelsecData_Word(lngPC_Addr&, intWord%, enumMelsecDevice.emdDeviceW&)
    Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&, enumMelsecDevice.emdDeviceW&)

    If blnON Then
        ' Bit ONÇÃÇ›OpeLogÇèëÇ´çûÇﬁ
        strButtonName$ = cmdBit(intBitNo%).Caption & "(W" & Hex$(lngPC_Addr&) & "." & Hex$(intBitNo%) & ")"
                       
        Iret% = fncWriteOpLog("MANUAL OPERATION", "MANUAL OPERATION", _
                              strButtonName$, strButtonName$, "0", _
                              GetCurrentLoginUserName$, intNowBilingalFlag%)
                              
                              
    End If
End Sub

' INIÃß≤ŸÇ©ÇÁÉeÉLÉXÉgÉfÅ[É^Çì«Ç›çûÇﬁ
Public Function fncGetManualOpeTextFileData() As Integer

    Dim intLp1          As Integer
    Dim intLp2          As Integer
    Dim strWork         As String
    Dim strTextFile     As String
    Dim strSection      As String
    Dim strEntry        As String

    Err.Clear: On Error Resume Next

    ' *** ïœêîèâä˙âªèàóù
    Erase typManualOpeTextType()

    ' Text Inifileñº éÊìæ
    strTextFile$ = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_LIST1_DIR$ & DEFP_MANUOPE_FILE$

    m_intTabMax% = 0
    strSection$ = "[MANUAL_OPE]"
    strEntry$ = "DATA_MAX"
    strWork$ = Trim$(GetIniFileEntry$(strTextFile$, strSection$, strEntry$))
    If (DegitCheck%(strWork$) = 1) Then
        m_intTabMax% = CInt(strWork$)
    End If
    If (m_intTabMax% > 0) Then
        ReDim typManualOpeTextType(1 To m_intTabMax%) As ManualOpeTextType
        For intLp1% = 1 To m_intTabMax%
            strSection$ = "[DATA" & Format$(intLp1%, "00") & "]"
            
            strEntry$ = "NAME"
            strWork$ = Trim$(GetIniFileEntry$(strTextFile$, strSection$, strEntry$))
            typManualOpeTextType(intLp1%).strName$ = strWork$
            
            strEntry$ = "VISIBLE"
            strWork$ = Trim$(GetIniFileEntry$(strTextFile$, strSection$, strEntry$))
            typManualOpeTextType(intLp1%).blnTabVisible = strWork$ = "1"

            For intLp2% = 0 To 15
                strEntry$ = "TEXT" & Format$(intLp2%, "00")
                strWork$ = Trim$(GetIniFileEntry$(strTextFile$, strSection$, strEntry$))
                typManualOpeTextType(intLp1%).strBitText$(intLp2%) = strWork$
            Next intLp2%
        Next intLp1%
    End If

L_fncGetEQParaTextFileData_Exit:

    fncGetManualOpeTextFileData = m_intTabMax%

End Function
'----------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ä÷êîñºÅFzsubErrLog
' ã@  î\ÅF”ºﬁ≠∞ŸêÍóp¥◊∞€∏ﬁ◊Ø ﬂ∞ä÷êî
' à¯  êîÅFString  : €∏ﬁï∂éöóÒ(”ºﬁ≠∞Ÿñº)
' Å@  Å@ÅFBoolean : ¥◊∞ópÃ◊∏ﬁ
' ---------------------------------------------------------------------------
Private Sub zsubErrLog(ByVal strModName As String, _
                       ByVal lngErrNum As Long, _
                       ByVal strErrSrc As String, _
                       ByVal strErrDesc As String)

    Dim strLog  As String
    
    If strModName$ = "" Then Exit Sub          ' ëŒè€√ﬁ∞¿ñ≥Çµ
    
        strLog$ = strModName$ & ": Error Occured "
    
    Call GS_LogError("frmManualOpe." & strLog$, lngErrNum&, strErrSrc$, strErrDesc$)
    
End Sub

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
    
    Call GS_LogEvt("frmManualOpe." & strLog$, blnErr)
    
End Sub

Private Sub tabManualOpe_Click(PreviousTab As Integer)

    Call zsubInitBitButton
    Call timMain_Timer

End Sub

Private Sub timMain_Timer()

    Dim blnEnable   As Boolean
    
    blnEnable = fncEnableManualOperation()
    Call zsubEnableBitButton(blnEnable)
    Call getBitButton

End Sub

