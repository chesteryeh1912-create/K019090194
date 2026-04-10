VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Begin VB.Form frmMsgBox 
   BorderStyle     =   3  'Âù½u©T©w¹ï¸Ü¤è¶ô
   ClientHeight    =   2190
   ClientLeft      =   1725
   ClientTop       =   1755
   ClientWidth     =   7455
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   2  '¦Û­q½Õ¦â½L
   ScaleHeight     =   2190
   ScaleWidth      =   7455
   ShowInTaskbar   =   0   'False
   Visible         =   0   'False
   Begin VB.Timer tmrTimeOutCounter 
      Left            =   0
      Top             =   0
   End
   Begin Threed.SSPanel pnlBase 
      Height          =   2175
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   7460
      _Version        =   65536
      _ExtentX        =   13159
      _ExtentY        =   3836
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
      BorderWidth     =   2
      BevelInner      =   1
      Font3D          =   2
      Begin Threed.SSPanel pnlMessage 
         Height          =   975
         Left            =   60
         TabIndex        =   2
         Top             =   60
         Width           =   7295
         _Version        =   65536
         _ExtentX        =   12868
         _ExtentY        =   1720
         _StockProps     =   15
         Caption         =   "15165"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   12
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelOuter      =   0
         Font3D          =   1
      End
      Begin VB.CommandButton cmdExec 
         Caption         =   "OK"
         Height          =   915
         Index           =   0
         Left            =   3060
         Style           =   1  '¹Ï¤ù¥~Æ[
         TabIndex        =   1
         Top             =   1080
         Width           =   1335
      End
   End
End
Attribute VB_Name = "frmMsgBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'============================================================================
'
'       ƒEƒFƒn[”—£‘•’u
'
'           [ frmMsgBox ]
'
'
'
'----------------------------------------------------------------------------
'
'                           First-Revision  2008/12/01
'
'============================================================================
Option Explicit

Private m_intInterval       As Integer
Private m_fUnload           As Boolean
Private m_strCaption        As String
Private m_strMessage        As String

'ƒLƒƒƒvƒVƒ‡ƒ“•¶š—ñ‚ğw’è‚µ‚Ü‚·B
'ƒLƒƒƒvƒVƒ‡ƒ“‚É""‚ğw’è‚µ‚½ê‡AƒLƒƒƒvƒVƒ‡ƒ“‹y‚ÑAƒRƒ“ƒgƒ[ƒ‹ƒ{ƒbƒNƒX‚Ì
'•\¦‚Ís‚í‚ê‚Ü‚¹‚ñB
Public Property Let CaptionString(ByVal strCaption As String)

    If Me.Caption = strCaption$ Then Exit Property

    m_strCaption$ = strCaption$

End Property

Public Property Get CaptionString() As String

    CaptionString = m_strCaption$

End Property

'Window‚ª©“®“I•Â‚¶‚é‚Ü‚Å‚ÌŠÔ‚ğw’è‚µ‚Ü‚·B
'0‚Ì‚ÍA©“®“I‚É•Â‚¶‚Ü‚¹‚ñ
Public Property Let CloseTimeOut(ByVal intInterval As Integer)

    If intInterval < 0 Then Exit Property
    m_intInterval% = intInterval
    tmrTimeOutCounter.Interval = m_intInterval%

End Property

Public Property Get CloseTimeOut() As Integer

    CloseTimeOut = m_intInterval%

End Property

'ƒƒbƒZ[ƒW•¶š—ñ‚ğİ’è‚µ‚Ü‚·B
Public Property Let MessageString(ByVal strMessage As String)

    If pnlMessage.Caption = strMessage$ Then Exit Property

    m_strMessage$ = strMessage$
    pnlMessage.Caption = m_strMessage$
    pnlMessage.Refresh

End Property

Public Property Get MessageString() As String

    MessageString = m_strMessage$

End Property

'©“®Unload‚·‚é‚©‚Ç‚¤‚©‚ğw’è‚µ‚Ü‚·B
Public Property Let AutoUnload(ByVal swUnload As Boolean)

    If m_fUnload = swUnload Then Exit Property

    m_fUnload = swUnload

End Property

Public Property Get AutoUnload() As Boolean

    AutoUnload = m_fUnload

End Property

'ƒƒbƒZ[ƒWƒ{ƒbƒNƒX‚ğ•\¦‚·‚é
Public Sub ShowMessageBox(Optional ByVal strCaption As String, _
                          Optional ByVal strMessage As String, _
                          Optional ByVal intCloseInterval As Integer, _
                          Optional oForm As Form = Nothing)

    If Len(strCaption$) > 0 Then CaptionString = strCaption$
    If Len(strMessage$) > 0 Then MessageString = strMessage$
    If intCloseInterval% > 0 Then CloseTimeOut = intCloseInterval%  ' mSec

    Call CenterMovetoForm(Me)
'---------------------------\ 1215--------------------------------
    Me.Font.Name = "Times New Roman"
    Me.Show , frmMonitorMain
    'Me.Show , oForm
    
    
'    'original code
'    If oForm Is Nothing Then
'        Me.Show , frmMonitorMain
'    Else
'        Me.Show , oForm
'    End If
'---------------------------billy 1215--------------------------------
    ' ƒtƒH[?Å‘O–Ê•\¦
    Call TopSetWindow(Me)

    'ƒN?[ƒYƒ^ƒCƒ}[‚ªİ’è‚³‚ê‚Ä‚¢‚é?‚Éƒ^ƒCƒ}[‹N“®
    If m_intInterval% > 0 Then
        tmrTimeOutCounter.Enabled = True
    End If

End Sub

'ƒƒbƒZ[ƒWƒ{ƒbƒNƒX‚ğ”ñ•\¦‚É‚·‚éB swUnload‚ªTrue‚ÌAUnload‚ğ‚·‚éB
'‚±‚±‚Å‚Ìw’è‚ÍAAutoUnloadƒvƒƒpƒeƒB‚É—Dæ‚µ‚Ü‚·B
Public Sub HideMessageBox(Optional ByVal swUnload)

    tmrTimeOutCounter.Enabled = False
    Me.Hide

    If Not IsMissing(swUnload) Then
        If swUnload Then
            Unload Me
        End If
    Else
        If AutoUnload Then
            Unload Me
        End If
    End If

End Sub

Private Sub cmdExec_Click(Index As Integer)

    Dim intAns As Integer

    Select Case Index

        Case 0
            Call HideMessageBox

            'steven 20170808 [warning emo]
            If m_strCaption = "EMO" Then
                intAns% = fncWriteOpLog("EMO Occur", "EMO Occur", "Staubli Robot has Glass", "Staubli Robot has Glass", "0", GetCurrentLoginUserName$, 0)
            End If

    End Select

End Sub

Private Sub Form_Initialize()

    m_strCaption$ = ""
    m_strMessage$ = ""
    m_intInterval% = 3000       '3sec
    AutoUnload = True

End Sub

Private Sub Form_Load()

    ' ƒ{ƒ^ƒ“‚ÉBMP‚ğ‘ã“ü
    cmdExec(0).Picture = LoadPicture(ToolBerBmpData(eTBR_Ok).strFilename)
    cmdExec(0).ToolTipText = ToolBerBmpData(eTBR_Ok).strText$
    cmdExec(0).Caption = ToolBerBmpData(eTBR_Ok).strKey$

End Sub

Private Sub Form_Resize()

    'ƒx[ƒXƒpƒlƒ‹‚ğ’†‰›‚ÉˆÚ“®
    pnlBase.Move Me.ScaleLeft, Me.ScaleTop, Me.ScaleWidth, Me.ScaleHeight

    cmdExec(0).Move (pnlBase.Width - cmdExec(0).Width) \ 2

End Sub

Private Sub tmrTimeOutCounter_Timer()

    Call HideMessageBox

End Sub
