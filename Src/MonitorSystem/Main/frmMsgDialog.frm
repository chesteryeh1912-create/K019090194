VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Begin VB.Form frmMsgDialog 
   BorderStyle     =   3  '¬˘Ωu©T©wπÔ∏‹§Ë∂Ù
   ClientHeight    =   2190
   ClientLeft      =   1725
   ClientTop       =   1755
   ClientWidth     =   5460
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   2  '¶€≠qΩ’¶‚ΩL
   ScaleHeight     =   2190
   ScaleWidth      =   5460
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
      Width           =   5460
      _Version        =   65536
      _ExtentX        =   9631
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
      Begin VB.CommandButton cmdExec 
         Caption         =   "Retry"
         Height          =   915
         Index           =   2
         Left            =   3840
         Style           =   1  'πœ§˘•~∆[
         TabIndex        =   4
         Top             =   1080
         Width           =   1335
      End
      Begin VB.CommandButton cmdExec 
         Caption         =   "Cancel"
         Height          =   915
         Index           =   1
         Left            =   2160
         Style           =   1  'πœ§˘•~∆[
         TabIndex        =   3
         Top             =   1080
         Width           =   1335
      End
      Begin Threed.SSPanel pnlMessage 
         Height          =   975
         Left            =   60
         TabIndex        =   2
         Top             =   60
         Width           =   5295
         _Version        =   65536
         _ExtentX        =   9340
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
         Left            =   300
         Style           =   1  'πœ§˘•~∆[
         TabIndex        =   1
         Top             =   1080
         Width           =   1335
      End
   End
End
Attribute VB_Name = "frmMsgDialog"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'============================================================================
'
'       ÉEÉFÉnÅ[îçó£ëïíu
'
'           [ frmMsgDialog ]
'
'
'
'----------------------------------------------------------------------------
'
'                           First-Revision  2009/01/26
'
'============================================================================
Option Explicit

'============================================================================
' óÒãìå^íËã`
'============================================================================
Public Enum eButtonType
    eBtnOKOnly
    eBtnOKCancel
    eBtnOKCancelRetry
    eBtnYesNo
    eBtnForceCancelRetry
    eBtnOkSend
End Enum

Public Enum eDialogRet      ' ämîF¿ﬁ≤±€∏ﬁÇÃâûìöóÒãìíl
    eRetOK = 0              ' OK
    eRetCancel              ' Cancel
    eRetRetry               ' Retry
End Enum

'============================================================================
' ÉCÉxÉìÉgíËã`
'============================================================================
Public Event ResponseSet(ByVal intResNo As Integer)

'============================================================================
' ïœêîíËã`
'============================================================================
Private m_fUnload           As Boolean
Private m_intButtonCount    As Integer
Private m_strCaption        As String
Private m_strMessage        As String
'----------------------------------------------------------------------------

'ÉLÉÉÉvÉVÉáÉìï∂éöóÒÇéwíËÇµÇ‹Ç∑ÅB
'ÉLÉÉÉvÉVÉáÉìÇ…""ÇéwíËÇµÇΩèÍçáÅAÉLÉÉÉvÉVÉáÉìãyÇ—ÅAÉRÉìÉgÉçÅ[ÉãÉ{ÉbÉNÉXÇÃ
'ï\é¶ÇÕçsÇÌÇÍÇ‹ÇπÇÒÅB
Public Property Let CaptionString(ByVal strCaption As String)

    If Me.Caption = strCaption$ Then Exit Property

    m_strCaption$ = strCaption$

    Me.Caption = UCase$(m_strCaption$)

    'ÉLÉÉÉvÉVÉáÉìÇ™""Ç»ÇÁÅAÉRÉìÉgÉçÅ[ÉãÉ{ÉbÉNÉXÇï\é¶ÇµÇ»Ç¢ÅB
    If Len(Trim$(m_strCaption$)) <= 0 Then
    Else
    End If

End Property
'----------------------------------------------------------------------------

Public Property Get CaptionString() As String

    CaptionString = m_strCaption$

End Property
'----------------------------------------------------------------------------

'ÉÅÉbÉZÅ[ÉWï∂éöóÒÇê›íËÇµÇ‹Ç∑ÅB
Public Property Let MessageString(ByVal strMessage As String)

    If pnlMessage.Caption = strMessage$ Then Exit Property

    m_strMessage$ = strMessage$
    pnlMessage.Caption = m_strMessage$
    pnlMessage.Refresh

End Property
'----------------------------------------------------------------------------

Public Property Get MessageString() As String

    MessageString = m_strMessage$

End Property
'----------------------------------------------------------------------------

'é©ìÆUnloadÇ∑ÇÈÇ©Ç«Ç§Ç©ÇéwíËÇµÇ‹Ç∑ÅB
Public Property Let AutoUnload(ByVal swUnload As Boolean)

    If m_fUnload = swUnload Then Exit Property

    m_fUnload = swUnload

End Property
'----------------------------------------------------------------------------

Public Property Get AutoUnload() As Boolean

    AutoUnload = m_fUnload

End Property
'----------------------------------------------------------------------------

'ÉÅÉbÉZÅ[ÉWÉ{ÉbÉNÉXÇï\é¶Ç∑ÇÈ

Public Sub ShowMessageDialog( _
    Optional ByVal strCaption As String = "", Optional ByVal strMessage As String = "", _
    Optional ByVal intFocusNo As Integer = 0, Optional ByVal eBtnType As eButtonType = eBtnOKCancel, _
    Optional oForm As Form = Nothing)

    If Len(strCaption$) > 0 Then CaptionString = strCaption$
    If Len(strMessage$) > 0 Then MessageString = strMessage$
        
    Call subInitializeButton(eBtnType)
    Call CenterMovetoForm(Me)
'----------------------billy 1215-----------------------------
    Me.Font.Name = "Times New Roman"
    Me.Show , oForm
    
'    'original code
'    If oForm Is Nothing Then
'        Me.Show , frmMonitorMain
'    Else
'        Me.Show , oForm
'    End If
'----------------------billy 1215-----------------------------
    ' ÉtÉHÅ[ÉÄç≈ëOñ ï\é¶
    Call TopSetWindow(Me)
    
    If cmdExec.LBound <= intFocusNo% _
    And intFocusNo% <= cmdExec.UBound _
    And intFocusNo% <= m_intButtonCount% - 1 Then
        ' ÉtÉHÅ[ÉJÉXÇÃê›íË
        cmdExec(intFocusNo%).SetFocus
    Else
        cmdExec(0).SetFocus
    End If

End Sub
'----------------------------------------------------------------------------

'ÉÅÉbÉZÅ[ÉWÉ{ÉbÉNÉXÇîÒï\é¶Ç…Ç∑ÇÈÅB swUnloadÇ™TrueÇÃéûÅAUnloadÇÇ∑ÇÈÅB
'Ç±Ç±Ç≈ÇÃéwíËÇÕÅAAutoUnloadÉvÉçÉpÉeÉBÇ…óDêÊÇµÇ‹Ç∑ÅB
Public Sub HideMessageDialog(Optional ByVal swUnload)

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
'----------------------------------------------------------------------------

Private Sub cmdExec_Click(Index As Integer)

    Dim lngValue As Long
    Dim lngAddr As Long
    

    RaiseEvent ResponseSet(Index)
    
    
'
'        ''' >> martin  20170627
'        '''
'        lngValue& = 0
'        lngAddr& = 2004                 ''' R2004  Transfer Robot
''        Call subSetMelsecData_Word(lngAddr&, lngValue&, enumMelsecDevice.emdDeviceR)
'        strComMsg$ = "test"
'        Iret% = fncPLC_DynamicWrite(strComMsg$, lngAddr&, 1)
'        '''
'        ''' << martin  20170627
        
    
End Sub
'----------------------------------------------------------------------------

Private Sub Form_Initialize()

    m_strCaption$ = ""
    m_strMessage$ = ""
    AutoUnload = True

End Sub
'----------------------------------------------------------------------------

Private Sub Form_Resize()

    'ÉxÅ[ÉXÉpÉlÉãÇíÜâõÇ…à⁄ìÆ
    pnlBase.Move Me.ScaleLeft, Me.ScaleTop, Me.ScaleWidth, Me.ScaleHeight
    
    Select Case m_intButtonCount%
    Case 1
        cmdExec(0).Move (pnlBase.Width - cmdExec(0).Width) \ 2
        cmdExec(1).Visible = False
        cmdExec(2).Visible = False
    Case 2
        cmdExec(1).Visible = True
        cmdExec(0).Move ((pnlBase.Width \ 2) - cmdExec(0).Width) \ 2
        cmdExec(1).Move (((pnlBase.Width \ 2) - cmdExec(1).Width) \ 2) + (pnlBase.Width \ 2)
        cmdExec(2).Visible = False
    Case 3
        cmdExec(1).Visible = True
        cmdExec(2).Visible = True
        cmdExec(0).Move ((pnlBase.Width \ 3) - cmdExec(0).Width) \ 2
        cmdExec(1).Move (((pnlBase.Width \ 3) - cmdExec(1).Width) \ 2) + (pnlBase.Width \ 3)
        cmdExec(2).Move (((pnlBase.Width \ 3) - cmdExec(2).Width) \ 2) + ((pnlBase.Width \ 3) * 2)
    End Select
    
End Sub
'----------------------------------------------------------------------------

' É{É^Éìï\é¶ÇÃèâä˙âª
Private Sub subInitializeButton(ByVal eButton As eButtonType)

    Dim strText     As String
    
    Select Case eButton
    Case eButtonType.eBtnOKOnly
        m_intButtonCount% = 1
        ' É{É^ÉìÇ…BMPÇë„ì¸
        cmdExec(0).Picture = LoadPicture(ToolBerBmpData(eTBR_Ok).strFilename)
        cmdExec(0).ToolTipText = ToolBerBmpData(eTBR_Ok).strText$
        cmdExec(0).Caption = ToolBerBmpData(eTBR_Ok).strKey$
        
    Case eButtonType.eBtnOKCancel
        m_intButtonCount% = 2
        ' É{É^ÉìÇ…BMPÇë„ì¸
        cmdExec(0).Picture = LoadPicture(ToolBerBmpData(eTBR_Ok).strFilename)
        cmdExec(0).ToolTipText = ToolBerBmpData(eTBR_Ok).strText$
        cmdExec(0).Caption = ToolBerBmpData(eTBR_Ok).strKey$
    
        cmdExec(1).Picture = LoadPicture(ToolBerBmpData(eTBR_Cancel).strFilename)
        cmdExec(1).ToolTipText = ToolBerBmpData(eTBR_Cancel).strText$
        cmdExec(1).Caption = ToolBerBmpData(eTBR_Cancel).strKey$
        
    Case eButtonType.eBtnYesNo
        m_intButtonCount% = 2
        ' É{É^ÉìÇ…BMPÇë„ì¸
        cmdExec(0).Picture = LoadPicture(ToolBerBmpData(eTBR_Ok).strFilename)
        cmdExec(0).ToolTipText = "YES"
        cmdExec(0).Caption = "YES"
    
        cmdExec(1).Picture = LoadPicture(ToolBerBmpData(eTBR_Cancel).strFilename)
        cmdExec(1).ToolTipText = "NO"
        cmdExec(1).Caption = "NO"
        
    Case eButtonType.eBtnOKCancelRetry
        m_intButtonCount% = 3
        ' É{É^ÉìÇ…BMPÇë„ì¸
        cmdExec(0).Picture = LoadPicture(ToolBerBmpData(eTBR_Ok).strFilename)
        cmdExec(0).ToolTipText = ToolBerBmpData(eTBR_Ok).strText$
        cmdExec(0).Caption = ToolBerBmpData(eTBR_Ok).strKey$
    
        cmdExec(1).Picture = LoadPicture(ToolBerBmpData(eTBR_Cancel).strFilename)
        cmdExec(1).ToolTipText = ToolBerBmpData(eTBR_Cancel).strText$
        cmdExec(1).Caption = ToolBerBmpData(eTBR_Cancel).strKey$
        
        cmdExec(2).Picture = LoadPicture(ToolBerBmpData(eTBR_Retry).strFilename)
        cmdExec(2).ToolTipText = ToolBerBmpData(eTBR_Retry).strText$
        cmdExec(2).Caption = ToolBerBmpData(eTBR_Retry).strKey$
        
    Case eBtnForceCancelRetry
        m_intButtonCount% = 3
        strText$ = "Force"
        ' É{É^ÉìÇ…BMPÇë„ì¸
        cmdExec(0).Picture = LoadPicture(ToolBerBmpData(eTBR_Ok).strFilename)
        cmdExec(0).ToolTipText = strText$
        cmdExec(0).Caption = strText$
        
        cmdExec(1).Picture = LoadPicture(ToolBerBmpData(eTBR_Abort).strFilename)
        cmdExec(1).ToolTipText = ToolBerBmpData(eTBR_Abort).strText$
        cmdExec(1).Caption = ToolBerBmpData(eTBR_Abort).strKey$
        
        cmdExec(2).Picture = LoadPicture(ToolBerBmpData(eTBR_Retry).strFilename)
        cmdExec(2).ToolTipText = ToolBerBmpData(eTBR_Retry).strText$
        cmdExec(2).Caption = ToolBerBmpData(eTBR_Retry).strKey$
    
    End Select
End Sub
'----------------------------------------------------------------------------
Private Sub tmrTimeOutCounter_Timer()

End Sub
