VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Begin VB.Form frmTest 
   BorderStyle     =   3  '¬˘Ωu©T©wπÔ∏‹§Ë∂Ù
   Caption         =   "Test"
   ClientHeight    =   7095
   ClientLeft      =   4425
   ClientTop       =   2100
   ClientWidth     =   9645
   ControlBox      =   0   'False
   ForeColor       =   &H80000008&
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   2  '¶€≠qΩ’¶‚ΩL
   ScaleHeight     =   7095
   ScaleWidth      =   9645
   Tag             =   "TestForm"
   Begin VB.Frame FraPeelTape 
      Caption         =   "[Peel Tape Length]"
      BeginProperty Font 
         Name            =   "∑L≥n•ø∂¬≈È"
         Size            =   12
         Charset         =   136
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1545
      Left            =   2400
      TabIndex        =   19
      Top             =   5400
      Width           =   3495
      Begin VB.CommandButton Command2 
         Caption         =   "Reset"
         BeginProperty Font 
            Name            =   "∑L≥n•ø∂¬≈È"
            Size            =   12
            Charset         =   136
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   915
         Left            =   240
         TabIndex        =   20
         Top             =   360
         Width           =   1335
      End
      Begin VB.Label label6 
         AutoSize        =   -1  'True
         BackStyle       =   0  '≥z©˙
         Caption         =   "M"
         Height          =   255
         Index           =   1
         Left            =   3000
         TabIndex        =   24
         Top             =   480
         Visible         =   0   'False
         Width           =   525
      End
      Begin VB.Label lblPeelCount3 
         Alignment       =   1  'æa•kπÔªÙ
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  '≥ÊΩu©T©w
         Caption         =   "0"
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   12
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1800
         TabIndex        =   22
         Top             =   360
         Width           =   1095
      End
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   4815
      Left            =   90
      TabIndex        =   6
      Top             =   0
      Width           =   9540
      _ExtentX        =   16828
      _ExtentY        =   8493
      _Version        =   393216
      Tab             =   2
      TabHeight       =   882
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS PGothic"
         Size            =   12
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   "QR"
      TabPicture(0)   =   "frmTest.frx":0000
      Tab(0).ControlEnabled=   0   'False
      Tab(0).Control(0)=   "picReader(0)"
      Tab(0).Control(1)=   "CommandQR"
      Tab(0).Control(2)=   "lblImage"
      Tab(0).Control(3)=   "lblCode(0)"
      Tab(0).ControlCount=   4
      TabCaption(1)   =   "WaferID"
      TabPicture(1)   =   "frmTest.frx":001C
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "lblCode(1)"
      Tab(1).Control(1)=   "Label2"
      Tab(1).Control(2)=   "CommandWaferID"
      Tab(1).Control(3)=   "picReader(1)"
      Tab(1).ControlCount=   4
      TabCaption(2)   =   "FrameID"
      TabPicture(2)   =   "frmTest.frx":0038
      Tab(2).ControlEnabled=   -1  'True
      Tab(2).Control(0)=   "lblCode(2)"
      Tab(2).Control(0).Enabled=   0   'False
      Tab(2).Control(1)=   "Label3"
      Tab(2).Control(1).Enabled=   0   'False
      Tab(2).Control(2)=   "CommandFrameID"
      Tab(2).Control(2).Enabled=   0   'False
      Tab(2).Control(3)=   "picReader(2)"
      Tab(2).Control(3).Enabled=   0   'False
      Tab(2).ControlCount=   4
      Begin VB.PictureBox picReader 
         AutoRedraw      =   -1  'True
         BackColor       =   &H00FFFFFF&
         Height          =   2220
         Index           =   2
         Left            =   600
         ScaleHeight     =   144
         ScaleMode       =   3  'π≥Ø¿
         ScaleWidth      =   552
         TabIndex        =   14
         Top             =   1920
         Width           =   8340
      End
      Begin VB.PictureBox picReader 
         AutoRedraw      =   -1  'True
         BackColor       =   &H00FFFFFF&
         Height          =   2220
         Index           =   1
         Left            =   -74400
         ScaleHeight     =   144
         ScaleMode       =   3  'π≥Ø¿
         ScaleWidth      =   552
         TabIndex        =   11
         Top             =   1920
         Width           =   8340
      End
      Begin VB.PictureBox picReader 
         AutoRedraw      =   -1  'True
         BackColor       =   &H00FFFFFF&
         Height          =   2400
         Index           =   0
         Left            =   -72120
         ScaleHeight     =   156
         ScaleMode       =   3  'π≥Ø¿
         ScaleWidth      =   209
         TabIndex        =   10
         Top             =   2040
         Width           =   3200
      End
      Begin Threed.SSCommand CommandQR 
         Height          =   915
         Left            =   -74760
         TabIndex        =   7
         Tag             =   "ProcessEndForm"
         Top             =   720
         Width           =   1335
         _Version        =   65536
         _ExtentX        =   2355
         _ExtentY        =   1614
         _StockProps     =   78
         Caption         =   "Read 1"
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
      Begin Threed.SSCommand CommandWaferID 
         Height          =   915
         Left            =   -74760
         TabIndex        =   12
         Tag             =   "ProcessEndForm"
         Top             =   720
         Width           =   1335
         _Version        =   65536
         _ExtentX        =   2355
         _ExtentY        =   1614
         _StockProps     =   78
         Caption         =   "Read 2"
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
      Begin Threed.SSCommand CommandFrameID 
         Height          =   915
         Left            =   240
         TabIndex        =   15
         Tag             =   "ProcessEndForm"
         Top             =   720
         Width           =   1335
         _Version        =   65536
         _ExtentX        =   2355
         _ExtentY        =   1614
         _StockProps     =   78
         Caption         =   "Read 3"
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
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Image"
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   12
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   4155
         TabIndex        =   18
         Top             =   1620
         Width           =   675
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Image"
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   12
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   -70845
         TabIndex        =   17
         Top             =   1620
         Width           =   675
      End
      Begin VB.Label lblCode 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  '≥ÊΩu©T©w
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   20.25
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Index           =   2
         Left            =   1680
         TabIndex        =   16
         Top             =   840
         Width           =   6000
      End
      Begin VB.Label lblCode 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  '≥ÊΩu©T©w
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   20.25
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Index           =   1
         Left            =   -73320
         TabIndex        =   13
         Top             =   840
         Width           =   6000
      End
      Begin VB.Label lblImage 
         AutoSize        =   -1  'True
         Caption         =   "Image"
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   12
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   -70845
         TabIndex        =   9
         Top             =   1620
         Width           =   675
      End
      Begin VB.Label lblCode 
         Alignment       =   2  '∏m§§πÔªÙ
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  '≥ÊΩu©T©w
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   20.25
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Index           =   0
         Left            =   -73320
         TabIndex        =   8
         Top             =   840
         Width           =   6000
      End
   End
   Begin VB.Timer tmrMain 
      Left            =   0
      Top             =   0
   End
   Begin VB.Frame Frame1 
      Caption         =   "[Peel Count]"
      BeginProperty Font 
         Name            =   "MS PGothic"
         Size            =   12
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1545
      Index           =   2
      Left            =   6045
      TabIndex        =   1
      Top             =   5400
      Width           =   3495
      Begin Threed.SSCommand CommandPeelRESET 
         Height          =   915
         Left            =   240
         TabIndex        =   2
         Tag             =   "ProcessEndForm"
         Top             =   360
         Width           =   1335
         _Version        =   65536
         _ExtentX        =   2355
         _ExtentY        =   1614
         _StockProps     =   78
         Caption         =   "Reset"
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
      Begin VB.Label Label5 
         Caption         =   "[hour]"
         Height          =   255
         Index           =   0
         Left            =   2880
         TabIndex        =   5
         Top             =   480
         Visible         =   0   'False
         Width           =   525
      End
      Begin VB.Label lblPeelCount 
         Alignment       =   1  'æa•kπÔªÙ
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  '≥ÊΩu©T©w
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   12
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1680
         TabIndex        =   3
         Top             =   360
         Width           =   1095
      End
   End
   Begin Threed.SSCommand CommandEXIT 
      Height          =   915
      Left            =   120
      TabIndex        =   4
      Top             =   6000
      Width           =   1335
      _Version        =   65536
      _ExtentX        =   2355
      _ExtentY        =   1614
      _StockProps     =   78
      Caption         =   "EXIT"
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
   Begin Threed.SSPanel MesPanel 
      Height          =   375
      Left            =   120
      TabIndex        =   0
      Top             =   4905
      Width           =   9465
      _Version        =   65536
      _ExtentX        =   16695
      _ExtentY        =   661
      _StockProps     =   15
      ForeColor       =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS PGothic"
         Size            =   12.75
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelWidth      =   2
      BorderWidth     =   0
      BevelOuter      =   1
      Font3D          =   2
      Alignment       =   1
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  '≥z©˙
      Caption         =   "[hour]"
      Height          =   255
      Left            =   0
      TabIndex        =   23
      Top             =   0
      Visible         =   0   'False
      Width           =   525
   End
   Begin VB.Label lblPeelCount2 
      Alignment       =   1  'æa•kπÔªÙ
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  '≥z©˙
      BorderStyle     =   1  '≥ÊΩu©T©w
      BeginProperty Font 
         Name            =   "MS PGothic"
         Size            =   12
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   1
      Left            =   0
      TabIndex        =   21
      Top             =   0
      Width           =   1095
   End
End
Attribute VB_Name = "frmTest"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'============================================================================
'
'       ÉEÉFÉnÅ[îçó£ëïíu
'
'           [ frmCaliblation ]
'
'
'
'----------------------------------------------------------------------------
'
'                           First-Revision  2010/08/25
'
'============================================================================
Option Explicit

Private Const FORM_CAPTION_E        As String = "Test"
Private Const FORM_CAPTION_J        As String = "Test"    '' "ÉeÉXÉg"

Private Const FORM_TITLE_E          As String = "Test"
Private Const FORM_TITLE_J          As String = "Test"    ''  "ÉeÉXÉg"

Private Const FRAM_FLM0_E           As String = "[QR Read]"
Private Const FRAM_FLM0_J           As String = "[QR Read]"   ''   "[QR ÉäÅ[Éh]"

Private Const FRAM_FLM1_E           As String = "[RFID Read]"
Private Const FRAM_FLM1_J           As String = "[RFID Read]"    '''  "[RFID ÉäÅ[Éh]"

Private Const FRAM_FLM2_E           As String = "[Peel Count]"
Private Const FRAM_FLM2_J           As String = "[Peel Count]"    ''  "[ÉsÅ[ÉãÉJÉEÉìÉg]"

Private Const CMD_EXIT_E            As String = "Exit"
Private Const CMD_EXIT_J            As String = "Exit"

Private Const CMD_READ_E            As String = "Read"
Private Const CMD_READ_J            As String = "Read"   ''  "ì«çû"

Private Const CMD_RESET_E           As String = "Reset"
Private Const CMD_RESET_J           As String = "Reset"   ''  "ÉäÉZÉbÉg"

Private Const DEFP_MY_ACCFUNCNO     As Integer = 70

'============================================================================
' ïœêîêÈåæ
'============================================================================
Private WithEvents frmMsgPeelCountClear     As frmMsgDialog
Attribute frmMsgPeelCountClear.VB_VarHelpID = -1

Private m_intCSRReading As Integer  ' RFIDì«Ç›çûÇ›íÜ
Private m_intGCUReading As Integer  ' RFIDì«Ç›çûÇ›íÜ

'<--- ins. 2018/12/20 J.Hsieh--->
Private Sub Command2_Click()

    Call frm3ButtonResetTapeLength.frm3ButtonShowMessage
    
End Sub

Private Sub CommandEXIT_Click()

    ' É^ÉCÉ}Å[èIóπ
    tmrMain.Enabled = False
    ' é©ï™ÇÉAÉìÉçÅ[ÉhÇµÇ‹Ç∑ÅB
    Unload Me

End Sub
'----------------------------------------------------------------------------

' ÉsÅ[ÉãÉJÉEÉìÉ^ÉNÉäÉAämîFÉ_ÉCÉAÉçÉOÇ©ÇÁÇÃÉCÉxÉìÉgéÛêM
Private Sub frmMsgPeelCountClear_ResponseSet(ByVal intResNo As Integer)

    Dim intRet      As Integer
    Dim strMessage  As String
    Dim blnOther    As Boolean

    If intResNo% = eDialogRet.eRetCancel Then
        blnOther = True
    Else
        blnOther = False
    End If
    If CheckExecutable(enumAccountNo.eManualOperation, blnOther, "COUNT_RESET") <> True Then
        Exit Sub
    End If
    ' ÉJÉEÉìÉ^ÉNÉäÉAämîFï\é¶
    Select Case intResNo%
    Case eDialogRet.eRetOK
        If g_intEQMode <> 1 Then
                strMessage$ = "In the present mode, it isn't possible to execute counter reset."
            Call frmMsgBox.ShowMessageBox("Counter Reset", strMessage$, 5000)
        Else
            g_typWriteReq.blnCountResetReq = True

            intRet% = fncWriteOpLog("Counter Reset", _
                                    "ÉJÉEÉìÉ^ÉäÉZÉbÉg", _
                                    "Peeling counter was reset.", _
                                    "Peeling counter was reset.", _
                                    "0", GetCurrentLoginUserName$, intNowBilingalFlag%)



        End If
    Case eDialogRet.eRetCancel
    End Select
    ' ÉÅÉbÉZÅ[ÉWÉ_ÉCÉAÉçÉOÇï¬Ç∂ÇÈ
    Call frmMsgPeelCountClear.HideMessageDialog

End Sub

' ÉsÅ[ÉãÉJÉEÉìÉ^ÉäÉZÉbÉgämîF(ÉÅÉbÉZÅ[ÉWÉ{ÉbÉNÉX)Çï\é¶Ç∑ÇÈ
Public Sub ShowPeelCountResetDialog( _
    Optional ByVal strCaption As String = "", Optional ByVal strMessage As String = "")
    
    Call frmMsgPeelCountClear.ShowMessageDialog(strCaption$, strMessage$, eDialogRet.eRetCancel, eButtonType.eBtnOKCancel)

End Sub
'----------------------------------------------------------------------------

' QRì«çûÇ›
Private Sub CommandQR_Click()

    Dim strMessage   As String

    strMessage = "QR"
    Call subMessage(3, strMessage)

    lblCode(0).Caption = ""
    picReader(0).Picture = LoadPicture("")

    Call DisableButton
    
    g_intTestIOSSReadReq(1) = 1

End Sub


Private Sub CommandWaferID_Click()

    Dim strMessage   As String
    
    strMessage = "Wafer ID"
    Call subMessage(3, strMessage)
    lblCode(1).Caption = ""
    picReader(1).Picture = LoadPicture("")
    
    ' É{É^Éìégópã÷é~
    Call DisableButton
    
    g_intTestIOSSReadReq(2) = 2
    
End Sub

Private Sub CommandFrameID_Click()
    
    Dim strMessage   As String
    
    strMessage = "Frame ID"
    Call subMessage(3, strMessage)
    lblCode(2).Caption = ""
    picReader(2).Picture = LoadPicture("")
    
    ' É{É^Éìégópã÷é~
    Call DisableButton
    
    g_intTestIOSSReadReq(3) = 3
    
End Sub

Private Sub DisableButton()

    CommandQR.Enabled = False
    CommandWaferID.Enabled = False
    CommandFrameID.Enabled = False

End Sub

Public Sub EnableButton()

    CommandQR.Enabled = True
    CommandWaferID.Enabled = True
    CommandFrameID.Enabled = True

End Sub

Private Sub CommandPeelRESET_Click()

    Dim strCaption      As String
    Dim strText         As String

    If g_intEQMode <> 3 Then
            strCaption$ = "Peeling Counter Reset"
            strText$ = "Do you want to reset the peeling counter?"
        Call ShowPeelCountResetDialog(strCaption$, strText$)
    End If

End Sub

Private Sub Form_Unload(Cancel As Integer)

    Set frmMsgPeelCountClear = New frmMsgDialog
    If TypeName(frmMsgPeelCountClear) <> "Nothing" Then
        Set frmMsgPeelCountClear = Nothing
    End If

End Sub

Private Sub tmrMain_Timer()

    Dim blnResult   As Boolean
    Dim intWord     As Integer
    Dim intBit      As Integer
    Dim lngPlcAddr  As Long
    Dim lngWork     As Long
    Dim strMessage  As String

    ' ÉsÅ[ÉãÉeÅ[ÉvÉJÉEÉìÉ^
    lngPlcAddr& = 1540&
    lngWork& = fncGetMelsecData_Word(lngPlcAddr&)
    lblPeelCount.Caption = CStr(lngWork&)
    
'<--- ins. 2018/12/20 J.Hsieh
    Dim strString   As String
    lngPlcAddr& = 1770&
    lngWork& = fncGetMelsecData_Word(lngPlcAddr&)
    If lngWork& < 0 Then
        strString$ = "-" & CStr(Abs(lngWork \ 10)) & "." & CStr(Abs(lngWork Mod 10))
    Else
        strString$ = CStr(Abs(lngWork \ 10)) & "." & CStr(Abs(lngWork Mod 10))
    End If
    frmTest.lblPeelCount3.Caption = strString$
    lngPlcAddr& = lngPlcAddr + 1
' --->
    
    ' “›√≈›Ω”∞ƒﬁíÜ?
    blnResult = CheckExecuteEnabled(DEFP_MY_ACCFUNCNO%)
    If (g_blnDataLink = False) Or (g_intEQMode <> 1) Or (blnResult <> True) Then
        CommandEXIT.Enabled = True
    Else

    End If

End Sub
'----------------------------------------------------------------------------

'
Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)

    Call OperationKeyPanelService(KeyCode%, Shift%)

End Sub
'----------------------------------------------------------------------------

' ÉtÉHÅ[ÉÄÉçÅ[Éh
Private Sub Form_Load()

    ' ÉtÉHÅ[??ä˙âª
    Call subInitForm
    ' ÉtÉHÅ[?à íuê›íË
    Call CenterMovetoForm(Me)
    ' ÉtÉHÅ[?ç≈ëOñ ï\é¶
    Call TopSetWindow(Me)
    Set frmMsgPeelCountClear = New frmMsgDialog

    Call tmrMain_Timer
    tmrMain.Interval = 500
    tmrMain.Enabled = True

End Sub
'----------------------------------------------------------------------------

' ÉtÉHÅ[ÉÄèâä˙âª
Private Sub subInitForm()

    Dim Iret            As Integer
    Dim intLp           As Integer
    Dim strComMsg       As String
    Dim eNo             As eToolFunction

    ' BMP?Å[Éh
    CommandEXIT.Picture = LoadPicture(ToolBerBmpData(eTBR_ExitSub).strFilename)
    CommandQR.Picture = LoadPicture(ToolBerBmpData(eTBR_QRRead).strFilename)
    ' Ins. 2015/11/06 by Y.Tanabe ***>
    CommandWaferID.Picture = LoadPicture(ToolBerBmpData(eTBR_WaferIDRead).strFilename)
    CommandFrameID.Picture = LoadPicture(ToolBerBmpData(eTBR_FrameIDRead).strFilename)
    ' <***
    CommandPeelRESET.Picture = LoadPicture(ToolBerBmpData(eTBR_Zero).strFilename)
    Me.Caption = FORM_CAPTION_E
    CommandEXIT.Caption = CMD_EXIT_E
    CommandQR.Caption = CMD_READ_E
    ' Ins. 2015/11/06 by Y.Tanabe ***>
    CommandWaferID.Caption = CMD_READ_E
    CommandFrameID.Caption = CMD_READ_E
    ' <***
    CommandPeelRESET.Caption = CMD_RESET_E
    Frame1(2).Caption = FRAM_FLM2_E
    CommandEXIT.ToolTipText = CommandEXIT.Caption
    CommandQR.ToolTipText = CommandQR.Caption
    ' Ins. 2015/11/06 by Y.Tanabe ***>
    CommandWaferID.ToolTipText = CommandWaferID.Caption
    CommandFrameID.ToolTipText = CommandFrameID.Caption
    ' <***
    CommandPeelRESET.ToolTipText = CommandPeelRESET.Caption

    SSTab1.TabVisible(0) = True
    ' Ins. 2015/11/06 by Y.Tanabe ***>
    SSTab1.TabVisible(1) = True
    SSTab1.TabVisible(2) = True
    ' <***
    
End Sub
'----------------------------------------------------------------------------

' ÉtÉHÅ[ÉÄÉNÉçÅ[ÉY
Public Sub subWindowClose()

End Sub
'----------------------------------------------------------------------------

Public Sub subMessage(ByVal intMesFlag As Integer, Optional ByVal strMessage = "")

    Dim strMess As String

    'ÉÅÉbÉZÅ[ÉWÇÕâΩÇï\é¶ÅH
    Select Case intMesFlag
    Case 0
        strMess = ""
    Case 1

            strMess = "Read success."
    Case 2

            strMess = "Read fail."
    Case 3

            strMess = "Reading....."
    End Select
    MesPanel.Caption = strMessage & " " & strMess

End Sub
'----------------------------------------------------------------------------
