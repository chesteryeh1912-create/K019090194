VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Begin VB.Form frmInformationForm 
   BorderStyle     =   3  '¬˘Ωu©T©wπÔ∏‹§Ë∂Ù
   Caption         =   "INFORMATION"
   ClientHeight    =   3480
   ClientLeft      =   2340
   ClientTop       =   1935
   ClientWidth     =   5760
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form2"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   2  '¶€≠qΩ’¶‚ΩL
   ScaleHeight     =   2401.958
   ScaleMode       =   0  '®œ•Œ™Ã¶€≠q
   ScaleWidth      =   5408.938
   ShowInTaskbar   =   0   'False
   Begin VB.PictureBox LogoPicture 
      Height          =   780
      Left            =   135
      OLEDropMode     =   2  '¶€∞ 
      Picture         =   "Information.frx":0000
      ScaleHeight     =   720
      ScaleWidth      =   3060
      TabIndex        =   7
      TabStop         =   0   'False
      Top             =   2520
      Width           =   3120
   End
   Begin Threed.SSCommand cmdOK 
      Cancel          =   -1  'True
      Height          =   870
      Left            =   4560
      TabIndex        =   2
      Top             =   2520
      Width           =   1125
      _Version        =   65536
      _ExtentX        =   1984
      _ExtentY        =   1535
      _StockProps     =   78
      Caption         =   "&OK"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS PGothic"
         Size            =   9.75
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Font3D          =   3
   End
   Begin Threed.SSPanel lblProductname 
      Height          =   705
      Left            =   810
      TabIndex        =   1
      Top             =   90
      Width           =   4335
      _Version        =   65536
      _ExtentX        =   7646
      _ExtentY        =   1244
      _StockProps     =   15
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS PGothic"
         Size            =   15.76
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelOuter      =   0
      Font3D          =   4
   End
   Begin VB.PictureBox picIcon 
      AutoRedraw      =   -1  'True
      AutoSize        =   -1  'True
      ClipControls    =   0   'False
      Height          =   540
      Left            =   240
      ScaleHeight     =   337.12
      ScaleMode       =   0  '®œ•Œ™Ã¶€≠q
      ScaleWidth      =   337.12
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   120
      Width           =   540
   End
   Begin Threed.SSPanel lblVersion 
      Height          =   435
      Left            =   615
      TabIndex        =   3
      Top             =   870
      Width           =   4785
      _Version        =   65536
      _ExtentX        =   8453
      _ExtentY        =   767
      _StockProps     =   15
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS PGothic"
         Size            =   11.25
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelOuter      =   0
   End
   Begin Threed.SSPanel lblCopyright 
      Height          =   570
      Left            =   1740
      TabIndex        =   4
      Top             =   1785
      Width           =   3165
      _Version        =   65536
      _ExtentX        =   5583
      _ExtentY        =   1005
      _StockProps     =   15
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS PGothic"
         Size            =   9.75
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelOuter      =   0
      Font3D          =   2
   End
   Begin Threed.SSCommand cmdSysInfo 
      Height          =   870
      Left            =   3360
      TabIndex        =   5
      Top             =   2520
      Width           =   1125
      _Version        =   65536
      _ExtentX        =   1984
      _ExtentY        =   1535
      _StockProps     =   78
      Caption         =   "&System"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS PGothic"
         Size            =   9.75
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Font3D          =   3
   End
   Begin Threed.SSPanel lblFileDescription 
      Height          =   345
      Left            =   195
      TabIndex        =   6
      Top             =   1395
      Width           =   5385
      _Version        =   65536
      _ExtentX        =   9499
      _ExtentY        =   609
      _StockProps     =   15
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS PGothic"
         Size            =   9.01
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelOuter      =   0
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00808080&
      BorderStyle     =   6  '§∫πÍΩu
      Index           =   1
      X1              =   70.429
      X2              =   5282.166
      Y1              =   1656.523
      Y2              =   1656.523
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00FFFFFF&
      BorderWidth     =   2
      Index           =   0
      X1              =   56.343
      X2              =   5267.141
      Y1              =   1656.523
      Y2              =   1656.523
   End
End
Attribute VB_Name = "frmInformationForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' =============================================================================
'   Copyright(C) SEFA Technology,Inc.
'
'           frmInformationForm    Information.frm
'
'           è⁄ç◊âÊñ ÉtÉHÅ[ÉÄ
'
' =============================================================================
Option Explicit

Private Const MDEF_BILINGUAL_JAPAN          As Integer = 1
Private Const MDEF_BILINGUAL_ENGLISH        As Integer = 0

Private Const MDEF_FONTNAME_JAPAN           As String = "Courier New"   ''''  "ÇlÇr ÇoÉSÉVÉbÉN"
Private Const MDEF_FONTNAME_ENGLISH         As String = "Courier New"

' ⁄ºﬁΩƒÿ ∑∞ æ∑≠ÿ√® µÃﬂºÆ›...
Private Const READ_CONTROL                  As Long = &H20000
Private Const KEY_QUERY_VALUE               As Long = &H1
Private Const KEY_SET_VALUE                 As Long = &H2
Private Const KEY_CREATE_SUB_KEY            As Long = &H4
Private Const KEY_ENUMERATE_SUB_KEYS        As Long = &H8
Private Const KEY_NOTIFY                    As Long = &H10
Private Const KEY_CREATE_LINK               As Long = &H20
Private Const KEY_ALL_ACCESS                As Long = _
                        KEY_QUERY_VALUE + KEY_SET_VALUE + _
                        KEY_CREATE_SUB_KEY + KEY_ENUMERATE_SUB_KEYS + _
                        KEY_NOTIFY + KEY_CREATE_LINK + READ_CONTROL

' ⁄ºﬁΩƒÿ ∑∞ ROOT å^...
Private Const HKEY_LOCAL_MACHINE            As Long = &H80000002
Private Const ERROR_SUCCESS                 As Long = 0
Private Const REG_SZ                        As Long = 1         ' Unicode Null ï∂éöÇ≈èIÇÌÇÈï∂éöóÒ
Private Const REG_DWORD                     As Long = 4         ' 32 ÀﬁØƒêîíl

Private Const gREGKEYSYSINFOLOC             As String = "SOFTWARE\Microsoft\Shared Tools Location"
Private Const gREGVALSYSINFOLOC             As String = "MSINFO"

Private Const gREGKEYSYSINFO                As String = "SOFTWARE\Microsoft\Shared Tools\MSINFO"
Private Const gREGVALSYSINFO                As String = "PATH"
'
' OKÉLÅ[Ç≈ äeéÌÉLÅ[ëÄçÏÇ çsÇ»Ç¡ÇΩÉCÉxÉìÉgí ím
Public Event InfoOkKeyEvent(ByVal intKeyCode As Integer, ByVal intShift As Integer)

' è⁄ç◊èIóπÉCÉxÉìÉg
Public Event InfoExitEvent()
'------------------------------------------------------------------------------

Private Sub cmdOK_KeyDown(KeyCode As Integer, Shift As Integer)
    '
    ' OK KeyÇ≈ ÉLÅ[Ç™âüÇ≥ÇÍÇΩéñÇ í ím
    RaiseEvent InfoOkKeyEvent(KeyCode%, Shift%)
    '
End Sub
'------------------------------------------------------------------------------

Private Sub cmdSysInfo_Click()

    Call StartSysInfo

End Sub
'------------------------------------------------------------------------------

Private Sub cmdOK_Click()
    '
    ' Exit Çí ím
    RaiseEvent InfoExitEvent
    ' í ímå„ Unload
    Unload Me
    '
End Sub
'------------------------------------------------------------------------------

Private Sub Form_Load()

    Dim intBilingFlag   As Integer
    Dim strIconFile     As String

    Err.Clear: On Local Error Resume Next

    intBilingFlag% = ptyInformationBilingal
    strIconFile$ = ptyInformationIcon

    If intBilingFlag% = MDEF_BILINGUAL_JAPAN% Then
        ' ì˙ñ{åÍ
        lblProductname.Font = MDEF_FONTNAME_JAPAN$
        lblFileDescription.Font = MDEF_FONTNAME_JAPAN$
        lblVersion.Font = MDEF_FONTNAME_JAPAN$
        lblCopyright.Font = MDEF_FONTNAME_JAPAN$

        ' FormÇÃÉ^ÉCÉgÉã
        Me.Caption = App.ProductName
        ' É\ÉtÉgñº
        lblProductname.Caption = App.ProductName
        ' ÉCÉìÉtÉHÉÅÅ[ÉVÉáÉì
        lblFileDescription.Caption = App.FileDescription
        ' ÉoÅ[ÉWÉáÉìï\é¶
        lblVersion.Caption = "ÉoÅ[ÉWÉáÉì" & _
            " - " & App.Major & "." & App.Minor & "." & App.Revision
        ' íòçÏå†ï\é¶
        lblCopyright.Caption = App.LegalCopyright

        ' OK Button
        cmdOK.Caption = "OK"
        ' System Button
        cmdSysInfo.Caption = "System"
    Else
        ' âpåÍ
        lblProductname.Font.Name = MDEF_FONTNAME_ENGLISH$
        lblProductname.Font.Size = lblProductname.Font.Size - 1
        lblFileDescription.Font.Name = MDEF_FONTNAME_ENGLISH$
        lblVersion.Font.Name = MDEF_FONTNAME_ENGLISH$
        lblCopyright.Font.Name = MDEF_FONTNAME_ENGLISH$
        lblCopyright.Font.Size = lblCopyright.Font.Size - 1

        ' FormÇÃÉ^ÉCÉgÉã
        Me.Caption = " ABOUT " & UCase(App.ProductName)
        ' É\ÉtÉgñº
        lblProductname.Caption = App.ProductName
        ' ÉCÉìÉtÉHÉÅÅ[ÉVÉáÉì
        lblFileDescription.Caption = App.FileDescription
'<--- del. 2018/10/23 J.Hsieh --->
        'lblVersion.Caption = "Version" & _
        '    " - " & App.Major & "." & App.Minor & "." & App.Revision & Chr(13) & _
        '    "Applicable SECS Manual version 3.02"
        ' Version
        lblVersion.Caption = "Version" & " - " & App.Major & "." & App.Minor & "." & g_strSoftRevDate & Chr(13) & _
                             "Applicable SECS Manual version 3.02"              ' Chr(13) = Newline character
        
        ' íòçÏå†ï\é¶
        lblCopyright.Caption = App.LegalCopyright

        ' OK Button
        cmdOK.Caption = "OK"
        ' System Button
        cmdSysInfo.Caption = "System"
    End If

    Set picIcon.Picture = LoadPicture(strIconFile$)

    ' ÉsÉNÉ`ÉÉÅ[ÇÃÉçÅ[Éh
    cmdSysInfo.Picture = LoadPicture(ToolBerBmpData(eTBR_SYSTEMMENU).strFileName)
    cmdOK.Picture = LoadPicture(ToolBerBmpData(eTBR_Ok).strFileName)
    cmdSysInfo.ToolTipText = ToolBerBmpData(eTBR_SYSTEMMENU).strText$
    cmdOK.ToolTipText = ToolBerBmpData(eTBR_Ok).strText$

    ' ÉVÉXÉeÉÄèÓïÒÇÃï\é¶
    If Not DebugCheck() Then
        cmdSysInfo.Visible = False
    End If

    ' Ã´∞—à íuê›íË
    Call CenterMovetoForm(Me)

End Sub
'------------------------------------------------------------------------------

Private Sub Form_Unload(Cancel As Integer)

    Set picIcon = Nothing

End Sub
'------------------------------------------------------------------------------

Public Sub StartSysInfo()

    On Error GoTo SysInfoErr

    Dim SysInfoPath As String

    ' ⁄ºﬁΩƒÿÇ©ÇÁºΩ√—èÓïÒÃﬂ€∏ﬁ◊—ÇÃ ﬂΩ\ñºëOÇéÊìæÇµÇ‹Ç∑...
    If GetKeyValue(HKEY_LOCAL_MACHINE, gREGKEYSYSINFO, gREGVALSYSINFO, SysInfoPath) Then
    ' ⁄ºﬁΩƒÿÇ©ÇÁºΩ√—èÓïÒÃﬂ€∏ﬁ◊—ÇÃ ﬂΩñºÇÃÇ›ÇéÊìæÇµÇ‹Ç∑...
    ElseIf GetKeyValue(HKEY_LOCAL_MACHINE, gREGKEYSYSINFOLOC, gREGVALSYSINFOLOC, SysInfoPath) Then
        ' ä˘Ç…ë∂ç›Ç∑ÇÈÇÕÇ∏ÇÃ 32 ÀﬁØƒ  ﬁ∞ºﬁÆ›ÇÃÃß≤ŸÇämîFÇµÇ‹Ç∑ÅB
        If (Dir$(SysInfoPath & "\MSINFO32.EXE") <> "") Then
            SysInfoPath = SysInfoPath & "\MSINFO32.EXE"
        ' ¥◊∞ - Ãß≤ŸÇ™å©Ç¬Ç©ÇËÇ‹ÇπÇÒ...
        Else
            GoTo SysInfoErr
        End If
    ' ¥◊∞ - ⁄ºﬁΩƒÿ ¥›ƒÿÇ™å©Ç¬Ç©ÇËÇ‹ÇπÇÒ...
    Else
        GoTo SysInfoErr
    End If

    Call Shell(SysInfoPath, vbNormalFocus)

    Exit Sub

SysInfoErr:
    ' é~ÇﬂÇΩÇ≠Ç»Ç¢ÇÃÇ≈Ç»Ç…Ç‡ÇµÇ»Ç¢
    MsgBox "åªéûì_Ç≈ÇÕºΩ√—èÓïÒÇégópÇ≈Ç´Ç‹ÇπÇÒ", vbOKOnly
End Sub
'------------------------------------------------------------------------------

Public Function GetKeyValue(KeyRoot As Long, KeyName As String, SubKeyRef As String, ByRef KeyVal As String) As Boolean

    Dim i As Long                                           ' Ÿ∞Ãﬂ ∂≥›¿
    Dim rc As Long                                          ' ñﬂÇËílÇÃ∫∞ƒﬁ
    Dim hKey As Long                                        ' µ∞Ãﬂ›ÇµÇΩ⁄ºﬁΩƒÿ ∑∞ÇÃ ›ƒﬁŸ
    Dim KeyValType As Long                                  ' ⁄ºﬁΩƒÿ ∑∞ÇÃ√ﬁ∞¿å^
    Dim tmpVal As String                                    ' ⁄ºﬁΩƒÿ ∑∞ílÇÃàÍéûï€ë∂óÃàÊ
    Dim KeyValSize As Long                                  ' ⁄ºﬁΩƒÿ ∑∞ïœêîÇÃª≤Ωﬁ
    '------------------------------------------------------------
    ' Ÿ∞ƒ ∑∞ {HKEY_LOCAL_MACHINE...} Ç…Ç†ÇÈ⁄ºﬁΩƒÿ ∑∞ÇäJÇ´Ç‹Ç∑ÅB
    '------------------------------------------------------------
    rc& = RegOpenKeyEx(KeyRoot&, KeyName$, 0, KEY_ALL_ACCESS&, hKey&) ' ⁄ºﬁΩƒÿ ∑∞ÇäJÇ≠

    If (rc& <> ERROR_SUCCESS&) Then GoTo GetKeyError         '  ›ƒﬁŸ ¥◊∞...

    tmpVal$ = String$(1024, 0)                               ' ïœêîóÃàÊÇÃäÑÇËìñÇƒ
    KeyValSize& = 1024                                       ' ïœêîÇÃª≤ΩﬁÇãLâØ

    '------------------------------------------------------------
    ' ⁄ºﬁΩƒÿ ∑∞ílÇéÊìæÇµÇ‹Ç∑...
    '------------------------------------------------------------
    rc& = RegQueryValueEx(hKey&, SubKeyRef$, 0, _
                         KeyValType&, tmpVal$, KeyValSize&)   ' ∑∞ílÇÃéÊìæ/çÏê¨

    If (rc& <> ERROR_SUCCESS&) Then GoTo GetKeyError          '  ›ƒﬁŸ ¥◊∞

    tmpVal$ = Left$(tmpVal$, InStr(tmpVal$, Chr$(0)) - 1)
    '------------------------------------------------------------
    ' ïœä∑ÇÃÇΩÇﬂÇ…ÅA∑∞ílÇÃå^Çí≤Ç◊Ç‹Ç∑...
    '------------------------------------------------------------
    Select Case KeyValType&                                   ' √ﬁ∞¿å^åüçı...
        Case REG_SZ                                           ' String ⁄ºﬁΩƒÿ ∑∞ √ﬁ∞¿å^
            KeyVal$ = tmpVal$                                 ' String ílÇ∫Àﬂ∞
        Case REG_DWORD                                        ' Double Word ⁄ºﬁΩƒÿ ∑∞ √ﬁ∞¿å^
            For i& = Len(tmpVal$) To 1& Step -1&              ' äeÀﬁØƒÇÃïœä∑
                KeyVal$ = KeyVal$ + Hex$(Asc(Mid$(tmpVal$, i&, 1)))   ' Char Ç≤Ç∆Ç…ílÇçÏê¨
            Next i&
            KeyVal$ = Format$("&h" + KeyVal$)                 ' Double Word Ç String Ç…ïœä∑
    End Select

    GetKeyValue = True                                        ' ê≥èÌèIóπ
    rc = RegCloseKey(hKey&)                                   ' ⁄ºﬁΩƒÿ ∑∞Ç∏€∞Ωﬁ
    Exit Function                                             ' èIóπ

GetKeyError:      ' ¥◊∞î≠ê∂å„ÇÃå„énññ...

    KeyVal$ = vbNullString$                                   ' ñﬂÇËílÇÃílÇãÛï∂éöóÒÇ…ê›íË
    GetKeyValue = False                                       ' àŸèÌèIóπ
    rc = RegCloseKey(hKey&)                                   ' ⁄ºﬁΩƒÿ ∑∞Ç∏€∞Ωﬁ

End Function
'------------------------------------------------------------------------------
