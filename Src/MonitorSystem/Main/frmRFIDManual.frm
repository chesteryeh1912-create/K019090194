VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmRFIDManual 
   BorderStyle     =   1  '³æ½u©T©w
   Caption         =   "RFID MANUAL OPERATION"
   ClientHeight    =   3045
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   5055
   ControlBox      =   0   'False
   Icon            =   "frmRFIDManual.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3045
   ScaleWidth      =   5055
   StartUpPosition =   3  '¨t²Î¹w³]­È
   Tag             =   "RFIDManual"
   Begin VB.Frame Frame1 
      Height          =   8415
      Left            =   0
      TabIndex        =   1
      Top             =   840
      Width           =   5070
      Begin VB.CommandButton CmdExit 
         Caption         =   "EXIT"
         Height          =   615
         Left            =   120
         TabIndex        =   21
         Top             =   240
         Width           =   615
      End
      Begin VB.Frame FraInfoRecv 
         Caption         =   "RFID Information Data Read"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3015
         Left            =   120
         TabIndex        =   11
         Top             =   2220
         Width           =   4815
         Begin VB.CommandButton CmdInfoRead 
            Caption         =   "SEND"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   8.25
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   915
            Left            =   3720
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   31
            Top             =   1980
            Width           =   975
         End
         Begin VB.CommandButton cmdCountUpDown 
            Caption         =   "«"
            Height          =   675
            Index           =   1
            Left            =   2760
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   27
            Top             =   2220
            Width           =   855
         End
         Begin VB.CommandButton cmdCountUpDown 
            Caption         =   "ª"
            Height          =   675
            Index           =   0
            Left            =   1920
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   26
            Top             =   2220
            Width           =   855
         End
         Begin VB.CommandButton cmdUpDown 
            Caption         =   "«"
            Height          =   675
            Index           =   1
            Left            =   1080
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   25
            Top             =   2220
            Width           =   855
         End
         Begin VB.CommandButton cmdUpDown 
            Caption         =   "ª"
            Height          =   675
            Index           =   0
            Left            =   240
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   24
            Top             =   2220
            Width           =   855
         End
         Begin VB.TextBox TxtReadSection 
            Alignment       =   1  '¾a¥k¹ï»ô
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   405
            Left            =   240
            TabIndex        =   16
            Text            =   "3"
            Top             =   1740
            Width           =   390
         End
         Begin VB.TextBox TxtReadSecCount 
            Alignment       =   1  '¾a¥k¹ï»ô
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   405
            Left            =   1980
            TabIndex        =   14
            Text            =   "1"
            Top             =   1740
            Width           =   390
         End
         Begin VB.TextBox TxtInfoRead 
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1215
            Left            =   120
            MultiLine       =   -1  'True
            TabIndex        =   12
            Top             =   240
            Width           =   4575
         End
         Begin MSComCtl2.UpDown UpDown1 
            Height          =   405
            Left            =   2370
            TabIndex        =   13
            Top             =   1740
            Width           =   240
            _ExtentX        =   423
            _ExtentY        =   714
            _Version        =   393216
            Value           =   1
            BuddyControl    =   "TxtReadSecCount"
            BuddyDispid     =   196616
            OrigLeft        =   1800
            OrigTop         =   1080
            OrigRight       =   2055
            OrigBottom      =   1455
            Max             =   15
            Min             =   1
            SyncBuddy       =   -1  'True
            BuddyProperty   =   0
            Enabled         =   -1  'True
         End
         Begin MSComCtl2.UpDown UpdRead 
            Height          =   405
            Left            =   630
            TabIndex        =   15
            Top             =   1740
            Width           =   240
            _ExtentX        =   423
            _ExtentY        =   714
            _Version        =   393216
            Value           =   3
            BuddyControl    =   "TxtReadSection"
            BuddyDispid     =   196615
            OrigLeft        =   1560
            OrigTop         =   1080
            OrigRight       =   1815
            OrigBottom      =   1455
            Max             =   17
            Min             =   3
            SyncBuddy       =   -1  'True
            Wrap            =   -1  'True
            BuddyProperty   =   0
            Enabled         =   -1  'True
         End
         Begin VB.Label Label1 
            Caption         =   "Section"
            Height          =   255
            Left            =   240
            TabIndex        =   18
            Top             =   1500
            Width           =   615
         End
         Begin VB.Label Label4 
            Caption         =   "Section Count"
            Height          =   255
            Left            =   2040
            TabIndex        =   17
            Top             =   1500
            Width           =   1215
         End
      End
      Begin VB.Frame FraInfoSend 
         Caption         =   "RFID Information Data Write"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3015
         Left            =   120
         TabIndex        =   4
         Top             =   5280
         Width           =   4815
         Begin VB.CommandButton CmdInfoWrite 
            Caption         =   "SEND"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   8.25
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   915
            Left            =   3720
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   30
            Top             =   1980
            Width           =   975
         End
         Begin VB.CommandButton cmdUpDown2 
            Caption         =   "«"
            Height          =   675
            Index           =   1
            Left            =   1080
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   29
            Top             =   2220
            Width           =   855
         End
         Begin VB.CommandButton cmdUpDown2 
            Caption         =   "ª"
            Height          =   675
            Index           =   0
            Left            =   240
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   28
            Top             =   2220
            Width           =   855
         End
         Begin VB.TextBox TxtInfoWrite 
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1215
            Left            =   120
            MaxLength       =   136
            MultiLine       =   -1  'True
            TabIndex        =   7
            Top             =   240
            Width           =   4575
         End
         Begin VB.TextBox TxtWriteSeciton 
            Alignment       =   1  '¾a¥k¹ï»ô
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   405
            Left            =   240
            TabIndex        =   6
            Text            =   "1"
            Top             =   1740
            Width           =   390
         End
         Begin MSComCtl2.UpDown UpdWrite 
            Height          =   405
            Left            =   630
            TabIndex        =   5
            Top             =   1740
            Width           =   240
            _ExtentX        =   423
            _ExtentY        =   714
            _Version        =   393216
            Value           =   3
            BuddyControl    =   "TxtWriteSeciton"
            BuddyDispid     =   196624
            OrigLeft        =   720
            OrigTop         =   1560
            OrigRight       =   975
            OrigBottom      =   1935
            Max             =   17
            Min             =   1
            SyncBuddy       =   -1  'True
            Wrap            =   -1  'True
            BuddyProperty   =   0
            Enabled         =   -1  'True
         End
         Begin VB.Label Label2 
            Caption         =   "Section"
            Height          =   255
            Left            =   240
            TabIndex        =   10
            Top             =   1500
            Width           =   855
         End
         Begin VB.Label LblLength 
            Alignment       =   1  '¾a¥k¹ï»ô
            BorderStyle     =   1  '³æ½u©T©w
            Caption         =   "0"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   1080
            TabIndex        =   9
            Top             =   1740
            Width           =   615
         End
         Begin VB.Label Label3 
            Caption         =   "Length"
            Height          =   255
            Left            =   1080
            TabIndex        =   8
            Top             =   1500
            Width           =   855
         End
      End
      Begin VB.Frame FrmFRIDInput 
         Caption         =   "RF ID Input"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1335
         Left            =   5460
         TabIndex        =   2
         Top             =   840
         Width           =   4815
         Begin VB.OptionButton CmdRFIDSend 
            Caption         =   "RECV"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   8.25
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   915
            Left            =   3720
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   23
            TabStop         =   0   'False
            Top             =   240
            Width           =   975
         End
         Begin VB.TextBox TxtIDInput 
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Left            =   120
            MaxLength       =   16
            TabIndex        =   3
            Top             =   480
            Width           =   3375
         End
      End
      Begin VB.Frame FraIDRead 
         Caption         =   "RFID Read"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1335
         Left            =   120
         TabIndex        =   19
         Top             =   840
         Width           =   4815
         Begin VB.CommandButton CmdRFIDRead 
            Caption         =   "RECV"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   8.25
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   915
            Left            =   3720
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   32
            Top             =   240
            Width           =   975
         End
         Begin VB.Label LblIDRead 
            BorderStyle     =   1  '³æ½u©T©w
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   120
            TabIndex        =   20
            Top             =   480
            Width           =   3375
         End
      End
      Begin VB.Label LblLoaderUnloader 
         Alignment       =   2  '¸m¤¤¹ï»ô
         Caption         =   "Label1"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   18
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   120
         TabIndex        =   22
         Top             =   360
         Width           =   4815
      End
   End
   Begin VB.Timer tmrRFIDManualMain 
      Enabled         =   0   'False
      Left            =   720
      Top             =   120
   End
   Begin MSComctlLib.Toolbar tlbMenu 
      Align           =   1  '¹ï»ôªí³æ¤W¤è
      Height          =   615
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   5055
      _ExtentX        =   8916
      _ExtentY        =   1085
      ButtonWidth     =   609
      ButtonHeight    =   926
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
End
Attribute VB_Name = "frmRFIDManual"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'============================================================================
'   Copyright(C) SEFA Technology,Inc.
'
'
'           [ RFID Manual Operation Form ]
'
'           RFID‚Ìè“®‘€ì‚ğs‚¤ƒtƒH[ƒ€
'
'
'============================================================================
Option Explicit

'============================================================================
'   ’è”‚ÌéŒ¾
'============================================================================
' ƒpƒXƒ[ƒhŠÖŒW‚Ìˆ—
Private Const DEFP_MY_PWFUNCNO          As Integer = 381

' Infineon Dresden“Áêd—l
Private Const RFID_SECTION1_MIN         As Integer = 2
Private Const RFID_SECTION1_MAX         As Integer = 17
Private Const RFID_SEC1_COUNT_MIN       As Integer = 2
Private Const RFID_SEC1_COUNT_MAX       As Integer = 16

' Infineon Dresden“Áêd—l
Private Const RFID_SECTION2_MIN         As Integer = 2
Private Const RFID_SECTION2_MAX         As Integer = 17

' ƒƒOƒƒbƒZ[ƒW
Private Const DEF_OPLOG_FUNCTION_NAME_RE_ENG   As String = "RFID TAG READ REQ. "
Private Const DEF_OPLOG_FUNCTION_NAME_WR_ENG   As String = "RFID TAG WRITE REQ. "

Private Const DEF_OPLOG_FUNCTION_NAME_RE_JPN   As String = "RFID TAG READ REQ. "   ''"RFIDƒ^ƒOƒf[ƒ^‘"
Private Const DEF_OPLOG_FUNCTION_NAME_WR_JPN   As String = "RFID TAG WRITE REQ. "    ''''"RFIDƒ^ƒOƒf[ƒ^‘"

'============================================================================
'   —ñ‹“’è”‚ÌéŒ¾
'============================================================================
' ƒ{ƒ^ƒ“”Ô†’è‹`
Private Enum enumCmdNo
    enumRFIDRead = 1                    ' FRID(TagID)“Ç
    enumRFIDSend                        ' RFID(TagID)è“ü—Í‘—M
    enumInfoRead                        ' î•ñæ‚è‚İ
    enumInfoWrite                       ' î•ñ‘‚«‚İ
End Enum

'============================================================================
'   \‘¢‘Ì‚ÌéŒ¾
'============================================================================

'============================================================================
'   ƒIƒuƒWƒFƒNƒgEƒCƒxƒ“ƒgéŒ¾
'============================================================================
' ƒpƒXƒ[ƒh“ü—ÍƒtƒH[ƒ€‚Ö‚ÌQÆ
Private WithEvents m_frmPassIn          As frmPasswordInput
Attribute m_frmPassIn.VB_VarHelpID = -1

'============================================================================
'   •Ï”éŒ¾
'============================================================================
Private blnCenter                       As Boolean      ' formƒZƒ“ƒ^ƒŠƒ“ƒO‹L‰¯

Private m_hPassIn                       As Integer
Private m_intAuthState                  As Integer      ' ”FØó‘Ôi0:‚Ü‚¾ 1:”FØ’† 2:”FØÏ‚İ)

Private m_intCmdNo                      As Integer      ' ”FØˆ—‚Ì‘O‚É‰Ÿ‚³‚ê‚½ƒ{ƒ^ƒ“”Ô†

' ‘—óM—pData & StackNo & Status
' “ÇA‘‚İ‚Ì’ÊM‚ÍA“¯‚É‚Ís‚í‚È‚¢d—l
' 2‚ª‚Â‚¢‚Ä‚¢‚é•¨‚ÍƒRƒ}ƒ“ƒh‚ª‚Q‰ñ‚É•ª‚©‚ê‚éê‡‚Éd—l
' TAG‚Í17Page‚ ‚é‚ªA“Ç‚İ‘‚«‚Í1‰ñ‚É‚Â‚«Å‘å16Page‚µ‚©‚Å‚«‚È‚¢ˆ×
' Œ»ó17PageˆÈã‘Î‰‚·‚é•K—v‚ª‚ ‚é‚Ì‚Í‘‚İ‚Ì‚İ
' FRID(TagID)“Ç           Max 2Page
' RFID(TagID)è“ü—Í‘—M     Max 2Page •sg—p
' î•ñæ‚è‚İ              Max 3`17 15Page
' î•ñ‘‚«‚İ              Max 1`17 17Page  Section 1 136•¶š‚Ìê‡‚Ì‚İ
'
Private m_intNowCmdNo                   As Integer      ' Command‚ğ‘—M‚µ‚½í—Ş
Private m_RFIDData()                    As String
Private m_RFIDStack                     As Integer
Private m_eRFIDStatus                   As enumRFIDBufferStatus
Private m_eRFIDErrStatus                As enumRFIDErrorStatus
Private m_RFIDData2()                   As String
Private m_RFIDStack2                    As Integer
Private m_eRFIDStatus2                  As enumRFIDBufferStatus
Private m_eRFIDErrStatus2               As enumRFIDErrorStatus

Private Sub cmdUpDown_Click(Index As Integer)

    Dim intCount        As Integer

    If DegitCheck("0" & Trim$(TxtReadSection.Text)) Then
        intCount% = CInt("0" & Trim$(TxtReadSection.Text))

        Select Case Index
            Case 0
                intCount% = intCount% + 1
            Case 1
                intCount% = intCount% - 1
            Case Else
        End Select

        If RFID_SECTION1_MIN% > intCount% Then
            intCount% = RFID_SECTION1_MIN%
        ElseIf intCount% > RFID_SECTION1_MAX% Then
            intCount% = RFID_SECTION1_MAX%
        End If

    Else
        intCount% = RFID_SECTION1_MIN%
    End If

    TxtReadSection.Text = intCount%

End Sub
' ----------------------------------------------------------------------

Private Sub cmdCountUpDown_Click(Index As Integer)

    Dim intCount        As Integer

    If DegitCheck("0" & Trim$(TxtReadSecCount.Text)) Then
        intCount% = CInt("0" & Trim$(TxtReadSecCount.Text))

        Select Case Index
            Case 0
                intCount% = intCount% + 1
            Case 1
                intCount% = intCount% - 1
            Case Else
        End Select

        If RFID_SEC1_COUNT_MIN% > intCount% Then
            intCount% = RFID_SEC1_COUNT_MIN%
        ElseIf intCount% > RFID_SEC1_COUNT_MAX% Then
            intCount% = RFID_SEC1_COUNT_MAX%
        End If

    Else
        intCount% = RFID_SEC1_COUNT_MIN%
    End If

    TxtReadSecCount.Text = intCount%

End Sub
' ----------------------------------------------------------------------

Private Sub cmdCountUpDown_MouseUp(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
    ' ƒ{ƒ^ƒ“‚Ì’l‚ğFALSE‚Éİ’è
    cmdCountUpDown(Index).Value = False
End Sub
' ----------------------------------------------------------------------

Private Sub cmdUpDown_MouseUp(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
    ' ƒ{ƒ^ƒ“‚Ì’l‚ğFALSE‚Éİ’è
    cmdUpDown(Index).Value = False
End Sub
' ----------------------------------------------------------------------

Private Sub cmdUpDown2_Click(Index As Integer)

    Dim intCount        As Integer

    If DegitCheck("0" & Trim$(TxtWriteSeciton.Text)) Then
        intCount% = CInt("0" & Trim$(TxtWriteSeciton.Text))

        Select Case Index
            Case 0
                intCount% = intCount% + 1
            Case 1
                intCount% = intCount% - 1
            Case Else
        End Select

        If RFID_SECTION2_MIN% > intCount% Then
            intCount% = RFID_SECTION2_MIN%
        ElseIf intCount% > RFID_SECTION2_MAX% Then
            intCount% = RFID_SECTION2_MAX%
        End If

    Else
        intCount% = RFID_SECTION2_MIN%
    End If

    TxtWriteSeciton.Text = intCount%

End Sub
' ----------------------------------------------------------------------

Private Sub CmdInfoRead_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    ' ƒ{ƒ^ƒ“‚Ì’l‚ğFALSE‚Éİ’è
    CmdInfoRead.Value = False
End Sub
' ----------------------------------------------------------------------

Private Sub CmdRFIDRead_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    ' ƒ{ƒ^ƒ“‚Ì’l‚ğFALSE‚Éİ’è
    CmdRFIDRead.Value = False
End Sub
' ----------------------------------------------------------------------

Private Sub CmdInfoWrite_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    ' ƒ{ƒ^ƒ“‚Ì’l‚ğFALSE‚Éİ’è
    CmdInfoWrite.Value = False
End Sub
' ----------------------------------------------------------------------

Private Sub cmdUpDown2_MouseUp(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
    ' ƒ{ƒ^ƒ“‚Ì’l‚ğFALSE‚Éİ’è
    cmdUpDown2(Index).Value = False
End Sub
' ----------------------------------------------------------------------

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)

    If KeyCode = vbKeyEscape Then
        Call CMDExit_Click
    End If

End Sub

' ”FØ
Private Sub m_frmPassIn_AuthTerminate(intResult As PasswordAuthResultConst)

    ' ƒnƒ“ƒhƒ‹‚ÌŠJ•ú
    Call password.ReleasePassInHandle(m_hPassIn)
    Set m_frmPassIn = Nothing

    Select Case intResult
        Case PASS_AUTH_NG
            ' ”FØ¸”s
            m_intAuthState = AUTH_NONE

        Case PASS_AUTH_OK, PASS_AUTH_SUPERUSER
            ' ”FØ¬Œ÷
            m_intAuthState = AUTH_FINISHED

            ' ”FØ‘O‚É‰Ÿ‚µ‚½ƒ{ƒ^ƒ“‚ğÄ“xÀs‚·‚é
            Select Case m_intCmdNo%
            Case enumRFIDRead
                Call CmdRFIDRead_Click
            Case enumRFIDSend
                Call CmdRFIDSend_Click
            Case enumInfoRead
                Call CmdInfoRead_Click
            Case enumInfoWrite
                Call CmdInfoWrite_Click
            End Select

        Case PASS_AUTH_ABORT

    End Select

    Me.Enabled = True

End Sub

' ”FØŠm”F
Private Sub AuthCheck()
    
    Dim intLevel        As Integer
    Dim intResult       As Integer

    If m_intAuthState = AUTH_NONE Then

        ' İ’è’l•ÏX‹–‰Â”»’è
        Me.Enabled = False
        m_hPassIn = GetNewPassInHandle()
        Set m_frmPassIn = GetPassInFormInstance(m_hPassIn)

        intLevel% = GetFunctionPasswordLevel(DEFP_MY_PWFUNCNO%)

        If intLevel% > 0 Then

            intResult% = password.PasswordCheck%(m_hPassIn%, intLevel%, , , , Me)

            If intResult% = 0 Then
                m_intAuthState = AUTH_NOW       ' ”FØ’†‚É
            Else
                Call password.ReleasePassInHandle(m_hPassIn%)
                Set m_frmPassIn = Nothing
                m_intAuthState = AUTH_FINISHED  ' ”FØÏ‚İ‚É
                Me.Enabled = True
            End If
        Else
            Call password.ReleasePassInHandle(m_hPassIn%)
            Set m_frmPassIn = Nothing
            m_intAuthState = AUTH_FINISHED      ' ”FØÏ‚İ‚É
            Me.Enabled = True
        End If

    ElseIf m_intAuthState = AUTH_FINISHED Then

    End If
End Sub

Private Property Get ptyLoaderUnloader() As Integer

    ptyLoaderUnloader = CInt(Right$(Me.Tag, 1))

End Property

Private Property Get ptyLoaderUnloaderString() As String
    ptyLoaderUnloaderString = Me.LblLoaderUnloader
End Property

Private Sub CMDExit_Click()
    
    ' ”FØ‰Šú‰»
    m_intAuthState = AUTH_NONE
    
    Call RFIDFormTreminate(ptyLoaderUnloader)
    
    Unload Me
    
End Sub

' Tag ID—v‹
Private Sub CmdRFIDRead_Click()

    Dim intDevice   As Integer
    Dim blnRet      As Integer
    
    
    If LblLoaderUnloader.Caption = "GUP1" Or LblLoaderUnloader.Caption = "GUP2" Then ' 20200224 allen add
    ' 20200224 allen add ***>
    Select Case LblLoaderUnloader.Caption
        Case "GUP1"
            ReadRFIDReq (1)
            LblIDRead.Caption = NPort_RFID(1) ' 20230309
        Case "GUP2"
            ReadRFIDReq (2)
            LblIDRead.Caption = NPort_RFID(2) ' 20230309
    
    End Select
    ' ***>
Else ' 20200224 allen add
    
 '  20200224 allen mark ***>
    ' ƒ{ƒ^ƒ“”Ô†‚Ì‹L‰¯
    m_intCmdNo = enumRFIDRead

    ' ”FØŠm”F
    Call AuthCheck

    ' ”FØÏ‚İ‚Ìê‡‚Ì‚İˆ—‚·‚é
    If m_intAuthState = AUTH_FINISHED Then

        intDevice% = ptyLoaderUnloader

        ' Infineon Dresden“Áêd—l
        blnRet = fncRFIDRead(intDevice%, m_RFIDStack, &H1)

        If blnRet = True Then

            ' ƒ{ƒ^ƒ“‚ğDisable
            Call ButtonDisable

            ' í—Ş‹L‰¯
            m_intNowCmdNo = enumRFIDRead

            ' ƒ{ƒ^ƒ“‚ğƒRƒ}ƒ“ƒhˆ—’†F
            CmdRFIDRead.BackColor = vbGreen

            ' óMƒf[ƒ^•\¦ƒGƒŠƒAƒNƒŠƒA
            LblIDRead.Caption = ""
            Call fncWriteOpLog(DEF_OPLOG_FUNCTION_NAME_RE_ENG, vbNullString$, _
                        "RFID Tag Data Read Request." & ptyLoaderUnloaderString, _
                        "RFID Tag Data Read Request." & ptyLoaderUnloaderString, "0", _
                        GetCurrentLoginUserName$, intNowBilingalFlag%)



            ' ƒIƒyƒŒ[ƒ^‘€ìƒCƒxƒ“ƒg•ñ
            Call SetHostEvent_OperatorCmd(E_OperatorCmd.ReadCID_OP)

        Else

            Call frmMsgBox.ShowMessageBox("RFID DATA Read Req.", "Read command send error")

        End If
    End If
 ' ***>
 End If ' 20200224 allen add
End Sub

Private Sub CmdRFIDSend_Click()
    
    Dim intDevice   As Integer
    Dim blnRet      As Integer
    Dim lngPage     As Long
    Dim strText     As String
    
    ' ƒ{ƒ^ƒ“”Ô†‚Ì‹L‰¯
    m_intCmdNo = enumRFIDSend

    ' ”FØŠm”F
    Call AuthCheck

    ' ”FØÏ‚İ‚Ìê‡‚Ì‚İˆ—‚·‚é
    If m_intAuthState = AUTH_FINISHED Then

        intDevice% = ptyLoaderUnloader

        ' ƒf[ƒ^ƒTƒCƒYƒ`ƒFƒbƒN
        If (CInt(TxtIDInput) = 0) Then
            Call frmMsgBox.ShowMessageBox("RFID DATA Write Req.", "The abnormalities in data size")
            Exit Sub
        End If
        
        ' 2ƒy[ƒWŒÅ’è‚Å‘‚«‚Ş
        strText = Left(TxtIDInput & Space(16), 16)
        ReDim m_RFIDData(1 To 2)
        m_RFIDData(1) = Left$(strText, 8)
        m_RFIDData(2) = Mid$(strText, 9)
        lngPage = &H3
        
        blnRet = fncRFIDWrite(intDevice%, m_RFIDStack, lngPage, m_RFIDData())

        If blnRet = True Then
            ' ƒ{ƒ^ƒ“‚ğDisable
            Call ButtonDisable
            
            ' í—Ş‹L‰¯
            m_intNowCmdNo = enumRFIDSend
            
            ' ƒ{ƒ^ƒ“‚ğƒRƒ}ƒ“ƒhˆ—’†F
            CmdRFIDSend.BackColor = vbGreen
            Call fncWriteOpLog(DEF_OPLOG_FUNCTION_NAME_WR_ENG, vbNullString$, _
                        "RFID Tag Data Write Request." & ptyLoaderUnloaderString _
                        & " Sec = " & TxtReadSection.Text & " Count = " & TxtReadSecCount.Text, _
                        "RFID Tag Data Write Request." & ptyLoaderUnloaderString _
                        & " Sec = " & TxtReadSection.Text & " Count = " & TxtReadSecCount.Text, "0", _
                        GetCurrentLoginUserName$, intNowBilingalFlag%)
                        
                        
        Else
        
            Call frmMsgBox.ShowMessageBox("RFID DATA Write Req.", "Write command send error")
        
        End If
    End If

End Sub

Private Sub CmdInfoRead_Click()
    
    Dim intDevice   As Integer
    Dim blnRet      As Integer
    Dim lngPage     As Long
    Dim intLoop     As Integer

    ' ƒ{ƒ^ƒ“”Ô†‚Ì‹L‰¯
    m_intCmdNo = enumInfoRead

    ' ”FØŠm”F
    Call AuthCheck

    ' ”FØÏ‚İ‚Ìê‡‚Ì‚İˆ—‚·‚é
    If m_intAuthState = AUTH_FINISHED Then

        intDevice% = ptyLoaderUnloader

        ' ƒf[ƒ^ƒTƒCƒYƒ`ƒFƒbƒN
        If (CInt(TxtReadSection.Text) + CInt(TxtReadSecCount.Text) - 1) > 17 Then
            Call frmMsgBox.ShowMessageBox("RFID DATA Read Req.", "The abnormalities in Section Count")
            Exit Sub
        End If

        ' “Ç‚İ‚ŞPagew’è•”•ª‚ğì¬
        For intLoop = CInt(TxtReadSection.Text) To (CInt(TxtReadSection.Text) + CInt(TxtReadSecCount.Text) - 1)
            lngPage = LBitOn(lngPage, intLoop - 1)
        Next intLoop

        blnRet = fncRFIDRead(intDevice%, m_RFIDStack, lngPage)
        
        If blnRet = True Then
            
            ' ƒ{ƒ^ƒ“‚ğDisable
            Call ButtonDisable
            
            ' í—Ş‹L‰¯
            m_intNowCmdNo = enumInfoRead
            
            ' ƒ{ƒ^ƒ“‚ğƒRƒ}ƒ“ƒhˆ—’†F
            CmdInfoRead.BackColor = vbGreen
    
            ' óMƒf[ƒ^•\¦ƒGƒŠƒAƒNƒŠƒA
            TxtInfoRead.Text = ""
            Call fncWriteOpLog(DEF_OPLOG_FUNCTION_NAME_RE_ENG, vbNullString$, _
                        "RFID Tag Data Read Request." & ptyLoaderUnloaderString _
                        & " Sec = " & TxtReadSection.Text & " Count = " & TxtReadSecCount.Text, _
                        "RFID Tag Data Read Request." & ptyLoaderUnloaderString _
                        & " Sec = " & TxtReadSection.Text & " Count = " & TxtReadSecCount.Text, "0", _
                        GetCurrentLoginUserName$, intNowBilingalFlag%)
                        
                        
                
            ' ƒIƒyƒŒ[ƒ^‘€ìƒCƒxƒ“ƒg•ñ
            Call SetHostEvent_OperatorCmd(E_OperatorCmd.ReadCIDPage_OP)
            
        Else
        
            Call frmMsgBox.ShowMessageBox("RFID DATA Read Req.", "Read command send error")
        
        End If
    End If

End Sub

Private Sub CmdInfoWrite_Click()
    
    Dim intDevice   As Integer
    Dim blnRet      As Integer
    Dim blnRet2     As Integer
    Dim lngPage     As Long
    Dim lngPage2    As Long
    Dim intPageCnt  As Integer
    Dim strText     As String
    Dim intLoop     As Integer
    Dim intCnt      As Integer
    Dim intCnt2     As Integer

    ' ƒ{ƒ^ƒ“”Ô†‚Ì‹L‰¯
    m_intCmdNo = enumInfoWrite

    ' ”FØŠm”F
    Call AuthCheck

    ' ”FØÏ‚İ‚Ìê‡‚Ì‚İˆ—‚·‚é
    If m_intAuthState = AUTH_FINISHED Then

        intDevice% = ptyLoaderUnloader

        ' ƒf[ƒ^ƒTƒCƒYƒ`ƒFƒbƒN
        If (CInt(LblLength) = 0) Or ((CInt(TxtWriteSeciton.Text) + ((CInt(LblLength) + 7) \ 8) - 1) > 17) Then

            Call frmMsgBox.ShowMessageBox("RFID DATA Write Req.", "The abnormalities in data size")
            Exit Sub
        End If
        
        intPageCnt = (CInt(LblLength) + 7) \ 8

        ' ‘‚İ—p•¶š—ñ
        strText = TxtInfoWrite.Text
        If Len(strText) Mod 8 <> 0 Then
            strText = Left$(strText & Space(8), ((Len(strText) \ 8) + 1) * 8)
        End If
        
        ReDim m_RFIDData(1 To 1)
        ReDim m_RFIDData2(1 To 1)
        ' ‘‚«‚ŞPagew’è•”•ª & Data‚ğì¬
        intCnt = 0
        intCnt2 = 0
        For intLoop = CInt(TxtWriteSeciton.Text) To CInt(TxtWriteSeciton.Text) + intPageCnt - 1
            If intLoop < 17 Then
                lngPage = LBitOn(lngPage, intLoop - 1)
                intCnt = intCnt + 1
                ReDim Preserve m_RFIDData(1 To intCnt)
                m_RFIDData(intCnt) = Mid(strText, ((intCnt - 1) * 8) + 1, 8)
            Else
                lngPage2 = LBitOn(lngPage2, intLoop - 1)
                intCnt2 = intCnt2 + 1
                ReDim Preserve m_RFIDData2(1 To intCnt2)
                m_RFIDData2(intCnt2) = Mid(strText, ((intCnt * 8) + (intCnt2 - 1) * 8) + 1, 8)
            End If
        Next intLoop
            
        blnRet = fncRFIDWrite(intDevice%, m_RFIDStack, lngPage, m_RFIDData())
        
        If lngPage2 <> 0 Then
            blnRet2 = fncRFIDWrite(intDevice%, m_RFIDStack2, lngPage2, m_RFIDData2())
        Else
            m_RFIDStack2 = 0
            blnRet2 = True
        End If
        
        If blnRet = True And blnRet2 = True Then
            
            ' ƒ{ƒ^ƒ“‚ğDisable
            Call ButtonDisable
            
            ' í—Ş‹L‰¯
            m_intNowCmdNo = enumInfoWrite
            
            ' ƒ{ƒ^ƒ“‚ğƒRƒ}ƒ“ƒhˆ—’†F
            CmdInfoWrite.BackColor = vbGreen

            Call fncWriteOpLog(DEF_OPLOG_FUNCTION_NAME_WR_ENG, vbNullString$, _
                        "RFID Tag Data Write Request." & ptyLoaderUnloaderString _
                        & " Sec = " & TxtReadSection.Text & " Count = " & TxtReadSecCount.Text, _
                        "RFID Tag Data Write Request." & ptyLoaderUnloaderString _
                        & " Sec = " & TxtReadSection.Text & " Count = " & TxtReadSecCount.Text, "0", _
                        GetCurrentLoginUserName$, intNowBilingalFlag%)
                        
            ' ƒIƒyƒŒ[ƒ^‘€ìƒCƒxƒ“ƒg•ñ
            Call SetHostEvent_OperatorCmd(E_OperatorCmd.WritePage_OP)
        Else
        
            Call frmMsgBox.ShowMessageBox("RFID DATA Write Req.", "Write command send error")
        
        End If
    End If

End Sub

Private Sub Form_Load()

    ' ƒc[ƒ‹ƒo[‚Ìƒ{ƒ^ƒ“Š„‚è“–‚Ä
    Dim lngArrayIndex()     As Long
    Dim strArrayTag()       As String

    ReDim lngArrayIndex&(1)
    ReDim strArrayTag$(1)

    lngArrayIndex&(0) = eTBR_Separator
    lngArrayIndex&(1) = eTBR_ExitSub

    ' ƒc[ƒ‹ƒo[‰Šú‰»
    Call subToolbarSet(Me.ilsMenu, Me.tlbMenu, lngArrayIndex&, strArrayTag$)

    ' ƒ{ƒ^ƒ“‚ÉBMP‚ğ‘ã“ü
    cmdUpDown(0).Caption = ""
    cmdUpDown(1).Caption = ""
    cmdUpDown(0).Picture = LoadPicture(ToolBerBmpData(eTBR_Up).strFileName)
    cmdUpDown(1).Picture = LoadPicture(ToolBerBmpData(eTBR_Down).strFileName)
    cmdUpDown(0).ToolTipText = ToolBerBmpData(eTBR_Up).strText
    cmdUpDown(1).ToolTipText = ToolBerBmpData(eTBR_Down).strText

    cmdCountUpDown(0).Caption = ""
    cmdCountUpDown(1).Caption = ""
    cmdCountUpDown(0).Picture = LoadPicture(ToolBerBmpData(eTBR_Up).strFileName)
    cmdCountUpDown(1).Picture = LoadPicture(ToolBerBmpData(eTBR_Down).strFileName)
    cmdCountUpDown(0).ToolTipText = ToolBerBmpData(eTBR_Up).strText
    cmdCountUpDown(1).ToolTipText = ToolBerBmpData(eTBR_Down).strText

    cmdUpDown2(0).Caption = ""
    cmdUpDown2(1).Caption = ""
    cmdUpDown2(0).Picture = LoadPicture(ToolBerBmpData(eTBR_Up).strFileName)
    cmdUpDown2(1).Picture = LoadPicture(ToolBerBmpData(eTBR_Down).strFileName)
    cmdUpDown2(0).ToolTipText = ToolBerBmpData(eTBR_Up).strText
    cmdUpDown2(1).ToolTipText = ToolBerBmpData(eTBR_Down).strText

    CmdRFIDRead.Picture = LoadPicture(ToolBerBmpData(eTBR_DataRead).strFileName)
    CmdInfoRead.Picture = LoadPicture(ToolBerBmpData(eTBR_DataRead).strFileName)
    CmdInfoWrite.Picture = LoadPicture(ToolBerBmpData(eTBR_Save).strFileName)
    CmdRFIDSend.Picture = LoadPicture(ToolBerBmpData(eTBR_Send).strFileName)

    CmdRFIDRead.ToolTipText = ToolBerBmpData(eTBR_DataRead).strText
    CmdInfoRead.ToolTipText = ToolBerBmpData(eTBR_DataRead).strText
    CmdInfoWrite.ToolTipText = ToolBerBmpData(eTBR_Save).strText
    CmdRFIDSend.ToolTipText = ToolBerBmpData(eTBR_Send).strText
    CmdRFIDRead.Caption = ToolBerBmpData(eTBR_DataRead).strKey
    CmdInfoRead.Caption = ToolBerBmpData(eTBR_DataRead).strKey
    CmdInfoWrite.Caption = ToolBerBmpData(eTBR_Save).strKey
    CmdRFIDSend.Caption = ToolBerBmpData(eTBR_Send).strKey

    UpdRead.Min = RFID_SEC1_COUNT_MIN%
    UpdRead.Max = RFID_SEC1_COUNT_MAX%
    UpdRead.Value = RFID_SEC1_COUNT_MIN%
    
    UpdWrite.Min = RFID_SECTION2_MIN%
    UpdWrite.Max = RFID_SECTION2_MAX%
    UpdWrite.Value = RFID_SECTION2_MIN%

    ' •s—vƒRƒ“ƒgƒ[ƒ‹‚Ì”ñ•\¦
    If SYS_TOUCH_PANEL_ENABLED Then
        Call subChangeVisibleMenu(False)
    End If

    tmrRFIDManualMain.Interval = 500
    tmrRFIDManualMain.Enabled = True

    ' í‚Éè‘O‚É•\¦
    Call TopSetWindow(Me)

End Sub

Private Function CheckAsciiInput(P_strData As String) As Boolean
    Dim blnResult   As Boolean
    Dim strWork     As String
    Dim intIret     As Integer
    '
    strWork$ = Trim$(P_strData$)
    blnResult = False
    '
    ' 0x20`0x7E‚Ü‚Å‚Ì”ÍˆÍƒ`ƒFƒbƒN
    intIret% = CheckKeyBuff%(strWork$, eCheckKeyParam.CheckKeyOther)
    If Len(strWork$) > 0 And intIret% = 0 Then
        ' 0x20`0x7E‚Ü‚Å‚Ì”ÍˆÍƒ`ƒFƒbƒNOK
        If InStr(strWork$, ",") = 0 Then
            ' "," ƒR[ƒh‚ÍŒ©“–‚½‚ç‚È‚¢
            blnResult = True
        End If
    End If
    '
    CheckAsciiInput = blnResult
    '
End Function
'

Private Sub TxtIDRead_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
    Case Asc("0") To Asc("9")
    Case vbKeyReturn
    Case vbKeyBack
    Case vbKeyClear
    Case vbKeyEnd
    Case vbKeyHome
    Case vbKeyDelete
    Case vbKeyLeft
    Case vbKeyRight
    Case Else
        KeyAscii = 0
    End Select
End Sub

Private Sub tmrRFIDManualMain_Timer()

    Dim intDevice As Integer
    Dim blnRet As Boolean
    Dim blnRet2 As Boolean
    Dim blnErr As Boolean
    Dim blnErr2 As Boolean
    Dim intLoop As Integer
    Dim strData As String

    If m_intNowCmdNo <= 0 Then
        ' Œ»İˆ—’†–³‚µ
        Exit Sub
    End If

    intDevice% = ptyLoaderUnloader

    If m_intNowCmdNo = enumRFIDRead Then
    ' FRID(TagID)“Ç
        blnRet = fncRFIDReadIDGet(intDevice%, m_RFIDStack, blnErr, m_RFIDData(), m_eRFIDStatus, m_eRFIDErrStatus)
        '
        If blnRet = True Then
            For intLoop = LBound(m_RFIDData) To UBound(m_RFIDData)
                strData = strData & m_RFIDData(intLoop)
            Next intLoop
            
            LblIDRead.Caption = strData
            
            ' ƒ{ƒ^ƒ“‚ğ—LŒø‚É‚µˆ—Š®—¹F‚É‚·‚é
            Call ButtonEnable
            CmdRFIDRead.BackColor = vbButtonFace
            m_intNowCmdNo = 0
            '
        ElseIf blnErr = True Then
            Call frmMsgBox.ShowMessageBox("RFID DATA Read Req.", "Reading RFID was failure")
        
            ' ƒ{ƒ^ƒ“‚ğ—LŒø‚É‚µˆ—Š®—¹F‚É‚·‚é
            Call ButtonEnable
            CmdRFIDRead.BackColor = vbButtonFace
            m_intNowCmdNo = 0
            '
        End If
        '
    ElseIf m_intNowCmdNo = enumRFIDSend Then
    ' RFID(TagID)è“ü—Í‘—M
        blnRet = fncRFIDStatusGet(intDevice%, m_RFIDStack, blnErr, m_eRFIDStatus, m_eRFIDErrStatus)
        '
        If blnRet = True Then
            ' ƒ{ƒ^ƒ“‚ğ—LŒø‚É‚µˆ—Š®—¹F‚É‚·‚é
            Call ButtonEnable
            CmdRFIDSend.BackColor = vbButtonFace
            m_intNowCmdNo = 0
            '
        ElseIf blnErr = True Then
            Call frmMsgBox.ShowMessageBox("RFID DATA Write Req.", "Writing RFID was failure")
        
            ' ƒ{ƒ^ƒ“‚ğ—LŒø‚É‚µˆ—Š®—¹F‚É‚·‚é
            Call ButtonEnable
            CmdRFIDSend.BackColor = vbButtonFace
            m_intNowCmdNo = 0
            '
        End If
        '
    ElseIf m_intNowCmdNo = enumInfoRead Then
    ' î•ñæ‚è‚İ
        blnRet = fncRFIDReadIDGet(intDevice%, m_RFIDStack, blnErr, m_RFIDData(), m_eRFIDStatus, m_eRFIDErrStatus)
        '
        If blnRet = True Then
            For intLoop = LBound(m_RFIDData) To UBound(m_RFIDData)
                strData = strData & m_RFIDData(intLoop)
            Next intLoop
            
            TxtInfoRead.Text = strData
            
            ' ƒ{ƒ^ƒ“‚ğ—LŒø‚É‚µˆ—Š®—¹F‚É‚·‚é
            Call ButtonEnable
            CmdInfoRead.BackColor = vbButtonFace
            m_intNowCmdNo = 0
            '
        ElseIf blnErr = True Then
            Call frmMsgBox.ShowMessageBox("RFID DATA Read Req.", "Reading RFID was failure")
        
            ' ƒ{ƒ^ƒ“‚ğ—LŒø‚É‚µˆ—Š®—¹F‚É‚·‚é
            Call ButtonEnable
            CmdInfoRead.BackColor = vbButtonFace
            m_intNowCmdNo = 0
            '
        End If
    ElseIf m_intNowCmdNo = enumInfoWrite Then
    ' î•ñ‘‚«‚İ
        blnRet = fncRFIDStatusGet(intDevice%, m_RFIDStack, blnErr, m_eRFIDStatus, m_eRFIDErrStatus)
        If m_RFIDStack2 <> 0 Then
            blnRet2 = fncRFIDStatusGet(intDevice%, m_RFIDStack2, blnErr2, m_eRFIDStatus2, m_eRFIDErrStatus2)
        Else
            blnRet2 = True
            blnErr2 = False
        End If
        '
        If blnRet = True And blnRet2 = True Then
        
            ' ƒ{ƒ^ƒ“‚ğ—LŒø‚É‚µˆ—Š®—¹F‚É‚·‚é
            Call ButtonEnable
            CmdInfoWrite.BackColor = vbButtonFace
            m_intNowCmdNo = 0
            '
        ElseIf blnErr = True Or blnErr2 = True Then
            Call frmMsgBox.ShowMessageBox("RFID DATA Write Req.", "Writing RFID was failure")
        
            ' ƒ{ƒ^ƒ“‚ğ—LŒø‚É‚µˆ—Š®—¹F‚É‚·‚é
            Call ButtonEnable
            CmdInfoWrite.BackColor = vbButtonFace
            m_intNowCmdNo = 0
            '
        End If
        '
    End If
End Sub

Private Sub TxtInfoRead_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub TxtInfoWrite_Change()
    LblLength.Caption = Len(TxtInfoWrite.Text)
End Sub

Private Sub TxtInfoWrite_DblClick()

    ' ƒtƒH[ƒ€‚ªƒ[ƒh‚³‚ê‚Ä‚¢‚é‚©’²‚×‚é
    If IsLoadForm(dlgKeyBoard) = True Then Unload dlgKeyBoard
    Call InPutKeyBoard(TxtInfoWrite, INPUTFLAG_TXT, 50, , , True, Me)

End Sub

Private Sub TxtReadSecCount_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
    Case Asc("0") To Asc("9")
    Case vbKeyReturn
    Case vbKeyBack
    Case vbKeyClear
    Case vbKeyEnd
    Case vbKeyHome
    Case vbKeyDelete
    Case vbKeyLeft
    Case vbKeyRight
    Case Else
        KeyAscii = 0
    End Select
End Sub

Private Sub TxtReadSection_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
    Case Asc("0") To Asc("9")
    Case vbKeyReturn
    Case vbKeyBack
    Case vbKeyClear
    Case vbKeyEnd
    Case vbKeyHome
    Case vbKeyDelete
    Case vbKeyLeft
    Case vbKeyRight
    Case Else
        KeyAscii = 0
    End Select
End Sub

Private Sub TxtWriteSeciton_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
    Case Asc("0") To Asc("9")
    Case vbKeyReturn
    Case vbKeyBack
    Case vbKeyClear
    Case vbKeyEnd
    Case vbKeyHome
    Case vbKeyDelete
    Case vbKeyLeft
    Case vbKeyRight
    Case Else
        KeyAscii = 0
    End Select
End Sub

Public Sub ButtonEnable()
    CmdRFIDRead.Enabled = True
    CmdInfoRead.Enabled = True
    CmdInfoWrite.Enabled = True
End Sub

Public Sub ButtonDisable()
    CmdRFIDRead.Enabled = False
    CmdInfoRead.Enabled = False
    CmdInfoWrite.Enabled = False
End Sub

' ƒƒjƒ…[‚Ì•\¦Ø‘Ö
Private Sub subChangeVisibleMenu(ByVal blnVisible As Boolean)

    ' ƒRƒ}ƒ“ƒhƒ{ƒ^ƒ“‚Ì•\¦İ’è
    cmdExit.Visible = blnVisible        ' ‚d‚˜‚‰‚”(Exit)

End Sub

' ƒc[ƒ‹ƒo[‚Ìƒ{ƒ^ƒ“Š„‚è“–‚Ä
Private Sub tlbMenu_ButtonClick(ByVal Button As MSComctlLib.Button)

    Select Case Button.Tag
        Case eTBR_ExitSub               ' ‚d‚˜‚‰‚”(Exit)
            Call CMDExit_Click
    End Select

End Sub

