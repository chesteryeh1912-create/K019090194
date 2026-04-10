VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Begin VB.Form frmCSVSelect 
   BorderStyle     =   3  'Âù½u©T©w¹ï¸Ü¤è¶ô
   Caption         =   "CSV FILE SELECTER"
   ClientHeight    =   3105
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7920
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   3105
   ScaleWidth      =   7920
   ShowInTaskbar   =   0   'False
   Visible         =   0   'False
   Begin VB.TextBox txtFileName 
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   0
      MaxLength       =   100
      TabIndex        =   4
      Top             =   315
      Width           =   3195
   End
   Begin VB.FileListBox filFileList 
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1290
      Left            =   0
      Pattern         =   "*.CSV"
      TabIndex        =   3
      Top             =   840
      Width           =   3210
   End
   Begin VB.DirListBox dirFolderList 
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1740
      Left            =   3330
      TabIndex        =   2
      Top             =   315
      Width           =   3000
   End
   Begin VB.DriveListBox drvDriveList 
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Left            =   3375
      TabIndex        =   1
      Top             =   2595
      Width           =   3060
   End
   Begin Threed.SSCommand cmdExec 
      Cancel          =   -1  'True
      Height          =   915
      Index           =   0
      Left            =   6480
      TabIndex        =   5
      Top             =   1440
      Width           =   1335
      _Version        =   65536
      _ExtentX        =   2355
      _ExtentY        =   1614
      _StockProps     =   78
      Caption         =   "CANCEL"
      ForeColor       =   255
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS PGothic"
         Size            =   12
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Font3D          =   4
   End
   Begin Threed.SSCommand cmdExec 
      Height          =   915
      Index           =   1
      Left            =   6480
      TabIndex        =   0
      Top             =   360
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
      Font3D          =   4
   End
   Begin VB.Label lblTitle 
      BackStyle       =   0  '³z©ú
      Caption         =   "Drive"
      Height          =   225
      Index           =   3
      Left            =   3390
      TabIndex        =   8
      Top             =   2355
      Width           =   1815
   End
   Begin VB.Label lblTitle 
      BackStyle       =   0  '³z©ú
      Caption         =   "Folder"
      Height          =   225
      Index           =   1
      Left            =   3285
      TabIndex        =   7
      Top             =   90
      Width           =   1935
   End
   Begin VB.Label lblTitle 
      BackStyle       =   0  '³z©ú
      Caption         =   "File Name"
      Height          =   225
      Index           =   0
      Left            =   75
      TabIndex        =   6
      Top             =   90
      Width           =   1935
   End
End
Attribute VB_Name = "frmCSVSelect"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' =============================================================================
'   Copyright(C) SEFA Technology,Inc.
'
'       frmCSVSelect    frmCSVSelect.frm
'
'           CSV Fileo—Í File“ü—ÍForm
'
' =============================================================================
Option Explicit

Public Event cmdExec(ByVal intExec As Integer, ByVal strFile As String)     ' intExec = 0:Exit, 1:OK
'------------------------------------------------------------------------------

' Form Load
Private Sub Form_Load()
    '
    If g_typDBUtility.typSystemParam.blnEnglishFlag% = 0 Then
        ' English
        Me.Caption = "CSV FILE SELECTER"
    Else
        ' Japanese
        Me.Caption = "CSVo—Í"
    End If
    
    txtFileName.Text = vbNullString$
    ' ƒ{ƒ^ƒ“‚ÉBMP‚ğ“Ç‚İ‚Ü‚·
    cmdExec(0).Picture = LoadPicture(ToolBerBmpData(eTBR_Cancel).strFileName$)
    cmdExec(1).Picture = LoadPicture(ToolBerBmpData(eTBR_Ok).strFileName$)
    cmdExec(0).ToolTipText = ToolBerBmpData(eTBR_Cancel).strText$
    cmdExec(1).ToolTipText = ToolBerBmpData(eTBR_Ok).strText$
    cmdExec(0).Caption = ToolBerBmpData(eTBR_Cancel).strKey$
    cmdExec(1).Caption = ToolBerBmpData(eTBR_Ok).strKey$
    '
    Me.Top = (frmDBUtility.Height - Me.Height) \ 2
    Me.Left = (frmDBUtility.Width - Me.Width) \ 2
    '
End Sub
'------------------------------------------------------------------------------

' Drive list > Folder list
Private Sub drvDriveList_Change()
    '
    Err.Clear: On Error Resume Next
    '
    dirFolderList.Path = drvDriveList.Drive
    txtFileName.Text = vbNullString$
    '
End Sub
'------------------------------------------------------------------------------

' Folder list > File list
Private Sub dirFolderList_Change()
    '
    Err.Clear: On Error Resume Next
    '
    filFileList.Path = dirFolderList.Path
    txtFileName.Text = vbNullString$
    '
End Sub
'------------------------------------------------------------------------------

' File list > File text box
Private Sub filFileList_DblClick()
    '
    Err.Clear: On Error Resume Next
    '
    txtFileName.Text = filFileList.FileName
    '
End Sub
'------------------------------------------------------------------------------

' Key Events
Private Sub cmdExec_Click(Index As Integer)
    Dim blnAdd      As Boolean
    Dim blnNoError  As Boolean
    Dim strFolder   As String
    Dim strFile     As String
    Dim strWork     As String
    '
    blnNoError = False
    If Index% = 1 Then
        blnAdd = True
        strFolder$ = Trim$(filFileList.Path)
        strFile$ = Trim$(txtFileName.Text)
        If Len(strFile$) > 4 Then
            strWork$ = UCase$(Right$(strFile$, 4))
            If strWork$ = ".CSV" Then
                blnAdd = False
            End If
        End If
        '
        If Len(strFolder$) > 0 And Len(strFile$) > 0 Then
            If blnAdd Then
                strFile$ = strFile$ & ".CSV"
            End If
            '
            If Right$(strFolder$, 1) <> "\" Then
                strFolder$ = strFolder$ & "\"
            End If
            strFolder$ = strFolder$
            blnNoError = True
        End If
    Else
        blnNoError = True
    End If
    '
    ' ƒtƒH[ƒ€‚ªƒ[ƒh‚³‚ê‚Ä‚¢‚é‚©’²‚×‚é
    If IsLoadForm(dlgKeyBoard) = True Then Unload dlgKeyBoard
    '
    If blnNoError Then
        RaiseEvent cmdExec(Index%, (strFolder$ & strFile$))
        '
        Me.Hide
        Unload Me
    Else
        If g_typDBUtility.typSystemParam.blnEnglishFlag% = 0 Then
            ' English
            Call frm1Button.subShowMessage( _
                "Error", "OK(&O)", "", "RED", _
                "Folder or file setting error.", "RED", _
                "", "")
        Else
            ' Japanese
            Call frm1Button.subShowMessage( _
                "ˆÙí", "Šm”F(&O)", "", "RED", _
                "ƒtƒ@ƒCƒ‹w’èˆÙí", "RED", _
                "", "")
        End If
    End If
    '
End Sub
'------------------------------------------------------------------------------

Private Sub txtFileName_Click()

    ' ƒtƒH[ƒ€‚ªƒ[ƒh‚³‚ê‚Ä‚¢‚é‚©’²‚×‚é
    If IsLoadForm(dlgKeyBoard) = True Then Unload dlgKeyBoard
    Call InPutKeyBoard(txtFileName, INPUTFLAG_TXT, 50, , , True)

End Sub
'------------------------------------------------------------------------------
