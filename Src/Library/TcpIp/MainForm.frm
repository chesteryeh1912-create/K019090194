VERSION 5.00
Begin VB.Form MainForm 
   BorderStyle     =   1  'å≈íË(é¿ê¸)
   Caption         =   "TCP/IP Communication Program"
   ClientHeight    =   9540
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   8355
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9540
   ScaleWidth      =   8355
   StartUpPosition =   3  'Windows ÇÃä˘íËíl
   Begin VB.TextBox txtSend 
      BeginProperty Font 
         Name            =   "ÇlÇr ñæí©"
         Size            =   12
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   1
      Left            =   1320
      TabIndex        =   18
      Text            =   "12345678[ABCDEFGHIJKLMNOPQRSTUVWXYZ]"
      Top             =   6120
      Width           =   6855
   End
   Begin VB.CommandButton cmdSend 
      Caption         =   "SEND"
      Height          =   495
      Index           =   1
      Left            =   240
      TabIndex        =   17
      Top             =   6000
      Width           =   975
   End
   Begin VB.ListBox RecvBox 
      BeginProperty Font 
         Name            =   "ÇlÇr ÉSÉVÉbÉN"
         Size            =   11.25
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2760
      Index           =   1
      ItemData        =   "MainForm.frx":0000
      Left            =   240
      List            =   "MainForm.frx":0002
      TabIndex        =   16
      Top             =   6600
      Width           =   7935
   End
   Begin VB.ListBox RecvBox 
      BeginProperty Font 
         Name            =   "ÇlÇr ÉSÉVÉbÉN"
         Size            =   11.25
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2535
      Index           =   0
      ItemData        =   "MainForm.frx":0004
      Left            =   240
      List            =   "MainForm.frx":0006
      TabIndex        =   14
      Top             =   3240
      Width           =   7935
   End
   Begin VB.Timer timSystem 
      Left            =   0
      Top             =   0
   End
   Begin VB.Frame Frame1 
      Caption         =   " TCP/IP Protcol Setting "
      Height          =   2415
      Left            =   120
      TabIndex        =   2
      Top             =   120
      Width           =   8055
      Begin VB.TextBox txtInterval 
         BeginProperty Font 
            Name            =   "ÇlÇr ÉSÉVÉbÉN"
            Size            =   11.25
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   6480
         TabIndex        =   20
         Text            =   "1000"
         Top             =   840
         Width           =   1335
      End
      Begin VB.CheckBox chkContinu 
         Caption         =   "òAë±ëóêM"
         Height          =   375
         Left            =   5280
         TabIndex        =   19
         Top             =   840
         Width           =   1095
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "CLEAR"
         Height          =   495
         Left            =   6720
         TabIndex        =   15
         Top             =   1680
         Width           =   1215
      End
      Begin VB.CommandButton cmdClose 
         Caption         =   "CLOSE"
         Height          =   495
         Left            =   6600
         TabIndex        =   13
         Top             =   240
         Width           =   1215
      End
      Begin VB.CommandButton cmdOpen 
         Caption         =   "OPEN"
         Height          =   495
         Left            =   5280
         TabIndex        =   12
         Top             =   240
         Width           =   1215
      End
      Begin VB.OptionButton optHostClient 
         Caption         =   "CLIENT"
         BeginProperty Font 
            Name            =   "ÇlÇr ñæí©"
            Size            =   12
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   1
         Left            =   3480
         TabIndex        =   9
         Top             =   360
         Width           =   1335
      End
      Begin VB.OptionButton optHostClient 
         Caption         =   "HOST"
         BeginProperty Font 
            Name            =   "ÇlÇr ñæí©"
            Size            =   12
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   0
         Left            =   2160
         TabIndex        =   8
         Top             =   360
         Value           =   -1  'True
         Width           =   1215
      End
      Begin VB.TextBox txtPort 
         BeginProperty Font 
            Name            =   "ÇlÇr ñæí©"
            Size            =   12
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1920
         TabIndex        =   6
         Text            =   "2000"
         Top             =   1320
         Width           =   2895
      End
      Begin VB.TextBox txtIpAddress 
         BeginProperty Font 
            Name            =   "ÇlÇr ñæí©"
            Size            =   12
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1920
         TabIndex        =   5
         Text            =   "127.0.0.1"
         Top             =   840
         Width           =   2895
      End
      Begin VB.Label lblStatus 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'é¿ê¸
         BeginProperty Font 
            Name            =   "ÇlÇr ñæí©"
            Size            =   12
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1920
         TabIndex        =   11
         Top             =   1800
         Width           =   4695
      End
      Begin VB.Label lblInfo 
         Alignment       =   2  'íÜâõëµÇ¶
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'é¿ê¸
         Caption         =   "STATUS"
         BeginProperty Font 
            Name            =   "ÇlÇr ñæí©"
            Size            =   12
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   3
         Left            =   240
         TabIndex        =   10
         Top             =   1800
         Width           =   1695
      End
      Begin VB.Label lblInfo 
         Alignment       =   2  'íÜâõëµÇ¶
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'é¿ê¸
         Caption         =   "HOST/CLIENT"
         BeginProperty Font 
            Name            =   "ÇlÇr ñæí©"
            Size            =   12
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   2
         Left            =   240
         TabIndex        =   7
         Top             =   360
         Width           =   1695
      End
      Begin VB.Label lblInfo 
         Alignment       =   2  'íÜâõëµÇ¶
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'é¿ê¸
         Caption         =   "Port No"
         BeginProperty Font 
            Name            =   "ÇlÇr ñæí©"
            Size            =   12
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   1
         Left            =   240
         TabIndex        =   4
         Top             =   1320
         Width           =   1695
      End
      Begin VB.Label lblInfo 
         Alignment       =   2  'íÜâõëµÇ¶
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'é¿ê¸
         Caption         =   "IP Address"
         BeginProperty Font 
            Name            =   "ÇlÇr ñæí©"
            Size            =   12
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   0
         Left            =   240
         TabIndex        =   3
         Top             =   840
         Width           =   1695
      End
   End
   Begin VB.TextBox txtSend 
      BeginProperty Font 
         Name            =   "ÇlÇr ñæí©"
         Size            =   12
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   0
      Left            =   1320
      TabIndex        =   1
      Text            =   "12345678[ABCDEFGHIJKLMNOPQRSTUVWXYZ]"
      Top             =   2760
      Width           =   6855
   End
   Begin VB.CommandButton cmdSend 
      Caption         =   "SEND"
      Height          =   495
      Index           =   0
      Left            =   240
      TabIndex        =   0
      Top             =   2640
      Width           =   975
   End
End
Attribute VB_Name = "MainForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'================================================================
'
'           TCP/IP Communication Test Program Main-Form
'
'                               First Revision  1998/09/29
'                                      Code-By  K.Hirose
'
'================================================================
Option Explicit
'
'================================================================
' ïœêîêÈåæ
'================================================================
Private clsComm(1 To 2) As TcpIpCommClass
Private mInitFlag       As Integer
'
'================================================================
' Program
'================================================================

Private Sub cmdClear_Click()

    RecvBox(0).Clear
    RecvBox(1).Clear

End Sub

Private Sub cmdClose_Click()

    Dim intResult   As Integer

    If mInitFlag% > 0 Then
        intResult% = clsComm(1).CloseTcpIp()
        intResult% = clsComm(2).CloseTcpIp()
        Set clsComm(1) = Nothing
        Set clsComm(2) = Nothing
        mInitFlag% = 0
    End If

End Sub

Private Sub cmdOpen_Click()

    Dim intResult   As Integer
    Dim intFlag     As Integer
    Dim lngPortNo   As Long
    Dim strName     As String
    Dim strAddress  As String
    Dim strLog      As String
    
    If mInitFlag% <> 0 Then Exit Sub
    
    If optHostClient(0).Value Then
        intFlag% = 0    ' HOST
    Else
        intFlag% = 1    ' Client
    End If
    
    ' TCP/IPí êMÉNÉâÉXÇê∂ê¨(1)
    Set clsComm(1) = New TcpIpCommClass
    
    strName$ = "TASK01"
    strAddress$ = Trim$(txtIpAddress.text)
    lngPortNo& = CLng(Trim$(txtPort.text)) + 0
    strLog$ = App.Path
    
    intResult% = clsComm(1).InitTcpIp%(strName$, intFlag%, _
                                    strAddress$, lngPortNo&, strLog$)
    frmWinsock.SetClass() = clsComm(1)
    
    
    ' TCP/IPí êMÉNÉâÉXÇê∂ê¨(2)
    Set clsComm(2) = New TcpIpCommClass
    
    strName$ = "TASK02"
    strAddress$ = Trim$(txtIpAddress.text)
    lngPortNo& = CLng(Trim$(txtPort.text)) + 1
    strLog$ = App.Path
    
    intResult% = clsComm(2).InitTcpIp%(strName$, intFlag%, _
                                    strAddress$, lngPortNo&, strLog$)
    frmWinsock.SetClass() = clsComm(2)
    
    If intResult% <> 0 Then
        lblStatus.Caption = "èâä˙âªàŸèÌ"
    Else
        mInitFlag% = 1
    End If
        
End Sub

Private Sub cmdSend_Click(Index As Integer)

    Dim nResult     As Integer
    Dim lpData      As String
    '
    If mInitFlag% = 0 Then Exit Sub
    
    lpData$ = txtSend(Index).text
    '
    nResult% = clsComm(Index + 1).TcpIpSend(lpData$)
    If nResult% = 0 Then
        lblStatus.Caption = "ëóêMäÆóπ"
    End If

End Sub

Private Sub Form_Load()
    timSystem.Interval = 1000
    timSystem.Enabled = True
    mInitFlag% = 0
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Dim nResult     As Integer
    '
    If mInitFlag% > 0 Then
        nResult% = clsComm(1).CloseTcpIp()
        nResult% = clsComm(2).CloseTcpIp()
        Set clsComm(1) = Nothing
        Set clsComm(2) = Nothing
    End If
    End
End Sub

Private Sub timSystem_Timer()
    
    Dim intExit     As Integer
    Dim intLp1      As Integer
    Dim intResult   As Integer
    Dim strSend     As String
    Dim strRecv     As String
    
    If mInitFlag% = 0 Then Exit Sub
    
    ' éÛêMäƒéã
    Do
        intExit% = 0
        For intLp1% = 1 To UBound(clsComm)
            If clsComm(intLp1%).RecvCount% > 0 Then
                strRecv$ = clsComm(intLp1%).TcpIpRead$()
                RecvBox(intLp1% - 1).AddItem strRecv$
            Else
                intExit% = intExit% + 1
            End If
        Next intLp1%
        If intExit% >= UBound(clsComm) Then
            Exit Do
        End If
    Loop
    
    ' òAë±ëóêMÉÇÅ[Éh
    If chkContinu.Value = 1 Then

        For intLp1% = 1 To UBound(clsComm)
            
            strSend$ = Date$ & "_" & Time$ & "[" & _
                        txtSend(intLp1% - 1).text & "]"
            intResult% = clsComm(intLp1%).TcpIpSend(strSend$)
            
            If RecvBox(intLp1% - 1).ListCount > 200 Then
                RecvBox(intLp1% - 1).Clear
            End If
            
        Next intLp1%
        
    End If
    
End Sub

Private Sub txtInterval_Change()

    timSystem.Interval = CLng(txtInterval.text)

End Sub
