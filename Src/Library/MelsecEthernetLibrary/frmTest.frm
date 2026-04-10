VERSION 5.00
Begin VB.Form frmTest 
   BorderStyle     =   1  'å≈íË(é¿ê¸)
   Caption         =   "Melsec Ethernet test Tool"
   ClientHeight    =   6420
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9450
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6420
   ScaleWidth      =   9450
   StartUpPosition =   3  'Windows ÇÃä˘íËíl
   Begin VB.TextBox Text1 
      BackColor       =   &H00C0FFC0&
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Index           =   4
      Left            =   3630
      TabIndex        =   38
      Text            =   "0000111122223333444455556666777788889999"
      Top             =   1920
      Width           =   5715
   End
   Begin VB.TextBox Text1 
      Alignment       =   1  'âEëµÇ¶
      BackColor       =   &H00C0FFC0&
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Index           =   3
      Left            =   3630
      TabIndex        =   37
      Text            =   "10"
      Top             =   1560
      Width           =   2085
   End
   Begin VB.TextBox Text1 
      Alignment       =   1  'âEëµÇ¶
      BackColor       =   &H00C0FFC0&
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Index           =   2
      Left            =   3630
      TabIndex        =   36
      Text            =   "0"
      Top             =   1200
      Width           =   2085
   End
   Begin VB.Frame Frame4 
      Caption         =   " Use PortNo "
      Height          =   1665
      Left            =   1260
      TabIndex        =   22
      Top             =   4650
      Width           =   1455
      Begin VB.OptionButton Option4 
         Caption         =   "Port-5"
         Height          =   225
         Index           =   4
         Left            =   180
         TabIndex        =   32
         Top             =   1320
         Width           =   900
      End
      Begin VB.OptionButton Option4 
         Caption         =   "Port-4"
         Height          =   225
         Index           =   3
         Left            =   180
         TabIndex        =   31
         Top             =   1050
         Width           =   900
      End
      Begin VB.OptionButton Option4 
         Caption         =   "Port-3"
         Height          =   225
         Index           =   2
         Left            =   180
         TabIndex        =   30
         Top             =   780
         Width           =   900
      End
      Begin VB.OptionButton Option4 
         Caption         =   "Port-2"
         Height          =   225
         Index           =   1
         Left            =   180
         TabIndex        =   29
         Top             =   510
         Width           =   900
      End
      Begin VB.OptionButton Option4 
         Caption         =   "Port-1"
         Height          =   225
         Index           =   0
         Left            =   180
         TabIndex        =   28
         Top             =   240
         Value           =   -1  'True
         Width           =   900
      End
   End
   Begin VB.Frame Frame3 
      Caption         =   " Read or Write "
      Height          =   1665
      Left            =   1260
      TabIndex        =   21
      Top             =   2940
      Width           =   1455
      Begin VB.OptionButton Option3 
         Caption         =   "Write"
         Height          =   225
         Index           =   1
         Left            =   180
         TabIndex        =   27
         Top             =   510
         Width           =   900
      End
      Begin VB.OptionButton Option3 
         Caption         =   "Read"
         Height          =   225
         Index           =   0
         Left            =   180
         TabIndex        =   26
         Top             =   240
         Value           =   -1  'True
         Width           =   900
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   " Word or Bit "
      Height          =   1665
      Left            =   1260
      TabIndex        =   20
      Top             =   1230
      Width           =   1455
      Begin VB.OptionButton Option2 
         Caption         =   "Bit"
         Height          =   225
         Index           =   1
         Left            =   180
         TabIndex        =   25
         Top             =   510
         Width           =   900
      End
      Begin VB.OptionButton Option2 
         Caption         =   "Word"
         Height          =   225
         Index           =   0
         Left            =   180
         TabIndex        =   24
         Top             =   240
         Value           =   -1  'True
         Width           =   900
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   " Device "
      Height          =   5085
      Left            =   90
      TabIndex        =   10
      Top             =   1230
      Width           =   1125
      Begin VB.OptionButton Option1 
         Caption         =   "R"
         Height          =   225
         Index           =   9
         Left            =   180
         TabIndex        =   23
         Top             =   2700
         Width           =   900
      End
      Begin VB.OptionButton Option1 
         Caption         =   "W"
         Height          =   225
         Index           =   8
         Left            =   180
         TabIndex        =   19
         Top             =   2430
         Value           =   -1  'True
         Width           =   900
      End
      Begin VB.OptionButton Option1 
         Caption         =   "D"
         Height          =   225
         Index           =   7
         Left            =   180
         TabIndex        =   18
         Top             =   2160
         Width           =   900
      End
      Begin VB.OptionButton Option1 
         Caption         =   "F"
         Height          =   225
         Index           =   6
         Left            =   180
         TabIndex        =   17
         Top             =   1890
         Width           =   900
      End
      Begin VB.OptionButton Option1 
         Caption         =   "B"
         Height          =   225
         Index           =   5
         Left            =   180
         TabIndex        =   16
         Top             =   1620
         Width           =   900
      End
      Begin VB.OptionButton Option1 
         Caption         =   "S"
         Height          =   225
         Index           =   4
         Left            =   180
         TabIndex        =   15
         Top             =   1350
         Width           =   900
      End
      Begin VB.OptionButton Option1 
         Caption         =   "L"
         Height          =   225
         Index           =   3
         Left            =   180
         TabIndex        =   14
         Top             =   1080
         Width           =   900
      End
      Begin VB.OptionButton Option1 
         Caption         =   "M"
         Height          =   225
         Index           =   2
         Left            =   180
         TabIndex        =   13
         Top             =   810
         Width           =   900
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Y"
         Height          =   225
         Index           =   1
         Left            =   180
         TabIndex        =   12
         Top             =   540
         Width           =   900
      End
      Begin VB.OptionButton Option1 
         Caption         =   "X"
         Height          =   225
         Index           =   0
         Left            =   180
         TabIndex        =   11
         Top             =   270
         Width           =   900
      End
   End
   Begin VB.TextBox Text1 
      Alignment       =   1  'âEëµÇ¶
      BackColor       =   &H00C0FFC0&
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Index           =   1
      Left            =   7260
      TabIndex        =   9
      Text            =   "2000"
      Top             =   90
      Width           =   2085
   End
   Begin VB.TextBox Text1 
      Alignment       =   1  'âEëµÇ¶
      BackColor       =   &H00FFFFC0&
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Index           =   0
      Left            =   5130
      TabIndex        =   8
      Text            =   "192.168.144.192"
      Top             =   90
      Width           =   2085
   End
   Begin VB.CommandButton Command1 
      Caption         =   "SEND(&S)"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Index           =   2
      Left            =   3390
      TabIndex        =   7
      Top             =   60
      Width           =   1605
   End
   Begin VB.CommandButton Command1 
      Caption         =   "INITIALIZE(&I)"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Index           =   1
      Left            =   1740
      TabIndex        =   6
      Top             =   60
      Width           =   1605
   End
   Begin VB.CommandButton Command1 
      Caption         =   "EXIT(&X)"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Index           =   0
      Left            =   90
      TabIndex        =   5
      Top             =   60
      Width           =   1605
   End
   Begin VB.Timer timSystem 
      Left            =   30
      Top             =   0
   End
   Begin VB.Label Label2 
      BackColor       =   &H00FFC0FF&
      BorderStyle     =   1  'é¿ê¸
      Height          =   4035
      Left            =   2790
      TabIndex        =   39
      Top             =   2280
      Width           =   6555
   End
   Begin VB.Label Label1 
      Alignment       =   2  'íÜâõëµÇ¶
      BackColor       =   &H00FFC0C0&
      BorderStyle     =   1  'é¿ê¸
      Caption         =   "Data"
      Height          =   315
      Index           =   2
      Left            =   2790
      TabIndex        =   35
      Top             =   1920
      Width           =   795
   End
   Begin VB.Label Label1 
      Alignment       =   2  'íÜâõëµÇ¶
      BackColor       =   &H00FFC0C0&
      BorderStyle     =   1  'é¿ê¸
      Caption         =   "Count"
      Height          =   315
      Index           =   1
      Left            =   2790
      TabIndex        =   34
      Top             =   1560
      Width           =   795
   End
   Begin VB.Label Label1 
      Alignment       =   2  'íÜâõëµÇ¶
      BackColor       =   &H00FFC0C0&
      BorderStyle     =   1  'é¿ê¸
      Caption         =   "Address"
      Height          =   315
      Index           =   0
      Left            =   2790
      TabIndex        =   33
      Top             =   1200
      Width           =   795
   End
   Begin VB.Label txtInfos 
      Alignment       =   2  'íÜâõëµÇ¶
      BackColor       =   &H0000FFFF&
      BorderStyle     =   1  'é¿ê¸
      BeginProperty Font 
         Name            =   "ÇlÇr ÉSÉVÉbÉN"
         Size            =   11.25
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Index           =   4
      Left            =   7530
      TabIndex        =   4
      Top             =   630
      Width           =   1815
   End
   Begin VB.Label txtInfos 
      Alignment       =   2  'íÜâõëµÇ¶
      BackColor       =   &H0000FFFF&
      BorderStyle     =   1  'é¿ê¸
      BeginProperty Font 
         Name            =   "ÇlÇr ÉSÉVÉbÉN"
         Size            =   11.25
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Index           =   3
      Left            =   5670
      TabIndex        =   3
      Top             =   630
      Width           =   1815
   End
   Begin VB.Label txtInfos 
      Alignment       =   2  'íÜâõëµÇ¶
      BackColor       =   &H0000FFFF&
      BorderStyle     =   1  'é¿ê¸
      BeginProperty Font 
         Name            =   "ÇlÇr ÉSÉVÉbÉN"
         Size            =   11.25
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Index           =   2
      Left            =   3810
      TabIndex        =   2
      Top             =   630
      Width           =   1815
   End
   Begin VB.Label txtInfos 
      Alignment       =   2  'íÜâõëµÇ¶
      BackColor       =   &H0000FFFF&
      BorderStyle     =   1  'é¿ê¸
      BeginProperty Font 
         Name            =   "ÇlÇr ÉSÉVÉbÉN"
         Size            =   11.25
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Index           =   1
      Left            =   1950
      TabIndex        =   1
      Top             =   630
      Width           =   1815
   End
   Begin VB.Label txtInfos 
      Alignment       =   2  'íÜâõëµÇ¶
      BackColor       =   &H0000FFFF&
      BorderStyle     =   1  'é¿ê¸
      BeginProperty Font 
         Name            =   "ÇlÇr ÉSÉVÉbÉN"
         Size            =   11.25
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Index           =   0
      Left            =   90
      TabIndex        =   0
      Top             =   630
      Width           =   1815
   End
End
Attribute VB_Name = "frmTest"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Type MelsecTestType
    intPortNo   As Integer
    lngSockerNo As Long
End Type

Private Const MDEF_LOG_FOLDER   As String = "C:\TEMP\"

Private m_clsMelsec(1 To 5)     As MelsecEthernetClass
Private m_typMelsec(1 To 5)     As MelsecTestType

Private Sub Form_Load()

    Dim intLp1 As Integer

    ' á@ ClassêÈåæ
    For intLp1% = LBound(m_clsMelsec()) To UBound(m_clsMelsec())

        Set m_clsMelsec(intLp1%) = New MelsecEthernetClass
    Next intLp1%
    
    Command1(1).Enabled = True
    Command1(2).Enabled = False

    timSystem.Interval = 100
    timSystem.Enabled = True

End Sub
'----------------------------------------------------------------

Private Sub Form_Unload(Cancel As Integer)

    Dim intLp1 As Integer

    For intLp1% = LBound(m_clsMelsec()) To UBound(m_clsMelsec())

        If TypeName(m_clsMelsec(intLp1%)) <> "Nothing" Then

            ' áH PortÇäJï˙
            Call m_clsMelsec(intLp1%).subMelsecTerminate
            ' áI ClassÇäJï˙
            Set m_clsMelsec(intLp1%) = Nothing
        End If
    Next intLp1%

    End

End Sub
'----------------------------------------------------------------

Private Sub Command1_Click(Index As Integer)

    Dim blnRet          As Boolean
    Dim intLp1          As Integer
    Dim intStack        As Integer
    Dim intDev          As Integer
    Dim intWord         As Integer
    Dim intRead         As Integer
    Dim intPort         As Integer
    Dim intStackNo      As Integer
    Dim lngAdd          As Long
    Dim lngPort         As Long
    Dim lngCount        As Long
    Dim strName         As String
    Dim strAdd          As String
    Dim strPort         As String
    Dim strCommand      As String
    Dim strCount        As String
    Dim eMelsecCommand  As enumMelsecCommand
    Dim eMelsecDevice   As enumMelsecDevice

    If Index% = 0 Then
        ' Exit

        Unload Me
    ElseIf Index% = 1 Then
        ' Initialize

        strAdd$ = Trim$(Text1(0).text)
        strPort$ = Trim$(Text1(1).text)

        If DegitCheck%(strPort$) = 1 Then

            lngPort& = CLng(strPort$)

            blnRet = False
            For intLp1% = LBound(m_clsMelsec()) To UBound(m_clsMelsec())

                If TypeName(m_clsMelsec(intLp1%)) <> "Nothing" Then

                    strName$ = "PORT" & Format$(intLp1%, "00")
                    ' áA PortÇÃèâä˙âª
                    blnRet _
                        = m_clsMelsec(intLp1%).fncMelsecInitialize( _
                         strName$, lngPort& + CLng(intLp1%), strAdd$, MDEF_LOG_FOLDER$)
                    If (Not blnRet) Then

                        Exit For
                    End If
                End If
            Next intLp1%

            If blnRet Then
                ' èâä˙âªäÆóπ

                Command1(1).Enabled = False
                Command1(2).Enabled = True
            End If
        End If
    ElseIf Index% = 2 Then
        ' Send

        intStack% = 0
        For intLp1% = LBound(m_typMelsec()) To UBound(m_typMelsec())

            If m_typMelsec(intLp1%).intPortNo% = 0 Then

                intStack% = intLp1%
                Exit For
            End If
        Next intLp1%

        intDev% = -1
        For intLp1% = Option1.LBound To Option1.UBound
            If Option1(intLp1%).Value Then

                intDev% = intLp1%
                Exit For
            End If
        Next intLp1%

        intWord% = -1
        For intLp1% = Option2.LBound To Option2.UBound
            If Option2(intLp1%).Value Then

                intWord% = intLp1%
                Exit For
            End If
        Next intLp1%

        intRead% = -1
        For intLp1% = Option3.LBound To Option3.UBound
            If Option3(intLp1%).Value Then

                intRead% = intLp1%
                Exit For
            End If
        Next intLp1%

        intPort% = -1
        For intLp1% = Option4.LBound To Option4.UBound
            If Option4(intLp1%).Value Then

                intPort% = intLp1%
                Exit For
            End If
        Next intLp1%

        strAdd$ = Trim$(Text1(2).text)
        strCount$ = Trim$(Text1(3).text)
        strCommand$ = Trim$(Text1(4).text)

        If intDev% >= 0 And intWord% >= 0 And intRead% >= 0 And intPort% >= 0 _
        And DegitCheck%(strAdd$) = 1 And DegitCheck%(strCount$) = 1 _
        And (HexCheck%(strCommand$) = 1 Or Len(strCommand$) = 0) _
        And intStack% > 0 Then
        
            eMelsecDevice = CLng(intDev%)

            If intWord% = 0 Then
                ' Work

                If intRead% = 0 Then
                    eMelsecCommand = enmcWordRead
                Else
                    eMelsecCommand = enmcWordWrite
                End If
            Else
                ' Bit

                If intRead% = 0 Then
                    eMelsecCommand = enmcBitRead
                Else
                    eMelsecCommand = enmcBitWrite
                End If
            End If

            lngAdd& = CLng(strAdd$)
            lngCount& = CLng(strCount$)

            ' áB ëóêMCommand Set
            blnRet _
                = m_clsMelsec((intPort% + 1)).fncMelsecCommandSet( _
                eMelsecCommand, eMelsecDevice, lngAdd&, lngCount&, strCommand$, _
                intStackNo%)
            If blnRet Then
                m_typMelsec(intStack%).intPortNo% = (intPort% + 1)
                m_typMelsec(intStack%).lngSockerNo& = CLng(intStackNo%)
            End If
        End If
    End If

End Sub
'----------------------------------------------------------------

Private Sub timSystem_Timer()

    Dim blnRet  As Boolean
    Dim blnErr  As Boolean
    Dim intPort As Integer
    Dim intLp1  As Integer
    Dim intLp2  As Integer
    Dim lngRet  As Long
    Dim strRet  As String
    Dim eErrStatus As enumMelsecErrorStatus
    Dim eStackStatus As enumMelsecBufferStatus

    blnRet = False
    blnErr = False
    intPort% = 0
    For intLp1% = txtInfos.LBound To txtInfos.UBound

        With m_clsMelsec(intLp1% + 1)
        
            If TypeName(m_clsMelsec(intLp1% + 1)) <> "Nothing" Then
    
                ' áC SockerÇÃConnect StatusÇéÊìæ
                lngRet& = .fncMelsecPortStatusExGet&()
                ' áD SockerÇÃConnect Status MessageÇéÊìæ
                strRet$ = .fncMelsecPortErrMesGet$(lngRet&)
            End If
    
            txtInfos(intLp1%).Caption = strRet$
    
            For intLp2% = LBound(m_typMelsec()) To UBound(m_typMelsec())
                If m_typMelsec(intLp2%).intPortNo% = (intLp1% + 1) Then
                    ' éÛêMë“Çø Portî≠å©ÅI

                    ' áE éÛêMèÛãµÇäƒéã
                    blnRet _
                        = .fncMelsecRecvStatusGet( _
                        CInt(m_typMelsec(intLp2%).lngSockerNo&), blnErr)
                    If (blnRet Or blnErr) Then
                        intPort% = (intLp1% + 1)
    
                        ' áF éÛêMDataÇéÊìæ
                        blnRet _
                            = .fncMelsecRecvDataGet( _
                            CInt(m_typMelsec(intLp2%).lngSockerNo&), blnErr, _
                            strRet$, eStackStatus, eErrStatus)

                        If eStackStatus = embErrorCode Then
                            ' áG éÛêMError MessageÇéÊìæ
                            strRet$ = .fncMelsecBufferErrMesGet(eErrStatus)
                        End If

                        Label2.Caption = strRet$

                        m_typMelsec(intLp2%).intPortNo% = 0
                        m_typMelsec(intLp2%).lngSockerNo& = 0&
                        Exit For
                    End If
                End If
            Next intLp2%

        End With

        If (blnRet Or blnErr) Then Exit For
    Next intLp1%

End Sub
'----------------------------------------------------------------
