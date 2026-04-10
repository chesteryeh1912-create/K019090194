VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Begin VB.Form frmWeferCheck 
   BorderStyle     =   1  '單線固定
   Caption         =   "Wafer Inspection"
   ClientHeight    =   5235
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   10230
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5235
   ScaleWidth      =   10230
   StartUpPosition =   3  '系統預設值
   Tag             =   "frmWeferCheck"
   Begin Threed.SSPanel pnlTitle 
      Height          =   570
      Left            =   -45
      TabIndex        =   4
      Top             =   0
      Width           =   10260
      _Version        =   65536
      _ExtentX        =   18098
      _ExtentY        =   1005
      _StockProps     =   15
      Caption         =   "Inspect Unit 1"
      BackColor       =   13160660
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS PGothic"
         Size            =   15.75
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelInner      =   1
   End
   Begin VB.CommandButton cmdContinue 
      Caption         =   "CONTINUE"
      BeginProperty Font 
         Name            =   "MS PGothic"
         Size            =   12
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   900
      Left            =   2985
      TabIndex        =   3
      Tag             =   "0"
      Top             =   4100
      Width           =   1600
   End
   Begin VB.CommandButton cmdAbort 
      Caption         =   "ABORT"
      BeginProperty Font 
         Name            =   "MS PGothic"
         Size            =   12
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   900
      Left            =   5580
      TabIndex        =   2
      Tag             =   "0"
      Top             =   4100
      Width           =   1600
   End
   Begin VB.Frame fraLower 
      Caption         =   "[ LOWER ]"
      BeginProperty Font 
         Name            =   "MS PGothic"
         Size            =   12
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1500
      Left            =   120
      TabIndex        =   1
      Top             =   2385
      Width           =   9660
      Begin VB.CheckBox chkNG2 
         Caption         =   "NG"
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   12
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   700
         Left            =   8010
         Style           =   1  '圖片外觀
         TabIndex        =   8
         Tag             =   "0"
         Top             =   480
         Width           =   1400
      End
      Begin VB.CheckBox chkOK2 
         Caption         =   "OK"
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   12
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   700
         Left            =   6360
         Style           =   1  '圖片外觀
         TabIndex        =   7
         Tag             =   "0"
         Top             =   480
         Width           =   1400
      End
      Begin Threed.SSPanel pnlLowerFrameID 
         Height          =   465
         Left            =   1950
         TabIndex        =   16
         Top             =   225
         Width           =   4000
         _Version        =   65536
         _ExtentX        =   7056
         _ExtentY        =   820
         _StockProps     =   15
         BackColor       =   16777215
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   14.25
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelOuter      =   0
      End
      Begin Threed.SSPanel pnlLowerCarrierNo 
         Height          =   450
         Left            =   1950
         TabIndex        =   19
         Top             =   765
         Width           =   720
         _Version        =   65536
         _ExtentX        =   1270
         _ExtentY        =   794
         _StockProps     =   15
         Caption         =   "01"
         BackColor       =   16777215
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
      End
      Begin Threed.SSPanel pnlLowerSlotNo 
         Height          =   450
         Left            =   5310
         TabIndex        =   20
         Top             =   780
         Width           =   645
         _Version        =   65536
         _ExtentX        =   1138
         _ExtentY        =   794
         _StockProps     =   15
         Caption         =   "01"
         BackColor       =   16777215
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
      End
      Begin VB.Label Label3 
         Alignment       =   1  '靠右對齊
         Caption         =   "Carrier No."
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   14.25
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   285
         TabIndex        =   18
         Top             =   840
         Width           =   1605
      End
      Begin VB.Label Label2 
         Alignment       =   1  '靠右對齊
         Caption         =   "Slot No."
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   14.25
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   3615
         TabIndex        =   17
         Top             =   870
         Width           =   1605
      End
      Begin VB.Label Label1 
         Alignment       =   2  '置中對齊
         Caption         =   "FrameID"
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   14.25
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   435
         Left            =   240
         TabIndex        =   15
         Top             =   345
         Width           =   1605
      End
   End
   Begin VB.Frame fraUpper 
      Caption         =   "[ UPPER ]"
      BeginProperty Font 
         Name            =   "MS PGothic"
         Size            =   12
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1500
      Left            =   90
      TabIndex        =   0
      Top             =   675
      Width           =   9660
      Begin Threed.SSPanel pnlUpperFrameID 
         Height          =   480
         Left            =   1950
         TabIndex        =   10
         Top             =   285
         Width           =   4000
         _Version        =   65536
         _ExtentX        =   7056
         _ExtentY        =   847
         _StockProps     =   15
         BackColor       =   16777215
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   14.26
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelOuter      =   0
      End
      Begin VB.CheckBox chkNG1 
         Caption         =   "NG"
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   12
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   700
         Left            =   7980
         Style           =   1  '圖片外觀
         TabIndex        =   6
         Tag             =   "0"
         Top             =   480
         Width           =   1400
      End
      Begin VB.CheckBox chkOK1 
         Caption         =   "OK"
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   12
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   700
         Left            =   6375
         MaskColor       =   &H8000000F&
         Style           =   1  '圖片外觀
         TabIndex        =   5
         Tag             =   "0"
         Top             =   480
         Width           =   1400
      End
      Begin Threed.SSPanel pnlUpperCarrierNo 
         Height          =   465
         Left            =   1950
         TabIndex        =   13
         Top             =   825
         Width           =   720
         _Version        =   65536
         _ExtentX        =   1270
         _ExtentY        =   820
         _StockProps     =   15
         Caption         =   "01"
         BackColor       =   16777215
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
      End
      Begin Threed.SSPanel pnlUpperSlotNo 
         Height          =   495
         Left            =   5310
         TabIndex        =   14
         Top             =   840
         Width           =   645
         _Version        =   65536
         _ExtentX        =   1138
         _ExtentY        =   873
         _StockProps     =   15
         Caption         =   "01"
         BackColor       =   16777215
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
      End
      Begin VB.Label lblUpperCarrierNo 
         Alignment       =   1  '靠右對齊
         Caption         =   "Carrier No."
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   14.25
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   285
         TabIndex        =   12
         Top             =   900
         Width           =   1605
      End
      Begin VB.Label lblUpperSlotNo 
         Alignment       =   1  '靠右對齊
         Caption         =   "Slot No."
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   14.25
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   3615
         TabIndex        =   11
         Top             =   945
         Width           =   1605
      End
      Begin VB.Label lblUpperFrameID 
         Alignment       =   2  '置中對齊
         Caption         =   "FrameID"
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   14.25
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   435
         Left            =   240
         TabIndex        =   9
         Top             =   405
         Width           =   1605
      End
   End
End
Attribute VB_Name = "frmWeferCheck"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const m_strTitleUnit1           As String = "Inspect Unit 1"
Private Const m_strTitleUnit2           As String = "Inspect Unit 2"
Private m_intValue                      As Integer
Private m_intUnitNo                     As Integer

Private Sub Form_Load()

    m_intValue% = 0
    Call CenterMovetoForm(Me)
    Call TopSetWindow(Me)

End Sub

Private Sub cmdAbort_Click()

    fraUpper.Enabled = False
    fraLower.Enabled = False
    cmdAbort.Enabled = False
    cmdContinue.Enabled = False
    
    Select Case m_intUnitNo%
    Case 1
        m_intValue% = BitOn(m_intValue%, 5)
    Case 2
        m_intValue% = BitOn(m_intValue%, 13)
    End Select
    
    Call subSetInspectionResult(m_intValue%)
    
End Sub

Private Sub cmdContinue_Click()

    fraUpper.Enabled = False
    fraLower.Enabled = False
    cmdAbort.Enabled = False
    cmdContinue.Enabled = False
    
    Select Case m_intUnitNo%
    Case 1
        m_intValue% = BitOn(m_intValue%, 4)
    Case 2
        m_intValue% = BitOn(m_intValue%, 12)
    End Select
    
    Call subSetInspectionResult(m_intValue%)

End Sub

Private Sub subCheckButtonEnable()

    If (Not Me.fraUpper.Enabled) And (Not Me.fraLower.Enabled) Then
        cmdAbort.Enabled = False
        cmdContinue.Enabled = False
        Exit Sub
    End If

    If Me.fraUpper.Enabled Then
        If Me.chkOK1.Value = 0 And Me.chkNG1.Value = 0 Then
            cmdAbort.Enabled = False
            cmdContinue.Enabled = False
            Exit Sub
        End If
    End If
    If Me.fraLower.Enabled Then
        If Me.chkOK2.Value = 0 And Me.chkNG2.Value = 0 Then
            cmdAbort.Enabled = False
            cmdContinue.Enabled = False
            Exit Sub
        End If
    End If

    cmdAbort.Enabled = True
    cmdContinue.Enabled = True

End Sub

Private Sub chkOK1_Click()

    If chkOK1.Value Then
        Select Case m_intUnitNo%
        Case 1
            m_intValue% = BitOn(m_intValue%, 0)
            m_intValue% = BitOff(m_intValue%, 1)
        Case 2
            m_intValue% = BitOn(m_intValue%, 8)
            m_intValue% = BitOff(m_intValue%, 9)
        End Select
        chkOK1.BackColor = vbGreen
        If chkNG1.Value Then
            chkNG1.Value = 0
        End If
    Else
        Select Case m_intUnitNo%
        Case 1
            m_intValue% = BitOff(m_intValue%, 0)
        Case 2
            m_intValue% = BitOff(m_intValue%, 8)
        End Select
        chkOK1.BackColor = &H8000000F
    End If
    
    Call subCheckButtonEnable

End Sub

Private Sub chkNG1_Click()

    If chkNG1.Value Then
        Select Case m_intUnitNo%
        Case 1
            m_intValue% = BitOn(m_intValue%, 1)
            m_intValue% = BitOff(m_intValue%, 0)
        Case 2
            m_intValue% = BitOn(m_intValue%, 9)
            m_intValue% = BitOff(m_intValue%, 8)
        End Select
        chkNG1.BackColor = vbRed
        If chkOK1.Value Then
            chkOK1.Value = 0
        End If
    Else
        Select Case m_intUnitNo%
        Case 1
            m_intValue% = BitOff(m_intValue%, 1)
        Case 2
            m_intValue% = BitOff(m_intValue%, 9)
        End Select
        chkNG1.BackColor = &H8000000F
        
    End If
    
    Call subCheckButtonEnable
    
End Sub

Private Sub chkOK2_Click()

    If chkOK2.Value Then
        Select Case m_intUnitNo%
        Case 1
            m_intValue% = BitOn(m_intValue%, 2)
            m_intValue% = BitOff(m_intValue%, 3)
        Case 2
            m_intValue% = BitOn(m_intValue%, 10)
            m_intValue% = BitOff(m_intValue%, 11)
        End Select
        chkOK2.BackColor = vbGreen
        If chkNG2.Value Then
            chkNG2.Value = 0
        End If
    Else
        Select Case m_intUnitNo%
        Case 1
            m_intValue% = BitOff(m_intValue%, 2)
        Case 2
            m_intValue% = BitOff(m_intValue%, 10)
        End Select
        chkOK2.BackColor = &H8000000F
    End If
    
    Call subCheckButtonEnable
        
End Sub

Private Sub chkNG2_Click()

    If chkNG2.Value Then
        Select Case m_intUnitNo%
        Case 1
            m_intValue% = BitOn(m_intValue%, 3)
            m_intValue% = BitOff(m_intValue%, 2)
        Case 2
            m_intValue% = BitOn(m_intValue%, 11)
            m_intValue% = BitOff(m_intValue%, 10)
        End Select
        chkNG2.BackColor = vbRed
        If chkOK2.Value Then
            chkOK2.Value = 0
        End If
    Else
        Select Case m_intUnitNo%
        Case 1
            m_intValue% = BitOff(m_intValue%, 3)
        Case 2
            m_intValue% = BitOff(m_intValue%, 11)
        End Select
        chkNG2.BackColor = &H8000000F
    End If
    
    Call subCheckButtonEnable
    
End Sub

Public Sub Initial(intUnitNo As Integer)

    m_intUnitNo% = intUnitNo%
    Select Case intUnitNo%
    Case 1
        pnlTitle.Caption = m_strTitleUnit1$
    Case 2
        pnlTitle.Caption = m_strTitleUnit2$
    End Select
    
    Me.UpperFrameID = ""
    Me.UpperCarrierNo = 0
    Me.UpperSlotNo = 0
    Me.LowerFrameID = ""
    Me.LowerCarrierNo = 0
    Me.LowerSlotNo = 0
    
End Sub

Public Property Let UpperFrameID(ByVal strFrameID As String)

    pnlUpperFrameID = strFrameID$

End Property

Public Property Let LowerFrameID(ByVal strFrameID As String)

    pnlLowerFrameID = strFrameID$

End Property

Public Property Let UpperCarrierNo(ByVal intNo As Integer)

    pnlUpperCarrierNo = Format$(intNo%, "00")

End Property

Public Property Let LowerCarrierNo(ByVal intNo As Integer)

    pnlLowerCarrierNo = Format$(intNo%, "00")

End Property

Public Property Let UpperSlotNo(ByVal intNo As Integer)

    Dim blnEnable       As Boolean
    
    pnlUpperSlotNo = Format$(intNo%, "00")
    If 0 < intNo% And intNo% <= 25 Then
        blnEnable = True
    Else
        blnEnable = False
    End If
    Me.fraUpper.Enabled = blnEnable
    Me.chkOK1.Enabled = blnEnable
    Me.chkNG1.Enabled = blnEnable
    
    Call subCheckButtonEnable
    
End Property

Public Property Let LowerSlotNo(ByVal intNo As Integer)
    
    Dim blnEnable       As Boolean
    
    pnlLowerSlotNo = Format$(intNo%, "00")
    If 0 < intNo% And intNo% <= 25 Then
        blnEnable = True
    Else
        blnEnable = False
    End If
    Me.fraLower.Enabled = blnEnable
    Me.chkOK2.Enabled = blnEnable
    Me.chkNG2.Enabled = blnEnable

    Call subCheckButtonEnable

End Property
