VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Begin VB.Form frmInspect 
   Caption         =   "Inspect"
   ClientHeight    =   3990
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   2985
   LinkTopic       =   "Form1"
   ScaleHeight     =   3990
   ScaleWidth      =   2985
   StartUpPosition =   3  '¨t²Î¹w³]­È
   Begin Threed.SSPanel pnlStage 
      Height          =   975
      Index           =   12
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   2895
      _Version        =   65536
      _ExtentX        =   5106
      _ExtentY        =   1720
      _StockProps     =   15
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS PGothic"
         Size            =   9.75
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelOuter      =   0
      Outline         =   -1  'True
      Alignment       =   6
      Begin MonitorSystem.uiWfrGls uiWfrGls1 
         Height          =   915
         Index           =   13
         Left            =   1965
         TabIndex        =   28
         Top             =   60
         Width           =   915
         _ExtentX        =   1614
         _ExtentY        =   1614
      End
      Begin VB.Label lblWaferID1 
         Caption         =   "WaferID"
         Height          =   255
         Index           =   12
         Left            =   120
         TabIndex        =   7
         Top             =   1815
         Visible         =   0   'False
         Width           =   1575
      End
      Begin VB.Label lblStageName 
         Caption         =   "Inspect Unit1 (Upper)"
         Height          =   300
         Index           =   13
         Left            =   105
         TabIndex        =   6
         Top             =   90
         Width           =   1815
      End
      Begin VB.Label lblSlot1 
         Caption         =   "Slot   State"
         Height          =   255
         Index           =   13
         Left            =   180
         TabIndex        =   5
         Top             =   420
         Width           =   1335
      End
      Begin VB.Label lblState 
         Alignment       =   2  '¸m¤¤¹ï»ô
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  '³æ½u©T©w
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   13
         Left            =   570
         TabIndex        =   4
         Top             =   675
         Width           =   1300
      End
      Begin VB.Label lblSlot 
         Alignment       =   2  '¸m¤¤¹ï»ô
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  '³æ½u©T©w
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   13
         Left            =   60
         TabIndex        =   3
         Top             =   675
         Width           =   495
      End
      Begin VB.Label lblWaferID 
         Alignment       =   2  '¸m¤¤¹ï»ô
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  '³æ½u©T©w
         Height          =   255
         Index           =   12
         Left            =   90
         TabIndex        =   2
         Top             =   2085
         Visible         =   0   'False
         Width           =   2175
      End
   End
   Begin Threed.SSPanel pnlStage 
      Height          =   975
      Index           =   13
      Left            =   0
      TabIndex        =   8
      Top             =   990
      Width           =   2895
      _Version        =   65536
      _ExtentX        =   5115
      _ExtentY        =   1720
      _StockProps     =   15
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS PGothic"
         Size            =   9.75
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelOuter      =   0
      Outline         =   -1  'True
      Alignment       =   6
      Begin MonitorSystem.uiWfrGls uiWfrGls1 
         Height          =   915
         Index           =   14
         Left            =   1965
         TabIndex        =   29
         Top             =   45
         Width           =   915
         _ExtentX        =   1614
         _ExtentY        =   1614
      End
      Begin VB.Label lblWaferID1 
         Caption         =   "WaferID"
         Height          =   255
         Index           =   13
         Left            =   105
         TabIndex        =   15
         Top             =   1950
         Visible         =   0   'False
         Width           =   1575
      End
      Begin VB.Label lblStageName 
         Caption         =   "Inspect Unit1 (Lower)"
         Height          =   225
         Index           =   14
         Left            =   90
         TabIndex        =   14
         Top             =   90
         Width           =   1815
      End
      Begin VB.Label lblSlot1 
         Caption         =   "Slot   State"
         Height          =   255
         Index           =   14
         Left            =   180
         TabIndex        =   13
         Top             =   420
         Width           =   1335
      End
      Begin VB.Label lblWaferID 
         Alignment       =   2  '¸m¤¤¹ï»ô
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  '³æ½u©T©w
         Height          =   255
         Index           =   13
         Left            =   75
         TabIndex        =   12
         Top             =   1890
         Visible         =   0   'False
         Width           =   2175
      End
      Begin VB.Label lblSlot 
         Alignment       =   2  '¸m¤¤¹ï»ô
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  '³æ½u©T©w
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   14
         Left            =   60
         TabIndex        =   11
         Top             =   675
         Width           =   495
      End
      Begin VB.Label lblState 
         Alignment       =   2  '¸m¤¤¹ï»ô
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  '³æ½u©T©w
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   14
         Left            =   540
         TabIndex        =   10
         Top             =   675
         Width           =   1300
      End
   End
   Begin Threed.SSPanel pnlStage 
      Height          =   975
      Index           =   14
      Left            =   0
      TabIndex        =   16
      Top             =   1995
      Width           =   2895
      _Version        =   65536
      _ExtentX        =   5106
      _ExtentY        =   1720
      _StockProps     =   15
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS PGothic"
         Size            =   9.75
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelOuter      =   0
      Outline         =   -1  'True
      Alignment       =   6
      Begin MonitorSystem.uiWfrGls uiWfrGls1 
         Height          =   915
         Index           =   15
         Left            =   1965
         TabIndex        =   30
         Top             =   60
         Width           =   915
         _ExtentX        =   1614
         _ExtentY        =   1614
      End
      Begin VB.Label lblWaferID1 
         Caption         =   "WaferID"
         Height          =   255
         Index           =   14
         Left            =   120
         TabIndex        =   23
         Top             =   1920
         Visible         =   0   'False
         Width           =   1575
      End
      Begin VB.Label lblStageName 
         Caption         =   "Inspect Unit2 (Upper)"
         Height          =   315
         Index           =   15
         Left            =   90
         TabIndex        =   22
         Top             =   60
         Width           =   1815
      End
      Begin VB.Label lblSlot1 
         Caption         =   "Slot   State"
         Height          =   255
         Index           =   15
         Left            =   180
         TabIndex        =   21
         Top             =   420
         Width           =   1335
      End
      Begin VB.Label lblState 
         Alignment       =   2  '¸m¤¤¹ï»ô
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  '³æ½u©T©w
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   15
         Left            =   570
         TabIndex        =   20
         Top             =   675
         Width           =   1300
      End
      Begin VB.Label lblSlot 
         Alignment       =   2  '¸m¤¤¹ï»ô
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  '³æ½u©T©w
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   15
         Left            =   75
         TabIndex        =   19
         Top             =   660
         Width           =   495
      End
      Begin VB.Label lblWaferID 
         Alignment       =   2  '¸m¤¤¹ï»ô
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  '³æ½u©T©w
         Height          =   255
         Index           =   14
         Left            =   90
         TabIndex        =   18
         Top             =   1890
         Visible         =   0   'False
         Width           =   2175
      End
   End
   Begin Threed.SSPanel pnlStage 
      Height          =   975
      Index           =   15
      Left            =   0
      TabIndex        =   24
      Top             =   2985
      Width           =   2895
      _Version        =   65536
      _ExtentX        =   5106
      _ExtentY        =   1720
      _StockProps     =   15
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS PGothic"
         Size            =   9.75
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelOuter      =   0
      Outline         =   -1  'True
      Alignment       =   6
      Begin MonitorSystem.uiWfrGls uiWfrGls1 
         Height          =   915
         Index           =   16
         Left            =   1965
         TabIndex        =   31
         Top             =   45
         Width           =   900
         _ExtentX        =   1588
         _ExtentY        =   1614
      End
      Begin VB.Label lblSlot1 
         Caption         =   "Slot   State"
         Height          =   255
         Index           =   16
         Left            =   165
         TabIndex        =   1
         Top             =   420
         Width           =   1335
      End
      Begin VB.Label lblWaferID1 
         Caption         =   "WaferID"
         Height          =   255
         Index           =   15
         Left            =   90
         TabIndex        =   9
         Top             =   1965
         Visible         =   0   'False
         Width           =   1575
      End
      Begin VB.Label lblStageName 
         Caption         =   "Inspect Unit2 (Lower)"
         Height          =   255
         Index           =   16
         Left            =   90
         TabIndex        =   17
         Top             =   60
         Width           =   1815
      End
      Begin VB.Label lblWaferID 
         Alignment       =   2  '¸m¤¤¹ï»ô
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  '³æ½u©T©w
         Height          =   255
         Index           =   15
         Left            =   60
         TabIndex        =   25
         Top             =   1920
         Visible         =   0   'False
         Width           =   2175
      End
      Begin VB.Label lblSlot 
         Alignment       =   2  '¸m¤¤¹ï»ô
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  '³æ½u©T©w
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   16
         Left            =   60
         TabIndex        =   27
         Top             =   675
         Width           =   495
      End
      Begin VB.Label lblState 
         Alignment       =   2  '¸m¤¤¹ï»ô
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  '³æ½u©T©w
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   16
         Left            =   540
         TabIndex        =   26
         Top             =   675
         Width           =   1300
      End
   End
End
Attribute VB_Name = "frmInspect"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub Form_Load()
    Dim intCarrierKind      As Integer
    Dim intCasNum           As Integer
    Dim intSlotNum          As Integer
    Dim intBatchNum         As Integer
    Dim strStatus           As String
    Dim strInsStatus      As String
    Dim lngBackColor  As Long
    Dim Lp2                 As Long
            Call CenterMovetoForm(Me)
    For Lp2 = 13 To 16
        intSlotNum% = GetStageLDSlotNumber(Lp2&)
        frmInspect.lblSlot(Lp2&).Caption = Format$(intSlotNum%, "00")
        
        ' ƒ|ƒWƒV??ƒXƒe[ƒ^ƒX–¼ÌŽæ“¾
        strStatus$ = GetStageStatusName(Lp2&)
        ' Ins. 2015/10/13 by Y.Tanabe ***>
        strInsStatus$ = GetStageInspectPosName(Lp2&)
        strStatus$ = strStatus$ & " " & strInsStatus$
        ' <***
        lngBackColor& = GetStageStatusBackColor(Lp2&)
        frmInspect.lblState(Lp2&).Caption = strStatus$
        frmInspect.lblState(Lp2&).BackColor = lngBackColor&
    Next
            
End Sub

Private Sub uiWfrGls1_uiClick(Index As Integer)
    Load frmStationInfo
    Call frmStationInfo.ShowDialog(Index)
End Sub
