VERSION 5.00
Begin VB.Form CJPJChk 
   Caption         =   "Form1"
   ClientHeight    =   3240
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   6195
   LinkTopic       =   "Form1"
   ScaleHeight     =   3240
   ScaleWidth      =   6195
   StartUpPosition =   3  '系統預設值
   Begin VB.Frame Frame1 
      Caption         =   "R18300"
      Height          =   2895
      Index           =   2
      Left            =   3960
      TabIndex        =   2
      Top             =   120
      Width           =   1575
      Begin VB.Label Label1 
         Caption         =   "BatchNo"
         Height          =   255
         Index           =   3
         Left            =   120
         TabIndex        =   6
         Top             =   1440
         Width           =   1335
      End
      Begin VB.Label Label1 
         Caption         =   "BatchNo"
         Height          =   255
         Index           =   2
         Left            =   120
         TabIndex        =   5
         Top             =   1080
         Width           =   1335
      End
      Begin VB.Label Label1 
         Caption         =   "BatchNo"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   4
         Top             =   720
         Width           =   1335
      End
      Begin VB.Label Label1 
         Caption         =   "BatchNo"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   3
         Top             =   360
         Width           =   1335
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "R18000"
      Height          =   2895
      Index           =   1
      Left            =   2040
      TabIndex        =   1
      Top             =   120
      Width           =   1575
      Begin VB.Label Label2 
         Caption         =   "BatchNo"
         Height          =   255
         Index           =   3
         Left            =   120
         TabIndex        =   10
         Top             =   1440
         Width           =   1335
      End
      Begin VB.Label Label2 
         Caption         =   "BatchNo"
         Height          =   255
         Index           =   2
         Left            =   120
         TabIndex        =   9
         Top             =   1080
         Width           =   1335
      End
      Begin VB.Label Label2 
         Caption         =   "BatchNo"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   8
         Top             =   720
         Width           =   1335
      End
      Begin VB.Label Label2 
         Caption         =   "BatchNo"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   7
         Top             =   360
         Width           =   1335
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "m_clsPRJobData"
      Height          =   2895
      Index           =   0
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   1575
      Begin VB.Label Label3 
         Caption         =   "BatchNo"
         Height          =   255
         Index           =   2
         Left            =   120
         TabIndex        =   13
         Top             =   1440
         Width           =   1335
      End
      Begin VB.Label Label3 
         Caption         =   "BatchNo"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   12
         Top             =   1080
         Width           =   1335
      End
      Begin VB.Label Label3 
         Caption         =   "BatchNo"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   11
         Top             =   720
         Width           =   1335
      End
   End
   Begin VB.Timer Timer1 
      Left            =   5640
      Top             =   120
   End
End
Attribute VB_Name = "CJPJChk"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
Timer1.Interval = 1000
Timer1.Enabled = True

End Sub

Private Sub Form_Unload(Cancel As Integer)
Timer1.Enabled = False
End Sub

Private Sub Timer1_Timer()
    Dim intState As Integer
    Dim intLD As Integer
    Dim intSlot As Integer
    Dim intBatch As Integer

    'PLC Data R18300
    Call GetPLCSlot(1, 1, intState, intLD, intSlot, intBatch)
    Label1(0).Caption = "BatchNo: " & intBatch
    Label1(1).Caption = "Slot1: " & CStr(intState) & CStr(intLD) & Right("00" & CStr(intSlot), 2)
    Call GetPLCSlot(1, 2, intState, intLD, intSlot, intBatch)
    Label1(2).Caption = "Slot2: " & CStr(intState) & CStr(intLD) & Right("00" & CStr(intSlot), 2)
    Call GetPLCSlot(1, 3, intState, intLD, intSlot, intBatch)
    Label1(3).Caption = "Slot3: " & CStr(intState) & CStr(intLD) & Right("00" & CStr(intSlot), 2)

    'PC Data R18000
    Call GetPCSlot(1, 1, intState, intLD, intSlot, intBatch)
    Label2(0).Caption = "BatchNo: " & intBatch
    Label2(1).Caption = "Slot1: " & CStr(intState) & CStr(intLD) & Right("00" & CStr(intSlot), 2)
    Call GetPCSlot(1, 2, intState, intLD, intSlot, intBatch)
    Label2(2).Caption = "Slot2: " & CStr(intState) & CStr(intLD) & Right("00" & CStr(intSlot), 2)
    Call GetPCSlot(1, 3, intState, intLD, intSlot, intBatch)
    Label2(3).Caption = "Slot3: " & CStr(intState) & CStr(intLD) & Right("00" & CStr(intSlot), 2)

    Label3(0).Caption = "Slot1: " & strPJState(GetPJStates(1))
    Label3(1).Caption = "Slot2: " & strPJState(GetPJStates(2))
    Label3(2).Caption = "Slot3: " & strPJState(GetPJStates(3))

    '''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''

End Sub

Private Function strPJState(ByVal PJSta As E_PJ_State) As String

    Select Case PJSta
    
        Case -1: strPJState = "NoState"

        Case 0: strPJState = "Queued"

        Case 1: strPJState = "SettingUp"

        Case 2: strPJState = "WaitingForStart"

        Case 3: strPJState = "Processing"

        Case 4: strPJState = "ProcessComplete"

        Case 5: strPJState = "Reserved"

        Case 6: strPJState = "Pausing"

        Case 7: strPJState = "Paused"

        Case 8: strPJState = "Stopping"

        Case 9: strPJState = "Aborting"

        Case 10: strPJState = "Stopped"

        Case 11: strPJState = "Aborted"

        Case Else: strPJState = "error"
    
    End Select

End Function
