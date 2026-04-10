VERSION 5.00
Object = "{248DD890-BB45-11CF-9ABC-0080C7E7B78D}#1.0#0"; "MSWINSCK.OCX"
Begin VB.Form frmWinsock 
   BorderStyle     =   1  '≥ÊΩu©T©w
   Caption         =   "TCP/IP Communication Interface"
   ClientHeight    =   585
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   3315
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   585
   ScaleWidth      =   3315
   StartUpPosition =   3  '®t≤Œπw≥]≠»
   Visible         =   0   'False
   Begin VB.Timer timRefresh 
      Enabled         =   0   'False
      Left            =   960
      Top             =   120
   End
   Begin MSWinsockLib.Winsock cntWinsock 
      Index           =   0
      Left            =   360
      Top             =   120
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   393216
   End
End
Attribute VB_Name = "frmWinsock"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'================================================================
'
'           TCP/IP Communication Interface
'                                   for Winsock
'
'                               First Revision  1998/09/29
'                                      Code-By  K.Hirose
'
'================================================================
Option Explicit

'================================================================
' Connect Request
'================================================================
Private mintCount       As Integer
Private mclsTcpIp()     As TcpIpCommClass
' --------------------------------------------------------------

'================================================================
' Connect Request
'================================================================
Private Sub cntWinsock_ConnectionRequest(Index As Integer, ByVal requestID As Long)
    Err.Clear: On Local Error Resume Next
    '
    With cntWinsock(Index)
        If .State <> sckClosed Then
            .Close
        End If
        .Accept requestID&
    End With
End Sub
' --------------------------------------------------------------

'================================================================
' Data Recivie
'================================================================
Private Sub cntWinsock_DataArrival(ByRef Index As Integer, ByVal bytesTotal As Long)
    Dim lpRecv      As String
    '
    Err.Clear: On Local Error Resume Next
    '
    With cntWinsock(Index)
        .GetData lpRecv$, vbString
    End With
    '
    LibTciRecvDataSet(Index) = lpRecv$
    '
End Sub
' --------------------------------------------------------------

'================================================================
' ä«óùÇ∑ÇÈTCP/IP ClassÇìoò^
'================================================================
' Public Property Let SetClass(clsComm As TcpIpCommClass)
Public Sub subSetClass(clsComm As TcpIpCommClass)

    mintCount% = mintCount% + 1
    
    If mintCount% = 1 Then
        timRefresh.Interval = 50
        timRefresh.Enabled = True
    End If
    
    ReDim Preserve mclsTcpIp(1 To mintCount%)
    
    Set mclsTcpIp(mintCount%) = clsComm

End Sub
' --------------------------------------------------------------

Private Sub Form_Unload(Cancel As Integer)

    Dim intLp1  As Integer
    
    For intLp1% = 1 To mintCount%
    
        Set mclsTcpIp(intLp1%) = Nothing
    
    Next intLp1%
    
    mintCount% = 0
    
End Sub
' --------------------------------------------------------------

' ÉäÉtÉåÉbÉVÉÖèàóù
Private Sub timRefresh_Timer()

    Dim intLp1      As Integer
    
    If mintCount% <= 0 Then Exit Sub
    
    For intLp1% = 1 To mintCount%
        
        Call mclsTcpIp(intLp1%).TcpIpRefresh
    
    Next intLp1%

End Sub
' --------------------------------------------------------------

Private Sub Form_Load()
    
    mintCount% = 0
    
    ' âÊñ Ç©ÇÁâBÇ∑
    Me.Hide
    
End Sub
' --------------------------------------------------------------
