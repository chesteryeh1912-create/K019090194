VERSION 5.00
Begin VB.Form frmMelsecEthernet 
   Caption         =   "Form1"
   ClientHeight    =   585
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   1725
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   585
   ScaleWidth      =   1725
   StartUpPosition =   3  'Windows ‚ÌŠù’è’l
   Visible         =   0   'False
   Begin VB.Timer timMainTimer 
      Enabled         =   0   'False
      Left            =   135
      Top             =   90
   End
End
Attribute VB_Name = "frmMelsecEthernet"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' =============================================================================
'   Copyright(C) SEFA Technology,Inc.
'
'           frmMelsecEthernet   MelsecEthernet.frm
'
'           Melsec Ethernet Interface Form
'
'
'                               First Revision  Hideharu Tozawa 2003/04/25
'                               Second Revision Masato Nakahara 2006/12/12
'
' =============================================================================
Option Explicit

'Private m_clsMelsecEthernet As MelsecEthernetClass
'----------------------------------------------------------------

'' Class‚ÌŠ„“–
'Public Sub subSetMelsecClass(clsMelsecEthernet As MelsecEthernetClass)
'
'    Set m_clsMelsecEthernet = clsMelsecEthernet
'
'End Sub
'----------------------------------------------------------------

'' Unload
'Private Sub Form_Unload(Cancel As Integer)
'
'    Set m_clsMelsecEthernet = Nothing
'
'End Sub
'----------------------------------------------------------------

'' Main Timer
'Private Sub timMainTimer_Timer()
'
'    timMainTimer.Enabled = False
'
'    Call m_clsMelsecEthernet.subMelsecMainLoop
'
'    timMainTimer.Enabled = True
'
'End Sub
'----------------------------------------------------------------
