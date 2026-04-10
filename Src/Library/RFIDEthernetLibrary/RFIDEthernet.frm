VERSION 5.00
Begin VB.Form frmRFIDEthernet 
   Caption         =   "Form1"
   ClientHeight    =   645
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   1740
   LinkTopic       =   "Form1"
   ScaleHeight     =   645
   ScaleWidth      =   1740
   StartUpPosition =   3  '系統預設值
   Begin VB.Timer timMainTimer 
      Enabled         =   0   'False
      Left            =   120
      Top             =   120
   End
End
Attribute VB_Name = "frmRFIDEthernet"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' =============================================================================
'   Copyright(C) SEFA Technology,Inc.
'
'           frmRFIDEthernet   RFIDEthernet.frm
'
'           RFID Ethernet Interface Form
'
'
'                               First Revision  Hirami Yuichi 2013/01/25
'
' =============================================================================
Option Explicit

