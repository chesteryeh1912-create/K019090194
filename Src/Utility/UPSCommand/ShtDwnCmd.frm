VERSION 5.00
Begin VB.Form ShtDwnCmd 
   Caption         =   "Shut Down Request"
   ClientHeight    =   1170
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4065
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1170
   ScaleWidth      =   4065
   StartUpPosition =   3  'Windows ‚ÌŠù’è’l
   Begin VB.Label MessageLabel 
      Caption         =   "Shut Down Command Start"
      BeginProperty Font 
         Name            =   "‚l‚r ‚oƒSƒVƒbƒN"
         Size            =   12
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   480
      TabIndex        =   0
      Top             =   360
      Width           =   3015
   End
End
Attribute VB_Name = "ShtDwnCmd"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub Form_Load()
    Dim blnSts  As Boolean
    '
    blnSts = blnRead_UPSSetting()
    '
    If blnSts = True Then
        blnSts = blnAppli_ShutDownRequest()
    End If
    '
    If blnSts = True Then
        End
    End If
    '
End Sub
