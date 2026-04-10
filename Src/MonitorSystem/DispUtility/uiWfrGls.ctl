VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.UserControl uiWfrGls 
   BackStyle       =   0  '透明
   ClientHeight    =   900
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   885
   ScaleHeight     =   900
   ScaleWidth      =   885
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   810
      Top             =   810
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   40
      ImageHeight     =   40
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   3
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "uiWfrGls.ctx":0000
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "uiWfrGls.ctx":1312
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "uiWfrGls.ctx":2624
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Label lblPortNo 
      BackStyle       =   0  '透明
      Caption         =   "1"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   27.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   615
      Left            =   270
      TabIndex        =   0
      Top             =   90
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Image Image1 
      Height          =   600
      Left            =   135
      Picture         =   "uiWfrGls.ctx":3936
      Top             =   135
      Visible         =   0   'False
      Width           =   600
   End
   Begin VB.Shape shpPosition 
      BackStyle       =   1  '不透明
      Height          =   870
      Index           =   2
      Left            =   0
      Shape           =   3  '圓形
      Top             =   0
      Width           =   870
   End
End
Attribute VB_Name = "uiWfrGls"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'參數設定===============

Private m_StaWfrGls As Long 'NoWfrGls,Wafer,Glass,WfrGls
Private m_PortNo As Long 'Portno

Public Enum xStaWfrGls
    [0.None] = 0
    [1.Wafer] = 1 'bit0
    [2.Glass] = 2 'bit1
    [3.WfrGls] = 3 'bit0+bit1
End Enum

'event事件====================
Event uiClick()

'Click (含圖,label,本元件) ====================

Private Sub Image1_Click()
    RaiseEvent uiClick
End Sub

Private Sub lblPortNo_Click()
    RaiseEvent uiClick
End Sub

'Private Sub UserControl_Click()
'    RaiseEvent uiClick
'End Sub


'WaferGlass變化====================

Public Property Let iStaWfrGls(ByVal StaWfrGls As xStaWfrGls)
    m_StaWfrGls = StaWfrGls
    
        Image1.Visible = (StaWfrGls > [0.None])
        lblPortNo.Visible = (StaWfrGls > [0.None])
    If StaWfrGls > 0 Then
        Image1.Picture = ImageList1.ListImages(StaWfrGls).Picture
    End If
''            UserControl.MaskPicture = ImgRbtList.ListImages(3).Picture
''            UserControl.Picture = ImgRbtList.ListImages(3).Picture


End Property

Public Property Get iStaWfrGls() As xStaWfrGls
    iStaWfrGls = m_StaWfrGls
    
End Property

'PortNo ====================


Public Property Let iPortNo(ByVal PortNo As Long)

    lblPortNo.Caption = PortNo

End Property

Public Property Get iPortNo() As Long

    iPortNo = lblPortNo.Caption

End Property

