VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Begin VB.Form frmOHT 
   BorderStyle     =   3  '¬˘Ωu©T©wπÔ∏‹§Ë∂Ù
   Caption         =   "OHT Monitor"
   ClientHeight    =   9105
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   7260
   ControlBox      =   0   'False
   ForeColor       =   &H80000008&
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   2  '¶€≠qΩ’¶‚ΩL
   ScaleHeight     =   9105
   ScaleWidth      =   7260
   Tag             =   "OHTForm"
   Visible         =   0   'False
   Begin VB.Timer timMain 
      Left            =   0
      Top             =   0
   End
   Begin VB.Frame frmAll 
      BorderStyle     =   0  '®S¶≥ÆÿΩu
      Height          =   9075
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   7215
      Begin Threed.SSCommand ExitButton 
         Height          =   915
         Left            =   720
         TabIndex        =   3
         Top             =   7995
         Width           =   1335
         _Version        =   65536
         _ExtentX        =   2355
         _ExtentY        =   1614
         _StockProps     =   78
         Caption         =   "Exit"
         ForeColor       =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   12
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Font3D          =   2
         Outline         =   0   'False
      End
      Begin Threed.SSPanel pnlTitle 
         Height          =   9075
         Left            =   0
         TabIndex        =   1
         Top             =   0
         Width           =   7215
         _Version        =   65536
         _ExtentX        =   12726
         _ExtentY        =   16007
         _StockProps     =   15
         ForeColor       =   32768
         BackColor       =   12648384
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   16.5
            Charset         =   0
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelWidth      =   2
         BorderWidth     =   1
         BevelInner      =   1
         RoundedCorners  =   0   'False
         FloodShowPct    =   -1  'True
         Font3D          =   2
         Alignment       =   6
         Begin VB.CommandButton cmdBit 
            Caption         =   "Bit15"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   735
            Index           =   15
            Left            =   4320
            Style           =   1  'πœ§˘•~∆[
            TabIndex        =   35
            Top             =   7080
            Width           =   2775
         End
         Begin VB.CommandButton cmdBit 
            Caption         =   "Bit14"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   735
            Index           =   14
            Left            =   4320
            Style           =   1  'πœ§˘•~∆[
            TabIndex        =   34
            Top             =   6240
            Width           =   2775
         End
         Begin VB.CommandButton cmdBit 
            Caption         =   "Bit13"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   735
            Index           =   13
            Left            =   4320
            Style           =   1  'πœ§˘•~∆[
            TabIndex        =   33
            Top             =   5400
            Width           =   2775
         End
         Begin VB.CommandButton cmdBit 
            Caption         =   "Bit12"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   735
            Index           =   12
            Left            =   4320
            Style           =   1  'πœ§˘•~∆[
            TabIndex        =   32
            Top             =   4560
            Width           =   2775
         End
         Begin VB.CommandButton cmdBit 
            Caption         =   "Bit11"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   735
            Index           =   11
            Left            =   4320
            Style           =   1  'πœ§˘•~∆[
            TabIndex        =   31
            Top             =   3720
            Width           =   2775
         End
         Begin VB.CommandButton cmdBit 
            Caption         =   "Bit10"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   735
            Index           =   10
            Left            =   4320
            Style           =   1  'πœ§˘•~∆[
            TabIndex        =   30
            Top             =   2880
            Width           =   2775
         End
         Begin VB.CommandButton cmdBit 
            Caption         =   "Bit09"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   735
            Index           =   9
            Left            =   4320
            Style           =   1  'πœ§˘•~∆[
            TabIndex        =   29
            Top             =   2040
            Width           =   2775
         End
         Begin VB.CommandButton cmdBit 
            Caption         =   "Bit08"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   735
            Index           =   8
            Left            =   4320
            Style           =   1  'πœ§˘•~∆[
            TabIndex        =   28
            Top             =   1200
            Width           =   2775
         End
         Begin VB.CommandButton cmdBit 
            Caption         =   "Bit07"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   735
            Index           =   7
            Left            =   720
            Style           =   1  'πœ§˘•~∆[
            TabIndex        =   27
            Top             =   7080
            Width           =   2775
         End
         Begin VB.CommandButton cmdBit 
            Caption         =   "Bit06"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   735
            Index           =   6
            Left            =   720
            Style           =   1  'πœ§˘•~∆[
            TabIndex        =   26
            Top             =   6240
            Width           =   2775
         End
         Begin VB.CommandButton cmdBit 
            Caption         =   "Bit05"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   735
            Index           =   5
            Left            =   720
            Style           =   1  'πœ§˘•~∆[
            TabIndex        =   25
            Top             =   5400
            Width           =   2775
         End
         Begin VB.CommandButton cmdBit 
            Caption         =   "Bit04"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   735
            Index           =   4
            Left            =   720
            Style           =   1  'πœ§˘•~∆[
            TabIndex        =   24
            Top             =   4560
            Width           =   2775
         End
         Begin VB.CommandButton cmdBit 
            Caption         =   "Bit03"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   735
            Index           =   3
            Left            =   720
            Style           =   1  'πœ§˘•~∆[
            TabIndex        =   23
            Top             =   3720
            Width           =   2775
         End
         Begin VB.CommandButton cmdBit 
            Caption         =   "Bit02"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   735
            Index           =   2
            Left            =   720
            Style           =   1  'πœ§˘•~∆[
            TabIndex        =   22
            Top             =   2880
            Width           =   2775
         End
         Begin VB.CommandButton cmdBit 
            Caption         =   "Bit01"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   735
            Index           =   1
            Left            =   720
            Style           =   1  'πœ§˘•~∆[
            TabIndex        =   21
            Top             =   2040
            Width           =   2775
         End
         Begin VB.CommandButton cmdBit 
            Caption         =   "Bit00"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   735
            Index           =   0
            Left            =   720
            Style           =   1  'πœ§˘•~∆[
            TabIndex        =   20
            Top             =   1200
            Width           =   2775
         End
         Begin VB.ComboBox cmbSelect 
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   15.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   435
            Left            =   720
            Style           =   2  '≥ÊØ¬§U©‘¶°
            TabIndex        =   2
            Tag             =   "ManualOpeForm"
            Top             =   360
            Width           =   5415
         End
         Begin Threed.SSCommand ResetButton 
            Height          =   915
            Left            =   3630
            TabIndex        =   36
            Top             =   7995
            Width           =   1335
            _Version        =   65536
            _ExtentX        =   2355
            _ExtentY        =   1614
            _StockProps     =   78
            Caption         =   "E84 Reset"
            ForeColor       =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Font3D          =   2
            Outline         =   0   'False
         End
         Begin Threed.SSCommand ContinueButton 
            Height          =   915
            Left            =   5385
            TabIndex        =   37
            Top             =   7995
            Width           =   1335
            _Version        =   65536
            _ExtentX        =   2355
            _ExtentY        =   1614
            _StockProps     =   78
            Caption         =   "Continue"
            ForeColor       =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Font3D          =   2
            Outline         =   0   'False
         End
         Begin VB.Label lblDir 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00C0FFC0&
            Caption         =   "Dir"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Index           =   15
            Left            =   3750
            TabIndex        =   19
            Top             =   7245
            Width           =   495
         End
         Begin VB.Label lblDir 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00C0FFC0&
            Caption         =   "Dir"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Index           =   14
            Left            =   3750
            TabIndex        =   18
            Top             =   6405
            Width           =   495
         End
         Begin VB.Label lblDir 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00C0FFC0&
            Caption         =   "Dir"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Index           =   13
            Left            =   3750
            TabIndex        =   17
            Top             =   5565
            Width           =   495
         End
         Begin VB.Label lblDir 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00C0FFC0&
            Caption         =   "Dir"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Index           =   12
            Left            =   3750
            TabIndex        =   16
            Top             =   4725
            Width           =   495
         End
         Begin VB.Label lblDir 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00C0FFC0&
            Caption         =   "Dir"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Index           =   11
            Left            =   3750
            TabIndex        =   15
            Top             =   3885
            Width           =   495
         End
         Begin VB.Label lblDir 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00C0FFC0&
            Caption         =   "Dir"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Index           =   10
            Left            =   3750
            TabIndex        =   14
            Top             =   3045
            Width           =   495
         End
         Begin VB.Label lblDir 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00C0FFC0&
            Caption         =   "Dir"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Index           =   9
            Left            =   3750
            TabIndex        =   13
            Top             =   2205
            Width           =   495
         End
         Begin VB.Label lblDir 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00C0FFC0&
            Caption         =   "Dir"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Index           =   8
            Left            =   3750
            TabIndex        =   12
            Top             =   1365
            Width           =   495
         End
         Begin VB.Label lblDir 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00C0FFC0&
            Caption         =   "Dir"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Index           =   7
            Left            =   150
            TabIndex        =   11
            Top             =   7245
            Width           =   495
         End
         Begin VB.Label lblDir 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00C0FFC0&
            Caption         =   "Dir"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Index           =   6
            Left            =   150
            TabIndex        =   10
            Top             =   6405
            Width           =   495
         End
         Begin VB.Label lblDir 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00C0FFC0&
            Caption         =   "Dir"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Index           =   5
            Left            =   150
            TabIndex        =   9
            Top             =   5565
            Width           =   495
         End
         Begin VB.Label lblDir 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00C0FFC0&
            Caption         =   "Dir"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Index           =   4
            Left            =   150
            TabIndex        =   8
            Top             =   4725
            Width           =   495
         End
         Begin VB.Label lblDir 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00C0FFC0&
            Caption         =   "Dir"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Index           =   3
            Left            =   150
            TabIndex        =   7
            Top             =   3885
            Width           =   495
         End
         Begin VB.Label lblDir 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00C0FFC0&
            Caption         =   "Dir"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Index           =   2
            Left            =   150
            TabIndex        =   6
            Top             =   3045
            Width           =   495
         End
         Begin VB.Label lblDir 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00C0FFC0&
            Caption         =   "Dir"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Index           =   1
            Left            =   150
            TabIndex        =   5
            Top             =   2205
            Width           =   495
         End
         Begin VB.Label lblDir 
            Alignment       =   2  '∏m§§πÔªÙ
            BackColor       =   &H00C0FFC0&
            Caption         =   "Dir"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Index           =   0
            Left            =   150
            TabIndex        =   4
            Top             =   1365
            Width           =   495
         End
      End
   End
End
Attribute VB_Name = "frmOHT"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'============================================================================
'
'       ÉEÉFÉnÅ[îçó£ëïíu
'
'           [ frmOHT ]
'
'
'
'----------------------------------------------------------------------------
'
'                           First-Revision  2013/12/02
'
'============================================================================
Option Explicit

'============================================================================
' íËêî
'============================================================================
' *** PasswordîFèÿóp
Private Const DEFP_MY_PWFUNCNO  As Integer = 300        ' ÉÇÉjÉ^èIóπÇÃã@î\î‘çÜ

Private Const DEFP_DiR_OUT      As String = "->OHT"
Private Const DEFP_DiR_IN       As String = "OHT->"

'============================================================================
' ïœêî
'============================================================================
Private WithEvents m_frmPassIn  As frmPasswordInput     ' ÉpÉXÉèÅ[Éhì¸óÕÉtÉHÅ[ÉÄÇ÷ÇÃéQè∆
Attribute m_frmPassIn.VB_VarHelpID = -1

Private m_hPassIn               As Integer
Private m_intAuthState          As Integer              ' îFèÿèÛë‘Åi0:Ç‹Çæ 1:îFèÿíÜ 2:îFèÿçœÇ›)

Private m_intSelectNo           As Integer              ' ëIëî‘çÜ

Public Sub DisplayForm()

    ' ïœêîêÈåæ
    Dim intLevel        As Integer
    Dim intResult       As Integer

    If m_intAuthState = AUTH_NONE Then
        Me.Enabled = False
        ' PassInÇÃêVÇµÇ¢ÉnÉìÉhÉãÇéÊìæÇ∑ÇÈÅB
        m_hPassIn = GetNewPassInHandle()
        ' PassInÉtÉHÅ[ÉÄÇ÷ÇÃéQè∆ÇéÊìæÇ∑ÇÈÅB
        Set m_frmPassIn = GetPassInFormInstance(m_hPassIn)
        ' îFèÿÉåÉxÉãÇÃéÊìæ
        intLevel = GetFunctionPasswordLevel(DEFP_MY_PWFUNCNO)
        ' ÉpÉXÉèÅ[Éhì¸óÕÉ`ÉFÉbÉNÇçsÇ§
        intResult = Password.PasswordCheck(m_hPassIn, intLevel, , , , Me)
        If intResult = 0 Then
            If m_intAuthState = AUTH_NONE Then      ' îFèÿíÜÇ…
                m_intAuthState = AUTH_NOW
            End If
        Else
            Call m_frmPassIn_AuthTerminate(PASS_AUTH_NG)
        End If
    End If
    Call zsubInitRcpCombo
    Call CenterMovetoForm(Me)
    Me.Top = m_Screen.sngHeight - Me.Height - frmSystemMenu.Height
    timMain.Interval = 500
    timMain.Enabled = True

End Sub
'----------------------------------------------------------------------------

Private Sub m_frmPassIn_AuthTerminate(intResult As PasswordAuthResultConst)

    'ÉnÉìÉhÉãÇÃäJï˙
    Call Password.ReleasePassInHandle(m_hPassIn)
    Set m_frmPassIn = Nothing

    Me.Enabled = True
    Select Case intResult
    Case PASS_AUTH_NG
        m_intAuthState = AUTH_NONE
        'èIóπÇ∑ÇÈ
        Unload Me
        Exit Sub
    Case PASS_AUTH_OK
        m_intAuthState = AUTH_FINISHED
    Case PASS_AUTH_SUPERUSER
        m_intAuthState = AUTH_FINISHED
    End Select

End Sub
'----------------------------------------------------------------------------

Private Sub ExitButton_Click()

    ' èIóπ
    timMain.Enabled = False
    Unload Me

End Sub

Private Sub ResetButton_Click()

    ' ÉäÉZÉbÉgóvãÅ ON
    g_clsOHT.ResetReq(m_intSelectNo) = True
    
    ' ÉIÉyÉåÅ[É^ëÄçÏÉCÉxÉìÉgïÒçê
    Call SetHostEvent_OperatorCmd(E_OperatorCmd.E84Reset_OP)

End Sub

' Ins. 2015/11/05 by Y.Tanabe ***>
Private Sub ContinueButton_Click()

    ' Access Mode Violation åpë±óvãÅ ON
    g_clsOHT.ContinueReq(m_intSelectNo) = True
    
    ' ÉIÉyÉåÅ[É^ëÄçÏÉCÉxÉìÉgïÒçê
    Call SetHostEvent_OperatorCmd(E_OperatorCmd.AccessViolationContnue_OP)
    
End Sub
' <***

Private Sub cmbSelect_Click()

    m_intSelectNo = cmbSelect.ListIndex
    Call zsubInitBitButton
    Call getBitButton

End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)

    Call OperationKeyPanelService(KeyCode, Shift)

End Sub
'----------------------------------------------------------------------------

Private Sub Form_Load()

    Dim intLp       As Integer

    ' àÍâûÉIÉuÉWÉFÉNÉgÇÃóLñ≥ÇämîFÇ∑ÇÈ
    If g_clsOHT Is Nothing Then
        Exit Sub
    End If
    For intLp = cmdBit.LBound To cmdBit.UBound
        cmdBit(intLp).Caption = ""
    Next intLp
    ExitButton.Picture = LoadPicture(ToolBerBmpData(eTBR_ExitSub).strFilename)
    ExitButton.ToolTipText = ToolBerBmpData(eTBR_ExitSub).strText
    ResetButton.Picture = LoadPicture(ToolBerBmpData(eTBR_Clear).strFilename)
    ResetButton.ToolTipText = "Reset"
    ' Ins. 2015/11/05 by Y.Tanabe ***>
    ContinueButton.Picture = LoadPicture(ToolBerBmpData(eTBR_Continue).strFilename)
    ContinueButton.ToolTipText = "Access Mode Violation Continue"
    ' <***

    ' îFèÿÇ‹Çæ
    m_intAuthState = AUTH_NONE

End Sub

Private Sub zsubInitRcpCombo()

    Call setRcpCombo
    Call zsubInitBitButton
    Call getBitButton

End Sub

Private Sub setRcpCombo()

    Dim intLp   As Integer
    Dim strCmb  As String

    cmbSelect.Clear
    With g_clsOHT
        For intLp = 0 To .Max() - 1
            strCmb = CStr(.TextPortNo(intLp))
            strCmb = strCmb & ". " & .TextPortName(intLp)
            cmbSelect.AddItem strCmb
        Next intLp
    End With
    cmbSelect.ListIndex = m_intSelectNo

End Sub

Private Sub zsubInitBitButton()

    Dim intLp   As Integer

    With g_clsOHT
        For intLp = 0 To 15
            cmdBit(intLp).Caption = .TextBitName(m_intSelectNo, intLp)
            If (cmdBit(intLp).Caption = "") Or (Left(cmdBit(intLp).Caption, 1) = "@") Then
                cmdBit(intLp).Enabled = False
            Else
                cmdBit(intLp).Enabled = True
            End If
            If .TextDirection(m_intSelectNo, intLp) = DEFP_DiR_OUT Then
                lblDir(intLp).ForeColor = &HFF00FF
                lblDir(intLp).Caption = "OUT"
            ElseIf .TextDirection(m_intSelectNo, intLp) = DEFP_DiR_IN Then
                lblDir(intLp).ForeColor = &HFF0000
                lblDir(intLp).Caption = "IN"
            Else
                lblDir(intLp).ForeColor = vbButtonText
                lblDir(intLp).Caption = "---"
            End If
        Next intLp
    End With

End Sub

Private Sub getBitButton()
    
    Dim intLp       As Integer
    Dim intWord     As Integer
    Dim lngAddr     As Long
    Dim intVldBit   As Integer
    Dim intVioBit   As Integer

    With g_clsOHT
        intWord = .Data(m_intSelectNo)
        For intLp = 0 To 15
            If LBitGet(intWord, intLp) Then
                cmdBit(intLp).BackColor = vbYellow
            Else
                cmdBit(intLp).BackColor = vbButtonFace
            End If
        Next intLp
        intVldBit = .TextValidBit(m_intSelectNo)
        If intWord And intVldBit Then
            ResetButton.Enabled = False
        Else
            ResetButton.Enabled = True
        End If
        ' Ins. 2015/11/05 by Y.Tanabe ***>
        intWord = .Data2(m_intSelectNo)
        intVioBit = .ViolationBit(m_intSelectNo)
        If intWord And intVioBit Then
            ContinueButton.Enabled = True
        Else
            ContinueButton.Enabled = False
        End If
        ' <***
    End With

End Sub

' ---------------------------------------------------------------------------
' ä÷êîñºÅFzsubErrLog
' ã@  î\ÅF”ºﬁ≠∞ŸêÍóp¥◊∞€∏ﬁ◊Ø ﬂ∞ä÷êî
' à¯  êîÅFString  : €∏ﬁï∂éöóÒ(”ºﬁ≠∞Ÿñº)
' Å@  Å@ÅFBoolean : ¥◊∞ópÃ◊∏ﬁ
' ---------------------------------------------------------------------------
Private Sub zsubErrLog(ByVal strModName As String, _
                       ByVal lngErrNum As Long, _
                       ByVal strErrSrc As String, _
                       ByVal strErrDesc As String)

    Dim strLog  As String

    If strModName = "" Then Exit Sub          ' ëŒè€√ﬁ∞¿ñ≥Çµ

    strLog = strModName & ": Error Occured "


    Call GS_LogError("frmOHT." & strLog, lngErrNum, strErrSrc, strErrDesc)
    
End Sub

' ---------------------------------------------------------------------------
' ä÷êîñºÅFzsubLog
' ã@  î\ÅF”ºﬁ≠∞ŸêÍóp€∏ﬁ◊Ø ﬂ∞ä÷êî
' à¯  êîÅFString  : €∏ﬁï∂éöóÒ(”ºﬁ≠∞Ÿñº)
' Å@  Å@ÅFString  : €∏ﬁï∂éöóÒ(è⁄ç◊)
' Å@  Å@ÅFBoolean : ¥◊∞ópÃ◊∏ﬁ
' ---------------------------------------------------------------------------
Private Sub zsubLog(ByVal strModName As String, _
           Optional ByVal strDesc As String = "", _
           Optional ByVal blnErr As Boolean = False)

    Dim strLog  As String
    Dim strFail As String

    If strModName = "" Then Exit Sub         ' ëŒè€√ﬁ∞¿ñ≥Çµ

    If blnErr Then

        strFail = ": ProcessFail "

    Else
        strFail = ""
    End If

    strLog = strModName & strFail & strDesc

    Call GS_LogEvt("frmOHT." & strLog, blnErr)

End Sub


Private Sub timMain_Timer()

    Call getBitButton

End Sub
