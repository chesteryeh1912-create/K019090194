VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Begin VB.Form frmRecipeGraph 
   AutoRedraw      =   -1  'True
   BorderStyle     =   3  '¬˘Ωu©T©wπÔ∏‹§Ë∂Ù
   Caption         =   "RecipeGraph"
   ClientHeight    =   6720
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9615
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6720
   ScaleWidth      =   9615
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  '®t≤Œπw≥]≠»
   Begin VB.PictureBox picGraph 
      BackColor       =   &H8000000E&
      DragMode        =   1  '¶€∞ 
      DrawWidth       =   2
      Height          =   4935
      Left            =   120
      ScaleHeight     =   4875
      ScaleWidth      =   9315
      TabIndex        =   2
      TabStop         =   0   'False
      Top             =   600
      Width           =   9375
      Begin VB.Timer tmrDraw 
         Left            =   8640
         Top             =   120
      End
      Begin VB.Line LineMaxSpeed 
         BorderColor     =   &H000000FF&
         X1              =   1080
         X2              =   8640
         Y1              =   600
         Y2              =   600
      End
      Begin VB.Label Label3 
         BackStyle       =   0  '≥z©˙
         Caption         =   "Speed"
         Height          =   255
         Left            =   120
         TabIndex        =   6
         Top             =   1200
         Width           =   855
      End
      Begin VB.Line Line4 
         BorderWidth     =   2
         X1              =   1080
         X2              =   1080
         Y1              =   2400
         Y2              =   4080
      End
      Begin VB.Line LineSpeed0 
         BorderWidth     =   2
         X1              =   0
         X2              =   8760
         Y1              =   1440
         Y2              =   1440
      End
      Begin VB.Label Label2 
         BackStyle       =   0  '≥z©˙
         Caption         =   "Slide speed"
         Height          =   255
         Left            =   7560
         TabIndex        =   5
         Top             =   1560
         Width           =   1215
      End
      Begin VB.Line Line2 
         BorderColor     =   &H00FF00FF&
         BorderWidth     =   2
         X1              =   7080
         X2              =   7440
         Y1              =   1680
         Y2              =   1680
      End
      Begin VB.Label Label1 
         BackStyle       =   0  '≥z©˙
         Caption         =   "Head pressure"
         Height          =   255
         Left            =   7560
         TabIndex        =   4
         Top             =   4080
         Width           =   1335
      End
      Begin VB.Line Line1 
         BorderColor     =   &H0000C000&
         BorderWidth     =   2
         X1              =   7080
         X2              =   7440
         Y1              =   4200
         Y2              =   4200
      End
      Begin VB.Line LineX1 
         BorderWidth     =   2
         X1              =   1080
         X2              =   1080
         Y1              =   360
         Y2              =   1800
      End
      Begin VB.Line LineZ0 
         BorderWidth     =   2
         X1              =   0
         X2              =   8760
         Y1              =   3240
         Y2              =   3240
      End
      Begin VB.Label lblLineZ0 
         BackStyle       =   0  '≥z©˙
         Caption         =   "On Wafer"
         Height          =   255
         Left            =   120
         TabIndex        =   3
         Top             =   3000
         Width           =   855
      End
      Begin VB.Shape shpWafer 
         FillColor       =   &H00FF8080&
         FillStyle       =   0  'πÍ§ﬂ
         Height          =   135
         Left            =   1320
         Top             =   3240
         Width           =   5895
      End
      Begin VB.Line LineMax 
         BorderColor     =   &H000000FF&
         X1              =   1080
         X2              =   8640
         Y1              =   2520
         Y2              =   2520
      End
      Begin VB.Line LineMin 
         BorderColor     =   &H000000FF&
         X1              =   1080
         X2              =   8640
         Y1              =   3960
         Y2              =   3960
      End
   End
   Begin Threed.SSCommand Command_EXIT 
      Height          =   915
      Left            =   120
      TabIndex        =   0
      Tag             =   "RecipeGraphForm"
      Top             =   5640
      Width           =   1335
      _Version        =   65536
      _ExtentX        =   2355
      _ExtentY        =   1614
      _StockProps     =   78
      Caption         =   "Exit Sub"
      ForeColor       =   -2147483640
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
      AutoSize        =   1
   End
   Begin VB.Label lblCurrentRecipe 
      Appearance      =   0  '•≠≠±
      BackColor       =   &H80000001&
      BorderStyle     =   1  '≥ÊΩu©T©w
      Caption         =   "Label4"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000005&
      Height          =   375
      Left            =   1680
      TabIndex        =   7
      Top             =   120
      Width           =   3375
   End
   Begin VB.Label lblRecipeID 
      Caption         =   "Recipe ID;"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   240
      TabIndex        =   1
      Top             =   120
      Width           =   1575
   End
End
Attribute VB_Name = "frmRecipeGraph"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'============================================================================
'
'       ÉEÉFÉnÅ[îçó£ëïíu
'
'           [ frmRecipeGraph ]
'           ⁄ºÀﬂ√ﬁ∞¿Ç∏ﬁ◊Ãï\é¶Ç∑ÇÈ
'
'
'----------------------------------------------------------------------------
'
'                           First-Revision  2009/09/14 K.Okutani
'
'
'============================================================================

Option Explicit

Private Const DEF_FONT_BOLD         As Integer = True
Private Const DEF_FONT_NAME         As String = "Courier New"    '''  "ÇlÇr ÉSÉVÉbÉN"
Private Const DEF_FONT_SIZE         As Integer = 12

Private Const FORM_CAPTION_E        As String = "RecipeGraph"
Private Const FORM_CAPTION_J        As String = "RecipeGraph"    ''  "ÉåÉVÉsÉOÉâÉt"

Private Const CMD_EXIT_E            As String = "Exit Sub"
Private Const CMD_EXIT_J            As String = "Exit Sub"

Private intGraphPosX()             As Integer
Private intGraphPosZ()             As Integer
Private intGraphSpeedX()           As Integer
Private intGraphSpeedY()           As Integer



Private Sub Command_EXIT_Click()

    'é©ï™ÇÉAÉìÉçÅ[ÉhÇµÇ‹Ç∑ÅB
    Unload Me

End Sub
'----------------------------------------------------------------------------

Private Sub Form_Load()
    
    Command_EXIT.FontName = DEF_FONT_NAME$
    Command_EXIT.FontSize = DEF_FONT_SIZE%
    Command_EXIT.FontBold = DEF_FONT_BOLD%

    ' ÉtÉHÅ[ÉÄèâä˙âª
    Call subInitForm

    ' ÉtÉHÅ[ÉÄà íuê›íË
    Call CenterMovetoForm(Me)

    ' ÉtÉHÅ[ÉÄç≈ëOñ ï\é¶
    Call TopSetWindow(Me)

    Call subCreateGraphData
    
    Call tmrDraw_Timer
    
End Sub
'----------------------------------------------------------------------------

Private Sub subInitForm()
'    ' BMPÉçÅ[Éh
    Command_EXIT.Picture = LoadPicture(ToolBerBmpData(eTBR_ExitSub).strFilename)

        Me.Caption = FORM_CAPTION_E
        Command_EXIT.Caption = CMD_EXIT_E
    Command_EXIT.ToolTipText = Command_EXIT.Caption
    
    lblCurrentRecipe.Caption = g_typRecipeGraph.strRecipeID
    
End Sub
'----------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ä÷êîñºÅFsubCreateGraphData
' ã@  î\ÅF⁄ºÀﬂÇ©ÇÁ∏ﬁ◊ÃÇï\é¶Ç∑ÇÈÇΩÇﬂÇÃ√ﬁ∞¿ÇèÄîıÇ∑ÇÈ
' à¯  êîÅFñ≥Çµ
' statusÅF
' ---------------------------------------------------------------------------

Private Sub subCreateGraphData()

    Dim sngOffsetPosX      As Single
    Dim sngOffsetPosZP     As Single
    Dim sngOffsetPosZN     As Single
    Dim sngOffsetSpeedX    As Single
    Dim sngOffsetSpeedY    As Single
    Dim intLoop            As Integer
    Dim intWaferTop        As Integer
    Dim intWaferLeft       As Integer
    Dim intWaferWidth      As Integer
    Dim intWaferSize       As Integer
    Dim intMaxGraphValue   As Integer
    Dim intMinGraphValue   As Integer
    Dim intGraphSpeed0     As Integer
    Dim intMaxGraphSpeed   As Integer
    Dim sngMaxToolPosZ     As Single
    Dim sngMinToolPosZ     As Single
    Dim sngMaxToolSpeed    As Single
    
    ReDim intGraphPosX(1 To 15) As Integer
    ReDim intGraphPosZ(1 To 15) As Integer
    ReDim intGraphSpeedX(1 To 12) As Integer
    ReDim intGraphSpeedY(1 To 12) As Integer

    Call subGetToolValue(sngMaxToolPosZ!, sngMinToolPosZ!, sngMaxToolSpeed!)
    intWaferSize% = fncGetWaferSize%
    intWaferTop% = shpWafer.Top
    intWaferLeft% = shpWafer.Left
    intWaferWidth% = shpWafer.Width
    intMaxGraphValue% = LineMax.Y1
    intMinGraphValue% = LineMin.Y1
    intGraphSpeed0 = LineSpeed0.Y1
    intMaxGraphSpeed = LineMaxSpeed.Y1
    
    If intWaferSize% > 0 Then
        'â¡à≥∂∞ÃﬁÇÃXç¿ïWíËã`
        sngOffsetPosX! = intWaferWidth% / intWaferSize%
        For intLoop% = 1 To UBound(intGraphPosX)
            Select Case intLoop%
                Case Is < 4
                    intGraphPosX%(intLoop%) = Val(g_typRecipeGraph.strRecipeData$(1, 1)) _
                                              * sngOffsetPosX! + intWaferLeft
                Case 4 To 13
                    intGraphPosX%(intLoop%) = Val(g_typRecipeGraph.strRecipeData$(2, intLoop% + 24)) _
                                              * sngOffsetPosX! + intWaferLeft
                Case Is > 13
                    intGraphPosX%(intLoop%) = Val(g_typRecipeGraph.strRecipeData$(1, 13)) _
                                              * sngOffsetPosX! + intWaferLeft
                Case Else
                    intGraphPosX%(intLoop%) = intGraphPosX%(intLoop% - 1)
            End Select
        Next
    End If
    
    If (sngMaxToolPosZ! <> 0) And (sngMinToolPosZ! <> 0) Then
        'â¡à≥∂∞ÃﬁÇÃYç¿ïWíËã`
        sngOffsetPosZP! = (intWaferTop% - intMaxGraphValue%) / sngMaxToolPosZ!
        sngOffsetPosZN! = (intMinGraphValue% - intWaferTop%) / sngMinToolPosZ!
        
        For intLoop% = 1 To UBound(intGraphPosZ)
            Select Case intLoop%
                Case 1
                    If intGraphPosZ%(intLoop%) < 0 Then
                        intGraphPosZ%(intLoop%) = Val(g_typRecipeGraph.strRecipeData(2, 14)) _
                                                    * sngOffsetPosZN! + intWaferTop%
                    Else
                        intGraphPosZ%(intLoop%) = Val(g_typRecipeGraph.strRecipeData(2, 14)) _
                                                    * sngOffsetPosZP! + intWaferTop%
                    End If
                Case 2 To 14
                    If intGraphPosZ%(intLoop%) < 0 Then
                        intGraphPosZ%(intLoop%) = Val(g_typRecipeGraph.strRecipeData(2, intLoop% - 1)) _
                                                    * sngOffsetPosZN! + intWaferTop%
                    Else
                        intGraphPosZ%(intLoop%) = Val(g_typRecipeGraph.strRecipeData(2, intLoop% - 1)) _
                                                    * sngOffsetPosZP! + intWaferTop%
                    End If
                
                Case Else
                    intGraphPosZ%(intLoop%) = intGraphPosZ%(intLoop% - 1)
            End Select
            
        Next
    End If
    
    If intWaferSize% > 0 Then
        sngOffsetSpeedX! = intWaferWidth% / intWaferSize%
        For intLoop% = 1 To UBound(intGraphSpeedX)
            Select Case intLoop%
                Case 12
                    intGraphSpeedX%(intLoop%) = Val(g_typRecipeGraph.strRecipeData(1, 13)) _
                                                * sngOffsetSpeedX! + intWaferLeft%
                Case Else
                    intGraphSpeedX%(intLoop%) = Val(g_typRecipeGraph.strRecipeData(1, intLoop%)) _
                                                * sngOffsetSpeedX! + intWaferLeft%
            End Select
        Next
    End If
    
    If sngMaxToolSpeed! <> 0 Then
        sngOffsetSpeedY! = (intGraphSpeed0% - intMaxGraphSpeed%) / sngMaxToolSpeed!
        For intLoop% = 1 To UBound(intGraphSpeedY)
            Select Case intLoop%
                Case 12
                    intGraphSpeedY%(intLoop%) = intGraphSpeed0% - Val(g_typRecipeGraph.strRecipeData(1, 38)) _
                                                * sngOffsetSpeedY!
                Case Else
                    intGraphSpeedY%(intLoop%) = intGraphSpeed0% - Val(g_typRecipeGraph.strRecipeData(1, intLoop% + 25)) _
                                                * sngOffsetSpeedY!
            End Select
        Next
    End If

End Sub
'----------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ä÷êîñºÅFsubDrawGraph
' ã@  î\ÅF∏ﬁ◊Ã√ﬁ∞¿Ç©ÇÁÅA∏ﬁ◊Ãï\é¶ÇçsÇ§
' à¯  êîÅFñ≥Çµ
' statusÅF
' ---------------------------------------------------------------------------
Private Sub subDrawGraph()
    Dim intVLine        As Integer
    Dim intLoop         As Integer
    
    'â¡à≥é≤ÇÃï`âÊ
    For intLoop% = 1 To UBound(intGraphPosX) - 1
        picGraph.Line (intGraphPosX%(intLoop%), intGraphPosZ%(intLoop%))- _
                 (intGraphPosX%(intLoop% + 1), intGraphPosZ%(intLoop% + 1)), RGB(0, 192, 0)
    Next
    
    For intLoop% = 1 To UBound(intGraphSpeedX) - 1
        picGraph.Line (intGraphSpeedX%(intLoop%), intGraphSpeedY(intLoop%))- _
                 (intGraphSpeedX(intLoop% + 1), intGraphSpeedY%(intLoop%)), RGB(255, 0, 255)
        If intLoop% <= UBound(intGraphSpeedX) - 2 Then
            picGraph.Line -(intGraphSpeedX(intLoop% + 1), intGraphSpeedY(intLoop% + 1)), RGB(255, 0, 255)
        End If
    Next
                
End Sub


' ---------------------------------------------------------------------------
' ä÷êîñºÅFfncGetWaferSize
' ã@  î\ÅF⁄ºÀﬂï“èWâÊñ Ç≈ëIëÇ≥ÇÍÇƒÇ¢ÇÈwaferÇÃSizeÇï‘Ç∑
' à¯  êîÅFñ≥Çµ
' statusÅF
' ---------------------------------------------------------------------------
Private Function fncGetWaferSize() As Integer

Dim intWaferType        As Integer '0:ëïíuÇ≈ê›íËÇ≈Ç´ÇÈè¨Ç≥Ç¢ï˚ 1:ëÂÇ´Ç¢ï˚
Dim intWaferSize        As Integer 'é¿ç€ÇÃê°ñ@ÇmmÇ≈ï‘Ç∑
Dim strModel            As String
Dim intRecipeItem       As Integer
Dim intRecipeId         As Integer

    strModel$ = g_typSystemParam.typEquipment.strEquipmentModel$
    intRecipeItem% = frmRecipeEdit.CmbRecipeType.ListIndex%
    intRecipeId% = frmRecipeEdit.gridRecipeOffLine(0).Row
    
    If intRecipeItem% < 1 Then
        If intRecipeId% <= DEFP_RECIPE_MAX Then
            'ëïíuÇ≈ê›íËÇ≈Ç´ÇÈè¨Ç≥Ç¢ï˚ÇÃWafer size
            intWaferType% = 0
        Else
            intWaferType% = 1
        End If
    ElseIf intRecipeItem% = 1 Then
        intWaferType% = 0
    Else
        intWaferType% = 1
    End If
    
    'ZZZ hyo
    intWaferType% = 1

    
    Select Case strModel$
        Case "8101"
            If intWaferType% = 0 Then
                intWaferSize% = 150
            Else
                intWaferSize% = 200
            End If

        Case "12102"
            If intWaferType% = 0 Then
                intWaferSize% = 200
            Else
                intWaferSize% = 300
            End If
            
        Case Else
            intWaferSize% = 0
    End Select
    
    fncGetWaferSize = intWaferSize
    
End Function

' ---------------------------------------------------------------------------
' ä÷êîñºÅFsubGetToolValue
' ã@  î\ÅFÀﬂ∞ŸÇÃç≈ëÂê›íËë¨ìxÅAâ¡à≥ÇÃëïíuå≈óLílÇï‘Ç∑
' à¯  êîÅFZé≤ê›íËÇÃç≈ëÂÅAç≈è¨ílÅ@ë¨ìxÇÃç≈ëÂíl
' statusÅF
' ---------------------------------------------------------------------------
Private Sub subGetToolValue(ByRef sngMaxZ As Single, ByRef sngMinZ As Single, _
                                 ByRef sngMaxSpeed As Single)
                                 
Dim strModel            As String
Dim intReturn           As Integer

    strModel$ = g_typSystemParam.typEquipment.strEquipmentModel$
    
    Select Case strModel$
        Case "8101"
            sngMaxZ! = 20#
            sngMinZ! = -20#
            sngMaxSpeed! = 40#
        
        Case "12102"
            sngMaxZ! = 20#
            sngMinZ! = -25#
            sngMaxSpeed! = 10#
        
        Case Else
            sngMaxZ! = 40#
            sngMinZ! = -40#
            sngMaxSpeed! = 65#
    End Select
                 
End Sub

Private Sub tmrDraw_Timer()
    
    tmrDraw.Interval = 1000
    Call subDrawGraph

End Sub
