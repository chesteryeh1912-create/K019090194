Attribute VB_Name = "P_FormCondition"
'============================================================================
'
'       DSTI K2-Project.
'
'           [ FormCondition ]
'
'           フォームスタイル設定モジュール(ローカルプロジェクト)
'
'----------------------------------------------------------------------------
'
'               For DSTI    1st Revision  2002/07/13
'                                  Code-By  K.Takeuchi
'
'============================================================================
Option Explicit
'============================================================================
'   定数の定義
'============================================================================
Public Const DEF_LITEYELLOW         As Long = &HCCFFFF
Public Const DEF_LITEGREEN          As Long = &HCCFFCC
Public Const DEF_DARK_RED           As Long = &HC0&
Public Const DEF_WHITE_YELLOW       As Long = &HC0FFFF
Public Const DEF_DARK_BLUE          As Long = &HFF0000
Public Const DEF_BLUE               As Long = &HEEEEAA
Public Const DEF_GREEN              As Long = &H80FF80   '&HFF00&
Public Const DEF_PURPLE             As Long = &HFF00FF   '&HFF80FF
Public Const DEF_LITEGRAY           As Long = &HC0C0C0   '&HE0E0E0
Public Const DEF_HEAVYGRAY          As Long = &H808080
Public Const DEF_BLUE_GREEN         As Long = &HCCFF00
Public Const DEF_RED                As Long = &HFF&
Public Const DEF_YELLOW             As Long = &H80FFFF
Public Const DEF_ORANGE             As Long = &H80C0FF
Public Const DEF_LITEBLUE           As Long = &HEEEECC
Public Const DEF_LITEPINK           As Long = &HCCCCFF
Public Const DEF_DARKPINK           As Long = &H8080FF
Public Const DEF_LITEPINK2          As Long = &HFFC0FF
Public Const DEF_DARKPINK2          As Long = &HFF80FF
Public Const DEF_LITEPURPLE         As Long = &HFFAAFF
Public Const DEF_DARKPURPLE         As Long = &HFF80FF
Public Const DEF_BLACK              As Long = &H0&
Public Const DEF_WHITE              As Long = &H80000005
Public Const DEF_PRUSSIAN_BLUE      As Long = &H800000
Public Const DEF_SYSTEM_GREEN       As Long = &HFF00&
Public Const DEF_SYSTEM_RED         As Long = &HFF&
Public Const DEF_SYSTEM_GRAY        As Long = &H8000000F

Public Const DEF_GRIDFONTSIZE       As Integer = 14
Public Const DEF_GRIDFONTNAME       As String = "Courier New"   '''''  "times new roman"

Public Const DEF_GRIDFONTSIZE_J     As Integer = 12
Public Const DEF_GRIDFONTNAME_J     As String = "Courier New"    '''''  "ＭＳ ゴシック"

'============================================================================
'   変数の定義
'============================================================================
Public objReference                 As Object
Public objFormReference             As Object
'----------------------------------------------------------------------------

' フォントの属性設定
Public Sub subSetFontAttribute(objControl As Object)
    Dim intLp As Integer
    
    For intLp% = objControl.LBound To objControl.UBound

        objControl(intLp%).Font.Size = DEF_GRIDFONTSIZE%
        objControl(intLp%).Font.Name = DEF_GRIDFONTNAME_J$
    
    Next

End Sub
'----------------------------------------------------------------------------

' 3Dフォントの属性設定
Public Sub subSetFont3DAttribute(objControl As Object)
    Dim intLp As Integer
    
    For intLp% = objControl.LBound To objControl.UBound

        objControl(intLp%).Font.Size = DEF_GRIDFONTSIZE_J%
        objControl(intLp%).Font.Name = DEF_GRIDFONTNAME_J$

        objControl(intLp%).Font3D = 1
    Next

End Sub
'----------------------------------------------------------------------------

' テキストボックスの属性設定
Public Sub subSetTextBoxAttribute(objControl As Object)
    Dim intLp As Integer
    
    For intLp% = objControl.LBound To objControl.UBound

        objControl(intLp%).Font.Size = DEF_GRIDFONTSIZE_J%
        objControl(intLp%).Font.Name = DEF_GRIDFONTNAME_J$

    Next

End Sub
'----------------------------------------------------------------------------

Public Sub subSetPanelColor(objControl As Object)
    Dim intLp As Integer
    
    For intLp% = objControl.LBound To objControl.UBound
        objControl(intLp%).BackColor = DEF_LITEYELLOW&
    Next
End Sub
'----------------------------------------------------------------------------

'グリッドリサイズ
Public Function flxGridResize(fg As Object) As Integer
    Dim lngLp           As Long
    Dim lngAdjust       As Long
    
    With fg
        If (.ScrollBars = flexScrollBarNone) Then
            lngAdjust = 70
        Else
            lngAdjust = 70 + 240
        End If
        
        
        If (.ScrollBars = flexScrollBarNone Or .ScrollBars = flexScrollBarVertical) Then
            .Width = lngAdjust   '<-- for adjustment
            For lngLp& = 0 To .Cols - 1
                .Width = .Width + .ColWidth(lngLp&)
            Next
        End If
        
        If (.ScrollBars = flexScrollBarNone Or .ScrollBars = flexScrollBarHorizontal) Then
            .Height = lngAdjust   '<-- for adjustment
            For lngLp& = 0 To .Rows - 1
                .Height = .Height + .RowHeight(lngLp&)
            Next
        End If
    End With

End Function
'----------------------------------------------------------------------------

Private Function fncControlIsFind(PT As POINTAPI, objControl As Control) As Boolean
    Dim ctrlPT(1)   As POINTAPI
    Dim Ret         As Boolean
    
    On Error Resume Next
    
    fncControlIsFind = Ret
    Exit Function
    
End Function
'----------------------------------------------------------------------------

Public Function fncGetControlsOfCursorPos(objForm As Form) As Control
    Dim PT          As POINTAPI
    Dim ctrlPT(1)   As POINTAPI
    Dim objControl  As Control
    Dim objRet      As Control
    
    On Error Resume Next
    
    Call GetCursorPos(PT)   'CursorScreen座標
    
    For Each objControl In objForm.Controls
        If fncControlIsFind(PT, objControl) Then
        If objControl.Visible = True Then
            If Not TypeOf objControl Is TabStrip Then
                If (TypeOf objControl Is SSPanel) Or (TypeOf objControl Is Label) Then
                    If (objControl.Container Is objRet) Or (TypeOf objControl.Container Is Form) Then
                        Set objRet = objControl
                    End If
                Else
                    Set objRet = objControl
                End If
            End If
        End If
        End If
    Next
    
    'Controlの中にControlがある場合は中のControlを返す
    Set fncGetControlsOfCursorPos = objRet
    Exit Function
    
End Function
'----------------------------------------------------------------------------

Public Sub subSetInitPanelCaption(objControl As Object)
    Dim intLp As Integer
    
    For intLp% = objControl.LBound To objControl.UBound
        objControl(intLp%).Caption = ""
    Next
End Sub
'----------------------------------------------------------------------------

Public Sub subFormShow(ShowForm As Form, OwnerForm As Form)

    On Error GoTo ErrExit
    
    If TypeName(ShowForm) <> "Nothing" Then
        If ShowForm.WindowState = vbMinimized Then
            ShowForm.WindowState = vbNormal
        Else
            ShowForm.Show , OwnerForm
        End If
    Else
        ShowForm.Show , OwnerForm
    End If
    
    Exit Sub
    
ErrExit:

End Sub
'----------------------------------------------------------------------------

' Form移動対策処理(Formを固定してTop値を再計算する)
Public Sub subMinimumSizeFixation(Form As Form, MinimumHeight As Integer, FormHeight As Integer, _
                                    Optional FormPosSet As Boolean = False)
    
    With Form
        .Enabled = False                ' Formの固定
        If FormPosSet = True Then       ' Top位置に変化があった場合、再計算処理実行
            .Top = .Top - (MinimumHeight - FormHeight)      ' Top値再計算
            If .Top < 0 Then
                .Top = 0
            End If
        End If
        .Enabled = True                 ' Form固定解除
    End With
    
End Sub

' Form移動対策処理(Formを固定してLeft値を再計算する)
' ※Form幅ｻｲｽﾞ可変用
Public Sub subFormWidthAdjust(Form As Form, RealWidth As Long, FormWidth As Integer, _
                                    FixedMiniSize As Integer, Optional FormPosSet As Boolean = False)

    With Form
    ' Formの幅のｻｲｽﾞに変更があった場合のみ、Left位置の調整を行う
        If RealWidth <> FormWidth And RealWidth > 0 Then
            If FormPosSet = True Then
                If FixedMiniSize% >= FormWidth Then
                ' Form幅最小値を下回った場合の処理(Left値修正)
                    .Enabled = False
                    If .Left - (RealWidth - FormWidth) < 0 Then
                        .Left = 0
                    Else
                        If .Left - (RealWidth - FormWidth) < 0 Then
                            .Left = .Left - (RealWidth - FormWidth)      ' Left値再計算
                        Else
                            .Left = .Left - (FixedMiniSize - FormWidth)      ' Left値再計算
                        End If
                    End If
                    .Enabled = True
                Else
                End If
            Else
            ' Left値に変更がない場合の処理
                
                If FixedMiniSize% >= FormWidth Then
                    .Enabled = False
                    .Enabled = True
                Else
                End If
            End If
        End If
    End With

End Sub

' Form移動対策処理(Formを固定してLeft値を再計算する)
' ※Form画場ｻｲｽﾞ固定用
Public Sub subMinimumSizeFixationWidth(Form As Form, MinimumWidth As Integer, FormWidth As Integer, _
                                    Optional FormPosSet As Boolean = False)

    With Form
    ' Formの幅のｻｲｽﾞに変更があった場合のみ、Left位置の調整を行う
        If MinimumWidth <> FormWidth Then
            .Enabled = False            ' Formの固定
            If FormPosSet = True Then   ' Left位置に変化があった場合、再計算処理実行
                .Left = .Left - (MinimumWidth - FormWidth)      ' Left値再計算
            End If
            .Enabled = True             ' Form固定解除
        End If
    End With
    
End Sub
