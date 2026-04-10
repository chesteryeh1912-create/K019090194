Attribute VB_Name = "P_ScrollbarModule"
'============================================================================
'
'           [ P_ScrollbarModule ]
'
'           アドオン　スクロールバー　モジュール
'
'----------------------------------------------------------------------------
'
'                              1st Revision  2006/05/08
'                                  Code-By  H.Tokieda
'
'============================================================================

' スクロールバー重複幅
Private Const DEF_INT_LAPWIDTH As Integer = 255     ' スクロールバー幅:555TWIPS

' スクロールボタンのデフォルトアイコン

Option Explicit

' 縦スクロールバー表示位置初期化
Public Sub subInitVScrollBarPos( _
                        ByVal objGridObject As Object, _
                        ByVal objScrollUpButton As CommandButton, _
                        ByVal objScrollDownButton As CommandButton, _
                        Optional ByVal objVScrollBar As VScrollBar, _
                        Optional ByVal intAdjustHeight As Integer = 0, _
                        Optional ByVal intAdjustWidth As Integer = 0 _
                                )

    With objGridObject
        ' 縦スクロールバー表示位置の初期化
        If Not objVScrollBar Is Nothing Then
            objVScrollBar.Top = .Top + objScrollUpButton.Height - DEF_INT_LAPWIDTH
            objVScrollBar.Height = .Height - (objScrollUpButton.Height - DEF_INT_LAPWIDTH) * 2 + intAdjustHeight
            objVScrollBar.Left = .Left + .Width + intAdjustWidth
            objScrollUpButton.Left = objVScrollBar.Left
        End If
        '
        ' スクロールボタンの位置決め
        objScrollUpButton.Left = .Left + .Width + intAdjustWidth
        objScrollDownButton.Left = objScrollUpButton.Left
        objScrollUpButton.Top = .Top
        objScrollDownButton.Top = .Top + .Height - objScrollDownButton.Height + intAdjustHeight
    End With
        
    ' スクロールボタンアイコン
    With objScrollUpButton
        .Picture = LoadPicture(ToolBerBmpData(eTBR_Up).strFilename$)
        .ToolTipText = ToolBerBmpData(eTBR_Up).strText$
        .Caption = vbNullString$
    End With
    '
    With objScrollDownButton
        .Picture = LoadPicture(ToolBerBmpData(eTBR_Down).strFilename$)
        .ToolTipText = ToolBerBmpData(eTBR_Down).strText$
        .Caption = vbNullString$
    End With

End Sub

'add. 2012/11/22 K.Kimura スクロールバー不使用による変更 --->
' 表示位置初期化
Public Sub subInitPos( _
            ByVal objGridObject As Object, _
            ByVal objLineUpButton As CommandButton, _
            ByVal objLineDownButton As CommandButton, _
            ByVal objPageUpButton As CommandButton, _
            ByVal objPageDownButton As CommandButton, _
            ByVal objTopButton As CommandButton, _
            ByVal objBottomButton As CommandButton, _
            Optional ByVal intAdjustHeight As Integer = 0, _
            Optional ByVal intAdjustWidth As Integer = 0 _
                     )

    With objGridObject
        ' top/bottomボタンの位置決め
        objTopButton.Left = .Left + .Width + intAdjustWidth
        objBottomButton.Left = objTopButton.Left
        objTopButton.Top = .Top
        objBottomButton.Top = .Top + .Height - objBottomButton.Height + intAdjustHeight
        ' ページup/downボタンの位置決め
        objPageUpButton.Left = .Left + .Width + intAdjustWidth
        objPageDownButton.Left = objPageUpButton.Left
        objPageUpButton.Top = .Top + objTopButton.Height + intAdjustHeight
        objPageDownButton.Top = objBottomButton.Top - objPageDownButton.Height + intAdjustHeight
        ' 行up/downボタンの位置決め
        objLineUpButton.Left = .Left + .Width + intAdjustWidth
        objLineDownButton.Left = objLineUpButton.Left
        objLineUpButton.Top = .Top + objTopButton.Height + objPageUpButton.Height + intAdjustHeight
        objLineDownButton.Top = objPageDownButton.Top - objLineDownButton.Height + intAdjustHeight
    End With
        
    ' top/bottomボタンアイコン
    With objTopButton
        .Picture = LoadPicture(ToolBerBmpData(eTBR_PageTop).strFilename)
        .ToolTipText = ToolBerBmpData(eTBR_PageTop).strText
        .Caption = ""
    End With
        
    With objBottomButton
        .Picture = LoadPicture(ToolBerBmpData(eTBR_PageBottom).strFilename)
        .ToolTipText = ToolBerBmpData(eTBR_PageBottom).strText
        .Caption = ""
    End With

    ' ページup/downボタンアイコン
    With objPageUpButton
        .Picture = LoadPicture(ToolBerBmpData(eTBR_PageUp).strFilename)
        .ToolTipText = ToolBerBmpData(eTBR_PageUp).strText
        .Caption = ""
    End With

    With objPageDownButton
        .Picture = LoadPicture(ToolBerBmpData(eTBR_PageDown).strFilename)
        .ToolTipText = ToolBerBmpData(eTBR_PageDown).strText
        .Caption = ""
    End With

    ' 行up/downボタンアイコン
    With objLineUpButton
        .Picture = LoadPicture(ToolBerBmpData(eTBR_Up).strFilename)
        .ToolTipText = ToolBerBmpData(eTBR_Up).strText
        .Caption = ""
    End With
    '
    With objLineDownButton
        .Picture = LoadPicture(ToolBerBmpData(eTBR_Down).strFilename)
        .ToolTipText = ToolBerBmpData(eTBR_Down).strText
        .Caption = ""
    End With

End Sub
'<--- add. 2012/11/22 K.Kimura スクロールバー不使用による変更


' 縦スクロールボタンアイコンの読込み
Public Sub subInitVScrollButtonIcon( _
                        ByVal cmdScrollUpButton As CommandButton, _
                        ByVal cmdScrollDownButton As CommandButton, _
                        Optional ByVal enmToolBarFuncUp As Long = eToolFunction.eTBR_Up, _
                        Optional ByVal enmToolBarFuncDown As Long = eToolFunction.eTBR_Down _
                                    )
    ' 上ボタン
    With cmdScrollUpButton
        .Picture = LoadPicture(ToolBerBmpData(enmToolBarFuncUp).strFilename$)
        .ToolTipText = ToolBerBmpData(enmToolBarFuncUp).strText$
        .Caption = vbNullString$
    End With
    
    ' 下ボタン
    With cmdScrollDownButton
        .Picture = LoadPicture(ToolBerBmpData(enmToolBarFuncDown).strFilename$)
        .ToolTipText = ToolBerBmpData(enmToolBarFuncDown).strText$
        .Caption = vbNullString$
    End With

End Sub

' 縦スクロールバーの初期化プロシージャ
' 引数：objVScrollBar       ：初期化するVScrollBarオブジェクト名
' 　　：lngMinValue         ：VScrollBarの最小値
' 　　：lngMaxValue         ：VScrollBarの最大値
' 　　：lngValue            ：VScrollBarの現在値
' 　　：lngSmallChange      ：VScrollBarのSmallChangeプロパティ
' 　　：lngLargeChange      ：VScrollBarのLargeChangeプロパティ
Public Sub subInitVScrollBarValue( _
                        ByVal objScrollBar As VScrollBar, _
                        Optional ByVal lngMinValue As Long = 0, _
                        Optional ByVal lngMaxValue As Long = 0, _
                        Optional ByVal lngValue As Long = 0, _
                        Optional ByVal lngSmallChange As Long = 0, _
                        Optional ByVal lngLargeChange As Long = 0 _
                                )

' 念のためエラー処理を追加
    On Error Resume Next

    With objScrollBar
        .Min = lngMinValue&
        .Max = lngMaxValue&
        'del. 2012/11/22 K.Kimura プロパティ値は、設計時に固定で持つ --->
        '.SmallChange = lngSmallChange&
        '.LargeChange = lngLargeChange&
        '<--- del. 2012/11/22 K.Kimura プロパティ値は、設計時に固定で持つ
        If lngValue < lngMinValue Then
            .Value = lngMinValue
        ElseIf lngMaxValue < lngValue Then
            .Value = lngMaxValue
        Else
            .Value = lngValue
        End If
    End With

End Sub

' 縦スクロールバーの値変更
' 引数：Index               ：コマンドボタンのインデックス(要連番)
' 　　：objVScrollBar       ：スクロールに利用するVScrollBarオブジェクト名
 Public Sub subChangeVScrollBarValue( _
                        ByVal Index As Integer, _
                        ByVal objVScrollBar As VScrollBar, _
                        Optional ByVal blnUpSideDown As Boolean = False _
                                    )

    With objVScrollBar
        Select Case Index%
            Case 0         ' 縦スクロールバーUp
                ' Min値がMax値より大きくなる場合
                If blnUpSideDown Then
                    If (.Value + .SmallChange) < .Min Then
                        .Value = .Value + .SmallChange
                    Else
                        .Value = .Min
                    End If
                Else
                    If (.Value - .SmallChange) < .Min Then
                        .Value = .Min
                    Else
                        .Value = .Value - .SmallChange
                    End If
                End If
            Case 1         ' 縦スクロールバーDown
                ' Min値がMax値より大きくなる場合
                If blnUpSideDown Then
                    If .Max < .Value - .SmallChange Then
                        .Value = .Value - .SmallChange
                    Else
                        .Value = .Max
                    End If
                Else
                    If .Max - .SmallChange < .Value Then
                        .Value = .Max
                    Else
                        .Value = .Value + .SmallChange
                    End If
                End If
        End Select
    End With

End Sub

'add. 2012/11/22 K.Kimura 縦スクロールバーの値変更 --->
'※スクロールバーは、操作上は使用しないがは削除しない
'  (グリッドは、VScrollBarのValue値を変更することにより発生するイベントで更新される。
'   また、LargeChangeを使用)
' 縦スクロールバーの値変更
' 引数：Index               ：コマンドボタンのインデックス(要連番)
' 　　：objVScrollBar       ：スクロールに利用するVScrollBarオブジェクト名
 Public Sub subChangeVScrollBarValuePage( _
                        ByVal Index As Integer, _
                        ByVal objVSFlexGrid As VSFlexGrid, _
                        ByVal objVScrollBar As VScrollBar, _
                        Optional ByVal blnUpSideDown As Boolean = False _
                                    )

    With objVScrollBar
        Select Case Index%
            Case 0         ' 縦スクロールバーUp
                If blnUpSideDown Then
                    If (.Value + .LargeChange) < .Min Then
                        .Value = .Value + .LargeChange
                    Else
                        .Value = .Min
                    End If
                Else
                    If objVSFlexGrid.TopRow - .LargeChange > .Min Then
                        .Value = objVSFlexGrid.TopRow - .LargeChange
                    ElseIf objVSFlexGrid.TopRow <> 1 Then
                        .Value = .Min
                    End If
                End If
            Case 1         ' 縦スクロールバーDown
                If blnUpSideDown Then
                    If .Max < .Value - .LargeChange Then
                        .Value = .Value - .LargeChange
                    Else
                        .Value = .Max
                    End If
                Else
                    If .Value < .Max - .LargeChange + 1 Then
                        If objVSFlexGrid.TopRow + .LargeChange >= .Max - .LargeChange + 1 Then
                            .Value = .Max - .LargeChange + 1
                        Else
                            .Value = objVSFlexGrid.TopRow + .LargeChange
                        End If
                    Else
                        .Value = .Max - .LargeChange + 1
                    End If
                End If
        End Select
    End With

End Sub
'<--- add. 2012/11/22 K.Kimura 縦スクロールバーの値変更

' リストボックスの縦スクロール(スクロールバー側のスクロールイベント時)
' 引数：objListBox          ：スクロールさせるListBoxオブジェクト名
' 　　：objVScrollBar       ：スクロールに利用するVScrollBarオブジェクト名

Public Sub subVScrollListBox( _
                        ByVal objListBox As ListBox, _
                        ByVal objVScrollBar As VScrollBar, _
                        Optional ByVal intAdjust As Integer = -1 _
                            )

    If 0 < objListBox.ListCount Then
        objListBox.ListIndex = objVScrollBar.Value + intAdjust

    End If

End Sub

' リストボックスの縦スクロール（リストボックス側のスクロールイベント時)
' 引数：objListBox          ：スクロールさせるListBoxオブジェクト名
' 　　：objVScrollBar       ：スクロールに利用するVScrollBarオブジェクト名

Public Sub subListBoxScrollVScroll( _
                        ByVal objListBox As ListBox, _
                        ByVal objVScrollBar As VScrollBar, _
                        Optional ByVal intAdjust As Integer = 1 _
                                )

    If -1 < objListBox.ListIndex Then
        objVScrollBar.Value = objListBox.ListIndex + intAdjust
    End If

End Sub

' グリッドの縦スクロール(スクロールバー側のスクロールイベント時)
' 引数：objVSFlexGrid       ：スクロールさせるFlexGridオブジェクト名
' 　　：objVScrollBar       ：スクロールに利用するVScrollBarオブジェクト名

Public Sub subVScrollGrid( _
                        ByVal objVSFlexGrid As VSFlexGrid, _
                        ByVal objVScrollBar As VScrollBar _
                        )

' 念のためエラー処理を追加
    On Error Resume Next

    Dim lngRow As Long

    With objVSFlexGrid
        .ScrollTrack = True
        .Row = objVScrollBar.Value
        .RowSel = objVScrollBar.Value
        lngRow = .CellTop
    End With

End Sub

' グリッドの縦スクロール（グリッド側のスクロールイベント時)
' 引数：objVSFlexGrid       ：スクロールさせるVSFlexGridオブジェクト名
' 　　：objVScrollBar       ：スクロールに利用するVScrollBarオブジェクト名

Public Sub subGridScrollVScroll( _
                        ByVal objVSFlexGrid As VSFlexGrid, _
                        ByVal objVScrollBar As VScrollBar, _
                        Optional ByVal intAdjust As Integer = 0 _
                                )

    If objVScrollBar.Enabled Then
        If objVScrollBar.Min <= objVSFlexGrid.Row And objVSFlexGrid.Row <= objVScrollBar.Max Then
            objVScrollBar.Value = objVSFlexGrid.Row + intAdjust%
        End If
    End If

End Sub

' グリッドの横スクロール（グリッド側のスクロールイベント時)
' 引数：objVSFlexGrid       ：スクロールさせるVSFlexGridオブジェクト名
' 　　：objHScrollBar       ：スクロールに利用するHScrollBarオブジェクト名

Public Sub subGridScrollHScroll( _
                        ByVal objVSFlexGrid As VSFlexGrid, _
                        ByVal objHScrollBar As HScrollBar, _
                        Optional ByVal intAdjust As Integer = 0 _
                                )

    If objHScrollBar.Enabled Then
        If objHScrollBar.Min <= objVSFlexGrid.Col And objVSFlexGrid.Col <= objHScrollBar.Max Then
            objHScrollBar.Value = objVSFlexGrid.Col + intAdjust%
        End If
    End If

End Sub

' 縦スクロールバーEnabled切替
Public Sub subChangeEnabledVScrollBar( _
                        ByVal blnEnabled As Boolean, _
                        ByVal objScrollUpButton As CommandButton, _
                        ByVal objScrollDownButton As CommandButton, _
                        Optional ByVal objVScrollBar As VScrollBar _
                                    )

    If Not objVScrollBar Is Nothing Then
        objVScrollBar.Enabled = blnEnabled
    End If
    objScrollUpButton.Enabled = blnEnabled
    objScrollDownButton.Enabled = blnEnabled
    objScrollUpButton.ZOrder
    objScrollDownButton.ZOrder

End Sub

' 縦スクロールバーVisible切替
Public Sub subChangeVisibleVScrollBar( _
                        ByVal blnEnabled As Boolean, _
                        ByVal objScrollUpButton As CommandButton, _
                        ByVal objScrollDownButton As CommandButton, _
                        Optional ByVal objVScrollBar As VScrollBar _
                                    )

    If Not objVScrollBar Is Nothing Then
        objVScrollBar.Visible = blnEnabled
        objVScrollBar.ZOrder
    End If
    objScrollUpButton.Visible = blnEnabled
    objScrollDownButton.Visible = blnEnabled
    objScrollUpButton.ZOrder
    objScrollDownButton.ZOrder

End Sub

' ダミーパネルの表示位置初期化
Public Sub subInitDummyPanelPos( _
                        ByVal objScrollDownButton As CommandButton, _
                        ByVal objScrollRightButton As CommandButton, _
                        ByVal objSSPanel As SSPanel _
                                )

    With objSSPanel
        .Top = objScrollRightButton.Top
        .Left = objScrollDownButton.Left
    End With

End Sub

' 横スクロールバー表示位置初期化
Public Sub subInitHScrollBarPos( _
                        ByVal objGridObject As Object, _
                        ByVal objScrollLeftButton As CommandButton, _
                        ByVal objScrollRightButton As CommandButton, _
                        Optional ByVal objHScrollBar As HScrollBar, _
                        Optional ByVal intAdjustWidth As Integer = 0, _
                        Optional ByVal intAdjustHeight As Integer = 0 _
                                )

    With objGridObject
        ' 横スクロールバー表示位置の初期化
        If Not objHScrollBar Is Nothing Then
            objHScrollBar.Top = .Top + .Height - DEF_INT_LAPWIDTH + intAdjustHeight
            objHScrollBar.Width = .Width - (objScrollLeftButton.Width - DEF_INT_LAPWIDTH) * 2 + intAdjustWidth
            objHScrollBar.Left = .Left + objScrollLeftButton.Width - DEF_INT_LAPWIDTH
        End If

        ' スクロールボタンの位置決め
        objScrollLeftButton.Left = .Left
        objScrollRightButton.Left = .Left + .Width - objScrollRightButton.Width + intAdjustWidth
        objScrollLeftButton.Top = .Top + .Height - DEF_INT_LAPWIDTH + intAdjustHeight
        objScrollRightButton.Top = objScrollLeftButton.Top
    End With

    ' スクロールボタンアイコン
    With objScrollLeftButton
        .Picture = LoadPicture(ToolBerBmpData(eTBR_Left).strFilename$)
        .ToolTipText = ToolBerBmpData(eTBR_Left).strText$
        .Caption = vbNullString$
    End With
    
    With objScrollRightButton
        .Picture = LoadPicture(ToolBerBmpData(eTBR_Right).strFilename$)
        .ToolTipText = ToolBerBmpData(eTBR_Right).strText$
        .Caption = vbNullString$
    End With

End Sub

' 横スクロールボタンアイコンの読込み
Public Sub subInitHScrollButtonIcon( _
                        ByVal cmdScrollLeftButton As CommandButton, _
                        ByVal cmdScrollRightButton As CommandButton, _
                        Optional ByVal enmToolBarFuncLeft As Long = eToolFunction.eTBR_Left, _
                        Optional ByVal enmToolBarFuncRight As Long = eToolFunction.eTBR_Right _
                                    )
    ' 左ボタンのアイコン読込み
    With cmdScrollLeftButton
        .Picture = LoadPicture(ToolBerBmpData(enmToolBarFuncLeft).strFilename$)
        .ToolTipText = ToolBerBmpData(enmToolBarFuncLeft).strText$
        .Caption = vbNullString$
    End With
    
    ' 右ボタンのアイコン読込み
    With cmdScrollRightButton
        .Picture = LoadPicture(ToolBerBmpData(enmToolBarFuncRight).strFilename$)
        .ToolTipText = ToolBerBmpData(enmToolBarFuncRight).strText$
        .Caption = vbNullString$
    End With

End Sub

' 横スクロールバーの初期化プロシージャ
' 引数：objHScrollBar       ：初期化するHScrollBarオブジェクト名
' 　　：lngMinValue         ：HScrollBarの最小値
' 　　：lngMaxValue         ：HScrollBarの最大値
' 　　：lngValue            ：HScrollBarの現在値
' 　　：lngSmallChange      ：HScrollBarのSmallChangeプロパティ
' 　　：lngLargeChange      ：HScrollBarのLargeChangeプロパティ
Public Sub subInitHScrollBarValue( _
                        ByVal objHScrollBar As HScrollBar, _
                        Optional ByVal lngMinValue As Long, _
                        Optional ByVal lngMaxValue As Long, _
                        Optional ByVal lngValue As Long, _
                        Optional ByVal lngSmallChange As Long, _
                        Optional ByVal lngLargeChange As Long _
                                )

' 念のためエラー処理を追加
    On Error Resume Next
    
    With objHScrollBar
        .Min = lngMinValue
        .Max = lngMaxValue
        If lngValue < lngMinValue Then
            .Value = lngMinValue
        ElseIf lngMaxValue < lngValue Then
            .Value = lngMaxValue
        Else
            .Value = lngValue
        End If
        .SmallChange = lngSmallChange
        .LargeChange = lngLargeChange
    End With

End Sub

' 横スクロールバーの値変更
' 引数：Index               ：コマンドボタンのインデックス(要連番)
' 　　：objHScrollBar       ：スクロールに利用するHScrollBarオブジェクト名
 Public Sub subChangeHScrollBarValue( _
                        ByVal Index As Integer, _
                        ByVal objHScrollBar As HScrollBar _
                                    )

    With objHScrollBar
        Select Case Index%
            Case 0         ' 横スクロールバーLeft
                If .Value <= .SmallChange Then
                    .Value = .Min
                Else
                    .Value = .Value - .SmallChange
                End If
            Case 1         ' 横スクロールバーRight
                If .Max - .SmallChange < .Value Then
                    .Value = .Max
                Else
                    .Value = .Value + .SmallChange
                End If
        End Select
    End With

End Sub

' グリッドの横スクロール
' 引数：objVSFlexGrid       ：スクロールさせるFlexGridオブジェクト名
' 　　：objHScrollBar       ：スクロールに利用するHScrollBarオブジェクト名
 Public Sub subHScrollGrid( _
                        ByVal objVSFlexGrid As VSFlexGrid, _
                        ByVal objHScrollBar As HScrollBar _
                            )
    Dim lngCol As Long

    With objVSFlexGrid
        .ScrollTrack = True
        .Col = objHScrollBar.Value
        .ColSel = objHScrollBar.Value
        lngCol = .CellWidth
    End With

End Sub

' 横スクロールバーEnabled切替
Public Sub subChangeEnabledHScrollBar( _
                        ByVal blnEnabled As Boolean, _
                        ByVal objScrollUpButton As CommandButton, _
                        ByVal objScrollDownButton As CommandButton, _
                        Optional ByVal objHScrollBar As HScrollBar _
                                    )

    objScrollUpButton.Enabled = blnEnabled
    objScrollDownButton.Enabled = blnEnabled
    If Not objHScrollBar Is Nothing Then
        objHScrollBar.Enabled = blnEnabled
    End If

End Sub

' 横スクロールバーVisible切替
Public Sub subChangeVisibleHScrollBar( _
                        ByVal blnEnabled As Boolean, _
                        ByVal objScrollUpButton As CommandButton, _
                        ByVal objScrollDownButton As CommandButton, _
                        Optional ByVal objHScrollBar As HScrollBar _
                                    )

    If Not objHScrollBar Is Nothing Then
        objHScrollBar.Visible = blnEnabled
        objHScrollBar.ZOrder
    End If
    objScrollUpButton.Visible = blnEnabled
    objScrollDownButton.Visible = blnEnabled
    objScrollUpButton.ZOrder
    objScrollDownButton.ZOrder

End Sub

' テキストボックス用スクロールバーの初期化プロシージャ
' 引数：objVScroll          ：初期化するVScrollBarオブジェクト名
' 　　：objTextBoxName      ：スクロール対象のテキストボックスオブジェクト名
' 　　：intTexitBoxRowCount ：表示可能なテキストボックスの行数
' 　　：intSmallChange      ：VScrollBarのSmallChangeプロパティ
' 　　：intLargeChange      ：VScrollBarのLargeChangeプロパティ
Public Sub subInitTextBoxScroll( _
                        ByVal objVScroll As VScrollBar, _
                        ByVal objTextBoxName As Object, _
                        ByVal intTexitBoxRowCount As Integer, _
                        Optional ByVal intSmallChange As Integer = 1, _
                        Optional ByVal intLargeChange As Integer = 1 _
                                )

' 念のためエラー処理を追加
    On Error Resume Next
    
    With objVScroll
        ' .Max はテキスト全行数－テキストボックス表示行数とする
        .Max = SendMessage(objTextBoxName.hWnd, EM_GETLINECOUNT, 0, 0) - intTexitBoxRowCount
        .Min = SendMessage(objTextBoxName.hWnd, EM_GETFIRSTVISIBLELINE, 0, 0)
        .Value = SendMessage(objTextBoxName.hWnd, EM_GETFIRSTVISIBLELINE, 0, 0)
        .SmallChange = intSmallChange%
        .LargeChange = intLargeChange%
    End With

End Sub

' テキストボックスのスクロールプロシージャ
' 引数：objTextBoxName  ：スクロールさせるテキストボックスのオブジェクト名
' 　　：lngVCurrentValue：移動先行数(y座標)
' 　　：lngVOldValue    ：現在位置の行数
' 　　：lngHCurrentValue：移動先の文字位置(x座標)
' 　　：lngHOldValue    ：現在位置の文字位置
Public Sub subChangeTextBoxScroll( _
                        ByVal objTextBoxName As Object, _
                        ByVal lngVCurrentValue As Long, _
                        ByVal lngVOldValue As Long, _
                        Optional ByVal lngHCurrentValue As Long = 0, _
                        Optional ByVal lngHOldValue As Long = 0 _
                                )

    Call SendMessage( _
                        objTextBoxName.hWnd, _
                        EM_LINESCROLL, _
                        lngHCurrentValue - lngHOldValue, _
                        ByVal lngVCurrentValue - lngVOldValue _
                    )

End Sub

' ｽｸﾛｰﾙﾊﾞｰのﾗｲﾝｽｸﾛｰﾙ制御
' リストビューの縦行スクロールプロシージャ
' 引数：objForm         ：フォームのオブジェクト名
' 　　：objListView     ：リストビューのオブジェクト名
' 　　：lngWmMessage    ：スクロールメッセージ
' 　　：lngScrollBarCommands：移動先(SB_LINEUP(先頭行)/SB_LINEDOWN(末尾行))
' 　　：intRow          ：現在位置の文字位置
Public Sub subChangeListViewLineScroll( _
    ByVal objForm As Form, _
    ByVal objListView As ListView, _
    ByVal lngWmMessage As Long, _
    ByVal lngScrollBarCommands As Long, _
    ByVal intRow As Integer)

    Dim lngLp1  As Long

    With objForm
        ' 移動量分ﾙｰﾌﾟ
        For lngLp1& = 1& To intRow%
            ' ﾘｽﾄﾋﾞｭｰにﾗｲﾝｽｸﾛｰﾙｲﾍﾞﾝﾄﾒｯｾｰｼﾞ送信
            Call SendMessage(objListView.hWnd, lngWmMessage&, lngScrollBarCommands&, 0)
        Next lngLp1&
    End With

End Sub

' ｽｸﾛｰﾙﾊﾞｰのｽｸﾛｰﾙ制御
' リストビューの縦行スクロールプロシージャ
' 引数：objForm         ：フォームのオブジェクト名
' 　　：objListView     ：リストビューのオブジェクト名
' 　　：lngWmMessage    ：スクロールメッセージ
' 　　：lngScrollBarCommands：移動先(SB_TOP(先頭行)/SB_BOTTOM(末尾行))
Public Sub subChangeListViewScroll( _
    ByVal objForm As Form, _
    ByVal objListView As ListView, _
    ByVal lngWmMessage As Long, _
    ByVal lngScrollBarCommands As Long)

    With objForm
        ' ﾘｽﾄﾋﾞｭｰにｽｸﾛｰﾙｲﾍﾞﾝﾄﾒｯｾｰｼﾞ送信
        Call SendMessage(objListView.hWnd, lngWmMessage&, lngScrollBarCommands&, 0)
    End With

End Sub
'----------------------------------------------------------------------------

' Form Resize時のｽｸﾛｰﾙﾊﾞｰ移動量を再計算
Public Function fncGetGridScrollCount(lngGridHeight As Long, lngGridRowHeight As Long, _
                                    Optional lngGridFixRowHeight As Long = 0, _
                                    Optional intFixRow As Integer = 0) As Integer

    If lngGridFixRowHeight > 0 And intFixRow% > 0 Then
    '固定行有
        fncGetGridScrollCount% = Int((lngGridHeight& - lngGridFixRowHeight&) / lngGridRowHeight&)
    Else
    '固定行無
        fncGetGridScrollCount% = Int((lngGridHeight& - lngGridRowHeight&) / lngGridRowHeight&)
    End If

End Function

'add. 2012/11/22 K.Kimura スクロールバー不使用による変更 --->
' Enabled切替
Public Sub subChangeEnabled( _
                ByVal lRow As Long, _
                ByVal lOneP As Long, _
                ByVal objLineUpButton As CommandButton, _
                ByVal objLineDownButton As CommandButton, _
                ByVal objPageUpButton As CommandButton, _
                ByVal objPageDownButton As CommandButton, _
                ByVal objTopButton As CommandButton, _
                ByVal objBottomButton As CommandButton _
                              )

    If lRow < 2 Then
        objLineUpButton.Enabled = False
        objLineDownButton.Enabled = False
    Else
        objLineUpButton.Enabled = True
        objLineDownButton.Enabled = True
    End If
    If lRow - 1 <= lOneP Then
        objPageUpButton.Enabled = False
        objPageDownButton.Enabled = False
        objTopButton.Enabled = False
        objBottomButton.Enabled = False
    Else
        objPageUpButton.Enabled = True
        objPageDownButton.Enabled = True
        objTopButton.Enabled = True
        objBottomButton.Enabled = True
    End If
    objLineUpButton.ZOrder
    objLineDownButton.ZOrder

End Sub
'<--- rep. 2012/11/22 K.Kimura スクロールバー不使用による変更

'Ins.2015/11/04 Y.Tanabe ***>
' 縦スクロールバーの値変更
' 引数：Index               ：コマンドボタンのインデックス(要連番)
' 　　：objVScrollBar       ：スクロールに利用するVScrollBarオブジェクト名
 Public Sub subChangeVScrollBarListBoxValuePage( _
                        ByVal Index As Integer, _
                        ByVal objListBox As ListBox, _
                        ByVal objVScrollBar As VScrollBar, _
                        Optional ByVal blnUpSideDown As Boolean = False _
                                    )

    With objVScrollBar
        Select Case Index%
            Case 0         ' 縦スクロールバーUp
                If blnUpSideDown Then
                    If (.Value + .LargeChange) < .Min Then
                        .Value = .Value + .LargeChange
                    Else
                        .Value = .Min
                    End If
                Else
                    If objListBox.TopIndex - .LargeChange > .Min Then
                        .Value = objListBox.TopIndex - .LargeChange
                    ElseIf objListBox.TopIndex <> 1 Then
                        .Value = .Min
                    End If
                End If
            Case 1         ' 縦スクロールバーDown
                If blnUpSideDown Then
                    If .Max < .Value - .LargeChange Then
                        .Value = .Value - .LargeChange
                    Else
                        .Value = .Max
                    End If
                Else
                    If .Value < .Max - .LargeChange + 1 Then
                        If objListBox.TopIndex + .LargeChange >= .Max - .LargeChange + 1 Then
                            .Value = .Max - .LargeChange + 1
                        Else
                            .Value = objListBox.TopIndex + .LargeChange
                        End If
                    Else
                        .Value = .Max - .LargeChange + 1
                    End If
                End If
        End Select
    End With

End Sub
' 表示位置初期化
Public Sub subInitPosFrame( _
            ByVal objPicObject As Object, _
            ByVal objLineUpButton As CommandButton, _
            ByVal objLineDownButton As CommandButton, _
            ByVal objPageUpButton As CommandButton, _
            ByVal objPageDownButton As CommandButton, _
            ByVal objTopButton As CommandButton, _
            ByVal objBottomButton As CommandButton, _
            Optional ByVal intAdjustHeight As Integer = 0, _
            Optional ByVal intAdjustWidth As Integer = 0 _
                     )

    With objPicObject
        ' top/bottomボタンの位置決め
        'objTopButton.Left = .Left + .Width + intAdjustWidth
        objTopButton.Left = .Left + intAdjustWidth
        objBottomButton.Left = objTopButton.Left
        objTopButton.Top = .Top
        'objBottomButton.Top = .Top + .Height - objBottomButton.Height + intAdjustHeight
        objBottomButton.Top = .Top + .ScaleHeight - objBottomButton.Height + intAdjustHeight
        ' ページup/downボタンの位置決め
        objPageUpButton.Left = .Left + .Width + intAdjustWidth
        objPageDownButton.Left = objPageUpButton.Left
        objPageUpButton.Top = .Top + objTopButton.Height + intAdjustHeight
        objPageDownButton.Top = objBottomButton.Top - objPageDownButton.Height + intAdjustHeight
        ' 行up/downボタンの位置決め
        objLineUpButton.Left = .Left + .Width + intAdjustWidth
        objLineDownButton.Left = objLineUpButton.Left
        objLineUpButton.Top = .Top + objTopButton.Height + objPageUpButton.Height + intAdjustHeight
        objLineDownButton.Top = objPageDownButton.Top - objLineDownButton.Height + intAdjustHeight
    End With
        
    ' top/bottomボタンアイコン
    With objTopButton
        .Picture = LoadPicture(ToolBerBmpData(eTBR_PageTop).strFilename)
        .ToolTipText = ToolBerBmpData(eTBR_PageTop).strText
        .Caption = ""
    End With
        
    With objBottomButton
        .Picture = LoadPicture(ToolBerBmpData(eTBR_PageBottom).strFilename)
        .ToolTipText = ToolBerBmpData(eTBR_PageBottom).strText
        .Caption = ""
    End With

    ' ページup/downボタンアイコン
    With objPageUpButton
        .Picture = LoadPicture(ToolBerBmpData(eTBR_PageUp).strFilename)
        .ToolTipText = ToolBerBmpData(eTBR_PageUp).strText
        .Caption = ""
    End With

    With objPageDownButton
        .Picture = LoadPicture(ToolBerBmpData(eTBR_PageDown).strFilename)
        .ToolTipText = ToolBerBmpData(eTBR_PageDown).strText
        .Caption = ""
    End With

    ' 行up/downボタンアイコン
    With objLineUpButton
        .Picture = LoadPicture(ToolBerBmpData(eTBR_Up).strFilename)
        .ToolTipText = ToolBerBmpData(eTBR_Up).strText
        .Caption = ""
    End With
    '
    With objLineDownButton
        .Picture = LoadPicture(ToolBerBmpData(eTBR_Down).strFilename)
        .ToolTipText = ToolBerBmpData(eTBR_Down).strText
        .Caption = ""
    End With

End Sub
'<***

' Ins. 2015/11/13 Y.Tanabe ***>
' Enabled切替
Public Sub subChangeEnabled2( _
                ByVal lRow As Long, _
                ByVal lOneP As Long, _
                ByVal objLineUpButton As CommandButton, _
                ByVal objLineDownButton As CommandButton, _
                ByVal objPageUpButton As CommandButton, _
                ByVal objPageDownButton As CommandButton, _
                ByVal objTopButton As CommandButton, _
                ByVal objBottomButton As CommandButton _
                              )
    If lRow - 1 <= lOneP Then
        objLineUpButton.Enabled = False
        objLineDownButton.Enabled = False
        objPageUpButton.Enabled = False
        objPageDownButton.Enabled = False
        objTopButton.Enabled = False
        objBottomButton.Enabled = False
    Else
        objLineUpButton.Enabled = True
        objLineDownButton.Enabled = True
        objPageUpButton.Enabled = True
        objPageDownButton.Enabled = True
        objTopButton.Enabled = True
        objBottomButton.Enabled = True
    End If
    objLineUpButton.ZOrder
    objLineDownButton.ZOrder

End Sub
'<***
