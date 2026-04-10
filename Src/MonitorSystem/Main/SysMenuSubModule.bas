Attribute VB_Name = "SysMenuSubModule"
'============================================================================
'
'       ウェハー剥離装置
'
'           [ SysMenuSubModule ]
'
'           メニューのサブモジュール
'
'----------------------------------------------------------------------------
'
'                           First-Revision  2008/12/01
'
'============================================================================
Option Explicit

' メニューフォーム番号
Public Enum enmMenuForm
    eFRM_SYSTEMMENU = 1&
    eFRM_SYSTEMSUBMENU
    eFRM_SYSTEMMENUTIME
End Enum

' 選択されたメニュー番号
Private SelectToolFunctionNo        As Long
Private CountToolFunctionNo         As Integer
' -----------------------------------------------------------------------

' メニュー番号取得
Public Property Get SelectToolFunction() As Long
    SelectToolFunction = SelectToolFunctionNo
End Property
' -----------------------------------------------------------------------

' メニュー番号設定
Public Property Let SelectToolFunction(eNo As Long)
    SelectToolFunctionNo = eNo
End Property
' -----------------------------------------------------------------------

' メニューカウント取得
Public Property Get CountToolFunction() As Integer
    CountToolFunction = CountToolFunctionNo
End Property
' -----------------------------------------------------------------------

' メニューカウント設定
Public Property Let CountToolFunction(eCount As Integer)
    CountToolFunctionNo = eCount
End Property
' -----------------------------------------------------------------------

Public Sub subUserCommandExec(ByVal lngNo As Long)

    ' フォームロード
    Load frmSysSubMenu

    If frmSysSubMenu.fncGetButtonCount <= 1 Then
        Call frmSysSubMenu.subExecCommand
        Exit Sub
    End If
    ' 表示位置指定
    frmSysSubMenu.Left = m_Screen.sngWidth - frmSysSubMenu.Width
    frmSysSubMenu.Top = m_Screen.sngHeight - (frmSysSubMenu.Height + frmSystemMenu.Height) - 40

    Call TopSetWindow(frmSysSubMenu, HWND_TOPMOST&)

    ' システムメニュー表示
    frmSysSubMenu.Show

End Sub
'----------------------------------------------------------------------------
