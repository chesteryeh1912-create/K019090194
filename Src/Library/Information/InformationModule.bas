Attribute VB_Name = "InformationModule"
' =============================================================================
'   Copyright(C) SEFA Technology,Inc.
'
'           InformationModule    InformationModule.bas
'
'           詳細画面表示 制御関数
'
'
'                               First Revision  Hideharu Tozawa  2000/10/11
'
' =============================================================================
Option Explicit

Private mNowDispBilingFlag  As Integer
Private mNowDispIconFile    As String

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'
'       関数名    : fncInformationFormShow
'
'       機能      : インフォメーション画面を 呼び出す。
'
'       引数      : strIconFile     アイコンファイル名
'
'       戻り値    : frmInformationForm(オブジェクトリンク)
'
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function fncInformationFormShow(ByVal vfrmInformation As Form, _
                                        ByVal strIconFile As String, ByVal intBilFlag As Integer, _
                                        Optional ByVal frmOwner As Form = Nothing) As frmInformationForm
    '
    Err.Clear
    On Local Error Resume Next
    '
    If vfrmInformation Is Nothing Then
        Set vfrmInformation = New frmInformationForm
    End If
    '
    If Err.Number = 0& Then
        ptyInformationBilingal% = intBilFlag%
        ptyInformationIcon$ = strIconFile$
        Load vfrmInformation
        If frmOwner Is Nothing Then
            vfrmInformation.Show
        Else
            vfrmInformation.Show 0, frmOwner
        End If
    Else
        Set vfrmInformation = InformationFormHide(vfrmInformation)
    End If

    Set fncInformationFormShow = vfrmInformation
    Set vfrmInformation = Nothing
    '
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'
'       関数名    : InformationFormHide
'
'       機能      : インフォメーション画面を 終了する。
'
'       引数      : vfrmInformation     終了するフォーム
'
'       戻り値    : frmInformationForm(オブジェクトリンク)
'
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function InformationFormHide(ByVal vfrmInformation As Form) As frmInformationForm
    '
    Err.Clear
    On Local Error Resume Next
    '
    If Not vfrmInformation Is Nothing Then
        Unload vfrmInformation
    End If
    '
    Set InformationFormHide = Nothing
    Set vfrmInformation = Nothing
    '
End Function

' 言語状態を 取得する。
Public Property Get ptyInformationBilingal() As Integer

    ptyInformationBilingal% = mNowDispBilingFlag%

End Property

' 言語状態を 設定する。
Public Property Let ptyInformationBilingal(ByVal intBiling As Integer)

    mNowDispBilingFlag% = intBiling%

End Property

' アイコン状態を 取得する。
Public Property Get ptyInformationIcon() As String

    ptyInformationIcon$ = mNowDispIconFile$

End Property

' アイコン状態を 設定する。
Public Property Let ptyInformationIcon(ByVal strBiling As String)

    mNowDispIconFile$ = strBiling$

End Property
