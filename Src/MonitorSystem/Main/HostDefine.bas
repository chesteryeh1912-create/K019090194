Attribute VB_Name = "HostDefineModule"
'============================================================================
'   Copyright(C) SEFA Technology,Inc.
'
'
'           [Host Define Module]
'
'           ホスト関連の変数を宣言するモジュール(SefaHSMSLibrary対応版)
'----------------------------------------------------------------------------
'
'                                                   GEM300対応
'
'============================================================================
Option Explicit

Public Const HOST_SYS_PARA_FILE_NAME            As String = "HOSTSYSPARA.DAT"   ' Host ｼｽﾃﾑﾊﾟﾗﾒｰﾀｰﾌｧｲﾙ

' システムパラメータ構造体
Public Type HSMSSystemParamType
    intInitPortMode(1 To 6)     As Integer
    intInitRFIDMode(1 To 6)     As Integer
End Type
'
Private m_typHSMSSystemParam    As HSMSSystemParamType
' -----------------------------------------------------------------------------

'=============================================================================================================================================
'   ﾎｽﾄｼｽﾃﾑﾃﾞｰﾀ取得 (構造体)
'=============================================================================================================================================
Public Sub GetHostSystemDataType(HostData As HSMSSystemParamType)
    HostData = m_typHSMSSystemParam
End Sub

'=============================================================================================================================================
'   ﾎｽﾄｼｽﾃﾑﾃﾞｰﾀ設定 (構造体)
'=============================================================================================================================================
Public Sub PutHostSystemDataType(HostData As HSMSSystemParamType, Optional blnSaveFile As Boolean = False)
    m_typHSMSSystemParam = HostData
    If blnSaveFile Then
        Call fncSaveHostSystemDataType(m_typHSMSSystemParam)
    End If
End Sub
' -----------------------------------------------------------------------------

'===============================================================================
'   ホストシステムデータ読込み
'===============================================================================
Public Function fncInitHostParameter() As Integer
    
    Dim intRet      As Integer
    Dim Lp1         As Integer
    Dim intPortMax  As Integer
    Dim lngState    As Long
    Dim FileName    As String
    
    On Error GoTo Err_End
    '
    intRet% = 0
    '
    FileName$ = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_LIST2_DIR$ & HOST_SYS_PARA_FILE_NAME$
    intPortMax% = g_typSystemParam.typWaferMax.intPortCount%
    
    If Dir$(FileName$) <> HOST_SYS_PARA_FILE_NAME$ Then
    
        ' File not fund
        For Lp1% = 1 To intPortMax%
            m_typHSMSSystemParam.intInitPortMode(Lp1%) = Get_AccessModeState(Lp1%)
            m_typHSMSSystemParam.intInitRFIDMode(Lp1%) = Get_RFIDState(Lp1%)
        Next Lp1%
        
        If fncSaveHostSystemDataType%(m_typHSMSSystemParam) Then
            intRet% = 2
            GoSub Err_End
        End If
    Else
        If fncLoadHostSystemDataType%() = 0 Then
            For Lp1% = 1 To intPortMax%
                lngState& = m_typHSMSSystemParam.intInitPortMode(Lp1%)
                Call Set_AccessModeState(Lp1%, lngState&)
                lngState& = m_typHSMSSystemParam.intInitRFIDMode(Lp1%)
                Call Set_RFIDState(Lp1%, lngState&)
            Next Lp1%
        Else
            intRet% = 3
            GoSub Err_End
        End If
    End If
    
Err_End:
    
    If Err <> 0 Then
        intRet% = 1
    End If
    
    fncInitHostParameter% = intRet%

End Function
' -----------------------------------------------------------------------------

Public Function fncLoadHostSystemDataType() As Integer
    '
    ' Defult data load
    '
    Dim FileNum As Integer
    Dim FileName As String
    '
    Err.Clear: On Error Resume Next
    '
    ' <<<<< File information set >>>>>
    FileName$ = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_LIST2_DIR$ & HOST_SYS_PARA_FILE_NAME$
    FileNum% = FreeFile
    '
    ' <<<<< File open >>>>>
    Open FileName$ For Random Access Read As #FileNum% Len = Len(m_typHSMSSystemParam)
    '
    Get #FileNum%, 1, m_typHSMSSystemParam   ' Data save
    '
    Close #FileNum%                     ' File close
    '
    fncLoadHostSystemDataType% = Err  ' Err code return
    '
End Function
' -----------------------------------------------------------------------------

Public Function fncSaveHostSystemDataType(HostSysData As HSMSSystemParamType) As Integer
    '
    ' Defult Data save
    '
    Dim FileNum As Integer
    Dim FileName As String
    '
    Err.Clear: On Error Resume Next
    '
    ' <<<<< File information set >>>>>
    FileName$ = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_LIST2_DIR$ & HOST_SYS_PARA_FILE_NAME$
    FileNum% = FreeFile
    '
    ' <<<<< File open >>>>>
    Open FileName$ For Random Access Write As #FileNum% Len = Len(m_typHSMSSystemParam)
    '
    Put #FileNum%, 1, m_typHSMSSystemParam  ' Data save
    '
    Close #FileNum%                         ' File close
    '
    fncSaveHostSystemDataType% = Err        ' Err code return
    '
End Function
' -----------------------------------------------------------------------------

