Attribute VB_Name = "CarrierIDRecoveryModule"
'============================================================================
'
'           [ CarrierID Unmatching Recovery Module ]
'
'           キャリアID照合異常 リカバリモジュール
'
'----------------------------------------------------------------------------
'
'                                                   GEM300対応
'
'============================================================================
Option Explicit

Public Const DEF_OPLOG_LIDREC_NAME_ENG$ = "Carrier-ID UNMATCH RECOVERY"
Public Const DEF_OPLOG_LIDREC_NAME_JPN$ = "キャリアＩＤ照合異常 処理"

Public Const LID_ERROR_NONE     As Integer = 0
Public Const LID_ERROR_WAIT     As Integer = 1
Public Const LID_ERROR_OK       As Integer = 2
Public Const LID_ERROR_CANCEL   As Integer = 3
Public Const LID_ERROR_RETRY    As Integer = 4

Private m_IDRecoverFromDisp(1 To DEF_IDREAD_COUNT_MAX%)         As Boolean
Private m_CarrierIDRecoveryMode(1 To DEF_IDREAD_COUNT_MAX%)     As Integer
Private m_CarrierIDDispMode(1 To DEF_IDREAD_COUNT_MAX%)         As Boolean
Private m_strBatchCarrierID(1 To DEF_IDREAD_COUNT_MAX%)         As String
Private m_strReadCarrierID(1 To DEF_IDREAD_COUNT_MAX%)          As String
Private m_strNewCarrierID(1 To DEF_IDREAD_COUNT_MAX%)           As String

Private m_CarrierIDRecoveryAuth         As Integer
'----------------------------------------------------------------------------

Public Property Get ptyCarrierIDRecoverFormDisp(ByVal intPortNo As Integer) As Boolean
    
    ptyCarrierIDRecoverFormDisp = m_IDRecoverFromDisp(intPortNo%)

End Property
'----------------------------------------------------------------------------

Public Property Get ptyCarrierIDRecoveryMode(ByVal intPortNo As Integer) As Integer
    
    ptyCarrierIDRecoveryMode = m_CarrierIDRecoveryMode(intPortNo%)

End Property
'----------------------------------------------------------------------------

Public Property Let ptyCarrierIDRecoveryMode(ByVal intPortNo As Integer, ByVal intNewValue As Integer)
    
    m_CarrierIDRecoveryMode%(intPortNo%) = intNewValue%

End Property
'----------------------------------------------------------------------------

Public Property Let ptym_CarrierIDDispMode(ByVal intPortNo As Integer, ByVal blnValue As Boolean)
    
    m_CarrierIDDispMode(intPortNo%) = blnValue

End Property

Public Sub SetCarrierIDRecoveryDispData(ByVal intPortNo As Integer, _
                                        ByVal blnCarrierIDDispMode As Boolean, _
                                        ByVal strNewCarrierID As String)

    m_CarrierIDDispMode(intPortNo%) = blnCarrierIDDispMode
    m_strNewCarrierID$(intPortNo%) = strNewCarrierID$

End Sub
'----------------------------------------------------------------------------

Public Sub GetCarrierIDRecoveryDispData(ByVal intPortNo As Integer, _
                                        ByRef blnCarrierIDDispMode As Boolean, _
                                        ByRef strNewCarrierID As String)

    blnCarrierIDDispMode = m_CarrierIDDispMode(intPortNo%)
    strNewCarrierID$ = m_strNewCarrierID$(intPortNo%)

End Sub
'----------------------------------------------------------------------------

Public Sub CarrierIDRecoveryFormShow(ByVal intPortNo As Integer)
    
    ptyCarrierIDRecoveryMode(intPortNo%) = LID_ERROR_WAIT
    ptym_CarrierIDDispMode(intPortNo%) = True
    
    If Not fncGetFormLoaded("CarrierIDRecovery") Then
        Load frmCarrierIDRecovery
    End If
        
    frmCarrierIDRecovery.Show
    
    ' フォームが起動フラグOn
    m_IDRecoverFromDisp(intPortNo%) = True

End Sub
'----------------------------------------------------------------------------

Public Sub CarrierIDRecoveryFormHide(ByVal intPortNo As Integer)
    
    ' フォームが起動フラグOff
     m_IDRecoverFromDisp(intPortNo%) = False
    ' モードを初期値に戻す
    ptyCarrierIDRecoveryMode(intPortNo%) = LID_ERROR_NONE
        
    ' フォームが起動されている場合
    If fncGetFormLoaded("CarrierIDRecovery") Then
        
        If Not m_IDRecoverFromDisp(1) _
         And Not m_IDRecoverFromDisp(2) _
         And Not m_IDRecoverFromDisp(3) _
         And Not m_IDRecoverFromDisp(4) Then

            ' フォームを消す
            Unload frmCarrierIDRecovery
            
        End If
        
    End If

End Sub
'----------------------------------------------------------------------------






