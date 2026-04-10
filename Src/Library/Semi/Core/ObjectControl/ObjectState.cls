VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ObjectState"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：Object状態制御ﾓｼﾞｭｰﾙ
' ﾌｧｲﾙ正式名：ObjectState.cls
' ﾌｧｲﾙの説明：Object状態を管理するﾓｼﾞｭｰﾙ
'
'
' ===========================================================================
'
' +--------------------------------------------------------------------+
' |                                                                    |
' | このソフトウェアの著作権は、セファテクノロジー株式会社にあります。 |
' | セファテクノロジー株式会社の書面による許諾を受けることなく、       |
' | 複写・転載・転用すること、複製する事、及び配布する事は禁止します。 |
' | このソフトウェアに搭載された機能・情報の使用による第三者の         |
' | 特許権・実用新案権・意匠権・著作権の侵害について、                 |
' | 弊社はその責任を負いません。                                       |
' | このソフトウェアに搭載された機能・内容は、特に理由を定める事や 、  |
' | 予告する事なく将来変更する場合があります。                         |
' |                                                                    |
' +--------------------------------------------------------------------+
'
Option Explicit

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 外部提供 列挙値
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Enum E_NewOldState
    eOld = 0
    eNew
End Enum

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 内部変数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private m_ePJState(0 To 1)          As E_PJ_State
Private m_eCJState(0 To 1)          As E_CJ_State
Private m_intBatchNum               As Integer
' Ins. 2014/03/14 by Y.Tanabe ***>
Private m_eCJCmpState               As E_CJCompleteState
' <***
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

' オブジェクト状態を初期化する
Public Sub Init_ObjectState()

    ' Ins. 2014/03/28 by Y.Tanabe ***>
    m_ePJState(eOld) = E_PJ_State.NoState
    m_eCJState(eOld) = E_CJ_State.NoState
    ' <***
    m_ePJState(eNew) = E_PJ_State.NoState
    m_eCJState(eNew) = E_CJ_State.NoState
    ' Del. GEM300対応 ***> SVID不要のため削除する
    'g_clsStatusCtrl.SetSVID_ControlJobState = E_CJ_State.NoState
    ' <***
    
End Sub

' バッチ番号を設定する
Public Sub Set_BatchNum(ByVal intBatchNum As Integer)

    m_intBatchNum% = intBatchNum

End Sub

' プロセスジョブ状態を設定する
' Rep. 2014/03/28 by Y.Tanabe ***>
'Public Property Let Set_ProcessJobState(ByVal eValue As E_PJ_State)
'    m_ePJState(eNew) = eValue
'
'End Property
Public Property Let Set_ProcessJobState(Optional ByVal blnNew As Boolean = True, _
                                        ByVal eValue As E_PJ_State)

    If blnNew Then
        m_ePJState(eNew) = eValue
    Else
        m_ePJState(eOld) = eValue
    End If
    
End Property
' <***

Public Property Get Get_ProcessJobState() As E_PJ_State

    Get_ProcessJobState = m_ePJState(eNew)
    
End Property

' プロセスジョブが生成可能な状態かどうか判定する
Public Function IsPossible_CreateProcessJob() As Boolean
    Dim blnRet          As Boolean
    
    blnRet = False
    
    ' PJ_StateがNoStateであるか判定する
    If m_ePJState(eNew) = E_PJ_State.NoState Then
    
        ' CJ_StateがNoStateであるか判定する
        If m_eCJState(eNew) = E_CJ_State.NoState Then
            ' オブジェクト生成可能状態である
            blnRet = True
    
        End If
    End If
    
    IsPossible_CreateProcessJob = blnRet

End Function

' Rep. 2014/03/11 by Y.Tanabe ***>
'' プロセスジョブ変化状態を監視する
'Public Function Check_ProcessJobState() As Boolean
'    Dim intGroupNum     As Integer
'    Dim strPJID         As String
'
'    Select Case m_ePJState(eOld)
'    ' プロセスが開始した状態
'    Case E_PJ_State.Processing
'        ' バッチ番号のキャリア及び基板が全て搬出された
'        If GetBatchAllWorkOut(m_intBatchNum%) Then
'            ' PJ No Stateへ移行する
'            m_ePJState(eNew) = E_PJ_State.NoState
'        End If
'
'    ' プロセスが完了した状態
'    Case E_PJ_State.ProcessComplete
'        ' バッチ番号のキャリア及び基板が全て搬出された
'        If GetBatchAllWorkOut(m_intBatchNum%) Then
'            ' PJ No Stateへ移行する
'            m_ePJState(eNew) = E_PJ_State.NoState
'        End If
'
'    ' 一時停止中の状態
'    Case E_PJ_State.Pausing
'        ' Puase中判定
'        If IsPause(1) Then
'            ' Resume可能
'            If IsPossible_Resume(1) Then
'                ' PJ Pausedへ移行する
'                m_ePJState(eNew) = E_PJ_State.Paused
'            End If
'        End If
'
'    ' RESUMEまたはSTOPまたはABORTコマンドを待っている状態
'    Case E_PJ_State.Paused
'        ' バッチ番号のキャリア及び基板が全て搬出された
'        If GetBatchAllWorkOut(m_intBatchNum%) Then
'            ' PJ No Stateへ移行する
'            m_ePJState(eNew) = E_PJ_State.NoState
'        End If
'
'    ' 実行中の処理を直ちに終了する状態
'    Case E_PJ_State.Aborting
'        strPJID$ = Get_ProcessJobID(m_intBatchNum%)
'        If strPJID$ <> "" Then
'            intGroupNum% = Get_PJStatusGroupNumber(strPJID$)
'            If intGroupNum% <> 0 Then
'                ' Abort中Off
'                If Not IsAbort(intGroupNum%) Then
'                    ' バッチ番号のキャリア及び基板が全て搬出された
'                    If GetBatchAllWorkOut(m_intBatchNum%) Then
'                        ' PJ Abortedへ移行する
'                        m_ePJState(eNew) = E_PJ_State.Aborted
'                    End If
'                End If
'            End If
'        End If
'
'    ' APORTINGの最終状態
'    Case E_PJ_State.Aborted
'        ' PJ No Stateへ移行する
'        m_ePJState(eNew) = E_PJ_State.NoState
'
'    End Select
'
'    If m_ePJState(eNew) = m_ePJState(eOld) Then
'        ' 状態変化なし
'        Check_ProcessJobState = False
'        Exit Function
'    End If
'
'    Select Case m_ePJState(eNew)
'    ' プロセスがない状態
'    Case E_PJ_State.NoState
'        ' プロセスジョブデータ初期化
'        Call Clear_ProcessData(m_intBatchNum%)
'
'    ' プロセスジョブを受け付けた状態
'    Case E_PJ_State.Queued
'        ' Ins. 2014/01/10 by Y.Tanabe ===>
'        ' プロセスジョブ報告 S16F9
'        Call ProcessJobEventRepoert(m_intBatchNum%)
'        ' <===
'
'        ' PJ Queued 報告
'        Call g_clsEventCtrl.HostEvent_PJQueued(m_intBatchNum%)
'
'    ' プロセスジョブがキーに作成されている状態
'    Case E_PJ_State.SettingUp
'        Call g_clsEventCtrl.HostEvent_PJSettingUp(m_intBatchNum%)
'
'    ' 手動スタート待ちの状態
'    Case E_PJ_State.WaitingForStart
'        ' この状態へは移行しないので、処理なし
'
'    ' プロセスが開始した状態
'    Case E_PJ_State.Processing
'        Call g_clsEventCtrl.HostEvent_PJProcessing(m_intBatchNum%)
'
'    ' プロセスが完了した状態
'    Case E_PJ_State.ProcessComplete
'        Call g_clsEventCtrl.HostEvent_PJComplete(m_intBatchNum%)
'
'    ' 一時停止中の状態
'    Case E_PJ_State.Pausing
'        Call g_clsEventCtrl.HostEvent_PJPausing(m_intBatchNum%)
'
'    ' RESUMEまたはSTOPまたはABORTコマンドを待っている状態
'    Case E_PJ_State.Paused
'        Call g_clsEventCtrl.HostEvent_PJPaused(m_intBatchNum%)
'
'    ' 実行中の処理を直ちに終了する状態
'    Case E_PJ_State.Aborting
'        Call g_clsEventCtrl.HostEvent_PJAborting(m_intBatchNum%)
'
'    ' APORTINGの最終状態
'    Case E_PJ_State.Aborted
'        Call g_clsEventCtrl.HostEvent_PJAborted(m_intBatchNum%)
'
'    ' プロセス停止処理中の状態
'    Case E_PJ_State.Stopping
'        ' この状態へは移行しないので、処理なし
'
'    ' STOPPINGの最終状態
'    Case E_PJ_State.Stopped
'        ' この状態へは移行しないので、処理なし
'
'    End Select
'
'    Call Set_ProcessJobStatus(m_intBatchNum%, m_ePJState(eNew))
'
'    m_ePJState(eOld) = m_ePJState(eNew)
'
'    ' 状態変化あり
'    Check_ProcessJobState = True
'
'End Function

' プロセスジョブ変化状態を監視する
Public Function Check_ProcessJobState() As Boolean

    Dim intPJSM         As Integer      ' プロセスジョブ状態遷移番号
    Dim intGroupNum     As Integer
    Dim lngCount        As Long
    Dim strPJID         As String
    Dim strCJID         As String
    
    Select Case m_ePJState(eOld)
    ' 一時停止中の状態
    Case E_PJ_State.Pausing
        ' Rep. 2014/10/01 by Y.Tanabe ***>
        'strPJID$ = Get_ProcessJobID(m_intBatchNum%)
        strPJID$ = Trim$(Get_ProcessJobID(m_intBatchNum%))
        ' <***
        If strPJID$ <> "" Then
            intGroupNum% = Get_PJStatusGroupNumber(strPJID$)
            If intGroupNum% <> 0 Then
                ' Puase中判定
                If IsPause(intGroupNum%) Then
                    ' Resume可能
                    If IsPossible_Resume(intGroupNum%) Then
                        ' PJ Pausedへ移行する
                        Call Set_ProcessJobStatus(m_intBatchNum%, E_PJ_State.Paused)
                    End If
                End If
            End If
        End If

    ' RESUMEまたはSTOPまたはABORTコマンドを待っている状態
    Case E_PJ_State.Paused

    ' 実行中の処理を直ちに終了する状態
    Case E_PJ_State.Aborting
        ' Rep. 2014/10/01 by Y.Tanabe ***>
        'strPJID$ = Get_ProcessJobID(m_intBatchNum%)
        strPJID$ = Trim$(Get_ProcessJobID(m_intBatchNum%))
        ' <***
        If strPJID$ <> "" Then
            intGroupNum% = Get_PJStatusGroupNumber(strPJID$)
            If intGroupNum% <> 0 Then
                ' Abort中Off
                If Not IsAbort(intGroupNum%) Then
                    ' バッチ番号のキャリア及び基板がステージから搬出された
                    If GetBatchStageWorkOut(m_intBatchNum%) Then
                        ' PJ Abortedへ移行する
                        Call Set_ProcessJobStatus(m_intBatchNum%, E_PJ_State.Aborted)
                    End If
                End If
            End If
        ' Ins. 2014/10/01 by Y.Tanabe ***>
        Else
            ' PJ NoStateへ移行する
            Call Set_ProcessJobStatus(m_intBatchNum%, E_PJ_State.NoState)
        ' <***
        End If
    
    ' Ins. 2014/10/01 by Y.Tanabe ***>
    ' APORTINGの最終状態
    Case E_PJ_State.Aborted
        If m_ePJState(eNew) = E_PJ_State.Aborted Then
            ' PJ NoStateへ移行する
            Call Set_ProcessJobStatus(m_intBatchNum%, E_PJ_State.NoState)
        End If
    ' <***
        
    ' プロセス停止処理中の状態
    Case E_PJ_State.Stopping
        ' Rep. 2014/10/01 by Y.Tanabe ***>
        'strPJID$ = Get_ProcessJobID(m_intBatchNum%)
        strPJID$ = Trim$(Get_ProcessJobID(m_intBatchNum%))
        ' <***
        If strPJID$ <> "" Then
            intGroupNum% = Get_PJStatusGroupNumber(strPJID$)
            If intGroupNum% <> 0 Then
                ' Abort中Off
                If Not IsAbort(intGroupNum%) Then
                    ' バッチ番号のキャリア及び基板がステージから搬出された
                    If GetBatchStageWorkOut(m_intBatchNum%) Then
                        ' PJ Stopedへ移行する
                        Call Set_ProcessJobStatus(m_intBatchNum%, E_PJ_State.Stopped)
                    End If
                End If
            End If
        ' Ins. 2014/10/01 by Y.Tanabe ***>
        Else
            ' PJ NoStateへ移行する
            Call Set_ProcessJobStatus(m_intBatchNum%, E_PJ_State.NoState)
        ' <***
        End If
        
    ' Ins. 2014/10/01 by Y.Tanabe ***>
    ' STOPPINGの最終状態
    Case E_PJ_State.Stopped
        If m_ePJState(eNew) = E_PJ_State.Stopped Then
            ' PJ NoStateへ移行する
            Call Set_ProcessJobStatus(m_intBatchNum%, E_PJ_State.NoState)
        End If
        
    Case E_PJ_State.ProcessComplete
        If m_ePJState(eNew) = E_PJ_State.ProcessComplete Then
            ' PJ NoStateへ移行する
            Call Set_ProcessJobStatus(m_intBatchNum%, E_PJ_State.NoState)
        End If
    ' <***
    End Select
    
    If m_ePJState(eNew) = m_ePJState(eOld) Then
        ' 状態変化なし
        Check_ProcessJobState = False
        Exit Function
    End If
    
    Select Case m_ePJState(eOld)
    ' 状態なし
    Case E_PJ_State.NoState
        Select Case m_ePJState(eNew)
        Case E_PJ_State.Queued
            intPJSM% = 1                    ' PJSM#01:NoState⇒Queued
        End Select
    
    ' Queued/Pooled
    Case E_PJ_State.Queued
        Select Case m_ePJState(eNew)
        Case E_PJ_State.SettingUp
            intPJSM% = 2                    ' PJSM#02:Queued⇒SettingUp
        
        Case E_PJ_State.NoState
            intPJSM% = 18                   ' PJSM#18:Queued⇒NoState
            
            If m_eCJState(eNew) = E_CJ_State.Complete Then
                ' CJ NoStateへ移行
                Call Set_ControlJobStatus(m_intBatchNum%, E_CJ_State.NoState)
            End If
        End Select
    
    ' SettingUp
    Case E_PJ_State.SettingUp
        Select Case m_ePJState(eNew)
        Case E_PJ_State.WaitingForStart
            intPJSM% = 3                    ' PJSM#03:SettingUp⇒WaitingForStart
        
        Case E_PJ_State.Processing
            intPJSM% = 4                    ' PJSM#04:SettingUp⇒Processing
        End Select
    
    ' WaitingForStart
    Case E_PJ_State.WaitingForStart
        Select Case m_ePJState(eNew)
        Case E_PJ_State.Processing
            intPJSM% = 5                    ' PJSM#05:WaitingForStart⇒Processing
        
        Case E_PJ_State.Pausing
            intPJSM% = 8                    ' PJSM#08:WaitingForStart⇒Pausing
        
        Case E_PJ_State.Stopping
            intPJSM% = 11                   ' PJSM#11:WaitingForStart⇒Stopping (この状態はない)
            Call SetStageSubstProcState(m_intBatchNum%, E_SubstProcState.Stopped)
        
        Case E_PJ_State.Aborting
            intPJSM% = 13                   ' PJSM#13:WaitingForStart⇒Aborting
            
            Call SetStageSubstProcState(m_intBatchNum%, E_SubstProcState.Aborted)
        End Select
    
    ' Processing
    Case E_PJ_State.Processing
        Select Case m_ePJState(eNew)
        Case E_PJ_State.ProcessComplete
            intPJSM% = 6                    ' PJSM#06:Processing⇒ProcessComplete
            ' Del. 2014/10/01 by Y.Tanabe ***>
            '' CJ Completeへ移行する
            'Call Set_ControlJobStatus(m_intBatchNum%, E_CJ_State.Complete, E_CJCompleteState.PJCompleted)
            ' <***
        
        Case E_PJ_State.Pausing
            intPJSM% = 8                    ' PJSM#08:Processing⇒Pausing
        
        Case E_PJ_State.Stopping
            intPJSM% = 11                   ' PJSM#11:Processing⇒Stopping (この状態はない)
            Call SetStageSubstProcState(m_intBatchNum%, E_SubstProcState.Stopped)
            
        Case E_PJ_State.Aborting
            intPJSM% = 13                   ' PJSM#13:Processing⇒Aborting
            Call SetStageSubstProcState(m_intBatchNum%, E_SubstProcState.Aborted)
        End Select
    
    ' ProcessComplete
    Case E_PJ_State.ProcessComplete
        Select Case m_ePJState(eNew)
        Case E_PJ_State.NoState
            intPJSM% = 7                    ' PJSM#07:PostActive⇒NoState
            ' Rep. 2014/10/01 by Y.Tanabe ***>
            '' CJ NoStateへ移行
            'Call Set_ControlJobStatus(m_intBatchNum%, E_CJ_State.NoState)
            
            ' CJ Completeへ移行
            Call Set_ControlJobStatus(m_intBatchNum%, E_CJ_State.Complete, E_CJCompleteState.PJCompleted)
            ' <***
        End Select
    
    ' Pausing
    Case E_PJ_State.Pausing
        Select Case m_ePJState(eNew)
        Case E_PJ_State.Paused
            intPJSM% = 9                    ' PJSM#09:Pausing⇒Paused
        End Select
    
    ' Paused
    Case E_PJ_State.Paused
        Select Case m_ePJState(eNew)
        Case E_PJ_State.WaitingForStart
            intPJSM% = 10                   ' PJSM#10:Paused⇒WaitingForStart
        
        Case E_PJ_State.Processing
            intPJSM% = 10                   ' PJSM#10:Paused⇒Processing
        
        Case E_PJ_State.Stopping
            intPJSM% = 12                   ' PJSM#12:Paused⇒Stopping
            Call SetStageSubstProcState(m_intBatchNum%, E_SubstProcState.Stopped)
        
        Case E_PJ_State.Aborting
            intPJSM% = 15                   ' PJSM#10:Paused⇒Aborting
            Call SetStageSubstProcState(m_intBatchNum%, E_SubstProcState.Aborted)
        End Select
    
    ' Aborting
    Case E_PJ_State.Aborting
        Select Case m_ePJState(eNew)
        Case E_PJ_State.Aborted
            intPJSM% = 16                   ' PJSM#09:Aborting⇒Aborted
            ' Del. 2014/10/01 by Y.Tanabe ***>
            '' CJ Completeへ移行する
            'Call Set_ControlJobStatus(m_intBatchNum%, E_CJ_State.Complete, E_CJCompleteState.Recv_CJAbort)
            ' <***
        End Select
    
    ' Aborted
    Case E_PJ_State.Aborted
        Select Case m_ePJState(eNew)
        Case E_PJ_State.NoState
            intPJSM% = 7                    ' PJSM#07:PostActive⇒NoState
            ' Rep. 2014/10/01 by Y.Tanabe ***>
            '' CJ NoStateへ移行
            'Call Set_ControlJobStatus(m_intBatchNum%, E_CJ_State.NoState)
            
            ' CJ Completeへ移行する
            Call Set_ControlJobStatus(m_intBatchNum%, E_CJ_State.Complete, E_CJCompleteState.Recv_CJAbort)
            ' <***
        End Select
    
    ' Stopping
    Case E_PJ_State.Stopping
        Select Case m_ePJState(eNew)
        Case E_PJ_State.Aborting
            intPJSM% = 14                   ' PJSM#14:Stopping⇒Aborting (この状態はない)
        
        Case E_PJ_State.Stopped
            intPJSM% = 17                   ' PJSM#17:Stopping⇒Stopped
            ' Del. 2014/10/01 by Y.Tanabe ***>
            '' CJ Completeへ移行する
            'Call Set_ControlJobStatus(m_intBatchNum%, E_CJ_State.Complete, E_CJCompleteState.Recv_CJStop)
            ' <***
        End Select
    
    ' Stopped
    Case E_PJ_State.Stopped
        Select Case m_ePJState(eNew)
        Case E_PJ_State.NoState
            intPJSM% = 7    ' PJSM#07:PostActive⇒NoState
            ' Rep. 2014/10/01 by Y.Tanabe ***>
            '' CJ NoStateへ移行する
            'Call Set_ControlJobStatus(m_intBatchNum%, E_CJ_State.NoState)
            
            ' CJ Completeへ移行する
            Call Set_ControlJobStatus(m_intBatchNum%, E_CJ_State.Complete, E_CJCompleteState.Recv_CJStop)
            ' <***
        End Select
    
    End Select
    
    If IsHostSupport() Then
        ' Del. 2014/10/01 by Y.Tanabe ***> S16F9は不要なので削除する。 PeerGroup社製 DiDaCTｼﾐｭﾚｰﾀに合わせる
        'If intPJSM% = 1 Then
        '    ' プロセスジョブ報告 S16F9
        '    Call ProcessJobEventRepoert(m_intBatchNum%)
        'End If
        ' <***
        
        ' イベント報告
        Call g_clsEventCtrl.HostEvent_PJSM(intPJSM%, m_intBatchNum%)
        
        ' プロセスジョブデータをクリアする
        If m_ePJState(eNew) = E_PJ_State.NoState Then
            Call Clear_ProcessData(m_intBatchNum%)
        End If
    End If
    
    m_ePJState(eOld) = m_ePJState(eNew)
    
    ' 状態変化あり
    Check_ProcessJobState = True

End Function
' <***

' プロセスジョブ状態を設定する
' Rep. 2014/03/28 by Y.Tanabe ***>
'Public Property Let Set_ControlJobState(ByVal eValue As E_CJ_State)
'
'    m_eCJState(eNew) = eValue
'
'End Property
Public Property Let Set_ControlJobState(Optional ByVal blnNew As Boolean = True, _
                                        ByVal eValue As E_CJ_State)

    If blnNew Then
        m_eCJState(eNew) = eValue
    Else
        m_eCJState(eOld) = eValue
    End If
    
End Property
' <***

Public Property Get Get_ControlJobState() As E_CJ_State

    Get_ControlJobState = m_eCJState(eNew)
    
End Property

' Rep. 2014/03/11 by Y.Tanabe ***>
'' コントロールジョブ状態変化を監視する
'Public Function Check_ControlJobState() As Boolean
'    Dim intBatchNum     As Integer
'
'    Select Case m_eCJState(eOld)
'    ' コントロールジョブが完了した状態
'    Case E_CJ_State.Complete
'        ' バッチ番号のキャリア及び基板が全て搬出された
'        If GetBatchAllWorkOut(m_intBatchNum%) Then
'            ' PJ Abortedへ移行する
'            m_eCJState(eNew) = E_CJ_State.NoState
'        End If
'
'    Case E_CJ_State.Executing
'        ' バッチ番号のキャリア及び基板が全て搬出された
'        If GetBatchAllWorkOut(m_intBatchNum%) Then
'            ' PJ No Stateへ移行する
'            m_eCJState(eNew) = E_CJ_State.NoState
'
'        End If
'
'    End Select
'
'    If m_eCJState(eNew) = m_eCJState(eOld) Then
'        ' 状態変化なし
'        Check_ControlJobState = False
'        Exit Function
'    End If
'
'    Select Case m_eCJState(eNew)
'
'    ' コントロールジョブが生成されていない状態
'    Case E_CJ_State.NoState
'        Call Clear_ObjectData(intBatchNum%)
'        ' Del. GEM300対応 ***> SVID不要のため削除する
'        'g_clsStatusCtrl.SetSVID_ControlJobState = E_CJ_State.NoState
'        ' <***
'
'    ' コントロールジョブが生成された状態
'    Case E_CJ_State.Queued
'        ' Del. GEM300対応 ***> SVID不要のため削除する
'        'g_clsStatusCtrl.SetSVID_ControlJobState = E_CJ_State.Queued
'        ' <***
'        Call g_clsEventCtrl.HostEvent_CJQueued(m_intBatchNum%)
'
'    ' コントロールジョブが予約された状態
'    Case E_CJ_State.Selected
'        ' Del. GEM300対応 ***> SVID不要のため削除する
'        'g_clsStatusCtrl.SetSVID_ControlJobState = E_CJ_State.Selected
'        ' >***
'        Call g_clsEventCtrl.HostEvent_CJSelected(m_intBatchNum%)
'
'    ' 手動またはHOSTからの始動命令を待っている状態
'    Case E_CJ_State.WaitingForStart
'        ' Del. GEM300対応 ***> SVID不要のため削除する
'        'g_clsStatusCtrl.SetSVID_ControlJobState = E_CJ_State.WaitingForStart
'        ' <***
'
'    ' プロセスジョブが利用可能と確認できた状態
'    Case E_CJ_State.Executing
'        ' Del. GEM300対応 ***> SVID不要のため削除する
'        'g_clsStatusCtrl.SetSVID_ControlJobState = E_CJ_State.Executing
'        ' <***
'        Call g_clsEventCtrl.HostEvent_CJExecuting(m_intBatchNum%)
'
'    ' コントロールジョブが中断している状態
'    Case E_CJ_State.Paused
'        ' Del. GEM300対応 ***> SVID不要のため削除する
'        'g_clsStatusCtrl.SetSVID_ControlJobState = E_CJ_State.Paused
'        ' <***
'        Call g_clsEventCtrl.HostEvent_CJPaused(m_intBatchNum%)
'
'    ' コントロールジョブが完了した状態
'    Case E_CJ_State.Complete
'        ' Del. GEM300対応 ***> SVID不要のため削除する
'        'g_clsStatusCtrl.SetSVID_ControlJobState = E_CJ_State.Complete
'        ' <***
'        Call g_clsEventCtrl.HostEvent_CJComplete(m_intBatchNum%)
'
'    End Select
'
'
'    Call Set_ControlJobStatus(m_intBatchNum%, m_eCJState(eNew))
'    m_eCJState(eOld) = m_eCJState(eNew)
'
'    ' 状態変化あり
'    Check_ControlJobState = False
'
'End Function

' コントロールジョブ状態変化を監視する
Public Function Check_ControlJobState() As Boolean
    
    Dim intCJSM         As Integer      ' コントロールジョブ状態遷移番号
    Dim intBatchNum     As Integer
    
    ' Ins. 2014/10/01 by Y.Tanabe ***>
    If m_ePJState(eNew) = E_PJ_State.NoState Then
        If m_eCJState(eOld) = E_CJ_State.Complete Then
            If m_eCJState(eNew) = E_CJ_State.Complete Then
                m_eCJState(eNew) = E_CJ_State.NoState
            End If
        End If
    End If
    ' <***
    
    If m_eCJState(eNew) = m_eCJState(eOld) Then
        ' 状態変化なし
        Check_ControlJobState = False
        Exit Function
    End If

    ' 状態遷移番号を生成する
    Select Case m_eCJState(eOld)
    ' 状態なし
    Case E_CJ_State.NoState
        Select Case m_eCJState(eNew)
        Case E_CJ_State.Queued
            intCJSM% = 1                            ' CJSM#01:NoState⇒Queued
        End Select
    
    ' Queued
    Case E_CJ_State.Queued
        Select Case m_eCJState(eNew)
        Case E_CJ_State.NoState
            intCJSM% = 2                            ' CJSM#02:Queued⇒NoState
        Case E_CJ_State.Selected
            intCJSM% = 3                            ' CJSM#03:Queued⇒Selected
        End Select
    
    ' Selected
    Case E_CJ_State.Selected
        Select Case m_eCJState(eNew)
        Case E_CJ_State.Queued
            intCJSM% = 4                            ' CJSM#04:Selected⇒Queued
        
        Case E_CJ_State.Executing
            intCJSM% = 5                            ' CJSM#05:Selected⇒Executing
                        
        Case E_CJ_State.WaitingForStart
            intCJSM% = 6                            ' CJSM#06:Selected⇒WaitingForStart
        End Select
    
    ' WaitingForStart
    Case E_CJ_State.WaitingForStart
        Select Case m_eCJState(eNew)
        Case E_CJ_State.Executing
            intCJSM% = 7                            ' CJSM#07:WaitingForStart⇒Executing
        Case E_CJ_State.Complete
            Select Case m_eCJCmpState
            Case E_CJCompleteState.PJCompleted
                intCJSM% = 10                       ' CJSM#10:Executing⇒Complete
            Case E_CJCompleteState.Recv_CJStop
                intCJSM% = 11                       ' CJSM#11:WaitingForStart⇒Completed(Stopped)
                
            Case E_CJCompleteState.Recv_CJAbort
                intCJSM% = 12                       ' CJSM#12:WaitingForStart⇒Completed(Aborted)
                
            Case Else
                intCJSM% = 10                       ' CJSM#10:Executing⇒Complete

            End Select
            
            ' Del. 2014/10/01 by Y.Tanabe ***>
            '' PJ NoStaeへ移行
            'Me.Set_ProcessJobState = E_PJ_State.NoState
            ' <***
        End Select
        
    ' Executing
    Case E_CJ_State.Executing
        Select Case m_eCJState(eNew)
        Case E_CJ_State.Paused
            intCJSM% = 8                            ' CJSM#08:Executing⇒Paused
        Case E_CJ_State.Complete
            Select Case m_eCJCmpState
            Case E_CJCompleteState.PJCompleted
                intCJSM% = 10                       ' CJSM#10:Executing⇒Complete
                
            Case E_CJCompleteState.Recv_CJStop
                intCJSM% = 11                       ' CJSM#11:Executing⇒Completed(Stopped)
                
            Case E_CJCompleteState.Recv_CJAbort
                intCJSM% = 12                       ' CJSM#12:Executing⇒Completed(Aborted)
            
            Case Else
                intCJSM% = 10                       ' CJSM#10:Executing⇒Complete
            End Select
            
            ' Del. 2014/10/01 by Y.Tanabe ***>
            '' PJ NoStaeへ移行
            'Call Set_ProcessJobStatus(m_intBatchNum%, E_PJ_State.NoState)
            ' <***
        End Select
        
    ' Paused
    Case E_CJ_State.Paused
        Select Case m_eCJState(eNew)
        Case E_CJ_State.Executing
            intCJSM% = 9                            ' CJSM#09:Paused⇒Executing
        Case E_CJ_State.Complete
            Select Case m_eCJCmpState
            Case E_CJCompleteState.Recv_CJStop
                intCJSM% = 11                       ' CJSM#11:Paused⇒Completed(Stopped)
            Case E_CJCompleteState.Recv_CJAbort
                intCJSM% = 12                       ' CJSM#12:Paused⇒Completed(Aborted)
            Case Else
                intCJSM% = 10                       ' CJSM#10:Executing⇒Complete
            End Select
            
            ' Del. 2014/10/01 by Y.Tanabe ***>
            '' PJ NoStaeへ移行
            'Call Set_ProcessJobStatus(m_intBatchNum%, E_PJ_State.NoState)
            ' <***
        End Select
        
    ' Complete
    Case E_CJ_State.Complete
        Select Case m_eCJState(eNew)
        Case E_CJ_State.NoState
            intCJSM% = 13                           ' CJSM#10:Executing⇒Complete
        End Select
    
    End Select
    
    If IsHostSupport() Then
        ' イベント報告
        Call g_clsEventCtrl.HostEvent_CJSM(intCJSM%, m_intBatchNum%)
        
        ' コントロールジョブデータをクリアする
        If m_eCJState(eNew) = E_CJ_State.NoState Then
            Clear_ObjectData (m_intBatchNum%)
        End If
    End If

    m_eCJState(eOld) = m_eCJState(eNew)

    ' 状態変化あり
    Check_ControlJobState = True

End Function
' <***

' オブジェクトが生成可能な状態かどうか判定する
Public Function IsPossible_CreateNewObject() As Boolean
    Dim blnRet          As Boolean
    
    blnRet = False
    
    ' PJ_StateがQueuedであるか判定する
    If m_ePJState(eNew) = E_PJ_State.Queued Then
            
        ' CJ_StateがNoStateであるか判定する
        If m_eCJState(eNew) = E_CJ_State.NoState Then
            ' オブジェクト生成可能状態である
            blnRet = True
            
        End If
    End If
    
    IsPossible_CreateNewObject = blnRet

End Function

' Ins. 2014/03/28 by Y.Tanabe ***>
Public Property Let SetCJCmpState(ByVal eValue As E_CJCompleteState)

    m_eCJCmpState = eValue

End Property
' <***

