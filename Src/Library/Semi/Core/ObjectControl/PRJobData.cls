VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "PRJobData"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：ﾌﾟﾛｾｽｼﾞｮﾌﾞﾃﾞｰﾀﾓｼﾞｭｰﾙ
' ﾌｧｲﾙ正式名：PRJobData.cls
' ﾌｧｲﾙの説明：ﾌﾟﾛｾｽｼﾞｮﾌﾞﾃﾞｰﾀを管理するﾓｼﾞｭｰﾙ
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
' 内部定数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Const MDEF_HOST_WORK_MAX                As Integer = 25     ' ワーク最大枚数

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
Private m_strPRJobID                            As String
Private m_strLPCarrierID                        As String
Private m_intPortNumber                         As Integer
Private m_intSubstCount                         As Integer
Private m_intSlotID(1 To MDEF_HOST_WORK_MAX)    As Integer
Private m_strPPID                               As String
Private m_ePJState(0 To 1)                      As E_PJ_State
' Ins. 2015/10/01 by Y.Tanabe ***>
Private m_ePJStateBeforePause                   As E_PJ_State   ' Pause受信前のステータスを記憶する
' <***
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

' プロセスジョブデータを初期化する
Public Sub Init_ObjectData()

    Dim Lp1     As Integer

    m_strPRJobID$ = ""
    m_strLPCarrierID$ = ""
    m_strPPID$ = ""
    m_intPortNumber% = 0
    m_intSubstCount% = 0
    For Lp1% = 1 To MDEF_HOST_WORK_MAX%
        m_intSlotID(Lp1%) = 0
    Next Lp1%
    m_ePJState(eOld) = E_PJ_State.NoState
    m_ePJState(eNew) = E_PJ_State.NoState
    
End Sub

' PRJobIDを取得する
Public Property Get PRJobID() As String

    PRJobID$ = m_strPRJobID

End Property

' PRJobIDを設定する
Public Property Let PRJobID(ByVal strValue As String)

    m_strPRJobID$ = strValue

End Property

' PPIDを取得する
Public Property Get PPID() As String

    PPID = m_strPPID$

End Property

' PPIDを設定する
Public Property Let PPID(ByVal strValue As String)

    m_strPPID$ = strValue

End Property

' Ins. 2015/10/01 by Y.Tanabe ***>
' Pause受信前のプロセスジョブ状態を設定する
Public Property Let PJStateBeforePause(ByVal eValue As E_PJ_State)

    m_ePJStateBeforePause = eValue
    
End Property

' Pause受信前のプロセスジョブ状態を取得する
Public Property Get PJStateBeforePause() As E_PJ_State

    PJStateBeforePause = m_ePJStateBeforePause
    
End Property
' <***

' PortNumberを取得する
Public Property Get PortNumber() As Integer

    PortNumber = m_intPortNumber%

End Property

' PortNumberを設定する
Public Property Let PortNumber(ByVal intValue As Integer)

    m_intPortNumber% = intValue%

End Property

' LPCarrierIDを設定する
Public Property Let LPCarrierID(ByVal strValue As String)

    m_strLPCarrierID = strValue$
    
End Property

' LPCarrierIDを取得する
Public Property Get LPCarrierID() As String

    LPCarrierID = m_strLPCarrierID
    
End Property

' PJ管理の基板枚数を設定する
Public Property Let SubstrateCount(ByVal intValue As Integer)

    m_intSubstCount% = intValue%
    
End Property

' PJ管理の基板枚数を取得する
Public Property Get SubstrateCount() As Integer

    SubstrateCount = m_intSubstCount%
    
End Property

' SlotIDを取得する
Public Property Get SlotID(ByVal intIndex As Integer) As Integer

    SlotID = m_intSlotID(intIndex%)

End Property

' SlotIDを設定する
Public Property Let SlotID(ByVal intIndex As Integer, ByVal intValue As Integer)

    m_intSlotID(intIndex%) = intValue%

End Property

' プロセスジョブ状態を取得する
Public Property Get PJState(Optional ByVal eState As Long = 1) As E_PJ_State

    PJState = m_ePJState(eState)
    
End Property

' プロセスジョブ状態を設定する
Public Property Let PJState(Optional ByVal eState As Long = 1, ByVal eValue As E_PJ_State)

    m_ePJState(eState) = eValue
    
End Property

' プロセスジョブ変化状態を監視する
Public Function Check_PRJobState() As Boolean

    Dim intPJSM         As Integer      ' プロセスジョブ状態遷移番号
    Dim intGroupNum     As Integer
    Dim lngCount        As Long
    Dim strPJID         As String
    Dim strCJID         As String
    
    Select Case m_ePJState(eOld)
    ' プロセスが完了した状態
    Case E_PJ_State.ProcessComplete, E_PJ_State.Stopped, E_PJ_State.Aborted
        ' PJ NoStateへ移行する
        ' Rep. 2015/11/05 by Y.Tanabe ***>
        'm_ePJState(eNew) = E_PJ_State.NoState
        If IsExists_PortNum(m_intPortNumber) Then
            If Get_PortCarrierID(m_intPortNumber) = "" Or Get_PortCarrierID(m_intPortNumber) <> m_strLPCarrierID$ Then
                m_ePJState(eNew) = E_PJ_State.NoState
            End If
        End If
        ' <***
            
    End Select
    
    If m_ePJState(eNew) = m_ePJState(eOld) Then
        ' 状態変化なし
        Check_PRJobState = False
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
            intPJSM% = 11                   ' PJSM#11:WaitingForStart⇒Stopping
        Case E_PJ_State.Aborting
            intPJSM% = 13                   ' PJSM#13:WaitingForStart⇒Aborting
        End Select
    
    ' Processing
    Case E_PJ_State.Processing
        Select Case m_ePJState(eNew)
        Case E_PJ_State.ProcessComplete
            intPJSM% = 6                    ' PJSM#06:Processing⇒ProcessComplete
        Case E_PJ_State.Pausing
            intPJSM% = 8                    ' PJSM#08:Processing⇒Pausing
        Case E_PJ_State.Stopping
            intPJSM% = 11                   ' PJSM#11:Processing⇒Stopping (この状態はない)
        Case E_PJ_State.Aborting
            intPJSM% = 13                   ' PJSM#13:Processing⇒Aborting
        End Select
    
    ' ProcessComplete
    Case E_PJ_State.ProcessComplete
        Select Case m_ePJState(eNew)
        Case E_PJ_State.NoState
            intPJSM% = 7                    ' PJSM#07:PostActive⇒NoState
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
        Case E_PJ_State.Aborting
            intPJSM% = 15                   ' PJSM#10:Paused⇒Aborting
        End Select
    
    ' Aborting
    Case E_PJ_State.Aborting
        Select Case m_ePJState(eNew)
        Case E_PJ_State.Aborted
            intPJSM% = 16                   ' PJSM#09:Aborting⇒Aborted
        End Select
    
    ' Aborted
    Case E_PJ_State.Aborted
        Select Case m_ePJState(eNew)
        Case E_PJ_State.NoState
            intPJSM% = 7                    ' PJSM#07:PostActive⇒NoState
        End Select
    
    ' Stopping
    Case E_PJ_State.Stopping
        Select Case m_ePJState(eNew)
        Case E_PJ_State.Aborting
            intPJSM% = 14                   ' PJSM#14:Stopping⇒Aborting
        Case E_PJ_State.Stopped
            intPJSM% = 17                   ' PJSM#17:Stopping⇒Stopped
        End Select
    
    ' Stopped
    Case E_PJ_State.Stopped
        Select Case m_ePJState(eNew)
        Case E_PJ_State.NoState
            intPJSM% = 7                    ' PJSM#07:PostActive⇒NoState
        End Select
    
    End Select
    
    If IsHostSupport() Then
        ' イベント報告
        Call g_clsEventCtrl.HostEvent_PJSM(intPJSM%, m_strPRJobID$, m_ePJState(eNew))
'        'billy test
'        If intPJSM% = 4 Then
'            Call WriteTxt2("m_strPRJobID$" & m_strPRJobID$)
'        End If
'        'billy test
    End If
    
    m_ePJState(eOld) = m_ePJState(eNew)
    
    ' 状態変化あり
    Check_PRJobState = True

End Function
