VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CtrlJobData"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：ｺﾝﾄﾛｰﾙｼﾞｮﾌﾞﾃﾞｰﾀﾓｼﾞｭｰﾙ
' ﾌｧｲﾙ正式名：CtrlJobData.cls
' ﾌｧｲﾙの説明：ｺﾝﾄﾛｰﾙｼﾞｮﾌﾞを管理するﾓｼﾞｭｰﾙ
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
Private m_strCtrlJobID                          As String
Private m_strLPCarrierID                        As String
Private m_strUPCarrierID                        As String
Private m_strGUPCarrierID                       As String
Private m_blnStartMethod                        As Boolean
Private m_intGroupNumber                        As Integer
Private m_intPortNumber                         As Integer
Private m_intPRJobCount                         As Integer
Private m_strPRJobID(1 To MDEF_HOST_WORK_MAX%)  As String
Private m_eCJState(0 To 1)                      As E_CJ_State
Private m_eCJCmpState                           As E_CJCompleteState
Private m_varCreateTime                         As Variant        ' YYYYMMDDHHmmsscc
Private m_intBatchNumber                        As Integer
' Ins. 2015/10/16 by Y.Tanabe ***>
Private m_intInspectSlotNo(1 To 2)              As Integer      ' 検査ｶｾｯﾄ行き指定
' <***
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

' オブジェクト状態を初期化する
Public Sub Init_ObjectData()

    Dim Lp1     As Integer

    m_strCtrlJobID$ = ""
    m_strLPCarrierID$ = ""
    m_strUPCarrierID$ = ""
    m_strGUPCarrierID$ = ""
    m_blnStartMethod = True
    m_intGroupNumber = 0
    m_intPortNumber = 0
    m_intPRJobCount = 0
    For Lp1% = 1 To MDEF_HOST_WORK_MAX
        m_strPRJobID(Lp1%) = ""
    Next Lp1%
    m_eCJState(eOld) = E_CJ_State.NoState
    m_eCJState(eNew) = E_CJ_State.NoState
    m_eCJCmpState = E_CJCompleteState.NoState
    m_varCreateTime = CDec(0)
    m_intBatchNumber% = 0
    
    ' Ins. 2017/04/21 by Y.Tomita ***>
    Inspect1SlotNo = 0
    Inspect2SlotNo = 0
    ' <***
    
End Sub

' コントロールジョブ状態を設定する
Public Property Let CJState(Optional ByVal eState As Long = 1, ByVal eValue As E_CJ_State)
    
    m_eCJState(eState) = eValue
    
End Property

' コントロールジョブ状態を取得する
Public Property Get CJState(Optional ByVal eState As Long = 1) As E_CJ_State

    CJState = m_eCJState(eState)
    
End Property

' コントロールジョブIDを取得する
Public Property Get CtrlJobID() As String

    CtrlJobID = m_strCtrlJobID$
    
End Property

' コントロールジョブIDを設定する
Public Property Let CtrlJobID(ByVal strValue As String)

    m_strCtrlJobID$ = strValue

End Property

' グループ番号を取得する
Public Property Get GroupNumber() As Integer

    GroupNumber = m_intGroupNumber%

End Property

' グループ番号を設定する
Public Property Let GroupNumber(ByVal intValue As Integer)

    m_intGroupNumber% = intValue%

End Property

' キャリアのポート番号を取得する
Public Property Get PortNumber() As Integer

    PortNumber = m_intPortNumber%

End Property

' キャリアのポート番号を設定する
Public Property Let PortNumber(ByVal intValue As Integer)

    m_intPortNumber% = intValue%

End Property

' StartMethodを取得する
Public Property Get StartMethod() As Boolean

    StartMethod = m_blnStartMethod

End Property

' StartMethodを設定する
Public Property Let StartMethod(ByVal blnValue As Boolean)

    m_blnStartMethod = blnValue

End Property

' LPCarrierIDを取得する
Public Property Get LPCarrierID() As String

    LPCarrierID = m_strLPCarrierID$

End Property

' LPCarrierIDを設定する
Public Property Let LPCarrierID(ByVal strValue As String)

    m_strLPCarrierID$ = strValue

End Property

' UPCarrierIDを取得する
Public Property Get UPCarrierID() As String

    UPCarrierID = m_strUPCarrierID$

End Property

' UPCarrierIDを設定する
Public Property Let UPCarrierID(ByVal strValue As String)

    m_strUPCarrierID$ = strValue

End Property

' GUPCarrierIDを取得する
Public Property Get GUPCarrierID() As String

    GUPCarrierID = m_strGUPCarrierID$

End Property

' GUPCarrierIDを設定する
Public Property Let GUPCarrierID(ByVal strValue As String)

    m_strGUPCarrierID$ = strValue

End Property

' CtrlJobにリンクされたRPJob数を取得する
Public Property Get PRJobCount() As Integer

    PRJobCount = m_intPRJobCount%

End Property

' CtrlJobにリンクされたRPJob数を設定する
Public Property Let PRJobCount(ByVal intValue As Integer)

    m_intPRJobCount% = intValue%

End Property

' PRJobIDを取得する
Public Property Get PRJobID(ByVal intIndex As Integer) As String

    PRJobID = m_strPRJobID(intIndex%)

End Property

' PRJobIDを設定する
Public Property Let PRJobID(ByVal intIndex As Integer, ByVal strValue As String)

    m_strPRJobID(intIndex%) = strValue

End Property

' CJCmpStateを取得する
Public Property Get CJCmpState() As E_CJCompleteState

    CJCmpState = m_eCJCmpState

End Property

' CJCmpStateを設定する
Public Property Let CJCmpState(ByVal eState As E_CJCompleteState)

    m_eCJCmpState = eState

End Property

' CtrlJobの生成時刻を取得する
Public Property Get CreateTime() As Variant

    CreateTime = m_varCreateTime

End Property

' CtrlJobの生成時刻を設定する
Public Property Let CreateTime(ByVal varValue As Variant)

    m_varCreateTime = varValue

End Property

' バッチ番号を取得する
Public Property Get BatchNumber() As Integer

    BatchNumber = m_intBatchNumber

End Property

' バッチを設定する
Public Property Let BatchNumber(ByVal intValue As Integer)

    m_intBatchNumber = intValue

End Property

' Ins. 2015/11/05 by Y.Tanabe ***>
' 検査スロットを指定する
Public Property Let Inspect1SlotNo(ByVal intSlot As Integer)

    m_intInspectSlotNo(1) = intSlot%

End Property

Public Property Let Inspect2SlotNo(ByVal intSlot As Integer)

    m_intInspectSlotNo(2) = intSlot%

End Property


Public Property Get Inspect1SlotNo() As Integer

    Inspect1SlotNo = m_intInspectSlotNo(1)
    
End Property

Public Property Get Inspect2SlotNo() As Integer

    Inspect2SlotNo = m_intInspectSlotNo(2)
    
End Property
' <***

' コントロールジョブ状態変化を監視する
Public Function Check_CtrlJobState() As Boolean
    
    Dim intCJSM         As Integer      ' コントロールジョブ状態遷移番号
        
    Select Case m_eCJState(eOld)
    ' CJ Selected
    Case E_CJ_State.Selected
        ' Auto Start
        If m_blnStartMethod Then
            ' CJ Executingへ移行する
            m_eCJState(eNew) = E_CJ_State.Executing
'                ContinueRun() = False ' 20210325 allen
        ' User Start
        Else
            ' CJ WaitingForStartへ移行する
            m_eCJState(eNew) = E_CJ_State.WaitingForStart
        End If
    
    ' CJ Complete
    Case E_CJ_State.Complete
        ' CJ NoStateへ移行する
        ' Rep. 2015/11/05 by Y.Tanabe ***> LPｷｬﾘｱが取り除かれたらNoStateへ移行する
        'm_eCJState(eNew) = E_CJ_State.NoState
        If IsExists_PortNum(m_intPortNumber) Then
            If Get_PortCarrierID(m_intPortNumber) = "" Or Get_PortCarrierID(m_intPortNumber) <> m_strLPCarrierID$ Then
                m_eCJState(eNew) = E_CJ_State.NoState
            End If
        End If
        ' <***
        
    End Select
        
    If m_eCJState(eNew) = m_eCJState(eOld) Then
        ' 状態変化なし
        Check_CtrlJobState = False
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
        Call g_clsEventCtrl.HostEvent_CJSM(intCJSM%, m_strCtrlJobID$, m_eCJState(eNew))
    End If

    m_eCJState(eOld) = m_eCJState(eNew)

    ' 状態変化あり
    Check_CtrlJobState = True

End Function

' コントロールジョブ完了時の状態を設定する
Public Property Let SetCJCmpState(ByVal eValue As E_CJCompleteState)

    m_eCJCmpState = eValue

End Property

