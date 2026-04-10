VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "SubstrateReadingStatus"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：基板状態制御ﾓｼﾞｭｰﾙ
' ﾌｧｲﾙ正式名：SubstrateProcessing.cls
' ﾌｧｲﾙの説明：基板ID読取状態を管理するﾓｼﾞｭｰﾙ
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
' 内部定数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 内部変数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private m_eSubstIDStatus(0 To 1)    As E_SubstIDStatus
Private m_strSubstID                As String           ' HOSTから受け取った基板ID
Private m_AcquiredID                As String           ' IDリーダーで読み取った基板ID

Private Sub Class_Initialize()

    m_strSubstID$ = ""
    m_AcquiredID$ = ""
    m_eSubstIDStatus(eOld) = E_SubstIDStatus.NoState
    m_eSubstIDStatus(eNew) = E_SubstIDStatus.NoState
    
End Sub

' ステータスを設定する
Public Sub SetState(ByVal eState As E_SubstIDStatus, _
                    ByVal intBatchNum As Integer, _
                    ByVal intSlotNum As Integer, _
                    ByVal eSubstType As E_SubstType)
                                
    Dim intSOSM         As Integer
    Dim strSubstID      As String
    Dim strAcquiredID   As String
    
    m_eSubstIDStatus(eOld) = m_eSubstIDStatus(eNew)
    m_eSubstIDStatus(eNew) = eState
    
    ' バッチデータにセットする
    Select Case eSubstType
    Case E_SubstType.Wafer
        g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstWafer.lngSubstReadingState = eState
    End Select
                                
    If m_eSubstIDStatus(eOld) = m_eSubstIDStatus(eNew) Then
        Exit Sub
    End If

    Select Case m_eSubstIDStatus(eOld)
    ' 状態なし
    Case E_SubstIDStatus.NoState
        Select Case m_eSubstIDStatus(eNew)
        Case E_SubstIDStatus.NotConfirmed
            intSOSM% = 16                   ' SOSM#16:NoState⇒NotConfirmed
        End Select
    
    ' 基板ｵﾌﾞｼﾞｪｸﾄ生成時
    Case E_SubstIDStatus.NotConfirmed
        Select Case m_eSubstIDStatus(eNew)
        Case E_SubstIDStatus.Confirmed
            intSOSM% = 17                   ' SOSM#17:NotConfirmed⇒Confirmed
        Case E_SubstIDStatus.WaitingForHost
            strSubstID$ = g_typBatData(intBatchNum%).typWafer(intSlotNum%).strFrameID$
            strAcquiredID$ = g_typBatData(intBatchNum%).typWafer(intSlotNum%).strFrameID_OCR$
            If strAcquiredID$ = "" Then
                intSOSM% = 18               ' SOSM#18:NotConfirmed⇒WaitingForHost
            Else
                intSOSM% = 19               ' SOSM#19:NotConfirmed⇒WaitingForHost
            End If
        End Select
        
    ' ID未確認
    Case E_SubstIDStatus.WaitingForHost
        Select Case m_eSubstIDStatus(eNew)
        ' HOST ID確認済み
        Case E_SubstIDStatus.Confirmed
            intSOSM% = 20                   ' SOSM#20:WaitingForHost⇒Confirmed
        ' HOST 基板ｷｬﾝｾﾙ
        Case E_SubstIDStatus.ConfirmationFailed
            intSOSM% = 21                   ' SOSM#21:WaitingForHost⇒ConfirmationFailed
        End Select
    
    End Select

    ' イベント報告
    Call g_clsEventCtrl.HostEvent_SOSM(intSOSM%, intBatchNum%, intSlotNum%, CInt(eSubstType))

End Sub

' Waiting For Host状態かどうか判定する
Public Function IsWaitingForHost() As Boolean

    IsWaitingForHost = (m_eSubstIDStatus(eNew) = E_SubstIDStatus.WaitingForHost)

End Function
