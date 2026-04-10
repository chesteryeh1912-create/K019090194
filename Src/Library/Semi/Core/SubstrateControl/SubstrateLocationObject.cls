VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "SubstrateLocationObject"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：基板ロケーション制御ﾓｼﾞｭｰﾙ
' ﾌｧｲﾙ正式名：SubstrateLocationObject.cls
' ﾌｧｲﾙの説明：基板ロケーションを管理するﾓｼﾞｭｰﾙ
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
Private m_strSubstID                As String
Private m_strLocation               As String
Private m_eSubstLocState            As E_SubstLocState
Private m_eSubstType                As E_SubstType
Private m_intBatchNumber            As Integer
Private m_intSlotNumber             As Integer

Public Sub SetState(ByVal eState As E_SubstLocState, _
                    ByVal strSubstID As String, _
                    ByVal strLocation As String, _
                    ByVal eSubstType As E_SubstType, _
                    ByVal intBatchNum As Integer, _
                    ByVal intSlotNum As Integer)

    
    m_eSubstLocState = eState
    m_strSubstID$ = strSubstID$
    m_strLocation = strLocation$
    m_intBatchNumber = intBatchNum%
    m_intSlotNumber = intSlotNum%
    
    ' バッチデータにセットする
    Select Case eSubstType
    Case E_SubstType.WaferGlass, E_SubstType.Wafer
        g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstWafer.lngSubstLocState = eState
        g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstWafer.strSubstLocID = strLocation$
        g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstWafer.strSubstLocSubstID$ = strSubstID$
    Case E_SubstType.Glass
        g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstGlass.lngSubstLocState = eState
        g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstGlass.strSubstLocID = strLocation$
        g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstGlass.strSubstLocSubstID$ = strSubstID$
    End Select
    
    ' 基板ロケーション状態遷移番号を生成する
    Select Case m_eSubstLocState
    Case E_SubstLocState.Occupied
        ' SLSM#01:Unoccupied⇒Occupied
        Call g_clsEventCtrl.HostEvent_SLSM(1, intBatchNum, intSlotNum, eSubstType)

    Case E_SubstLocState.Unoccupied
        ' SLSM#02:Occupied⇒Unoccupied
        Call g_clsEventCtrl.HostEvent_SLSM(2, intBatchNum, intSlotNum, eSubstType)
    End Select
    
End Sub

Private Sub Class_Terminate()

    m_strLocation$ = ""
    Call Me.SetState(E_SubstLocState.Unoccupied, m_strSubstID$, m_strLocation$, m_eSubstType, m_intBatchNumber%, m_intSlotNumber%)

End Sub
