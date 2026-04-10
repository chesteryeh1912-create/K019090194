VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "SubstrateObject"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：基板状態制御ﾓｼﾞｭｰﾙ
' ﾌｧｲﾙ正式名：SubstrateObject.cls
' ﾌｧｲﾙの説明：基板状態を管理するﾓｼﾞｭｰﾙ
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

Public Enum E_SubstType
    WaferGlass = 0          ' ガラスを剥離前の基板
    Wafer                   ' ウェハーのみ
    Glass                   ' ガラスのみ
End Enum
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 内部定数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 内部変数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private m_intBatchNumber            As Integer
Private m_intSlotNumber             As Integer
Private m_eSubstType                As E_SubstType
Private m_clsSubstTrasport          As SubstrateTrasport            ' 基板搬送
Private m_clsSubstProcess           As SubstrateProcessing          ' 基板処理状態
Private m_clsSubstReading           As SubstrateReadingStatus       ' 基板ID読取状態
Private m_substSource               As String                       ' 登録された基板ロケーション
Private m_substDestination          As String                       ' 回収された基板ロケーション
Private m_substLocation             As String                       ' 現在の基板ロケーション
Private m_strCarrierID              As String                       ' キャリアID
Private m_strSubstID                As String                       ' HOSTから受け取った基板ID  WaferID
Private m_strSubstID2               As String                       ' HOSTから受け取った基板ID2 FrameID
Private m_AcquiredID                As String                       ' IDリーダーで読み取った基板ID
Private m_AcquiredID2               As String                       ' IDリーダーで読み取った基板ID2

Private Sub Class_Terminate()

    ' Ins. 2016/01/06 by Y.Tanabe ***>
    If Not m_clsSubstTrasport Is Nothing Then
        Call m_clsSubstTrasport.SetDisposeEvent
    End If
    ' <***

    ' 基板オブジェクトを開放する
    Set m_clsSubstTrasport = Nothing
    Set m_clsSubstProcess = Nothing
    Set m_clsSubstReading = Nothing
    
End Sub

' 基板オブジェクトを初期化する
Public Sub InitSubstrateObject(ByVal strLocation As String, _
                               ByVal strSubstID As String, _
                               ByVal intBatchNum As Integer, _
                               ByVal intSlotNum As Integer, _
                               ByVal eSubstType As E_SubstType)

    Dim Lp1         As Integer
    Dim lngValue    As Long
    
    m_intBatchNumber% = intBatchNum%
    m_intSlotNumber% = intSlotNum%
    m_eSubstType = eSubstType
    m_substSource$ = strLocation$
    m_substLocation$ = strLocation$
    m_strSubstID$ = strSubstID$
    
    Set m_clsSubstTrasport = New SubstrateTrasport
    Set m_clsSubstProcess = New SubstrateProcessing
    
    ' At Sourceに設定
    Call SetSubstTrasportState(E_SubstState.AtSource, strLocation$, intBatchNum%, intSlotNum%, eSubstType)
    ' Needs Processingに設定
    Call SetSubstProcState(E_SubstProcState.NeedsProcessing, intBatchNum%, intSlotNum%, eSubstType)
    
    ' Frame用のみ「ReadingStatus」を生成する
    If eSubstType = E_SubstType.Wafer Then
        ' ECIDでSubstrateReadingStateModelが有効になっている場合のみ生成する
        lngValue = g_clsEcidFolder.UnitByName(CStr(E_EcidList.EnableSubstReadingSM)).lngValue
        If lngValue = 1 Then
            Set m_clsSubstReading = New SubstrateReadingStatus
            
            ' Not Confirmedに設定
            Call SetSubstReadingStatus(E_SubstIDStatus.NotConfirmed, intBatchNum%, intSlotNum%, eSubstType)
        End If
    End If
     
End Sub

' 基板搬送状態を設定する
Public Sub SetSubstTrasportState(ByVal eState As E_SubstState, _
                                 ByVal strLocation As String, _
                                 ByVal intBatchNum As Integer, _
                                 ByVal intSlotNum As Integer, _
                                 ByVal eSubstType As E_SubstType)

    m_substLocation$ = strLocation$
    m_eSubstType = eSubstType
    If intBatchNum% <> m_intBatchNumber% Or intSlotNum% <> m_intSlotNumber% Then
        Exit Sub
    End If
    
    Call m_clsSubstTrasport.SetState(eState, strLocation$, intBatchNum%, intSlotNum%, eSubstType)

End Sub

' 基板処理状態を設定する
Public Sub SetSubstProcState(ByVal eState As E_SubstProcState, _
                             ByVal intBatchNum As Integer, _
                             ByVal intSlotNum As Integer, _
                             ByVal eSubstType As E_SubstType)
    
    If intBatchNum% <> m_intBatchNumber% Or intSlotNum% <> m_intSlotNumber% Then
        Exit Sub
    End If
    
    Call m_clsSubstProcess.SetState(eState, intBatchNum%, intSlotNum%, eSubstType)

End Sub

' 基板処理状態を設定する
Public Sub SetSubstReadingStatus(ByVal eState As E_SubstIDStatus, _
                                 ByVal intBatchNum As Integer, _
                                 ByVal intSlotNum As Integer, _
                                 ByVal eSubstType As E_SubstType)

    If intBatchNum% <> m_intBatchNumber% Or intSlotNum% <> m_intSlotNumber% Then
        Exit Sub
    End If

    Call m_clsSubstReading.SetState(eState, intBatchNum%, intSlotNum%, eSubstType)

End Sub

Public Sub SetReadingID(ByVal strSubstID As String, _
                        ByVal strReadID As String, _
                        ByVal intBatchNum As Integer, _
                        ByVal intSlotNum As Integer, _
                        ByVal eSubstType As E_SubstType)

    Dim eState      As E_SubstIDStatus
    Dim lngValue    As Long

    If intBatchNum% <> m_intBatchNumber% Or intSlotNum% <> m_intSlotNumber% Then
        Exit Sub
    End If
    
    If eSubstType <> E_SubstType.Wafer Then
        Exit Sub
    End If

    lngValue = g_clsEcidFolder.UnitByName(CStr(E_EcidList.EnableSubstReadingSM)).lngValue
    ' HOST照合あり
    If lngValue = 1 Then
        eState = E_SubstIDStatus.WaitingForHost
    
    ' HOST照合なし
    Else
        eState = E_SubstIDStatus.Confirmed
    End If
    
    Call m_clsSubstReading.SetState(eState, intBatchNum%, intSlotNum%, eSubstType)

End Sub

' HOSTから基板指示が可能かどうか判定する
Public Function IsReadingWaitingForHost(ByVal strLocation As String, ByVal eSubstType As E_SubstType) As Boolean

    If eSubstType <> m_eSubstType Then
        IsReadingWaitingForHost = False
        Exit Function
    End If

    If strLocation$ <> m_substLocation$ Then
        IsReadingWaitingForHost = False
        Exit Function
    End If

    IsReadingWaitingForHost = m_clsSubstReading.IsWaitingForHost

End Function
