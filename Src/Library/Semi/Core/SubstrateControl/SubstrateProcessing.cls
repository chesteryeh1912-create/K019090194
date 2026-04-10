VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "SubstrateProcessing"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：基板状態制御ﾓｼﾞｭｰﾙ
' ﾌｧｲﾙ正式名：SubstrateProcessing.cls
' ﾌｧｲﾙの説明：基板処理状態を管理するﾓｼﾞｭｰﾙ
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
Private m_eSubstProcState(0 To 1)   As E_SubstProcState

Private Sub Class_Initialize()

    m_eSubstProcState(eOld) = E_SubstProcState.NoState
    m_eSubstProcState(eNew) = E_SubstProcState.NoState

End Sub

' ステータスを設定する
Public Sub SetState(ByVal eState As E_SubstProcState, _
                    ByVal intBatchNum As Integer, _
                    ByVal intSlotNum As Integer, _
                    ByVal eSubstType As E_SubstType)
                                
    Dim intSOSM     As Integer
    
    ' 最終状態に移行できるかどうか判定する
    Select Case m_eSubstProcState(eNew)
    Case E_SubstProcState.NoState, _
         E_SubstProcState.InProcess, _
         E_SubstProcState.NeedsProcessing
    
    Case Else
        ' 既に最終状態のため、他の最終状態への変更は禁止
        Select Case eState
        Case E_SubstProcState.Processed, _
             E_SubstProcState.Aborted, _
             E_SubstProcState.Stopped, _
             E_SubstProcState.Rejected, _
             E_SubstProcState.Lost, _
             E_SubstProcState.Skipped
            Exit Sub
        End Select
    End Select
    
    m_eSubstProcState(eOld) = m_eSubstProcState(eNew)
    m_eSubstProcState(eNew) = eState
                                
    ' バッチデータにセットする
    Select Case eSubstType
    Case E_SubstType.WaferGlass, E_SubstType.Wafer
        g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstWafer.lngSubstProcState = eState
    Case E_SubstType.Glass
        g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstGlass.lngSubstProcState = eState
    End Select
    
    If m_eSubstProcState(eOld) = m_eSubstProcState(eNew) Then
        Exit Sub
    End If

    ' イベント判定
    Select Case m_eSubstProcState(eOld)
    ' 状態なし
    Case E_SubstProcState.NoState
        Select Case m_eSubstProcState(eNew)
        Case E_SubstProcState.NeedsProcessing
            intSOSM% = 10                   ' SOSM#10:NoState⇒NeedsProcessing
        End Select
        
    ' マッピング後、基板を認識した
    Case E_SubstProcState.NeedsProcessing
        Select Case m_eSubstProcState(eNew)
        ' 基板プロセス処理中
        Case E_SubstProcState.InProcess
            intSOSM% = 11                   ' SOSM#11:NeedsProcessing⇒InProcess
        Case E_SubstProcState.Lost
            intSOSM% = 14                   ' SOSM#14:NeedsProcessing⇒ProcessingComplete
        Case E_SubstProcState.Skipped
            intSOSM% = 14                   ' SOSM#14:NeedsProcessing⇒ProcessingComplete
        End Select
        
    ' 基板プロセス処理中
    Case E_SubstProcState.InProcess
        Select Case m_eSubstProcState(eNew)
        Case E_SubstProcState.NeedsProcessing
            intSOSM% = 13                   ' SOSM#13:InProcess⇒NeedsProcessing
        Case E_SubstProcState.Processed
            intSOSM% = 12                   ' SOSM#12:InProcess⇒ProcessingComplete
        Case E_SubstProcState.Aborted
            intSOSM% = 12                   ' SOSM#12:InProcess⇒ProcessingComplete
        Case E_SubstProcState.Stopped
            intSOSM% = 12                   ' SOSM#12:InProcess⇒ProcessingComplete
        Case E_SubstProcState.Rejected
            intSOSM% = 12                   ' SOSM#12:InProcess⇒ProcessingComplete
        Case E_SubstProcState.Lost
            intSOSM% = 12                   ' SOSM#12:InProcess⇒ProcessingComplete
        Case E_SubstProcState.Skipped
            intSOSM% = 12                   ' SOSM#12:InProcess⇒ProcessingComplete
        End Select
        
    End Select

    ' イベント報告
    Call g_clsEventCtrl.HostEvent_SOSM(intSOSM%, intBatchNum%, intSlotNum%, CInt(eSubstType))
    
End Sub
