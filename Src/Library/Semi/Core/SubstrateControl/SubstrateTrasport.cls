VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "SubstrateTrasport"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：基板状態制御ﾓｼﾞｭｰﾙ
' ﾌｧｲﾙ正式名：SubstrateTrasport.cls
' ﾌｧｲﾙの説明：基板搬送状態を管理するﾓｼﾞｭｰﾙ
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
Private m_eSubstState(0 To 1)       As E_SubstState
Private m_eSubstType                As E_SubstType
Private m_strSubstLoc(0 To 1)       As String
Private m_intLocCount               As Integer
Private m_intBatchNumber            As Integer
Private m_intSlotNumber             As Integer
Private m_strLocation()             As String
Private m_strTimeIn()               As String
Private m_strTimeOut()              As String


Private Sub Class_Initialize()

    Dim Lp1     As Integer
        
    For Lp1% = 0 To 1
        m_eSubstState(Lp1%) = E_SubstState.NoState
        m_strSubstLoc(Lp1%) = ""
    Next Lp1%
    
    m_intLocCount% = 0

End Sub

Private Sub Class_Terminate()

    ' Del. 2016/01/06 by Y.Tanabe ***>
    '' イベント報告
    'If m_eSubstState(eNew) <> E_SubstState.AtDestination Then
    '    Select Case m_eSubstType
    '    Case E_SubstType.WaferGlass, E_SubstType.Wafer
    '        g_typBatData(m_intBatchNumber%).typWafer(m_intSlotNumber%).typSubstWafer.strSubstLocSubstID$ = ""
    '    Case E_SubstType.Wafer
    '        g_typBatData(m_intBatchNumber%).typWafer(m_intSlotNumber%).typSubstGlass.strSubstLocSubstID$ = ""
    '    End Select
    '    Call g_clsEventCtrl.HostEvent_SLSM(2, m_intBatchNumber%, m_intSlotNumber%, CInt(m_eSubstType))
    '    Call g_clsEventCtrl.HostEvent_SOSM(9, m_intBatchNumber%, m_intSlotNumber%, CInt(m_eSubstType))
    'Else
    '    Call g_clsEventCtrl.HostEvent_SOSM(7, m_intBatchNumber%, m_intSlotNumber%, CInt(m_eSubstType))
    'End If
    ' <***
    
    Erase m_strLocation
    Erase m_strTimeIn
    Erase m_strTimeOut

End Sub

' Ins. 2016/01/06 by Y.Tanabe ***>
Public Sub SetDisposeEvent()

    ' イベント報告
    If m_eSubstState(eNew) <> E_SubstState.AtDestination Then
        Select Case m_eSubstType
        Case E_SubstType.WaferGlass, E_SubstType.Wafer
            g_typBatData(m_intBatchNumber%).typWafer(m_intSlotNumber%).typSubstWafer.strSubstLocSubstID$ = ""
        Case E_SubstType.Wafer
            g_typBatData(m_intBatchNumber%).typWafer(m_intSlotNumber%).typSubstGlass.strSubstLocSubstID$ = ""
        End Select
        Call g_clsEventCtrl.HostEvent_SLSM(2, m_intBatchNumber%, m_intSlotNumber%, CInt(m_eSubstType))
        Call g_clsEventCtrl.HostEvent_SOSM(9, m_intBatchNumber%, m_intSlotNumber%, CInt(m_eSubstType))
    Else
        Call g_clsEventCtrl.HostEvent_SOSM(7, m_intBatchNumber%, m_intSlotNumber%, CInt(m_eSubstType))
    End If

End Sub
' <***

' ロケーション履歴を追加する
Private Sub SetSubstHistory(ByVal strLocation As String)

    ' 現在の場所に移動した
    If strLocation$ <> "" Then
        m_intLocCount% = m_intLocCount + 1
        ReDim Preserve m_strLocation(1 To m_intLocCount%) As String
        ReDim Preserve m_strTimeIn(1 To m_intLocCount%) As String
        ReDim Preserve m_strTimeOut(1 To m_intLocCount%) As String
        m_strLocation(m_intLocCount%) = strLocation$
        m_strTimeIn(m_intLocCount%) = GetNowTime_TimeFormat()
    
    ' 現在の場所から離れた
    Else
        m_strTimeOut(m_intLocCount%) = GetNowTime_TimeFormat()
    End If

End Sub

' ロケーション履歴を取得する
Public Function GetSubstHistory(ByRef strLocation() As String, _
                                ByRef strTimeIn() As String, _
                                ByRef strTimeOut() As String) As Integer
                           
    Dim Lp1         As Integer
    Dim strRet      As String
    
    If m_intLocCount > 0 Then
    
        ReDim strLocation(1 To m_intLocCount%) As String
        ReDim strTimeIn(1 To m_intLocCount%) As String
        ReDim strTimeOut(1 To m_intLocCount%) As String
        
        For Lp1% = 1 To m_intLocCount
            strLocation(Lp1%) = m_strLocation(Lp1%)
            strTimeIn(Lp1%) = m_strTimeIn(Lp1%)
            strTimeOut(Lp1%) = m_strTimeOut(Lp1%)
        Next Lp1%
    End If
    
    GetSubstHistory = m_intLocCount%

End Function

Public Function GetSubstHistoryString() As String
                           
    Dim Lp1         As Integer
    Dim strRet      As String
    Dim strData     As String
    Dim pList       As StringListClass
    
    strRet$ = ""
    If m_intLocCount > 0 Then
    
        Set pList = New StringListClass
        For Lp1% = 1 To m_intLocCount
            strData$ = m_strLocation(Lp1%) & "|" & m_strTimeIn(Lp1%) & "|" & m_strTimeOut(Lp1%)
            Call pList.Add(strData$)
        Next Lp1%
        
        strRet$ = pList.CommaText
        Set pList = Nothing
    End If
    
    GetSubstHistoryString = strRet$

End Function

' ステータスを設定する
Public Sub SetState(ByVal eState As E_SubstState, _
                    ByVal strLocation As String, _
                    ByVal intBatchNum As Integer, _
                    ByVal intSlotNum As Integer, _
                    ByVal eSubstType As E_SubstType)
                                
    Dim intSOSM     As Integer
    Dim intSLSM     As Integer
                                
    m_intBatchNumber% = intBatchNum%
    m_intSlotNumber% = intSlotNum%
                                
    intSOSM% = 0
    m_eSubstType = eSubstType
    m_eSubstState(eOld) = m_eSubstState(eNew)
    m_eSubstState(eNew) = eState
    m_strSubstLoc(eOld) = m_strSubstLoc(eNew)
    m_strSubstLoc(eNew) = strLocation$
    
    ' バッチデータにセットする
    Select Case eSubstType
    Case E_SubstType.WaferGlass, E_SubstType.Wafer
        ' ｷｬﾘｱから取り出し
        If eState = E_SubstState.AtSource Then
            g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstWafer.strSubstSource = strLocation$
        ' ｷｬﾘｱへ収納
        ElseIf eState = E_SubstState.AtDestination Then
            g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstWafer.strSubstDestination = strLocation$
        End If
        g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstWafer.lngSubstState = eState
        g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstWafer.strSubstSubstLocID$ = strLocation$
        g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstWafer.strSubstHistory$ = GetSubstHistoryString$

    Case E_SubstType.Glass
        ' QRｺｰﾄﾞ読取完了
        If eState = E_SubstState.AtSource Then
            g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstGlass.strSubstSource = strLocation$
        ' ｷｬﾘｱへ収納
        ElseIf eState = E_SubstState.AtDestination Then
            g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstGlass.strSubstDestination = strLocation$
        End If
        g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstGlass.lngSubstState = eState
        g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstGlass.strSubstSubstLocID$ = strLocation$
        g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstGlass.strSubstHistory$ = GetSubstHistoryString$
    End Select
                                
    If m_eSubstState(eOld) = m_eSubstState(eNew) And m_strSubstLoc(eOld) = m_strSubstLoc(eNew) Then
        Exit Sub
    End If

    Select Case m_eSubstState(eOld)
    ' 状態なし
    Case E_SubstState.NoState
        Select Case m_eSubstState(eNew)
        Case E_SubstState.AtSource
            intSOSM% = 1            ' SOSM#01:NoState⇒AtSource
        End Select
    
    ' マッピング後、基板を認識した
    Case E_SubstState.AtSource
        Select Case m_eSubstState(eNew)
        Case E_SubstState.AtWork
            intSOSM% = 2            ' SOSM#02:AtSource⇒AtWork
        Case E_SubstState.NoState
            intSOSM% = 9            ' SOSM#09:AnySubstrate-Extinction
        End Select
    
    ' キャリアから取り出された
    Case E_SubstState.AtWork
        Select Case m_eSubstState(eNew)
        Case E_SubstState.AtSource
            intSOSM% = 3            ' SOSM#03:AtWork⇒AtSource
        Case E_SubstState.AtWork:
            ' 位置を移動した
            If m_strSubstLoc(eOld) <> m_strSubstLoc(eNew) Then
                intSOSM% = 4        ' SOSM#04:AtWork⇒AtWork
            End If
        Case E_SubstState.AtDestination
            intSOSM% = 5            ' SOSM#05:AtWork⇒AtDestination
        Case E_SubstState.NoState:
            intSOSM% = 9            ' SOSM#09:AnySubstrate-Extinction
        End Select
    
    ' 搬出キャリアに収納された
    Case E_SubstState.AtDestination
        Select Case m_eSubstState(eNew)
        Case E_SubstState.AtWork
            intSOSM% = 6            ' SOSM#06:AtDestination⇒AtWork
        Case E_SubstState.NoState:
            intSOSM% = 7            ' SOSM#07:AtDestination⇒Extinction
        Case E_SubstState.AtSource
            intSOSM% = 8            ' SOSM#08:AtDestination⇒AtSource
        End Select
    
    End Select

    ' 基板ロケーション変更イベント
    If m_strSubstLoc(eOld) = "" And m_strSubstLoc(eNew) <> "" Then
        ' ロケーションを移動履歴に追加する
        Call SetSubstHistory(m_strSubstLoc(eNew))
        
        Select Case eSubstType
        Case E_SubstType.Wafer
            g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstWafer.strSubstLocID$ = m_strSubstLoc(eNew)
            g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstWafer.strSubstHistory$ = GetSubstHistoryString$
            ' 基板ロケーション変更イベント報告(Occupied)
            Call g_clsEventCtrl.HostEvent_SLSM(1, intBatchNum%, intSlotNum%, CInt(E_SubstType.Wafer))
            
        Case E_SubstType.Glass
            g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstGlass.strSubstLocID$ = m_strSubstLoc(eNew)
            g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstGlass.strSubstHistory$ = GetSubstHistoryString$
            ' 基板ロケーション変更イベント報告(Occupied)
            Call g_clsEventCtrl.HostEvent_SLSM(1, intBatchNum%, intSlotNum%, CInt(E_SubstType.Glass))
        End Select
            
    ElseIf m_strSubstLoc(eOld) <> "" And m_strSubstLoc(eNew) = "" Then
        ' ロケーションを移動履歴に追加する
        Call SetSubstHistory("")
        
        Select Case eSubstType
        Case E_SubstType.Wafer
            g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstWafer.strSubstLocID$ = m_strSubstLoc(eOld)
            g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstWafer.strSubstHistory$ = GetSubstHistoryString$
            ' 基板ロケーション変更イベント報告(Unoccupied)
            Call g_clsEventCtrl.HostEvent_SLSM(2, intBatchNum%, intSlotNum%, CInt(E_SubstType.Wafer))
            
        Case E_SubstType.Glass
            g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstGlass.strSubstLocID$ = m_strSubstLoc(eOld)
            g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstGlass.strSubstHistory$ = GetSubstHistoryString$
            ' 基板ロケーション変更イベント報告(Unoccupied)
            Call g_clsEventCtrl.HostEvent_SLSM(2, intBatchNum%, intSlotNum%, CInt(E_SubstType.Glass))
        End Select

        
    Else
        ' ロケーションを移動履歴に追加する
        Call SetSubstHistory("")
        
        Select Case eSubstType
        Case E_SubstType.Wafer
            g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstWafer.strSubstLocID$ = m_strSubstLoc(eOld)
            g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstWafer.strSubstHistory$ = GetSubstHistoryString$
            ' 基板ロケーション変更イベント報告(Unoccupied)
            Call g_clsEventCtrl.HostEvent_SLSM(2, intBatchNum%, intSlotNum%, CInt(E_SubstType.Wafer))
        
        Case E_SubstType.Glass
            g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstGlass.strSubstLocID$ = m_strSubstLoc(eOld)
            g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstGlass.strSubstHistory$ = GetSubstHistoryString$
            ' 基板ロケーション変更イベント報告(Unoccupied)
            Call g_clsEventCtrl.HostEvent_SLSM(2, intBatchNum%, intSlotNum%, CInt(E_SubstType.Glass))
        End Select
        
        ' ロケーションを移動履歴に追加する
        Call SetSubstHistory(m_strSubstLoc(eNew))
        
        Select Case eSubstType
        Case E_SubstType.Wafer
            g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstWafer.strSubstLocID$ = m_strSubstLoc(eNew)
            g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstWafer.strSubstHistory$ = GetSubstHistoryString$
            ' 基板ロケーション変更イベント報告(Occupied)
            Call g_clsEventCtrl.HostEvent_SLSM(1, intBatchNum%, intSlotNum%, CInt(E_SubstType.Wafer))
            
        Case E_SubstType.Glass
            g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstGlass.strSubstLocID$ = m_strSubstLoc(eNew)
            g_typBatData(intBatchNum%).typWafer(intSlotNum%).typSubstGlass.strSubstHistory$ = GetSubstHistoryString$
            ' 基板ロケーション変更イベント報告(Occupied)
            Call g_clsEventCtrl.HostEvent_SLSM(1, intBatchNum%, intSlotNum%, CInt(E_SubstType.Glass))
        End Select
    End If

    ' 基板オブジェクト変更イベント報告
    Select Case eSubstType
    Case E_SubstType.Wafer
        Call g_clsEventCtrl.HostEvent_SOSM(intSOSM%, intBatchNum%, intSlotNum%, CInt(E_SubstType.Wafer))
    Case E_SubstType.Glass
        Call g_clsEventCtrl.HostEvent_SOSM(intSOSM%, intBatchNum%, intSlotNum%, CInt(E_SubstType.Glass))
    Case Else
        Debug.Print "Error"
    End Select
End Sub

