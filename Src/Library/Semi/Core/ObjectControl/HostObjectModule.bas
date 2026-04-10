Attribute VB_Name = "HostObjectModule"
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：Object制御ﾓｼﾞｭｰﾙ
' ﾌｧｲﾙ正式名：HostObjectModule.bas
' ﾌｧｲﾙの説明：ｲﾍﾞﾝﾄ内容を管理するﾓｼﾞｭｰﾙ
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
Public Const DEF_HOST_WORK_MAX     As Integer = 25     ' ワーク最大枚数

Private Const DEF_OBJEXT_FILE_LEN   As Integer = 8000

Private Const DEF_OBJECT_FILE       As String = "ControlObject.DAT"     ' Host Object Dataを保存
Private Const DEF_PROCJOB_FILE      As String = "ProcessJob.DAT"        ' Host process Job Dataを保存

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 構造体定義
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' Rep. 2014/10/07 by Y.Tanabe ***>
'' Process Job ID Type
'Private Type HostProcJobDataType
'    strProcJobID                            As String * 16
'    strWaferInCarrierID                     As String * 16
'    strWaferID(1 To DEF_HOST_WORK_MAX%)     As String * 18
'    strGlassID(1 To DEF_HOST_WORK_MAX%)     As String * 18
'    strPPID(1 To DEF_HOST_WORK_MAX%)        As String * 20
'    eState                                  As Long
'    intLDNum                                As Integer
'End Type
'
'' Object ID Type
'Private Type HostObjectDataType
'    strCtrlJobID                            As String * 16
'    strProcJobID                            As String * 16
'    strWaferInCarrierID                     As String * 16
'    strUPCarrierID                          As String * 16
'    strGUPCarrierID                         As String * 16
'    eState                                  As Long
'    intLDNum                                As Integer
'    ' Ins. 2014/03/24 by Y.Tanabe ***>
'    blnStartMethod                          As Boolean
'    ' <***
'End Type

' Process Job ID Type
Private Type HostProcJobDataType
    strPRJobID                              As String * 16          ' PRJobID
    strLPCarrierID                          As String * 16          ' LP CarrierID
    eState                                  As E_PJ_State           ' PJ State
    intLDNum                                As Integer              ' LP Port Number
    intSlotID(1 To DEF_HOST_WORK_MAX)       As Integer              ' SlotID
    strPPID                                 As String * 20          ' RecipeID
End Type

' Object ID Type
Private Type HostObjectDataType
    strCtrlJobID                            As String * 16          ' Control Job ID
    strLPCarrierID                          As String * 16          ' LP  CarrierID 実際に使用するのは8文字
    strUPCarrierID                          As String * 16          ' UP  CarrierID 実際に使用するのは8文字
    strGUPCarrierID                         As String * 16          ' GUP CarrierID 実際に使用するのは8文字
    eState                                  As E_CJ_State           ' CJ State
    blnStartMethod                          As Boolean              ' StartMethod
    intLDNum                                As Integer              ' LP Port Number
    intPRJobDataCount                       As Integer              ' CJにリンクしているPJの数
    typPRJobData(1 To DEF_HOST_WORK_MAX)    As HostProcJobDataType  ' キャリア内の基板するが25なので、最大25個
End Type
' <***

' Object Viewer Item Type
Public Type HostObjectViewItemType
    strProcJobID                            As String
    strCtrlJobID                            As String
    strLPCarrierID                          As String
    strPJState                              As String
    strCJState                              As String
    intBatchNo                              As Integer
End Type

' Object Viewer Type
Public Type HostObjectViewType
    intCount                                As Integer
    typObJView()                            As HostObjectViewItemType
End Type

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 内部変数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private m_typProcessJobData()       As HostProcJobDataType
Private m_typProcessJobClear        As HostProcJobDataType
Private m_typObjectData()           As HostObjectDataType
Private m_typObjectClear            As HostObjectDataType
Private m_typObjectViewData         As HostObjectViewType
Private m_clsHostObjectState()      As ObjectState
Private m_strOBJFileFullPath        As String
Private m_strPCJFileFullPath        As String
Private m_intLotMax                 As Integer
Private m_intPortMax                As Integer
' Ins. 2014/03/17 by Y.Tanabe ***>
Private m_intQueueAvailableSpace    As Integer
' <***
' Ins. 2014/04/22 by Y.Tanabe ***>
Private m_intControlJobs            As Integer
' <***
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

' Rep. 2014/10/07 by Y.Tanabe ***>
'' Object Data を初期化する
'Public Function InitHostObjectData() As Long
'    Dim Lp1             As Integer
'    Dim lngRet          As Long
'
'    Err.Clear
'    On Error GoTo LErr
'
'    ' ポート数
'    m_intPortMax% = g_typSystemParam.typWaferMax.intPortCount%
'
'    ' ロット搬入最大
'    m_intLotMax% = g_typSystemParam.typWaferMax.intLotMax%
'
'    ' オブジェクト状態クラスを初期化する
'    ReDim m_clsHostObjectState(1 To MDEF_BAT_MAX%) As ObjectState
'    For Lp1% = 1 To MDEF_BAT_MAX%
'        Set m_clsHostObjectState(Lp1%) = New ObjectState
'        Call m_clsHostObjectState(Lp1%).Init_ObjectState
'    Next Lp1%
'
'    ' コントロールジョブデータを初期化する
'    ReDim m_typObjectData(1 To MDEF_BAT_MAX%) As HostObjectDataType
'
'    With m_typObjectClear
'        .strCtrlJobID$ = ""
'        .strProcJobID$ = ""
'        .strWaferInCarrierID$ = ""
'        .strUPCarrierID$ = ""
'        .strGUPCarrierID$ = ""
'        .eState = E_CJ_State.NoState
'        ' Ins. 2014/03/26 by Y.Tanabe ***>
'        .blnStartMethod = True  ' Auto Start
'        ' <***
'    End With
'
'    m_strOBJFileFullPath$ = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_LIST2_DIR$ & DEF_OBJECT_FILE$
'
'    If Dir$(m_strOBJFileFullPath$, vbNormal&) = DEF_OBJECT_FILE$ Then
'        ' ファイルが存在する
'        For Lp1% = 1 To MDEF_BAT_MAX%
'            Call m_clsHostObjectState(Lp1%).Set_BatchNum(Lp1%)
'            lngRet& = m_ReadObjectData&(Lp1%, m_typObjectData(Lp1%))
'            If lngRet& = 0& Then
'                m_clsHostObjectState(Lp1%).Set_ControlJobState = m_typObjectData(Lp1%).eState
'                ' Ins. 2014/03/28 by Y.Tanabe ***>
'                m_clsHostObjectState(Lp1%).Set_ControlJobState(False) = m_typObjectData(Lp1%).eState
'                ' <***
'            End If
'        Next Lp1%
'    Else
'        ' ファイル新規作成
'        For Lp1% = 1 To MDEF_BAT_MAX%
'            Call m_clsHostObjectState(Lp1%).Set_BatchNum(Lp1%)
'            m_typObjectData(Lp1%) = m_typObjectClear
'            lngRet& = m_SaveObjectData&(Lp1%, m_typObjectData(Lp1%))
'        Next Lp1%
'    End If
'
'    ' Ins. 2014/03/28 by Y.Tanabe ***>
'    m_intQueueAvailableSpace = 1
'    ' <***
'
'LErr:
'    If Err.Number& <> 0& Then
'        lngRet& = Err.Number&
'    End If
'
'    InitHostObjectData = lngRet&
'
'End Function

' Object Data を初期化する
Public Function InitHostObjectData() As Long
    Dim Lp1             As Integer
    Dim lngRet          As Long
        
    Err.Clear
    On Error GoTo LErr
     
    m_intPortMax% = g_typSystemParam.typWaferMax.intPortCount%
    m_intLotMax% = g_typSystemParam.typWaferMax.intLotMax%
        
    ' オブジェクト状態クラスを初期化する
    ReDim m_clsHostObjectState(1 To MDEF_BAT_MAX%) As ObjectState
    For Lp1% = 1 To MDEF_BAT_MAX%
        Set m_clsHostObjectState(Lp1%) = New ObjectState
        Call m_clsHostObjectState(Lp1%).Init_ObjectState
    Next Lp1%
    
    ' コントロールジョブデータを初期化する
    ReDim m_typObjectData(1 To MDEF_BAT_MAX%) As HostObjectDataType
    
    With m_typObjectClear
        .strCtrlJobID$ = ""
        .strLPCarrierID$ = ""
        .strUPCarrierID$ = ""
        .strGUPCarrierID$ = ""
        .eState = E_CJ_State.NoState
        .blnStartMethod = True          ' Auto Start
        .intLDNum% = 0
        .intPRJobDataCount = 0
        
        For Lp1% = 1 To DEF_HOST_WORK_MAX%
            .typPRJobData(Lp1%).strPRJobID$ = ""
            .typPRJobData(Lp1%).strLPCarrierID$ = ""
            .typPRJobData(Lp1%).intLDNum% = 0
            .typPRJobData(Lp1%).eState = E_PJ_State.NoState
        Next Lp1%
        
    End With
    
    m_strOBJFileFullPath$ = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_LIST2_DIR$ & DEF_OBJECT_FILE$

    If Dir$(m_strOBJFileFullPath$, vbNormal&) = DEF_OBJECT_FILE$ Then
        ' ファイルが存在する
        For Lp1% = 1 To MDEF_BAT_MAX%
            Call m_clsHostObjectState(Lp1%).Set_BatchNum(Lp1%)
            lngRet& = m_ReadObjectData&(Lp1%, m_typObjectData(Lp1%))
            If lngRet& = 0& Then
                m_clsHostObjectState(Lp1%).Set_ControlJobState = m_typObjectData(Lp1%).eState
                m_clsHostObjectState(Lp1%).Set_ControlJobState(False) = m_typObjectData(Lp1%).eState
            End If
        Next Lp1%
    Else
        ' ファイル新規作成
        For Lp1% = 1 To MDEF_BAT_MAX%
            Call m_clsHostObjectState(Lp1%).Set_BatchNum(Lp1%)
            m_typObjectData(Lp1%) = m_typObjectClear
            lngRet& = m_SaveObjectData&(Lp1%, m_typObjectData(Lp1%))
        Next Lp1%
    End If
    
    m_intQueueAvailableSpace = 0
            
LErr:
    If Err.Number& <> 0& Then
        lngRet& = Err.Number&
    End If

    InitHostObjectData = lngRet&
    
End Function
' <***

' Rep. 2014/10/07 by Y.Tanabe ***>
'' Host Process Job Data 初期化
'Public Function InitHostProcJobData() As Long
'
'    Dim Lp1         As Integer
'    Dim lngRet      As Long
'
'    Err.Clear: On Error GoTo LErr
'
'    ReDim m_typProcessJobData(1& To MDEF_BAT_MAX%) As HostProcJobDataType
'    ReDim m_lngPRJobStatus(1& To MDEF_BAT_MAX%) As Long
'
'    ' エリアの初期化
'    With m_typProcessJobClear
'        .strProcJobID$ = ""
'        .strWaferInCarrierID$ = ""
'        For Lp1% = 1 To DEF_HOST_WORK_MAX%
'            .strWaferID(Lp1%) = ""
'            .strGlassID(Lp1%) = ""
'            .strPPID(Lp1%) = ""
'        Next Lp1%
'        .eState = E_PJ_State.NoState
'    End With
'
'    m_strPCJFileFullPath$ = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_LIST2_DIR$ & DEF_PROCJOB_FILE$
'
'    If (Dir$(m_strPCJFileFullPath$, vbNormal&) = DEF_PROCJOB_FILE$) Then
'        ' ファイルが存在する
'        For Lp1% = 1 To MDEF_BAT_MAX%
'            lngRet& = m_ReadProcJobData&(Lp1%, m_typProcessJobData(Lp1%))
'            If lngRet& = 0& Then
'                m_clsHostObjectState(Lp1%).Set_ProcessJobState = m_typProcessJobData(Lp1%).eState
'                ' Ins. 2014/03/28 by Y.Tanabe ***>
'                m_clsHostObjectState(Lp1%).Set_ProcessJobState(False) = m_typProcessJobData(Lp1%).eState
'                ' <***
'            End If
'        Next Lp1%
'
'    Else
'        ' ファイル新規作成
'        For Lp1% = 1 To MDEF_BAT_MAX%
'            m_typProcessJobData(Lp1%) = m_typProcessJobClear
'            m_lngPRJobStatus&(Lp1%) = 0&
'            lngRet& = m_SaveProcJobData&(Lp1%, m_typProcessJobData(Lp1%))
'        Next Lp1%
'
'    End If
'
'LErr:
'
'    If (Err.Number& <> 0&) Then
'        lngRet& = Err.Number&
'    End If
'
'    InitHostProcJobData& = lngRet&
'
'End Function
'----------------------------------------------------------------------------

' Host Process Job Data 初期化
Public Function InitHostProcJobData() As Long

    Dim Lp1         As Integer
    Dim lngRet      As Long

    Err.Clear: On Error GoTo LErr

    ReDim m_typProcessJobData(1& To MDEF_BAT_MAX%) As HostProcJobDataType
    ReDim m_lngPRJobStatus(1& To MDEF_BAT_MAX%) As Long

    ' エリアの初期化
    With m_typProcessJobClear
        .strPRJobID$ = ""
        .strLPCarrierID$ = ""
        .intLDNum% = 0
        .eState = E_PJ_State.NoState
        .strPPID$ = ""
        For Lp1% = 1 To DEF_HOST_WORK_MAX%
            .intSlotID(Lp1) = 0
        Next Lp1%
    End With

    m_strPCJFileFullPath$ = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_LIST2_DIR$ & DEF_PROCJOB_FILE$

    If (Dir$(m_strPCJFileFullPath$, vbNormal&) = DEF_PROCJOB_FILE$) Then
        ' ファイルが存在する
        For Lp1% = 1 To MDEF_BAT_MAX%
            lngRet& = m_ReadProcJobData&(Lp1%, m_typProcessJobData(Lp1%))
            If lngRet& = 0& Then
                m_clsHostObjectState(Lp1%).Set_ProcessJobState = m_typProcessJobData(Lp1%).eState
                m_clsHostObjectState(Lp1%).Set_ProcessJobState(False) = m_typProcessJobData(Lp1%).eState
            End If
        Next Lp1%

    Else
        ' ファイル新規作成
        For Lp1% = 1 To MDEF_BAT_MAX%
            m_typProcessJobData(Lp1%) = m_typProcessJobClear
            m_lngPRJobStatus&(Lp1%) = 0&
            lngRet& = m_SaveProcJobData&(Lp1%, m_typProcessJobData(Lp1%))
        Next Lp1%

    End If

LErr:

    If (Err.Number& <> 0&) Then
        lngRet& = Err.Number&
    End If

    InitHostProcJobData& = lngRet&

End Function
' <***

' Host Object Dataの更新
Public Sub PutHostObject(ByVal lngNo As Long, ByRef typObject As HostObjectDataType)

    Dim lngResult   As Long

    If (lngNo& > 0&) And (lngNo& <= UBound(m_typObjectData())) Then

        lngResult& = m_SaveObjectData&(lngNo&, typObject)

    End If

End Sub
'----------------------------------------------------------------------------

' Host Process Job Dataの更新
Public Sub PutHostProcJob(ByVal lngNo As Long, ByRef typObject As HostProcJobDataType)

    Dim lngResult   As Long

    If (lngNo& > 0&) And (lngNo& <= UBound(m_typProcessJobData())) Then

        lngResult& = m_SaveProcJobData&(lngNo&, typObject)
    
    End If

End Sub
'----------------------------------------------------------------------------

' オブジェクト状態クラスの開放を行う
Public Sub Terminate_HostObjectData()
    Dim Lp1             As Integer
    
    For Lp1% = 1 To MDEF_BAT_MAX%
        Set m_clsHostObjectState(Lp1%) = Nothing
        Call PutHostProcJob(Lp1%, m_typProcessJobData(Lp1%))
        Call PutHostObject(Lp1%, m_typObjectData(Lp1%))
    Next Lp1%
    
    Erase m_clsHostObjectState()
    Erase m_typObjectData()
    Erase m_typObjectViewData.typObJView()
    Erase m_typProcessJobData()
    
End Sub

' プロセスジョブデータを初期状態にする
Public Sub Clear_ProcessData(ByVal intBatchNum As Integer)
    Dim lngAns      As Long

    If 1 <= intBatchNum% And intBatchNum% <= MDEF_BAT_MAX% Then
        m_typProcessJobData(intBatchNum%) = m_typProcessJobClear
        m_clsHostObjectState(intBatchNum%).Set_ProcessJobState = E_PJ_State.NoState
    End If
    
End Sub

' コントロールジョブデータを初期状態にする
Public Sub Clear_ObjectData(ByVal intBatchNum As Integer)
    Dim lngAns      As Long

    If 1 <= intBatchNum% And intBatchNum% <= MDEF_BAT_MAX% Then
        m_typObjectData(intBatchNum%) = m_typObjectClear
        m_clsHostObjectState(intBatchNum%).Set_ControlJobState = E_CJ_State.NoState
    End If

End Sub

' オブジェクト状態の変化を監視する
Public Sub Check_JobStatus()
    Dim Lp1             As Integer
    Dim blnRet          As Boolean
    Dim lngRet          As Long
    
    For Lp1% = 1 To MDEF_BAT_MAX%
    
        ' プロセスジョブ変化状態を監視する
        blnRet = m_clsHostObjectState(Lp1%).Check_ProcessJobState()
        If blnRet Then
            lngRet& = m_SaveProcJobData(Lp1%, m_typProcessJobData(Lp1%))
        End If
        
        ' コントロールジョブ状態変化を監視する
        blnRet = m_clsHostObjectState(Lp1%).Check_ControlJobState()
        If blnRet Then
            lngRet& = m_SaveObjectData(Lp1%, m_typObjectData(Lp1%))
        End If
        
    Next Lp1%
    
    ' Ins. 2014/03/17 by Y.Tanabe ***>
    '  コントロールジョブ生成可能な数を取得する
    Call Check_QueueAvailableSpace
    ' <***

End Sub

' プロセスジョブを生成する(オンラインローカル時)
Public Sub Create_PJ_ProcessJob_ForLocal(ByVal intLDNum As Integer, _
                                         ByVal intBatchNum As Integer, _
                                         ByVal strWaferInCarrierID As String, _
                                         ByVal strPJID As String)
                                     
    Dim Lp1                 As Integer
    Dim strWaferID()        As String
    Dim strGlassID()        As String
    Dim strPPID()           As String
    
    ' プロセスジョブデータを初期化する
    Call Clear_ProcessData(intBatchNum%)
    
    ' WaferID, GlassID, レシピIDとを取得する
    Call GetInfoIDList(intLDNum%, intBatchNum%, strWaferID(), strGlassID(), strPPID())
    
    ' プロセスジョブデータをセットする
    With m_typProcessJobData(intBatchNum%)
        .intLDNum% = intLDNum%
        .strProcJobID$ = strPJID$
        .strWaferInCarrierID$ = strWaferInCarrierID$
        
        For Lp1% = 1 To DEF_HOST_WORK_MAX%
            .strWaferID(Lp1%) = strWaferID(Lp1%)
            .strGlassID(Lp1%) = strGlassID(Lp1%)
            .strPPID(Lp1%) = strPPID(Lp1%)
        Next Lp1%
        
        .eState = E_PJ_State.Queued
    End With
    
    m_clsHostObjectState(intBatchNum%).Set_ProcessJobState = E_PJ_State.Queued

End Sub

' プロセスジョブを生成する
Public Sub Create_PJ_ProcessJob(ByVal intLDNum As Integer, _
                                ByVal intBatchNum As Integer, _
                                ByVal strProcessJobID As String, _
                                ByVal strWaferInCarrierID As String, _
                                ByRef pWaferIDList As StringListClass, _
                                ByRef pGlassIDList As StringListClass, _
                                ByRef pPPIDList As StringListClass)
    Dim Lp1                 As Integer
        
    ' プロセスジョブデータを初期化する
    Call Clear_ProcessData(intBatchNum%)
    
    ' プロセスジョブデータをセットする
    With m_typProcessJobData(intBatchNum%)
        .intLDNum% = intLDNum%
        .strProcJobID$ = strProcessJobID$
        .strWaferInCarrierID$ = strWaferInCarrierID$
        For Lp1% = 1 To DEF_HOST_WORK_MAX%
            .strWaferID(Lp1%) = pWaferIDList.Strings(Lp1% - 1)
            .strGlassID(Lp1%) = pGlassIDList.Strings(Lp1% - 1)
            .strPPID(Lp1%) = pPPIDList.Strings(Lp1% - 1)
        Next Lp1%
        .eState = E_PJ_State.Queued
    End With
    
    m_clsHostObjectState(intBatchNum%).Set_ProcessJobState = E_PJ_State.Queued

End Sub

' Ins. 2014/03/17 by Y.Tanabe ***>
' コントロールジョブ生成可能な数を取得する
Public Sub Check_QueueAvailableSpace()

    Dim Lp1             As Integer
    Dim intCount        As Integer
    Dim intJobCount     As Integer
    Dim intPortMax      As Integer
    Dim intBatchNumber  As Integer
    Dim lngCount        As Long
    Dim Lp2             As Long
    Dim strCtrlJobs()   As String
    Dim pList           As StringListClass
    
    Set pList = New StringListClass
    intCount% = 0
    
    For Lp1% = 1 To MDEF_BAT_MAX%
        
        ' ジョブ生成可能状態かどうか判定する
        If m_clsHostObjectState(Lp1%).IsPossible_CreateNewObject Then
            intCount% = intCount + 1
            ' Del. 2014/04/22 by Y.Tanabe ***>
            'ReDim Preserve strCtrlJobs(1 To intCount) As String
            'strCtrlJobs(intCount%) = m_typObjectData(Lp1%).strCtrlJobID$
            ' <***
        End If
        
    Next Lp1%
    
    If intCount% <> m_intQueueAvailableSpace Then
        m_intQueueAvailableSpace = intCount%
        
        g_clsStatusCtrl.SetSVID_QueueAvailableSpace = intCount%
        ' Del. 2014/04/22 by Y.Tanabe ***>
        'Call g_clsStatusCtrl.SetSVID_QueuedCJobs(intCount%, strCtrlJobs())
        ' <***
        
    End If
    
    ' Ins. 2014/04/22 by Y.Tanabe ***>
    lngCount = GetUsedBatchNumber(pList)
    ' Ins. 2014/09/16 by Y.Tanabe ===>
    intJobCount% = 0
    ' <===
    If lngCount > 0 Then
        ' Del. 2014/09/16 by Y.Tanabe ===>
        'intCount = 0
        ' <===
        For Lp2& = 1 To lngCount&
            intBatchNumber = CInt(pList.Strings(Lp2& - 1))
            If m_typObjectData(intBatchNumber%).eState > E_CJ_State.NoState Then
                ' Rep. 2014/09/16 by Y.Tanabe ===>
                'intCount = intCount + 1
                'ReDim Preserve strCtrlJobs(1 To intCount%) As String
                'strCtrlJobs(intCount%) = m_typObjectData(intBatchNumber).strCtrlJobID$
                intJobCount% = intJobCount% + 1
                ReDim Preserve strCtrlJobs(1 To intJobCount%) As String
                strCtrlJobs(intJobCount%) = m_typObjectData(intBatchNumber).strCtrlJobID$
                ' <===
            End If
        Next Lp2&
    End If
        
    ' Rep. 2014/09/16 by Y.Tanabe ===>
    'If intCount% <> m_intControlJobs% Then
    '    m_intControlJobs% = intCount%
    '    Call g_clsStatusCtrl.SetSVID_QueuedCJobs(intCount%, strCtrlJobs())
    'End If
    If intJobCount% <> m_intControlJobs% Then
        m_intControlJobs% = intJobCount%
        Call g_clsStatusCtrl.SetSVID_QueuedCJobs(intJobCount%, strCtrlJobs())
    End If
    ' <===
    ' <***
    
    Set pList = Nothing

End Sub
' <***

' プロセスジョブ生成可能状態かどうか判定する
Public Function Check_CreateProcessJob(ByVal intLDPortNum As Integer, ByRef intBatchNum As Integer) As Boolean
    Dim blnRet      As Boolean
    
    blnRet = False
    
    If Not IsExists_PortNum(intLDPortNum%) Then
        Check_CreateProcessJob = False
        Exit Function
    End If
    
    If intBatchNum <= 0 Or MDEF_BAT_MAX% < intBatchNum% Then
        Check_CreateProcessJob = False
        Exit Function
    End If

    ' ID情報　Host確認済み
    If IsCarrierIDReadComp(intLDPortNum%) Then
    
        ' Slot Map 読取完了
        If IsSlotMapVerificationOK(intLDPortNum%) Then
                        
            ' プロセスジョブ生成可能状態かどうか判定する
            If m_clsHostObjectState(intBatchNum%).IsPossible_CreateProcessJob Then
                blnRet = True
            End If

        End If
    
    End If
    
    Check_CreateProcessJob = blnRet
        
End Function

' Ins. 2014/03/19 by Y.Tanabe ***>
' プロセスジョブが生成可能なスペースを取得する
Public Function GetProcessJobSpace() As Integer
    
    Dim Lp1             As Integer
    Dim intPortNum      As Integer
    Dim intBatchNum     As Integer
    Dim intJobSpace     As Integer
    Dim blnRet          As Boolean
    
    intJobSpace% = 0
    For Lp1% = 1 To m_intPortMax%
        If g_typSystemParam.typLoadPort(Lp1%).intPortKind% = CInt(E_PortKind.LoadPort) Then
            
            intPortNum% = g_typSystemParam.typLoadPort(Lp1%).intPortNum%
            intBatchNum% = GetCarrierBatchNumber(intPortNum%)
            If 0 < intBatchNum% And intBatchNum% <= MDEF_BAT_MAX% Then
                blnRet = Check_CreateProcessJob(intPortNum%, intBatchNum%)
                If blnRet Then
                    intJobSpace% = intJobSpace% + 1
                End If
            End If
        End If
    Next Lp1%
    
    GetProcessJobSpace = intJobSpace%

End Function
' <***

' プロセスジョブIDが使用可能かどうか判定する
' Rep. 2014/03/26 by Y.Tanabe ***>
'Public Function IsUsed_PJ_ProcJobID(ByVal strProcessJobID As String) As Boolean
'    Dim blnRet      As Boolean
'    Dim Lp1         As Integer
'
'    blnRet = False
'    For Lp1% = 1 To MDEF_BAT_MAX%
'        If strProcessJobID$ = m_typProcessJobData(Lp1%).strProcJobID$ Then
'            blnRet = True
'            Exit For
'        End If
'    Next Lp1%
'
'    IsUsed_PJ_ProcJobID = blnRet
'
'End Function

Public Function IsUsed_PJ_ProcJobID(ByVal strProcessJobID As String) As Boolean
    Dim blnRet              As Boolean
    Dim intBatchNum         As Integer
    Dim Lp1                 As Long
    Dim Lp2                 As Long
    Dim lngBatchCount       As Long
    Dim pList               As StringListClass
    
    blnRet = False
    
    Set pList = New StringListClass
    
    lngBatchCount& = GetUsedBatchNumber(pList)

    If lngBatchCount& > 0 Then
    
        For Lp1& = 0 To lngBatchCount& - 1
        
            intBatchNum% = CInt(pList.Strings(Lp1&))
            If Trim(strProcessJobID$) = Trim(m_typProcessJobData(intBatchNum%).strProcJobID$) Then
                blnRet = True
                Exit For
            End If
        Next Lp1&
    
    End If
    
    IsUsed_PJ_ProcJobID = blnRet

End Function
' <***

' 指定したWafer IDが使用中かどうか判定する
' Rep. 2014/03/26 by Y.Tanabe ***>
'Public Function IsUsed_PJ_WaferID(ByVal strWaferID As String) As Boolean
'    Dim blnRet              As Boolean
'    Dim Lp1                 As Integer
'    Dim Lp2                 As Integer
'
'    blnRet = False  ' Wafer ID未使用
'
'    For Lp1% = 1 To MDEF_BAT_MAX%
'
'        For Lp2% = 1 To DEF_HOST_WORK_MAX%
'            If Trim$(strWaferID$) = Trim$(m_typProcessJobData(Lp1%).strWaferID(Lp2%)) Then
'                ' Wafer ID使用中
'                blnRet = True
'                Exit For
'            End If
'
'        Next Lp2%
'
'        If blnRet Then
'            Exit For
'        End If
'
'    Next Lp1%
'
'    IsUsed_PJ_WaferID = blnRet
'
'End Function
Public Function IsUsed_PJ_WaferID(ByVal strWaferID As String) As Boolean
    
    Dim blnRet              As Boolean
    Dim Lp2                 As Integer
    Dim intBatchNum         As Integer
    Dim Lp1                 As Long
    Dim lngBatchCount       As Long
    Dim pList               As StringListClass

    blnRet = False  ' Wafer ID未使用
    
    Set pList = New StringListClass
    
    lngBatchCount& = GetUsedBatchNumber(pList)

    If lngBatchCount& > 0 Then
        For Lp1& = 0 To lngBatchCount& - 1
            intBatchNum% = CInt(pList.Strings(Lp1&))
            
            For Lp2% = 1 To DEF_HOST_WORK_MAX%
                If Trim$(strWaferID$) = Trim$(m_typProcessJobData(intBatchNum%).strWaferID(Lp2%)) Then
                    ' Wafer ID使用中
                    blnRet = True
                    Exit For
                End If
            
            Next Lp2%
            
            If blnRet Then
                Exit For
            End If
            
        Next Lp1&
    End If
    
    Set pList = Nothing
    
    IsUsed_PJ_WaferID = blnRet

End Function
' <***

' 指定したGlass IDが使用中かどうか判定する
' Rep. 2014/03/26 by Y.Tanabe ***>
'Public Function IsUsed_PJ_GlassID(ByVal strGlassID As String) As Boolean
'    Dim blnRet              As Boolean
'    Dim Lp1                 As Integer
'    Dim Lp2                 As Integer
'
'    blnRet = False  ' Glass ID未使用
'
'    For Lp1% = 1 To MDEF_BAT_MAX%
'
'        For Lp2% = 1 To DEF_HOST_WORK_MAX%
'            If Trim$(strGlassID$) = Trim$(m_typProcessJobData(Lp1%).strGlassID(Lp2%)) Then
'                ' Glass ID使用中
'                blnRet = True
'                Exit For
'            End If
'
'        Next Lp2%
'
'        If blnRet Then
'            Exit For
'        End If
'
'    Next Lp1%
'
'    IsUsed_PJ_GlassID = blnRet
'
'End Function
Public Function IsUsed_PJ_GlassID(ByVal strGlassID As String) As Boolean

    Dim blnRet              As Boolean
    Dim Lp2                 As Integer
    Dim intBatchNum         As Integer
    Dim Lp1                 As Long
    Dim lngBatchCount       As Long
    Dim pList               As StringListClass

    blnRet = False  ' Wafer ID未使用
    
    Set pList = New StringListClass
    
    lngBatchCount& = GetUsedBatchNumber(pList)

    If lngBatchCount& > 0 Then
        For Lp1& = 0 To lngBatchCount& - 1
            intBatchNum% = CInt(pList.Strings(Lp1&))
            
            For Lp2% = 1 To DEF_HOST_WORK_MAX%
                If Trim$(strGlassID$) = Trim$(m_typProcessJobData(intBatchNum%).strGlassID(Lp2%)) Then
                    ' Wafer ID使用中
                    blnRet = True
                    Exit For
                End If
            
            Next Lp2%
            
            If blnRet Then
                Exit For
            End If
            
        Next Lp1&
    End If
    
    Set pList = Nothing
    
    IsUsed_PJ_GlassID = blnRet

End Function
' <***

' Host Process Job Data を更新する
Public Sub GetHostProcessJob(ByVal intBatchNum As Integer, ByRef typObject As HostProcJobDataType)
    
    If 1 <= intBatchNum% And intBatchNum% <= MDEF_BAT_MAX% Then
        typObject = m_typProcessJobData(intBatchNum%)
    End If

End Sub

' プロセスジョブ状態を取得する
Public Function Get_ProcessJobStatus(ByVal intBatchNum As Integer) As E_PJ_State

    If 1 <= intBatchNum% And intBatchNum% <= MDEF_BAT_MAX% Then
        Get_ProcessJobStatus = m_clsHostObjectState(intBatchNum%).Get_ProcessJobState
    End If
    
End Function

' プロセスジョブ状態を設定する
Public Sub Set_ProcessJobStatus(ByVal intBatchNum As Integer, ByVal eState As E_PJ_State)
    Dim lngAns      As Long
    
    If 1 <= intBatchNum% And intBatchNum% <= MDEF_BAT_MAX% Then
        m_clsHostObjectState(intBatchNum%).Set_ProcessJobState = eState
        m_typProcessJobData(intBatchNum%).eState = eState
    End If
    
End Sub

' オブジェクトが生成可能かどうか判定する
Public Function Check_CreateNewObject(ByVal intLDNum As Integer, ByVal intBatchNum As Integer) As Integer
    Dim Lp1         As Integer
    Dim blnRet      As Boolean
    
    blnRet = False
    
    If 0 < intBatchNum% And intBatchNum% <= MDEF_BAT_MAX% Then
        ' Slot Map 照合OK
        If IsSlotMapVerificationOK(intLDNum%) Then
            ' オブジェクト生成可能状態
            If m_clsHostObjectState(intBatchNum%).IsPossible_CreateNewObject Then
                blnRet = True
            End If
        End If
    
    End If
    
    Check_CreateNewObject = blnRet

End Function

' Rep. 2014/03/26 by Y.Tanabe ***>
'' Control Job IDが使用可能かどうか判定する
'Public Function IsUsed_CtrlJobID(ByVal strCtrlJobID As String) As Boolean
'    Dim Lp1         As Integer
'    Dim blnRet      As Boolean
'
'    blnRet = False
'
'    For Lp1% = 1 To MDEF_BAT_MAX%
'        ' ロットIDが使用されていないか判定する
'        If Trim$(strCtrlJobID) = Trim$(m_typObjectData(Lp1%).strCtrlJobID$) Then
'            ' ロットID 使用中
'            blnRet = True
'            Exit For
'        End If
'    Next Lp1%
'
'    IsUsed_CtrlJobID = blnRet
'
'End Function
'
'' 指定したプロセスジョブIDがオブジェクト生成時に使用可能かどうか判定する
'Public Function IsUsed_CJ_ProcJobID(ByVal strProcJobID As String) As Boolean
'    Dim Lp1         As Integer
'    Dim blnRet      As Boolean
'
'    blnRet = False
'
'    For Lp1% = 1 To MDEF_BAT_MAX%
'
'        ' プロセスジョブIDが一致しているかどうか判定する
'        If Trim$(strProcJobID$) = Trim$(m_typProcessJobData(Lp1%).strProcJobID$) Then
'            blnRet = True
'            Exit For
'        End If
'
'    Next Lp1%
'
'    IsUsed_CJ_ProcJobID = blnRet
'
'End Function
'
'' キャリアID が使用可能かどうか判定する
'Public Function Check_CJ_CarrierID(ByVal strLDCarrierID As String, _
'                                   ByRef intLDNum As Integer) As Integer
'    Dim intBatchNum     As Integer
'    Dim Lp1             As Integer
'
'    intBatchNum% = 0
'
'    For Lp1% = 1 To MDEF_BAT_MAX%
'        If strLDCarrierID$ = Trim$(m_typProcessJobData(Lp1%).strWaferInCarrierID$) Then
'            intBatchNum% = Lp1%
'            intLDNum% = m_typProcessJobData(Lp1%).intLDNum%
'            Exit For
'        End If
'    Next Lp1%
'
'    Check_CJ_CarrierID = intBatchNum%
'
'End Function

' Control Job IDが使用可能かどうか判定する
Public Function IsUsed_CtrlJobID(ByVal strCtrlJobID As String) As Boolean
    Dim blnRet              As Boolean
    Dim intBatchNum         As Integer
    Dim Lp1                 As Long
    Dim lngBatchCount       As Long
    Dim pList               As StringListClass
    
    blnRet = False
    
    Set pList = New StringListClass
    
    lngBatchCount& = GetUsedBatchNumber(pList)

    If lngBatchCount& > 0 Then
    
        For Lp1& = 0 To lngBatchCount& - 1
        
            intBatchNum% = CInt(pList.Strings(Lp1&))
    
            ' ロットIDが使用されていないか判定する
            If Trim$(strCtrlJobID) = Trim$(m_typObjectData(intBatchNum%).strCtrlJobID$) Then
                ' ロットID 使用中
                blnRet = True
                Exit For
            End If
            
        Next Lp1&
    End If
    
    IsUsed_CtrlJobID = blnRet

End Function

' 指定したプロセスジョブIDがオブジェクト生成時に使用可能かどうか判定する
Public Function IsUsed_CJ_ProcJobID(ByVal strProcJobID As String) As Boolean

    Dim blnRet              As Boolean
    Dim intBatchNum         As Integer
    Dim Lp1                 As Long
    Dim lngBatchCount       As Long
    Dim pList               As StringListClass
    
    blnRet = False
    
    Set pList = New StringListClass
    
    lngBatchCount& = GetUsedBatchNumber(pList)

    If lngBatchCount& > 0 Then
    
        For Lp1& = 0 To lngBatchCount& - 1
        
            intBatchNum% = CInt(pList.Strings(Lp1&))
        
            ' プロセスジョブIDが一致しているかどうか判定する
            If Trim$(strProcJobID$) = Trim$(m_typProcessJobData(intBatchNum%).strProcJobID$) Then
                ' 一致
                blnRet = True
                Exit For
            End If
            
        Next Lp1&
    End If
    
    IsUsed_CJ_ProcJobID = blnRet
    
End Function

' キャリアID が使用可能かどうか判定する
Public Function Check_CJ_CarrierID(ByVal strLDCarrierID As String, ByRef intLDNum As Integer) As Integer
    Dim blnRet              As Boolean
    Dim intGetBatchNum      As Integer
    Dim intBatchNum         As Integer
    Dim Lp1                 As Long
    Dim lngBatchCount       As Long
    Dim pList               As StringListClass
    
    intGetBatchNum% = 0
    
    Set pList = New StringListClass
    
    lngBatchCount& = GetUsedLoaderBatchNumber(pList)

    If lngBatchCount& > 0 Then
    
        For Lp1& = 0 To lngBatchCount& - 1
        
            intBatchNum% = CInt(pList.Strings(Lp1&))
            
            If strLDCarrierID$ = Trim$(m_typProcessJobData(intBatchNum%).strWaferInCarrierID$) Then
                intGetBatchNum% = intBatchNum%
                intLDNum% = m_typProcessJobData(intBatchNum%).intLDNum%
                Exit For
            End If
            
        Next Lp1&
        
    End If
    
    Set pList = Nothing
    Check_CJ_CarrierID = intGetBatchNum%
    
End Function
' <***

' 新しいオブジェクトを生成する(オンラインローカル時)
Public Sub Create_CJ_NewObject_ForLocal(ByVal intLDNum As Integer, _
                                        ByVal intBatchNum As Integer, _
                                        ByVal strCtrlJobID As String)
    Dim Lp1     As Long
    ' オブジェクトデータを初期化する
    Call Clear_ObjectData(intBatchNum)
    
    ' オブジェクトデータをセットする
    With m_typObjectData(intBatchNum%)
        .intLDNum% = intLDNum%
        .strCtrlJobID$ = strCtrlJobID$
        .strProcJobID$ = m_typProcessJobData(intBatchNum%).strProcJobID$
        .strWaferInCarrierID$ = m_typProcessJobData(intBatchNum%).strWaferInCarrierID$
        .eState = E_CJ_State.Queued
        ' Ins. 2014/03/26 by Y.Tanabe ***>
        .blnStartMethod = True    ' ローカル時はTrue=AutoStart固定
        ' <***
    End With
    
    m_clsHostObjectState(intBatchNum%).Set_ControlJobState = E_CJ_State.Queued

End Sub

' 新しいオブジェクトを生成する
' Rep. 2014/03/26 by Y.Tanabe ***>
'Public Sub Create_CJ_NewObject(ByVal intLDNum As Integer, _
'                               ByVal intBatchNum As Integer, _
'                               ByVal strCJID As String, _
'                               ByVal strPJID As String, _
'                               ByVal strWaferInCarrierID As String)
Public Sub Create_CJ_NewObject(ByVal intLDNum As Integer, _
                               ByVal intBatchNum As Integer, _
                               ByVal strCJID As String, _
                               ByVal strPJID As String, _
                               ByVal strWaferInCarrierID As String, _
                               Optional ByVal blnStatMethod As Boolean = True)
' <***

    Dim Lp1         As Long
    
    ' オブジェクトデータを初期化する
    Call Clear_ObjectData(intBatchNum%)
    
    ' オブジェクトデータをセットする
    With m_typObjectData(intBatchNum%)
        .intLDNum% = intLDNum%
        .strCtrlJobID$ = strCJID$
        .strProcJobID$ = strPJID$
        .strWaferInCarrierID$ = strWaferInCarrierID$
        .eState = E_CJ_State.Queued
        ' Ins. 2014/03/26 by Y.Tanabe ***>
        .blnStartMethod = blnStatMethod    ' True=Auto Start, False=User Start
        ' <***
    End With
    
    m_clsHostObjectState(intBatchNum%).Set_ControlJobState = E_CJ_State.Queued

End Sub

' Ins. 2014/10/01 by Y.Tanabe ***>
Public Sub Create_CJ_NewObjectA(ByVal intLDNum As Integer, _
                               ByVal intBatchNum As Integer, _
                               ByVal strCJID As String, _
                               ByVal strPJID As String, _
                               ByVal strLPCarrierID As String, _
                               ByVal strUPCarrierID As String, _
                               ByVal strGUPCarrierID As String, _
                               Optional ByVal blnStatMethod As Boolean = True)

    Dim Lp1         As Long
    
    ' オブジェクトデータを初期化する
    Call Clear_ObjectData(intBatchNum%)
    
    ' オブジェクトデータをセットする
    With m_typObjectData(intBatchNum%)
        .intLDNum% = intLDNum%
        .strCtrlJobID$ = strCJID$
        .strProcJobID$ = strPJID$
        .strWaferInCarrierID$ = strLPCarrierID$
        .strUPCarrierID$ = strUPCarrierID$
        .strGUPCarrierID$ = strGUPCarrierID$
        .eState = E_CJ_State.Queued
        .blnStartMethod = blnStatMethod     ' True=Auto Start, False=User Start
    End With
    
    m_clsHostObjectState(intBatchNum%).Set_ControlJobState = E_CJ_State.Queued

End Sub
' <***

' Host Object Data を取得する
Public Sub GetHostObject(ByVal intBatchNum As Integer, _
                         ByRef typObject As HostObjectDataType)
    
    If 1 <= intBatchNum% And intBatchNum% <= MDEF_BAT_MAX% Then
        typObject = m_typObjectData(intBatchNum%)
    End If

End Sub

' コントロールジョブ状態を取得する
Public Function Get_ControlJobStatus(ByVal intBatchNum As Integer) As E_CJ_State

    If 1 <= intBatchNum% And intBatchNum% <= MDEF_BAT_MAX% Then
        Get_ControlJobStatus = m_clsHostObjectState(intBatchNum%).Get_ControlJobState
    End If
    
End Function

' コントロールジョブ状態を設定する
' Rep. 2014/03/28 by Y.Tanabe ***>
'Public Sub Set_ControlJobStatus(ByVal intBatchNum As Integer, _
'                                ByVal eState As E_CJ_State)
'    Dim lngAns      As Long
'
'    If 1 <= intBatchNum% And intBatchNum% <= MDEF_BAT_MAX% Then
'        m_clsHostObjectState(intBatchNum%).Set_ControlJobState = eState
'        m_typObjectData(intBatchNum%).eState = eState
'    End If
'
'End Sub
Public Sub Set_ControlJobStatus(ByVal intBatchNum As Integer, _
                                ByVal eState As E_CJ_State, _
                                Optional ByVal eCmpState As E_CJCompleteState = E_CJCompleteState.NoState)
    Dim lngAns      As Long
    
    If 1 <= intBatchNum% And intBatchNum% <= MDEF_BAT_MAX% Then
        m_clsHostObjectState(intBatchNum%).SetCJCmpState = eCmpState
        m_clsHostObjectState(intBatchNum%).Set_ControlJobState = eState
        m_typObjectData(intBatchNum%).eState = eState
    End If
    
End Sub
' <***

' PJ Setting Up状態かどうか判定する
Public Function IsPJ_SettingUpState() As Boolean
    Dim blnRet      As Boolean
    Dim Lp1         As Integer
    
    blnRet = False
    
    For Lp1% = 1 To MDEF_BAT_MAX%
        If m_typProcessJobData(Lp1%).eState = E_PJ_State.SettingUp Then
            blnRet = True
        End If
    Next Lp1%
    
    IsPJ_SettingUpState = blnRet
    
End Function

' Executing 状態かどうか判定する
Public Function IsExecutingState() As Boolean
    Dim blnRet      As Boolean
    Dim Lp1         As Integer
    
    blnRet = False
    
    For Lp1% = 1 To MDEF_BAT_MAX%
    
        Select Case m_typProcessJobData(Lp1%).eState
        Case E_PJ_State.SettingUp, E_PJ_State.Processing, E_PJ_State.ProcessComplete, E_PJ_State.Aborting, E_PJ_State.Pausing, E_PJ_State.Paused
            blnRet = True
        End Select
        
        Select Case m_typObjectData(Lp1%).eState
        Case E_CJ_State.Executing, E_CJ_State.Complete
            blnRet = True
        End Select
        
        If blnRet Then
            Exit For
        End If
        
    Next Lp1%
    
    IsExecutingState = blnRet
    
End Function

' キャリアがキャンセル可能かどうかを判定する
Public Function IsPossible_CancelCarrier(ByVal intPortNum As Integer) As Boolean
    Dim blnRet          As Boolean
    Dim intBatchNum     As Integer
    
    ' キャリアキャンセル可
    blnRet = True
      
    ' キャリアがあるかどうか判定する
    If Get_PortCarrierOff(intPortNum%) Then
        IsPossible_CancelCarrier = False
        Exit Function
    End If
 
    ' 着工中かどうか判定する
    If IsPortProcessStart(intPortNum%) Then
        IsPossible_CancelCarrier = False
        Exit Function
    End If
    
    ' キャンセル処理かどうか判定する
    If Get_CarrierCancel(intPortNum%) Then
        IsPossible_CancelCarrier = False
        Exit Function
    End If
    
    ' Rep. 2014/09/16 by Y.Tanabe ***>
    ' CJ Create 受信前かどうか判定する
    'intBatchNum% = GetCarrierBatchNumber(intPortNum%)
    'If 0 < intBatchNum% And intBatchNum% <= MDEF_BAT_MAX% Then
    '    If m_typObjectData(intBatchNum%).eState >= E_CJ_State.Queued Then
    '        blnRet = False
    '    End If
    
    '  PJ Create 受信前かどうか判定する
    intBatchNum% = GetCarrierBatchNumber(intPortNum%)
    If 0 < intBatchNum% And intBatchNum% <= MDEF_BAT_MAX% Then
        If m_typProcessJobData(intBatchNum%).eState >= E_PJ_State.Queued Then
            blnRet = False
        End If
    ' <***
    
    Else
        ' Rep. 2014/03/11 by Y.Tanabe ***>
        'If Get_RFIDModeState(intPortNum%) = E_RFIDModeState.WaitingForHost Then
        If Get_CarrierIDStatus(intPortNum%) = E_CarrierIDStatus.WaitingForHost Then
        ' <***
            '
        ElseIf Get_SlotMapState(intPortNum%) = E_SlotMapState.WaitingForHost Then
            '
        Else
            blnRet = False
        End If
    End If
    
    IsPossible_CancelCarrier = blnRet
    
End Function

' プロセスジョブIDを取得する
Public Function Get_ProcessJobID(ByVal intBatchNum As Integer) As String
    
    Get_ProcessJobID = m_typProcessJobData(intBatchNum%).strProcJobID$

End Function

' コントロールジョブIDを取得する
Public Function Get_ControlJobID(ByVal intBatchNum As Integer) As String
    
    Get_ControlJobID = m_typObjectData(intBatchNum%).strCtrlJobID$

End Function

' ｺﾝﾄﾛｰﾙｼﾞｮﾌﾞIDに対応するバッチ番号を取得する
Public Function Search_ControlJobIndex(ByVal strCJID As String) As Integer
    Dim Lp1             As Integer
    Dim intBatchNum     As Integer
    
    intBatchNum% = 0
    
    For Lp1% = 1 To MDEF_BAT_MAX%
        If strCJID$ = Trim$(m_typObjectData(Lp1%).strCtrlJobID$) Then
            intBatchNum% = Lp1%
        End If
    Next Lp1%
    
    Search_ControlJobIndex = intBatchNum%

End Function

' ---------------------------------------------------------------------------
' 関数名：zsubLog
' 機  能：ﾓｼﾞｭｰﾙ専用ﾛｸﾞﾗｯﾊﾟｰ関数
' 引  数：String  : ﾛｸﾞ文字列(ﾓｼﾞｭｰﾙ名)
' 　  　：String  : ﾛｸﾞ文字列(詳細)
' 　  　：Boolean : ｴﾗｰ用ﾌﾗｸﾞ
' status：新規作成
' ---------------------------------------------------------------------------
Private Sub zsubLog(ByVal strModName As String, _
           Optional ByVal strDesc As String = "", _
           Optional ByVal blnErr As Boolean = False)
    
    Dim strLog  As String
    Dim strFail As String
    
    If strModName$ = "" Then Exit Sub         ' 対象ﾃﾞｰﾀ無し
    
    If blnErr Then
        If intNowBilingalFlag% = 0 Then
            strFail$ = ": ProcessFail "
        Else
            strFail$ = ": 処理失敗 "
        End If
    Else
        strFail$ = ""
    End If
    
    strLog$ = strModName$ & strFail$ & strDesc$
    
    Call GS_LogEvt("HostObjectModule." & strLog$, blnErr)
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：RecvHostCmd_ExecData
' 機  能：ﾊﾞｯﾁ番号を更新する
' 引  数：Integer : バッチ番号
' 引  数：string  : CJID
' 　　　：string  : PJID
' 戻り値：Long : 結果 : 正常時:0, 失敗時:n
' ---------------------------------------------------------------------------
Public Function RecvHostCmd_ExecData(ByVal intLDNum As Integer, _
                                     ByVal intBatchNum As Integer, _
                                     ByVal strCJID As String, _
                                     ByVal strPJID As String) As Long
                                     
    Dim Lp1                     As Integer
    Dim intRcpNo()              As Integer
    Dim intGropuNum             As Integer
    Dim lngRet                  As Long
    Dim lngAns                  As Long
    Dim strLog                  As String
    Dim strRecipeID             As String
    Dim strWork                 As String
    Dim pWaferID                As StringListClass
    Dim pGlassID                As StringListClass

    strLog$ = "RecvHostCmd_ExecData"
    lngRet& = -1
    
    ReDim intRcpNo(1 To DEF_HOST_WORK_MAX%) As Integer
    Set pWaferID = New StringListClass
    Set pGlassID = New StringListClass
        
    If intBatchNum% < 1 Or MDEF_BAT_MAX% < intBatchNum% Then
        ' バッチ番号異常
        lngRet& = -2
        GoTo ExitFunc
    End If
    
    With m_typProcessJobData(intBatchNum%)
    
        For Lp1% = 1 To DEF_HOST_WORK_MAX%
            strRecipeID$ = Trim$(.strPPID(Lp1%))
            intRcpNo(Lp1%) = zfunCheckPPID%(strRecipeID$)
            
            Call pWaferID.Add(.strWaferID(Lp1%))
            Call pGlassID.Add(.strGlassID(Lp1%))
        Next Lp1%

        intGropuNum% = g_typSystemParam.typLoadPort(intLDNum%).intPortGroup%
        lngAns& = SetCasData(intGropuNum%, strPJID, strCJID$, 1, intRcpNo(), intBatchNum%, pWaferID, pGlassID)
        If lngAns& <> 0 Then
            ' Error Log
            Call zsubLog(strLog$, "SetCasData - Ans:[" & lngAns& & "], CasNo:[" & intLDNum% & _
                                          "], CJID:[" & strCJID & "]", True)
            lngRet& = -2
            GoTo ExitFunc
        End If
        
    End With
    
    lngRet& = 0

ExitFunc:
    On Error GoTo 0
    RecvHostCmd_ExecData& = lngRet&
    Set pWaferID = Nothing
    Set pGlassID = Nothing
    
End Function

' Ins. 2014/10/01 by Y.Tanabe ***>
' ---------------------------------------------------------------------------
' 関数名：RecvHostCmd_ExecDataA
' 機  能：ﾊﾞｯﾁ番号を更新する
' 引  数：Integer : バッチ番号
' 引  数：string  : CJID
' 　　　：string  : PJID
' 戻り値：Long : 結果 : 正常時:0, 失敗時:n
' ---------------------------------------------------------------------------
Public Function RecvHostCmd_ExecDataA(ByVal intLDNum As Integer, _
                                     ByVal intBatchNum As Integer, _
                                     ByVal strCJID As String, _
                                     ByVal strPJID As String) As Long
                                     
    Dim Lp1                     As Integer
    Dim intRcpNo()              As Integer
    Dim intGropuNum             As Integer
    Dim lngRet                  As Long
    Dim lngAns                  As Long
    Dim strLog                  As String
    Dim strRecipeID             As String
    Dim strWork                 As String
    Dim pWaferID                As StringListClass
    Dim pGlassID                As StringListClass

    strLog$ = "RecvHostCmd_ExecDataA"
    lngRet& = -1
    
    ReDim intRcpNo(1 To DEF_HOST_WORK_MAX%) As Integer
    Set pWaferID = New StringListClass
    Set pGlassID = New StringListClass
        
    If intBatchNum% < 1 Or MDEF_BAT_MAX% < intBatchNum% Then
        ' バッチ番号異常
        lngRet& = -2
        GoTo ExitFunc
    End If
    
    With m_typProcessJobData(intBatchNum%)
    
        For Lp1% = 1 To DEF_HOST_WORK_MAX%
            strRecipeID$ = Trim$(.strPPID(Lp1%))
            intRcpNo(Lp1%) = zfunCheckPPID%(strRecipeID$)
            
            Call pWaferID.Add(.strWaferID(Lp1%))
            Call pGlassID.Add(.strGlassID(Lp1%))
        Next Lp1%

        intGropuNum% = g_typSystemParam.typLoadPort(intLDNum%).intPortGroup%
        lngAns& = SetCasData(intGropuNum%, strPJID, strCJID$, 1, intRcpNo(), intBatchNum%, pWaferID, pGlassID)
        If lngAns& <> 0 Then
            ' Error Log
            Call zsubLog(strLog$, "SetCasData - Ans:[" & lngAns& & "], CasNo:[" & intLDNum% & _
                                          "], CJID:[" & strCJID & "]", True)
            lngRet& = -2
            GoTo ExitFunc
        End If
        
    End With
    
    lngRet& = 0

ExitFunc:
    On Error GoTo 0
    RecvHostCmd_ExecDataA& = lngRet&
    Set pWaferID = Nothing
    Set pGlassID = Nothing
    
End Function
' <***

Public Sub GetObjectViewData(typObjectViewData As HostObjectViewType)

    typObjectViewData = m_typObjectViewData

End Sub

' 現在実行中のプロセスデータを取得する
Public Sub GetAllProcJobData()
    
    Dim Lp1             As Integer
    Dim intStageMax     As Integer
    Dim intPortNum      As Integer
    Dim intBatchNum     As Integer
    Dim intCount        As Integer
    Dim lngState        As Long
    Dim strState        As String
    Dim strCarrierID    As String
    Dim pList           As StringListClass
    
    Set pList = New StringListClass
    
    ' Rep. 2014/09/16 by Y.Tanabe ===>
    '' ロードポートのキャリアのバッチ番号を取得する
    'For Lp1% = 1 To m_intPortMax%
    '
    '    If Get_PortCarrierOn(Lp1%) Then
    '        intBatchNum% = GetCarrierBatchNumber(Lp1%)
    '        If 0 < intBatchNum% And intBatchNum% <= MDEF_BAT_MAX% Then
    '            If pList.SearchStrings(CStr(intBatchNum%)) < 0 Then
    '                Call pList.Add(CStr(intBatchNum%))
    '            End If
    '        End If
    '    End If
    '
    'Next Lp1%
    '
    '' ステージで処理中のバッチ番号を取得する
    'intStageMax% = g_typSystemParam.typWaferMax.intStageMax%
    'For Lp1% = 0 To intStageMax% - 1
    '
    '    If GetStageProcStatus(Lp1%) > 0 Then
    '        intBatchNum% = GetStageBatchNumber(Lp1%)
    '        If 0 < intBatchNum% And intBatchNum% <= MDEF_BAT_MAX% Then
    '            If pList.SearchStrings(CStr(intBatchNum%)) < 0 Then
    '                Call pList.Add(CStr(intBatchNum%))
    '            End If
    '        End If
    '    End If
    '
    'Next Lp1%
    
    For Lp1% = 1 To MDEF_BAT_MAX%
        If m_clsHostObjectState(Lp1%).Get_ProcessJobState > E_PJ_State.NoState Then
             Call pList.Add(CStr(Lp1%))
        
        ElseIf m_clsHostObjectState(Lp1%).Get_ControlJobState > E_CJ_State.NoState Then
             Call pList.Add(CStr(Lp1%))
        End If
    Next Lp1%
    ' <===
    
    intCount% = pList.Count
    If intCount% > 0 Then
        m_typObjectViewData.intCount = intCount%
        ReDim m_typObjectViewData.typObJView(1 To intCount%) As HostObjectViewItemType
    
        For Lp1% = 1 To intCount%
            intBatchNum% = pList.Strings(CLng(Lp1% - 1))
            With m_typObjectData(intBatchNum%)
                m_typObjectViewData.typObJView(Lp1%).intBatchNo% = intBatchNum%
                ' Rep. 2014/04/23 by Y.Tanabe ***>
                'm_typObjectViewData.typObJView(Lp1%).strProcJobID$ = .strProcJobID$
                m_typObjectViewData.typObJView(Lp1%).strProcJobID$ = Trim$(m_typProcessJobData(intBatchNum%).strProcJobID$)
                ' <***
                m_typObjectViewData.typObJView(Lp1%).strCtrlJobID$ = .strCtrlJobID$
                ' Rep. 2014/04/23 by Y.Tanabe ***>
                'm_typObjectViewData.typObJView(Lp1%).strLPCarrierID$ = .strWaferInCarrierID$
                m_typObjectViewData.typObJView(Lp1%).strLPCarrierID$ = Trim$(m_typProcessJobData(intBatchNum%).strWaferInCarrierID$)
                ' <***
                lngState& = m_clsHostObjectState(intBatchNum%).Get_ProcessJobState
                If Not (g_clsStatusCtrl Is Nothing) Then
                    strState$ = g_clsStatusCtrl.GetPJStateName(lngState)
                    m_typObjectViewData.typObJView(Lp1%).strPJState = strState$
                    lngState& = m_clsHostObjectState(intBatchNum%).Get_ControlJobState
                    strState$ = g_clsStatusCtrl.GetCJStateName(lngState)
                    m_typObjectViewData.typObJView(Lp1%).strCJState = strState$
                End If
            End With
        Next Lp1%
    Else
        If m_typObjectViewData.intCount > 0 Then
            m_typObjectViewData.intCount = 0
        End If
    End If
    
    Set pList = Nothing
    
End Sub

' 指定したPJIDに対応するバッチ番号を取得する
Public Function Get_PJStatus(ByVal strPJID As String, ByRef ePJState As E_PJ_State) As Integer
    
    Dim intRet  As Integer
    Dim Lp1     As Integer
    
    intRet = 0
    ePJState = E_PJ_State.NoState
    
    For Lp1% = 1 To MDEF_BAT_MAX%
    
        If Trim$(m_typProcessJobData(Lp1%).strProcJobID$) = strPJID$ Then
            ePJState = m_typProcessJobData(Lp1%).eState
            intRet = Lp1%
            Exit For
        End If
    
    Next Lp1%
    
    Get_PJStatus = intRet%
    
End Function

' 指定したPJIDのローダー番号を取得する
Public Function Get_PJStatusGroupNumber(ByVal strPJID As String) As Integer
    
    Dim intLDNum        As Integer
    Dim intGroupnNum    As Integer
    Dim Lp1             As Integer
    Dim Lp2             As Integer
    
    intGroupnNum% = 0
    
    For Lp1% = 1 To MDEF_BAT_MAX%
    
        If Trim$(m_typProcessJobData(Lp1%).strProcJobID$) = Trim$(strPJID$) Then
            intLDNum% = m_typProcessJobData(Lp1%).intLDNum%
            
            For Lp2% = 1 To m_intPortMax%
                If intLDNum% = Lp2% Then
                    intGroupnNum% = g_typSystemParam.typLoadPort(Lp2%).intPortGroup%
                    Exit For
                End If
            Next Lp2%
            
            Exit For
        End If
    
    Next Lp1%
    
    Get_PJStatusGroupNumber = intGroupnNum%
    
End Function

' 指定したCJIDのローダー番号を取得する
Public Function Get_CJStatusGroupNumber(ByVal strCJID As String) As Integer
    
    Dim intLDNum        As Integer
    Dim intGroupnNum    As Integer
    Dim Lp1             As Integer
    Dim Lp2             As Integer
    
    intGroupnNum% = 0
    
    For Lp1% = 1 To MDEF_BAT_MAX%
    
        If Trim$(m_typObjectData(Lp1%).strCtrlJobID$) = Trim$(strCJID$) Then
            intLDNum% = m_typObjectData(Lp1%).intLDNum%
            
            For Lp2% = 1 To m_intPortMax%
                If intLDNum% = Lp2% Then
                    intGroupnNum% = g_typSystemParam.typLoadPort(Lp2%).intPortGroup%
                    Exit For
                End If
            Next Lp2%
            
            Exit For
        End If
    
    Next Lp1%
    
    Get_CJStatusGroupNumber = intGroupnNum%
    
End Function

' Object Data の読み込み
Private Function m_ReadObjectData(ByVal lngNo As Long, _
                                  ByRef typObject As HostObjectDataType) As Long

    Dim intNum      As Integer

    Err.Clear: On Error GoTo LErr

    intNum% = 0
    intNum% = FreeFile
    Open m_strOBJFileFullPath$ For Random As #intNum% Len = DEF_OBJEXT_FILE_LEN%
    Get #intNum%, lngNo&, typObject

LErr:
    If intNum% <> 0 Then Close #intNum%

    m_ReadObjectData = Err.Number&

End Function
'----------------------------------------------------------------------------

' Object Data の保存
Private Function m_SaveObjectData(ByVal lngNo As Long, _
                                  ByRef typObject As HostObjectDataType) As Long

    Dim intNum      As Integer

    Err.Clear: On Error GoTo LErr

    intNum% = 0
    intNum% = FreeFile
    Open m_strOBJFileFullPath$ For Random As #intNum% Len = DEF_OBJEXT_FILE_LEN%
    Put #intNum%, lngNo&, typObject
    m_typObjectData(lngNo&) = typObject

LErr:
    If intNum% <> 0 Then Close #intNum%

    m_SaveObjectData = Err.Number&

End Function
'----------------------------------------------------------------------------

' Process Job Data の読み込み
Private Function m_ReadProcJobData(ByVal lngNo As Long, _
                                   ByRef typObject As HostProcJobDataType) As Long

    Dim intNum      As Integer

    Err.Clear: On Error GoTo LErr

    intNum% = 0
    intNum% = FreeFile
    Open m_strPCJFileFullPath$ For Random As #intNum% Len = DEF_OBJEXT_FILE_LEN%
    Get #intNum%, lngNo&, typObject

LErr:
    If intNum% <> 0 Then Close #intNum%

    m_ReadProcJobData = Err.Number&

End Function
'----------------------------------------------------------------------------

' Process Job Data の保存
Private Function m_SaveProcJobData(ByVal lngNo As Long, _
                                   ByRef typObject As HostProcJobDataType) As Long

    Dim intNum      As Integer

    Err.Clear: On Error GoTo LErr

    intNum% = 0
    intNum% = FreeFile
    Open m_strPCJFileFullPath$ For Random As #intNum% Len = DEF_OBJEXT_FILE_LEN%
    Put #intNum%, lngNo&, typObject
    m_typProcessJobData(lngNo&) = typObject

LErr:
    If intNum% <> 0 Then Close #intNum%

    m_SaveProcJobData = Err.Number&

End Function
'----------------------------------------------------------------------------

' 指定したバッチ番号のワーク(キャリア及び基板)が全て搬出されたかどうか判定する
Public Function GetBatchAllWorkOut(ByVal intBatchNum As Integer) As Boolean

    Dim Lp1             As Integer
    Dim intStageMax     As Integer
    Dim intWorkBatchNum As Integer

    ' ロードポートのキャリアのバッチ番号を取得する
    For Lp1% = 1 To m_intPortMax%
    
        If Get_PortCarrierOn(Lp1%) Then
            intWorkBatchNum% = GetCarrierBatchNumber(Lp1%)
            If 0 < intWorkBatchNum% And intWorkBatchNum% <= MDEF_BAT_MAX% Then
                If intBatchNum% = intWorkBatchNum% Then
                    ' まだ指定したバッチ番号のキャリアが残っている
                    GetBatchAllWorkOut = False
                    Exit Function
                End If
            End If
        End If
    
    Next Lp1%
    
    ' ステージで処理中のバッチ番号を取得する
    intStageMax% = g_typSystemParam.typWaferMax.intStageMax%
    For Lp1% = 0 To intStageMax% - 1
    
        If GetStageProcStatus(Lp1%) > 0 Then
            intWorkBatchNum% = GetStageBatchNumber(Lp1%)
            If 0 < intWorkBatchNum% And intWorkBatchNum% <= MDEF_BAT_MAX% Then
                If intBatchNum% = intWorkBatchNum% Then
                    ' まだ指定したバッチ番号のキャリアが残っている
                    GetBatchAllWorkOut = False
                    Exit Function
                End If
            End If
        End If
        
    Next Lp1%
    
    ' ワークが全て搬出された
    GetBatchAllWorkOut = True
    
End Function

' Ins. 2014/04/08 by Y.Tanabe ***>
' 指定したバッチ番号のワーク(キャリア及び基板)がステージから搬出されたかどうか判定する
Public Function GetBatchStageWorkOut(ByVal intBatchNum As Integer) As Boolean

    Dim Lp1             As Integer
    Dim intStageMax     As Integer
    Dim intWorkBatchNum As Integer
    
    ' ステージで処理中のバッチ番号を取得する
    intStageMax% = g_typSystemParam.typWaferMax.intStageMax%
    For Lp1% = 0 To intStageMax% - 1
    
        If GetStageProcStatus(Lp1%) > 0 Then
            intWorkBatchNum% = GetStageBatchNumber(Lp1%)
            If 0 < intWorkBatchNum% And intWorkBatchNum% <= MDEF_BAT_MAX% Then
                If intBatchNum% = intWorkBatchNum% Then
                    ' まだ指定したバッチ番号のキャリアが残っている
                    GetBatchStageWorkOut = False
                    Exit Function
                End If
            End If
        End If
        
    Next Lp1%
    
    GetBatchStageWorkOut = True
    
End Function
' <***

' Ins. 2014/01/10 by Y.Tanabe ===>
' プロセスジョブイベント報告を行う
Public Sub ProcessJobEventRepoert(ByVal intBatchNum As Integer)
    Dim Lp1             As Integer
    Dim lngAns          As Long
    Dim strTime         As String
    Dim pList           As StringListClass
    
    Set pList = New StringListClass
    
    ' TimeStamp
    ' Rep. 2014/03/27 by Y.Tanabe ***>
    'Call pList.Add(Format$(Now(), "yyyymmddhhnnss") & "00")
    strTime$ = GetNowTime_TimeFormat()
    Call pList.Add(strTime$)
    ' <***
    
    ' Process Job ID
    Call pList.Add(m_typProcessJobData(intBatchNum%).strProcJobID$)
    
    ' Wafer In Carrier ID
    Call pList.Add(m_typProcessJobData(intBatchNum%).strWaferInCarrierID)
        
    ' WaferID
    For Lp1% = 1 To DEF_HOST_WORK_MAX%
        Call pList.Add(m_typProcessJobData(intBatchNum%).strWaferID$(Lp1%))
    Next Lp1%
    
    ' GlassID
    For Lp1% = 1 To DEF_HOST_WORK_MAX%
        Call pList.Add(m_typProcessJobData(intBatchNum%).strGlassID$(Lp1%))
    Next Lp1%
    
    ' RecipeID
    For Lp1% = 1 To DEF_HOST_WORK_MAX%
        Call pList.Add(m_typProcessJobData(intBatchNum%).strPPID$(Lp1%))
    Next Lp1%
    
    ' プロセスジョブ報告を行う
    lngAns& = g_clsProcessManageCtrl.ProcessJobReport(pList)
    If lngAns& < 0 Then
        Call zsubLog("ProcessJobEventRepoert", ": Job Data :" & pList.CommaText, True)
    End If

    Set pList = Nothing
    
End Sub
' <===

' Ins. 2014/03/26 by Y.Tanabe ***>
' コントロールジョブ状態を取得する
Public Function Get_CJStartMethod(ByVal intBatchNum As Integer) As Boolean

    If 1 <= intBatchNum% And intBatchNum% <= MDEF_BAT_MAX% Then
        Get_CJStartMethod = m_typObjectData(intBatchNum%).blnStartMethod
    End If
    
End Function
' <***

' Ins. 2014/09/16 by Y.Tanabe ===>
' 指定したコントロールジョブIDに対応するCJStateを取得する
Public Function Get_CJState(ByVal strCJID As String, ByRef lngCJState) As Boolean

    Dim blnRet      As Boolean
    Dim Lp1         As Integer
    
    blnRet = False
    
    For Lp1% = 1 To MDEF_BAT_MAX%
        If strCJID$ = Trim$(m_typObjectData(Lp1%).strCtrlJobID$) Then
            lngCJState = m_typObjectData(Lp1%).eState
            blnRet = True
            Exit For
        End If
    Next Lp1%
    
    Get_CJState = blnRet

End Function

' 現在使用中のコントロールジョブIDとCJStateを取得する
Public Function Get_NowCJData(ByRef pCJList As StringListClass, ByRef pCJState As StringListClass) As Long

    Dim Lp1         As Integer
    Dim lngCount    As Long
    Dim lngRet      As Long
    
    lngCount& = 0
    Call pCJList.Clear
    Call pCJState.Clear
    
    lngRet& = -1
    For Lp1% = 1 To MDEF_BAT_MAX%
        If Trim$(m_typObjectData(Lp1%).strCtrlJobID$) <> "" Then
            Call pCJState.Add(CStr(m_typObjectData(Lp1%).eState))
            lngCount& = lngCount& + 1
        End If
    Next Lp1%
    
    Get_NowCJData = lngCount&

End Function
' <===
