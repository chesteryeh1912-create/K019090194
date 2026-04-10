Attribute VB_Name = "P_ToolbarModule"
'============================================================================
'
'       DSTI K2-Project.
'
'           [ P_ToolbarModule ]
'
'           ツールバーモジュール
'
'----------------------------------------------------------------------------
'
'               For DSTI    1st Revision  2002/07/04
'                                  Code-By  T.Miyaoku
'
'============================================================================

Option Explicit

'============================================================================
'   Button.Key 定数宣言
'============================================================================

'============================================================================
'   構造体定義
'============================================================================
Public Type ToolbarSetType
    strFilename                         As String
    strText                             As String
    strKey                              As String
End Type

Private mstrBMPPath         As String
'============================================================================
'   Enumの定義
'============================================================================
Public Enum eToolFunction
    ' ----------------------------------------------------
    ' 操作用アイコン
    eTBR_ExitSub
    eTBR_Shutdown
    eTBR_Reboot
    eTBR_New
    eTBR_Edit
    eTBR_Cut
    eTBR_Copy
    eTBR_Paste
    eTBR_Clear
    eTBR_Del
    eTBR_EditSave
    eTBR_Search
    eTBR_Save
    eTBR_Add
    eTBR_Cancel
    eTBR_Execute
    eTBR_Return
    eTBR_CSV
    eTBR_Help
    eTBR_Load
    eTBR_Ok
    eTBR_Retry
    eTBR_Continue
    eTBR_Remove
    eTBR_Abort
    eTBR_Graph
    eTBR_Capture
    eTBR_RecipeSelect
    eTBR_Right
    eTBR_Left
    eTBR_Calender
    eTBR_Use
    eTBR_UnUse
    eTBR_Auto
    eTBR_Manual
    ' Ins. 2015/11/18 by Y.Tanabe ***>
    eTBR_Stop
    ' <***
    eTBR_HostOff
    eTBR_HostLocal
    eTBR_HostRemote
    eTBR_Up
    eTBR_Down
    ' Ins. 2015/10/01 by Y.Tanabe ***>
    eTBR_PageUp
    eTBR_PageDown
    eTBR_PageTop
    eTBR_PageBottom
    ' <***
    eTBR_Text
    eTBR_Send
    eTBR_HostTimeReq
    eTBR_DataRead
    eTBR_QRRead
    ' Ins. 2015/11/06 by Y.Tanabe ***>
    eTBR_WaferIDRead
    eTBR_FrameIDRead
    ' <***
    eTBR_RFLoader
    eTBR_RFUnloader
    eTBR_RF
    eTBR_Zero
    ' Ins. 2015/12/08 by Y.Tanabe ***>
    eTBR_PosMove
    eTBR_Deselect
    ' <***
    ' ----------------------------------------------------
    ' ----- メニュー用アイコン ------
    
    ' EXIT
    eTBR_ExitMain

    ' JOB
    eTBR_PROCESSMENU
    eTBR_EQInit
    eTBR_CarrierIDInput
    eTBR_LotStart
    eTBR_LotRestart
    ' Ins. 2015/11/18 by Y.Tanabe ***>
    eTBR_Pause
    ' <***
    eTBR_LotCancel
    eTBR_DataMentenance
    eTBR_ObjectView
    
    ' SYSTEM
    eTBR_EQLISTMENU
    eTBR_Parameter
    eTBR_TimeParamater
    eTBR_TeachingParamater
    eTBR_ModeParamater
    eTBR_SignalTower
    eTBR_StepMonitor
    eTBR_ManualOperation
    eTBR_RFIDInfo
    eTBR_OHTMonitor

    ' RECIPE
    eTBR_RECIPEMENU
    eTBR_RecipeEditor

    ' DATABASE
    eTBR_DATABASEMENU
    eTBR_LotHistory
    eTBR_ProHistory
    eTBR_AlarmHistory
    eTBR_OperationLog
    eTBR_HSMSHostPort1Log
    eTBR_HSMSHostPort2Log
    eTBR_SECSHostLog
    eTBR_AboutDataBase
    eTBR_DataBaseUtility
    eTBR_OHTLog

    ' SETUP
    eTBR_SYSTEMMENU
    eTBR_AccountEdit
    eTBR_ClockSetting
    eTBR_DataClear
    eTBR_Test
    eTBR_LogIn
    eTBR_LogOut

    ' ALARMS
    eTBR_Alarms
    eTBR_AlarmsOn

    ' HOST MENU
    eTBR_HOSTMENU
    eTBR_ModeChange
    eTBR_HostRealMessageList
    eTBR_HostEventList
    eTBR_HostEventEnable
    eTBR_HostAlarmEventEnable
    eTBR_HostTerminalRequest
    eTBR_HostTerminalViewer
    eTBR_HostLoopback
    eTBR_HostOPCall
    eTBR_HostParameterSetting

    ' ABOUT
    eTBR_ABOUTMENU
    eTBR_ABOUT
    
    ' SYSTEM PARAMETER
    eTBR_SYSPARAMENU
    
    ' OTHER
    eTBR_BarcodeRead
    eTBR_InLineMode
    eTBR_InLineLocal
    eTBR_InLineRemote
    eTBR_AlarmReset
    
    ' SEPARATER
    eTBR_Separator
    '
    eTBR_EndPos ' ｶｳﾝﾀ
End Enum

'-----------------------------------------------------------------------
'============================================================================
'   Bitmapの最大個数定義
'============================================================================
Private Const DEFP_BMP_COUNT_MAX     As Integer = eToolFunction.eTBR_EndPos - 1
'
'============================================================================
'   変数の定義
'============================================================================
Private mBmpData(DEFP_BMP_COUNT_MAX%) As ToolbarSetType
Public ToolBerBmpData(DEFP_BMP_COUNT_MAX%) As ToolbarSetType

' ビットマップが保存されているホルダをセットする
Public Sub subSetBmpPath(ByVal strPath As String)
    If Right(strPath$, 1) <> "\" Then
        strPath$ = strPath$ & "\"
    End If
    mstrBMPPath$ = strPath$
End Sub

' ツールバーデータの初期化を行う
Public Sub InitToolBarData()
    Dim intLp1      As Integer

    Call subLoadBmpData

    For intLp1% = 0 To DEFP_BMP_COUNT_MAX%
        ToolBerBmpData(intLp1%) = mBmpData(intLp1%)
    Next intLp1%

End Sub
' -----------------------------------------------------------------------

' ツールバーの設定を行います。
Public Sub subToolbarSet(ByRef ilsImageListObject As Object, _
                         ByRef tlbToolbarObject As Object, _
                         ByRef lngArrayToolbarData() As Long, _
                         ByRef strArrayTagName() As String)
    Dim intCount     As Integer
    Dim imgListImage As ListImage
    Dim btnButton    As Button

    Call subLoadBmpData

    ' イメージリストにピクチャをロード
    tlbToolbarObject.ImageList = Nothing
    If 0 < ilsImageListObject.ListImages.Count Then
        For intCount% = 1 To ilsImageListObject.ListImages.Count
            ilsImageListObject.ListImages.Remove (1)
        Next intCount%
    End If

    For intCount% = 0 To UBound(lngArrayToolbarData&)
        Set imgListImage = ilsImageListObject.ListImages.Add(intCount% + 1, , _
                                LoadPicture(mBmpData(lngArrayToolbarData&(intCount%)).strFilename))
    Next intCount%
    tlbToolbarObject.ImageList = ilsImageListObject
    tlbToolbarObject.AllowCustomize = False

    ' Buttonsコレクションにボタンを追加
    tlbToolbarObject.Buttons.Clear
    For intCount% = 0 To UBound(lngArrayToolbarData&)
        Select Case lngArrayToolbarData&(intCount%)
            Case eTBR_Separator
                tlbToolbarObject.Buttons.Add , , , tbrSeparator
            Case Else
                Set btnButton = _
                    tlbToolbarObject.Buttons.Add(, , , tbrDefault, intCount% + 1)
                btnButton.ToolTipText = mBmpData(lngArrayToolbarData&(intCount%)).strText$
                btnButton.Key = mBmpData(lngArrayToolbarData&(intCount%)).strKey$
                ' アイコンに説明を加える
                btnButton.Caption = mBmpData(lngArrayToolbarData&(intCount%)).strKey$

                btnButton.Description = btnButton.ToolTipText
                btnButton.Tag = lngArrayToolbarData(intCount%)
        End Select
    Next intCount%
End Sub
'-----------------------------------------------------------------------

'指定のボタンのみを有効にする
Public Sub subButtonEnable(objToolBar As Object, ParamArray ButtonList())
    Dim intLp               As Integer
    Dim ButtonIndex         As Variant

    On Error Resume Next

    For intLp% = 1 To objToolBar.Buttons.Count
        objToolBar.Buttons(intLp%).Enabled = False
    Next intLp%

    For Each ButtonIndex In ButtonList()
        objToolBar.Buttons(ButtonIndex).Enabled = True
    Next

End Sub
'-----------------------------------------------------------------------

'指定のボタンのみを有効にする
Public Sub subButtonSpotEnable(objToolBar As Object, ParamArray ButtonList())
    Dim ButtonIndex         As Variant

    On Error Resume Next

    For Each ButtonIndex In ButtonList()
        objToolBar.Buttons(ButtonIndex).Enabled = True
    Next

End Sub
'-----------------------------------------------------------------------

' 指定のボタンのみを無効にする
Public Sub subButtonSpotDisable(objToolBar As Object, ParamArray ButtonList())
    Dim ButtonIndex         As Variant

    On Error Resume Next

    For Each ButtonIndex In ButtonList()
        objToolBar.Buttons(ButtonIndex).Enabled = False
    Next
End Sub
'-----------------------------------------------------------------------

'表示するファイルの指定
Private Sub subLoadBmpData()

    Dim strFolderPath As String

    strFolderPath$ = mstrBMPPath$

    ' BMP定義
    ' ----- 操作用アイコン -----
    mBmpData(eTBR_ExitSub).strFilename = strFolderPath$ & "EXIT_SUB.bmp"
    mBmpData(eTBR_Shutdown).strFilename = strFolderPath$ & "SHUTDOWN.BMP"
    mBmpData(eTBR_Reboot).strFilename = strFolderPath$ & "REBOOT.BMP"
    mBmpData(eTBR_Edit).strFilename = strFolderPath$ & "EDIT.bmp"
    mBmpData(eTBR_Copy).strFilename = strFolderPath$ & "COPY.bmp"
    mBmpData(eTBR_Paste).strFilename = strFolderPath$ & "PASTE.bmp"
    mBmpData(eTBR_Clear).strFilename = strFolderPath$ & "CLEAR.bmp"
    mBmpData(eTBR_Del).strFilename = strFolderPath$ & "DEL.bmp"
    mBmpData(eTBR_EditSave).strFilename = strFolderPath$ & "EDITSAVE.bmp"
    mBmpData(eTBR_Search).strFilename = strFolderPath$ & "SEARCH.bmp"
    mBmpData(eTBR_Save).strFilename = strFolderPath$ & "SAVE.bmp"
    mBmpData(eTBR_Add).strFilename = strFolderPath$ & "ADD.bmp"
    mBmpData(eTBR_Cancel).strFilename = strFolderPath$ & "CANCEL.bmp"
    mBmpData(eTBR_Execute).strFilename = strFolderPath$ & "EXECUTE.bmp"
    mBmpData(eTBR_Return).strFilename = strFolderPath$ & "RETURN.bmp"
    mBmpData(eTBR_HostTimeReq).strFilename = strFolderPath$ & "HOSTTIMEREQ.bmp"
    mBmpData(eTBR_CSV).strFilename = strFolderPath$ & "CSV.bmp"
    mBmpData(eTBR_Help).strFilename = strFolderPath$ & "HELP.bmp"
    mBmpData(eTBR_Load).strFilename = strFolderPath$ & "LOAD.bmp"
    mBmpData(eTBR_Ok).strFilename = strFolderPath$ & "EXECUTE.bmp"
    mBmpData(eTBR_Remove).strFilename = strFolderPath$ & "Remove.bmp"
    mBmpData(eTBR_Abort).strFilename = strFolderPath$ & "CANCEL.bmp"
    mBmpData(eTBR_Graph).strFilename = strFolderPath$ & "GRAPH.bmp"
    mBmpData(eTBR_Capture).strFilename = strFolderPath$ & "CAMERA.bmp"
    mBmpData(eTBR_RecipeSelect).strFilename = strFolderPath$ & "RECIPESELECT.bmp"
    mBmpData(eTBR_Retry).strFilename = strFolderPath$ & "RETRY.bmp"
    mBmpData(eTBR_Continue).strFilename = strFolderPath$ & "CONTINUE.bmp"
    mBmpData(eTBR_Right).strFilename = strFolderPath$ & "RIGHT.bmp"
    mBmpData(eTBR_Left).strFilename = strFolderPath$ & "LEFT.bmp"
    mBmpData(eTBR_Calender).strFilename = strFolderPath$ & "CALENDER.bmp"
    mBmpData(eTBR_Use).strFilename = strFolderPath$ & "USE.bmp"
    mBmpData(eTBR_UnUse).strFilename = strFolderPath$ & "UNUSE.bmp"
    mBmpData(eTBR_Auto).strFilename = strFolderPath$ & "AUTO.bmp"
    mBmpData(eTBR_Manual).strFilename = strFolderPath$ & "MANUAL.bmp"
    ' Ins. 2015/11/18 by Y.Tanabe ***>
    mBmpData(eTBR_Stop).strFilename = strFolderPath$ & "STOP.bmp"
    ' <***
    mBmpData(eTBR_HostOff).strFilename = strFolderPath$ & "HOSTOFF.bmp"
    mBmpData(eTBR_HostLocal).strFilename = strFolderPath$ & "HOSTLOCAL.bmp"
    mBmpData(eTBR_HostRemote).strFilename = strFolderPath$ & "HOSTREMOTE.bmp"
    mBmpData(eTBR_Up).strFilename = strFolderPath$ & "UP.bmp"
    mBmpData(eTBR_Down).strFilename = strFolderPath$ & "DOWN.bmp"
    ' Ins. 2015/10/01 by Y.Tanabe ***>
    mBmpData(eTBR_PageUp).strFilename = strFolderPath$ & "PAGEUP.bmp"
    mBmpData(eTBR_PageDown).strFilename = strFolderPath$ & "PAGEDOWN.bmp"
    mBmpData(eTBR_PageTop).strFilename = strFolderPath$ & "PAGETOP.bmp"
    mBmpData(eTBR_PageBottom).strFilename = strFolderPath$ & "PAGEBOTTOM.bmp"
    ' <***
    mBmpData(eTBR_Text).strFilename = strFolderPath$ & "TEXT.bmp"
    mBmpData(eTBR_Send).strFilename = strFolderPath$ & "SEND.bmp"
    mBmpData(eTBR_DataRead).strFilename = strFolderPath$ & "DATAREAD.bmp"
' ------------------------------------------------------------------------

    ' ----- メニュー用アイコン ------
    ' EXIT
    mBmpData(eTBR_ExitMain).strFilename = strFolderPath$ & "EXIT_MAIN.BMP"
    
    ' JOB
    mBmpData(eTBR_PROCESSMENU).strFilename = strFolderPath$ & "PROCESS.BMP"
    mBmpData(eTBR_EQInit).strFilename = strFolderPath$ & "LOAD.bmp"
    mBmpData(eTBR_CarrierIDInput).strFilename = strFolderPath$ & "CARRIDINPUT.BMP"
    mBmpData(eTBR_LotStart).strFilename = strFolderPath$ & "START.bmp"
    mBmpData(eTBR_LotRestart).strFilename = strFolderPath$ & "RESTART.bmp"
    ' Ins. 2015/11/18 by Y.Tanabe ***>
    mBmpData(eTBR_Pause).strFilename = strFolderPath$ & "PAUSE.bmp"
    ' <***
    mBmpData(eTBR_LotCancel).strFilename = strFolderPath$ & "CARRCANCELL.BMP"
    mBmpData(eTBR_DataMentenance).strFilename = strFolderPath$ & "DATAMENTENANCE.BMP"
    mBmpData(eTBR_ObjectView).strFilename = strFolderPath$ & "OBJECTVIEW.BMP"
    
    ' SYSTEM
    mBmpData(eTBR_EQLISTMENU).strFilename = strFolderPath$ & "EQLIST.bmp"
    mBmpData(eTBR_Parameter).strFilename = strFolderPath$ & "SETVALUELIST.bmp"
    mBmpData(eTBR_TimeParamater).strFilename = strFolderPath$ & "TIMEPARAMATER.bmp"
    mBmpData(eTBR_TeachingParamater).strFilename = strFolderPath$ & "SETVALUELIST.bmp"
    mBmpData(eTBR_ModeParamater).strFilename = strFolderPath$ & "SELWRITE.bmp"
    mBmpData(eTBR_SignalTower).strFilename = strFolderPath$ & "ALIVE.BMP"
    mBmpData(eTBR_StepMonitor).strFilename = strFolderPath$ & "STOCKER.BMP"
    mBmpData(eTBR_ManualOperation).strFilename = strFolderPath$ & "MANUAL.BMP"
    mBmpData(eTBR_RFIDInfo).strFilename$ = strFolderPath$ & "RFIDLOADER.bmp"
    mBmpData(eTBR_OHTMonitor).strFilename = strFolderPath$ & "IOMON.BMP"

    ' RECIPE
    mBmpData(eTBR_RECIPEMENU).strFilename = strFolderPath$ & "RECIPE.BMP"
    mBmpData(eTBR_RecipeEditor).strFilename = strFolderPath$ & "RECIPEEDIT.BMP"

    ' DATABASE
    mBmpData(eTBR_DATABASEMENU).strFilename = strFolderPath$ & "DBUTILITY.bmp"
    mBmpData(eTBR_LotHistory).strFilename = strFolderPath$ & "LOTHISTORY.BMP"
    mBmpData(eTBR_ProHistory).strFilename = strFolderPath$ & "PROHISTORY.BMP"
    mBmpData(eTBR_AlarmHistory).strFilename = strFolderPath$ & "ALARMHISTORY.BMP"
    mBmpData(eTBR_OperationLog).strFilename = strFolderPath$ & "OPERATIONLOG.BMP"
    mBmpData(eTBR_HSMSHostPort1Log).strFilename = strFolderPath$ & "HOSTPORT1LOG.BMP"
    mBmpData(eTBR_HSMSHostPort2Log).strFilename = strFolderPath$ & "HOSTPORT2LOG.BMP"
    mBmpData(eTBR_SECSHostLog).strFilename = strFolderPath$ & "HOSTPORT1LOG.BMP"
    mBmpData(eTBR_AboutDataBase).strFilename = strFolderPath$ & "ABOUTDBUTL.BMP"
    mBmpData(eTBR_DataBaseUtility).strFilename = strFolderPath$ & "DBUTILITY.bmp"
    mBmpData(eTBR_OHTLog).strFilename = strFolderPath$ & "IOMON.BMP"

    ' SETUP
    mBmpData(eTBR_SYSTEMMENU).strFilename = strFolderPath$ & "SYSTEM.bmp"
    mBmpData(eTBR_AccountEdit).strFilename = strFolderPath$ & "ACCOUNTEDIT.BMP"
    mBmpData(eTBR_ClockSetting).strFilename = strFolderPath$ & "TIME.BMP"
    mBmpData(eTBR_DataClear).strFilename = strFolderPath$ & "CLEAR.bmp"
    mBmpData(eTBR_Test).strFilename = strFolderPath$ & "CALIBLATION.bmp"
    mBmpData(eTBR_QRRead).strFilename = strFolderPath$ & "QRREAD.bmp"
    ' Ins. 2015/11/06 by Y.Tanabe ***>
    mBmpData(eTBR_WaferIDRead).strFilename = strFolderPath$ & "WAFERIDREAD.bmp"
    mBmpData(eTBR_FrameIDRead).strFilename = strFolderPath$ & "FRAMEIDREAD.bmp"
    ' <***
    mBmpData(eTBR_RFLoader).strFilename = strFolderPath$ & "RFIDLOADER.bmp"
    mBmpData(eTBR_RFUnloader).strFilename = strFolderPath$ & "RFIDUNLOADER.bmp"
    mBmpData(eTBR_RF).strFilename = strFolderPath$ & "IDREAD.bmp"
    mBmpData(eTBR_Zero).strFilename = strFolderPath$ & "ZERO.bmp"
    ' Ins. 2015/12/08 by Y.Tanabe ***>
    mBmpData(eTBR_PosMove).strFilename = strFolderPath$ & "POSMOVE.bmp"
    mBmpData(eTBR_Deselect).strFilename = strFolderPath$ & "DESELECT.bmp"
    ' <***
    mBmpData(eTBR_LogIn).strFilename = strFolderPath$ & "LOGIN.BMP"
    mBmpData(eTBR_LogOut).strFilename = strFolderPath$ & "LOGOUT.BMP"
    
    ' ALARMS
    mBmpData(eTBR_Alarms).strFilename = strFolderPath$ & "ALARMS.BMP"
    mBmpData(eTBR_AlarmsOn).strFilename = strFolderPath$ & "ALARMSON.BMP"
    
    ' HOST
    mBmpData(eTBR_HOSTMENU).strFilename = strFolderPath$ & "HOSTMENU.BMP"
    mBmpData(eTBR_ModeChange).strFilename = strFolderPath$ & "MODECHANGE.BMP"
    mBmpData(eTBR_HostRealMessageList).strFilename = strFolderPath$ & "HOSTREALMSGLIST.BMP"
    mBmpData(eTBR_HostEventList).strFilename$ = strFolderPath$ & "HOSTEVENTLIST.bmp"
    mBmpData(eTBR_HostEventEnable).strFilename$ = strFolderPath$ & "HOSTEVENTENABLE.bmp"
    mBmpData(eTBR_HostAlarmEventEnable).strFilename$ = strFolderPath$ & "HOSTALARMEVENT.bmp"
    mBmpData(eTBR_HostTerminalRequest).strFilename = strFolderPath$ & "HOSTTERMINALREQ.BMP"
    mBmpData(eTBR_HostTerminalViewer).strFilename = strFolderPath$ & "HOSTTERMINALVIEWER.BMP"
    mBmpData(eTBR_HostLoopback).strFilename = strFolderPath$ & "HOST32.BMP"
    mBmpData(eTBR_HostOPCall).strFilename$ = strFolderPath$ & "SAFEGUARD.bmp"
    mBmpData(eTBR_HostParameterSetting).strFilename = strFolderPath$ & "HOSTPARAMSET.BMP"

    ' ABOUT
    mBmpData(eTBR_ABOUTMENU).strFilename = strFolderPath$ & "ABOUTMENU.BMP"
    mBmpData(eTBR_ABOUT).strFilename = strFolderPath$ & "ABOUT.BMP"
    
    ' SYSTEM PARAMETER
    mBmpData(eTBR_SYSPARAMENU).strFilename = strFolderPath$ & "IOMON.BMP"
    
    ' OTHER
    mBmpData(eTBR_BarcodeRead).strFilename = strFolderPath$ & "BARCODEREAD.BMP"
    mBmpData(eTBR_InLineMode).strFilename = strFolderPath$ & "CONNECT.bmp"
    mBmpData(eTBR_InLineLocal).strFilename = strFolderPath$ & "HOSTLOCAL.bmp"
    mBmpData(eTBR_InLineRemote).strFilename = strFolderPath$ & "HOSTREMOTE.bmp"
    mBmpData(eTBR_AlarmReset).strFilename = strFolderPath$ & "ALARMRESET.BMP"
    mBmpData(eTBR_Separator).strFilename = strFolderPath$ & "DUMMY32.bmp"
    
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

    ' KEY定義
    ' ----- 操作用アイコン -----
    mBmpData(eTBR_ExitSub).strKey = "Exit Sub"
    mBmpData(eTBR_Shutdown).strKey = "Shutdown"
    mBmpData(eTBR_Reboot).strKey = "Reboot"
    mBmpData(eTBR_Edit).strKey = "Edit"
    mBmpData(eTBR_Copy).strKey = "Copy"
    mBmpData(eTBR_Paste).strKey = "Paste"
    mBmpData(eTBR_Clear).strKey = "Clear"
    mBmpData(eTBR_Del).strKey = "Del"
    mBmpData(eTBR_EditSave).strKey = "EditSave"
    mBmpData(eTBR_Search).strKey = "Search"
    mBmpData(eTBR_Save).strKey = "Save"
    mBmpData(eTBR_Add).strKey = "Add"
    mBmpData(eTBR_Cancel).strKey = "Cancel"
    mBmpData(eTBR_Execute).strKey = "Execute"
    mBmpData(eTBR_Return).strKey = "Return"
    mBmpData(eTBR_CSV).strKey = "CSV"
    mBmpData(eTBR_Help).strKey = "Help"
    mBmpData(eTBR_Load).strKey = "Load"
    mBmpData(eTBR_Ok).strKey = "OK"
    mBmpData(eTBR_Retry).strKey = "Retry"
    mBmpData(eTBR_Continue).strKey = "Continue"
    mBmpData(eTBR_Remove).strKey = "Remove"
    mBmpData(eTBR_Abort).strKey = "Abort"
    mBmpData(eTBR_Graph).strKey = "Graph"
    mBmpData(eTBR_Capture).strKey = "Capture"
    mBmpData(eTBR_RecipeSelect).strKey = "Recipe Select"
    mBmpData(eTBR_Right).strKey = "Right"
    mBmpData(eTBR_Left).strKey = "Left"
    mBmpData(eTBR_Calender).strKey = "Calender"
    mBmpData(eTBR_Use).strKey = "Use"
    mBmpData(eTBR_UnUse).strKey = "Unuse"
    mBmpData(eTBR_Auto).strKey = "Auto"
    mBmpData(eTBR_Manual).strKey = "Manual"
    ' Ins. 2015/11/18 by Y.Tanabe ***>
    mBmpData(eTBR_Stop).strKey = "Stop"
    ' <***
    mBmpData(eTBR_HostOff).strKey = "HostOff"
    mBmpData(eTBR_HostLocal).strKey = "HostLocal"
    mBmpData(eTBR_HostRemote).strKey = "HostRemote"
    mBmpData(eTBR_Up).strKey = "Up"
    mBmpData(eTBR_Down).strKey = "Down"
    ' Ins. 2015/10/01 by Y.Tanabe ***>
    mBmpData(eTBR_PageUp).strKey = "PageUp"
    mBmpData(eTBR_PageDown).strKey = "PageDown"
    mBmpData(eTBR_PageTop).strKey = "PageTop"
    mBmpData(eTBR_PageBottom).strKey = "PageBottom"
    ' <***
    mBmpData(eTBR_Text).strKey = "Text"
    mBmpData(eTBR_Send).strKey = "Send"
    mBmpData(eTBR_HostTimeReq).strKey = "HOST Req"
    mBmpData(eTBR_DataRead).strKey = "DataRead"
    mBmpData(eTBR_QRRead).strKey = "QRRead"
    ' Ins. 2015/11/06 by Y.Tanabe ***>
    mBmpData(eTBR_WaferIDRead).strKey = "WaferIDRead"
    mBmpData(eTBR_FrameIDRead).strKey = "FrameIDRead"
    ' <***
    mBmpData(eTBR_RFLoader).strKey = "RFIDRead"
    mBmpData(eTBR_RFUnloader).strKey = "RFIDRead"
    mBmpData(eTBR_RF).strKey = "RFIDRead"
    mBmpData(eTBR_Zero).strKey = "Reset"
    ' Ins. 2015/12/08 by Y.Tanabe ***>
    mBmpData(eTBR_PosMove).strKey = "Move"
    mBmpData(eTBR_Deselect).strKey = "Deselect"
    ' <***
' ----------------------------------------------------
    
    ' ----- メニュー用アイコン ------
    ' EXIT
    mBmpData(eTBR_ExitMain).strKey = "Exit"

    ' JOB
    mBmpData(eTBR_PROCESSMENU).strKey = "Job"
    mBmpData(eTBR_EQInit).strKey = "EQ Init"
    mBmpData(eTBR_CarrierIDInput).strKey = "Carrier ID In"
    mBmpData(eTBR_LotStart).strKey = "Lot Start"
    ' Rep. 2015/11/18 by Y.Tanabe ***>
    'mBmpData(eTBR_LotRestart).strKey = "Lot Restart"
    mBmpData(eTBR_LotRestart).strKey = "Resume"
    ' <***
    ' Ins. 2015/11/18 by Y.Tanabe ***>
    mBmpData(eTBR_Pause).strKey = "Pause"
    ' <***
    mBmpData(eTBR_LotCancel).strKey = "Lot Cancel"
    mBmpData(eTBR_DataMentenance).strKey = "Data Maint"
    mBmpData(eTBR_ObjectView).strKey = "ObjectView"

    ' SYSTEM
    mBmpData(eTBR_EQLISTMENU).strKey = "System"
    mBmpData(eTBR_Parameter).strKey = "Parameter"
    mBmpData(eTBR_TimeParamater).strKey = "Time Parm"
    mBmpData(eTBR_TeachingParamater).strKey = "Teach Parm"
    mBmpData(eTBR_ModeParamater).strKey = "Mode Parm"
    mBmpData(eTBR_SignalTower).strKey = "Signal"
    mBmpData(eTBR_StepMonitor).strKey = "Step"
    mBmpData(eTBR_ManualOperation).strKey = "Manual Operation"
    mBmpData(eTBR_RFIDInfo).strKey = "RFID"
    mBmpData(eTBR_OHTMonitor).strKey = "OHT Monitor"

    ' RECIPE
    mBmpData(eTBR_RECIPEMENU).strKey = "Recipe"
    mBmpData(eTBR_RecipeEditor).strKey = "Recipe Edit"

    ' DATABASE
    mBmpData(eTBR_DATABASEMENU).strKey = "Datalog"
    mBmpData(eTBR_LotHistory).strKey = "Lot His"
    mBmpData(eTBR_ProHistory).strKey = "Pro His"
    mBmpData(eTBR_AlarmHistory).strKey = "Alarm His"
    mBmpData(eTBR_OperationLog).strKey = "OP Log"
    mBmpData(eTBR_HSMSHostPort1Log).strKey = "HOST Log"
    mBmpData(eTBR_HSMSHostPort2Log).strKey = "HOST Log"
    mBmpData(eTBR_SECSHostLog).strKey = "HOST Log"
    mBmpData(eTBR_AboutDataBase).strKey = "About"
    mBmpData(eTBR_DataBaseUtility).strKey = "DBUtility"
    mBmpData(eTBR_OHTLog).strKey = "OHT Log"

    ' SETUP
    mBmpData(eTBR_SYSTEMMENU).strKey = "Setup"
    mBmpData(eTBR_AccountEdit).strKey = "Account"
    mBmpData(eTBR_ClockSetting).strKey = "Sysclock"
    mBmpData(eTBR_DataClear).strKey = "DataClear"
    mBmpData(eTBR_Test).strKey = "Test"
    mBmpData(eTBR_LogIn).strKey = "LogIn"
    mBmpData(eTBR_LogOut).strKey = "LogOut"

    ' ALARMS
    mBmpData(eTBR_Alarms).strKey = "Alarms"
    mBmpData(eTBR_AlarmsOn).strKey = "Alarms On"

    ' HOST MENU
    mBmpData(eTBR_HOSTMENU).strKey = "Host"
    mBmpData(eTBR_ModeChange).strKey = "HOST Mode"
    mBmpData(eTBR_HostRealMessageList).strKey = "HOST Mon"
    mBmpData(eTBR_HostEventList&).strKey = "EVENT LIST"
    mBmpData(eTBR_HostEventEnable&).strKey = "EVENT"
    mBmpData(eTBR_HostAlarmEventEnable&).strKey = "ALM EVENT"
    mBmpData(eTBR_HostTerminalRequest).strKey = "Term Send"
    mBmpData(eTBR_HostTerminalViewer).strKey = "Term View"
    mBmpData(eTBR_HostLoopback).strKey = "Loop Back"
    mBmpData(eTBR_HostOPCall&).strKey = "OP CALL"
    mBmpData(eTBR_HostParameterSetting).strKey = "HOST Param"

    ' ABOUT
    mBmpData(eTBR_ABOUTMENU).strKey = "About"
    mBmpData(eTBR_ABOUT).strKey = "About"

    ' SYSTEM PARAMETER
    mBmpData(eTBR_SYSPARAMENU).strKey = "Syspara"

    ' OTHER
    mBmpData(eTBR_BarcodeRead).strKey = "QRcodeRead"
    mBmpData(eTBR_InLineMode).strKey = "IN-Line"
    mBmpData(eTBR_InLineLocal).strKey = "Local"
    mBmpData(eTBR_InLineRemote).strKey = "Remote"
    mBmpData(eTBR_AlarmReset).strKey = "Alm Reset"
    
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

    ' テキスト定義
    ' ----- 操作用アイコン -----
    mBmpData(eTBR_ExitSub).strText = "ExitSub"
    mBmpData(eTBR_Shutdown).strText = "Shutdown"
    mBmpData(eTBR_Reboot).strText = "Reboot"
    mBmpData(eTBR_Edit).strText = "Edit"
    mBmpData(eTBR_Copy).strText = "Copy"
    mBmpData(eTBR_Paste).strText = "Paste"
    mBmpData(eTBR_Clear).strText = "Clear"
    mBmpData(eTBR_Del).strText = "Del"
    mBmpData(eTBR_EditSave).strText = "EditSave"
    mBmpData(eTBR_Search).strText = "Search"
    mBmpData(eTBR_Save).strText = "Save"
    mBmpData(eTBR_Add).strText = "Add"
    mBmpData(eTBR_Cancel).strText = "Cancel"
    mBmpData(eTBR_Execute).strText = "Execute"
    mBmpData(eTBR_Return).strText = "Return"
    mBmpData(eTBR_CSV).strText = "CSV"
    mBmpData(eTBR_Help).strText = "Help"
    mBmpData(eTBR_Load).strText = "Load"
    mBmpData(eTBR_Ok).strText = "OK"
    mBmpData(eTBR_Retry).strText = "Retry"
    mBmpData(eTBR_Continue).strText = "Continue"
    mBmpData(eTBR_Remove).strText = "Remove"
    mBmpData(eTBR_Abort).strText = "Abort"
    mBmpData(eTBR_Graph).strText = "Graph"
    mBmpData(eTBR_Capture).strText = "Capture"
    mBmpData(eTBR_RecipeSelect).strText = "Recipe Select"
    mBmpData(eTBR_Right).strText = "Right"
    mBmpData(eTBR_Left).strText = "Left"
    mBmpData(eTBR_Calender).strText = "Calender"
    mBmpData(eTBR_Use).strText = "USE"
    mBmpData(eTBR_UnUse).strText = "UNUSE"
    mBmpData(eTBR_Auto).strText = "AUTO"
    mBmpData(eTBR_Manual).strText = "MANUAL"
    ' Ins. 2015/11/18 by Y.Tanabe ***>
    mBmpData(eTBR_Stop).strText = "STOP"
    ' <***
    mBmpData(eTBR_HostOff).strText = "HOST OFF"
    mBmpData(eTBR_HostLocal).strText = "HOST LOCAL"
    mBmpData(eTBR_HostRemote).strText = "HOST REMOTE"
    mBmpData(eTBR_Up).strText = "Up"
    mBmpData(eTBR_Down).strText = "Down"
    ' Ins. 2015/10/01 by Y.Tanabe ***>
    mBmpData(eTBR_PageUp).strText = "Page Up"
    mBmpData(eTBR_PageDown).strText = "Page Down"
    mBmpData(eTBR_PageTop).strText = "Page Top"
    mBmpData(eTBR_PageBottom).strText = "Page Bottom"
    ' <***
    mBmpData(eTBR_Text).strText = "TEXT"
    mBmpData(eTBR_Send).strText = "Send"
    mBmpData(eTBR_HostTimeReq).strText = "HOST Req"
    mBmpData(eTBR_DataRead).strText = "DataRead"
    mBmpData(eTBR_QRRead).strText = "QRRead"
    ' Ins. 2015/11/06 by Y.Tanabe ***>
    mBmpData(eTBR_WaferIDRead).strText = "WaferIDRead"
    mBmpData(eTBR_FrameIDRead).strText = "FrameIDRead"
    ' <***
    mBmpData(eTBR_RFLoader).strText = "RFIDRead"
    mBmpData(eTBR_RFUnloader).strText = "RFIDRead"
    mBmpData(eTBR_RF).strText = "RFIDRead"
    mBmpData(eTBR_Zero).strText = "Reset"
    ' Ins. 2015/12/08 by Y.Tanabe ***>
    mBmpData(eTBR_PosMove).strText = "Move"
    mBmpData(eTBR_Deselect).strText = "Deselect"
    ' <***

    ' ----- メニュー用アイコン ------
    ' EXIT
    mBmpData(eTBR_ExitMain).strText = "System Exit"

    ' JOB
    mBmpData(eTBR_PROCESSMENU).strText = "Job Menu"
    mBmpData(eTBR_EQInit).strText = "EQ Init"
    mBmpData(eTBR_CarrierIDInput).strText = "Carrier ID Input"
    mBmpData(eTBR_LotStart).strText = "Lot Start"
    ' Rep. 2015/11/18 by Y.Tanabe ***>
    'mBmpData(eTBR_LotRestart).strText = "Lot Restart"
    mBmpData(eTBR_LotRestart).strText = "Resume"
    ' <***
    ' Ins. 2015/11/18 by Y.Tanabe ***>
    mBmpData(eTBR_Pause).strText = "Pause"
    ' <***
    mBmpData(eTBR_LotCancel).strText = "Lot Cancel"
    mBmpData(eTBR_DataMentenance).strText = "Data Maintenance"
    mBmpData(eTBR_ObjectView).strText = "Object Viewer"

    ' SYSTEM
    mBmpData(eTBR_EQLISTMENU).strText = "System Menu"
    mBmpData(eTBR_Parameter).strText = "Paramater"
    mBmpData(eTBR_TimeParamater).strText = "Time Paramater"
    mBmpData(eTBR_TeachingParamater).strText = "Teaching Paramater"
    mBmpData(eTBR_ModeParamater).strText = "Mode Paramater"
    mBmpData(eTBR_SignalTower).strText = "Signal Tower"
    mBmpData(eTBR_StepMonitor).strText = "Step Monitor"
    mBmpData(eTBR_ManualOperation).strText = "Manual Operation"
    mBmpData(eTBR_RFIDInfo).strText = "RFID Information"
    mBmpData(eTBR_OHTMonitor).strText = "OHT Monitor"

    ' RECIPE
    mBmpData(eTBR_RECIPEMENU).strText = "Recipe Menu"
    mBmpData(eTBR_RecipeEditor).strText = "Recipe Editor"

    ' DATABASE
    mBmpData(eTBR_DATABASEMENU).strText = "Datalog Menu"
    mBmpData(eTBR_LotHistory).strText = "Lot History"
    mBmpData(eTBR_ProHistory).strText = "Process History"
    mBmpData(eTBR_AlarmHistory).strText = "Alarm History"
    mBmpData(eTBR_OperationLog).strText = "Operation Log"
    mBmpData(eTBR_HSMSHostPort1Log).strText = "HSMS Host Port1 Log"
    mBmpData(eTBR_HSMSHostPort2Log).strText = "HSMS Host Port2 Log"
    mBmpData(eTBR_SECSHostLog).strText = "SECS Host Log"
    mBmpData(eTBR_AboutDataBase).strText = "About DataBase"
    mBmpData(eTBR_DataBaseUtility).strText = "DataBaseUtility"
    mBmpData(eTBR_OHTLog).strText = "OHT Log"

    ' SETUP
    mBmpData(eTBR_SYSTEMMENU).strText = "Setup Menu"
    mBmpData(eTBR_AccountEdit).strText = "Account"
    mBmpData(eTBR_ClockSetting).strText = "System Clock"
    mBmpData(eTBR_DataClear).strText = "DataClear"
    mBmpData(eTBR_Test).strText = "Test"
    mBmpData(eTBR_LogIn).strText = "LogIn"
    mBmpData(eTBR_LogOut).strText = "LogOut"

    ' ALARMS
    mBmpData(eTBR_Alarms).strText = "Alarm Monitor"
    mBmpData(eTBR_AlarmsOn).strText = "Alarm On"

    ' HOST MENU
    mBmpData(eTBR_HOSTMENU).strText = "Host Menu"
    mBmpData(eTBR_ModeChange).strText = "HOST Mode"
    mBmpData(eTBR_HostRealMessageList).strText = "HOST Communication Monitor"
    mBmpData(eTBR_HostEventList&).strText = "Host Event List"
    mBmpData(eTBR_HostEventEnable&).strText = "Host Event Enable"
    mBmpData(eTBR_HostAlarmEventEnable&).strText = "Host Alarm Event Enable"
    mBmpData(eTBR_HostTerminalRequest).strText = "Host Terminal Request"
    mBmpData(eTBR_HostTerminalViewer).strText = "Host Terminal Viewer"
    mBmpData(eTBR_HostLoopback).strText = "Host Loopback"
    mBmpData(eTBR_HostOPCall&).strText = "Host Operator Call"
    mBmpData(eTBR_HostParameterSetting).strText = "HOST Communication Parameter"

    ' ABOUT
    mBmpData(eTBR_ABOUTMENU).strText = "About Menu"
    mBmpData(eTBR_ABOUT).strText = "About"

    ' SYSTEM PARAMETER
    mBmpData(eTBR_SYSPARAMENU).strText = "System Parameter"

    ' OTHER
    mBmpData(eTBR_BarcodeRead).strText = "QRcode Read"
    mBmpData(eTBR_InLineMode).strText = "In-Line Mode"
    mBmpData(eTBR_InLineLocal).strText = "In-Line Local"
    mBmpData(eTBR_InLineRemote).strText = "In-Line Remote"
    mBmpData(eTBR_AlarmReset).strText = "Alarm Reset"

End Sub
'-----------------------------------------------------------------------
