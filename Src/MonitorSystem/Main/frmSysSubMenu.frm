VERSION 5.00
Begin VB.Form frmSysSubMenu 
   BorderStyle     =   0  '????
   Caption         =   "SysSubMenu"
   ClientHeight    =   10650
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1380
   ControlBox      =   0   'False
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   10650
   ScaleWidth      =   1380
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdCommand 
      Caption         =   "CMD"
      BeginProperty Font 
         Name            =   "MS PGothic"
         Size            =   8.25
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   885
      Index           =   0
      Left            =   15
      Style           =   1  '????
      TabIndex        =   0
      Top             =   360
      Width           =   1335
   End
   Begin VB.Label lblCaption 
      Alignment       =   2  '????
      BackColor       =   &H00FFC0C0&
      BorderStyle     =   1  '????
      Caption         =   "Label1"
      BeginProperty Font 
         Name            =   "MS PGothic"
         Size            =   9
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   0
      TabIndex        =   1
      Top             =   15
      Width           =   1335
   End
End
Attribute VB_Name = "frmSysSubMenu"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'============================================================================
'
'       ウェハー剥離装置
'
'           [ frmSystemSubMenu ]
'
'           サブメニューフォーム
'
'----------------------------------------------------------------------------
'
'                           First-Revision  2008/12/01
'
'============================================================================
Option Explicit

Private Const DEF_BOTTOM_VERTICAL_COUNT As Integer = 11 ' ボタンを並べられる最大数
Private Const MDEF_MENU_FONTSIZE As Integer = 8         ' ボタンのフォントサイズ
Private Const MDEF_MENU_FONTNAME As String = "Courier New"     '''''  "ＭＳ Ｐゴシック"    ' ボタンのフォント名
' ---------------------------------------------------------------

' ボタン数保存
Private intButtonCount      As Integer
' ---------------------------------------------------------------

Private Sub cmdcommand_Click(Index As Integer)

    Dim intRet      As Integer
    Dim strCaption  As String
    Dim strMsg      As String
    
    With frmMonitorMain
    
        Select Case cmdCommand(Index).Tag

        Case eTBR_HostParameterSetting      ' Parameter Setting
            Call .ExecuteSubWindow(eHostParaEditFunc, True)
            
        Case eTBR_AccountEdit&              ' Account Edit 起動
            Call .ExecuteSubWindow(eAccountEditor, True)
        
        Case eTBR_ClockSetting&             ' Clock Setting 起動
            Call .ExecuteSubWindow(eClockSetting, True)
        
        Case eTBR_LogIn&                    ' LOG-IN
            Call .mnuLogin_Click(0)
        
        Case eTBR_LogOut&                   ' LOG-OUT OK?
            Call .mnuLogin_Click(1)
        
        Case eTBR_ExitMain&                 ' モニタ終了
            Call .ExecuteSubWindow(eMonirorExit, True)
        
        Case eTBR_DataClear&                ' Data Clear
            Call .ExecuteSubWindow(eDataClear, True)
        
        Case eTBR_Test
            Call .ExecuteSubWindow(eTest, True)
        
        Case eTBR_EQInit                   ' EQ Init
            ' 自動ﾓｰﾄﾞ中/自動起動中取得
            If (g_intEQMode <> 3) And (fncGetAutoStartup() = False) Then
                ' 装置初期化要求
                g_typWriteReq.blnEqInitReq = True
                intRet% = fncWriteOpLog("Equipment initialization", _
                                      "Equipment initialization", _
                                      "It executed equipment initialization.", _
                                       "It executed equipment initialization.", _
                                      "0", GetCurrentLoginUserName$, intNowBilingalFlag%)



            End If
            
        Case eTBR_Auto                      ' Auto
            ' 自動起動可取得
            If (fncGetAutoOK() = True) Then
                ' 自動起動要求
                g_typWriteReq.blnAutoRunReq = True
                intRet% = fncWriteOpLog("Automatic start-up", _
                                      "Automatic start-up", _
                                      "It executed automatic start-up.", _
                                      "It executed automatic start-up.", _
                                      "0", GetCurrentLoginUserName$, intNowBilingalFlag%)




            End If
        
        ' Ins. 2015/11/18 by Y.Tanabe ***>
        Case eTBR_Stop                      ' Stop
            If fncGetAutoStartup Then
                g_typWriteReq.blnHostStopReq = True
                intRet% = fncWriteOpLog("Stop select", _
                                      "Stop select", _
                                      "It ececuted Stop operation.", _
                                      "It ececuted Stop operation.", _
                                      "0", GetCurrentLoginUserName$, intNowBilingalFlag%)



            End If
        ' <***
                        
        Case eTBR_CarrierIDInput            'Carrier ID入力
            Call .ExecuteSubWindow(eCarrierIDInput, True)
            
        Case eTBR_LotRestart                ' Lot Restart
            If fncGetEqPaused() Then
                ' Resume要求
                g_typWriteReq.blnHostResumeReq = True
                intRet% = fncWriteOpLog("Resume select", _
                                      "Resume select", _
                                      "It ececuted Resume operation.", _
                                       "It ececuted Resume operation.", _
                                      "0", GetCurrentLoginUserName$, intNowBilingalFlag%)




                ' <***
            End If
            
        ' Ins. 2015/11/18 by Y.Tanabe ***>
        Case eTBR_Pause
            If fncEnableEqPause() Then
                g_typWriteReq.blnHostPauseReq = True
                intRet% = fncWriteOpLog("Pause select", _
                                      "Pause select", _
                                      "It ececuted Pause operation.", _
                                      "It ececuted Pause operation.", _
                                      "0", GetCurrentLoginUserName$, intNowBilingalFlag%)



            End If
        ' <***
        
        Case eTBR_LotCancel                 ' Lot Cancel
            ' 再起動可取得
            If (fncGetRestartOK() = True) Then
                ' 着工ｷｬﾝｾﾙ要求
                g_typWriteReq.blnStart3Req = True
                intRet% = fncWriteOpLog("LotCancel select", _
                                      "LotCancel select", _
                                      "It executed LotCancel operation.", _
                                     "It executed LotCancel operation.", _
                                      "0", GetCurrentLoginUserName$, intNowBilingalFlag%)
                                      
            End If
        
        Case eTBR_DataMentenance            ' Data Maintenance
            ' ﾒﾝﾃﾅﾝｽﾓｰﾄﾞ中/手動ﾓｰﾄﾞ中
            If (g_intEQMode = 1) Or (g_intEQMode = 2) Then
                Call .ExecuteSubWindow(eDataMainte, True)
            End If
            
        Case eTBR_ObjectView                ' Object View
            Call .ExecuteSubWindow(eObjectView&, True)

        Case eTBR_Alarms                    ' Alarms
            Call .ExecuteSubWindow(eAlarms, True)
        
        Case eTBR_SignalTower               ' SignalTower
            Call .ExecuteSubWindow(eSignalTower, True)
        
        Case eTBR_StepMonitor               ' SignalTower
            Call .ExecuteSubWindow(eStepMonitor, True)
        
        Case eTBR_ManualOperation           ' ManualOperation
            If fncEnableManualOperation() Then
            ' <***
                Call .ExecuteSubWindow(eManualOperation, True)
            End If
        Case eTBR_OHTMonitor                ' OHT Monitor
            Call .ExecuteSubWindow(eOHTMonitor, True)
            
        Case eTBR_RFIDInfo        ' RFIDマニュアル操作画面表示要求
            Call .ExecuteSubWindow(eRFIDControlOperation, True)
        
        Case eTBR_Parameter             ' Mode Paramater
            Call .ExecuteSubWindow(eParameter, True)
        
        Case eTBR_LotStart               ' BarcodeRead
            Call .ExecuteSubWindow(eBarcodeRead, True)
        
        Case eTBR_ModeChange                ' Mode Change
            Call .ExecuteSubWindow(eModeChange, True)
        
        Case eTBR_InLineMode                ' In-Line Mode
            Call .ExecuteSubWindow(enumAccountNo.eInlineMode, True)

        Case eTBR_RecipeEditor              ' Recipe Editor
            Call .ExecuteSubWindow(eRecipeEditor, True)

        Case eTBR_DataBaseUtility
            Call .ExecuteSubWindow(eHistoryUtility, True)

        Case eTBR_HostRealMessageList       ' Real Message List
            Call .ExecuteSubWindow(eHostRealMesList, True)
        
        Case eTBR_HostTerminalViewer        ' Terminal Viewer
            Call .ExecuteSubWindow(eHostTerminalView, True)
        
        Case eTBR_HostTerminalRequest       ' Terminal Request
            Call .ExecuteSubWindow(eHostTerminalReq, True)
        '
        Case eTBR_ModeChange                ' Mode Change
            Call .ExecuteSubWindow(eModeChange, True)
        
        Case eTBR_HostLoopback
            Call .ExecuteSubWindow(eHostDiagSend, True)
            
        Case eTBR_HostEventList             ' Event List
            Call .ExecuteSubWindow(eHostEventEnable, True)
            
        Case eTBR_HostEventEnable           ' Event Enable
            Call .ExecuteSubWindow(eHostCEIDEnable, True)
        
        Case eTBR_HostAlarmEventEnable      ' Alarm Event Enalble
            Call .ExecuteSubWindow(eHostAlarmEnable, True)
        
        Case eTBR_HostOPCall                ' OPerator Call
            Call .ExecuteSubWindow(eHostOPCall, True)
        
        Case eTBR_ABOUT                     ' About
            Call .mnuAbout_Click(1)
            
        Case eTBR_SYSPARAMENU
            Call .ExecuteSubWindow(eSysPara, True)

        End Select
        
    End With

    ' サブメニューを終了させる
    If SelectToolFunction <> -1 Then
        Call subFormExit
    End If

End Sub
' ------------------------------------------------------------------

Private Sub subFormExit()
    ' フォームを消す
    SelectToolFunction = -1
    Me.Hide
    Unload Me
End Sub
' ------------------------------------------------------------------

' ESCキーを押したときはフォームを閉じる
Private Sub cmdCommand_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii% = vbKeyEscape Then
        ' フォームを消す
        Call subFormExit
    End If
End Sub
' ------------------------------------------------------------------

Private Sub Form_Click()
    ' フォームを消す
    Call subFormExit
End Sub
' ------------------------------------------------------------------

Private Sub imgSub_Click()
    ' フォームを消す
    Call subFormExit
End Sub
' ------------------------------------------------------------------

Private Sub Form_Deactivate()
    ' フォームを消す
    Call subFormExit
End Sub

Private Sub Form_Load()

    Dim intButtonCount      As Integer
    Dim lngArrayIndex()     As Long
    Dim strArrayTag()       As String

    ReDim lngArrayIndex&(0)
    ReDim strArrayTag$(0)

    ' 表示メニュー初期化
    Call subSetMenuItem(lngArrayIndex&())

    ' フォーム初期化
    Call InitFormSet(lngArrayIndex&())

End Sub

' 表示ボタンを整える
Private Sub InitFormSet(ByRef lngArrayIndex() As Long)

    Dim intMax          As Integer
    Dim intLp1          As Integer
    Dim intVCount       As Integer
    Dim intHCount       As Integer
    Dim strName         As String
    Dim clsAccount      As CAccount

    ' ボタンのデータ代入
    cmdCommand(0).Picture = LoadPicture(ToolBerBmpData(lngArrayIndex&(0)).strFilename)
    cmdCommand(0).Caption = ToolBerBmpData(lngArrayIndex&(0)).strKey$
    cmdCommand(0).ToolTipText = ToolBerBmpData(lngArrayIndex&(0)).strText$
    cmdCommand(0).Tag = lngArrayIndex&(0)
    cmdCommand(0).Font.Name = MDEF_MENU_FONTNAME$
    cmdCommand(0).Font.Size = MDEF_MENU_FONTSIZE%

    For intLp1% = 1 To (intButtonCount% - 1)
        ' ボタンをロード
        Load cmdCommand(intLp1%)
        ' ボタンのデータを代入

        ' 縦のボタンのカウント
        intVCount% = intVCount% + 1
        If intVCount% >= DEF_BOTTOM_VERTICAL_COUNT% Then
            intVCount% = 0
            ' 横のボタンのカウント
            intHCount% = intHCount% + 1
        End If
        cmdCommand(intLp1%).Picture = LoadPicture(ToolBerBmpData(lngArrayIndex&(intLp1%)).strFilename)
        cmdCommand(intLp1%).Top = cmdCommand(0).Top + cmdCommand(0).Height * intVCount%
        cmdCommand(intLp1%).Left = cmdCommand(0).Width * intHCount%
        cmdCommand(intLp1%).Caption = ToolBerBmpData(lngArrayIndex&(intLp1%)).strKey$
        cmdCommand(intLp1%).ToolTipText = ToolBerBmpData(lngArrayIndex&(intLp1%)).strText$
        cmdCommand(intLp1%).Visible = True
        cmdCommand(intLp1%).Tag = lngArrayIndex&(intLp1%)
        cmdCommand(intLp1%).Font.Name = MDEF_MENU_FONTNAME$
        cmdCommand(intLp1%).Font.Size = MDEF_MENU_FONTSIZE%

    Next intLp1%

    ' ログイン中はログインアイコンを使用不可にする
    If SelectToolFunction = eTBR_SYSTEMMENU Then
    
        If frmMonitorMain.IsViewLoginForm Then
            ' ログインフォームが表示中は選択不可とする
            cmdCommand(cmdCommand.UBound - 1).Enabled = False
            cmdCommand(cmdCommand.UBound - 0).Enabled = False
            
        Else
            Set clsAccount = New CAccount
            Call GetCurrentLoginAccount(clsAccount)     ' 現在アカウントの取得
    
            If Len(clsAccount.Name) > 0 Then
                ' ログイン中
                cmdCommand(cmdCommand.UBound - 1).Enabled = False
                cmdCommand(cmdCommand.UBound - 0).Enabled = True
            Else
                ' ログインしていない
                cmdCommand(cmdCommand.UBound - 1).Enabled = True
                cmdCommand(cmdCommand.UBound - 0).Enabled = False
                
            End If
            Set clsAccount = Nothing
        
        End If
        
        If (g_intEQMode = 3) Or (fncGetAutoStartup() = True) Then
            cmdCommand(cmdCommand.UBound - 2).Enabled = False
        Else
            cmdCommand(cmdCommand.UBound - 2).Enabled = True
        End If
        
    ElseIf SelectToolFunction = eTBR_PROCESSMENU Then
    
        ' Rep. 2015/11/18 by Y.Tanabe ***>
        '' 0: EQ Init
        '' 1: Auto
        '' 2: Carrier ID Input
        '' 3: Lot Start
        '' 4: Lot Restart
        '' 5: Lot Cancel
        '' 6: DataMaintnance
        '' 7: Object
        
        ' 0: EQ Init
        ' 1: Auto
        ' 2: Stop
        ' 3: Carrier ID Input
        ' 4: Lot Start
        ' 5: Resume
        ' 6: Pause
        ' 7: Lot Cancel
        ' 8: DataMaintnance
        ' 9: Object
        ' <***
    
        strName$ = GetCurrentLoginUserName$
        ' 自動ﾓｰﾄﾞ中/自動起動中取得
        If (g_intEQMode <> 3) And (fncGetAutoStartup() = False) And (strName$ <> "") Then
            cmdCommand(0).Enabled = True
        Else
            cmdCommand(0).Enabled = False
        End If
        ' 自動起動可取得
        If (fncGetAutoOK() = True) And (strName$ <> "") Then
            cmdCommand(1).Enabled = True
        Else
            cmdCommand(1).Enabled = False
        End If
        
        ' Ins. 2015/11/18 by Y.Tanabe ***>
        ' Stop
        If fncGetAutoStartup() Then
            cmdCommand(2).Enabled = True
        Else
            cmdCommand(2).Enabled = False
        End If
        ' <***
        
        ' Ins. 2015/11/18 by Y.Tanabe ***> RFIDを使用しない時、有効にする
        cmdCommand(3).Enabled = False    ' Carrier ID Input
        intMax% = g_typSystemParam.typWaferMax.intPortCount%
        For intLp1% = 1 To intMax%
            If Get_RFIDState(intLp1%) = E_RFIDState.Unuse Then
                cmdCommand(3).Enabled = True    ' Carrier ID Input
                Exit For
            End If
        Next intLp1%
        ' <***
        
        ' Rep. 2015/11/18 by Y.Tanabe ***>
        'If g_blnDataLink = True Then
        '    cmdCommand(3).Enabled = True
        'Else
        '    cmdCommand(3).Enabled = False
        'End If
        '
        '' 再起動可取得
        'If (fncGetRestartOK() = True) And (strName$ <> "") Then
        '    cmdCommand(4).Enabled = True
        '    cmdCommand(5).Enabled = True
        'Else
        '    cmdCommand(4).Enabled = False
        '    cmdCommand(5).Enabled = False
        'End If
        '' ﾒﾝﾃﾅﾝｽﾓｰﾄﾞ中/手動ﾓｰﾄﾞ中
        'If (g_intEQMode = 1) Or (g_intEQMode = 2) Then
        '    cmdCommand(6).Enabled = True
        'Else
        '    cmdCommand(6).Enabled = False
        'End If
        
        ' Lot Start
        If g_blnDataLink = True Then
            cmdCommand(4).Enabled = True
        Else
            cmdCommand(4).Enabled = False
        End If
        
        If fncGetEqPaused() And (strName$ <> "") Then
            cmdCommand(5).Enabled = True
        Else
            cmdCommand(5).Enabled = False
        End If
        
        ' 一時停止可能
        ' Rep. 2015/12/01 by Y.Tanabe ***>
        'If IsProcessStart() And (strName$ <> "") Then
        If fncEnableEqPause() And (strName$ <> "") Then
        ' <***
            cmdCommand(6).Enabled = True
        Else
            cmdCommand(6).Enabled = False
        End If
                
        ' 再起動可取得
        If (fncGetRestartOK() = True) And (strName$ <> "") Then
            cmdCommand(7).Enabled = True
        Else
            cmdCommand(7).Enabled = False
        End If
                
        '
        ' ﾒﾝﾃﾅﾝｽﾓｰﾄﾞ中/手動ﾓｰﾄﾞ中
        If (g_intEQMode = 1) Or (g_intEQMode = 2) Then
            cmdCommand(8).Enabled = True
        Else
            cmdCommand(8).Enabled = False  'steven bypass setting True for test 20180116
        End If
        ' <***

    ElseIf SelectToolFunction = eTBR_EQLISTMENU Then
        ' ﾒﾝﾃﾅﾝｽﾓｰﾄﾞ中/手動ﾓｰﾄﾞ中
        If (g_intEQMode = 1) Or (g_intEQMode = 2) Then
            ' Ins. 2015/12/02 by Y.Tanabe **>
            'cmdCommand(0).Enabled = True
            ' <***
'            cmdCommand(5).Enabled = True    ' RFID 'allen 20200206
        Else
            ' Del. 2015/12/02 by Y.Tanabe ***>
            'cmdCommand(0).Enabled = False
            ' <***
'            cmdCommand(5).Enabled = False   ' RFID
        End If
        
        ' Ins. 2015/12/02 by Y.Tanabe ***>
        ' ManualOperation画面のボタン操作有効/無効
        cmdCommand(0).Enabled = fncEnableManualOperation()
        ' <***

    End If

    ' フォームの高さを設定
    If intButtonCount% < DEF_BOTTOM_VERTICAL_COUNT% Then
        Me.Height = cmdCommand(intButtonCount% - 1).Top + cmdCommand(intLp1% - 1).Height + 0
        Me.Height = cmdCommand(intButtonCount% - 1).Top + cmdCommand(intLp1% - 1).Height + (Me.Height - Me.ScaleHeight)
    Else
        Me.Height = cmdCommand(DEF_BOTTOM_VERTICAL_COUNT% - 1).Top + cmdCommand(DEF_BOTTOM_VERTICAL_COUNT% - 1).Height + 0
        Me.Height = cmdCommand(DEF_BOTTOM_VERTICAL_COUNT% - 1).Top + cmdCommand(DEF_BOTTOM_VERTICAL_COUNT% - 1).Height + (Me.Height - Me.ScaleHeight)
    End If

    ' フォームの幅を設定
    Me.Width = cmdCommand(0).Width * (intHCount% + 1)

    With lblCaption
        .Caption = ToolBerBmpData(SelectToolFunction).strKey$
        .Top = 60
        .Left = 0
        .Width = Me.Width
        .Font.Bold = True
        .Font.Size = 9
    End With

End Sub
' ------------------------------------------------------------------

' 該当のメニューを決める
Private Sub subSetMenuItem(ByRef lngArrayIndex() As Long)

    Dim intIndexNum     As Integer
    Dim blnDebug        As Boolean

    intButtonCount% = 0

    With g_typSystemParam.typFunction

    Me.Tag = eFRM_SYSTEMSUBMENU

    Select Case SelectToolFunction

    ' EXIT MENU
    Case eTBR_ExitMain
        ' ツールバーのボタン割り当て
        intButtonCount% = 1
        ReDim lngArrayIndex&(intButtonCount% - 1)

        lngArrayIndex&(0) = eTBR_ExitMain&

    ' PROCESS MENU
    Case eTBR_PROCESSMENU
        ' ツールバーのボタン割り当て
        ' Rep. 2015/11/18 by Y.Tanabe **>
        'intButtonCount% = 8
        intButtonCount% = 10
        ' <***
        ReDim lngArrayIndex&(intButtonCount% - 1)

        lngArrayIndex&(intIndexNum) = eTBR_EQInit
        intIndexNum = intIndexNum + 1       ' EQ Init
        lngArrayIndex&(intIndexNum) = eTBR_Auto
        intIndexNum = intIndexNum + 1       ' Auto
        ' Ins. 2015/11/18 by Y.Tanabe ***>
        lngArrayIndex&(intIndexNum) = eTBR_Stop
        intIndexNum = intIndexNum + 1       ' Stop
        ' <***
        lngArrayIndex&(intIndexNum) = eTBR_CarrierIDInput
        intIndexNum = intIndexNum + 1       ' Carrier ID入力
        lngArrayIndex&(intIndexNum) = eTBR_LotStart
        intIndexNum = intIndexNum + 1       ' Lot Start
        lngArrayIndex&(intIndexNum) = eTBR_LotRestart
        intIndexNum = intIndexNum + 1       ' Lot Restart
        ' Ins. 2015/11/18 by Y.Tanabe ***>
        lngArrayIndex&(intIndexNum) = eTBR_Pause
        intIndexNum = intIndexNum + 1       ' Pause
        ' <***
        lngArrayIndex&(intIndexNum) = eTBR_LotCancel
        intIndexNum = intIndexNum + 1       ' Lot Cancel
        lngArrayIndex&(intIndexNum) = eTBR_DataMentenance
        intIndexNum = intIndexNum + 1       ' Data Maintenance
        lngArrayIndex&(intIndexNum) = eTBR_ObjectView
        intIndexNum = intIndexNum + 1       ' Object
        
    ' EQLIST MENU
    Case eTBR_EQLISTMENU
        ' ツールバーのボタン割り当て
        If g_typSystemParam.typFunction.intRFIDSupport% <> 0 Then
            If g_typSystemParam.typFunction.intOHTSupport% <> 0 Then
                intButtonCount% = 6
            Else
                intButtonCount% = 5
            End If
        Else
            If g_typSystemParam.typFunction.intOHTSupport% <> 0 Then
                intButtonCount% = 5
            Else
                intButtonCount% = 4
            End If
        End If
        ReDim lngArrayIndex&(intButtonCount% - 1)
        intIndexNum = 0
        lngArrayIndex&(intIndexNum) = eTBR_ManualOperation
        intIndexNum = intIndexNum + 1       ' ManualOperation
        lngArrayIndex&(intIndexNum) = eTBR_Parameter
        intIndexNum = intIndexNum + 1       ' Paramater
        lngArrayIndex&(intIndexNum) = eTBR_SignalTower
        intIndexNum = intIndexNum + 1       ' SignalTower
        lngArrayIndex&(intIndexNum) = eTBR_StepMonitor
        intIndexNum = intIndexNum + 1       ' StepMonitor
        If g_typSystemParam.typFunction.intOHTSupport% <> 0 Then
            lngArrayIndex&(intIndexNum) = eTBR_OHTMonitor
            intIndexNum = intIndexNum + 1       ' OHT Monitor
        End If
        If g_typSystemParam.typFunction.intRFIDSupport% <> 0 Then
            lngArrayIndex&(intIndexNum) = eTBR_RFIDInfo
            intIndexNum = intIndexNum + 1       ' RFID
        End If

    ' RECIPE MENU
    Case eTBR_RECIPEMENU
        ' ツールバーのボタン割り当て
        intButtonCount% = 1
        ReDim lngArrayIndex&(intButtonCount% - 1)

        intIndexNum = 0
        lngArrayIndex&(intIndexNum) = eTBR_RecipeEditor
        intIndexNum = intIndexNum + 1       ' Recipe Editor

    ' DATABASE MENU
    Case eTBR_DATABASEMENU
        ' ツールバーのボタン割り当て
        intButtonCount% = 1
        ReDim lngArrayIndex&(intButtonCount% - 1)

        lngArrayIndex&(0) = eTBR_DataBaseUtility

    ' SYSTEM MENU
    Case eTBR_SYSTEMMENU
        ' ツールバーのボタン割り当て
        intButtonCount% = 8
        If g_typSystemParam.typFunction.intPasswordEditSupport% = 0 Then
            intButtonCount% = intButtonCount% - 1
        End If
        If g_typSystemParam.typFunction.intAccountSupport% = 0 Then
            intButtonCount% = intButtonCount% - 1
        End If
        If g_typSystemParam.typFunction.intFunctionEditSupport% = 0 Then
            intButtonCount% = intButtonCount% - 1
        End If
        If g_typSystemParam.typFunction.intClockSettingSupport% = 0 Then
            intButtonCount% = intButtonCount% - 1
        End If
        ReDim lngArrayIndex&(intButtonCount% - 1)

        intIndexNum = 0
        If g_typSystemParam.typFunction.intAccountSupport% <> 0 Then
            lngArrayIndex&(intIndexNum) = eTBR_AccountEdit&
            intIndexNum = intIndexNum + 1
        End If
        If g_typSystemParam.typFunction.intClockSettingSupport% <> 0 Then
            lngArrayIndex&(intIndexNum) = eTBR_ClockSetting&
            intIndexNum = intIndexNum + 1
        End If
        
        lngArrayIndex&(intIndexNum) = eTBR_DataClear&
        intIndexNum = intIndexNum + 1
        lngArrayIndex&(intIndexNum) = eTBR_Test&
        intIndexNum = intIndexNum + 1
        lngArrayIndex&(intIndexNum) = eTBR_LogIn&
        intIndexNum = intIndexNum + 1
        lngArrayIndex&(intIndexNum) = eTBR_LogOut&

    ' ALARM MENU
    Case eTBR_Alarms
        ' ツールバーのボタン割り当て
        intButtonCount% = 1
        ReDim lngArrayIndex&(intButtonCount% - 1)

        intIndexNum = 0
        lngArrayIndex&(intIndexNum) = eTBR_Alarms
        intIndexNum = intIndexNum + 1       ' EQ Alarm Monitor
    
    ' SIGNAL TOWER
     Case eTBR_SignalTower
        ' ツールバーのボタン割り当て
        intButtonCount% = 1
        ReDim lngArrayIndex&(intButtonCount% - 1)

        intIndexNum = 0
        lngArrayIndex&(intIndexNum) = eTBR_SignalTower
        intIndexNum = intIndexNum + 1       ' Signal Tower

    ' Step Monitor
     Case eTBR_StepMonitor
        ' ツールバーのボタン割り当て
        intButtonCount% = 1
        ReDim lngArrayIndex&(intButtonCount% - 1)

        intIndexNum = 0
        lngArrayIndex&(intIndexNum) = eTBR_StepMonitor
        intIndexNum = intIndexNum + 1       ' Step Monitor

    ' Manual Operation
     Case eTBR_ManualOperation
        ' ツールバーのボタン割り当て
        intButtonCount% = 1
        ReDim lngArrayIndex&(intButtonCount% - 1)

        intIndexNum = 0
        lngArrayIndex&(intIndexNum) = eTBR_ManualOperation
        intIndexNum = intIndexNum + 1       ' Manual Operation

    ' OHT Monitor
     Case eTBR_OHTMonitor
        ' ツールバーのボタン割り当て
        intButtonCount% = 1
        ReDim lngArrayIndex&(intButtonCount% - 1)

        intIndexNum = 0
        lngArrayIndex&(intIndexNum) = eTBR_OHTMonitor
        intIndexNum = intIndexNum + 1       ' OHT Monitor
    
    ' Parameter Edit
     Case eTBR_Parameter
        ' ツールバーのボタン割り当て
        intButtonCount% = 1
        ReDim lngArrayIndex&(intButtonCount% - 1)

        intIndexNum = 0
        lngArrayIndex&(intIndexNum) = eTBR_Parameter
        intIndexNum = intIndexNum + 1       ' Parameter Edit
        
    ' Lot Start
    Case eTBR_LotStart
        ' ツールバーのボタン割り当て
        intButtonCount% = 1
        ReDim lngArrayIndex&(intButtonCount% - 1)

        intIndexNum = 0
        lngArrayIndex&(intIndexNum) = eTBR_BarcodeRead
        intIndexNum = intIndexNum + 1       ' BarcodeRead

    ' HOST MENU
    Case eTBR_HOSTMENU
        ' ツールバーのボタン割り当て
        intButtonCount% = 10
        ReDim lngArrayIndex&(intButtonCount% - 1)
        
        lngArrayIndex&(0) = eTBR_ModeChange             ' Mode Change
        lngArrayIndex&(1) = eTBR_HostRealMessageList    ' Real Message List
        lngArrayIndex&(2) = eTBR_HostEventList          ' Event List
        lngArrayIndex&(3) = eTBR_HostEventEnable        ' Event Enable
        lngArrayIndex&(4) = eTBR_HostAlarmEventEnable   ' Alarm Event Enalble
        lngArrayIndex&(5) = eTBR_HostTerminalRequest    ' Terminal Request
        lngArrayIndex&(6) = eTBR_HostTerminalViewer     ' Terminal Viewer
        lngArrayIndex&(7) = eTBR_HostLoopback           ' Loopback
        lngArrayIndex&(8) = eTBR_HostOPCall             ' Operator Call
        lngArrayIndex&(9) = eTBR_HostParameterSetting   ' Parameter Setting

    ' ABOUT MENU
    Case eTBR_ABOUTMENU
        ' ツールバーのボタン割り当て
        If Not blnDebug Then
            intButtonCount% = 1
            ReDim lngArrayIndex&(intButtonCount% - 1)

            lngArrayIndex&(0) = eTBR_ABOUT       ' About
        Else
            intButtonCount% = 1
            ReDim lngArrayIndex&(intButtonCount% - 1)

            lngArrayIndex&(0) = eTBR_ABOUT       ' About
        End If

    Case eTBR_SYSPARAMENU
        ' ツールバーのボタン割り当て
        intButtonCount% = 1
        ReDim lngArrayIndex&(intButtonCount% - 1)

        intIndexNum = 0
        lngArrayIndex&(intIndexNum) = eTBR_SYSPARAMENU
        
    Case Else

    End Select
    End With

End Sub
' ------------------------------------------------------------------

Private Sub lblCaption_Click()

    ' フォームを消す
    Call subFormExit

End Sub
' ------------------------------------------------------------------

Public Function fncGetButtonCount() As Integer

    fncGetButtonCount% = intButtonCount%

End Function
' ------------------------------------------------------------------

Public Sub subExecCommand()

    Call cmdcommand_Click(0)

End Sub
' ------------------------------------------------------------------
