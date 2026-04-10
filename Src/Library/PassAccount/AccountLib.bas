Attribute VB_Name = "AccountLib"
'============================================================================
'
'       ウェハー剥離装置
'
'           [ AccountLib ]
'
'           Account Library Module
'
'----------------------------------------------------------------------------
'
'                           First-Revision  2008/12/01
'
'============================================================================
Option Explicit

'////////////////////////////////////////////////////////////////////
'アカウント管理関連
'////////////////////////////////////////////////////////////////////
Public Enum enumAccountNo
    ' System Menu
    eAccountEditor = 10                 ' Account Editor
    ePasswordEditor = 20                ' Password Editor
    eFuncLevelEditor = 30               ' Function Level Editor
    eClockSetting = 40                  ' Clock Set
    eDataClear = 60                     ' Data clear
    eTest = 70                          ' Tset
    eMonirorExit = 100                  ' Monitor End Execute
    eTapeOnOff = 101                    ' Monitor End Execute

    ' Process Menu
    eLotStart = 105                     ' Lot Start Function
    eLotRestart = 110                   ' Lot Restart Function
    eLotCancel = 120                    ' Lot Cancel Function
    eDataMainte = 130                   ' Data Maintenance Function
    eEQInit = 140                       ' EQ Init Function
    eAuto = 150                         ' Auto Function
    eObjectView& = 180&                 ' ObjectView
    eCarrierIDInput& = 190&             ' Carrier ID Input Function
    eRFIDControlOperation& = 200&       ' RFID Control Operation

    ' Equipment List Menu
    eAlarms = 210                       ' Alarms Function
    eTeachingParamater = 220            ' Teaching Paramater Function
    eTimeParamater = 230                ' Time Paramater Function
    eModeParamater = 240                ' Mode Paramater Function
    eBarcodeRead = 250                  ' BarcodeRead Function
    eParameter = 260                    ' Parameter Edit Function(include Teaching,Mode,Timer)
    eSignalTower = 270                  ' SignalTower
    eStepMonitor = 280                  ' StepMonitor
    eManualOperation = 290              ' ManualOperation
    eOHTMonitor = 300                   ' OHT Monitor

    ' Recipe Menu
    eRecipeEditor = 410                 ' Recipe Edit Function

    ' Mode Menu
    eModeChange = 510                   ' Mode Change

    ' Host Parameter Menu
    eHostParaEditFunc = 610             ' HOST Parameter Edit Function
    eHostAlarmEnable = 620              ' HOST Alarm Enable Setting Function
    eHostCEIDEnable = 630               ' HOST CEID Enable Setting Function
    eHostEventEnable = 640              ' HOST Event List Edit Function
    eHostDiagSend = 650                 ' HOST Loopback Send
    eHostRealMesList = 660              ' HOST Real Message List
    eHostTerminalReq = 670              ' HOST Terminal Request
    eHostTerminalView = 680             ' HOST Terminal Viewer
    eHostOPCall& = 690&                 ' HOST Operator Call
    
    ' Others
    eHistoryUtility = 710               ' History Utility Function DBユーティリティ
    eInlineMode = 770                   ' In-Line Mode
    eSysPara = 810                      ' System Parameter
    
End Enum
Public Const DEF_ACCOUNT_FUNCTION_MAX   As Integer = 99
Public Const DEF_ACCOUNT_MAX           As Integer = 4
Public Const DEF_ACCOUNT_MAX2           As Integer = 3
Public Const DEF_MAKER_ACCOUNT          As Integer = 4

Public Const DEF_ACNAME_CHARNUM         As Integer = 20
Public Const DEF_ACGROUP_CHARNUM        As Integer = 8
Public Const DEF_ACPASSWORD_CHARNUM     As Integer = 16

Public Const DEF_SV_ACCOUNT             As String = "SuperUser"
Public Const DEF_SV_PASSWORD_FORMAT     As String = "yyyymmddhhnn"

Public Const DEF_ACCOUNT_INIFILE        As String = "Account.Ini"
Public Const DEF_ACCOUNT_DATFILE        As String = "Account.Dat"

Public Const DEF_ACCOUNT_LIST_KEY       As String = "Accounts"
Public Const DEF_ACCOUNT_COUNT_NAME     As String = "AccountCount"
Public Const DEF_ACCOUNT_LIST_NAME_FORMAT   As String = "\A\c\c\o\u\n\t00"

Public Const DEF_ACCOUNT_FUNCTION_KEY   As String = "Account bind Functions"
Public Const DEF_ACCOUNT_FUNC_NAME_FORMAT   As String = "\A\c\c\o\u\n\t00"

Public Const DEF_ACCOUNT_FUNCLIST_KEY   As String = "Function List"

Public Const DEF_ACCOUNT_SYSTEM_KEY     As String = "System"
Public Const DEF_ACCOUNT_CURUSER_NAME   As String = "CurrentUser"

Public Const DEF_ACCOUNT_LOGIN_KEY      As String = "LoginUsers"
Public Const DEF_ACCOUNT_FUNCTION_NAME  As String = "Function"

Private m_Accounts          As CAccounts        'アカウント情報
Private m_AcFunctions       As CFunctions       'アカウント機能リスト

Private m_strAcConfigPath   As String
Private m_strAcDataPath     As String

'初期化処理
Public Function AccountInfoInitialize(strConfigPath As String, strDataPath As String) As Integer

    Dim intResult       As Integer

    Set m_Accounts = New CAccounts
    Set m_AcFunctions = New CFunctions

    m_strAcConfigPath = strConfigPath
    m_strAcDataPath = strDataPath

    'アカウント情報の初期化
    intResult = m_Accounts.InitialFileLoad(m_strAcDataPath & DEF_ACCOUNT_DATFILE)
    'アカウント機能リストの初期化
    intResult = intResult Or m_AcFunctions.InitialFileLoad(m_strAcConfigPath & DEF_ACCOUNT_INIFILE)

    If intResult <> 0 Then
        AccountInfoInitialize = -1
    Else
        AccountInfoInitialize = 0
    End If

End Function

'終了処理
Public Sub AccountInfoTerminate()

    Set m_Accounts = Nothing
    Set m_AcFunctions = Nothing

End Sub

'アカウント情報クラスへのインスタンスの取得
Public Function GetAccountInfos() As CAccounts
    Set GetAccountInfos = m_Accounts
End Function

'アカウント機能リストクラスへのインスタンスの取得
Public Function GetAcFunctionInfos() As CFunctions
    Set GetAcFunctionInfos = m_AcFunctions
End Function

' Account認証が必要なメニューか調べる
Public Function fncCheckAccountEnable(intAcNumber As Integer) As Integer

    Dim intCounter          As Integer
    Dim clsAcFuncs          As CFunctions

    Set clsAcFuncs = GetAcFunctionInfos()

    fncCheckAccountEnable% = 0

    For intCounter% = 1 To clsAcFuncs.FunctionCount
        If m_AcFunctions(intCounter%).No% = intAcNumber% Then
            fncCheckAccountEnable% = 1
            Exit For
        End If
    Next intCounter%

End Function

'
Public Function vbFileExist(strPath As String, Optional lngAttrib As Long = vbNormal) As Boolean

    On Error GoTo Err_Rtn

    Dim fRet                As Boolean
    Dim strTruePath         As String
    Dim strWk               As String

    fRet = False
    ' フルパスを求める
    strTruePath = GetFullPath(strPath)

    If Right$(strTruePath, 1&) = "\" Then
        strTruePath = Left$(strTruePath, Len(strTruePath) - 1&)
    End If

    strWk = Dir$(strTruePath, lngAttrib)
    If LenB(strWk) > 0& Then
        If lngAttrib <> vbNormal Then
            If (GetAttr(strTruePath) And lngAttrib) <> 0 Then
                fRet = True
            End If
        Else
            fRet = True
        End If
    End If

Err_Ret:
    vbFileExist = fRet
    Exit Function

Err_Rtn:
    fRet = False
    Resume Err_Ret
    
End Function

