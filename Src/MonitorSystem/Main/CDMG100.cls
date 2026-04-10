VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CDMG100"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Private Declare Function FuncCreateDll Lib "remoteLib.dll" () As Long
Private Declare Function FuncInit Lib "remoteLib.dll" (ByVal objptr As Long, ByVal cpIPAddress As String) As Integer
Private Declare Sub FuncDestroyDll Lib "remoteLib.dll" (ByVal objptr As Long)
Private Declare Function FuncLoadConfig Lib "remoteLib.dll" (ByVal objptr As Long, ByVal strFilename As String) As Integer
Private Declare Function FuncGetResult Lib "remoteLib.dll" (ByVal objptr As Long, ByVal strReadID As String, ByVal nMaxLen As Long, ByRef bReadSuccessful As Integer) As Integer
Private Declare Function FuncProcessGetImage Lib "remoteLib.dll" (ByVal objptr As Long, ByVal strFilename As String) As Integer
Private Declare Function FuncProcessRead Lib "remoteLib.dll" (ByVal objptr As Long) As Integer
Private Declare Function FuncGetLastError Lib "remoteLib.dll" (ByVal objptr As Long) As Integer
Private Declare Function FuncGetErrorDescription Lib "remoteLib.dll" (ByVal objptr As Long, ByVal intErrorNo As Long, ByVal strText As String, ByVal intTextLength As Long) As Integer
Private Declare Function FuncLiveGetImage Lib "remoteLib.dll" (ByVal objptr As Long, ByVal strFilename As String, ByVal intChannel As Integer, ByVal intIntensity As Integer, ByVal intColor As Integer) As Integer
Private Declare Function FuncLiveRead Lib "remoteLib.dll" (ByVal objptr As Long) As Integer
Private Declare Function FuncSwitchOverlay Lib "remoteLib.dll" (ByVal objptr As Long, ByVal bOnOff As Integer) As Integer

' function error handling
Private Enum enumFunction
    eInvObj = -1    ' invalid object argument
    eError = 0      ' error occured
    eNoError = 1    ' no error
End Enum

Private m_ptr       As Long
Private m_qrcode    As String
Private m_errstr    As String
Private m_errno     As Long
Private m_func      As String

Public Property Get ErrStr() As String

    ErrStr = m_errstr

End Property

Public Property Get QRcode() As String

    QRcode = m_qrcode

End Property

Public Property Get ErrNo() As Long
    
    ErrNo = m_errno

End Property

Public Property Get Func() As String
    
    Func = m_func

End Property

Public Function CreateDll() As Boolean

    Dim blnRet As Boolean

    m_func = "CreateDll"
    blnRet = False
    m_ptr = FuncCreateDll
    If m_ptr = 0 Then
        blnRet = True
    End If
    CreateDll = blnRet

End Function

Public Sub DestroyDll()

    FuncDestroyDll (m_ptr)
    m_ptr = 0

End Sub

Public Function Init(ByVal strIpAddress As String) As Boolean

    Dim blnRet      As Boolean
    Dim intRetval   As Integer

    m_func = "Init"
    blnRet = False
    intRetval = FuncInit(m_ptr, strIpAddress)
    If intRetval <> enumFunction.eNoError Then
        setLocalError
        blnRet = True
    End If
    Init = blnRet

End Function

Public Function LoadConfig(strFilename As String) As Boolean

    Dim blnRet      As Boolean
    Dim intRetval   As Integer

    m_func = "LoadConfig"
    blnRet = False
    intRetval = FuncLoadConfig(m_ptr, strFilename)
    If intRetval <> enumFunction.eNoError Then
        setLocalError
        blnRet = True
    End If
    LoadConfig = blnRet

End Function

Public Function LiveRead() As Boolean

    Dim blnRet      As Boolean
    Dim intRetval   As Integer

    m_func = "LiveRead"
    blnRet = False
    intRetval = FuncLiveRead(m_ptr)
    If intRetval <> enumFunction.eNoError Then
        setLocalError
        blnRet = True
    End If
    LiveRead = blnRet

End Function

Public Function ProcessRead() As Boolean

    Dim blnRet      As Boolean
    Dim intRetval   As Integer

    m_func = "ProcessRead"
    blnRet = False
    intRetval = FuncProcessRead(m_ptr)
    If intRetval <> enumFunction.eNoError Then
        setLocalError
        blnRet = True
    End If
    ProcessRead = blnRet

End Function

Public Function ProcessGetImage(ByVal strFilename As String) As Boolean

    Dim blnRet      As Boolean
    Dim intRetval   As Integer

    m_func = "ProcessGetImage"
    blnRet = False
    intRetval = FuncProcessGetImage(m_ptr, strFilename)
    If intRetval <> enumFunction.eNoError Then
        setLocalError
        blnRet = True
    End If
    ProcessGetImage = blnRet

End Function

Public Function SwitchOverlay(ByVal intOnOff As Integer) As Boolean

    Dim blnRet      As Boolean
    Dim intRetval   As Integer

    m_func = "SwitchOverlay"
    blnRet = False
    intRetval = FuncSwitchOverlay(m_ptr, intOnOff)
    If intRetval <> enumFunction.eNoError Then
        setLocalError
        blnRet = True
    End If
    SwitchOverlay = blnRet

End Function

Public Function GetQRCode() As Boolean

    Dim blnRet          As Boolean
    Dim intRetval       As Integer
    Dim intSuccess      As Integer
    Dim intCnt          As Integer
    Dim strQRCode       As String

    m_func = "GetQRCode"
    blnRet = False
    strQRCode = Space(255)
    intRetval = FuncGetResult(m_ptr, strQRCode, 255, intSuccess)
    If intRetval <> enumFunction.eNoError Then
        setLocalError
        blnRet = True
    Else
        If intSuccess <> 0 Then
            strQRCode = Trim(strQRCode)
            ' å„ÇÎÇ©ÇÁ Chr(0) ÇçÌÇ¡ÇƒÇ¢Ç≠
            Do
                If Right(strQRCode, 1) <> Chr(0) Then Exit Do
                strQRCode = Left(strQRCode, Len(strQRCode) - 1)
            Loop
            m_qrcode = strQRCode
        Else
            blnRet = True
        End If
    End If
    GetQRCode = blnRet

End Function

Private Function setLocalError() As Boolean

    Dim blnRet      As Boolean
    Dim strErrtxt   As String
    Dim intRetval   As Integer

    m_func = "setLocalError"
    blnRet = False
    strErrtxt = Space(255)
    m_errno = FuncGetLastError(m_ptr)
    intRetval = FuncGetErrorDescription(m_ptr, m_errno, strErrtxt, 127)
    If intRetval <> enumFunction.eNoError Then
        blnRet = True
    Else
        m_errstr = Trim(strErrtxt)
    End If
    setLocalError = blnRet

End Function
