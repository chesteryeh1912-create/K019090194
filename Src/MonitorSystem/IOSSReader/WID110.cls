VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "WID110"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Private Declare Function FuncCreateDll Lib "wid110Lib.dll" () As Long
Private Declare Function FuncInit Lib "wid110Lib.dll" (ByVal objptr As Long, ByVal cpIPAddress As String) As Integer
Private Declare Sub FuncDestroyDll Lib "wid110Lib.dll" (ByVal objptr As Long)
Private Declare Function FuncLoadRecipes Lib "wid110Lib.dll" (ByVal objptr As Long, ByVal strPath As String, ByVal strFileName As String) As Integer
Private Declare Function FuncGetWaferId Lib "wid110Lib.dll" (ByVal objptr As Long, ByVal strReadID As String, ByVal nMaxLen As Long, ByRef bReadSuccessful As Integer) As Integer
Private Declare Function FuncProcessGetImage Lib "wid110Lib.dll" (ByVal objptr As Long, ByVal strFileName As String, ByVal intType As Integer) As Integer
Private Declare Function FuncProcessRead Lib "wid110Lib.dll" (ByVal objptr As Long) As Integer
Private Declare Function FuncGetLastError Lib "wid110Lib.dll" (ByVal objptr As Long) As Integer
Private Declare Function FuncGetErrorDescription Lib "wid110Lib.dll" (ByVal objptr As Long, ByVal intErrorNo As Long, ByVal strText As String, ByVal intTextLength As Long) As Integer
Private Declare Function FuncLiveGetImageRead Lib "wid110Lib.dll" (ByVal objptr As Long, ByVal strFileName As String, ByVal intChannel As Integer, ByVal intIntensity As Integer, ByVal intColor As Integer) As Integer
Private Declare Function FuncLiveGetImage Lib "wid110Lib.dll" (ByVal objptr As Long, ByVal strFileName As String, ByVal intChannel As Integer, ByVal intIntensity As Integer, ByVal intColor As Integer) As Integer
Private Declare Function FuncLiveRead Lib "wid110Lib.dll" (ByVal objptr As Long, ByVal strFileName As String, ByVal intChannel As Integer, ByVal intIntensity As Integer, ByVal intColor As Integer) As Integer

' function error handling
Private Enum enumFunction
    eInvObj = -1    ' invalid object argument
    eError = 0      ' error occured
    eNoError = 1    ' no error
End Enum

' parameter value for type of processing in ProcessGetImage()
Private Enum enumImage
    eBest = 0   ' retrieve the successful decoded image only or, in case of an No Read, the one with the highest contrast
    eAll        ' retrieve next subsequent image of a sequence
End Enum

Private m_ptr       As Long
Private m_ocrcode   As String
Private m_errstr    As String
Private m_errno     As Long
Private m_func      As String

Public Property Get ErrStr() As String

    ErrStr = m_errstr

End Property

Public Property Get OCRcode() As String

    OCRcode = m_ocrcode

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

Public Function LoadRecipes(ByVal strPath As String, ByVal strFileName As String) As Boolean

    Dim blnRet      As Boolean
    Dim intRetval   As Integer

    m_func = "LoadRecipes"
    blnRet = False
    intRetval = FuncLoadRecipes(m_ptr, strPath, strFileName)
'    intRetval = FuncLoadRecipesToSlot(m_ptr, strPath, strFilename,0)
    If intRetval <> enumFunction.eNoError Then
        setLocalError
        blnRet = True
    End If
    LoadRecipes = blnRet

End Function

Public Function LiveRead() As Boolean

    Dim blnRet      As Boolean
    Dim strNow      As String
    Dim strDt       As String
    Dim strFileName As String

    m_func = "LiveRead"
    blnRet = False
    strNow = Now()
    strDt = strDt & "_" & Format(strNow, "YYYYMMDDHHnnss")
    strFileName = "D:\Scientech\" & strDt & ".BMP"
'    If FuncLiveRead(m_ptr) <> enumFunction.eNoError Then
'    If FuncLiveGetImageRead(m_ptr, "D:\Test.Bmp", 2, 60, 0) <> enumFunction.eNoError Then
    If FuncLiveGetImage(m_ptr, strFileName, 2, 60, 0) <> enumFunction.eNoError Then
'    If FuncLiveRead(m_ptr, "D:\Test.Bmp", 2, 60, 0) <> enumFunction.eNoError Then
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

Public Function ProcessGetImage(ByVal strFileName As String) As Boolean

    Dim blnRet      As Boolean
    Dim intRetval   As Integer

    m_func = "ProcessGetImage"
    blnRet = False
    intRetval = FuncProcessGetImage(m_ptr, strFileName, enumImage.eAll)
    Debug.Print strFileName
    If intRetval <> enumFunction.eNoError Then
        setLocalError
        blnRet = True
    End If
    ProcessGetImage = blnRet

End Function

Public Function GetWaferCode() As Boolean

    Dim blnRet          As Boolean
    Dim intRetval       As Integer
    Dim intSuccess      As Integer
    Dim intCnt          As Integer
    Dim strWaferCode    As String

    m_func = "GetWaferCode"
    blnRet = False
    strWaferCode = Space(255)
    intRetval = FuncGetWaferId(m_ptr, strWaferCode, 40, intSuccess)
    If intRetval <> enumFunction.eNoError Then
        setLocalError
        blnRet = True
    Else
        If intSuccess <> 0 Then
            strWaferCode = Trim(strWaferCode)
            ' å„ÇÎÇ©ÇÁ Chr(0) Ç‹ÇΩÇÕ Chr(13) ÇçÌÇ¡ÇƒÇ¢Ç≠
            Do
                If Right(strWaferCode, 1) <> Chr(0) And Right(strWaferCode, 1) <> Chr(13) Then Exit Do
                strWaferCode = Left(strWaferCode, Len(strWaferCode) - 1)
            Loop
            m_ocrcode = strWaferCode
        Else
            blnRet = True
        End If
    End If
    GetWaferCode = blnRet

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
