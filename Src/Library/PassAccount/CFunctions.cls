VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CFunctions"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
'=======================================================================
'
'               Line Control Monitor for WindowsNT
'
'                   [ Function Info Collection Class]
'
'                               First Revision  2000.05.03
'                                      Code-by  SoftIntel)K.Nakamura
'
'=======================================================================

'================================================================
'       定数宣言
'================================================================
Private Const FUNCTION_LIST_KEY = "Function List"
Private Const FUNCTION_COUNT_NAME = "FunctionCount"
Private Const FUNCTION_LIST_NAME_FORMAT = "\F\u\n\c00"

'================================================================
'       変数宣言
'================================================================
Private m_intFuncCount      As Integer
Private m_intMaxFuctions    As Integer

Private intProcess          As Integer
Private m_strPath           As String
Private m_CFunctions()      As CFunction

'----------------------------------------------------------
'機能番号の正当性テスト 正当：True 不当:False
'----------------------------------------------------------
Private Function IsFuncNo(intFuncNo As Integer) As Boolean
    IsFuncNo = (intFuncNo >= 1) And (intFuncNo <= m_intFuncCount)
End Function

'----------------------------------------------------------
'機能数の取得
'----------------------------------------------------------
Public Property Get FunctionCount() As Integer
    FunctionCount = m_intFuncCount
End Property

'----------------------------------------------------------
'機能情報の取得
'----------------------------------------------------------
Public Function Item(intFuncNo As Integer) As CFunction
Attribute Item.VB_UserMemId = 0
    If IsFuncNo(intFuncNo) Then
        Set Item = m_CFunctions(intFuncNo)
    End If
End Function

'----------------------------------------------------------
'機能情報の取得
'----------------------------------------------------------
Public Function InitialFileLoad(strInitialFilePath As String) As Integer
    
    Dim intLp           As Integer
    Dim intRet          As Integer
    Dim strWk           As String
    
    m_strPath = strInitialFilePath
    intRet = 0
    '機能数の取得
    strWk = vbGetIniString$(FUNCTION_LIST_KEY _
                            , FUNCTION_COUNT_NAME _
                            , _
                            , m_strPath _
                            , ";")
    strWk = vbTrim$(strWk)
    If IsNumeric(strWk) Then
        m_intFuncCount = CInt(strWk)
        ReDim m_CFunctions(1 To m_intFuncCount)
    Else
        intRet = -1
    End If
    
    If intRet = 0 Then
        For intLp = 1 To m_intFuncCount
            strWk = vbGetIniString$(FUNCTION_LIST_KEY _
                                    , Format$(intLp, FUNCTION_LIST_NAME_FORMAT) _
                                    , _
                                    , m_strPath _
                                    , ";")
            Set m_CFunctions(intLp) = New CFunction
            Call m_CFunctions(intLp).Initialize(strWk)
        Next intLp
    End If
    
    InitialFileLoad = intRet
    
End Function

Private Sub Class_Initialize()
    m_intFuncCount = 0
    m_strPath = ""
    intProcess = 0
End Sub

Private Sub Class_Terminate()
    Dim intLp       As Integer
    
    For intLp = 1 To m_intFuncCount
        Set m_CFunctions(intLp) = Nothing
    Next intLp
End Sub
