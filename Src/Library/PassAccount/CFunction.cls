VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CFunction"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
'=======================================================================
'
'               Line Control Monitor for WindowsNT
'
'                   [ Function Info Control Class]
'
'                               First Revision  2000.05.03
'                                      Code-by  SoftIntel)K.Nakamura
'
'=======================================================================

'================================================================
'       定数宣言
'================================================================
Private Const LANG_JP = "jp"
Private Const LANG_US = "us"

'================================================================
'       変数宣言
'================================================================
Private m_NameLength    As Integer
Private m_NoLength      As Integer
Private m_No            As Integer
Private m_NameJ         As String
Private m_NameE         As String
Private m_Language      As String

'----------------------------------------------------------
'機能番号の設定・取得
'----------------------------------------------------------
Public Property Get No() As Integer
    No = m_No
End Property

'----------------------------------------------------------
'機能名の設定・取得
'----------------------------------------------------------
Public Property Get Name() As String
Attribute Name.VB_UserMemId = 0
    Select Case m_Language
    Case LANG_JP:   Name = m_NameJ
    Case LANG_US:   Name = m_NameE
    Case Else:      Name = m_NameE
    End Select
End Property

'----------------------------------------------------------
'言語の設定・取得
'----------------------------------------------------------
Public Property Let Language(strLanguage As String)
    Dim strWk       As String
    
    strWk = StrConv(Trim$(strLanguage), vbLowerCase)
    Select Case strWk
    Case LANG_JP, LANG_US
        m_Language = strWk
    End Select
        
End Property
Public Property Get Language() As String
    Language = m_Language
End Property
'----------------------------------------------------------

Public Property Let NameLength(intLen As Integer)
    If intLen > 0 Then
        m_NameLength = intLen
    End If
End Property
Public Property Get NameLength() As Integer
    NameLength = m_NameLength
End Property
'----------------------------------------------------------

Public Property Let NoLength(intLen As Integer)
    If intLen > 0 Then
        m_NoLength = intLen
    End If
End Property
Public Property Get NoLength() As Integer
    NoLength = m_NoLength
End Property
'----------------------------------------------------------

Friend Property Get InitialString() As String

    Dim strWk       As String

    strWk = LengthLeft(Format$(m_No), m_NoLength) & "," _
            & LengthLeft(m_NameJ, m_NameLength) & "," _
            & LengthLeft(m_NameE, m_NameLength)
    InitialString = strWk

End Property

'----------------------------------------------------------
'初期化文字列による初期化
'----------------------------------------------------------
Friend Function Initialize(strInitialString As String) As Integer

    Dim intResult   As Integer
    Dim hToken      As Integer
    Dim intRet      As Integer
    Dim strWk       As String
    
    intRet = 0
    hToken = vbOpenToken(strInitialString)
    
    If hToken <> -1 Then
        
        '機能番号
        If intRet = 0 Then
            intResult = vbReadToken(hToken, strWk, ",")
            strWk = vbTrim$(strWk)
            If IsNumeric(strWk) Then
                m_No = CInt(strWk)
            Else
                intRet = -1
            End If
        End If
        
        '日本語名称
        If intRet = 0 Then
            intResult = vbReadToken(hToken, strWk, ",")
            strWk = vbTrim$(strWk)
            If Len(Trim$(strWk)) > 0 Then
                m_NameJ = strWk
            Else
                intRet = -1
            End If
        End If
        
        '英語名称
        If intRet = 0 Then
            intResult = vbReadToken(hToken, strWk, ",")
            strWk = vbTrim$(strWk)
            If Len(Trim$(strWk)) > 0 Then
                m_NameE = strWk
            Else
                intRet = -1
            End If
        End If
        intResult = vbCloseToken(hToken)
    End If
    
    Initialize = intRet

End Function

Private Sub Class_Initialize()
    m_No = 0
    m_NameJ = "未定義"
    m_NameE = "Non defined"
    m_Language = LANG_US
    m_NoLength = 7
    m_NameLength = 40
End Sub
