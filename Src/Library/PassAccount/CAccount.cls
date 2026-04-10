VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CAccount"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
'=======================================================================
'
'               Line Control Monitor
'
'                   [ Account Info Control Class]
'
'                               First Revision  2000.05.03
'                                      Code-by  SoftIntel)K.Nakamura
'
'=======================================================================

Private Const PASSWORD_CONVERT_USE = False


Private m_Name          As String
Private m_Group         As String
Private m_Password      As String
Private m_UseFuncs()    As Integer
Private m_FuncListCount As Integer


Private Function IsFuncListNo(intNo As Integer) As Boolean
    IsFuncListNo = (intNo >= 1) And (intNo <= m_FuncListCount)
End Function

'ユーザー名の設定・取得
Public Property Let Name(strName As String)
    m_Name = strName
End Property
Public Property Get Name() As String
Attribute Name.VB_UserMemId = 0
    Name = m_Name
End Property

'グループの取得
Public Property Let Group(strGroup As String)
    m_Group = strGroup
End Property
Public Property Get Group() As String
    Group = m_Group
End Property

'パスワードの取得
Public Property Let Password(strPassword As String)
    m_Password = strPassword
End Property
Public Property Get Password() As String
    Password = m_Password
End Property


'使用可能機能リストへの追加
Public Sub AddUseFunction(intFuncNo As Integer)
    Dim intLp       As Integer
    
    If intFuncNo = 0 Then Exit Sub
    
    For intLp = 1 To m_FuncListCount
        If m_UseFuncs(intLp) = intFuncNo Then
            Exit Sub
        End If
    Next intLp
    
    m_FuncListCount = m_FuncListCount + 1
    ReDim Preserve m_UseFuncs(1 To m_FuncListCount)
    m_UseFuncs(m_FuncListCount) = intFuncNo
    
End Sub

'使用可能機能リストからの削除
Public Sub RemoveUseFunction(intFuncNo As Integer)
    Dim intLp       As Integer
    Dim intLp2      As Integer
    
    If intFuncNo <> 0 Then Exit Sub
    For intLp = 1 To m_FuncListCount
        If m_UseFuncs(intLp) = intFuncNo Then
            '発見 以降シフト処理
            For intLp2 = intLp + 1 To m_FuncListCount
                m_UseFuncs(intLp2 - 1) = m_UseFuncs(intLp2)
            Next intLp2
            m_FuncListCount = m_FuncListCount - 1
            ReDim Preserve m_UseFuncs(1 To m_FuncListCount)
            Exit For
        End If
    Next intLp

End Sub

'使用可能機能リストの初期化
Public Sub ClearUseFunction()

    m_FuncListCount = 0
    Erase m_UseFuncs
    
End Sub

'利用可能機能の数の取得
Public Property Get UseFunctionsCount() As Integer
    UseFunctionsCount = m_FuncListCount
End Property

'利用可能機能番号の取得
Public Property Get UseFunctions(intNo As Integer) As Integer
    If IsFuncListNo(intNo) Then
        UseFunctions = m_UseFuncs(intNo)
    End If
End Property

'初期化文字列の取得（これをファイルへかき出せばOK）
Public Property Get InitialString1() As String
    Dim strWk           As String
    
    If PASSWORD_CONVERT_USE Then
        strWk = m_Name & "," & m_Group & "," & vbEncodePassword(m_Password) & "," & "x"
    Else
        strWk = m_Name & "," & m_Group & "," & m_Password & "," & "x"
    End If
    InitialString1 = strWk
End Property

'初期化文字列の取得（これをファイルへかき出せばOK）
Public Property Get InitialString2() As String
    Dim intLp       As Integer
    Dim strWk       As String
    
    If m_FuncListCount > 0 Then
        strWk = Format$(m_UseFuncs(1))
        For intLp = 2 To m_FuncListCount
            strWk = strWk & "," & m_UseFuncs(intLp)
        Next intLp
    End If
    InitialString2 = strWk
End Property

'初期化文字列よりクラスの初期化
Public Function Initialize(strInitialString1 As String, strInitialString2 As String) As Integer

    Dim intWk           As Integer
    Dim strWk           As String
    Dim intRet          As Integer
    Dim intResult       As Integer
    Dim hToken          As Integer
    Dim hToken2         As Integer
    
    intRet = 0
    strWk = vbTrim$(strInitialString1)
    
    hToken = vbOpenToken(strWk)
    If hToken <> -1 Then
        'アカウント名称の取得
        intResult = vbReadToken(hToken, strWk, ",")
        strWk = vbTrim$(strWk)
        If Len(Trim$(strWk)) > 0 Then
            m_Name = strWk
        Else
            intRet = -1
        End If
        
        'グループ名の取得
        intResult = vbReadToken(hToken, strWk, ",")
        strWk = vbTrim$(strWk)
        m_Group = strWk
        
        'パスワードの取得
        intResult = vbReadToken(hToken, strWk, ",")
        strWk = vbTrim$(strWk)
        If Len(Trim$(strWk)) > 0 Then
            If PASSWORD_CONVERT_USE Then
                m_Password = vbDecodePassword(strWk)
            Else
                m_Password = strWk
            End If
        Else
            intRet = -1
        End If
        
        '機能リストの取得
        intResult = vbReadToken(hToken, strWk)
        strWk = vbTrim$(strWk)
        If strWk = "x" Then
            '別セクションへ記録済み
            strWk = strInitialString2
        End If
        
        '使用機能リスト展開
        hToken2 = vbOpenToken(strWk)
        If hToken2 <> -1 Then
            m_FuncListCount = 0
            Do
                intResult = vbReadToken(hToken2, strWk, ",")
                strWk = vbTrim$(strWk)
                If IsNumeric(strWk) Then
                    intWk = CInt(strWk)
                    If intWk > 0 Then
                        m_FuncListCount = m_FuncListCount + 1
                        ReDim Preserve m_UseFuncs(1 To m_FuncListCount)
                        m_UseFuncs(m_FuncListCount) = CInt(strWk)
                    End If
                End If
                If intResult = 0 Then Exit Do
            Loop
            intResult = vbCloseToken(hToken2)
        Else
            intRet = -1
        End If
    Else
        intRet = -1
    End If
    
    Initialize = intRet
        
End Function

Private Sub Class_Initialize()
    m_FuncListCount = 0
    m_Name = "NoNameUser"
    m_Group = "NoNameGroup"
    m_Password = ""
End Sub

Private Sub Class_Terminate()
    Erase m_UseFuncs
End Sub
