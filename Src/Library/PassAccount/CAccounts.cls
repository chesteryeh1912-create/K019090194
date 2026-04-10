VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CAccounts"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
'=======================================================================
'
'               Line Control Monitor
'
'                   [ Account Info Collection Class]
'
'                               First Revision  2000.05.03
'                                      Code-by  SoftIntel)K.Nakamura
'
'=======================================================================

Private Const ACCOUNT_LIST_KEY              As String = "Accounts"
Private Const ACCOUNT_LIST_COUNT_NAME       As String = "AccountCount"
Private Const ACCOUNT_LIST_NAME_FORMAT      As String = "\A\c\c\o\u\n\t00"
Private Const ACCOUNT_FUNCTION_KEY          As String = "Account bind Functions"
Private Const ACCOUNT_FUNCTION_NAME_FORMAT  As String = "\A\c\c\o\u\n\t00"

Private m_colAccounts           As Collection

'----------------------------------------------------------
'アカウントの追加
'----------------------------------------------------------
Public Function AddAccount(strName As String, Optional strGroup As String = "", Optional strPassword As String = "") As CAccount
    Dim c       As CAccount
    
    Set c = New CAccount
    m_colAccounts.Add c, strName
    c.Name = strName
    c.Group = strGroup
    c.Password = strPassword
    c.ClearUseFunction
    
    Set AddAccount = c
    
    Set c = Nothing
End Function

'----------------------------------------------------------
'アカウントの削除
'----------------------------------------------------------
Public Sub RemoveAccount(valNameKey As Variant)
    m_colAccounts.Remove valNameKey
End Sub

'----------------------------------------------------------
'アカウントのクリア
'----------------------------------------------------------
Public Sub ClearAccount()

    Set m_colAccounts = Nothing
    Set m_colAccounts = New Collection

End Sub
'----------------------------------------------------------
'アカウント数の取得
'----------------------------------------------------------
Public Property Get AccountCount() As Integer
    AccountCount = m_colAccounts.Count
End Property

'----------------------------------------------------------
'アカウント情報の取得
'----------------------------------------------------------
Public Function Item(valNameKey As Variant) As CAccount
Attribute Item.VB_UserMemId = 0
    On Error Resume Next
    Set Item = m_colAccounts.Item(valNameKey)
End Function

'----------------------------------------------------------
'機能情報の取得
'----------------------------------------------------------
Public Function InitialFileLoad(strInitialFilePath As String) As Integer
    Dim strWk           As String
    Dim strWk2          As String
    Dim intLp           As Integer
    Dim intRet          As Integer
    Dim intCount        As Integer
    Dim clsAccount      As CAccount
    Dim intAccountCount As Integer
    
    ' ファイルが無い時は無視する。
    If Not vbFileExist(strInitialFilePath) Then
        InitialFileLoad = 0
        Exit Function
    End If
    
    intRet = 0
    '機能数の取得
    strWk = vbGetIniString(ACCOUNT_LIST_KEY _
                            , ACCOUNT_LIST_COUNT_NAME _
                            , _
                            , strInitialFilePath _
                            , ";")
    strWk = vbTrim$(strWk)
    If IsNumeric(strWk) Then
        intAccountCount = CInt(strWk)
    Else
        intRet = -1
    End If
    
    If intRet = 0 Then
        intCount = 0
        For intLp = 1 To intAccountCount
            strWk = vbGetIniString(ACCOUNT_LIST_KEY _
                                    , Format$(intLp, ACCOUNT_LIST_NAME_FORMAT) _
                                    , _
                                    , strInitialFilePath _
                                    , ";")
            strWk2 = vbGetIniString(ACCOUNT_FUNCTION_KEY _
                                    , Format$(intLp, ACCOUNT_FUNCTION_NAME_FORMAT) _
                                    , _
                                    , strInitialFilePath _
                                    , ";")
            If Len(vbTrim$(strWk)) > 0 Then
                Set clsAccount = New CAccount
                Call clsAccount.Initialize(strWk, strWk2)
                m_colAccounts.Add clsAccount, clsAccount.Name
                Set clsAccount = Nothing
            End If
        Next intLp
    End If
    
    InitialFileLoad = intRet
    
End Function

Public Sub InitialFileSave(strInitialFilePath As String)
    Dim intLp           As Integer
    Dim intResult       As Integer
    Dim intAccountCount As Integer
    Dim strWk           As String
    
    
    '既に記録されている機能数の取得
    strWk = vbGetIniString(ACCOUNT_LIST_KEY _
                            , ACCOUNT_LIST_COUNT_NAME _
                            , _
                            , strInitialFilePath _
                            , ";")
    strWk = vbTrim$(strWk)
    If IsNumeric(strWk) Then
        intAccountCount = CInt(strWk)
    Else
        intAccountCount = 0
    End If
    
    
    '保存処理
    For intLp = 1 To m_colAccounts.Count
        With m_colAccounts.Item(intLp)
        intResult = vbPutIniString(ACCOUNT_LIST_KEY _
                        , Format$(intLp, ACCOUNT_LIST_NAME_FORMAT) _
                        , .InitialString1 _
                        , strInitialFilePath)
        intResult = vbPutIniString(ACCOUNT_FUNCTION_KEY _
                        , Format$(intLp, ACCOUNT_FUNCTION_NAME_FORMAT) _
                        , .InitialString2 _
                        , strInitialFilePath)
        End With
    Next intLp
    
    '残分を削除
    For intLp = m_colAccounts.Count + 1 To intAccountCount
        intResult = vbPutIniString(ACCOUNT_LIST_KEY _
                        , Format$(intLp, ACCOUNT_LIST_NAME_FORMAT) _
                        , "" _
                        , strInitialFilePath)
        intResult = vbPutIniString(ACCOUNT_FUNCTION_KEY _
                        , Format$(intLp, ACCOUNT_FUNCTION_NAME_FORMAT) _
                        , "" _
                        , strInitialFilePath)
    Next intLp
    
    'アカウント数の書込み
    intResult = vbPutIniString(ACCOUNT_LIST_KEY _
                            , ACCOUNT_LIST_COUNT_NAME _
                            , Format$(m_colAccounts.Count) _
                            , strInitialFilePath)
    
End Sub

Private Sub Class_Initialize()
    Set m_colAccounts = New Collection
End Sub

Private Sub Class_Terminate()
    Set m_colAccounts = Nothing
End Sub
