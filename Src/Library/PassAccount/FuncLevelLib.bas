Attribute VB_Name = "FuncLevelLib"
'=======================================================================
'
'               Line Control Monitor
'
'                  [ Function Level List Library Module ]
'
'                               First Revision  2000.05.03
'                                      Code-by  SoftIntel)K.Nakamura
'
'=======================================================================
Option Explicit

'////////////////////////////////////////////////////////////////////
'ファンクション管理関連
'////////////////////////////////////////////////////////////////////
Public Const DEF_FUNCLIST_MAX               As Integer = 99              'Function Listの最大数
Public Const DEF_FUNCNO_CHARNUM             As Integer = 7            'ファンクション番号の最大桁数
Public Const DEF_FUNCNAME_CHARNUM           As Integer = 40        'Function名称の最大文字数
Public Const DEF_FUNCLIST_FILENAME          As String = "FuncLevel.Ini"
Public Const DEF_FUNCLEVEL_FILENAME         As String = "FuncLevel.Dat"

Public Const DEF_FUNCTION_LIST_KEY          As String = "Function List"
Public Const DEF_FUNCTION_LIST_NAME_FORMAT  As String = "\F\u\n\c00"
Public Const DEF_FUNCTION_LIST_COUNT_NAME   As String = "FunctionCount"

Public Const DEF_FUNCTION_LEVEL_KEY         As String = "Function Level"
Public Const DEF_FUNCTION_LEVEL_NAME_FORMAT As String = "\F\u\n\c00"

Private m_FuncLists                         As CFunctions       'ファンクション情報

Private m_strFncConfigPath                  As String
Private m_strFncDataPath                    As String

'初期化
Public Function FuncLevelInfoInitialize(strConfPath As String, strDataPath As String) As Integer
    Dim intResult       As Integer
    
    Set m_FuncLists = New CFunctions
    
    m_strFncConfigPath = strConfPath
    m_strFncDataPath = strDataPath
    
    'ファンクション機能リストの初期化
    intResult = m_FuncLists.InitialFileLoad(m_strFncConfigPath & DEF_FUNCLIST_FILENAME)
        
    FuncLevelInfoInitialize = intResult
End Function
    
'終了処理
Public Sub FuncLevelInfoTerminate()
    Set m_FuncLists = Nothing
End Sub

'ファンクション機能リストクラスへの参照の取得
Public Function GetFuncListInfos() As CFunctions
    Set GetFuncListInfos = m_FuncLists
End Function

'ファンクションに対応するパスワードレベルの取得
Public Function GetFunctionPasswordLevel(ByVal intFuncNo As Integer) As Integer
    
    Dim strWk           As String
    Dim intLp           As Integer
    Dim intResult       As Integer
    
    If Not m_FuncLists Is Nothing Then
        For intLp = 1 To m_FuncLists.FunctionCount
            If intFuncNo = m_FuncLists(intLp).No Then
                strWk = vbGetIniString(DEF_FUNCTION_LEVEL_KEY _
                                        , Format$(intLp, DEF_FUNCTION_LEVEL_NAME_FORMAT) _
                                        , "0" _
                                        , m_strFncDataPath & DEF_FUNCLEVEL_FILENAME, ";")
                strWk = vbTrim$(strWk)
                If IsNumeric(strWk) Then
                    intResult = CInt(strWk)
                Else
                    intResult = 0
                End If
                Exit For
            End If
        Next intLp
    End If
    
    GetFunctionPasswordLevel = intResult

End Function

'ファンクションに対応するパスワードレベルの設定
Public Function PutFunctionPasswordLevel(intFuncNo As Integer, intLevel As Integer) As Integer

    Dim intLp           As Integer
    Dim intResult       As Integer
    
    intResult = -1
    For intLp = 1 To m_FuncLists.FunctionCount
        If intFuncNo = m_FuncLists(intLp).No Then
            intResult = vbPutIniString(DEF_FUNCTION_LEVEL_KEY _
                                    , Format$(intLp, DEF_FUNCTION_LEVEL_NAME_FORMAT) _
                                    , Format$(intLevel) _
                                    , m_strFncDataPath & DEF_FUNCLEVEL_FILENAME)
            Exit For
        End If
    Next intLp
    PutFunctionPasswordLevel = intResult

End Function



