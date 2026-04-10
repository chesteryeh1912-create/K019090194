Attribute VB_Name = "EngineerCall"
'============================================================================
'
'       ウェハー剥離装置
'
'           [ Engineer Call ]
'
'
'============================================================================
'----------------------------------------------------------------------------
Option Explicit

Public Const C_MSG_TEXTLEN        As Long = 80&           ' メッセージテキスト長

Public Enum enmBTM
    eEquipmentCall& = 0&
    eProcessCall&
End Enum

Private Const MDEF_ENGCALL_FILE_NAME    As String = "ENGINEERCALL.INI"
Private Const MDEF_SEC_TID              As String = "TID_CD"
Private Const MDEF_SEC_TEXT             As String = "MSG_TX"

Private m_Tid()                         As String
Private m_Text()                        As String
' -----------------------------------------------------------------

Public Sub subInitializeEngCall()

    ReDim m_Tid(enmBTM.eEquipmentCall& To enmBTM.eProcessCall&) As String
    ReDim m_Text(enmBTM.eEquipmentCall& To enmBTM.eProcessCall&) As String

End Sub

Public Sub subEngCallWorkEmancipation()

    Erase m_Tid$()
    Erase m_Text$()

End Sub

' 送信テキストデータ取得
Public Property Get ptyEngCallText(ByVal lngNo As Long) As String

    Dim strTEXT     As String

    Select Case lngNo&
        Case eEquipmentCall&
            strTEXT$ = m_Text$(lngNo&)
        Case eProcessCall&
            strTEXT$ = m_Text$(lngNo&)
    End Select
    ptyEngCallText = strTEXT$

End Property
' -----------------------------------------------------------------

' 送信テキストデータセット
Public Property Let ptyEngCallText(ByVal lngNo As Long, ByVal strTEXT As String)

    Select Case lngNo&
        Case eEquipmentCall&
             m_Text$(lngNo&) = Trim$(strTEXT$)
        Case eProcessCall&
             m_Text$(lngNo&) = Trim$(strTEXT$)
    End Select

End Property
' -----------------------------------------------------------------

' オペレータコールメッセージを送信する
Public Sub subEngCallMsgSend(ByVal lngIndex As Long)

    Dim intTID          As Integer
    Dim lngRet          As Long
    Dim strTEXT         As String
    Dim pList           As New StringListClass

    Select Case lngIndex&
        Case eEquipmentCall&
            ' 端末番号
            intTID% = CInt("0" & m_Tid$(lngIndex&))
            ' メッセージテキスト
            strTEXT$ = Left$(Trim$(m_Text$(lngIndex&)), C_MSG_TEXTLEN&)
        Case eProcessCall&
            intTID% = CInt("0" & m_Tid$(lngIndex&))
            strTEXT$ = Left$(Trim$(m_Text$(lngIndex&)), C_MSG_TEXTLEN&)
    End Select

    If Len(strTEXT$) <> 0 Then
        Call pList.Clear
        Call pList.Add(CStr(intTID%))
        Call pList.Add&(strTEXT$)
        lngRet& = g_clsTerminalCtrl.CreateTerminalRequest(pList)
    End If

End Sub
' -----------------------------------------------------------------

' ファイルからデータを取得
Public Sub subGetEnginnerCallData()

    Dim strFilePathName     As String           ' file Path file name

    ' ファイル名取得
    strFilePathName$ = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_LIST1_DIR$ & MDEF_ENGCALL_FILE_NAME$

    ' TID
    m_Tid$(eEquipmentCall&) = vbGetIniString$(MDEF_SEC_TID, "TID01", , strFilePathName$)
    m_Tid$(eProcessCall&) = vbGetIniString$(MDEF_SEC_TID, "TID02", , strFilePathName$)

    ' メッセージTEXT
    m_Text$(eEquipmentCall&) = vbGetIniString$(MDEF_SEC_TEXT$, "MSGTX01", , strFilePathName$)
    m_Text$(eProcessCall&) = vbGetIniString$(MDEF_SEC_TEXT$, "MSGTX02", , strFilePathName$)

End Sub
' ------------------------------------------------------------------

' ファイルにデータを書き込み
Public Function fncPutEngineerCallData(ByVal lngNo As Long, ByVal strTEXT As String) As Integer

    Dim intRet          As Integer          ' 汎用戻り値
    Dim strMsgText      As String           ' ヘルプメッセージ戻り値
    Dim strFilePathName As String           ' file Path file name

    intRet% = 0

    ' ファイル名取得
    strFilePathName$ = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_LIST1_DIR$ & MDEF_ENGCALL_FILE_NAME$

    ' テキストの内容を保存する
    strMsgText$ = Left$(Trim$(strTEXT$), C_MSG_TEXTLEN&)
    Select Case lngNo&
        Case eEquipmentCall&
            intRet% = vbPutIniString%(MDEF_SEC_TEXT$, "MSGTX01", strMsgText$, strFilePathName$)
            m_Text$(lngNo&) = strMsgText$
        Case eProcessCall&
            intRet% = vbPutIniString%(MDEF_SEC_TEXT$, "MSGTX02", strMsgText$, strFilePathName$)
            m_Text$(lngNo&) = strMsgText$
    End Select

    fncPutEngineerCallData = intRet%

End Function
' ------------------------------------------------------------------

