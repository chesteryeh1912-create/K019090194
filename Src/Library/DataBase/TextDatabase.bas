Attribute VB_Name = "TextDatabaseModule"
' =============================================================================
'   Copyright(C) SEFA Technology,Inc.
'
'       TextDatabaseModule  TextDatabase.bas
'
'           Text Database Control Module
'
'
'                               First Revision  Hideharu Tozawa  2005/02/24
'
' =============================================================================
Option Explicit

' *** DataBase Text化
'================================================================
' 定数宣言
'================================================================
Private Const MDEF_FILE_DATE_FORMAT As String = "yyyy_mm_dd_hh" ' 日付 Format
Private Const MDEF_FILE_DATE_HEAD   As String = "@"             ' File Header
Private Const MDEF_FILE_DATE_KIND   As String = ".LOG"          ' File 拡張子

Private Const MDEF_DATABASE_LINE_MAX    As Long = 32000         ' Default Log検索最大件数

'================================================================
' 変数宣言
'================================================================
Private m_intLotItemCount   As Integer      ' Lot History 検索Item数

Private m_intLotLimit       As Integer      ' Lot History 保存日数
Private m_intAlarmLimit     As Integer      ' Alarm History 保存日数
Private m_intOpLimit        As Integer      ' Operation Log 保存日数
Private m_intHostLimit      As Integer      ' Host Log 保存日数
Private m_intProLimit       As Integer      ' Pro History 保存日数

Private m_lngLotLine        As Long         ' Lot History 表示Line数
Private m_lngAlarmLine      As Long         ' Alarm History 表示Line数
Private m_lngOpLine         As Long         ' Operation Log 表示Line数
Private m_lngHostLine       As Long         ' Host Log 表示Line数
Private m_lngProLine        As Long         ' Pro History 表示Line数

Private m_intLotDBEnable    As Integer      ' Lot History 使用DB
Private m_intAlarmDBEnable  As Integer      ' Alarm History 使用DB
Private m_intOpDBEnable     As Integer      ' Operation Log 使用DB
Private m_intHostDBEnable   As Integer      ' Host Log 使用DB
Private m_intProDBEnable    As Integer      ' Pro History 使用DB

Private m_strHeaderOnly     As String       ' Headerのみ表示

Private m_blnOutPutStyle    As Boolean      ' Csv保存する形式
                                            ' False : LotImage.ini形式(Default)
                                            ' True  : 横並び初回投入ロットデータ採用方式

Private m_strProItem        As String       ' m_blnOutPutStyle = True時 Csv保存するProcess Data項目
Private m_strRexItem        As String       ' m_blnOutPutStyle = True時 Csv保存するRex     Data項目
Private m_strBatchItem      As String       ' m_blnOutPutStyle = True時 Csv保存するBatch   Data項目

Private m_intLotLen()       As Integer      ' Lot History 検索Item 文字数
Private m_strLotCode()      As String       ' Lot History 検索Item Code
Private m_strLotTitle()     As String       ' Lot History 検索Item Title
Private m_strWorks()        As String       ' 作業用Area(fncSearchFileListAll)
'------------------------------------------------------------------------------

' ＤＢライブラリの初期化
Public Function InitializeDBLibrary( _
    ByVal strIniPath As String) As Long

    Dim intLp1  As Integer
    Dim strWk   As String
    Dim strWork As String

    On Error GoTo Err_Rtn
    
    ' Lot History Item数
    strWk$ _
        = Trim$(vbGetIniString$( _
        "LotHistory", "LogItemCount", "0", strIniPath$, ";"))
    If DegitCheck%(strWk$) = 1 Then
        m_intLotItemCount% = CInt(strWk$)
    Else
        m_intLotItemCount% = 0
    End If
    ReDim m_intLotLen(0 To m_intLotItemCount%) As Integer
    ReDim m_strLotCode(0 To m_intLotItemCount%) As String
    ReDim m_strLotTitle(0 To m_intLotItemCount%) As String

    For intLp1% = 1 To m_intLotItemCount%

        strWork$ = "LogItemLen_" & Format$(intLp1%, "00")
        strWk$ _
            = Trim$(vbGetIniString$( _
            "LotHistory", strWork$, "0", strIniPath$, ";"))
        If DegitCheck%(strWk$) = 1 Then
            m_intLotLen%(intLp1%) = CInt(strWk$)
        Else
            m_intLotLen%(intLp1%) = 0
        End If

        strWork$ = "LogItemCode_" & Format$(intLp1%, "00")
        strWk$ _
            = Trim$(vbGetIniString$( _
            "LotHistory", strWork$, "0", strIniPath$, ";"))
        m_strLotCode$(intLp1%) = Trim$(strWk$)

        strWork$ = "LogItemTtl_" & Format$(intLp1%, "00")
        strWk$ _
            = Trim$(vbGetIniString$( _
            "LotHistory", strWork$, "0", strIniPath$, ";"))
        m_strLotTitle$(intLp1%) = Trim$(strWk$)
    Next intLp1%

    ' Lot History 保存日数
    strWk$ _
        = Trim$(vbGetIniString$( _
        "LotHistory", "LogLimit", "0", strIniPath$, ";"))
    If DegitCheck%(strWk$) = 1 Then
        m_intLotLimit% = CInt(strWk$)
    Else
        m_intLotLimit% = 0
    End If

    ' Alarm History 保存日数
    strWk$ _
        = Trim$(vbGetIniString$( _
        "AlarmHistory", "LogLimit", "0", strIniPath$, ";"))
    If DegitCheck%(strWk$) = 1 Then
        m_intAlarmLimit% = CInt(strWk$)
    Else
        m_intAlarmLimit% = 0
    End If

    ' Operation Log 保存日数
    strWk$ _
        = Trim$(vbGetIniString$( _
        "OperationLog", "LogLimit", "0", strIniPath$, ";"))
    If DegitCheck%(strWk$) = 1 Then
        m_intOpLimit% = CInt(strWk$)
    Else
        m_intOpLimit% = 0
    End If

    ' Host Log 保存日数
    strWk$ _
        = Trim$(vbGetIniString$( _
        "HostLog", "LogLimit", "0", strIniPath$, ";"))
    If DegitCheck%(strWk$) = 1 Then
        m_intHostLimit% = CInt(strWk$)
    Else
        m_intHostLimit% = 0
    End If

    ' Pro History 保存日数
    strWk$ _
        = Trim$(vbGetIniString$( _
        "ProHistory", "LogLimit", "0", strIniPath$, ";"))
    If DegitCheck%(strWk$) = 1 Then
        m_intProLimit% = CInt(strWk$)
    Else
        m_intProLimit% = 0
    End If

    ' Lot History 表示Line数
    strWk$ _
        = Trim$(vbGetIniString$( _
        "LotHistory", "LogDispLine", "0", strIniPath$, ";"))
    If DegitCheck%(strWk$) = 1 Then
        m_lngLotLine& = CLng(strWk$)
    Else
        m_lngLotLine& = 0&
    End If

    ' Alarm History 表示Line数
    strWk$ _
        = Trim$(vbGetIniString$( _
        "AlarmHistory", "LogDispLine", "0", strIniPath$, ";"))
    If DegitCheck%(strWk$) = 1 Then
        m_lngAlarmLine& = CLng(strWk$)
    Else
        m_lngAlarmLine& = 0&
    End If

    ' Operation Log 表示Line数
    strWk$ _
        = Trim$(vbGetIniString$( _
        "OperationLog", "LogDispLine", "0", strIniPath$, ";"))
    If DegitCheck%(strWk$) = 1 Then
        m_lngOpLine& = CLng(strWk$)
    Else
        m_lngOpLine& = 0&
    End If

    ' Host Log 表示Line数
    strWk$ _
        = Trim$(vbGetIniString$( _
        "HostLog", "LogDispLine", "0", strIniPath$, ";"))
    If DegitCheck%(strWk$) = 1 Then
        m_lngHostLine& = CLng(strWk$)
    Else
        m_lngHostLine& = 0&
    End If

    ' Pro History 表示Line数
    strWk$ _
        = Trim$(vbGetIniString$( _
        "ProHistory", "LogDispLine", "0", strIniPath$, ";"))
    If DegitCheck%(strWk$) = 1 Then
        m_lngProLine& = CLng(strWk$)
    Else
        m_lngProLine& = 0&
    End If

    ' Lot History 使用DB設定
    strWk$ _
        = Trim$(vbGetIniString$( _
        "LotHistory", "DBEnable", "0", strIniPath$, ";"))
    If DegitCheck%(strWk$) = 1 Then
        m_intLotDBEnable% = CInt(strWk$)
    Else
        m_intLotDBEnable% = 0
    End If

    ' Alarm History 使用DB設定
    strWk$ _
        = Trim$(vbGetIniString$( _
        "AlarmHistory", "DBEnable", "0", strIniPath$, ";"))
    If DegitCheck%(strWk$) = 1 Then
        m_intAlarmDBEnable% = CInt(strWk$)
    Else
        m_intAlarmDBEnable% = 0
    End If

    ' Operation Log 使用DB設定
    strWk$ _
        = Trim$(vbGetIniString$( _
        "OperationLog", "DBEnable", "0", strIniPath$, ";"))
    If DegitCheck%(strWk$) = 1 Then
        m_intOpDBEnable% = CInt(strWk$)
    Else
        m_intOpDBEnable% = 0
    End If

    ' Host Log 使用DB設定
    strWk$ _
        = Trim$(vbGetIniString$( _
        "HostLog", "DBEnable", "0", strIniPath$, ";"))
    If DegitCheck%(strWk$) = 1 Then
        m_intHostDBEnable% = CInt(strWk$)
    Else
        m_intHostDBEnable% = 0
    End If
    
    ' Pro History 使用DB設定
    strWk$ _
        = Trim$(vbGetIniString$( _
        "ProHistory", "DBEnable", "0", strIniPath$, ";"))
    If DegitCheck%(strWk$) = 1 Then
        m_intProDBEnable% = CInt(strWk$)
    Else
        m_intProDBEnable% = 0
    End If

    ' Dataを保存しないMessage
    m_strHeaderOnly$ _
        = Trim$(vbGetIniString$( _
        "HostLog", "LogHeaderOnly", "", strIniPath$, ";"))

    ' Csv保存する形式
    m_blnOutPutStyle = False
    strWk$ _
        = Trim$(vbGetIniString$( _
        "OutPutCnf", "Pd_OtuPut_Style_Mode", "0", strIniPath$, ";"))
    If DegitCheck%(strWk$) = 1 Then
        If CInt(strWk$) = 1 Then

            m_blnOutPutStyle = True
        End If
    End If

    ' Csv保存するProcess Data項目
    m_strProItem$ _
        = Trim$(vbGetIniString$( _
        "OutPutCnf", "Pd_Save_Pro_Items", "0", strIniPath$, ";"))

    ' Csv保存するRex     Data項目
    m_strRexItem$ _
        = Trim$(vbGetIniString$( _
        "OutPutCnf", "Pd_Save_Rex_Items", "0", strIniPath$, ";"))

    ' Csv保存するBatch   Data項目
    m_strBatchItem$ _
        = Trim$(vbGetIniString$( _
        "OutPutCnf", "Pd_Save_Batch_Items", "0", strIniPath$, ";"))

    InitializeDBLibrary& = 0&

Err_Rtn:

    InitializeDBLibrary& = Err.Number

End Function
'------------------------------------------------------------------------------

' Lot History 検索Item数取得
Public Property Get ptyLotItemCount() As Integer

    ptyLotItemCount% = m_intLotItemCount%

End Property
'------------------------------------------------------------------------------

' Lot History 検索Item Length取得
Public Property Get ptyLotLen(ByVal intNo As Integer) As Integer

    Dim intRet  As Integer

    intRet% = 0
    If 0 < intNo% And intNo% <= m_intLotItemCount% Then

        intRet% = m_intLotLen%(intNo%)
    End If

    ptyLotLen% = intRet%

End Property
'------------------------------------------------------------------------------

' Lot History 検索Item Code取得
Public Property Get ptyLotItemCode(ByVal intNo As Integer) As String

    Dim strRet  As String

    strRet$ = ""
    If 0 < intNo% And intNo% <= m_intLotItemCount% Then

        strRet$ = m_strLotCode$(intNo%)
    End If

    ptyLotItemCode$ = strRet$

End Property
'------------------------------------------------------------------------------

' Lot History 検索Item Title取得
Public Property Get ptyLotTitle(ByVal intNo As Integer) As String

    Dim strRet  As String

    strRet$ = ""
    If 0 < intNo% And intNo% <= m_intLotItemCount% Then

        strRet$ = m_strLotTitle$(intNo%)
    End If

    ptyLotTitle$ = strRet$

End Property
'------------------------------------------------------------------------------

' Lot History 保存日数 取得
Public Property Get ptyLotLimit() As Integer

    ptyLotLimit% = m_intLotLimit%

End Property
'------------------------------------------------------------------------------

' Alarm History 保存日数 取得
Public Property Get ptyAlarmLimit() As Integer

    ptyAlarmLimit% = m_intAlarmLimit%

End Property
'------------------------------------------------------------------------------

' Operation Log 保存日数 取得
Public Property Get ptyOpLimit() As Integer

    ptyOpLimit% = m_intOpLimit%

End Property
'------------------------------------------------------------------------------

' Host Log 保存日数 取得
Public Property Get ptyHostLimit() As Integer

    ptyHostLimit% = m_intHostLimit%

End Property
'------------------------------------------------------------------------------

' Pro History 保存日数 取得
Public Property Get ptyProLimit() As Integer

    ptyProLimit% = m_intProLimit%

End Property
'------------------------------------------------------------------------------

' Lot History 表示Line数 取得
Public Property Get ptyLotLine() As Long

    ptyLotLine& = m_lngLotLine&

End Property
'------------------------------------------------------------------------------

' Alarm History 表示Line数 取得
Public Property Get ptyAlarmLine() As Long

    ptyAlarmLine& = m_lngAlarmLine&

End Property
'------------------------------------------------------------------------------

' Operation Log 表示Line数 取得
Public Property Get ptyOpLine() As Long

    ptyOpLine& = m_lngOpLine&

End Property
'------------------------------------------------------------------------------

' Host Log 表示Line数 取得
Public Property Get ptyHostLine() As Long

    ptyHostLine& = m_lngHostLine&

End Property
'------------------------------------------------------------------------------

' Host Log 表示Line数 取得
Public Property Get ptyHeaderOnly() As String

    ptyHeaderOnly$ = m_strHeaderOnly$

End Property
'------------------------------------------------------------------------------

' Pro History 表示Line数 取得
Public Property Get ptyProLine() As Long

    ptyProLine& = m_lngProLine&

End Property
'------------------------------------------------------------------------------

' Lot History 使用DB 取得
Public Property Get ptyLotDBEnable() As Integer

    ptyLotDBEnable = m_intLotDBEnable%

End Property
'------------------------------------------------------------------------------

' Alarm History 使用DB 取得
Public Property Get ptyAlarDBEnable() As Integer

    ptyAlarDBEnable = m_intAlarmDBEnable%

End Property
'------------------------------------------------------------------------------

' Operation Log 使用DB 取得
Public Property Get ptyOpDBEnable() As Integer

    ptyOpDBEnable = m_intOpDBEnable%

End Property
'------------------------------------------------------------------------------

' Host Log 使用DB 取得
Public Property Get ptyHostDBEnable() As Integer

    ptyHostDBEnable = m_intHostDBEnable%

End Property
'------------------------------------------------------------------------------

' Pro History 使用DB 取得
Public Property Get ptyProDBEnable() As Integer

    ptyProDBEnable = m_intProDBEnable%

End Property
'------------------------------------------------------------------------------

' Csv保存する形式取得
Public Property Get ptyOutPutStyle() As Boolean

    ptyOutPutStyle = m_blnOutPutStyle

End Property
'------------------------------------------------------------------------------

' Csv保存するProcess Data項目取得
Public Property Get ptyProItem() As String

    ptyProItem$ = m_strProItem$

End Property
'------------------------------------------------------------------------------

' Csv保存するRex     Data項目取得
Public Property Get ptyRexItem() As String

    ptyRexItem$ = m_strRexItem$

End Property
'------------------------------------------------------------------------------

' Csv保存するBatch   Data項目取得
Public Property Get ptyBatchItem() As String

    ptyBatchItem$ = m_strBatchItem$

End Property
'------------------------------------------------------------------------------

' Folderの検索
Public Function fncMakeTexLogList( _
    ByVal strFolder As String, ByRef strData() As String, _
    ByVal strFormat As String, ByVal intAttrib As Integer, _
    Optional blnFolder As Boolean = False) As Integer

    Dim intCount        As Integer
    Dim strFile         As String
    Dim strFormatData   As String

    Err.Clear: On Error GoTo L_fncMakeTexLogList_Err

    intCount% = 0
    Erase strData$()
    ReDim strData(0 To 0) As String

    strFormatData$ _
        = MDEF_FILE_DATE_HEAD$ & strFormat$

    strFile$ = Dir$(strFolder$, intAttrib%)
    Do

        If Len(Trim$(strFile$)) > 0& Then

            If (strFile$ Like strFormatData$) Then
                ' File名整合性Check 完了

                intCount% = intCount% + 1
                ReDim Preserve strData(0 To intCount%) As String

                strData$(intCount%) = strFile$
                If blnFolder Then

                    strData$(intCount%) = strFolder$ & strData$(intCount%)
                End If
            End If

            strFile$ = Dir$
        Else

            Exit Do
        End If
    Loop

L_fncMakeTexLogList_Err:

    fncMakeTexLogList% = intCount%

End Function
'------------------------------------------------------------------------------

' 指定時刻でFolderを検索しSortする。
Public Function fncSearchFolderListAll( _
    ByVal strFolder As String, ByRef strData() As String, _
    ByVal strStDate As String, ByVal strEndDate As String) As Integer

    Dim blnRet      As Boolean
    Dim intRet      As Integer
    Dim intLp1      As Integer
    Dim intLp2      As Integer
    Dim intPoint    As Integer
    Dim intCount    As Integer
    Dim lngValueA   As Long
    Dim lngValueB   As Long
    Dim lngStValue  As Long
    Dim lngEndValue As Long
    Dim strWork     As String

    intRet% = 0
    Erase strData$()
    ReDim strData(0 To 0) As String

    If IsDate(strStDate$) And IsDate(strEndDate$) Then

        strWork$ = Format$(strStDate$, "yyyymmdd")
        lngStValue& = CLng(strWork$)
        strWork$ = Format$(strEndDate$, "yyyymmdd")
        lngEndValue& = CLng(strWork$)

        ' Folderの検索
        intCount% _
            = fncMakeTexLogList%( _
            strFolder$, m_strWorks$(), "####_##_##", vbDirectory, True)

        ' 日付順にSort
        For intLp1% = intCount% To 2 Step -1

            ' 最大記憶用Buffer
            strWork$ = Right$(m_strWorks$(1), 10)
            strWork$ _
                = Left$(strWork$, 4) & Mid$(strWork$, 6, 2) & Right$(strWork$, 2)
            lngValueA& = CLng(strWork$)
            intPoint% = 1

            For intLp2% = 2 To intLp1%

                strWork$ = Right$(m_strWorks$(intLp2%), 10)
                strWork$ _
                    = Left$(strWork$, 4) & Mid$(strWork$, 6, 2) & Right$(strWork$, 2)
                lngValueB& = CLng(strWork$)

                If lngValueA& < lngValueB& Then

                    lngValueA& = lngValueB&
                    intPoint% = intLp2%
                End If
            Next intLp2%

            If intLp1% <> intPoint% Then

                strWork$ = m_strWorks$(intLp1%)
                m_strWorks$(intLp1%) = m_strWorks$(intPoint%)
                m_strWorks$(intPoint%) = strWork$
            End If
        Next intLp1%

        ' 該当する日時のみ取得
        For intLp1% = 1 To intCount%

            strWork$ = Right$(m_strWorks$(intLp1%), 10)
            strWork$ _
                = Left$(strWork$, 4) & Mid$(strWork$, 6, 2) & Right$(strWork$, 2)
            lngValueA& = CLng(strWork$)

            If lngStValue& <= lngValueA& And lngValueA& <= lngEndValue& Then

                intRet% = intRet% + 1
                ReDim Preserve strData(0 To intRet%) As String
                strData$(intRet%) = m_strWorks$(intLp1%)
            End If
        Next intLp1%
    End If

    Erase m_strWorks$()

    fncSearchFolderListAll = intRet%

End Function
'------------------------------------------------------------------------------

Public Function fncCheckTimeString(ByVal strDate As String) As Boolean

    Dim blnRet  As Boolean
    Dim intLp1  As Integer
    Dim strWork As String

    blnRet = False
    For intLp1% = 0 To 23

        strWork$ = Format$(intLp1%, "00")
        If strWork$ = strDate$ Then

            blnRet = True
            Exit For
        End If
    Next intLp1%

    fncCheckTimeString = blnRet

End Function
'------------------------------------------------------------------------------

' File名として使用できない文字をSpaceに置き換える。
Public Function fncConvertFileName(ByVal strData As String) As String

    Dim intLp1  As Integer
    Dim intLen  As Integer
    Dim strRet  As String
    Dim strWork As String

    strRet$ = ""
    intLen% = Len(strData$)

    For intLp1% = 1 To intLen%

        strWork$ = Mid$(strData$, intLp1%, 1)
        Select Case strWork$
        Case "\", "/", ":", ",", ";", "*", "?", "\", """", "<", ">", "|"
            ' File名として使用できない文字
            strWork$ = " "
        End Select

        strRet$ = strRet$ & strWork$
    Next intLp1%

    fncConvertFileName$ = strRet$

End Function
'------------------------------------------------------------------------------
