Attribute VB_Name = "TextAccess"
'
'           Text file access function for Visual Basic in Windows
'
'                                             Code-By K.Hirose
'
'       First Revision:                       K.Hirose  1995.09.08
'
Option Explicit
'
' <<<<< Access mode define>>>>>
Public Const C_TXWRITE% = 1                 ' Text file write access mode
Public Const C_TXREAD% = 2                  ' Text file read  access mode
'
Public Const C_TXCOMMENT% = 1               ' Comment data text code
Public Const C_TXSECTIONLINE% = 2           ' Section line
Public Const C_TXENTRYLINE% = 3             ' Entry line code
'
Public Const C_TXENDFILE% = 1               ' File end code
'
Public Const C_TXCNVERR% = 0                ' Convert error in Ini. file
'
' <<<<< Ascii code define >>>>>
Private Const C_CR% = &HD                   ' CR code
Private Const C_LF% = &HA                   ' LF code
'
Private Const C_CM$ = ";"                   ' Comment code
Private Const C_CT$ = ","                   ' Dataの区切り
Private Const C_SN_ST$ = "["                ' Fierst of section code
Private Const C_SN_ED$ = "]"                ' End of section code
'
' <<<<< Text file access structer >>>>>
Public Type T_TextFileAccessType
    FileName            As String * 80      ' Text file name
    FileNum             As Integer          ' File access No.
    FileMode            As Integer          ' File access mode
    FilePointer         As Long             ' Seek pointer
End Type

Public Function TextDataConvert(BasicText As String, CVData() As String) As Integer
    '
    ' Text data の中から "," を探して分解する。
    '
    '       0: Convert complete
    '       1: Comment text
    '      -1: Text data error
    '      -2: CVData$() Over flow
    '
    Dim lp1 As Integer, IMax As Integer, ICount As Integer
    Dim Mes As String, S1 As String, S2 As String
    '
    IMax% = UBound(CVData$)             ' 要素数設定
    Mes$ = BasicText$                   ' 基ﾃﾞｰﾀｾｯﾄ
    ICount% = 0                         ' 要素数 Counter 初期化
    '
    ' コメント行か調べる
    GoSub LCommentCheck
    '
    S2$ = ""
    For lp1% = 1 To Len(Mes$)
        S1$ = Mid$(Mes$, lp1%, 1)       ' One character get
        If S1$ = C_CT$ Then
            ' ﾃﾞｰﾀの区切り
            GoSub LCVDataSet            ' Data buffer set
        Else
            S2$ = S2$ & S1$
        End If
    Next lp1%
    If Len(S2$) > 0 Then
        ' 残りのﾃﾞｰﾀをｾｯﾄする.
        GoSub LCVDataSet                ' Data buffer set
    End If
    '
    TextDataConvert% = 0                ' Convert complete
    '
    Exit Function
    '
' <<<<< Text data buffer set >>>>>
LCVDataSet:
    ICount% = ICount% + 1               ' Counter Inc.
    If ICount% > IMax% Then
        ' Buffer over flow
        TextDataConvert% = -2: Exit Function
    End If
    CVData$(ICount%) = S2$
    S2$ = ""
Return
'
' <<<<< コメント行か調べる >>>>>
LCommentCheck:
    If Len(Mes$) <= 0 Then
        ' Data length error
        TextDataConvert% = -1: Exit Function
    Else
        If Left$(Mes$, 1) = C_CM$ Then
            ' Comment text data
            TextDataConvert% = C_TXCOMMENT%: Exit Function
        End If
    End If
Return
'
End Function

Public Function TextFileClose(FiData As T_TextFileAccessType) As Integer
    '
    ' Text file close
    '
    Dim Inum As Integer
    '
    ' ｴﾗｰは ＯＳ に任す。
    Err = 0: On Error Resume Next
    '
    Inum% = FiData.FileNum%                 ' File Number get
    '
    Close #Inum%                            ' File close
    '
    TextFileClose% = Err                    ' Return code
End Function

Public Function TextFileOpen(FiData As T_TextFileAccessType) As Integer
    '
    ' File Open
    '
    Dim Inum As Integer
    Dim Imode As Integer
    Dim Lseek As Long
    Dim S1 As String
    '
    ' エラーはOSに任す。
    Err = 0: On Error Resume Next
    '
    S1$ = Trim$(FiData.FileName$)       ' Open file name get
    Inum% = FreeFile                    ' File no. get
    Imode% = FiData.FileMode%           ' File access mode
    '
    If Imode% = C_TXWRITE% Then
        ' Text file write open
        Open S1$ For Output As #Inum% Len = 1
    ElseIf Imode% = C_TXREAD% Then
        ' Text file read open
        Open S1$ For Input As #Inum% Len = 1
    Else
        ' Access mode error
        TextFileOpen% = -255
    End If
    '
    ' File Number set
    FiData.FileNum% = Inum%
    '
    ' File seek pointer set
    Lseek& = Seek(Inum%)
    FiData.FilePointer& = Lseek&
    '
    TextFileOpen% = Err
    '

End Function

Public Function TextIniFileConvert(Sbase As String, Sheader As String, SData As String) As Integer
    '
    ' In data
    '   Sdata$   : 基ﾃﾞｰﾀ
    ' Out data
    '   Sheader$ : ｾｸｼｮﾝ or ｴﾝﾄﾘ
    '   Sdata$   : ﾃﾞｰﾀ
    '
    ' Return code
    '   0: Data error
    '   1: Comment行
    '   2: ｾｸｼｮﾝ行
    '   3: ｴﾝﾄﾘ and ﾃﾞｰﾀ
    '
    Dim I1      As Integer
    Dim Iret    As Integer
    Dim Msg     As String
    Dim S1      As String
    Dim S2      As String
    '
    Msg$ = Trim$(Sbase$)            ' 基ﾃﾞｰﾀ Copy
    Sheader$ = "": SData$ = ""
    '
    If Len(Msg$) = 0 Then
        ' ﾃﾞｰﾀ長ｴﾗｰ
        Iret% = C_TXCNVERR%: GoSub LTxIniConvertEnd
    End If
    '
    If Mid$(Msg$, 1, 1) = C_CM$ Then
        ' Comment line
        Iret% = C_TXCOMMENT%: GoSub LTxIniConvertEnd
    ElseIf Mid$(Msg$, 1, 1) = C_SN_ST$ Then
        ' Section line
        GoSub LSectionConvert
        GoSub LTxIniConvertEnd
    Else
        ' Entry line
        GoSub LEntryConvert
        GoSub LTxIniConvertEnd
    End If
    '
    Exit Function
    '
' <<<<< End process >>>>>
LTxIniConvertEnd:
    TextIniFileConvert% = Iret%             ' Return code set
    Exit Function
Return
'
' <<<<< Section convert >>>>>
LSectionConvert:
    I1% = InStr(Msg$, C_SN_ED$)             ' End of section end character
    If I1% <= 0 Then
        ' No sarch of section end character
        Iret% = C_TXCNVERR%
    Else
        Sheader$ = Left$(Msg$, I1%)         ' Section character get
        Iret% = C_TXSECTIONLINE%            ' Section code set
    End If
Return
'
' <<<<< Entry convert >>>>>
LEntryConvert:
    I1% = InStr(Msg$, "=")                      ' "=" character get
    If I1% > 1 And I1% < Len(Msg$) Then
        S1$ = Trim$(Left$(Msg$, I1% - 1))       ' Entry get
        S2$ = Trim$(Right$(Msg$, Len(Msg$) - I1%))  ' Data  get
        If Len(S1$) > 0 And Len(S2$) > 0 Then
            Sheader$ = S1$: SData$ = S2$        ' Entry and Data set
            Iret% = C_TXENTRYLINE%              ' Return code set of entry line code
        Else
            Iret% = C_TXCNVERR%                 ' Return code set of error code
        End If
    Else
        Iret% = C_TXCNVERR%                     ' Return code set of error code
    End If
Return
'
End Function

