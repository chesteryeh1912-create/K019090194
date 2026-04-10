Attribute VB_Name = "ArrangementCommonModule"
' =============================================================================
'   Copyright(C) SEFA Technology,Inc.
'
'           ArrangementCommonModule    ArrangementCommon.bas
'
'           内部配列操作に関する標準関数Module
'
'
'                               First Revision  Hideharu Tozawa  1999/09/18
'                               5th   Revision  Hideharu Tozawa  2001/05/08
'
' =============================================================================
Option Explicit

'===================================================================
' メッセージをバッファの一番上につむ.
'===================================================================
Public Sub StringTopSet(lpString() As String, lpMessage As String)
    '
    Dim Ip1     As Integer
    Dim nMin    As Integer
    Dim nMax    As Integer
    '
    nMin% = LBound(lpString$)
    nMax% = UBound(lpString$)
    '
    For Ip1% = nMax% To (nMin% + 1) Step -1
        lpString$(Ip1%) = lpString$(Ip1% - 1)
    Next Ip1%
    
    lpString$(nMin%) = lpMessage$
    
End Sub

'===================================================================
' メッセージをバッファの一番下につむ.
'===================================================================
Public Sub StringButtomSet(lpString() As String, lpMessage As String)
    '
    Dim Ip1     As Integer
    Dim nMin    As Integer
    Dim nMax    As Integer
    '
    nMin% = LBound(lpString$)
    nMax% = UBound(lpString$)
    '
    For Ip1% = nMin% To (nMax% - 1)
        lpString$(Ip1%) = lpString$(Ip1% + 1)
    Next Ip1%
    
    lpString$(nMax%) = lpMessage$
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'
'       関数名    : getMinMax
'
'       機能      : 配列内変数の最大値 最小値を それぞれ取得する。
'
'       引数      : intIGroup   検索配列
'                   intSt       配列検索開始位置
'                   intEd       配列検索終了位置
'                   intMin      指定範囲内 最小値
'                   intMax      指定範囲内 最大値
'
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub getMinMax(ByRef intIGroup() As Integer, _
                    ByVal intSt As Integer, _
                    ByVal intEd As Integer, _
                    ByRef intMin As Integer, _
                    ByRef intMax As Integer)
    '
    Dim intL1   As Integer
    '
    intMin% = intIGroup%(intSt%)
    intMax% = intIGroup%(intEd%)
    '
    For intL1% = intSt% + 1 To intMax%
        If intMin% > intIGroup%(intL1%) Then
            intMin% = intIGroup%(intL1%)
        End If
        If intMax% < intIGroup%(intL1%) Then
            intMax% = intIGroup%(intL1%)
        End If
    Next intL1%
    '
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'
'       関数名    : fncSearchBufIntMax
'
'       機能      : 配列内変数の 指定バッファに 目的の値が
'                   幾つ有るか 検索する。
'
'       引数      : intBuffer()     検索配列
'                   intValue        検索値
'                   lngStart        検索開始位置
'                   lngEnd          検索終了位置
'                   blnStart        検索開始指定
'                   blnEnd          検索終了指定
'
'       戻り値    : searchBufferIntMax 検索ヒット数
'
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function fncSearchBufIntMax(ByRef intBuffer() As Integer, _
                    ByVal intValue As Integer, _
                    Optional ByVal lngStart As Long = 0, _
                    Optional ByVal lngEnd As Long = 0, _
                    Optional ByVal blnStart As Boolean = False, _
                    Optional ByVal blnEnd As Boolean = False) As Integer
    '
    Dim intCount        As Integer
    Dim lngIp1          As Long
    Dim lngMin          As Long
    Dim lngMax          As Long
    '
    intCount% = 0
    lngMin& = LBound(intBuffer())
    lngMax& = UBound(intBuffer())
    '
    If blnStart And lngMin& < lngStart& Then
        lngMin& = lngStart&
    End If
    If blnEnd And lngMax& > lngEnd& Then
        lngMax& = lngEnd&
    End If
    '
    For lngIp1& = lngMin& To lngMax&
        If intBuffer%(lngIp1&) = intValue% Then
            intCount% = intCount% + 1
        End If
    Next lngIp1&
    '
    fncSearchBufIntMax% = intCount%
    '
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'
'       関数名    : searchBufferInt
'
'       機能      : 配列内変数の 指定バッファに 目的の値の
'                   一つ目が ある場所を 検索する。
'
'       引数      : intBuffer()     検索配列
'                   intValue        検索値
'                   lngStart        検索開始位置
'                   lngEnd          検索終了位置
'                   blnStart        検索開始指定
'                   blnEnd          検索終了指定
'                   blnUpDown       検索方法 True = 小->大, False = 大->小
'
'       戻り値    : バッファ内の目的の値の場所
'
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function searchBufferInt(ByRef intBuffer() As Integer, _
                    ByVal intValue As Integer, _
                    Optional ByVal lngStart As Long = 0, _
                    Optional ByVal lngEnd As Long = 0, _
                    Optional ByVal blnStart As Boolean = False, _
                    Optional ByVal blnEnd As Boolean = False, _
                    Optional ByVal blnUpDown As Boolean = True) As Long
    
    '
    Dim intStep         As Integer
    Dim lngIp1          As Long
    Dim lngMin          As Long
    Dim lngMax          As Long
    Dim lngBufferPos    As Long
    '
    lngBufferPos& = 0&
    '
    If blnUpDown Then
        intStep% = 1
        lngMin& = LBound(intBuffer())
        lngMax& = UBound(intBuffer())
        '
        If blnStart And lngMin& < lngStart& Then
            lngMin& = lngStart&
        End If
        If blnEnd And lngMax& > lngEnd& Then
            lngMax& = lngEnd&
        End If
    Else
        intStep% = -1
        lngMin& = UBound(intBuffer())
        lngMax& = LBound(intBuffer())
        '
        If blnStart And lngMin& > lngStart& Then
            lngMin& = lngStart&
        End If
        If blnEnd And lngMax& < lngEnd& Then
            lngMax& = lngEnd&
        End If
    End If
    '
    For lngIp1& = lngMin& To lngMax& Step intStep%
        If intBuffer%(lngIp1&) = intValue% Then
            lngBufferPos& = lngIp1&
            Exit For
        End If
    Next lngIp1&
    '
    searchBufferInt& = lngBufferPos&
    '
End Function


' --- Ins. 2006-09-19 K.Nishino ---
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'
'       関数名    : searchBufferIntDivition
'
'       機能      : 配列内変数の 指定バッファに 目的の値の
'                   一つ目が ある場所を 検索する。
'
'       引数      : intBuffer()     検索配列1
'                   intValue        検索値1
'                   intBuffer2()    検索配列2
'                   intValue2       検索値2
'                   lngStart        検索開始位置
'                   lngEnd          検索終了位置
'                   blnStart        検索開始指定
'                   blnEnd          検索終了指定
'                   blnUpDown       検索方法 True = 小->大, False = 大->小
'
'       戻り値    : バッファ内の目的の値の場所
'
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function searchBufferIntDivition( _
                    ByRef intBuffer() As Integer, _
                    ByVal intValue As Integer, _
                    ByRef intBuffer2() As Integer, _
                    ByVal intValue2 As Integer, _
                    Optional ByVal lngStart As Long = 0, _
                    Optional ByVal lngEnd As Long = 0, _
                    Optional ByVal blnStart As Boolean = False, _
                    Optional ByVal blnEnd As Boolean = False, _
                    Optional ByVal blnUpDown As Boolean = True) As Long
    
    '
    Dim intStep         As Integer
    Dim lngIp1          As Long
    Dim lngMin          As Long
    Dim lngMax          As Long
    Dim lngBufferPos    As Long
    '
    lngBufferPos& = 0&
    '
    If blnUpDown Then
        intStep% = 1
        lngMin& = LBound(intBuffer())
        lngMax& = UBound(intBuffer())
        '
        If blnStart And lngMin& < lngStart& Then
            lngMin& = lngStart&
        End If
        If blnEnd And lngMax& > lngEnd& Then
            lngMax& = lngEnd&
        End If
    Else
        intStep% = -1
        lngMin& = UBound(intBuffer())
        lngMax& = LBound(intBuffer())
        '
        If blnStart And lngMin& > lngStart& Then
            lngMin& = lngStart&
        End If
        If blnEnd And lngMax& < lngEnd& Then
            lngMax& = lngEnd&
        End If
    End If
    '
    For lngIp1& = lngMin& To lngMax& Step intStep%
        If intBuffer%(lngIp1&) = intValue% _
         And intBuffer2%(lngIp1&) = intValue2% Then
            lngBufferPos& = lngIp1&
            Exit For
        End If
    Next lngIp1&
    '
    searchBufferIntDivition = lngBufferPos&
    '
End Function
' --------------------------------------------------------------
' ---
