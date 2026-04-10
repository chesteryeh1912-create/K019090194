Attribute VB_Name = "ReadToken"
Option Explicit

'vbGetTokenの同時起動対応版

Private m_TokenBufSize      As Integer
Private m_TokenTree()       As Integer
Private m_TokenBuf()        As String


'vbOpenToken
'トークン処理バッファの確保及び文字列の設定
'引数   対象文字列
'返値   トークンハンドル(-1:エラー)
'使い方 vbReadToken参照
Public Function vbOpenToken(strTarget As String) As Integer

    Dim hToken      As Integer
    
    hToken = KeepTokenBuffer()
    If hToken <> -1 Then
        m_TokenBuf(hToken) = strTarget
    End If
    vbOpenToken = hToken
        
End Function

'vbReadToken
'トークン処理バッファよりの切り出し
'引数   hToken      トークンハンドル
'       strBuf      切り出したトークンをセットするバッファ
'       strDelimit  区切り文字(""の時、バッファ内残すべてを返す)
'返値   1           続きあり
'       0           続きなし
'       -1          エラー(ハンドル異常など)
'使い方
'   hToken = vbOpenToken("A,B,C:D,E")
'   intResult = vbReadToken(hToken, strBuf, ",")       'strBufへ"A"が入る   intResult = 1
'   intResult = vbReadToken(hToken, strBuf, ":")       'strBufへ"B,C"が入る intResult = 1
'   intResult = vbReadToken(hToken, strBuf, "")        'strBufへ"D,E"が入る intResult = 0
'
'   intResult = vbCloseToken(hToken)
Public Function vbReadToken(hToken As Integer, strBuf As String, Optional strDelimt As String = "") As Integer
    
    Dim lngFoundPos     As Long
    Dim strWk           As String
    Dim strRet          As String

    If IsTokenHandle(hToken) Then
    
        strWk = m_TokenBuf(hToken)
        If strDelimt = "" Then
            strBuf = strWk
            strWk = ""
            vbReadToken = 0
        Else
            lngFoundPos = InStr(1&, strWk, strDelimt)
            If lngFoundPos = 0& Then
                strBuf = strWk
                strWk = ""
                vbReadToken = 0
            Else
                strBuf = Left$(strWk, lngFoundPos - 1&)
                strWk = Mid$(strWk, lngFoundPos + Len(strDelimt))
                vbReadToken = 1
            End If
        End If
        m_TokenBuf(hToken) = strWk
    Else
        vbReadToken = -1
    End If
    
End Function

'vbCloseToken
'トークン処理バッファの開放
'引数   hToken      トークンハンドル
'返値   0           成功
'       -1          エラー(ハンドル異常など)
Public Function vbCloseToken(hToken As Integer) As Integer
    Dim intResult       As Integer
    
    intResult = FreeTokenBuffer(hToken)
    If intResult = 0 Then
        m_TokenBuf(hToken) = ""
    End If
    vbCloseToken = intResult
End Function

'渡されたトークンハンドルが有効な値の範囲であるかテストする
Private Function IsTokenHandle(hToken As Integer) As Boolean
    IsTokenHandle = (hToken >= 1) And (hToken <= m_TokenBufSize)
End Function

'トークンバッファのサイズを＋１する。
Private Function CreateNewTokenBuffer() As Integer
    
    Dim intLp       As Integer
    
    m_TokenBufSize = m_TokenBufSize + 1
    ReDim Preserve m_TokenTree(1 To m_TokenBufSize)
    ReDim Preserve m_TokenBuf(1 To m_TokenBufSize)
    
    For intLp = 1 To m_TokenBufSize
        If m_TokenTree(intLp) = 0 Then
            'フリー発見
            m_TokenTree(intLp) = m_TokenBufSize
            CreateNewTokenBuffer = m_TokenBufSize
            Exit Function
        End If
    Next intLp
    
    CreateNewTokenBuffer = -1

End Function

'有効なトークンバッファの番号を取得する
Private Function GetTokenBuffer() As Integer

    If m_TokenBufSize = 0 Then
        GetTokenBuffer = -1
    Else
        If m_TokenTree(1) <> 0 Then
            GetTokenBuffer = m_TokenTree(1)
        Else
            GetTokenBuffer = -1
        End If
    End If

End Function

'トークンバッファを確保する。無ければバッファを拡張しその番号をかえす。
Private Function KeepTokenBuffer() As Integer
    
    Dim hToken      As Integer
    Dim intLp       As Integer
    
    hToken = GetTokenBuffer()
    If hToken = -1 Then
        hToken = CreateNewTokenBuffer()
    End If
    
    m_TokenTree(1) = 0
    For intLp = 2 To m_TokenBufSize
        If m_TokenTree(intLp) = 0 Then Exit For
        m_TokenTree(intLp - 1) = m_TokenTree(intLp)
        m_TokenTree(intLp) = 0
    Next intLp

    KeepTokenBuffer = hToken
End Function

'トークンバッファを開放する。
'ただし一度物理的に確保されたメモリは開放されない。
'次回、必要になった時に再利用される
Private Function FreeTokenBuffer(hToken As Integer) As Integer
    Dim intLp       As Integer
    
    If IsTokenHandle(hToken) Then
        For intLp = 1 To m_TokenBufSize
            If m_TokenTree(intLp) = 0 Then
                m_TokenTree(intLp) = hToken
                Exit For
            End If
        Next intLp
        FreeTokenBuffer = 0
    Else
        FreeTokenBuffer = -1
    End If

End Function




