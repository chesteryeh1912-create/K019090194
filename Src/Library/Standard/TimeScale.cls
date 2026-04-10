VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "TimeScaleClass"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：Time Scale Library (時間計算ﾗｲﾌﾞﾗﾘ)
' ﾌｧｲﾙ正式名：TimeScale.cls
' ﾌｧｲﾙの説明：時間計算の集合ｸﾗｽ
'
'                       FirstRev.   2001/05/18
'                       Rev 00      2004/08/06 C++Builder版から移植
'                       Rev 01      2006/05/13 DLL Ver1.11 対応版
'                       Rev 02      2007/08/13 DLL Ver1.30 対応版
'                       Rev 03      2008/08/01 ｽﾃｰﾀｽﾘｾｯﾄせずに24日間経過すると正しい動作をしない不具合の対応
'                       Rev 04      2008/11/13 強制ﾀｲﾑｱｯﾌﾟ機能追加
'                       Rev 05      2009/02/03 ﾊﾞｰｼﾞｮﾝ整合
'
' ===========================================================================
'
'
' ---------------------------------------------------------------------------
' ﾒｿｯﾄﾞ一覧
' ---------------------------------------------------------------------------
'
'    Reset
'       機　能：Elapseが示す経時値を０ﾘｾｯﾄする
'
'    Upset
'       機　能：経時値をﾘﾐｯﾄ値以上に進め、強制的にﾀｲﾑｱｯﾌﾟした状態にする
'
'
' ---------------------------------------------------------------------------
' ﾌﾟﾛﾊﾟﾃｨ一覧
' ---------------------------------------------------------------------------
'
'    Elapse
'       機　能：参照のみ
'       内　容：Resetﾒｿｯﾄﾞを実行してからの経時ﾐﾘ秒値
'
'    Limit
'       機　能：参照・設定
'       内　容：ﾘﾐｯﾄ動作用の制限値
'
'    Status
'       機　能：参照のみ
'       内　容：Elapse値がLimit値を超えている場合、Trueを返す
'
'
' ---------------------------------------------------------------------------
' 使い方のお節介
' ---------------------------------------------------------------------------
'    Dim clsTimer    As TimeScaleClass
'
'
'    Set clsTimer = New TimeScaleClass
'
'    clsTimer.Limit = 100
'
'    Do
'        If clsTimer.Status Then
'            Debug.Print "100ﾐﾘ秒経過"
'            Exit Do
'        End If
'    Loop
'
'    clsTimer.Reset          ' これでElapseはﾘｾｯﾄされる。
'
'    clsTimer.Limit = 100    ' この場合もElapseはﾘｾｯﾄされる
'
'    A = clsTimer.Elapse     ' これで A には clsTimer.Reset 或いは clsTimer.Limit = n してからの経過ﾐﾘ秒が入る
'
'
Option Explicit

Private mlngLastCount   As Long
Private mlngLimit       As Long

Private Declare Function GetTickCount Lib "kernel32" () As Long

'================================================================================
' 機能      : 経過時間取得
' 引き数    : なし
' 返り値    : Long : 経過ﾐﾘ秒値
' 機能説明  : 本ﾀｲﾏｰがﾘｾｯﾄされてから経過したﾐﾘ秒値を返す
'             ﾘｾｯﾄされてから24日以上経過した場合、常に最大値の2147483647ﾐﾘ秒を返す
'================================================================================
Public Property Get Elapse() As Long

    Dim lngNow  As Long
    Dim lngRet  As Long
    Dim dblVal  As Double
    
    
    lngNow = mfunGetTickCountShift()
    
    If mlngLastCount <= lngNow Then
        lngRet = lngNow - mlngLastCount&
    Else
        dblVal = (CDbl(&H7FFFFFFF) - CDbl(mlngLastCount)) + CDbl(lngNow)
        If CDbl(&H7FFFFFFF) < dblVal Then
            lngRet = &H7FFFFFFF
        Else
            lngRet = CLng(dblVal)
        End If
    End If
    
    Elapse = lngRet

End Property

' ---------------------------------------------------------------------------
' 機能      : ｼｽﾃﾑｸﾛｯｸ取得
' 引き数    : なし
' 返り値    : Long : ﾐﾘ秒値
' 機能説明  : ｼｽﾃﾑｸﾛｯｸの最上位ﾋﾞｯﾄを常に丸めた値を返す
' ---------------------------------------------------------------------------
Private Function mfunGetTickCountShift() As Long

    Dim Ret     As Long
    
    Ret& = (GetTickCount() And &H7FFFFFFF)
    
    mfunGetTickCountShift = Ret&
    
End Function

'================================================================================
' 機能      : ﾘﾐｯﾄ値取得
' 引き数    : なし
' 返り値    : Long : ﾐﾘ秒値
' 機能説明  : 本ﾀｲﾏｰのﾘﾐｯﾄ値を返します
'================================================================================
Public Property Get Limit() As Long

    Limit = mlngLimit&
    
End Property
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 機能      : ﾘｾｯﾄ
' 引き数    : なし
' 返り値    : なし
' 機能説明  : 本ﾀｲﾏｰをﾘｾｯﾄします
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub Reset()

    mlngLastCount& = mfunGetTickCountShift()
    
End Sub

'================================================================================
' 機能      : ﾘﾐｯﾄ値設定
' 引き数    : Long : ﾘﾐｯﾄ値
' 返り値    : なし
' 機能説明  : 本ﾀｲﾏｰのﾘﾐｯﾄ値を指定されたﾐﾘ秒にて設定します。
'             また設定時にﾀｲﾏｰを自動ﾘｾｯﾄします
'================================================================================
Public Property Let Limit(ByVal LimitValue As Long)

    mlngLimit& = LimitValue&
    Call Reset
    
End Property

'================================================================================
' 機能      : ﾀｲﾏｰｽﾃｰﾀｽ取得
' 引き数    : なし
' 返り値    : Boolean : ﾀｲﾑｱｯﾌﾟ成否
' 機能説明  : 本ﾀｲﾏｰのﾘﾐｯﾄ作動状態を返します
'================================================================================
Public Property Get Status() As Boolean

    Dim E   As Long
    Dim Ret As Boolean


    E& = Elapse
    
    If mlngLimit& <= E& Then
        Ret = True
    Else
        Ret = False
    End If
    
    Status = Ret

End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 機能      : ｱｯﾌﾟｾｯﾄ
' 引き数    : なし
' 返り値    : なし
' 機能説明  : 本ﾀｲﾏｰを強制ｱｯﾌﾟさせます
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub Upset()

    Dim lngNow  As Long
    
    
    lngNow = mfunGetTickCountShift()
    
    If mlngLimit <= lngNow Then
        mlngLastCount = lngNow - mlngLimit
    Else
        mlngLastCount = (&H7FFFFFFF - (mlngLimit - lngNow))
    End If
    
End Sub

'================================================================================
' 機能      : ｲﾝｽﾀﾝｽ初期化
' 引き数    : なし
' 返り値    : なし
' 機能説明  : 本ﾀｲﾏｰｸﾗｽｲﾝｽﾀﾝｽの初期化を行います
'================================================================================
Private Sub Class_Initialize()

    Limit = 0
    
End Sub
