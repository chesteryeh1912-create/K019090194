VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "SessionStackFolder"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：ｾｯｼｮﾝｲﾍﾞﾝﾄﾌｫﾙﾀﾞｸﾗｽ
' ﾌｧｲﾙ正式名：SessionStackFolder.cls
' ﾌｧｲﾙの説明：ｾｯｼｮﾝｲﾍﾞﾝﾄｽﾀｯｸの単体ﾕﾆｯﾄを群管理する機能を提供するｸﾗｽ
'
'                       FirstRev.   2009/02/12 By T.Tometsuka. 設計
'                       Rev 00      2009/02/13 By T.Tometsuka. ﾘﾘｰｽ
'                       Rev 01      2009/02/14 By T.Tometsuka. ﾕﾆｯﾄのﾒﾝﾊﾞ変更に対応
'                       Rev 02      2009/02/27 By T.Tometsuka. ﾕﾆｯﾄの参照手順調整
'
' ===========================================================================
'
' +--------------------------------------------------------------------+
' |                                                                    |
' | このソフトウェアの著作権は、セファテクノロジー株式会社にあります。 |
' | セファテクノロジー株式会社の書面による許諾を受けることなく、       |
' | 複写・転載・転用すること、複製する事、及び配布する事は禁止します。 |
' | このソフトウェアに搭載された機能・情報の使用による第三者の         |
' | 特許権・実用新案権・意匠権・著作権の侵害について、                 |
' | 弊社はその責任を負いません。                                       |
' | このソフトウェアに搭載された機能・内容は、特に理由を定める事や 、  |
' | 予告する事なく将来変更する場合があります。                         |
' |                                                                    |
' +--------------------------------------------------------------------+
'
Option Explicit


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 外部提供列挙値
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

Public Enum E_SsDllEvtResult                        ' ｾｯｼｮﾝDLLｲﾍﾞﾝﾄ結果列挙体
    esdr_Other = (DEF_SEMILIB_ERRCODE_BASE + 500)   '  その他
    esdr_Index                                      '  ｱｲﾃﾑの数が制限範囲外
End Enum


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ﾌﾟﾛﾊﾟﾃｨ変数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private FmlngLMode      As Long             ' 言語ﾓｰﾄﾞ
Private FmlngErrNum     As Long             ' ｴﾗｰ番号記憶
Private FmstrErrMsg     As String           ' ｴﾗｰﾒｯｾｰｼﾞ記憶
Private FmstrErrProc    As String           ' ｴﾗｰ機能記憶
Private FmobjList       As New Collection   ' ｾｯｼｮﾝｲﾍﾞﾝﾄﾕﾆｯﾄ本体

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：UnitAdd
' 機  能：ｽﾀｯｸ追加
' 引  数：Long   : ｲﾍﾞﾝﾄｺｰﾄﾞ (ｵﾌﾟｼｮﾝ、既定では省略される)
'         String : MBC識別ID (ｵﾌﾟｼｮﾝ、既定では省略される)
' 戻り値：Long : 追加されたｲﾝﾃﾞｯｸｽ -1:異常 0以上:成功
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function UnitAdd(Optional ByVal lngEvcd As Long = 0, Optional ByVal strMbcId As String = "") As Long

    Dim lngRet  As Long
    Dim pUnit   As New SessionStackUnit
    
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    lngRet = -1
    
    pUnit.prConfirm = False
    pUnit.prComplete = False
    
    If lngEvcd <> 0 And strMbcId <> "" Then
        pUnit.prEventCode = lngEvcd
        pUnit.prMbcID = strMbcId
    End If
    
    Call FmobjList.Add(pUnit)
    
    lngRet = FmobjList.Count
    
ExitFunc:
    On Error GoTo 0
    UnitAdd = lngRet
End Function

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：LanguageMode
' 出   力：言語ﾓｰﾄﾞ値
' ===========================================================================
Public Property Get LanguageMode() As Long

    LanguageMode = FmlngLMode
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：LanguageMode
' 入   力：言語ﾓｰﾄﾞ値
' ===========================================================================
Public Property Let LanguageMode(ByVal lngMode As Long)
    
    FmlngLMode = lngMode
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：Count
' 出   力：変数のﾘｽﾄ数
' ===========================================================================
Public Property Get Count() As Long

    Count = FmobjList.Count
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：ErrMsg
' 出   力：最新ｴﾗｰﾒｯｾｰｼﾞの記憶文字列
' ===========================================================================
Public Property Get ErrMsg() As String

    ErrMsg = FmstrErrMsg
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：ErrNum
' 出   力：最新ｴﾗｰ番号の記憶値
' ===========================================================================
Public Property Get ErrNum() As Long

    ErrNum = FmlngErrNum
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：ErrProc
' 出   力：最新ｴﾗｰ発生ﾌﾟﾛｼｰｼﾞｬ名の記憶文字列
' ===========================================================================
Public Property Get ErrProc() As String

    ErrProc = FmstrErrProc
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：Unit
' 出   力：ｲﾍﾞﾝﾄｽﾀｯｸ単体へのｲﾝﾃﾞｯｸｽ参照
' ===========================================================================
Public Property Get Unit(ByVal lngIndex As Long) As SessionStackUnit

    Dim pWork   As SessionStackUnit
    Dim lngNum  As Long
    Dim strName As String
    
    
    Call Err.Clear
    On Error Resume Next
    
    lngNum = 0
    strName = ""
    If lngIndex < Me.Count Then
        For Each pWork In FmobjList
            If lngNum = lngIndex Then
                Set Unit = pWork
                Exit For
            End If
            lngNum = lngNum + 1
        Next pWork
        Set pWork = Nothing
    End If
    
    If Err.Number <> 0 Then
        Set Unit = Nothing
    End If
    
    On Error GoTo 0
    
End Property

' ---------------------------------------------------------------------------
' 関数名：zsubErrorRaise
' 機  能：ｴﾗｰ内部発報処理
' 引  数：Long    : ｴﾗｰ番号
'         String  : ｴﾗｰﾒｯｾｰｼﾞ和文
'         String  : ｴﾗｰﾒｯｾｰｼﾞ英文
'         String  : ｴﾗｰ機能名
' ---------------------------------------------------------------------------
Private Sub zsubErrorRaise(ByVal lngErr As Long, _
                           ByVal strErrJ As String, _
                           ByVal strErrE As String, _
                           ByVal strFunc As String)

    FmlngErrNum = lngErr
    If FmlngLMode = 0 Then
        FmstrErrMsg = Trim(strErrJ)
    Else
        FmstrErrMsg = Trim(strErrE)
    End If
    FmstrErrProc = Trim(strFunc)
    
    Call Err.Raise(FmlngErrNum, FmstrErrProc, FmstrErrMsg)
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：UnitDel
' 機  能：ｱｲﾃﾑ開放処理
' 引  数：Long : ｲﾝﾃﾞｯｸｽ
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub UnitDel(ByVal lngIndex As Long)

    Dim lngErr  As Long
    
    
    Call Err.Clear
    On Error Resume Next
    
    If lngIndex < 0 Then
        ' 全消去
        Do While 0 < FmobjList.Count
            Call FmobjList.Remove(1)
            lngErr = Err.Number
            If lngErr <> 0 Then
                Exit Do
            End If
        Loop
    Else
        ' 指定消去
        If lngIndex < FmobjList.Count Then
            Call FmobjList.Remove((lngIndex + 1))
            lngErr = Err.Number
        End If
    End If
    
    On Error GoTo 0
    
    If lngErr <> 0 Then
        ' 削除ｴﾗｰ
        Call zsubErrorRaise(E_SsDllEvtResult.esdr_Index, _
                            "Undefinded stack index.", _
                            "Undefinded stack index.", _
                            "UnitDel")
        Exit Sub
    End If
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ｺﾝｽﾄﾗｸﾀ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Class_Initialize()

    FmlngLMode = 1     ''' FmlngLMode = 0         '''  ''' martin 20170531 system set to english
    FmlngErrNum = 0
    FmstrErrMsg = ""
    FmstrErrProc = ""
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ﾃﾞｽﾄﾗｸﾀ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Class_Terminate()

    Call Me.UnitDel(-1)
    
End Sub

