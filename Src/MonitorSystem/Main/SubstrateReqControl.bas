Attribute VB_Name = "SubstrateReqControl"
'============================================================================
'
'       基板動作指示管理モジュール
'
'           [ SubstrateReqControl.bas ]
'
'
'============================================================================
'----------------------------------------------------------------------------
Option Explicit

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 内部宣言
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Const DEF_PC_REQ_ADDR            As Long = 18000         ' R18000
Public Const DEF_PLC_REPORT_ADDR        As Long = 18300         ' R18300
'Ins. 2015/10/16 by Y.Tanabe ***>
Public Const DEF_PC_INS1_REQ_ADDR       As Long = 18026         ' R18026
Public Const DEF_PC_INS2_REQ_ADDR       As Long = 18027         ' R18027
' <***
Public Const DEF_SLOT_PROC_AREA_MAX     As Long = 30            ' 30ﾜｰﾄﾞ
Public Const DEF_LP1_REQ_ADDR           As Long = 1060          ' D1060
Public Const DEF_LP2_REQ_ADDR           As Long = 1061          ' D1061
Public Const DEF_CLEAR_REQ_ADDR         As Long = 1062          ' D1062

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 外部提供 列挙値
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Enum E_SlotProState
    NoProcess = &H0     ' 0:指示なし/未処理
    SettingUp           ' 1:準備中
    ProcessReq          ' 2:基板取り出し要求
    Processing          ' 3:処理中
    Complete            ' 4:処理完了
    ' Ins. 2015/10/01 by Y.Tanabe ***>
    Spare               ' 5:Spare
    Skiped              ' 6:Skip
    ' <***
    StopReq = &H7       ' 7:Stop要求
    Stopping            ' 8:Stop動作中
    Stopped             ' 9:Stop動作完了
    AbortReq            ' A:Abort要求
    Aborting            ' B:Abort動作中
    Aborted             ' C:Abort動作完了
    ' Rep. 2015/10/01 by Y.Tanabe ***>
    'Skiped = &HF        ' F:Skip(処理しなかった)
    PauseReq            ' D:Pause要求
    Pausing             ' E:Pausing
    Paused              ' F:Paused
    NoRecipe   '17 slot recipe = no recipe                  ''' martin 20170705
    ' <***
End Enum
