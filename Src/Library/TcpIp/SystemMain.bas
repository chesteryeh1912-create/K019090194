Attribute VB_Name = "SystemMainModule"
'================================================================
'
'           TCP/IP Communication Test Program Main
'
'                               First Revision  1998/09/29
'                                      Code-By  K.Hirose
'
'================================================================
Option Explicit
'
' --- Ins. 2006-05-23 K.Nishino ---
Sub Main()

    Dim intRet      As Integer
    
    ' 2重起動防止
    If App.PrevInstance <> 0 Then
        intRet% = MsgBox("ParameterUtility-Process has Already been started.", vbOKOnly, "Parameter Utility Error Message")
        End
    End If
    
    ' ツールバー初期化
    Call subSetBmpPath(SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_BMP_DIR$)
    Call InitToolBarData
    
    Load frmParameterMenu
    frmParameterMenu.Show
   
    '' プログラム起動
    'MainForm.Show
    
End Sub
' -----------------------------------------------------------------
