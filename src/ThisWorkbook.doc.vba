'==============================================================================
' Workbook Tabs for Excel - add-in start-up and shut-down.
'==============================================================================
Option Explicit

Private Sub Workbook_Open()
    OT_Startup
End Sub

Private Sub Workbook_AddinUninstall()
    OT_Uninstall
End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    OT_Shutdown
End Sub
