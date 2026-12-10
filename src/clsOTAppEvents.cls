VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsOTAppEvents"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'==============================================================================
' Workbook Tabs for Excel - Excel application events that keep the tabs current.
'==============================================================================
Option Explicit

Public WithEvents App As Application
Attribute App.VB_VarHelpID = -1

' After OT_Shutdown the add-in is asleep. Any later event means Excel kept
' running (a cancelled quit), so start again - unless the event is about this
' add-in itself closing.
Private Function Asleep(ByVal Wb As Object) As Boolean
    If Not g_ShuttingDown Then Exit Function
    Asleep = True
    If Not g_InShutdown And Not Wb Is ThisWorkbook Then ReviveSoon
End Function

Private Sub App_NewWorkbook(ByVal Wb As Workbook)
    On Error Resume Next
    If Asleep(Wb) Then Exit Sub
    If g_Opt.ShowBar Then RequestRefresh
End Sub

Private Sub App_WorkbookOpen(ByVal Wb As Workbook)
    On Error Resume Next
    If Asleep(Wb) Then Exit Sub
    If g_Opt.ShowBar Then RequestRefresh
End Sub

Private Sub App_WorkbookBeforeClose(ByVal Wb As Workbook, Cancel As Boolean)
    On Error Resume Next
    If Asleep(Wb) Then Exit Sub
    OnWorkbookBeforeClose Wb
End Sub

Private Sub App_WorkbookAfterSave(ByVal Wb As Workbook, ByVal Success As Boolean)
    On Error Resume Next
    If Asleep(Wb) Then Exit Sub
    If Not g_Bar Is Nothing Then RefreshTabs
End Sub

Private Sub App_WindowActivate(ByVal Wb As Workbook, ByVal Wn As Window)
    On Error Resume Next
    If Asleep(Wb) Then Exit Sub
    OnWindowActivate Wn
End Sub

Private Sub App_WindowDeactivate(ByVal Wb As Workbook, ByVal Wn As Window)
    On Error Resume Next
    If Asleep(Wb) Then Exit Sub
    OnWindowDeactivate Wn
End Sub

Private Sub App_WindowResize(ByVal Wb As Workbook, ByVal Wn As Window)
    On Error Resume Next
    ' Do not revive on resize: RestoreDesk during OT_Shutdown resizes XLDESK.
    If g_ShuttingDown Then Exit Sub
    If Not g_Bar Is Nothing Then
        If HostLayout() Then g_Bar.Render
        StartHeartbeat
    End If
End Sub

Private Sub App_ProtectedViewWindowOpen(ByVal Pvw As ProtectedViewWindow)
    On Error Resume Next
    If g_ShuttingDown Then Exit Sub
    OnProtectedViewActivate
End Sub

Private Sub App_ProtectedViewWindowActivate(ByVal Pvw As ProtectedViewWindow)
    On Error Resume Next
    If g_ShuttingDown Then Exit Sub
    OnProtectedViewActivate
End Sub

Private Sub App_ProtectedViewWindowDeactivate(ByVal Pvw As ProtectedViewWindow)
    On Error Resume Next
    If g_ShuttingDown Then Exit Sub
    OnProtectedViewLeave
End Sub

Private Sub App_ProtectedViewWindowBeforeClose(ByVal Pvw As ProtectedViewWindow, ByVal Reason As XlProtectedViewCloseReason, Cancel As Boolean)
    On Error Resume Next
    If g_ShuttingDown Then Exit Sub
    OnProtectedViewLeave
End Sub

Private Sub App_SheetChange(ByVal Sh As Object, ByVal Target As Range)
    On Error Resume Next
    If Asleep(Sh.Parent) Then Exit Sub
    CheckDirty Sh.Parent
End Sub

Private Sub App_SheetCalculate(ByVal Sh As Object)
    On Error Resume Next
    If Asleep(Sh.Parent) Then Exit Sub
    CheckDirty Sh.Parent
End Sub

Private Sub App_SheetSelectionChange(ByVal Sh As Object, ByVal Target As Range)
    On Error Resume Next
    If Asleep(Sh.Parent) Then Exit Sub
    If Not g_Bar Is Nothing Then g_Bar.TickHover
    CheckDirty Sh.Parent
End Sub

Private Sub App_SheetActivate(ByVal Sh As Object)
    On Error Resume Next
    If Asleep(Sh.Parent) Then Exit Sub
    If Not g_Bar Is Nothing Then g_Bar.TickHover
    CheckDirty Sh.Parent
End Sub

Private Sub App_WorkbookNewSheet(ByVal Wb As Workbook, ByVal Sh As Object)
    On Error Resume Next
    If Asleep(Wb) Then Exit Sub
    CheckDirty Wb
End Sub
