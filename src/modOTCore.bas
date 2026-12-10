Attribute VB_Name = "modOTCore"
'==============================================================================
' Workbook Tabs for Excel - the tab list and everything you can do with a tab.
' One tab per visible workbook window, in the order the user arranged them.
'==============================================================================
Option Explicit
Option Private Module

Public Type OT_TAB
    hwnd As LongPtr         ' the window's XLMAIN handle (Window.Hwnd)
    Caption As String       ' text shown on the tab
    FullName As String      ' workbook FullName
    Tip As String           ' tooltip
    Dirty As Boolean        ' unsaved changes
    Color As Long           ' tab colour, -1 = none, -2 = not looked up yet
    TextW As Single         ' measured caption width in points, -1 = unknown
End Type

Public g_Tabs() As OT_TAB
Public g_TabCount As Long
Public g_ActiveIdx As Long
Public g_MenuHwnd As LongPtr        ' tab a context menu was opened for

Private m_InRefresh As Boolean
Private m_Batch As Boolean          ' closing several tabs: skip per-window updates
Private m_RefreshPending As Boolean
Private m_RefreshAt As Date
Private m_Queue As Collection       ' commands waiting to run, "cmd|hwnd"
Private m_QueueScheduled As Boolean
Private m_QueueAt As Date

Private m_Popup As CommandBar       ' our right-click menu, rebuilt each time

' NOTE: normal operation must not raise errors. With the VBA editor set to
' "Break on All Errors", even handled errors stop the code in the debugger.

' True when Application.OnTime / Application.OnKey are allowed. Excel raises
' error 1004 for both while a Protected View window is active.
Public Function CanUseAppSchedule() As Boolean
    CanUseAppSchedule = (Application.ActiveProtectedViewWindow Is Nothing)
End Function

'==============================================================================
' Building the tab list
'==============================================================================
Public Sub RefreshTabs()
    Dim found() As LongPtr, wins() As Object, n As Long
    Dim nt() As OT_TAB, nw() As Object, used() As Boolean
    ' wins()/nw() hold the Window objects only while the list is rebuilt.
    Dim wb As Workbook, wn As Window, aw As Window
    Dim i As Long, j As Long, k As Long, activeH As LongPtr

    If m_InRefresh Or g_ShuttingDown Then Exit Sub
    If Not Application.ActiveProtectedViewWindow Is Nothing Then
        HostPark
        StopHeartbeat False
        Exit Sub
    End If
    If g_Bar Is Nothing Then
        If g_Opt.ShowBar Then BarCreate
    End If
    If g_Bar Is Nothing Then Exit Sub
    If BarIsDead() Then RecoverBar
    If g_Bar Is Nothing Then Exit Sub
    EnsureKeysApplied
    m_InRefresh = True
    On Error GoTo Done

    ReDim found(0 To 15)
    ReDim wins(0 To 15)
    For Each wb In Application.Workbooks
        For Each wn In wb.Windows
            If wn.Visible Then
                If n > UBound(found) Then
                    ReDim Preserve found(0 To 2 * n)
                    ReDim Preserve wins(0 To 2 * n)
                End If
                found(n) = wn.hwnd
                Set wins(n) = wn
                n = n + 1
            End If
        Next wn
    Next wb

    ' Keep the user's order for windows we already know, add new ones at the end.
    If n > 0 Then
        ReDim nt(0 To n - 1)
        ReDim nw(0 To n - 1)
        ReDim used(0 To n - 1)
        For i = 0 To g_TabCount - 1
            j = FindHwnd(found, n, g_Tabs(i).hwnd)
            If j >= 0 Then
                If Not used(j) Then
                    nt(k) = g_Tabs(i)
                    Set nw(k) = wins(j)
                    used(j) = True
                    k = k + 1
                End If
            End If
        Next i
        For j = 0 To n - 1
            If Not used(j) Then
                nt(k).hwnd = found(j)
                nt(k).Color = -2
                nt(k).TextW = -1
                Set nw(k) = wins(j)
                k = k + 1
            End If
        Next j
        For i = 0 To k - 1
            FillTabInfo nt(i), nw(i)
        Next i
        g_Tabs = nt
    Else
        Erase g_Tabs
    End If
    g_TabCount = k

    g_ActiveIdx = -1
    Set aw = Application.ActiveWindow
    If Not aw Is Nothing Then activeH = aw.hwnd
    If activeH <> 0 Then g_ActiveIdx = IndexOfHwnd(activeH)

    If g_ActiveIdx >= 0 Then
        HostAttach activeH
        If BarHasFocus() Then ReleaseFocusFromBar
        StartHeartbeat
    Else
        HostPark
        StopHeartbeat True
    End If
    g_Bar.Render
Done:
    m_InRefresh = False
End Sub

Private Sub FillTabInfo(t As OT_TAB, ByVal wn As Object)
    Dim wb As Object, cap As String, nm As String, oldName As String
    Set wb = wn.Parent
    nm = wb.Name
    cap = wn.Caption
    If Len(cap) = 0 Then cap = nm
    If Not g_Opt.ShowExtension And Len(wb.Path) > 0 Then
        If Left$(cap, Len(nm)) = nm Then cap = StripExtension(nm) & Mid$(cap, Len(nm) + 1)
    End If
    ' Extra windows are captioned "Name  -  2"; tidy the spacing.
    Do While InStr(cap, "  ") > 0
        cap = Replace(cap, "  ", " ")
    Loop
    If wb.ReadOnly Then cap = cap & " (Read-Only)"
    If cap <> t.Caption Then
        t.Caption = cap
        t.TextW = -1
    End If
    oldName = t.FullName
    t.FullName = wb.FullName
    t.Dirty = Not wb.Saved
    If Len(wb.Path) > 0 Then
        t.Tip = wb.FullName
    Else
        t.Tip = nm & "  (not saved yet)"
    End If
    If t.Color = -2 Then
        t.Color = LookupTabColor(t.FullName)
    ElseIf t.Color >= 0 And Len(oldName) > 0 And oldName <> t.FullName Then
        StoreTabColor t.FullName, t.Color      ' keep the colour after Save As
    End If
End Sub

Private Function StripExtension(ByVal nm As String) As String
    Dim p As Long
    p = InStrRev(nm, ".")
    If p > 1 Then StripExtension = Left$(nm, p - 1) Else StripExtension = nm
End Function

Private Function FindHwnd(arr() As LongPtr, ByVal n As Long, ByVal h As LongPtr) As Long
    Dim i As Long
    For i = 0 To n - 1
        If arr(i) = h Then FindHwnd = i: Exit Function
    Next i
    FindHwnd = -1
End Function

Public Function IndexOfHwnd(ByVal h As LongPtr) As Long
    Dim i As Long
    For i = 0 To g_TabCount - 1
        If g_Tabs(i).hwnd = h Then IndexOfHwnd = i: Exit Function
    Next i
    IndexOfHwnd = -1
End Function

' The Excel Window with this handle, or Nothing if it has been closed.
Private Function WindowOf(ByVal h As LongPtr) As Object
    Dim wn As Window
    If h = 0 Then Exit Function
    For Each wn In Application.Windows
        If wn.hwnd = h Then
            Set WindowOf = wn
            Exit Function
        End If
    Next wn
End Function

Private Function WindowStillOpen(ByVal h As LongPtr) As Boolean
    WindowStillOpen = Not (WindowOf(h) Is Nothing)
End Function

Private Function VisibleWindowCount(ByVal wb As Object) As Long
    Dim wn As Object
    For Each wn In wb.Windows
        If wn.Visible Then VisibleWindowCount = VisibleWindowCount + 1
    Next wn
End Function

' Unsaved-changes marker. Called from sheet events, so it must be cheap.
Public Sub CheckDirty(ByVal wb As Object)
    Dim i As Long, d As Boolean, fn As String, changed As Boolean
    If g_Bar Is Nothing Then Exit Sub
    If BarIsDead() Then RequestRefresh: Exit Sub
    StartHeartbeat
    If g_TabCount = 0 Or wb Is Nothing Then Exit Sub
    d = Not wb.Saved
    fn = wb.FullName
    For i = 0 To g_TabCount - 1
        If g_Tabs(i).FullName = fn Then
            If g_Tabs(i).Dirty <> d Then
                g_Tabs(i).Dirty = d
                changed = True
            End If
        End If
    Next i
    If changed Then g_Bar.PaintAll
End Sub

'==============================================================================
' Deferred work. Clicks on the bar and timer checks queue work here so that it
' runs outside the bar's own event handlers, when Excel is ready.
'==============================================================================
' "'WorkbookTabs.xlam'!Proc" for OnTime, OnKey and OnAction. An apostrophe in
' the file name must be doubled inside the quotes.
Public Function MacroRef(ByVal proc As String) As String
    MacroRef = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!" & proc
End Function

Public Sub RequestRefresh()
    If m_RefreshPending Or g_ShuttingDown Then Exit Sub
    If Not CanUseAppSchedule() Then Exit Sub
    On Error Resume Next
    m_RefreshAt = Now
    Application.OnTime m_RefreshAt, MacroRef("OT_DeferredRefresh")
    If Err.Number = 0 Then m_RefreshPending = True
End Sub

Public Sub DeferredRefreshRun()
    m_RefreshPending = False
    RefreshTabs
End Sub

Public Sub QueueCommand(ByVal cmd As String, ByVal h As LongPtr)
    If g_ShuttingDown Or Not CanUseAppSchedule() Then Exit Sub
    If m_Queue Is Nothing Then Set m_Queue = New Collection
    If Not m_QueueScheduled Then
        On Error Resume Next
        m_QueueAt = Now
        Application.OnTime m_QueueAt, MacroRef("OT_RunPending")
        m_QueueScheduled = (Err.Number = 0)
        On Error GoTo 0
        ' Nothing would run the command; don't leave it to fire with a later one.
        If Not m_QueueScheduled Then Exit Sub
    End If
    m_Queue.Add cmd & "|" & CStr(h)
End Sub

Public Sub RunPending()
    Dim item As String, p As Long
    m_QueueScheduled = False
    ' A command can show a dialog, and the queue can be cleared meanwhile.
    Do While Not m_Queue Is Nothing
        If m_Queue.Count = 0 Then Exit Do
        item = m_Queue(1)
        m_Queue.Remove 1
        p = InStrRev(item, "|")
        RunCommand Left$(item, p - 1), CLngPtr(Mid$(item, p + 1))
    Loop
End Sub

Public Sub CancelScheduled(ByVal unschedule As Boolean)
    ' Once Excel starts quitting it drops pending OnTime calls itself, and
    ' removing one then fails with error 1004. Under Break on All Errors that
    ' stops in the debugger and blocks Excel from closing. So calls are only
    ' unscheduled when the add-in is uninstalled while Excel keeps running
    ' (otherwise Excel would re-open the add-in to run them).
    If unschedule Then
        On Error Resume Next
        If m_RefreshPending Then Application.OnTime m_RefreshAt, MacroRef("OT_DeferredRefresh"), , False
        If m_QueueScheduled Then Application.OnTime m_QueueAt, MacroRef("OT_RunPending"), , False
    End If
    m_RefreshPending = False
    m_QueueScheduled = False
    Set m_Queue = Nothing
End Sub

'==============================================================================
' Commands (from the bar, menus, ribbon and keyboard)
'==============================================================================
Public Sub RunCommand(ByVal cmd As String, ByVal h As LongPtr)
    Dim idx As Long, arg As String, p As Long
    If g_ShuttingDown Then Exit Sub
    p = InStr(cmd, ":")
    If p > 0 Then
        arg = Mid$(cmd, p + 1)
        cmd = Left$(cmd, p - 1)
    End If
    idx = IndexOfHwnd(h)
    ' A command for one tab does nothing if that tab closed in the meantime.
    ' ("closeright" would otherwise close tabs from -1 + 1 = 0: all of them.)
    Select Case cmd
    Case "activate", "close", "closeothers", "closeleft", "closeright", "save", "saveas", _
         "rename", "copypath", "openfolder", "color", "move"
        If idx < 0 Then Exit Sub
    End Select
    On Error GoTo Fail
    Select Case cmd
        Case "activate":    ActivateTab idx
        Case "goto":        ActivateTab IndexOfHwnd(CLngPtr(arg))
        Case "close":       CloseTabs idx, idx
        Case "closeothers": CloseOthers idx
        Case "closeleft":   CloseTabs 0, idx - 1
        Case "closeright":  CloseTabs idx + 1, g_TabCount - 1
        Case "closeall":    CloseTabs 0, g_TabCount - 1
        Case "save":        SaveTab idx, False
        Case "saveas":      SaveTab idx, True
        Case "saveall":     SaveAll
        Case "rename":      RenameTab idx
        Case "copypath":    CopyPath idx
        Case "openfolder":  OpenFolder idx
        Case "color":       SetTabColor idx, CLng(arg)
        Case "new":         Application.Workbooks.Add
        Case "open":        Application.Dialogs(xlDialogOpen).Show
        Case "options":     ShowOptions
        Case "showbar":     SetBarVisible True
        Case "hidebar":     SetBarVisible False
        Case "move":        MoveTab idx, CLng(arg)
    End Select
    FocusGrid
    Exit Sub
Fail:
    m_Batch = False
    MsgBox "Workbook Tabs could not complete that action." & vbCrLf & vbCrLf & Err.Description, vbExclamation, "Workbook Tabs"
End Sub

Public Sub ActivateTab(ByVal idx As Long)
    Dim wn As Object, target As LongPtr, src As LongPtr
    If Not Application.ActiveProtectedViewWindow Is Nothing Then Exit Sub
    If idx < 0 Or idx >= g_TabCount Then Exit Sub
    target = g_Tabs(idx).hwnd
    Set wn = WindowOf(target)
    If wn Is Nothing Then RefreshTabs: Exit Sub
    If idx = g_ActiveIdx Then Exit Sub
    If g_ActiveIdx >= 0 Then src = g_Tabs(g_ActiveIdx).hwnd
    If g_Opt.KeepPlacement Then MatchPlacement src, target
    wn.Activate
    If wn.WindowState = xlMinimized Then wn.WindowState = xlNormal
End Sub

Public Sub StepTab(ByVal delta As Long)
    Dim i As Long
    If g_TabCount < 2 Then Exit Sub
    i = g_ActiveIdx
    If i < 0 Then i = 0 Else i = (i + delta + g_TabCount) Mod g_TabCount
    ActivateTab i
End Sub

Public Sub GoToTab(ByVal n As Long)
    If g_TabCount = 0 Then Exit Sub
    If n >= 9 Then n = g_TabCount          ' Alt+9 = last tab, as in browsers
    If n > g_TabCount Then Exit Sub
    ActivateTab n - 1
End Sub

' Close tabs fromIdx..toIdx. Stops if the user cancels a save prompt.
Private Sub CloseTabs(ByVal fromIdx As Long, ByVal toIdx As Long)
    Dim hs() As LongPtr, n As Long, i As Long
    If fromIdx < 0 Then fromIdx = 0
    If toIdx > g_TabCount - 1 Then toIdx = g_TabCount - 1
    If toIdx < fromIdx Then Exit Sub
    ReDim hs(0 To toIdx - fromIdx)
    For i = fromIdx To toIdx
        hs(n) = g_Tabs(i).hwnd
        n = n + 1
    Next i
    CloseHwnds hs, n
End Sub

Private Sub CloseOthers(ByVal keepIdx As Long)
    Dim hs() As LongPtr, n As Long, i As Long
    If keepIdx < 0 Or g_TabCount < 2 Then Exit Sub
    ReDim hs(0 To g_TabCount - 1)
    For i = 0 To g_TabCount - 1
        If i <> keepIdx Then hs(n) = g_Tabs(i).hwnd: n = n + 1
    Next i
    CloseHwnds hs, n
End Sub

Private Sub CloseHwnds(hs() As LongPtr, ByVal n As Long)
    Dim i As Long, wn As Object, wb As Object
    ' Closing several tabs: keep the bar parked until the end instead of
    ' moving it into each window Excel activates along the way.
    m_Batch = (n > 1)
    If m_Batch Then HostPark
    For i = 0 To n - 1
        Set wn = WindowOf(hs(i))
        If Not wn Is Nothing Then
            If hs(i) = g_HostHwnd Then HostPark
            Set wb = wn.Parent
            On Error Resume Next
            ' Count visible windows only: closing the last visible one must
            ' close the workbook, not leave it open behind a hidden window.
            If VisibleWindowCount(wb) > 1 Then
                wn.Close
            Else
                wb.Close           ' Excel asks about unsaved changes
            End If
            Err.Clear
            On Error GoTo 0
            If WindowStillOpen(hs(i)) Then Exit For   ' user pressed Cancel
        End If
    Next i
    m_Batch = False
    RefreshTabs
End Sub

Private Sub SaveTab(ByVal idx As Long, ByVal saveAs As Boolean)
    Dim wn As Object, wb As Object
    If idx < 0 Then Exit Sub
    Set wn = WindowOf(g_Tabs(idx).hwnd)
    If wn Is Nothing Then Exit Sub
    Set wb = wn.Parent
    If saveAs Or Len(wb.Path) = 0 Or wb.ReadOnly Then
        ' The Save As dialog works on the active workbook.
        If idx <> g_ActiveIdx Then ActivateTab idx
        Application.Dialogs(xlDialogSaveAs).Show
    Else
        wb.Save
    End If
    RefreshTabs
End Sub

Private Sub SaveAll()
    Dim i As Long, wn As Object, wb As Object, done As String, hs() As LongPtr, n As Long
    Dim failed As String
    If g_TabCount = 0 Then Exit Sub
    ReDim hs(0 To g_TabCount - 1)
    For i = 0 To g_TabCount - 1
        hs(i) = g_Tabs(i).hwnd
    Next i
    n = g_TabCount
    done = "|"
    For i = 0 To n - 1
        Set wn = WindowOf(hs(i))
        If Not wn Is Nothing Then
            Set wb = wn.Parent
            If InStr(done, "|" & wb.FullName & "|") = 0 Then
                done = done & wb.FullName & "|"
                If Not wb.Saved Then
                    If Len(wb.Path) = 0 Or wb.ReadOnly Then
                        ' Never saved, or read-only: Save As, as for a single tab.
                        ActivateTab IndexOfHwnd(hs(i))
                        Application.Dialogs(xlDialogSaveAs).Show
                    Else
                        ' One workbook that can't be saved (locked, disk full...)
                        ' must not stop the others. Report it at the end.
                        On Error Resume Next
                        wb.Save
                        If Err.Number <> 0 Then failed = failed & vbCrLf & wb.Name & ":  " & Err.Description
                        On Error GoTo 0
                    End If
                End If
            End If
        End If
    Next i
    RefreshTabs
    If Len(failed) > 0 Then
        MsgBox "These workbooks could not be saved:" & vbCrLf & failed, vbExclamation, "Workbook Tabs"
    End If
End Sub

Private Sub RenameTab(ByVal idx As Long)
    Dim wn As Object, wb As Object, oldFull As String, ext As String, base As String
    Dim newName As String, newFull As String, p As Long, color As Long
    Dim errNum As Long, errText As String
    If idx < 0 Then Exit Sub
    Set wn = WindowOf(g_Tabs(idx).hwnd)
    If wn Is Nothing Then Exit Sub
    Set wb = wn.Parent

    If Len(wb.Path) = 0 Then
        MsgBox "Save this workbook before renaming it.", vbInformation, "Workbook Tabs"
        Exit Sub
    End If
    If IsWebPath(wb.FullName) Then
        MsgBox "Files stored on OneDrive or SharePoint can't be renamed from here." & vbCrLf & _
               "Use File > Rename in Excel instead.", vbInformation, "Workbook Tabs"
        Exit Sub
    End If
    If wb.ReadOnly Then
        MsgBox "This workbook is open read-only, so it can't be renamed.", vbInformation, "Workbook Tabs"
        Exit Sub
    End If
    ' SaveAs below passes no passwords, so it would drop them.
    If wb.HasPassword Or wb.WriteReserved Then
        MsgBox "Password-protected workbooks can't be renamed from here.", vbInformation, "Workbook Tabs"
        Exit Sub
    End If

    oldFull = wb.FullName
    p = InStrRev(wb.Name, ".")
    If p > 1 Then
        base = Left$(wb.Name, p - 1)
        ext = Mid$(wb.Name, p)
    Else
        base = wb.Name
    End If

    newName = Trim$(InputBox("New name for """ & wb.Name & """:", "Rename", base))
    If Len(newName) = 0 Or newName = base Then Exit Sub
    If newName Like "*[\/:*?""<>|]*" Then
        MsgBox "A file name can't contain any of these characters:  \ / : * ? "" < > |", vbExclamation, "Workbook Tabs"
        Exit Sub
    End If
    If LCase$(Right$(newName, Len(ext))) <> LCase$(ext) Then newName = newName & ext
    If newName = wb.Name Then Exit Sub
    If LCase$(newName) = LCase$(wb.Name) Then
        ' Windows file names ignore case: this would save over the open file
        ' and then delete it.
        MsgBox "A rename that only changes upper and lower case isn't possible from here.", _
               vbInformation, "Workbook Tabs"
        Exit Sub
    End If
    newFull = wb.Path & Application.PathSeparator & newName
    ' Not Dir$: it skips hidden files and reads "?" (from characters outside
    ' the ANSI code page) as a wildcard.
    If PathExists(newFull) Then
        MsgBox """" & newName & """ already exists in this folder.", vbExclamation, "Workbook Tabs"
        Exit Sub
    End If
    If Not wb.Saved Then
        If MsgBox("Renaming also saves your unsaved changes to this workbook. Continue?", _
                  vbQuestion + vbOKCancel, "Workbook Tabs") <> vbOK Then Exit Sub
    End If

    color = g_Tabs(idx).Color
    ' Alerts are switched back on even if SaveAs fails (bad name, no access...).
    Application.DisplayAlerts = False
    On Error Resume Next
    wb.SaveAs Filename:=newFull, FileFormat:=wb.FileFormat
    errNum = Err.Number
    errText = Err.Description
    On Error GoTo 0
    Application.DisplayAlerts = True
    If errNum <> 0 Then
        MsgBox "The workbook could not be renamed." & vbCrLf & vbCrLf & errText, vbExclamation, "Workbook Tabs"
        RefreshTabs
        Exit Sub
    End If
    ' Delete the old file only once the workbook is in the new one.
    If LCase$(wb.FullName) <> LCase$(newFull) Then RefreshTabs: Exit Sub
    ' Not Kill: it takes wildcards, and a name with characters outside the
    ' ANSI code page reaches it with "?" in place of them.
    If Not DeleteOneFile(oldFull) Then
        MsgBox "Saved as """ & newName & """, but the old file could not be deleted:" & vbCrLf & oldFull, _
               vbExclamation, "Workbook Tabs"
    End If
    If color >= 0 Then StoreTabColor oldFull, -1
    RefreshTabs
End Sub

Private Function IsWebPath(ByVal s As String) As Boolean
    IsWebPath = (LCase$(Left$(s, 7)) = "http://" Or LCase$(Left$(s, 8)) = "https://")
End Function

Private Sub CopyPath(ByVal idx As Long)
    If idx < 0 Then Exit Sub
    If Not CopyTextToClipboard(g_Tabs(idx).FullName) Then
        MsgBox "Could not copy the path: another program is using the clipboard. Please try again.", _
               vbExclamation, "Workbook Tabs"
    End If
End Sub

Private Sub OpenFolder(ByVal idx As Long)
    Dim fn As String
    If idx < 0 Then Exit Sub
    fn = g_Tabs(idx).FullName
    If IsWebPath(fn) Or InStr(fn, "\") = 0 Then Exit Sub
    If Not ShowInExplorer(fn) Then
        MsgBox "Could not open the folder of" & vbCrLf & fn, vbExclamation, "Workbook Tabs"
    End If
End Sub

Private Sub SetTabColor(ByVal idx As Long, ByVal color As Long)
    Dim i As Long, fn As String
    If idx < 0 Then Exit Sub
    fn = g_Tabs(idx).FullName
    ' Each window of the workbook has its own tab; colour them all.
    For i = 0 To g_TabCount - 1
        If g_Tabs(i).FullName = fn Then g_Tabs(i).Color = color
    Next i
    If InStr(fn, "\") > 0 Or IsWebPath(fn) Then StoreTabColor fn, color
    g_Bar.PaintAll
End Sub

' Move tab fromIdx so that it lands before the tab now at slot toSlot.
Public Sub MoveTab(ByVal fromIdx As Long, ByVal toSlot As Long)
    Dim t As OT_TAB, i As Long, activeH As LongPtr
    If fromIdx < 0 Or fromIdx >= g_TabCount Then Exit Sub
    If toSlot < 0 Then toSlot = 0
    If toSlot > g_TabCount Then toSlot = g_TabCount
    If toSlot > fromIdx Then toSlot = toSlot - 1
    If toSlot = fromIdx Then Exit Sub
    If g_ActiveIdx >= 0 Then activeH = g_Tabs(g_ActiveIdx).hwnd
    t = g_Tabs(fromIdx)
    If toSlot < fromIdx Then
        For i = fromIdx To toSlot + 1 Step -1
            g_Tabs(i) = g_Tabs(i - 1)
        Next i
    Else
        For i = fromIdx To toSlot - 1
            g_Tabs(i) = g_Tabs(i + 1)
        Next i
    End If
    g_Tabs(toSlot) = t
    If activeH <> 0 Then g_ActiveIdx = IndexOfHwnd(activeH)
    g_Bar.Render
End Sub

'==============================================================================
' Event hooks (called from clsOTAppEvents)
'==============================================================================
Public Sub OnWindowActivate(ByVal wn As Object)
    Dim h As LongPtr
    If m_Batch Then Exit Sub
    If g_Bar Is Nothing Then
        If g_Opt.ShowBar Then RefreshTabs
        Exit Sub
    End If
    h = wn.hwnd
    ' A window we have never seen is a new tab: open it where the last one was.
    If IndexOfHwnd(h) < 0 And g_Opt.KeepPlacement Then MatchPlacement g_LastHostHwnd, h
    RefreshTabs
End Sub

Public Sub OnWindowDeactivate(ByVal wn As Object)
    If g_Bar Is Nothing Or m_Batch Then Exit Sub
    If wn.hwnd = g_HostHwnd Then HostPark
End Sub

Public Sub OnWorkbookBeforeClose(ByVal wb As Object)
    Dim wn As Object
    If g_Bar Is Nothing Or m_Batch Then Exit Sub
    For Each wn In wb.Windows
        If wn.hwnd = g_HostHwnd Then HostPark
    Next wn
    RequestRefresh          ' drops the tab, or brings the bar back if the close was cancelled
End Sub

Public Sub OnProtectedViewActivate()
    If g_Bar Is Nothing Then Exit Sub
    HostPark
    StopHeartbeat False
End Sub

Public Sub OnProtectedViewLeave()
    If g_ShuttingDown Or Not g_Opt.ShowBar Then Exit Sub
    RequestRefresh
End Sub

'==============================================================================
' Menus
'==============================================================================
Private Function NewPopup() As CommandBar
    If m_Popup Is Nothing Then
        Set m_Popup = Application.CommandBars.Add(Position:=msoBarPopup, Temporary:=True)
    End If
    Do While m_Popup.Controls.Count > 0
        m_Popup.Controls(1).Delete
    Loop
    Set NewPopup = m_Popup
End Function

Private Function AddItem(ByVal parent As Object, ByVal cap As String, ByVal cmd As String, _
                         Optional ByVal faceId As Long, Optional ByVal beginGroup As Boolean, _
                         Optional ByVal enabled As Boolean = True, Optional ByVal checked As Boolean) As CommandBarButton
    Dim c As CommandBarButton
    Set c = parent.Controls.Add(Type:=msoControlButton, Temporary:=True)
    c.Caption = cap
    c.Parameter = cmd
    c.OnAction = MacroRef("OT_MenuClick")
    If faceId > 0 Then c.faceId = faceId
    If beginGroup Then c.beginGroup = True
    c.enabled = enabled
    If checked Then c.State = msoButtonDown
    Set AddItem = c
End Function

Public Sub ShowTabMenu(ByVal idx As Long)
    Dim cb As CommandBar, sm As CommandBarPopup, fn As String, hasFile As Boolean, isLocal As Boolean
    Dim names As Variant, colors As Variant, i As Long
    If idx < 0 Or idx >= g_TabCount Then Exit Sub
    g_MenuHwnd = g_Tabs(idx).hwnd
    fn = g_Tabs(idx).FullName
    hasFile = (InStr(fn, "\") > 0 Or IsWebPath(fn))
    isLocal = (InStr(fn, "\") > 0 And Not IsWebPath(fn))

    Set cb = NewPopup()
    AddItem cb, "&Close", "close"
    AddItem cb, "Close &Other Tabs", "closeothers", , , g_TabCount > 1
    AddItem cb, "Close Tabs to the &Left", "closeleft", , , idx > 0
    AddItem cb, "Close Tabs to the &Right", "closeright", , , idx < g_TabCount - 1
    AddItem cb, "Close &All Tabs", "closeall"
    AddItem cb, "&Save", "save", 3, True
    AddItem cb, "Save &As...", "saveas"
    AddItem cb, "Save All", "saveall"
    AddItem cb, "Re&name...", "rename", , True, isLocal
    AddItem cb, "Copy Full &Path", "copypath", 19, , hasFile
    AddItem cb, "Open Containing &Folder", "openfolder", 23, , isLocal

    Set sm = cb.Controls.Add(Type:=msoControlPopup, Temporary:=True)
    sm.Caption = "Tab Colo&r"
    sm.beginGroup = True
    names = Array("No Color", "Red", "Orange", "Yellow", "Green", "Teal", "Blue", "Purple", "Gray")
    colors = Array(-1, RGB(209, 52, 56), RGB(247, 99, 12), RGB(255, 185, 0), RGB(16, 124, 16), _
                   RGB(0, 153, 153), RGB(0, 120, 212), RGB(136, 23, 152), RGB(122, 117, 116))
    For i = 0 To UBound(names)
        AddItem sm, CStr(names(i)), "color:" & colors(i), , (i = 1), True, (g_Tabs(idx).Color = colors(i))
    Next i

    cb.ShowPopup
End Sub

' Right-click on empty bar space.
Public Sub ShowBarMenu()
    Dim cb As CommandBar
    g_MenuHwnd = 0
    Set cb = NewPopup()
    AddItem cb, "&New Workbook", "new", 18
    AddItem cb, "&Open...", "open", 23
    AddItem cb, "Save All", "saveall", 3, True, g_TabCount > 0
    AddItem cb, "Close All Tabs", "closeall", , , g_TabCount > 0
    AddItem cb, "Workbook Tabs O&ptions...", "options", , True
    AddItem cb, "&Hide Tab Bar", "hidebar"
    cb.ShowPopup
End Sub

' The chevron at the right end of the bar when not every tab fits.
Public Sub ShowAllTabsMenu()
    Dim cb As CommandBar, i As Long
    g_MenuHwnd = 0
    Set cb = NewPopup()
    For i = 0 To g_TabCount - 1
        AddItem cb, Replace(g_Tabs(i).Caption, "&", "&&"), "goto:" & CStr(g_Tabs(i).hwnd), , , True, (i = g_ActiveIdx)
    Next i
    cb.ShowPopup
End Sub

Public Sub DeleteMenus()
    If Not m_Popup Is Nothing Then m_Popup.Delete
    Set m_Popup = Nothing
End Sub
