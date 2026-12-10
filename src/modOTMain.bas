Attribute VB_Name = "modOTMain"
'==============================================================================
' Workbook Tabs for Excel - a tabbed workbook bar, written in plain VBA.
'
' Entry points: start-up and shut-down, the window timer, keyboard shortcuts,
' ribbon callbacks and menu clicks. Everything Excel calls by name lives here.
'==============================================================================
Option Explicit

Public Const OT_VERSION As String = "1.0.0"
Public Const OT_BAR_CAPTION As String = "WorkbookTabsBar{5D1C7A3E}"

Public g_Bar As frmOTBar
Public g_ShuttingDown As Boolean
Public g_InShutdown As Boolean

Private m_AppEvents As clsOTAppEvents
Private m_Ribbon As IRibbonUI
Private m_Uninstalling As Boolean
Private m_ReviveScheduled As Boolean
Private m_Started As Boolean
Private m_KeysApplied As Boolean

'==============================================================================
' Start-up / shut-down (called from ThisWorkbook)
'==============================================================================
Public Sub OT_Startup()
    On Error GoTo Fail
    m_Started = True
    g_ShuttingDown = False
    m_KeysApplied = False
    LoadOptions
    LoadPalette
    Set m_AppEvents = New clsOTAppEvents
    Set m_AppEvents.App = Application
    If g_Opt.ShowBar And Application.ActiveProtectedViewWindow Is Nothing Then BarCreate
    ApplyKeys
    RequestRefresh
    Exit Sub
Fail:
    ' Never let a start-up problem get in the way of Excel opening.
End Sub

Public Sub OT_Uninstall()
    ' Unticked in File > Options > Add-ins; Workbook_BeforeClose follows.
    m_Uninstalling = True
    StopHeartbeat True
    CancelScheduled True
End Sub

Public Sub OT_Shutdown()
    g_ShuttingDown = True
    g_InShutdown = True
    On Error Resume Next
    CancelScheduled False
    ApplyKeys
    BarDestroy
    DeleteMenus
    g_InShutdown = False
    ' The application events stay connected (they go when the add-in closes).
    ' Excel runs Workbook_BeforeClose before asking "Save changes?", so if
    ' you press Cancel there, Excel and this add-in stay open. The next
    ' event then calls ReviveSoon to start the add-in again.
End Sub

Public Sub ReviveSoon()
    ' OnTime, so nothing restarts while Excel is still closing things: if
    ' Excel is quitting, it drops the call.
    If m_ReviveScheduled Or m_Uninstalling Or Not g_ShuttingDown Then Exit Sub
    If Not Application.ActiveProtectedViewWindow Is Nothing Then Exit Sub
    On Error Resume Next
    Application.OnTime Now, MacroRef("OT_Revive")
    m_ReviveScheduled = (Err.Number = 0)
End Sub

Public Sub OT_Revive()
    m_ReviveScheduled = False
    If g_ShuttingDown And Not m_Uninstalling Then OT_Startup
End Sub

' A VBA reset of this project (End after an unhandled error, the Reset button,
' editing this add-in's code) clears every variable and unloads the bar, but
' Excel still calls the shortcut, ribbon, menu and OnTime procedures by name.
' They call this first, so the add-in starts again instead of running with
' empty options (and saving those over the user's own).
Private Function Running() As Boolean
    If Not m_Started And Not g_ShuttingDown Then OT_Startup
    Running = m_Started And Not g_ShuttingDown
End Function

Public Sub BarCreate()
    If Not g_Bar Is Nothing Then Exit Sub
    On Error GoTo Fail
    Dim prevActive As LongPtr
    prevActive = apiGetActiveWindow()
    Set g_Bar = New frmOTBar
    g_Bar.Show vbModeless
    If Not HostInit() Then GoTo Fail
    ' Show activated the form; give activation back to the Excel window.
    If prevActive <> 0 And prevActive <> g_BarHwnd Then
        If apiIsWindow(prevActive) <> 0 Then apiSetActiveWindow prevActive
    End If
    FocusGrid
    Exit Sub
Fail:
    BarDestroy
End Sub

Public Sub BarDestroy()
    On Error Resume Next
    HostStop
    If Not g_Bar Is Nothing Then Unload g_Bar
    Set g_Bar = Nothing
    HostRelease
    g_TabCount = 0
End Sub

' The bar window is destroyed along with its Excel window if that window
' closes while a macro has Application.EnableEvents = False (no event lets us
' move it out first). Its timer dies with it, so the next Excel event checks.
Public Function BarIsDead() As Boolean
    If g_Bar Is Nothing Then Exit Function
    If apiIsWindow(g_BarHwnd) = 0 Then
        BarIsDead = True
    ElseIf ClassNameOf(g_BarHwnd) <> "ThunderDFrame" Then
        BarIsDead = True
    End If
End Function

Public Sub RecoverBar()
    BarDestroy
    BarCreate
End Sub

Public Sub SetBarVisible(ByVal visible As Boolean)
    g_Opt.ShowBar = visible
    SaveOptions
    If visible Then
        BarCreate
        RefreshTabs
    Else
        BarDestroy
    End If
    ApplyKeys
End Sub

' Re-apply everything after the options dialog.
Public Sub ApplyOptions()
    LoadPalette
    ApplyKeys
    If g_Bar Is Nothing Then Exit Sub
    HostPark                      ' the bar may be moving above/below the grid
    g_Bar.ApplyPalette
    Dim i As Long
    For i = 0 To g_TabCount - 1
        g_Tabs(i).Caption = vbNullString   ' captions may change (file extensions)
    Next i
    RefreshTabs
End Sub

' Re-read the options from the registry (used by the test scripts).
Public Sub OT_ReloadOptions()
    Dim wasShown As Boolean
    wasShown = Not (g_Bar Is Nothing)
    LoadOptions
    If g_Opt.ShowBar <> wasShown Then SetBarVisible g_Opt.ShowBar Else ApplyOptions
End Sub

'==============================================================================
' Application.OnTime targets
'==============================================================================
' Excel only runs these when it is idle (never in break mode or Protected View).
' If one runs after OT_Shutdown, Excel did not quit after all: start again.
Public Sub OT_Heartbeat()
    On Error Resume Next
    If g_ShuttingDown Then
        OT_Revive
    ElseIf Running() Then
        HostHeartbeat
    End If
End Sub

Public Sub OT_DeferredRefresh()
    On Error Resume Next
    If g_ShuttingDown Then
        OT_Revive
    ElseIf Running() Then
        DeferredRefreshRun
    End If
End Sub

Public Sub OT_RunPending()
    On Error Resume Next
    If g_ShuttingDown Then
        OT_Revive
    ElseIf Running() Then
        RunPending
    End If
End Sub

'==============================================================================
' Keyboard shortcuts
'==============================================================================
Public Sub EnsureKeysApplied()
    If Not m_KeysApplied And Not g_ShuttingDown Then ApplyKeys
End Sub

Public Sub ApplyKeys()
    Dim i As Long, keysOn As Boolean
    ' OnKey raises error 1004 while a Protected View window is active.
    If Not Application.ActiveProtectedViewWindow Is Nothing Then Exit Sub
    On Error Resume Next
    keysOn = (Not g_ShuttingDown) And g_Opt.ShowBar
    If keysOn And g_Opt.CtrlTab Then
        Application.OnKey "^{TAB}", MacroRef("OT_NextTab")
        Application.OnKey "^+{TAB}", MacroRef("OT_PrevTab")
    Else
        Application.OnKey "^{TAB}"
        Application.OnKey "^+{TAB}"
    End If
    For i = 1 To 9
        If keysOn And g_Opt.AltNumber Then
            Application.OnKey "%" & i, MacroRef("OT_GoTab" & i)
        Else
            Application.OnKey "%" & i
        End If
    Next i
    m_KeysApplied = (Err.Number = 0) And (Not g_ShuttingDown)
End Sub

Public Sub OT_NextTab()
    On Error Resume Next
    If Running() Then StepTab 1
End Sub

Public Sub OT_PrevTab()
    On Error Resume Next
    If Running() Then StepTab -1
End Sub

Private Sub GoTabKey(ByVal n As Long)
    On Error Resume Next
    If Running() Then GoToTab n
End Sub

Public Sub OT_GoTab1(): GoTabKey 1: End Sub
Public Sub OT_GoTab2(): GoTabKey 2: End Sub
Public Sub OT_GoTab3(): GoTabKey 3: End Sub
Public Sub OT_GoTab4(): GoTabKey 4: End Sub
Public Sub OT_GoTab5(): GoTabKey 5: End Sub
Public Sub OT_GoTab6(): GoTabKey 6: End Sub
Public Sub OT_GoTab7(): GoTabKey 7: End Sub
Public Sub OT_GoTab8(): GoTabKey 8: End Sub
Public Sub OT_GoTab9(): GoTabKey 9: End Sub

'==============================================================================
' Menus
'==============================================================================
Public Sub OT_MenuClick()
    Dim cmd As String
    If Not Application.CommandBars.ActionControl Is Nothing Then
        cmd = Application.CommandBars.ActionControl.Parameter
    End If
    If Len(cmd) > 0 And Running() Then RunCommand cmd, g_MenuHwnd
End Sub

Public Sub ShowOptions()
    Dim f As frmOTOptions
    Set f = New frmOTOptions
    f.Show vbModal
    Unload f
End Sub

'==============================================================================
' Ribbon (View tab > Workbook Tabs group)
'==============================================================================
Public Sub OT_RibbonLoad(ribbon As IRibbonUI)
    Set m_Ribbon = ribbon
End Sub

' Start and Stop are always enabled. Greying one out by state would need
' m_Ribbon.InvalidateControl, and m_Ribbon is lost when this project is reset,
' which could leave Start greyed out while the bar is off.
Public Sub OT_RibbonButton(control As IRibbonControl)
    If Not Running() Then Exit Sub
    Select Case control.ID
        Case "otStart":    RunCommand "showbar", 0
        Case "otStop":     RunCommand "hidebar", 0
        Case "otNew":      RunCommand "new", 0
        Case "otSaveAll":  RunCommand "saveall", 0
        Case "otCloseAll": RunCommand "closeall", 0
        Case "otOptions":  RunCommand "options", 0
    End Select
End Sub

'==============================================================================
' Diagnostics, used by the test scripts.
'==============================================================================
Public Function OT_DebugState() As String
    Dim s As String, i As Long, r As OT_RECT
    s = "version=" & OT_VERSION & "; ribbon=" & (Not m_Ribbon Is Nothing) & "; bar=" & Hex$(g_BarHwnd) & "; host=" & Hex$(g_HostHwnd)
    s = s & "; parent=" & Hex$(apiGetParent(g_BarHwnd)) & "; tabs=" & g_TabCount & "; active=" & g_ActiveIdx
    If g_BarHwnd <> 0 And g_HostHwnd <> 0 Then
        r = RectInParent(g_BarHwnd, g_HostHwnd)
        s = s & "; barRect=" & r.Left & "," & r.Top & "," & r.Right & "," & r.Bottom
        r = RectInParent(apiFindWindowEx(g_HostHwnd, 0, "XLDESK", vbNullString), g_HostHwnd)
        s = s & "; deskRect=" & r.Left & "," & r.Top & "," & r.Right & "," & r.Bottom
        s = s & "; barVisible=" & apiIsWindowVisible(g_BarHwnd)
    End If
    If Not g_Bar Is Nothing Then s = s & "; inside=" & g_Bar.InsideWidth & "x" & g_Bar.InsideHeight
    For i = 0 To g_TabCount - 1
        s = s & vbLf & i & ": " & g_Tabs(i).Caption & " [" & Hex$(g_Tabs(i).hwnd) & "] dirty=" & g_Tabs(i).Dirty & " color=" & g_Tabs(i).Color
    Next i
    OT_DebugState = s
End Function

Public Sub OT_DebugShowViewTab()
    If Not m_Ribbon Is Nothing Then m_Ribbon.ActivateTabMso "TabView"
End Sub

' Preview another Office theme's colours (-1 = back to the real theme).
Public Sub OT_DebugTheme(ByVal theme As Long)
    LoadPalette theme
    If g_Bar Is Nothing Then Exit Sub
    g_Bar.ApplyPalette
    g_Bar.PaintAll
End Sub

Public Sub OT_DebugCommand(ByVal cmd As String, ByVal idx As Long)
    If idx >= 0 And idx < g_TabCount Then
        RunCommand cmd, g_Tabs(idx).hwnd
    Else
        RunCommand cmd, 0
    End If
End Sub
