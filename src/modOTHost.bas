Attribute VB_Name = "modOTHost"
'==============================================================================
' Workbook Tabs for Excel - puts the tab bar inside the active Excel window.
'
' Excel 2013 and later give every workbook window its own top-level window
' (class XLMAIN). The grid area of that window is a child called XLDESK. We
' shrink XLDESK by the height of the bar and place the bar (a borderless
' UserForm turned into a child window) in the gap. Excel puts XLDESK back
' whenever it re-lays out the window (resize, ribbon collapse, formula bar
' toggle...), so a 150 ms timer checks the rectangle and makes room again.
'
' The bar only ever lives in the active workbook window. When it is not
' needed it is parked inside a hidden window of our own, so closing an Excel
' window can never destroy it.
'==============================================================================
Option Explicit
Option Private Module

Private Const BAR_HEIGHT_PT As Double = 19.5
Private Const TIMER_ID As Long = 7311
Private Const TIMER_MS As Long = 150

Public g_BarHwnd As LongPtr          ' the tab bar window (UserForm)
Public g_HostHwnd As LongPtr         ' XLMAIN window showing the bar, 0 = parked
Public g_LastHostHwnd As LongPtr     ' previous host, used to place new windows
Private m_ParkHwnd As LongPtr        ' hidden STATIC window the bar parks in
Private m_DeskHwnd As LongPtr        ' XLDESK of the host
Private m_Expect As OT_RECT          ' XLDESK rectangle after we made room
Private m_BandPx As Long             ' room we made, in pixels (0 = none)
Private m_BandAtBottom As Boolean
Private m_LastBarW As Long
Private m_LastFg As LongPtr
Private m_InTick As Boolean
Private m_TimerOn As Boolean

' The bar's caption while it is still a top-level window. It includes the
' process ID, so another Excel instance starting at the same moment cannot
' pick up our form.
Public Function BarCaption() As String
    BarCaption = OT_BAR_CAPTION & "#" & CStr(apiGetCurrentProcessId())
End Function

Public Function HostInit() As Boolean
    InitWin32
    g_BarHwnd = apiFindWindow("ThunderDFrame", BarCaption())
    If g_BarHwnd = 0 Then Exit Function
    If m_ParkHwnd = 0 Then
        m_ParkHwnd = apiCreateWindowEx(0, "STATIC", "WorkbookTabsParking", WS_POPUP, 0, 0, 0, 0, 0, 0, 0, 0)
    End If
    If m_ParkHwnd = 0 Then Exit Function
    MakeChildWindow g_BarHwnd
    apiShowWindow g_BarHwnd, SW_HIDE
    apiSetParent g_BarHwnd, m_ParkHwnd
    g_HostHwnd = 0
    m_BandPx = 0
    m_LastBarW = 0
    m_LastFg = 0
    m_TimerOn = False
    If Not DebuggerRisk() Then StartTimer
    HostInit = True
End Function

' Stop the timer and give the grid its space back. Call before unloading the bar.
Public Sub HostStop()
    StopTimer
    HostPark
End Sub

'------------------------------------------------------------------------------
' The window timer and VBA break mode
'
' If a SetTimer callback fires while VBA is in break mode - in ANY open
' workbook or add-in, e.g. the user debugging their own macro - Excel crashes.
' No check inside the callback can prevent that. So the timer is stopped
' while a break is likely: when the VBA editor is visible, or a dialog box is
' active (an unhandled error shows its End/Debug box before break mode
' starts). Excel events and a deferred refresh start it again once that is
' over (HostWake).
' A Stop statement or breakpoint hit while the editor is hidden is not
' covered.
'------------------------------------------------------------------------------
Private Sub StartTimer()
    If m_TimerOn Or g_BarHwnd = 0 Then Exit Sub
    ' The timer belongs to the bar window, so it dies with the bar.
    m_TimerOn = (apiSetTimer(g_BarHwnd, TIMER_ID, TIMER_MS, AddressOf OT_TimerProc) <> 0)
End Sub

Private Sub StopTimer()
    If m_TimerOn And g_BarHwnd <> 0 Then apiKillTimer g_BarHwnd, TIMER_ID
    m_TimerOn = False
End Sub

Private Function DebuggerRisk() As Boolean
    Dim h As LongPtr
    Do
        h = apiFindWindowEx(0, h, "wndclass_desked_gsk", vbNullString)   ' VBA editor
        If h = 0 Then Exit Do
        If IsOwnProcess(h) Then
            If apiIsWindowVisible(h) <> 0 Then DebuggerRisk = True: Exit Function
            Exit Do
        End If
    Loop
    DebuggerRisk = (ClassNameOf(apiGetActiveWindow()) = "#32770")
End Function

' Called from Excel events and deferred calls, never from the timer. Starts
' the timer again when it is safe; until then does the timer's work.
Public Sub HostWake()
    If m_TimerOn Or g_BarHwnd = 0 Or g_ShuttingDown Then Exit Sub
    If DebuggerRisk() Then
        HostPoll
    Else
        StartTimer
    End If
End Sub

' Call after the bar has been unloaded.
Public Sub HostRelease()
    If m_ParkHwnd <> 0 Then apiDestroyWindow m_ParkHwnd
    m_ParkHwnd = 0
    g_BarHwnd = 0
    g_HostHwnd = 0
End Sub

Private Sub MakeChildWindow(ByVal h As LongPtr)
    Dim st As Long, ex As Long
    st = apiGetWindowLong(h, GWL_STYLE)
    st = st And Not (WS_POPUP Or WS_CAPTION Or WS_THICKFRAME Or WS_SYSMENU Or WS_MINIMIZEBOX Or WS_MAXIMIZEBOX)
    st = st Or WS_CHILD Or WS_CLIPSIBLINGS
    apiSetWindowLong h, GWL_STYLE, st
    ex = apiGetWindowLong(h, GWL_EXSTYLE)
    ex = ex And Not (WS_EX_DLGMODALFRAME Or WS_EX_WINDOWEDGE Or WS_EX_CLIENTEDGE Or WS_EX_STATICEDGE Or WS_EX_APPWINDOW)
    apiSetWindowLong h, GWL_EXSTYLE, ex
    apiSetWindowPos h, 0, 0, 0, 0, 0, SWP_NOMOVE Or SWP_NOSIZE Or SWP_NOZORDER Or SWP_NOACTIVATE Or SWP_FRAMECHANGED
End Sub

' Show the bar in hostHwnd (an XLMAIN window). Returns True if the bar's size changed.
Public Function HostAttach(ByVal hostHwnd As LongPtr) As Boolean
    If g_BarHwnd = 0 Then Exit Function
    If hostHwnd = 0 Then HostPark: Exit Function
    If hostHwnd <> g_HostHwnd Then
        HostPark
        If apiFindWindowEx(hostHwnd, 0, "XLDESK", vbNullString) = 0 Then Exit Function
        apiSetParent g_BarHwnd, hostHwnd
        g_HostHwnd = hostHwnd
        m_DeskHwnd = 0
        m_BandPx = 0
    End If
    HostAttach = HostLayout()
End Function

Public Sub HostPark()
    If g_BarHwnd = 0 Then Exit Sub
    If g_HostHwnd <> 0 Then
        If apiIsWindow(g_HostHwnd) <> 0 Then RestoreDesk
        g_LastHostHwnd = g_HostHwnd
    End If
    apiShowWindow g_BarHwnd, SW_HIDE
    If m_ParkHwnd <> 0 Then apiSetParent g_BarHwnd, m_ParkHwnd
    g_HostHwnd = 0
    m_DeskHwnd = 0
    m_BandPx = 0
End Sub

' Give XLDESK back the space we took, unless Excel already did.
Private Sub RestoreDesk()
    Dim r As OT_RECT
    If m_DeskHwnd = 0 Or m_BandPx = 0 Then Exit Sub
    If apiIsWindow(m_DeskHwnd) = 0 Then Exit Sub
    r = RectInParent(m_DeskHwnd, g_HostHwnd)
    If Not SameRect(r, m_Expect) Then Exit Sub
    If m_BandAtBottom Then
        r.Bottom = r.Bottom + m_BandPx
    Else
        r.Top = r.Top - m_BandPx
    End If
    apiSetWindowPos m_DeskHwnd, 0, r.Left, r.Top, r.Right - r.Left, r.Bottom - r.Top, SWP_NOZORDER Or SWP_NOACTIVATE
    m_BandPx = 0
End Sub

' Make room for the bar if Excel has re-laid out the window.
' Returns True when the bar's width changed (the caller re-renders the tabs).
Public Function HostLayout(Optional ByVal force As Boolean) As Boolean
    Dim r As OT_RECT, bandPx As Long, barY As Long, barW As Long
    If g_BarHwnd = 0 Or g_HostHwnd = 0 Then Exit Function
    If m_DeskHwnd = 0 Or apiIsWindow(m_DeskHwnd) = 0 Then
        m_DeskHwnd = apiFindWindowEx(g_HostHwnd, 0, "XLDESK", vbNullString)
        m_BandPx = 0
        If m_DeskHwnd = 0 Then Exit Function
    End If

    ' While the File screen (Backstage) is open Excel hides the grid and every
    ' other child window, the bar included. Leave everything alone until then.
    If apiIsWindowVisible(m_DeskHwnd) = 0 Then Exit Function

    r = RectInParent(m_DeskHwnd, g_HostHwnd)
    If m_BandPx > 0 Then
        If SameRect(r, m_Expect) Then
            If Not force Then
                If apiIsWindowVisible(g_BarHwnd) = 0 Then apiShowWindow g_BarHwnd, SW_SHOWNA
                Exit Function
            End If
            ' Forced re-layout: work from the rectangle Excel gave the grid.
            If m_BandAtBottom Then r.Bottom = r.Bottom + m_BandPx Else r.Top = r.Top - m_BandPx
        End If
    End If

    bandPx = CLng(BAR_HEIGHT_PT * WindowDpi(g_HostHwnd) / 72#)
    barW = r.Right - r.Left
    ' About 80 points wide at the least, at any DPI, so the bar always has room
    ' for one tab and its buttons.
    If barW < bandPx * 4 Or (r.Bottom - r.Top) < bandPx * 3 Then
        ' Window too small (or minimised): no bar, leave the grid alone.
        apiShowWindow g_BarHwnd, SW_HIDE
        m_BandPx = 0
        Exit Function
    End If

    m_BandAtBottom = g_Opt.AtBottom
    If m_BandAtBottom Then
        barY = r.Bottom - bandPx
        r.Bottom = r.Bottom - bandPx
    Else
        barY = r.Top
        r.Top = r.Top + bandPx
    End If
    apiSetWindowPos m_DeskHwnd, 0, r.Left, r.Top, barW, r.Bottom - r.Top, SWP_NOZORDER Or SWP_NOACTIVATE
    m_Expect = RectInParent(m_DeskHwnd, g_HostHwnd)
    m_BandPx = bandPx
    apiSetWindowPos g_BarHwnd, 0, r.Left, barY, barW, bandPx, SWP_NOACTIVATE Or SWP_SHOWWINDOW
    If barW <> m_LastBarW Or force Then
        m_LastBarW = barW
        HostLayout = True
    End If
End Function

' Runs every TIMER_MS.
Public Sub HostTick()
    If DebuggerRisk() Then
        StopTimer                   ' see "The window timer and VBA break mode"
        ' Excel runs this once VBA is idle again (never in break mode). It
        ' lays the bar out and restarts the timer if it is safe by then -
        ' e.g. after End in an error box, when no other event may follow.
        RequestRefresh
    Else
        HostPoll
    End If
End Sub

' Only cheap window checks here; anything that touches the Excel object model
' is queued with Application.OnTime instead.
Private Sub HostPoll()
    Dim fg As LongPtr
    If m_InTick Then Exit Sub
    m_InTick = True
    On Error GoTo Done
    If g_BarHwnd = 0 Then GoTo Done

    If g_HostHwnd <> 0 Then
        If apiIsWindow(g_HostHwnd) = 0 Then
            g_HostHwnd = 0
            m_DeskHwnd = 0
            m_BandPx = 0
            RequestRefresh
            GoTo Done
        End If
        If apiIsIconic(g_HostHwnd) = 0 Then
            If HostLayout() Then
                If Not g_Bar Is Nothing Then g_Bar.Render
            End If
        End If
        If Not g_Bar Is Nothing Then g_Bar.TickHover
        ' Clicking empty bar space leaves keyboard focus in the bar; give it
        ' back to the sheet once the mouse buttons are up.
        If BarHasFocus() Then
            If apiGetAsyncKeyState(&H1) >= 0 And apiGetAsyncKeyState(&H2) >= 0 And apiGetAsyncKeyState(&H4) >= 0 Then
                ReleaseFocusFromBar
            End If
        End If
    End If

    ' Catch window switches that Excel raised no event for.
    fg = apiGetForegroundWindow()
    If fg <> m_LastFg Then
        m_LastFg = fg
        If fg <> g_HostHwnd Then
            If IsOwnExcelMain(fg) Then RequestRefresh
        End If
    End If
Done:
    m_InTick = False
End Sub

' True when the mouse pointer is over the bar.
Public Function CursorOverBar() As Boolean
    Dim p As OT_POINT, r As OT_RECT
    If g_BarHwnd = 0 Or g_HostHwnd = 0 Then Exit Function
    apiGetCursorPos p
    apiGetWindowRect g_BarHwnd, r
    CursorOverBar = (p.X >= r.Left And p.X < r.Right And p.Y >= r.Top And p.Y < r.Bottom)
End Function

' Move window dst to the same place and state (normal/maximised) as src.
Public Sub MatchPlacement(ByVal src As LongPtr, ByVal dst As LongPtr)
    Dim wp As OT_PLACEMENT, cur As OT_PLACEMENT, rs As OT_RECT, rd As OT_RECT
    If src = 0 Or dst = 0 Or src = dst Then Exit Sub
    If apiIsWindow(src) = 0 Or apiIsWindow(dst) = 0 Then Exit Sub
    If apiIsIconic(src) <> 0 Then Exit Sub
    wp.Length = LenB(wp)
    If apiGetWindowPlacement(src, wp) = 0 Then Exit Sub
    cur.Length = LenB(cur)
    apiGetWindowPlacement dst, cur
    If wp.ShowCmd = SW_SHOWMAXIMIZED Then
        If cur.ShowCmd = SW_SHOWMAXIMIZED And SameRect(cur.NormalPosition, wp.NormalPosition) Then Exit Sub
        wp.Flags = 0
        apiSetWindowPlacement dst, wp
        Exit Sub
    End If

    ' A window snapped to half the screen (Win+Left/Right) is not where its
    ' placement says: that holds the size it had before it was snapped. So
    ' compare and copy the actual window rectangle.
    apiGetWindowRect src, rs
    apiGetWindowRect dst, rd
    If cur.ShowCmd = SW_SHOWNORMAL And SameRect(rs, rd) Then Exit Sub
    wp.ShowCmd = SW_SHOWNOACTIVATE
    wp.Flags = 0
    apiSetWindowPlacement dst, wp                 ' restore dst if it is maximised
    apiGetWindowRect dst, rd
    If Not SameRect(rs, rd) Then
        apiSetWindowPos dst, 0, rs.Left, rs.Top, rs.Right - rs.Left, rs.Bottom - rs.Top, SWP_NOZORDER Or SWP_NOACTIVATE
    End If
End Sub

Public Function BarHasFocus() As Boolean
    Dim f As LongPtr
    If g_BarHwnd = 0 Then Exit Function
    f = apiGetFocus()
    BarHasFocus = (f = g_BarHwnd) Or (apiIsChild(g_BarHwnd, f) <> 0) Or (apiGetActiveWindow() = g_BarHwnd)
End Function

' UserForm.Show makes the form the active window. Once it is a child of an
' Excel window that leaves Excel without keyboard focus, so hand it back.
Public Sub ReleaseFocusFromBar()
    If g_BarHwnd = 0 Then Exit Sub
    If apiGetActiveWindow() = g_BarHwnd Then
        If g_HostHwnd <> 0 Then apiSetActiveWindow g_HostHwnd
    End If
    If BarHasFocus() Then FocusGrid
End Sub

' Put keyboard focus back on the grid of the active workbook window.
Public Sub FocusGrid()
    Dim h As LongPtr, d As LongPtr, g As LongPtr
    If Application.ActiveWindow Is Nothing Then Exit Sub
    h = Application.ActiveWindow.hwnd
    If h = 0 Then Exit Sub
    d = apiFindWindowEx(h, 0, "XLDESK", vbNullString)
    If d <> 0 Then g = apiFindWindowEx(d, 0, "EXCEL7", vbNullString)
    If g <> 0 Then apiSetFocus g
End Sub
