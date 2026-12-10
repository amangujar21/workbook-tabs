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

Public Function HostInit(ByVal barCaption As String) As Boolean
    g_BarHwnd = apiFindWindow("ThunderDFrame", barCaption)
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
    ' The timer belongs to the bar window, so it dies with the bar.
    apiSetTimer g_BarHwnd, TIMER_ID, TIMER_MS, AddressOf OT_TimerProc
    HostInit = True
End Function

' Stop the timer and give the grid its space back. Call before unloading the bar.
Public Sub HostStop()
    If g_BarHwnd <> 0 Then apiKillTimer g_BarHwnd, TIMER_ID
    HostPark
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
    If barW < 60 Or (r.Bottom - r.Top) < bandPx * 3 Then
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

' Runs every TIMER_MS. Only cheap window checks here; anything that touches
' the Excel object model is queued with Application.OnTime instead.
Public Sub HostTick()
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
    Dim wp As OT_PLACEMENT, cur As OT_PLACEMENT
    If src = 0 Or dst = 0 Or src = dst Then Exit Sub
    If apiIsWindow(src) = 0 Or apiIsWindow(dst) = 0 Then Exit Sub
    If apiIsIconic(src) <> 0 Then Exit Sub
    wp.Length = LenB(wp)
    If apiGetWindowPlacement(src, wp) = 0 Then Exit Sub
    cur.Length = LenB(cur)
    apiGetWindowPlacement dst, cur
    If wp.ShowCmd = SW_SHOWMAXIMIZED Then
        If cur.ShowCmd = SW_SHOWMAXIMIZED And SameRect(cur.NormalPosition, wp.NormalPosition) Then Exit Sub
    Else
        wp.ShowCmd = SW_SHOWNOACTIVATE
        If cur.ShowCmd = SW_SHOWNORMAL And SameRect(cur.NormalPosition, wp.NormalPosition) Then Exit Sub
    End If
    wp.Flags = 0
    apiSetWindowPlacement dst, wp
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
