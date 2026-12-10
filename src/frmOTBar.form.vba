'==============================================================================
' Workbook Tabs for Excel - the tab bar.
' A borderless UserForm that modOTHost turns into a child window of the
' active Excel window. Every control is created in code, so the form needs
' no designer layout. Sizes are in points.
'==============================================================================
Option Explicit

Private Const PAD_L As Single = 9           ' caption inset from the tab's left edge
Private Const PAD_R As Single = 3
Private Const GLYPH_W As Single = 14        ' close button width
Private Const MIN_TAB_W As Single = 64
Private Const MAX_TAB_W As Single = 190
Private Const FIXED_TAB_W As Single = 140
Private Const BTN_W As Single = 20          ' "+" and chevron buttons
Private Const LEFT_GAP As Single = 3
Private Const ACCENT_H As Single = 2
Private Const LINE_H As Single = 0.75
Private Const DRAG_START As Single = 6

Private Const FONT_TEXT As String = "Segoe UI"
Private Const FONT_ICONS As String = "Segoe MDL2 Assets"

Private m_Tabs As Collection                ' pool of clsOTTab, reused between renders
Private m_Measure As MSForms.Label          ' hidden, AutoSize: measures text
Private m_Line As MSForms.Label             ' divider between bar and grid
Private m_Marker As MSForms.Label           ' drop position while dragging
Private WithEvents btnNew As MSForms.Label
Private WithEvents btnMore As MSForms.Label

Private m_First As Long                     ' first tab shown (when they don't all fit)
Private m_VisCount As Long                  ' tabs shown
Private m_Overflow As Boolean
Private m_TextH As Single
Private m_CloseH As Single
Private m_DotH As Single
Private m_BtnH As Single

Private m_HoverIdx As Long
Private m_HoverGlyph As Boolean
Private m_HoverBtn As Long                  ' 0 none, 1 new, 2 more
Private m_DownIdx As Long
Private m_DownX As Single
Private m_DownGlyph As Boolean
Private m_Dragging As Boolean
Private m_DropSlot As Long
Private m_StaleTicks As Long                ' timer ticks with m_DownIdx set but no button down
Private m_MiddleIdx As Long                 ' tab the middle button went down on

'==============================================================================
' Set-up
'==============================================================================
Private Sub UserForm_Initialize()
    ' StartUpPosition is Manual (set when the add-in is built), so this keeps
    ' the form off-screen until modOTHost has turned it into a child window.
    Me.Caption = BarCaption()
    Me.Left = -30000
    Me.Top = -30000

    Set m_Tabs = New Collection
    m_HoverIdx = -1
    m_DownIdx = -1
    m_DropSlot = -1
    m_MiddleIdx = -1

    Set m_Line = NewLabel()
    m_Line.BackStyle = fmBackStyleOpaque

    Set m_Measure = NewLabel()
    m_Measure.Visible = False
    m_Measure.AutoSize = True
    m_TextH = MeasureHeight(FONT_TEXT, 9, "Wg")
    m_CloseH = MeasureHeight(FONT_ICONS, 7, ChrW(&HE8BB&))
    m_DotH = MeasureHeight(FONT_TEXT, 7, ChrW(&H25CF&))
    m_BtnH = MeasureHeight(FONT_ICONS, 9, ChrW(&HE710&))
    m_Measure.Font.Name = FONT_TEXT
    m_Measure.Font.Size = 9

    Set btnNew = NewLabel()
    With btnNew
        .Font.Name = FONT_ICONS
        .Font.Size = 9
        .Caption = ChrW(&HE710&)             ' plus sign
        .TextAlign = fmTextAlignCenter
        .ControlTipText = "New workbook"
    End With
    Set btnMore = NewLabel()
    With btnMore
        .Font.Name = FONT_ICONS
        .Font.Size = 9
        .Caption = ChrW(&HE70D&)             ' chevron down
        .TextAlign = fmTextAlignCenter
        .ControlTipText = "All tabs"
        .Visible = False
    End With

    Set m_Marker = NewLabel()
    m_Marker.BackStyle = fmBackStyleOpaque
    m_Marker.Visible = False

    ApplyPalette
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then Cancel = True
End Sub

Public Sub ApplyPalette()
    Me.BackColor = g_Pal.BarBack
    m_Line.BackColor = g_Pal.BarLine
    m_Marker.BackColor = g_Pal.Accent
    btnNew.ForeColor = g_Pal.Text
    btnMore.ForeColor = g_Pal.Text
End Sub

Private Function NewLabel() As MSForms.Label
    Dim l As MSForms.Label
    Set l = Me.Controls.Add("Forms.Label.1")
    With l
        .BackStyle = fmBackStyleTransparent
        .BorderStyle = fmBorderStyleNone
        .SpecialEffect = fmSpecialEffectFlat
        .WordWrap = False
        .AutoSize = False
        .Font.Name = FONT_TEXT
        .Font.Size = 9
        .Caption = vbNullString
    End With
    Set NewLabel = l
End Function

Private Function MeasureHeight(ByVal fontName As String, ByVal fontSize As Single, ByVal s As String) As Single
    m_Measure.Font.Name = fontName
    m_Measure.Font.Size = fontSize
    m_Measure.Caption = s
    MeasureHeight = m_Measure.Height
End Function

Private Function MeasureText(ByVal s As String) As Single
    m_Measure.Caption = s
    MeasureText = m_Measure.Width
End Function

' Shorten s with an ellipsis so that it fits in maxW points.
Private Function FitText(ByVal s As String, ByVal fullW As Single, ByVal maxW As Single) As String
    Dim lo As Long, hi As Long, m As Long, ell As String
    If fullW < 0 Then fullW = MeasureText(s)
    If fullW <= maxW Then FitText = s: Exit Function
    ell = ChrW(&H2026&)
    lo = 0
    hi = Len(s)
    Do While lo < hi
        m = (lo + hi + 1) \ 2
        If MeasureText(Left$(s, m) & ell) <= maxW Then lo = m Else hi = m - 1
    Loop
    FitText = RTrim$(Left$(s, lo)) & ell
End Function

Private Function TabCtl(ByVal slot As Long) As clsOTTab
    Dim t As clsOTTab
    Do While m_Tabs.Count <= slot
        Set t = New clsOTTab
        Set t.Bg = NewLabel()
        t.Bg.BackStyle = fmBackStyleOpaque
        Set t.Acc = NewLabel()
        t.Acc.BackStyle = fmBackStyleOpaque
        Set t.Sep = NewLabel()
        t.Sep.BackStyle = fmBackStyleOpaque
        Set t.Txt = NewLabel()
        Set t.Glyph = NewLabel()
        t.Glyph.TextAlign = fmTextAlignCenter
        t.Idx = -1
        m_Tabs.Add t
        m_Marker.ZOrder fmZOrderFront
    Loop
    Set TabCtl = m_Tabs(slot + 1)
End Function

'==============================================================================
' Layout
'==============================================================================
Public Sub Render()
    Dim W As Single, H As Single, avail As Single, total As Single, x As Single
    Dim nat() As Single, n As Long, i As Long, slot As Long, t As clsOTTab
    On Error GoTo Fail
    W = Me.InsideWidth
    H = Me.InsideHeight
    If W < 20 Or H < 8 Then Exit Sub
    n = g_TabCount

    If g_Opt.AtBottom Then m_Line.Move 0, 0, W, LINE_H Else m_Line.Move 0, H - LINE_H, W, LINE_H

    avail = W - LEFT_GAP - BTN_W - 4
    m_VisCount = n
    m_Overflow = False
    If n > 0 Then
        ReDim nat(0 To n - 1)
        For i = 0 To n - 1
            If g_Opt.FixedWidth Then
                nat(i) = FIXED_TAB_W
            Else
                If g_Tabs(i).TextW < 0 Then g_Tabs(i).TextW = MeasureText(g_Tabs(i).Caption)
                nat(i) = g_Tabs(i).TextW + PAD_L + GLYPH_W + PAD_R + 4
                If nat(i) < MIN_TAB_W Then nat(i) = MIN_TAB_W
                If nat(i) > MAX_TAB_W Then nat(i) = MAX_TAB_W
            End If
            total = total + nat(i)
        Next i
        If total > avail Then
            If avail / n >= MIN_TAB_W Then
                ShrinkToFit nat, n, avail
            Else
                ' Not even the minimum width fits: show a window of tabs
                ' around the active one, plus a chevron that lists them all.
                m_Overflow = True
                avail = avail - BTN_W
                If avail < 1 Then avail = 1     ' very narrow window: never a negative width
                m_VisCount = Int(avail / MIN_TAB_W)
                If m_VisCount < 1 Then m_VisCount = 1
                If m_VisCount > n Then m_VisCount = n
                If g_ActiveIdx >= 0 Then
                    If g_ActiveIdx < m_First Then m_First = g_ActiveIdx
                    If g_ActiveIdx > m_First + m_VisCount - 1 Then m_First = g_ActiveIdx - m_VisCount + 1
                End If
            End If
        End If
    End If
    If Not m_Overflow Then m_First = 0
    If m_First > n - m_VisCount Then m_First = n - m_VisCount
    If m_First < 0 Then m_First = 0
    If m_Overflow Then
        For i = m_First To m_First + m_VisCount - 1
            nat(i) = avail / m_VisCount
        Next i
    End If

    x = LEFT_GAP
    For slot = 0 To m_VisCount - 1
        i = m_First + slot
        Set t = TabCtl(slot)
        t.Idx = i
        t.PosX = x
        t.PosW = nat(i)
        LayoutTab t, H
        x = x + nat(i)
    Next slot
    For slot = m_VisCount + 1 To m_Tabs.Count
        m_Tabs(slot).HideAll
    Next slot

    btnNew.Move x + 3, (H - m_BtnH) / 2, BTN_W, m_BtnH
    btnNew.Visible = True
    If m_Overflow Then
        btnMore.Move W - BTN_W - 3, (H - m_BtnH) / 2, BTN_W, m_BtnH
        btnMore.Visible = True
    Else
        btnMore.Visible = False
    End If
    PaintAll
    Exit Sub
Fail:
End Sub

' Squeeze the widest tabs first until the total fits in avail.
Private Sub ShrinkToFit(nat() As Single, ByVal n As Long, ByVal avail As Single)
    Dim fixedTab() As Boolean, remaining As Single, cnt As Long, cap As Single, i As Long, changed As Boolean
    ReDim fixedTab(0 To n - 1)
    remaining = avail
    cnt = n
    Do
        changed = False
        cap = remaining / cnt
        For i = 0 To n - 1
            If Not fixedTab(i) Then
                If nat(i) <= cap Then
                    fixedTab(i) = True
                    remaining = remaining - nat(i)
                    cnt = cnt - 1
                    changed = True
                End If
            End If
        Next i
    Loop While changed And cnt > 0
    If cnt > 0 Then
        cap = remaining / cnt
        For i = 0 To n - 1
            If Not fixedTab(i) Then nat(i) = cap
        Next i
    End If
End Sub

Private Sub LayoutTab(ByVal t As clsOTTab, ByVal H As Single)
    Dim i As Long, textW As Single
    i = t.Idx
    textW = t.PosW - PAD_L - GLYPH_W - PAD_R - 2
    If textW < 6 Then textW = 6
    t.Txt.Caption = FitText(g_Tabs(i).Caption, g_Tabs(i).TextW, textW)
    t.Txt.Move t.PosX + PAD_L, (H - m_TextH) / 2, textW, m_TextH
    t.Sep.Move t.PosX + t.PosW - LINE_H, H * 0.25, LINE_H, H * 0.5
    t.Bg.ControlTipText = g_Tabs(i).Tip
    t.Txt.ControlTipText = g_Tabs(i).Tip
    t.Glyph.ControlTipText = "Close"
    t.Bg.Visible = True
    t.Txt.Visible = True
    t.Glyph.Visible = True
End Sub

'==============================================================================
' Painting (colours and glyphs only - no re-measuring)
'==============================================================================
Public Sub PaintAll()
    Dim slot As Long, H As Single
    On Error Resume Next
    H = Me.InsideHeight
    For slot = 1 To m_VisCount
        If slot > m_Tabs.Count Then Exit For
        PaintTab m_Tabs(slot), H
    Next slot
    PaintButtons
End Sub

Private Sub PaintTab(ByVal t As clsOTTab, ByVal H As Single)
    Dim i As Long, isActive As Boolean, isHover As Boolean, col As Long
    Dim back As Long, fore As Long, mode As Long, gx As Single
    i = t.Idx
    If i < 0 Or i >= g_TabCount Then Exit Sub
    isActive = (i = g_ActiveIdx)
    isHover = (i = m_HoverIdx) And Not m_Dragging
    col = g_Tabs(i).Color

    If isActive Then
        back = g_Pal.ActiveBack
        fore = g_Pal.ActiveText
    ElseIf col >= 0 Then
        If isHover Then back = BlendColor(col, g_Pal.BarBack, 0.62) Else back = BlendColor(col, g_Pal.BarBack, 0.45)
        fore = ContrastText(back)
    ElseIf isHover Then
        back = g_Pal.HoverBack
        fore = g_Pal.Text
    Else
        back = g_Pal.BarBack
        fore = g_Pal.Text
    End If

    ' The active tab runs into the grid; the others stop at the divider line.
    If isActive Then
        t.Bg.Move t.PosX, 0, t.PosW, H
    ElseIf g_Opt.AtBottom Then
        t.Bg.Move t.PosX, LINE_H, t.PosW, H - LINE_H
    Else
        t.Bg.Move t.PosX, 0, t.PosW, H - LINE_H
    End If
    t.Bg.BackColor = back
    t.Txt.ForeColor = fore

    If isActive Then
        If col >= 0 Then t.Acc.BackColor = col Else t.Acc.BackColor = g_Pal.Accent
        If g_Opt.AtBottom Then
            t.Acc.Move t.PosX, H - ACCENT_H, t.PosW, ACCENT_H
        Else
            t.Acc.Move t.PosX, 0, t.PosW, ACCENT_H
        End If
        t.Acc.Visible = True
    Else
        t.Acc.Visible = False
    End If

    ' Close button on the active and hovered tabs; a dot marks unsaved changes.
    If g_Tabs(i).Dirty And Not isHover Then
        mode = 2
    ElseIf isActive Or isHover Then
        mode = 1
    Else
        mode = 0
    End If
    gx = t.PosX + t.PosW - GLYPH_W - PAD_R
    t.GlyphMode = mode
    With t.Glyph
        Select Case mode
        Case 1
            If .Font.Name <> FONT_ICONS Then .Font.Name = FONT_ICONS
            .Font.Size = 7
            .Caption = ChrW(&HE8BB&)
            .Move gx, (H - m_CloseH) / 2, GLYPH_W, m_CloseH
        Case 2
            If .Font.Name <> FONT_TEXT Then .Font.Name = FONT_TEXT
            .Font.Size = 7
            .Caption = ChrW(&H25CF&)
            .Move gx, (H - m_DotH) / 2, GLYPH_W, m_DotH
        Case Else
            .Caption = vbNullString
            .Move gx, (H - m_CloseH) / 2, GLYPH_W, m_CloseH
        End Select
        .ForeColor = fore
        If mode = 1 And isHover And m_HoverGlyph Then
            .BackStyle = fmBackStyleOpaque
            If isActive Then .BackColor = g_Pal.GlyphHoverActive Else .BackColor = g_Pal.GlyphHover
        Else
            .BackStyle = fmBackStyleTransparent
        End If
    End With

    t.Sep.BackColor = g_Pal.Separator
    t.Sep.Visible = Not (isActive Or isHover Or col >= 0 Or Highlighted(i + 1))
End Sub

Private Function Highlighted(ByVal i As Long) As Boolean
    If i < 0 Or i >= g_TabCount Then Exit Function
    Highlighted = (i = g_ActiveIdx) Or (i = m_HoverIdx And Not m_Dragging) Or (g_Tabs(i).Color >= 0)
End Function

Private Sub PaintButtons()
    PaintButton btnNew, (m_HoverBtn = 1)
    PaintButton btnMore, (m_HoverBtn = 2)
End Sub

Private Sub PaintButton(ByVal b As MSForms.Label, ByVal hot As Boolean)
    If hot Then
        b.BackStyle = fmBackStyleOpaque
        b.BackColor = g_Pal.HoverBack
    Else
        b.BackStyle = fmBackStyleTransparent
    End If
End Sub

Private Sub RepaintIdx(ByVal idx As Long)
    Dim slot As Long
    If idx < m_First Or idx >= m_First + m_VisCount Then Exit Sub
    slot = idx - m_First + 1
    If slot >= 1 And slot <= m_Tabs.Count Then PaintTab m_Tabs(slot), Me.InsideHeight
End Sub

'==============================================================================
' Hover
'==============================================================================
Private Sub SetHover(ByVal idx As Long, ByVal onGlyph As Boolean)
    Dim old As Long
    If idx = m_HoverIdx And onGlyph = m_HoverGlyph Then Exit Sub
    old = m_HoverIdx
    m_HoverIdx = idx
    m_HoverGlyph = onGlyph
    RepaintIdx old
    RepaintIdx old - 1
    If idx <> old Then
        RepaintIdx idx
        RepaintIdx idx - 1
    End If
End Sub

Private Sub SetBtnHover(ByVal b As Long)
    If b = m_HoverBtn Then Exit Sub
    m_HoverBtn = b
    PaintButtons
End Sub

' Called by the timer: clear hover once the pointer has left the bar.
Public Sub TickHover()
    If m_DownIdx >= 0 Then
        ' The release of a press or drag can get lost (Alt+Tab mid-drag takes
        ' the mouse capture away). Once no button has been down for two
        ' ticks, drop the press so the drag marker and hover don't stick.
        ' (Both buttons are checked: GetAsyncKeyState reads the physical
        ' buttons, which are swapped for left-handed mice.)
        If apiGetAsyncKeyState(&H1) >= 0 And apiGetAsyncKeyState(&H2) >= 0 Then
            m_StaleTicks = m_StaleTicks + 1
            If m_StaleTicks >= 1 Then CancelPress
        Else
            m_StaleTicks = 0
        End If
        Exit Sub
    End If
    If m_HoverIdx < 0 And m_HoverBtn = 0 Then Exit Sub
    If Not CursorOverBar() Then
        SetHover -1, False
        SetBtnHover 0
    End If
End Sub

'==============================================================================
' Mouse on tabs (called from clsOTTab; x is in bar coordinates)
'==============================================================================
Public Sub TabMouseDown(ByVal idx As Long, ByVal Button As Integer, ByVal x As Single, ByVal onGlyph As Boolean)
    If Button = 1 Then
        m_DownIdx = idx
        m_DownX = x
        m_DownGlyph = onGlyph
        m_Dragging = False
        m_DropSlot = -1
        m_StaleTicks = 0
    ElseIf Button = 4 Then
        m_MiddleIdx = idx
    End If
End Sub

Private Sub CancelPress()
    m_DownIdx = -1
    m_Dragging = False
    m_DropSlot = -1
    m_StaleTicks = 0
    m_Marker.Visible = False
    PaintAll
End Sub

' True when bar position x (points) is on tab idx and the pointer is on the bar.
Private Function OverTab(ByVal idx As Long, ByVal x As Single) As Boolean
    Dim t As clsOTTab
    If idx < m_First Or idx >= m_First + m_VisCount Then Exit Function
    Set t = m_Tabs(idx - m_First + 1)
    If x < t.PosX Or x >= t.PosX + t.PosW Then Exit Function
    OverTab = CursorOverBar()
End Function

Public Sub TabMouseMove(ByVal idx As Long, ByVal Button As Integer, ByVal x As Single, ByVal onGlyph As Boolean)
    If (Button And 1) <> 0 And m_DownIdx >= 0 Then
        If Not m_Dragging And Not m_DownGlyph And g_TabCount > 1 Then
            If Abs(x - m_DownX) >= DRAG_START Then
                m_Dragging = True
                PaintAll
            End If
        End If
        If m_Dragging Then ShowDropMarker x
        Exit Sub
    End If
    SetBtnHover 0
    SetHover idx, onGlyph
End Sub

Public Sub TabMouseUp(ByVal idx As Long, ByVal Button As Integer, ByVal x As Single, ByVal onGlyph As Boolean)
    Dim h As LongPtr, downIdx As Long, dragged As Boolean
    If idx < 0 Or idx >= g_TabCount Then Exit Sub
    h = g_Tabs(idx).hwnd
    Select Case Button
    Case 1
        downIdx = m_DownIdx
        dragged = m_Dragging
        m_DownIdx = -1
        m_Dragging = False
        m_Marker.Visible = False
        If dragged Then
            If m_DropSlot >= 0 And downIdx >= 0 Then MoveTab downIdx, m_DropSlot
            m_DropSlot = -1
            PaintAll
            FocusGrid
        ElseIf downIdx = idx Then
            If m_DownGlyph Then
                If onGlyph Then QueueCommand "close", h Else ReleaseFocusFromBar
            Else
                QueueCommand "activate", h
            End If
        Else
            ReleaseFocusFromBar
        End If
    Case 4
        ' Like a browser: only when pressed and released on the same tab.
        If g_Opt.MiddleClose And m_MiddleIdx = idx Then
            If OverTab(idx, x) Then QueueCommand "close", h
        End If
        m_MiddleIdx = -1
    Case 2
        ShowTabMenu idx
    End Select
End Sub

Public Sub TabDblClick(ByVal idx As Long)
    If idx < 0 Or idx >= g_TabCount Then Exit Sub
    If g_Opt.DblClickClose Then QueueCommand "close", g_Tabs(idx).hwnd
End Sub

Private Sub ShowDropMarker(ByVal x As Single)
    Dim s As Long, slot As Long, t As clsOTTab, mx As Single
    s = m_VisCount
    For slot = 1 To m_VisCount
        Set t = m_Tabs(slot)
        If x < t.PosX + t.PosW / 2 Then
            s = slot - 1
            Exit For
        End If
    Next slot
    m_DropSlot = m_First + s
    If s < m_VisCount Then
        mx = m_Tabs(s + 1).PosX
    Else
        Set t = m_Tabs(m_VisCount)
        mx = t.PosX + t.PosW
    End If
    m_Marker.Move mx - 1, 2, 2, Me.InsideHeight - 4
    m_Marker.Visible = True
    m_Marker.ZOrder fmZOrderFront
End Sub

'==============================================================================
' Mouse on empty bar space and the buttons
'==============================================================================
Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If (Button And 1) <> 0 And m_DownIdx >= 0 Then
        If m_Dragging Then ShowDropMarker X
        Exit Sub
    End If
    SetHover -1, False
    SetBtnHover 0
End Sub

Private Sub UserForm_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button = 1 And m_DownIdx >= 0 Then
        ' A drag that ended over empty space.
        TabMouseUp m_DownIdx, 1, X, False
    ElseIf Button = 2 Then
        ShowBarMenu
    Else
        ReleaseFocusFromBar
    End If
End Sub

Private Sub UserForm_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    If g_Opt.DblClickNew Then QueueCommand "new", 0
End Sub

Private Sub btnNew_Click()
    QueueCommand "new", 0
End Sub

Private Sub btnNew_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    SetHover -1, False
    SetBtnHover 1
End Sub

Private Sub btnMore_Click()
    ShowAllTabsMenu
End Sub

Private Sub btnMore_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    SetHover -1, False
    SetBtnHover 2
End Sub
