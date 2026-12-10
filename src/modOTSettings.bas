Attribute VB_Name = "modOTSettings"
'==============================================================================
' Workbook Tabs for Excel - options, tab colours and the colour palette.
' Options live in HKCU\Software\VB and VBA Program Settings\Workbook Tabs.
'==============================================================================
Option Explicit
Option Private Module

Public Const OT_APP As String = "Workbook Tabs"
Private Const SEC_OPTIONS As String = "Options"
Private Const SEC_COLORS As String = "TabColors"

Public Type OT_OPTIONS
    ShowBar As Boolean          ' tab bar on/off
    AtBottom As Boolean         ' bar below the sheet instead of above it
    FixedWidth As Boolean       ' every tab the same width
    ShowExtension As Boolean    ' "Budget.xlsx" instead of "Budget"
    KeepPlacement As Boolean    ' switching tabs keeps the window where it is
    CtrlTab As Boolean          ' Ctrl+Tab / Ctrl+Shift+Tab follow the tab order
    AltNumber As Boolean        ' Alt+1..Alt+9 jump to a tab
    DblClickNew As Boolean      ' double-click empty bar space = new workbook
    DblClickClose As Boolean    ' double-click a tab = close it
    MiddleClose As Boolean      ' middle-click a tab = close it
End Type

Public Type OT_PALETTE
    BarBack As Long
    BarLine As Long
    Text As Long
    HoverBack As Long
    ActiveBack As Long
    ActiveText As Long
    Accent As Long
    Separator As Long
    GlyphHover As Long
    GlyphHoverActive As Long
End Type

Public g_Opt As OT_OPTIONS
Public g_Pal As OT_PALETTE

Public Sub LoadOptions()
    With g_Opt
        .ShowBar = ReadBool("ShowBar", True)
        .AtBottom = ReadBool("AtBottom", False)
        .FixedWidth = ReadBool("FixedWidth", False)
        .ShowExtension = ReadBool("ShowExtension", False)
        .KeepPlacement = ReadBool("KeepPlacement", True)
        .CtrlTab = ReadBool("CtrlTab", True)
        .AltNumber = ReadBool("AltNumber", True)
        .DblClickNew = ReadBool("DblClickNew", True)
        .DblClickClose = ReadBool("DblClickClose", False)
        .MiddleClose = ReadBool("MiddleClose", True)
    End With
End Sub

Public Sub SaveOptions()
    With g_Opt
        WriteBool "ShowBar", .ShowBar
        WriteBool "AtBottom", .AtBottom
        WriteBool "FixedWidth", .FixedWidth
        WriteBool "ShowExtension", .ShowExtension
        WriteBool "KeepPlacement", .KeepPlacement
        WriteBool "CtrlTab", .CtrlTab
        WriteBool "AltNumber", .AltNumber
        WriteBool "DblClickNew", .DblClickNew
        WriteBool "DblClickClose", .DblClickClose
        WriteBool "MiddleClose", .MiddleClose
    End With
End Sub

Private Function ReadBool(ByVal key As String, ByVal dflt As Boolean) As Boolean
    ReadBool = (GetSetting(OT_APP, SEC_OPTIONS, key, IIf(dflt, "1", "0")) = "1")
End Function

Private Sub WriteBool(ByVal key As String, ByVal v As Boolean)
    SaveSetting OT_APP, SEC_OPTIONS, key, IIf(v, "1", "0")
End Sub

'--- Tab colours, remembered per file ------------------------------------------
Public Function LookupTabColor(ByVal fullName As String) As Long
    Dim v As Double
    LookupTabColor = -1
    If Len(fullName) = 0 Then Exit Function
    v = Val(GetSetting(OT_APP, SEC_COLORS, LCase$(fullName), "-1"))
    If v >= 0 And v <= &HFFFFFF Then LookupTabColor = CLng(v)
End Function

Public Sub StoreTabColor(ByVal fullName As String, ByVal color As Long)
    If Len(fullName) = 0 Then Exit Sub
    If color < 0 Then
        ' DeleteSetting raises an error for a missing value, so check first.
        If Len(GetSetting(OT_APP, SEC_COLORS, LCase$(fullName), "")) > 0 Then
            DeleteSetting OT_APP, SEC_COLORS, LCase$(fullName)
        End If
    Else
        SaveSetting OT_APP, SEC_COLORS, LCase$(fullName), CStr(color)
    End If
End Sub

'--- Palette that matches the Office theme -------------------------------------
Public Sub LoadPalette(Optional ByVal forceTheme As Long = -1)
    Dim theme As Long
    ' 0 Colorful, 3 Dark Gray, 4 Black, 5 White, 6 Use system setting
    theme = ReadUserDword("Software\Microsoft\Office\16.0\Common", "UI Theme", 0)
    If forceTheme >= 0 Then theme = forceTheme
    If theme = 6 Then
        If ReadUserDword("Software\Microsoft\Windows\CurrentVersion\Themes\Personalize", "AppsUseLightTheme", 1) = 0 Then
            theme = 4
        Else
            theme = 0
        End If
    End If
    With g_Pal
        Select Case theme
        Case 3                                   ' Dark Gray
            .BarBack = RGB(82, 82, 82)
            .BarLine = RGB(66, 66, 66)
            .Text = RGB(240, 240, 240)
            .HoverBack = RGB(106, 106, 106)
            .Separator = RGB(122, 122, 122)
            .GlyphHover = RGB(136, 136, 136)
        Case 4                                   ' Black
            .BarBack = RGB(38, 38, 38)
            .BarLine = RGB(24, 24, 24)
            .Text = RGB(235, 235, 235)
            .HoverBack = RGB(62, 62, 62)
            .Separator = RGB(80, 80, 80)
            .GlyphHover = RGB(90, 90, 90)
        Case Else                                ' Colorful, White
            .BarBack = RGB(240, 240, 240)
            .BarLine = RGB(212, 212, 212)
            .Text = RGB(50, 50, 50)
            .HoverBack = RGB(220, 220, 220)
            .Separator = RGB(198, 198, 198)
            .GlyphHover = RGB(200, 200, 200)
        End Select
        .ActiveBack = RGB(255, 255, 255)
        .ActiveText = RGB(24, 24, 24)
        .GlyphHoverActive = RGB(225, 225, 225)
        .Accent = RGB(16, 124, 65)               ' Excel green
    End With
End Sub

' Mix colour a into colour b; t = 0 gives b, t = 1 gives a.
Public Function BlendColor(ByVal a As Long, ByVal b As Long, ByVal t As Double) As Long
    Dim r As Long, g As Long, bl As Long
    r = (a And &HFF&) * t + (b And &HFF&) * (1 - t)
    g = ((a \ &H100&) And &HFF&) * t + ((b \ &H100&) And &HFF&) * (1 - t)
    bl = ((a \ &H10000) And &HFF&) * t + ((b \ &H10000) And &HFF&) * (1 - t)
    BlendColor = RGB(r, g, bl)
End Function

' Black or white text, whichever reads better on the given background.
Public Function ContrastText(ByVal back As Long) As Long
    Dim lum As Double
    lum = 0.299 * (back And &HFF&) + 0.587 * ((back \ &H100&) And &HFF&) + 0.114 * ((back \ &H10000) And &HFF&)
    If lum > 150 Then ContrastText = RGB(24, 24, 24) Else ContrastText = RGB(245, 245, 245)
End Function
