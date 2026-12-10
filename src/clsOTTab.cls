VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsOTTab"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'==============================================================================
' Workbook Tabs for Excel - the labels that make up one tab on the bar, and their
' mouse events. Mouse positions are passed on in bar coordinates (points).
'==============================================================================
Option Explicit

Public WithEvents Bg As MSForms.Label      ' tab background
Attribute Bg.VB_VarHelpID = -1
Public WithEvents Txt As MSForms.Label     ' caption text
Attribute Txt.VB_VarHelpID = -1
Public WithEvents Glyph As MSForms.Label   ' close button / unsaved dot
Attribute Glyph.VB_VarHelpID = -1
Public Acc As MSForms.Label                ' accent line on the active tab
Public Sep As MSForms.Label                ' separator line between tabs

Public Idx As Long                         ' index into g_Tabs, -1 = unused
Public GlyphMode As Long                   ' 0 blank, 1 close button, 2 unsaved dot
Public PosX As Single
Public PosW As Single

Public Sub HideAll()
    Bg.Visible = False
    Txt.Visible = False
    Glyph.Visible = False
    Acc.Visible = False
    Sep.Visible = False
    Idx = -1
End Sub

'--- background ---
Private Sub Bg_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Idx >= 0 Then g_Bar.TabMouseDown Idx, Button, Bg.Left + X, False
End Sub
Private Sub Bg_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Idx >= 0 Then g_Bar.TabMouseMove Idx, Button, Bg.Left + X, False
End Sub
Private Sub Bg_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Idx >= 0 Then g_Bar.TabMouseUp Idx, Button, Bg.Left + X, False
End Sub
Private Sub Bg_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    If Idx >= 0 Then g_Bar.TabDblClick Idx
End Sub

'--- caption ---
Private Sub Txt_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Idx >= 0 Then g_Bar.TabMouseDown Idx, Button, Txt.Left + X, False
End Sub
Private Sub Txt_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Idx >= 0 Then g_Bar.TabMouseMove Idx, Button, Txt.Left + X, False
End Sub
Private Sub Txt_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Idx >= 0 Then g_Bar.TabMouseUp Idx, Button, Txt.Left + X, False
End Sub
Private Sub Txt_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    If Idx >= 0 Then g_Bar.TabDblClick Idx
End Sub

'--- close button ---
Private Sub Glyph_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    ' Only a visible close button closes; elsewhere it acts like the tab.
    If Idx >= 0 Then g_Bar.TabMouseDown Idx, Button, Glyph.Left + X, (GlyphMode = 1)
End Sub
Private Sub Glyph_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Idx >= 0 Then g_Bar.TabMouseMove Idx, Button, Glyph.Left + X, (GlyphMode = 1)
End Sub
Private Sub Glyph_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Dim inside As Boolean
    inside = (X >= 0 And X <= Glyph.Width And Y >= 0 And Y <= Glyph.Height) And (GlyphMode = 1)
    If Idx >= 0 Then g_Bar.TabMouseUp Idx, Button, Glyph.Left + X, inside
End Sub
