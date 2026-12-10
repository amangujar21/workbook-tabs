'==============================================================================
' Workbook Tabs for Excel - options dialog. Controls are created in code.
'==============================================================================
Option Explicit

Private Const M As Single = 12              ' outer margin
Private Const INNER_W As Single = 290
Private Const ROW_H As Single = 18

Private chkShow As MSForms.CheckBox
Private optTop As MSForms.OptionButton
Private optBottom As MSForms.OptionButton
Private chkExt As MSForms.CheckBox
Private chkFixed As MSForms.CheckBox
Private chkKeep As MSForms.CheckBox
Private chkDblNew As MSForms.CheckBox
Private chkDblClose As MSForms.CheckBox
Private chkMiddle As MSForms.CheckBox
Private chkCtrlTab As MSForms.CheckBox
Private chkAlt As MSForms.CheckBox
Private WithEvents btnOK As MSForms.CommandButton
Private WithEvents btnCancel As MSForms.CommandButton
Private m_Y As Single

Private Sub UserForm_Initialize()
    Dim lbl As MSForms.Label
    Me.Caption = "Workbook Tabs Options"
    m_Y = M

    AddHeading "Tab bar"
    Set chkShow = AddCheck("Show the tab bar", 0)
    Set optTop = AddOption("Above the sheet", 16)
    Set optBottom = AddOption("Below the sheet", 16)
    Set chkExt = AddCheck("Show file extensions on tabs", 0)
    Set chkFixed = AddCheck("Give every tab the same width", 0)
    Set chkKeep = AddCheck("Keep the window in place when switching tabs", 0)

    AddHeading "Mouse"
    Set chkDblNew = AddCheck("Double-click empty bar space for a new workbook", 0)
    Set chkDblClose = AddCheck("Double-click a tab to close it", 0)
    Set chkMiddle = AddCheck("Middle-click a tab to close it", 0)

    AddHeading "Keyboard"
    Set chkCtrlTab = AddCheck("Ctrl+Tab and Ctrl+Shift+Tab follow the tab order", 0)
    Set chkAlt = AddCheck("Alt+1 to Alt+8 open that tab, Alt+9 the last one", 0)

    m_Y = m_Y + 10
    Set lbl = Me.Controls.Add("Forms.Label.1")
    lbl.Caption = "Version " & OT_VERSION
    lbl.Font.Name = "Segoe UI"
    lbl.Font.Size = 8
    lbl.ForeColor = RGB(110, 110, 110)
    lbl.Move M, m_Y + 5, 120, 14
    Set btnOK = AddButton("OK", M + INNER_W - 150)
    Set btnCancel = AddButton("Cancel", M + INNER_W - 72)
    btnOK.Default = True
    btnCancel.Cancel = True
    m_Y = m_Y + 24 + M

    Me.Width = INNER_W + 2 * M + (Me.Width - Me.InsideWidth)
    Me.Height = m_Y + (Me.Height - Me.InsideHeight)

    chkShow.Value = g_Opt.ShowBar
    optTop.Value = Not g_Opt.AtBottom
    optBottom.Value = g_Opt.AtBottom
    chkExt.Value = g_Opt.ShowExtension
    chkFixed.Value = g_Opt.FixedWidth
    chkKeep.Value = g_Opt.KeepPlacement
    chkDblNew.Value = g_Opt.DblClickNew
    chkDblClose.Value = g_Opt.DblClickClose
    chkMiddle.Value = g_Opt.MiddleClose
    chkCtrlTab.Value = g_Opt.CtrlTab
    chkAlt.Value = g_Opt.AltNumber
End Sub

Private Sub AddHeading(ByVal cap As String)
    Dim l As MSForms.Label
    If m_Y > M Then m_Y = m_Y + 6
    Set l = Me.Controls.Add("Forms.Label.1")
    l.Caption = cap
    l.Font.Name = "Segoe UI"
    l.Font.Size = 9
    l.Font.Bold = True
    l.Move M, m_Y, INNER_W, 14
    m_Y = m_Y + 16
End Sub

Private Function AddCheck(ByVal cap As String, ByVal indent As Single) As MSForms.CheckBox
    Dim c As MSForms.CheckBox
    Set c = Me.Controls.Add("Forms.CheckBox.1")
    c.Caption = cap
    c.Font.Name = "Segoe UI"
    c.Font.Size = 9
    c.Move M + 6 + indent, m_Y, INNER_W - 6 - indent, ROW_H - 2
    m_Y = m_Y + ROW_H
    Set AddCheck = c
End Function

Private Function AddOption(ByVal cap As String, ByVal indent As Single) As MSForms.OptionButton
    Dim o As MSForms.OptionButton
    Set o = Me.Controls.Add("Forms.OptionButton.1")
    o.Caption = cap
    o.GroupName = "BarPosition"
    o.Font.Name = "Segoe UI"
    o.Font.Size = 9
    o.Move M + 6 + indent, m_Y, INNER_W - 6 - indent, ROW_H - 2
    m_Y = m_Y + ROW_H
    Set AddOption = o
End Function

Private Function AddButton(ByVal cap As String, ByVal x As Single) As MSForms.CommandButton
    Dim b As MSForms.CommandButton
    Set b = Me.Controls.Add("Forms.CommandButton.1")
    b.Caption = cap
    b.Font.Name = "Segoe UI"
    b.Font.Size = 9
    b.Move x, m_Y, 66, 22
    Set AddButton = b
End Function

Private Sub btnOK_Click()
    Dim wasShown As Boolean
    wasShown = g_Opt.ShowBar
    g_Opt.ShowBar = chkShow.Value
    g_Opt.AtBottom = optBottom.Value
    g_Opt.ShowExtension = chkExt.Value
    g_Opt.FixedWidth = chkFixed.Value
    g_Opt.KeepPlacement = chkKeep.Value
    g_Opt.DblClickNew = chkDblNew.Value
    g_Opt.DblClickClose = chkDblClose.Value
    g_Opt.MiddleClose = chkMiddle.Value
    g_Opt.CtrlTab = chkCtrlTab.Value
    g_Opt.AltNumber = chkAlt.Value
    SaveOptions
    Me.Hide
    If g_Opt.ShowBar <> wasShown Then
        SetBarVisible g_Opt.ShowBar
    Else
        ApplyOptions
    End If
End Sub

Private Sub btnCancel_Click()
    Me.Hide
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    ' The title-bar X acts like Cancel; the caller unloads the form.
    If CloseMode = vbFormControlMenu Then
        Cancel = True
        Me.Hide
    End If
End Sub
