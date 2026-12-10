# Workbook Tabs for Excel (VBA)

Tabs for your open workbooks, similar to ExtendOffice's Office Tab (this project is not affiliated with ExtendOffice). It is
written entirely in VBA: no .NET, C# or COM add-in. That means it runs where IT
only allows VBA add-ins.

The tab bar sits between the formula bar and the sheet (or above the status
bar). It shows one tab per open workbook window.

![Tab bar in Excel](docs/tabbar.png)

Requires Excel 2013 or later (Microsoft 365 included), 32-bit or 64-bit, on
Windows 10 or 11. On older Windows the bar's **+**, **x** and **v** buttons show
as boxes (the Segoe MDL2 Assets font is missing).

The add-in calls Windows API functions to place the bar. Where IT has switched
on the Microsoft Defender rule *Block Win32 API calls from Office macros*, it
cannot run.

## Install

1. Download `WorkbookTabs.xlam` from the [latest release](https://github.com/amangujar21/workbook-tabs/releases/latest) and copy it to `%APPDATA%\Microsoft\AddIns\`.
2. Right-click the file > **Properties** > tick **Unblock** (if shown) > **OK**.
   Otherwise Excel blocks its macros because the file came from the internet.
3. In Excel: **File > Options > Add-ins**, set **Manage** to **Excel Add-ins**, click
   **Go**, and tick **Workbook Tabs**. If it is not listed, use **Browse...** to pick it.
4. If your macro settings only allow signed macros, there are two options. You can
   sign the VBA project with your company's code-signing certificate (VBA editor >
   **Tools > Digital Signature**). Or you can put the file in a Trusted Location.

To remove it, untick **Workbook Tabs** in the same dialog.

## Using it

| Action | Result |
|---|---|
| Click a tab | Switch to that workbook |
| Click **x** on a tab (shown on the active tab and on hover) | Close it. Excel asks about unsaved changes as usual |
| Middle-click a tab | Close it |
| Drag a tab | Reorder the tabs |
| Right-click a tab | Close / Close Other Tabs / Close Tabs to the Left / Right / Close All, Save / Save As / Save All, Rename, Copy Full Path, Open Containing Folder, Tab Color |
| Click **+**, or double-click empty bar space | New workbook |
| Right-click empty bar space | New, Open, Save All, Close All, Options, Hide Tab Bar |
| **v** at the right end (only when the tabs don't all fit) | List of every tab |
| Ctrl+Tab / Ctrl+Shift+Tab | Next / previous tab, in tab order |
| Alt+1 ... Alt+8 / Alt+9 | Go to that tab / the last tab |

A dot on a tab means the workbook has unsaved changes. Hover over a tab to see
the full path. Tab colours are remembered per file.

**View > Workbook Tabs** on the ribbon has: **Tab Bar** (show or hide), **Save All**,
**Close All** and **Options**.

### Options

- Tab bar above or below the sheet
- Show file extensions on tabs
- Give every tab the same width
- Keep the window in place when switching tabs (on by default). Each workbook
  is still its own Excel window. With this option on, the window you switch to
  takes the size and position of the one you left, so it looks like one window
  with tabs. New workbooks open in the same place too.
- Double-click empty bar space for a new workbook / double-click a tab to close it /
  middle-click to close
- Ctrl+Tab follows the tab order; Alt+number shortcuts

Options are stored per user in the registry under
`HKCU\Software\VB and VBA Program Settings\Workbook Tabs`.

## Differences from ExtendOffice's Office Tab

- **Excel only.** Word and PowerPoint need their own add-ins (.dotm / .ppam).
  The tab bar code is written so it can be carried over.
- No Favorites / document groups, no vertical (left/right) tab bar, no
  document locking.
- Every workbook is still a separate Excel window with its own taskbar button.
  VBA cannot merge them into one frame.
- Protected View windows don't get a tab until you enable editing.
- Rename works for files on your PC or a network drive. It does not work for
  OneDrive/SharePoint files; use Excel's own **File > Rename** for those.
  Renaming a workbook with unsaved changes saves them first (it asks). Rename
  saves a new file and deletes the old one, so the file gets a new creation
  date and the folder's default permissions. It can't change only the upper/lower
  case of a name.
- Alt+1...Alt+9 replace Excel's Quick Access Toolbar shortcuts, and Ctrl+Tab
  replaces Excel's own window cycling. You can switch both off in Options.
- A tab click made while you are typing in a cell takes effect when you finish
  editing (press Enter or Esc).

### If you write VBA macros

The bar uses a Windows timer that calls into VBA. Excel crashes if such a timer
fires while VBA is paused in break mode, in *any* workbook. So the timer stops
whenever the VBA editor is open or a VBA error message (with its **Debug**
button) is showing, and starts again once they are gone. While it is stopped,
the bar updates only when you click or switch windows.

One case is not covered: a `Stop` statement or a breakpoint reached while the
VBA editor is closed. Open the editor (Alt+F11) before you run code you are
debugging, or hide the tab bar (**View > Tab Bar**).

## How it works

From Excel 2013 on, every workbook window is its own top-level window. Its grid
area is a child window called `XLDESK`. The add-in shrinks `XLDESK` by the bar's
height and places the bar in the gap. The bar is a borderless UserForm turned
into a child window. Excel restores `XLDESK` whenever it re-lays out the window
(resize, ribbon collapse, formula bar toggle). A 150 ms Windows timer notices
this and makes room again.

The bar only lives in the active window. It moves when you switch, and it waits
in a hidden window of its own when no workbook is open. That way closing an
Excel window never takes the bar with it. One case still can: a macro closes
the active workbook while `Application.EnableEvents = False`. The bar is then
rebuilt on the next thing you do in Excel.

## Building from source

The add-in is built from the plain-text files in `src\`:

```powershell
powershell -ExecutionPolicy Bypass -File build.ps1
```

This needs Excel with **File > Options > Trust Center > Trust Center Settings >
Macro Settings > Trust access to the VBA project object model** switched on. The
script:

1. Creates a hidden workbook and imports the modules.
2. Creates the two UserForms. Their controls are made at run time, so there are
   no `.frx` files.
3. Compiles the project and reports any compile error with its module and line.
4. Saves `dist\WorkbookTabs.xlam`.
5. Adds `src\customUI14.xml` (the ribbon) to the file and removes the author name Excel writes into its properties.

| File | Contents |
|---|---|
| `modOTMain.bas` | Start-up/shut-down, timer callback, keyboard shortcuts, ribbon callbacks |
| `modOTCore.bas` | The tab list, tab commands, right-click menus |
| `modOTHost.bas` | Placing the bar inside Excel's window (Win32) |
| `modOTSettings.bas` | Options, tab colours, colours for each Office theme |
| `modOTWin32.bas` | Windows API declarations |
| `clsOTAppEvents.cls` | Excel application events |
| `clsOTTab.cls` | The labels that make up one tab, and their mouse events |
| `frmOTBar.form.vba` | The tab bar (layout, painting, mouse handling) |
| `frmOTOptions.form.vba` | Options dialog |
| `ThisWorkbook.doc.vba` | `Workbook_Open` / `Workbook_AddinUninstall` / `Workbook_BeforeClose` |
| `customUI14.xml` | Ribbon group on the View tab |

### Notes for editing the code

- **Hide the tab bar (View > Tab Bar) before editing or debugging this add-in
  in the VBA editor.** The bar's timer calls into VBA every 150 ms. It stops
  while the editor is visible (see *If you write VBA macros*), but editing the
  code still resets the add-in. Keep `modOTHost.DebuggerRisk` and the timer
  callback free of anything that could stop in the debugger.
- Normal operation must not raise errors, not even handled ones. With the VBA
  editor set to *Break on All Errors*, every handled error would stop in the
  debugger. Check for a condition instead of catching the error.
- Keep the VBA source plain ASCII (use `ChrW()` for symbols). The build script
  rejects anything else.
- Excel runs the add-in's `Workbook_BeforeClose` *before* it asks "Save
  changes?". So the add-in shuts down, and if the user cancels, it starts again
  on the next event. Never remove a pending `Application.OnTime` call during
  shut-down, because Excel has already dropped it when quitting.
  `tools\Test-Shutdown.ps1` covers these paths: quitting, closing the last
  window, cancelling at the save prompt, and unloading.
- `OT_DebugState`, `OT_DebugCommand`, `OT_DebugTheme`, `OT_DebugShowViewTab` and
  `OT_ReloadOptions` are hooks for the test scripts in `tools\`.
