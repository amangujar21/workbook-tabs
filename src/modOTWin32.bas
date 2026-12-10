Attribute VB_Name = "modOTWin32"
'==============================================================================
' Workbook Tabs for Excel - Windows API declarations and small helpers.
' Needs VBA7 (Office 2010 or later); works in 32-bit and 64-bit Office.
'==============================================================================
Option Explicit
Option Private Module

Public Type OT_RECT
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type

Public Type OT_POINT
    X As Long
    Y As Long
End Type

Public Type OT_PLACEMENT
    Length As Long
    Flags As Long
    ShowCmd As Long
    MinPosition As OT_POINT
    MaxPosition As OT_POINT
    NormalPosition As OT_RECT
End Type

Public Const GWL_STYLE As Long = -16
Public Const GWL_EXSTYLE As Long = -20
Public Const WS_POPUP As Long = &H80000000
Public Const WS_CHILD As Long = &H40000000
Public Const WS_CLIPSIBLINGS As Long = &H4000000
Public Const WS_CAPTION As Long = &HC00000
Public Const WS_SYSMENU As Long = &H80000
Public Const WS_THICKFRAME As Long = &H40000
Public Const WS_MINIMIZEBOX As Long = &H20000
Public Const WS_MAXIMIZEBOX As Long = &H10000
Public Const WS_EX_DLGMODALFRAME As Long = &H1
Public Const WS_EX_WINDOWEDGE As Long = &H100
Public Const WS_EX_CLIENTEDGE As Long = &H200
Public Const WS_EX_STATICEDGE As Long = &H20000
Public Const WS_EX_APPWINDOW As Long = &H40000
Public Const SWP_NOSIZE As Long = &H1
Public Const SWP_NOMOVE As Long = &H2
Public Const SWP_NOZORDER As Long = &H4
Public Const SWP_NOACTIVATE As Long = &H10
Public Const SWP_FRAMECHANGED As Long = &H20
Public Const SWP_SHOWWINDOW As Long = &H40
Public Const SW_HIDE As Long = 0
Public Const SW_SHOWNORMAL As Long = 1
Public Const SW_SHOWMAXIMIZED As Long = 3
Public Const SW_SHOWNOACTIVATE As Long = 4
Public Const SW_SHOWNA As Long = 8
Public Const GA_ROOT As Long = 2

Public Declare PtrSafe Function apiFindWindow Lib "user32" Alias "FindWindowA" (ByVal lpClassName As String, ByVal lpWindowName As String) As LongPtr
Public Declare PtrSafe Function apiFindWindowEx Lib "user32" Alias "FindWindowExA" (ByVal hWndParent As LongPtr, ByVal hWndChildAfter As LongPtr, ByVal lpszClass As String, ByVal lpszWindow As String) As LongPtr
Public Declare PtrSafe Function apiGetClassName Lib "user32" Alias "GetClassNameA" (ByVal hwnd As LongPtr, ByVal lpClassName As String, ByVal nMaxCount As Long) As Long
Public Declare PtrSafe Function apiGetWindowLong Lib "user32" Alias "GetWindowLongA" (ByVal hwnd As LongPtr, ByVal nIndex As Long) As Long
Public Declare PtrSafe Function apiSetWindowLong Lib "user32" Alias "SetWindowLongA" (ByVal hwnd As LongPtr, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
Public Declare PtrSafe Function apiSetParent Lib "user32" Alias "SetParent" (ByVal hWndChild As LongPtr, ByVal hWndNewParent As LongPtr) As LongPtr
Public Declare PtrSafe Function apiGetParent Lib "user32" Alias "GetParent" (ByVal hwnd As LongPtr) As LongPtr
Public Declare PtrSafe Function apiSetWindowPos Lib "user32" Alias "SetWindowPos" (ByVal hwnd As LongPtr, ByVal hWndInsertAfter As LongPtr, ByVal X As Long, ByVal Y As Long, ByVal cx As Long, ByVal cy As Long, ByVal wFlags As Long) As Long
Public Declare PtrSafe Function apiGetWindowRect Lib "user32" Alias "GetWindowRect" (ByVal hwnd As LongPtr, lpRect As OT_RECT) As Long
Public Declare PtrSafe Function apiMapWindowPoints Lib "user32" Alias "MapWindowPoints" (ByVal hwndFrom As LongPtr, ByVal hwndTo As LongPtr, lppt As Any, ByVal cPoints As Long) As Long
Public Declare PtrSafe Function apiIsWindow Lib "user32" Alias "IsWindow" (ByVal hwnd As LongPtr) As Long
Public Declare PtrSafe Function apiIsWindowVisible Lib "user32" Alias "IsWindowVisible" (ByVal hwnd As LongPtr) As Long
Public Declare PtrSafe Function apiIsIconic Lib "user32" Alias "IsIconic" (ByVal hwnd As LongPtr) As Long
Public Declare PtrSafe Function apiShowWindow Lib "user32" Alias "ShowWindow" (ByVal hwnd As LongPtr, ByVal nCmdShow As Long) As Long
Public Declare PtrSafe Function apiGetForegroundWindow Lib "user32" Alias "GetForegroundWindow" () As LongPtr
Public Declare PtrSafe Function apiGetWindowThreadProcessId Lib "user32" Alias "GetWindowThreadProcessId" (ByVal hwnd As LongPtr, lpdwProcessId As Long) As Long
Public Declare PtrSafe Function apiGetCurrentProcessId Lib "kernel32" Alias "GetCurrentProcessId" () As Long
Public Declare PtrSafe Function apiSetTimer Lib "user32" Alias "SetTimer" (ByVal hwnd As LongPtr, ByVal nIDEvent As LongPtr, ByVal uElapse As Long, ByVal lpTimerFunc As LongPtr) As LongPtr
Public Declare PtrSafe Function apiKillTimer Lib "user32" Alias "KillTimer" (ByVal hwnd As LongPtr, ByVal nIDEvent As LongPtr) As Long
Public Declare PtrSafe Function apiCreateWindowEx Lib "user32" Alias "CreateWindowExA" (ByVal dwExStyle As Long, ByVal lpClassName As String, ByVal lpWindowName As String, ByVal dwStyle As Long, ByVal X As Long, ByVal Y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal hWndParent As LongPtr, ByVal hMenu As LongPtr, ByVal hInstance As LongPtr, ByVal lpParam As LongPtr) As LongPtr
Public Declare PtrSafe Function apiDestroyWindow Lib "user32" Alias "DestroyWindow" (ByVal hwnd As LongPtr) As Long
Public Declare PtrSafe Function apiGetCursorPos Lib "user32" Alias "GetCursorPos" (lpPoint As OT_POINT) As Long
Public Declare PtrSafe Function apiGetWindowPlacement Lib "user32" Alias "GetWindowPlacement" (ByVal hwnd As LongPtr, lpwndpl As OT_PLACEMENT) As Long
Public Declare PtrSafe Function apiSetWindowPlacement Lib "user32" Alias "SetWindowPlacement" (ByVal hwnd As LongPtr, lpwndpl As OT_PLACEMENT) As Long
Public Declare PtrSafe Function apiSetFocus Lib "user32" Alias "SetFocus" (ByVal hwnd As LongPtr) As LongPtr
Public Declare PtrSafe Function apiGetFocus Lib "user32" Alias "GetFocus" () As LongPtr
Public Declare PtrSafe Function apiGetActiveWindow Lib "user32" Alias "GetActiveWindow" () As LongPtr
Public Declare PtrSafe Function apiSetActiveWindow Lib "user32" Alias "SetActiveWindow" (ByVal hwnd As LongPtr) As LongPtr
Public Declare PtrSafe Function apiIsChild Lib "user32" Alias "IsChild" (ByVal hWndParent As LongPtr, ByVal hwnd As LongPtr) As Long
Public Declare PtrSafe Function apiGetAsyncKeyState Lib "user32" Alias "GetAsyncKeyState" (ByVal vKey As Long) As Integer
Public Declare PtrSafe Function apiGetDpiForWindow Lib "user32" Alias "GetDpiForWindow" (ByVal hwnd As LongPtr) As Long
Public Declare PtrSafe Function apiGetDC Lib "user32" Alias "GetDC" (ByVal hwnd As LongPtr) As LongPtr
Public Declare PtrSafe Function apiReleaseDC Lib "user32" Alias "ReleaseDC" (ByVal hwnd As LongPtr, ByVal hdc As LongPtr) As Long
Public Declare PtrSafe Function apiGetDeviceCaps Lib "gdi32" Alias "GetDeviceCaps" (ByVal hdc As LongPtr, ByVal nIndex As Long) As Long
Public Declare PtrSafe Function apiOpenClipboard Lib "user32" Alias "OpenClipboard" (ByVal hwnd As LongPtr) As Long
Public Declare PtrSafe Function apiEmptyClipboard Lib "user32" Alias "EmptyClipboard" () As Long
Public Declare PtrSafe Function apiCloseClipboard Lib "user32" Alias "CloseClipboard" () As Long
Public Declare PtrSafe Function apiSetClipboardData Lib "user32" Alias "SetClipboardData" (ByVal wFormat As Long, ByVal hMem As LongPtr) As LongPtr
Public Declare PtrSafe Function apiGlobalAlloc Lib "kernel32" Alias "GlobalAlloc" (ByVal wFlags As Long, ByVal dwBytes As LongPtr) As LongPtr
Public Declare PtrSafe Function apiGlobalLock Lib "kernel32" Alias "GlobalLock" (ByVal hMem As LongPtr) As LongPtr
Public Declare PtrSafe Function apiGlobalUnlock Lib "kernel32" Alias "GlobalUnlock" (ByVal hMem As LongPtr) As Long
Public Declare PtrSafe Function apiGlobalFree Lib "kernel32" Alias "GlobalFree" (ByVal hMem As LongPtr) As LongPtr
Public Declare PtrSafe Sub apiCopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal Destination As LongPtr, ByVal Source As LongPtr, ByVal Length As LongPtr)
Public Declare PtrSafe Function apiRegGetValue Lib "advapi32" Alias "RegGetValueA" (ByVal hKey As LongPtr, ByVal lpSubKey As String, ByVal lpValue As String, ByVal dwFlags As Long, pdwType As Long, pvData As Any, pcbData As Long) As Long
' Unicode file functions. VBA's own Dir and Kill go through the ANSI code
' page, where characters outside it become "?" - which both read as a wildcard.
Private Declare PtrSafe Function apiGetFileAttributes Lib "kernel32" Alias "GetFileAttributesW" (ByVal lpFileName As LongPtr) As Long
Private Declare PtrSafe Function apiDeleteFile Lib "kernel32" Alias "DeleteFileW" (ByVal lpFileName As LongPtr) As Long
Private Declare PtrSafe Function apiILCreateFromPath Lib "shell32" Alias "ILCreateFromPathW" (ByVal pszPath As LongPtr) As LongPtr
Private Declare PtrSafe Function apiSHOpenFolderAndSelectItems Lib "shell32" Alias "SHOpenFolderAndSelectItems" (ByVal pidlFolder As LongPtr, ByVal cidl As Long, ByVal apidl As LongPtr, ByVal dwFlags As Long) As Long
Private Declare PtrSafe Sub apiCoTaskMemFree Lib "ole32" Alias "CoTaskMemFree" (ByVal pv As LongPtr)

Private Const HKEY_CURRENT_USER As LongPtr = &H80000001
Private Const RRF_RT_REG_DWORD As Long = &H10
Private Const INVALID_FILE_ATTRIBUTES As Long = -1

Private m_HasDpiApi As Boolean      ' GetDpiForWindow exists (set by InitWin32)

' Call once at start-up, outside the window timer (it reads the Excel object model).
Public Sub InitWin32()
    Dim os As String, p As Long
    ' GetDpiForWindow is Windows 10 (1607) and later. Calling a missing DLL
    ' entry point raises error 453, so check the version Excel reports
    ' ("Windows (64-bit) NT 10.00"; Windows 7 and 8 are NT 6.x).
    os = Application.OperatingSystem
    p = InStr(os, "NT ")
    m_HasDpiApi = False
    If p > 0 Then m_HasDpiApi = (Val(Mid$(os, p + 3)) >= 10)
End Sub

'------------------------------------------------------------------------------
Public Function ClassNameOf(ByVal h As LongPtr) As String
    Dim buf As String, n As Long
    buf = String$(128, vbNullChar)
    n = apiGetClassName(h, buf, 128)
    If n > 0 Then ClassNameOf = Left$(buf, n)
End Function

' True when window h belongs to this Excel process.
Public Function IsOwnProcess(ByVal h As LongPtr) As Boolean
    Dim pid As Long
    If h = 0 Then Exit Function
    apiGetWindowThreadProcessId h, pid
    IsOwnProcess = (pid = apiGetCurrentProcessId())
End Function

' True when h is a top-level Excel window (XLMAIN) of this Excel process.
Public Function IsOwnExcelMain(ByVal h As LongPtr) As Boolean
    If h = 0 Then Exit Function
    If ClassNameOf(h) <> "XLMAIN" Then Exit Function
    IsOwnExcelMain = IsOwnProcess(h)
End Function

' Window rectangle of h in the client coordinates of parent.
Public Function RectInParent(ByVal h As LongPtr, ByVal parent As LongPtr) As OT_RECT
    Dim r As OT_RECT
    apiGetWindowRect h, r
    apiMapWindowPoints 0, parent, r, 2
    RectInParent = r
End Function

Public Function SameRect(a As OT_RECT, b As OT_RECT) As Boolean
    SameRect = (a.Left = b.Left And a.Top = b.Top And a.Right = b.Right And a.Bottom = b.Bottom)
End Function

Public Function WindowDpi(ByVal h As LongPtr) As Long
    Dim dc As LongPtr
    If m_HasDpiApi Then WindowDpi = apiGetDpiForWindow(h)
    If WindowDpi <= 0 Then
        dc = apiGetDC(0)
        WindowDpi = apiGetDeviceCaps(dc, 90) ' LOGPIXELSY
        apiReleaseDC 0, dc
    End If
    If WindowDpi <= 0 Then WindowDpi = 96
End Function

Public Function CopyTextToClipboard(ByVal s As String) As Boolean
    Dim hMem As LongPtr, p As LongPtr, bytes As LongPtr
    If Len(s) = 0 Then Exit Function
    bytes = (Len(s) + 1) * 2
    If apiOpenClipboard(0) = 0 Then Exit Function
    apiEmptyClipboard
    hMem = apiGlobalAlloc(&H2, bytes)          ' GMEM_MOVEABLE
    If hMem <> 0 Then
        p = apiGlobalLock(hMem)
        If p <> 0 Then
            apiCopyMemory p, StrPtr(s), bytes  ' includes the terminating null
            apiGlobalUnlock hMem
            If apiSetClipboardData(13, hMem) <> 0 Then  ' CF_UNICODETEXT
                CopyTextToClipboard = True
            Else
                apiGlobalFree hMem
            End If
        Else
            apiGlobalFree hMem
        End If
    End If
    apiCloseClipboard
End Function

' True if a file or folder with this exact path exists (hidden ones included).
Public Function PathExists(ByVal path As String) As Boolean
    PathExists = (apiGetFileAttributes(StrPtr(path)) <> INVALID_FILE_ATTRIBUTES)
End Function

' Delete one file. Unlike Kill, never treats the name as a wildcard pattern.
Public Function DeleteOneFile(ByVal path As String) As Boolean
    DeleteOneFile = (apiDeleteFile(StrPtr(path)) <> 0)
End Function

' Open the file's folder in File Explorer with the file selected. Asks the
' running shell instead of starting explorer.exe (Shell "explorer.exe ...").
' A new process from Excel is what Defender's "Block all Office applications
' from creating child processes" rule stops.
Public Function ShowInExplorer(ByVal path As String) As Boolean
    Dim pidl As LongPtr
    pidl = apiILCreateFromPath(StrPtr(path))
    If pidl = 0 Then Exit Function              ' file not found
    ShowInExplorer = (apiSHOpenFolderAndSelectItems(pidl, 0, 0, 0) = 0)
    apiCoTaskMemFree pidl
End Function

Public Function ReadUserDword(ByVal subKey As String, ByVal valueName As String, ByVal dflt As Long) As Long
    Dim v As Long, cb As Long, typ As Long
    cb = 4
    If apiRegGetValue(HKEY_CURRENT_USER, subKey, valueName, RRF_RT_REG_DWORD, typ, v, cb) = 0 Then
        ReadUserDword = v
    Else
        ReadUserDword = dflt
    End If
End Function
