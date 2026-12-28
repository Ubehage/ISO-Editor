Attribute VB_Name = "modShell"
Option Explicit

'Windows helpers of the Files view (WORKPLAN T1.2): the folder dialog, names as Explorer sorts them, local
'time, the command line in Unicode, the screen's work area, and whether Windows lets Explorer and this program
'drag to each other.

Private Const BIF_RETURNONLYFSDIRS As Long = &H1
Private Const BIF_NEWDIALOGSTYLE As Long = &H40
Private Const BIF_EDITBOX As Long = &H10
Private Const BIF_VALIDATE As Long = &H20
Private Const BFFM_VALIDATEFAILEDW As Long = 4
Private Const MAX_PATH_W As Long = 32768
Private Const TOKEN_QUERY As Long = 8
Private Const TOKEN_ELEVATION_TYPE As Long = 18
Private Const ELEVATION_FULL As Long = 2
Private Const MONITOR_DEFAULTTONEAREST As Long = 2

Private Type BROWSEINFOW
  hwndOwner As Long
  pidlRoot As Long
  pszDisplayName As Long
  lpszTitle As Long
  ulFlags As Long
  lpfn As Long
  lParam As Long
  iImage As Long
End Type

Private Type SYSTEMTIME
  wYear As Integer
  wMonth As Integer
  wDayOfWeek As Integer
  wDay As Integer
  wHour As Integer
  wMinute As Integer
  wSecond As Integer
  wMilliseconds As Integer
End Type

Private Type MONITORINFO
  cbSize As Long
  rcMonitor As RECT
  rcWork As RECT
  dwFlags As Long
End Type

Private m_TypedFolder As String     'a full path typed in the folder dialog that is not there yet

Private Declare Function SHBrowseForFolderW Lib "shell32" (lpbi As BROWSEINFOW) As Long
Private Declare Function SHGetPathFromIDListW Lib "shell32" (ByVal pidl As Long, ByVal pszPath As Long) As Long
Private Declare Sub CoTaskMemFree Lib "ole32" (ByVal pv As Long)
Private Declare Function StrCmpLogicalW Lib "shlwapi" (ByVal psz1 As Long, ByVal psz2 As Long) As Long
Private Declare Function SystemTimeToTzSpecificLocalTime Lib "kernel32" (ByVal lpTimeZone As Long, lpUniversalTime As SYSTEMTIME, lpLocalTime As SYSTEMTIME) As Long
Private Declare Function GetCommandLineW Lib "kernel32" () As Long
Private Declare Function CommandLineToArgvW Lib "shell32" (ByVal lpCmdLine As Long, pNumArgs As Long) As Long
Private Declare Function LocalFree Lib "kernel32" (ByVal hMem As Long) As Long
Private Declare Function lstrlenW Lib "kernel32" (ByVal lpString As Long) As Long
Private Declare Function GetFullPathNameW Lib "kernel32" (ByVal lpFileName As Long, ByVal nBufferLength As Long, ByVal lpBuffer As Long, ByVal lpFilePart As Long) As Long
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, Source As Any, ByVal Length As Long)
Private Declare Function GetCurrentProcess Lib "kernel32" () As Long
Private Declare Function OpenProcessToken Lib "advapi32" (ByVal ProcessHandle As Long, ByVal DesiredAccess As Long, TokenHandle As Long) As Long
Private Declare Function GetTokenInformation Lib "advapi32" (ByVal TokenHandle As Long, ByVal TokenInformationClass As Long, TokenInformation As Any, ByVal TokenInformationLength As Long, ReturnLength As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal hObject As Long) As Long
Private Declare Function MonitorFromPoint Lib "user32" (ByVal X As Long, ByVal Y As Long, ByVal dwFlags As Long) As Long
Private Declare Function GetMonitorInfoW Lib "user32" (ByVal hMonitor As Long, lpmi As MONITORINFO) As Long
Private Declare Function MessageBeep Lib "user32" (ByVal uType As Long) As Long

'Windows' folder dialog, with a box to type or paste a path in. Returns the folder, or ""
'when cancelled. A full path typed there that does not exist yet is returned too (the caller makes the folder):
'without the check, Windows would silently return the folder selected in the list instead (run if-2).
Public Function BrowseFolder(ByVal hWndOwner As Long, Title As String) As String
  Dim bi As BROWSEINFOW, pidl As Long, s As String, p As Long
  s = String$(MAX_PATH_W, vbNullChar)
  bi.hwndOwner = hWndOwner
  bi.lpszTitle = StrPtr(Title)
  bi.ulFlags = (BIF_RETURNONLYFSDIRS Or BIF_NEWDIALOGSTYLE Or BIF_EDITBOX Or BIF_VALIDATE)
  bi.lpfn = CallbackAddress(AddressOf BrowseCallback)
  m_TypedFolder = ""
  pidl = SHBrowseForFolderW(bi)
  If pidl = 0 Then
    BrowseFolder = m_TypedFolder
    Exit Function
  End If
  If SHGetPathFromIDListW(pidl, StrPtr(s)) <> 0 Then
    p = InStr(s, vbNullChar)
    If p > 0 Then BrowseFolder = Left$(s, (p - 1))
  End If
  Call CoTaskMemFree(pidl)
  If Len(m_TypedFolder) > 0 Then BrowseFolder = m_TypedFolder
End Function

Private Function CallbackAddress(ByVal Address As Long) As Long
  CallbackAddress = Address
End Function

'The folder dialog asks what to do with a typed name that it does not find: 0 = close, 1 = stay open.
Public Function BrowseCallback(ByVal hWnd As Long, ByVal uMsg As Long, ByVal lParam As Long, ByVal lpData As Long) As Long
  Dim s As String, n As Long
  If uMsg <> BFFM_VALIDATEFAILEDW Then Exit Function
  n = lstrlenW(lParam)
  If n > 0 Then
    s = Space$(n)
    Call CopyMemory(ByVal StrPtr(s), ByVal lParam, (n * 2))
    s = Trim$(s)
  End If
  If (s Like "[A-Za-z]:\*") Or (s Like "\\?*\?*") Then
    m_TypedFolder = s
  Else
    Call MessageBeep(48)
    BrowseCallback = 1
  End If
End Function

'Below 0, 0 or above 0: names in Explorer's order ("2.txt" before "10.txt").
Public Function CompareNames(Name1 As String, Name2 As String) As Long
  CompareNames = StrCmpLogicalW(StrPtr(Name1), StrPtr(Name2))
End Function

'A UTC date in local time (with the summer time of that date), as Explorer shows it.
Public Function LocalDateText(ByVal Utc As Date) As String
  Dim u As SYSTEMTIME, t As SYSTEMTIME
  u.wYear = Year(Utc)
  u.wMonth = Month(Utc)
  u.wDay = Day(Utc)
  u.wHour = Hour(Utc)
  u.wMinute = Minute(Utc)
  u.wSecond = Second(Utc)
  If SystemTimeToTzSpecificLocalTime(0&, u, t) = 0 Then t = u
  LocalDateText = (Format$(t.wYear, "0000") & "-" & Format$(t.wMonth, "00") & "-" & Format$(t.wDay, "00") & " " & Format$(t.wHour, "00") & ":" & Format$(t.wMinute, "00"))
End Function


'The first file on the command line, in Unicode (Command$ is ANSI), or "".
Public Function CommandLineFile() As String
  Dim p As Long, n As Long, a As Long, c As Long, s As String
  p = CommandLineToArgvW(GetCommandLineW(), n)
  If p = 0 Then Exit Function
  If n > 1 Then
    Call CopyMemory(a, ByVal (p + 4), 4)
    c = lstrlenW(a)
    If c > 0 Then
      s = Space$(c)
      Call CopyMemory(ByVal StrPtr(s), ByVal a, (c * 2))
    End If
  End If
  Call LocalFree(p)
  CommandLineFile = FullPath(s)
End Function

'A path with its drive and folders: "disc.cue" is in the folder the program was started from.
Private Function FullPath(ByVal Path As String) As String
  Dim s As String, n As Long
  FullPath = Path
  If Len(Path) = 0 Then Exit Function
  n = GetFullPathNameW(StrPtr(Path), 0, 0, 0)
  If n = 0 Then Exit Function
  s = String$(n, 0)
  n = GetFullPathNameW(StrPtr(Path), n, StrPtr(s), 0)
  If (n > 0) And (n < Len(s)) Then FullPath = Left$(s, n)
End Function

'True when Windows keeps this program and Explorer from dragging to each other: it was started "as
'administrator", while Explorer runs with ordinary rights. Where UAC is off (or there is none, Windows XP)
'both have the same rights, and dragging works.
Public Function DraggingIsBlocked() As Boolean
  Dim h As Long, t As Long, n As Long
  If OpenProcessToken(GetCurrentProcess(), TOKEN_QUERY, h) = 0 Then Exit Function
  If GetTokenInformation(h, TOKEN_ELEVATION_TYPE, t, 4, n) <> 0 Then DraggingIsBlocked = (t = ELEVATION_FULL)
  Call CloseHandle(h)
End Function

'The part of the screen nearest to a window's place that the taskbar leaves free. All in twips.
Public Function WorkArea(ByVal Left As Single, ByVal Top As Single, ByVal Width As Single, ByVal Height As Single, Area As RECT) As Boolean
  Dim mi As MONITORINFO, pX As Long, pY As Long
  pX = Screen.TwipsPerPixelX
  pY = Screen.TwipsPerPixelY
  mi.cbSize = LenB(mi)
  If GetMonitorInfoW(MonitorFromPoint(((Left + (Width / 2)) \ pX), ((Top + (Height / 2)) \ pY), MONITOR_DEFAULTTONEAREST), mi) = 0 Then Exit Function
  Area.Left = (mi.rcWork.Left * pX)
  Area.Top = (mi.rcWork.Top * pY)
  Area.Right = (mi.rcWork.Right * pX)
  Area.Bottom = (mi.rcWork.Bottom * pY)
  WorkArea = True
End Function
