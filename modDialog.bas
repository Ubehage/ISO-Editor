Attribute VB_Name = "modDialog"
Option Explicit

'Windows' file dialogs (GetOpenFileNameW / GetSaveFileNameW), after ../EasyCopy/modShellUI.bas.

Private Const MAX_PATH_W As Long = 32768
Private Const OFN_ALLOWMULTISELECT As Long = &H200
Private Const OFN_EXPLORER As Long = &H80000
Private Const OFN_FILEMUSTEXIST As Long = &H1000
Private Const OFN_HIDEREADONLY As Long = &H4
Private Const OFN_NOCHANGEDIR As Long = &H8
Private Const OFN_PATHMUSTEXIST As Long = &H800
Private Const OFN_OVERWRITEPROMPT As Long = &H2

Private Type OPENFILENAMEW
  lStructSize As Long
  hwndOwner As Long
  hInstance As Long
  lpstrFilter As Long
  lpstrCustomFilter As Long
  nMaxCustFilter As Long
  nFilterIndex As Long
  lpstrFile As Long
  nMaxFile As Long
  lpstrFileTitle As Long
  nMaxFileTitle As Long
  lpstrInitialDir As Long
  lpstrTitle As Long
  Flags As Long
  nFileOffset As Integer
  nFileExtension As Integer
  lpstrDefExt As Long
  lCustData As Long
  lpfnHook As Long
  lpTemplateName As Long
End Type

Private Declare Function GetOpenFileNameW Lib "comdlg32" (ofn As OPENFILENAMEW) As Long
Private Declare Function GetSaveFileNameW Lib "comdlg32" (ofn As OPENFILENAMEW) As Long

'Windows' "Open" dialog, one existing file. Returns its full path, or "" when cancelled.
'Kind: what the dialog lists, "Boot images|*.bin;*.img".
Public Function BrowseOpenFile(ByVal hWndOwner As Long, Title As String, Optional ByVal Kind As String = "ISO images (*.iso)|*.iso") As String
  Dim ofn As OPENFILENAMEW, buf As String, filter As String, i As Long
  buf = String$(MAX_PATH_W, vbNullChar)
  filter = (Replace$(Kind, "|", vbNullChar) & vbNullChar & "All files" & vbNullChar & "*.*" & vbNullChar & vbNullChar)
  With ofn
    .lStructSize = LenB(ofn)
    .hwndOwner = hWndOwner
    .lpstrFilter = StrPtr(filter)
    .nFilterIndex = 1
    .lpstrFile = StrPtr(buf)
    .nMaxFile = MAX_PATH_W
    .lpstrTitle = StrPtr(Title)
    .Flags = (OFN_EXPLORER Or OFN_FILEMUSTEXIST Or OFN_PATHMUSTEXIST Or OFN_HIDEREADONLY Or OFN_NOCHANGEDIR)
  End With
  If GetOpenFileNameW(ofn) = 0 Then Exit Function
  i = InStr(buf, vbNullChar)
  If i > 0 Then BrowseOpenFile = Left$(buf, (i - 1)) Else BrowseOpenFile = buf
End Function

'Windows' "Open" dialog for one or more existing files of any kind. Files(0 To n - 1): their full paths. Returns n;
'0 when cancelled.
Public Function BrowseOpenFiles(ByVal hWndOwner As Long, Title As String, Files() As String) As Long
  Dim ofn As OPENFILENAMEW, buf As String, filter As String, parts() As String, i As Long, folder As String
  'Room for some thousand names.
  buf = String$((MAX_PATH_W * 16), vbNullChar)
  filter = ("All files" & vbNullChar & "*.*" & vbNullChar & vbNullChar)
  With ofn
    .lStructSize = LenB(ofn)
    .hwndOwner = hWndOwner
    .lpstrFilter = StrPtr(filter)
    .nFilterIndex = 1
    .lpstrFile = StrPtr(buf)
    .nMaxFile = Len(buf)
    .lpstrTitle = StrPtr(Title)
    .Flags = (OFN_ALLOWMULTISELECT Or OFN_EXPLORER Or OFN_FILEMUSTEXIST Or OFN_PATHMUSTEXIST Or OFN_HIDEREADONLY Or OFN_NOCHANGEDIR)
  End With
  If GetOpenFileNameW(ofn) = 0 Then Exit Function
  'One file: its full path. Several: the folder, then each name; all ended by a zero, two at the end.
  i = InStr(buf, (vbNullChar & vbNullChar))
  If i < 2 Then Exit Function
  parts = Split(Left$(buf, (i - 1)), vbNullChar)
  If UBound(parts) = 0 Then
    Files = parts
    BrowseOpenFiles = 1
    Exit Function
  End If
  folder = parts(0)
  If Right$(folder, 1) <> "\" Then folder = (folder & "\")
  ReDim Files(0 To (UBound(parts) - 1))
  For i = 1 To UBound(parts)
    Files(i - 1) = (folder & parts(i))
  Next i
  BrowseOpenFiles = UBound(parts)
End Function

'Windows' "Save as" dialog; asks before replacing a file. Returns the full path, or "" when cancelled.
Public Function BrowseSaveFile(ByVal hWndOwner As Long, Title As String, DefaultName As String, Optional ByVal Kind As String = "ISO images (*.iso)|*.iso", Optional ByVal Extension As String = "iso") As String
  Dim ofn As OPENFILENAMEW, buf As String, filter As String, ext As String, i As Long
  buf = (DefaultName & String$((MAX_PATH_W - Len(DefaultName)), vbNullChar))
  filter = (Replace$(Kind, "|", vbNullChar) & vbNullChar & "All files" & vbNullChar & "*.*" & vbNullChar & vbNullChar)
  ext = Extension
  With ofn
    .lStructSize = LenB(ofn)
    .hwndOwner = hWndOwner
    .lpstrFilter = StrPtr(filter)
    .nFilterIndex = 1
    .lpstrFile = StrPtr(buf)
    .nMaxFile = MAX_PATH_W
    .lpstrTitle = StrPtr(Title)
    .lpstrDefExt = StrPtr(ext)
    .Flags = (OFN_EXPLORER Or OFN_PATHMUSTEXIST Or OFN_HIDEREADONLY Or OFN_NOCHANGEDIR Or OFN_OVERWRITEPROMPT)
  End With
  If GetSaveFileNameW(ofn) = 0 Then Exit Function
  i = InStr(buf, vbNullChar)
  If i > 0 Then BrowseSaveFile = Left$(buf, (i - 1)) Else BrowseSaveFile = buf
End Function
