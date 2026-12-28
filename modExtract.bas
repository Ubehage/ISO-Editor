Attribute VB_Name = "modExtract"
Option Explicit

'What to extract, and writing it to a disk (WORKPLAN T1.2). Used by "Extract..." (frmExtract.frm) and by
'dragging to Explorer (modDragOut.bas).
'Names come from the image and are not trusted: SafeFileName gives a name that Windows can hold and that stays
'in the folder it is meant for, and two names that Windows sees as one (Linux: "a" and "A") get different ones.

Public Type EXTRACT_ITEM
  Node As Long            'in the image
  RelPath As String       'below the chosen folder, only safe names: "docs\readme.txt"
  IsFolder As Boolean
  Size As Currency
End Type

Public Type EXTRACT_PLAN
  Items() As EXTRACT_ITEM 'a folder always comes before what is in it
  Count As Long
  Files As Long
  Bytes As Currency
  Links As Long           'links and devices: left out, Windows cannot hold them
  Renamed As Long
  FirstRenamed As String  '"aux.txt -> _aux.txt"
End Type

Private Const GENERIC_WRITE As Long = &H40000000
Private Const FILE_WRITE_ATTRIBUTES As Long = &H100
Private Const FILE_SHARE_ALL As Long = 7
Private Const CREATE_NEW As Long = 1
Private Const OPEN_EXISTING As Long = 3
Private Const FILE_FLAG_BACKUP_SEMANTICS As Long = &H2000000
Private Const INVALID_HANDLE_VALUE As Long = -1
Private Const MOVEFILE_REPLACE_EXISTING As Long = 1
Private Const FILE_ATTRIBUTE_HIDDEN As Long = 2
Private Const FILE_ATTRIBUTE_DIRECTORY As Long = 16
Private Const FILE_ATTRIBUTE_NORMAL As Long = 128
Private Const INVALID_FILE_ATTRIBUTES As Long = -1
Private Const ERROR_PATH_NOT_FOUND As Long = 3
Private Const ERROR_ALREADY_EXISTS As Long = 183
Private Const ERROR_DIRECTORY As Long = 267
Private Const COPY_BLOCK As Long = 1048576

Private Declare Function CreateFileW Lib "kernel32" (ByVal lpFileName As Long, ByVal dwDesiredAccess As Long, ByVal dwShareMode As Long, ByVal lpSecurityAttributes As Long, ByVal dwCreationDisposition As Long, ByVal dwFlagsAndAttributes As Long, ByVal hTemplateFile As Long) As Long
Private Declare Function WriteFile Lib "kernel32" (ByVal hFile As Long, lpBuffer As Any, ByVal nNumberOfBytesToWrite As Long, lpNumberOfBytesWritten As Long, ByVal lpOverlapped As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal hObject As Long) As Long
Private Declare Function SetFilePointerEx Lib "kernel32" (ByVal hFile As Long, ByVal liDistanceToMove As Currency, ByVal lpNewFilePointer As Long, ByVal dwMoveMethod As Long) As Long
Private Declare Function SetEndOfFile Lib "kernel32" (ByVal hFile As Long) As Long
Private Declare Function SetFileTime Lib "kernel32" (ByVal hFile As Long, ByVal lpCreationTime As Long, ByVal lpLastAccessTime As Long, lpLastWriteTime As Currency) As Long
Private Declare Function DeleteFileW Lib "kernel32" (ByVal lpFileName As Long) As Long
Private Declare Function MoveFileExW Lib "kernel32" (ByVal lpExistingFileName As Long, ByVal lpNewFileName As Long, ByVal dwFlags As Long) As Long
Private Declare Function CreateDirectoryW Lib "kernel32" (ByVal lpPathName As Long, ByVal lpSecurityAttributes As Long) As Long
Private Declare Function GetFileAttributesW Lib "kernel32" (ByVal lpFileName As Long) As Long
Private Declare Function SetFileAttributesW Lib "kernel32" (ByVal lpFileName As Long, ByVal dwFileAttributes As Long) As Long
Private Declare Function GetDiskFreeSpaceExW Lib "kernel32" (ByVal lpDirectoryName As Long, FreeToCaller As Currency, TotalBytes As Currency, TotalFree As Currency) As Long

'--- Names ---

'The name for a file, different from those already in Used (which it is added to).
Private Function UniqueName(ByVal Name As String, Used As Collection) As String
  Dim n As Long, p As Long, s As String, tail As String
  s = Name
  p = InStrRev(Name, ".")
  If p > 1 Then tail = Mid$(Name, p)
  If Len(tail) > 40 Then tail = ""
  n = 1
  On Error Resume Next
  Do
    Err.Clear
    Used.Add 0&, NameKey(s)
    If Err.Number = 0 Then Exit Do
    n = (n + 1)
    s = (" (" & CStr(n) & ")" & tail)
    s = (Left$(Left$(Name, (Len(Name) - Len(tail))), (255 - Len(s))) & s)
  Loop
  On Error GoTo 0
  UniqueName = s
End Function

'--- What to extract ---

'Nodes(0 To Count - 1): files and folders of one folder of the image; a folder with everything in it.
Public Sub BuildPlan(Image As IsoImage, Nodes() As Long, ByVal Count As Long, Plan As EXTRACT_PLAN)
  Dim i As Long, used As Collection
  Plan.Count = 0
  Plan.Files = 0
  Plan.Bytes = 0
  Plan.Links = 0
  Plan.Renamed = 0
  Plan.FirstRenamed = ""
  ReDim Plan.Items(0 To 63)
  Set used = New Collection
  For i = 0 To (Count - 1)
    AddToPlan Image, Nodes(i), "", used, Plan
  Next i
End Sub

Private Sub AddToPlan(Image As IsoImage, ByVal Node As Long, ByVal Folder As String, Used As Collection, Plan As EXTRACT_PLAN)
  Dim s As String, nm As String, k As Long, c As Long, inside As Collection
  k = Image.NodeKind(Node)
  If (k = nkLink) Or (k = nkSpecial) Then
    Plan.Links = (Plan.Links + 1)
    Exit Sub
  End If
  nm = Image.NodeName(Node)
  s = UniqueName(SafeFileName(nm), Used)
  If StrComp(s, nm, vbBinaryCompare) <> 0 Then
    Plan.Renamed = (Plan.Renamed + 1)
    If Plan.Renamed = 1 Then Plan.FirstRenamed = (nm & " -> " & s)
  End If
  If Plan.Count > UBound(Plan.Items) Then ReDim Preserve Plan.Items(0 To ((Plan.Count * 2) - 1))
  With Plan.Items(Plan.Count)
    .Node = Node
    .RelPath = (Folder & s)
    .IsFolder = (k = nkFolder)
    If Not .IsFolder Then .Size = Image.NodeSize(Node) Else .Size = 0
    Plan.Bytes = (Plan.Bytes + .Size)
    If Not .IsFolder Then Plan.Files = (Plan.Files + 1)
  End With
  Plan.Count = (Plan.Count + 1)
  If k <> nkFolder Then Exit Sub
  Set inside = New Collection
  c = Image.FirstChild(Node)
  Do While c >= 0
    AddToPlan Image, c, (Folder & s & "\"), inside, Plan
    c = Image.NextSibling(c)
  Loop
End Sub

'--- The disk ---

'Bytes free for the user in a folder; -1 when Windows does not say.
Public Function FreeSpace(Folder As String) As Currency
  Dim f As Currency, t As Currency, u As Currency
  FreeSpace = -1
  If GetDiskFreeSpaceExW(StrPtr(Folder), f, t, u) = 0 Then Exit Function
  'More than a Currency holds after this: as good as no limit.
  If f > 90000000000@ Then f = 90000000000@
  FreeSpace = (f * 10000@)
End Function

'Windows' file time for a UTC date: 100 ns since 1601, which in a Currency are milliseconds.
Public Function FileTimeOf(ByVal Utc As Date) As Currency
  Dim s As Currency
  s = (CCur(DateDiff("d", #1/1/1601#, Utc)) * 86400@)
  s = (s + ((Hour(Utc) * 3600&) + (Minute(Utc) * 60&) + Second(Utc)))
  FileTimeOf = (s * 1000@)
End Function

'Makes a folder; one that is there already is fine. Returns 0 or the Windows error.
Public Function MakeFolder(Path As String) As Long
  Dim e As Long, a As Long
  If CreateDirectoryW(StrPtr(LongPath(Path)), 0&) <> 0 Then Exit Function
  e = Err.LastDllError
  If e = ERROR_ALREADY_EXISTS Then
    a = GetFileAttributesW(StrPtr(LongPath(Path)))
    If (a <> INVALID_FILE_ATTRIBUTES) And ((a And FILE_ATTRIBUTE_DIRECTORY) <> 0) Then Exit Function
    e = ERROR_DIRECTORY
  End If
  MakeFolder = e
End Function

'Makes a folder and the ones it is in. Returns 0 or the Windows error.
Public Function MakeFolderPath(ByVal Path As String) As Long
  Dim p As Long
  MakeFolderPath = MakeFolder(Path)
  If MakeFolderPath <> ERROR_PATH_NOT_FOUND Then Exit Function
  p = InStrRev(Path, "\")
  If p < 4 Then Exit Function
  MakeFolderPath = MakeFolderPath(Left$(Path, (p - 1)))
  If MakeFolderPath = 0 Then MakeFolderPath = MakeFolder(Path)
End Function

'Gives a finished folder its date from the image (after its files: they would change it again), and the
'hidden attribute. What fails here is not worth an error: the files are all there.
Public Sub FinishFolder(Image As IsoImage, ByVal Node As Long, Path As String)
  Dim n As ISO_NODE, h As Long, p As String
  Image.GetNode Node, n
  p = LongPath(Path)
  If n.HasDate Then
    h = CreateFileW(StrPtr(p), FILE_WRITE_ATTRIBUTES, FILE_SHARE_ALL, 0&, OPEN_EXISTING, FILE_FLAG_BACKUP_SEMANTICS, 0&)
    If h <> INVALID_HANDLE_VALUE Then
      Call SetFileTime(h, 0&, 0&, FileTimeOf(n.Modified))
      Call CloseHandle(h)
    End If
  End If
  If n.Hidden Then Call SetFileAttributesW(StrPtr(p), (FILE_ATTRIBUTE_DIRECTORY Or FILE_ATTRIBUTE_HIDDEN))
End Sub

'Writes one file. Replace: a file of that name is replaced, but only when the new one is complete. Progress is
'told every block and can cancel (then the function returns -1). A file that is not complete is deleted.
'Returns 0, a Windows error, -1 (cancelled) or -2 (its data cannot be read from the image).
Public Function ExtractFile(Image As IsoImage, ByVal Node As Long, Path As String, ByVal Replace As Boolean, Progress As frmExtract) As Long
  Dim n As ISO_NODE, h As Long, p As String, tmp As String, e As Long, b() As Byte, pos As Currency, k As Long, got As Long
  Dim attr As Long, i As Long
  Image.GetNode Node, n
  If n.Incomplete Then
    ExtractFile = -2
    Exit Function
  End If
  p = LongPath(Path)
  tmp = p
  attr = FILE_ATTRIBUTE_NORMAL
  If n.Hidden Then attr = FILE_ATTRIBUTE_HIDDEN
  If Replace Then
    'A free name beside it.
    Do
      i = (i + 1)
      tmp = LongPath(Left$(Path, InStrRev(Path, "\")) & "isoeditor-" & CStr(i) & ".tmp")
    Loop While (GetFileAttributesW(StrPtr(tmp)) <> INVALID_FILE_ATTRIBUTES) And (i < 10000)
  End If
  h = CreateFileW(StrPtr(tmp), GENERIC_WRITE, 0&, 0&, CREATE_NEW, attr, 0&)
  If h = INVALID_HANDLE_VALUE Then
    ExtractFile = Err.LastDllError
    Exit Function
  End If
  'The whole size at once: a full disk (or a file too large for it) shows before anything is copied.
  If n.Size > 0 Then
    If SetFilePointerEx(h, (n.Size / 10000@), 0&, 0&) = 0 Then
      e = Err.LastDllError
    ElseIf SetEndOfFile(h) = 0 Then
      e = Err.LastDllError
    ElseIf SetFilePointerEx(h, 0@, 0&, 0&) = 0 Then
      e = Err.LastDllError
    End If
    ReDim b(0 To (COPY_BLOCK - 1))
  End If
  Do While (e = 0) And (pos < n.Size)
    If (n.Size - pos) < COPY_BLOCK Then k = CLng(n.Size - pos) Else k = COPY_BLOCK
    If Not Image.ReadData(Node, pos, k, b) Then
      e = -2
    ElseIf WriteFile(h, b(0), k, got, 0&) = 0 Then
      e = Err.LastDllError
    ElseIf got <> k Then
      e = 112
    Else
      pos = (pos + k)
      If Not Progress.Advance(k) Then e = -1
    End If
  Loop
  If e = 0 Then
    If n.HasDate Then Call SetFileTime(h, 0&, 0&, FileTimeOf(n.Modified))
  End If
  Image.ReleaseSource
  If CloseHandle(h) = 0 Then
    If e = 0 Then e = Err.LastDllError
  End If
  If (e = 0) And Replace Then
    If MoveFileExW(StrPtr(tmp), StrPtr(p), MOVEFILE_REPLACE_EXISTING) = 0 Then e = Err.LastDllError
  End If
  If e <> 0 Then Call DeleteFileW(StrPtr(tmp))
  ExtractFile = e
End Function

'Writes bytes into a file; one of that name is only replaced when all is written. 0 or the Windows error.
Public Function WriteWhole(ByVal Path As String, b() As Byte) As Long
  Dim temp As String, i As Long
  temp = (Path & ".new")
  Do While PathExists(temp)
    i = (i + 1)
    temp = (Path & ".new" & CStr(i))
  Loop
  WriteWhole = OutCreate(LongPath(temp), (UBound(b) + 1))
  If WriteWhole <> 0 Then
    OutClose
    If (WriteWhole <> 80) And (WriteWhole <> 183) Then DropFile LongPath(temp)
    Exit Function
  End If
  If OutWrite(b, (UBound(b) + 1)) Then
    If Not OutFinish() Then WriteWhole = OutError
  Else
    WriteWhole = OutError
  End If
  OutClose
  If WriteWhole = 0 Then
    If MoveFileExW(StrPtr(LongPath(temp)), StrPtr(LongPath(Path)), MOVEFILE_REPLACE_EXISTING) = 0 Then WriteWhole = Err.LastDllError
  End If
  If WriteWhole <> 0 Then DropFile LongPath(temp)
End Function
