Attribute VB_Name = "modAdd"
Option Explicit

'Adding files and folders from a disk to the image (WORKPLAN T2.1): ScanPaths lists them with everything that is in
'the folders, MatchPlan finds what is in the image already, and ApplyPlan makes the changes. Nothing is copied:
'the image notes where each file is, and reads it when it is saved or extracted.

Public Type ADD_ITEM
  Path As String          '"\\?\C:\files\readme.txt"
  Name As String
  Parent As Long          'the item of the folder it is in; -1 = the chosen folder of the image
  IsFolder As Boolean
  Size As Currency
  HasDate As Boolean
  Modified As Date        'UTC
  Hidden As Boolean
  Match As Long           'the file or folder of that name in the image; -1 = none
  Blocked As Boolean      'cannot be added
  Node As Long            'where it is in the image now; -1 = left out
  IsNew As Boolean
End Type

Public Type ADD_PLAN
  Items() As ADD_ITEM     'a folder comes before what is in it, and what is in one folder comes together
  Count As Long
  Files As Long
  Folders As Long
  Links As Long           'links to other places: left out
  Conflicts As Long       'files that are in the image already
  Errors As Collection    'the first ones, for a list
  ErrorCount As Long
End Type

Private Const MAX_ERRORS As Long = 8
Private Const MAX_ITEMS As Long = 2000000
Private Const ATTR_HIDDEN As Long = 2
Private Const ATTR_DIRECTORY As Long = 16
Private Const ATTR_REPARSE_POINT As Long = &H400
Private Const TAG_MOUNT_POINT As Long = &HA0000003
Private Const TAG_SYMLINK As Long = &HA000000C
Private Const INVALID_HANDLE_VALUE As Long = -1
Private Const INVALID_ATTRIBUTES As Long = -1
Private Const ERROR_FILE_NOT_FOUND As Long = 2
Private Const ERROR_NO_MORE_FILES As Long = 18

'WIN32_FIND_DATAW. A file time in a Currency is in milliseconds.
Private Type FIND_DATA
  Attributes As Long
  Created As Currency
  Accessed As Currency
  Written As Currency
  SizeHigh As Long
  SizeLow As Long
  Tag As Long
  Reserved As Long
  FileName(0 To 519) As Byte
  AltName(0 To 27) As Byte
End Type

Private Declare Function FindFirstFileW Lib "kernel32" (ByVal lpFileName As Long, lpFindFileData As FIND_DATA) As Long
Private Declare Function FindNextFileW Lib "kernel32" (ByVal hFindFile As Long, lpFindFileData As FIND_DATA) As Long
Private Declare Function FindClose Lib "kernel32" (ByVal hFindFile As Long) As Long
Private Declare Function GetFileAttributesW Lib "kernel32" (ByVal lpFileName As Long) As Long

'Lists Paths(0 To Count - 1), full paths of files and folders. A drive ("E:\") gives what is on it.
'False when the user stopped it (frmMain.ScanGoesOn).
Public Function ScanPaths(Paths() As String, ByVal Count As Long, Plan As ADD_PLAN) As Boolean
  Dim i As Long, p As String, fd As FIND_DATA, h As Long, a As Long, e As Long
  Plan.Count = 0
  Plan.Files = 0
  Plan.Folders = 0
  Plan.Links = 0
  Plan.Conflicts = 0
  Plan.ErrorCount = 0
  Set Plan.Errors = New Collection
  ReDim Plan.Items(0 To 63)
  For i = 0 To (Count - 1)
    p = LongPath(Paths(i))
    If Right$(p, 2) = "\*" Then
      'What is in the folder, without the folder itself.
      ListFolder Plan, Left$(p, (Len(p) - 2)), -1
      GoTo NextPath
    End If
    Do While (Right$(p, 1) = "\") And (Len(p) > 4)
      p = Left$(p, (Len(p) - 1))
    Loop
    h = FindFirstFileW(StrPtr(p), fd)
    If h <> INVALID_HANDLE_VALUE Then
      Call FindClose(h)
      AddFound Plan, fd, Left$(p, InStrRev(p, "\")), -1
    Else
      e = Err.LastDllError
      'A drive or a network share has no entry of its own.
      a = GetFileAttributesW(StrPtr(p & "\"))
      If a = INVALID_ATTRIBUTES Then
        AddError Plan, Paths(i), ErrorText(e)
      ElseIf (a And ATTR_DIRECTORY) <> 0 Then
        ListFolder Plan, p, -1
      End If
    End If
NextPath:
  Next i
  'What is in the folders; those found on the way are at the end of the list, and get their turn.
  i = 0
  Do While i < Plan.Count
    If Plan.Items(i).IsFolder Then
      If Not frmMain.ScanGoesOn(Plan.Count) Then Exit Function
      ListFolder Plan, Plan.Items(i).Path, i
    End If
    i = (i + 1)
  Loop
  ScanPaths = True
End Function

Private Sub ListFolder(Plan As ADD_PLAN, ByVal Folder As String, ByVal Parent As Long)
  Dim h As Long, fd As FIND_DATA, e As Long
  h = FindFirstFileW(StrPtr(Folder & "\*"), fd)
  If h = INVALID_HANDLE_VALUE Then
    e = Err.LastDllError
    'An empty drive has not even "." and "..".
    If e <> ERROR_FILE_NOT_FOUND Then AddError Plan, Folder, ErrorText(e)
    Exit Sub
  End If
  Do
    AddFound Plan, fd, (Folder & "\"), Parent
  Loop While FindNextFileW(h, fd) <> 0
  e = Err.LastDllError
  Call FindClose(h)
  If e <> ERROR_NO_MORE_FILES Then AddError Plan, Folder, ErrorText(e)
End Sub

Private Sub AddFound(Plan As ADD_PLAN, Found As FIND_DATA, ByVal Folder As String, ByVal Parent As Long)
  Dim s As String, n As Long
  s = Found.FileName
  n = InStr(s, vbNullChar)
  If n > 0 Then s = Left$(s, (n - 1))
  If (s = ".") Or (s = "..") Then Exit Sub
  'A link can lead back to a folder it is in, and then there would be no end.
  If (Found.Attributes And ATTR_REPARSE_POINT) <> 0 Then
    If (Found.Tag = TAG_SYMLINK) Or (Found.Tag = TAG_MOUNT_POINT) Then
      Plan.Links = (Plan.Links + 1)
      Exit Sub
    End If
  End If
  If Plan.Count >= MAX_ITEMS Then Err.Raise vbObjectError, , "too many files"
  If Plan.Count > UBound(Plan.Items) Then ReDim Preserve Plan.Items(0 To ((Plan.Count * 2) - 1))
  With Plan.Items(Plan.Count)
    .Path = (Folder & s)
    .Name = s
    .Parent = Parent
    .IsFolder = ((Found.Attributes And ATTR_DIRECTORY) <> 0)
    .Hidden = ((Found.Attributes And ATTR_HIDDEN) <> 0)
    .HasDate = DateOf(Found.Written, .Modified)
    .Match = -1
    .Node = -1
    If .IsFolder Then
      Plan.Folders = (Plan.Folders + 1)
    Else
      .Size = ((Unsigned(Found.SizeHigh) * 4294967296@) + Unsigned(Found.SizeLow))
      Plan.Files = (Plan.Files + 1)
    End If
  End With
  Plan.Count = (Plan.Count + 1)
End Sub

Private Function Unsigned(ByVal Value As Long) As Currency
  Unsigned = Value
  If Value < 0 Then Unsigned = (Unsigned + 4294967296@)
End Function

'The date of a file time, in whole seconds. False for one before 1900, which an image cannot hold.
Private Function DateOf(ByVal FileTime As Currency, Result As Date) As Boolean
  Dim s As Currency, days As Long, rest As Long
  If (FileTime < 0) Or (FileTime > 250000000000000@) Then Exit Function
  s = Int(FileTime / 1000)
  days = CLng(Int(s / 86400))
  rest = CLng(s - (CCur(days) * 86400@))
  'Day 0 of a Date is 1899-12-30, 109205 days after 1601-01-01.
  days = (days - 109205)
  If days < 2 Then Exit Function
  Result = (CDate(days) + TimeSerial((rest \ 3600), ((rest \ 60) Mod 60), (rest Mod 60)))
  DateOf = True
End Function

Private Sub AddError(Plan As ADD_PLAN, ByVal Path As String, ByVal Text As String)
  Plan.ErrorCount = (Plan.ErrorCount + 1)
  If Left$(Path, 8) = "\\?\UNC\" Then
    Path = ("\\" & Mid$(Path, 9))
  ElseIf Left$(Path, 4) = "\\?\" Then
    Path = Mid$(Path, 5)
  End If
  If Plan.Errors.Count < MAX_ERRORS Then Plan.Errors.Add (Path & ": " & Text)
End Sub

'Finds what is in the image already, in the folder Target and the folders in it. A folder that is there takes the
'new files in; files that are there are counted in Conflicts.
Public Sub MatchPlan(Image As IsoImage, ByVal Target As Long, Plan As ADD_PLAN)
  Dim i As Long, folder As Long, last As Long, names As Collection, c As Long, m As Long, k As String
  last = -2
  For i = 0 To (Plan.Count - 1)
    With Plan.Items(i)
      If .Parent <> last Then
        last = .Parent
        If last < 0 Then folder = Target Else folder = Plan.Items(last).Match
        Set names = New Collection
        If folder >= 0 Then
          c = Image.FirstChild(folder)
          On Error Resume Next   'two names that Windows sees as one: the first counts
          Do While c >= 0
            names.Add c, NameKey(Image.NodeName(c))
            c = Image.NextSibling(c)
          Loop
          On Error GoTo 0
        End If
      End If
      If last >= 0 Then .Blocked = Plan.Items(last).Blocked
      If Not .Blocked Then
        k = NameKey(.Name)
        m = -1
        On Error Resume Next
        m = names(k)
        On Error GoTo 0
        If m = -1 Then
          names.Add -2&, k
        ElseIf m = -2 Then
          .Blocked = True
          AddError Plan, .Path, "another one of that name is added too"
        ElseIf (Image.NodeKind(m) = nkFolder) <> .IsFolder Then
          .Blocked = True
          AddError Plan, .Path, IIf(.IsFolder, "a file of that name is in the image", "a folder of that name is in the image")
        Else
          .Match = m
          If Not .IsFolder Then Plan.Conflicts = (Plan.Conflicts + 1)
        End If
      End If
    End With
  Next i
End Sub

'Makes the changes (the caller has called BeginEdit). Returns how many files were added or replaced.
Public Function ApplyPlan(Image As IsoImage, ByVal Target As Long, Plan As ADD_PLAN, ByVal Replace As Boolean) As Long
  Dim i As Long, n As ISO_NODE, inNew As Boolean, blank As ISO_NODE
  For i = 0 To (Plan.Count - 1)
    With Plan.Items(i)
      If Not .Blocked Then
        n = blank
        n.Name = .Name
        n.Size = .Size
        n.HasDate = .HasDate
        n.Modified = .Modified
        n.Hidden = .Hidden
        If .IsFolder Then n.Kind = nkFolder Else n.Source = .Path
        If .Match < 0 Then
          inNew = False
          If .Parent < 0 Then
            n.Parent = Target
          Else
            n.Parent = Plan.Items(.Parent).Node
            inNew = Plan.Items(.Parent).IsNew
          End If
          .Node = Image.AddNew(n, inNew)
          .IsNew = True
          If Not .IsFolder Then ApplyPlan = (ApplyPlan + 1)
        ElseIf .IsFolder Then
          .Node = .Match
        ElseIf Replace Then
          Image.ReplaceData .Match, n
          .Node = .Match
          ApplyPlan = (ApplyPlan + 1)
        End If
      End If
    End With
  Next i
End Function
