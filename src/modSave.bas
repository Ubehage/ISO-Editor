Attribute VB_Name = "modSave"
Option Explicit

'Writes the image with its changes to a new file (WORKPLAN T2.2). In this order:
'  PlanSave     what goes where: the trees of all file systems, the data, the boot setup; the exact size (SaveSize)
'               and what cannot be kept (SaveNotes). Nothing is written.
'  WriteImage   writes the new file from its first byte to its last.
'  CheckImage   reads the new file back: every name, size, date, position and all data.
'  ReplaceImage puts it in the place of the old one.
'  EndSave      forgets the plan.
'The new image is laid out anew, so deleted data takes no room. Everything that names a sector follows: modSaveIso
'(ISO 9660, Joliet, Rock Ridge), modSaveUdf (UDF) and modSaveBoot (boot catalog, boot info tables, partition tables).
'
'The tree in the window is one file system's. The others the image has are read again and matched with it file by
'file (by name, or by the data they share), so that each keeps its own names and attributes: Rock Ridge permissions,
'short ISO 9660 names that old boot code looks for, and files only one of them has.

Public Const TREE_ISO As Long = 0       'plain or with Rock Ridge
Public Const TREE_JOLIET As Long = 1
Public Const TREE_UDF As Long = 2

Private Const NO_DATA As Currency = 100000000000000@
Private Const BLOCK_BYTES As Long = 1048576
Private Const PAD_SECTORS As Long = 150         'drives read ahead past the end of a burnt disc
Private Const MOVEFILE_REPLACE_EXISTING As Long = 1
Private Const MOVEFILE_WRITE_THROUGH As Long = 8

Private Declare Function MoveFileExW Lib "kernel32" (ByVal lpExistingFileName As Long, ByVal lpNewFileName As Long, ByVal dwFlags As Long) As Long
Private Const DELETE_ACCESS As Long = &H10000
Private Const OPEN_EXISTING As Long = 3
Private Declare Function CreateFileW Lib "kernel32" (ByVal lpFileName As Long, ByVal dwDesiredAccess As Long, ByVal dwShareMode As Long, ByVal lpSecurityAttributes As Long, ByVal dwCreationDisposition As Long, ByVal dwFlagsAndAttributes As Long, ByVal hTemplateFile As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal hObject As Long) As Long
Private Declare Function DeleteFileW Lib "kernel32" (ByVal lpFileName As Long) As Long

'A file or folder as one file system will have it. A folder's children lie together: First to First + Count - 1.
Public Type OUT_NODE
  Main As Long            'the node of the tree in the window, or -1
  Old As Long             'the node of this file system's own tree as it was read, or -1
  Parent As Long
  First As Long
  Count As Long
  Kind As IsoNodeKind
  Name As String
  Id As String            'ISO 9660 and Joliet: the stored name
  NewName As Boolean      'the name is not the one in Extra
  Size As Currency
  HasDate As Boolean
  Modified As Date
  Hidden As Boolean
  HasMode As Boolean
  Mode As Long
  Uid As Currency
  Gid As Currency
  Extra As String
  Entry As Currency       'UDF: the old file entry; 0 = none
  Item As Long            'its data in SaveItems, or -1
  Number As Long          'a folder's number in the path table
  SubFolders As Long
  Sector As Long          'ISO 9660: the folder's records; UDF: the file entry
  DataSector As Long      'UDF: the folder's records
  Bytes As Long           'a folder's records
  MoreBytes As Long       'Rock Ridge entries that do not fit in the records; they follow the folder
End Type

Public Type OUT_TREE
  Used As Boolean
  System As IsoTree
  Image As Long           'index in SaveImages of the image its old nodes are in
  Mode As Long
  N() As OUT_NODE
  Count As Long
  Folders As Long
  LongIds As Boolean      'names up to 31 characters and not only 8.3
  Versions As Boolean     '";1" after the names
  PathBytes As Long
  PathL As Long           'sectors of the two path tables
  PathM As Long
End Type

'One piece of data; several files may share it.
Public Type SAVE_ITEM
  Size As Currency
  Image As Long           'index in SaveImages
  Node As Long            'whose data it is; -1 = the bytes from Pos on
  Pos As Currency         'where it was; -1 = it comes from a disk
  Sector As Long          'where it goes
  Crc As Long
  Catalog As Boolean      'the boot catalog
  InfoTable As Boolean
  Grub2Info As Boolean
  AtEnd As Boolean        'a partition's data after the file system
  Boot As BootSource      'a boot image that comes into the image now
End Type

Private Const MODE_OWN As Long = 0      'the tree in the window
Private Const MODE_MATCHED As Long = 1  'another tree of the same files
Private Const MODE_AS_IS As Long = 2    'another tree with files of its own: not changed
Private Const MODE_FRESH As Long = 3    'made from the tree in the window

Public SaveTrees(0 To 2) As OUT_TREE
Public SaveImages(0 To 2) As IsoImage   '0 = the image in the window, 1 and 2 = the same file, read as another tree
Public SaveItems() As SAVE_ITEM
Public SaveItemCount As Long
Public SaveOrder() As Long              'the items from the first sector to the last
Public SaveBoot As BOOT_SETUP
Public SaveEntryItem() As Long          'per boot entry its item, or -1
Public SavePartItem() As Long           'per partition
Public SaveSectors As Currency          'the new image's size
Public SaveLabel As String
Public SaveLabelChanged As Boolean

Private m_Notes As Collection
Private m_Keys As Collection            'what an item's data is -> its index
Private m_Map() As Long                 'main node -> node of the other tree
Private m_Back() As Long                'and back
Private m_Dead As Collection            'positions of data that only deleted files had
Private m_IsFat As Boolean              'a floppy image: modFatSave.bas does the work
Private m_LeftOut As Long
Private m_FirstLeftOut As String
Private m_Shortened As Long
Private m_FirstShortened As String

'--- The plan ---

Public Property Get SaveNotes() As Collection
  Set SaveNotes = m_Notes
End Property

Public Property Get SaveSize() As Currency
  If m_IsFat Then SaveSize = FatSaveSize Else SaveSize = (SaveSectors * ISO_SECTOR)
End Property

Public Sub AddNote(ByVal Text As String)
  m_Notes.Add Text
End Sub

Public Sub EndSave()
  Dim i As Long, blank As OUT_TREE, none As BOOT_SETUP
  m_IsFat = False
  FatEndSave
  For i = 0 To 2
    SaveTrees(i) = blank
    Set SaveImages(i) = Nothing
  Next i
  Erase SaveItems
  Erase SaveOrder
  Erase SaveEntryItem
  Erase SavePartItem
  Erase m_Map
  Erase m_Back
  SaveItemCount = 0
  SaveBoot = none
  Set m_Keys = Nothing
  Set m_Dead = Nothing
  OutClose
End Sub

'Returns "" or why the image cannot be saved.
Public Function PlanSave(Image As IsoImage) As String
  Dim v As Variant
  EndSave
  On Error GoTo Failed
  Set m_Notes = New Collection
  Set m_Keys = New Collection
  ReDim SaveItems(0 To 255)
  m_LeftOut = 0
  m_Shortened = 0
  Set SaveImages(0) = Image
  Image.GetBoot SaveBoot
  SaveLabel = Image.Label
  SaveLabelChanged = Image.LabelChanged
  For Each v In Image.Losses
    AddLoss CStr(v)
  Next v
  If Image.IsFat Then
    m_IsFat = True
    PlanSave = FatPlan(Image)
    Exit Function
  End If
  PlanTrees Image
  PlanBoot
  AddNotes Image
  LayOut
  Exit Function
Failed:
  PlanSave = ("The new image could not be planned: " & Err.Description & ".")
End Function

Private Sub AddLoss(ByVal Text As String)
  AddNote ("Not kept: " & Text & ".")
End Sub

Private Sub PlanTrees(Image As IsoImage)
  Dim sys As IsoTree
  If Image.IsNew Then
    BuildTree TREE_UDF, itUdf, 0, MODE_OWN
    BuildTree TREE_ISO, itIso9660, 0, MODE_FRESH
    BuildTree TREE_JOLIET, itJoliet, 0, MODE_FRESH
    Exit Sub
  End If
  If Image.HasTree(itUdf) Then
    If Image.Tree = itUdf Then
      BuildTree TREE_UDF, itUdf, 0, MODE_OWN
    Else
      AddNote "The UDF file system is damaged and is left out."
    End If
  End If
  If Image.HasTree(itIso9660) Then
    If Image.HasTree(itRockRidge) Then sys = itRockRidge Else sys = itIso9660
    PlanOther Image, TREE_ISO, sys, 1
  End If
  If (Not SaveTrees(TREE_ISO).Used) And SaveBoot.Rebuilt And (SaveBoot.EntryCount > 0) Then
    BuildTree TREE_ISO, itIso9660, 0, MODE_FRESH
    AddNote "ISO 9660 is added: a PC finds the boot images through it."
  End If
  If Image.HasTree(itJoliet) Then PlanOther Image, TREE_JOLIET, itJoliet, 2
  If (Not SaveTrees(TREE_JOLIET).Used) And (Not SaveTrees(TREE_UDF).Used) And (SaveTrees(TREE_ISO).System = itIso9660) Then AddJoliet
End Sub

'A file system that may be the one in the window or another one.
Private Sub PlanOther(Image As IsoImage, ByVal t As Long, ByVal System As IsoTree, ByVal Slot As Long)
  Dim other As IsoImage, ok As Boolean, asIs As Boolean, v As Variant
  If (Image.Tree = System) Or ((t = TREE_ISO) And (Image.Tree = itIso9660)) Then
    BuildTree t, Image.Tree, 0, MODE_OWN
    Exit Sub
  End If
  Set other = New IsoImage
  ok = other.OpenImage(Image.Path, System)
  If (Not ok) And (System = itRockRidge) Then
    AddLoss "Rock Ridge, which is damaged (permissions, owners and links)"
    System = itIso9660
    ok = other.OpenImage(Image.Path, System)
  End If
  If Not ok Then
    AddNote (Image.TreeName(System) & " is damaged. It is made again from the files shown in the window.")
    BuildTree t, System, 0, MODE_FRESH
    Exit Sub
  End If
  For Each v In other.Losses
    If FindKeyText(Image.Losses, CStr(v)) = False Then AddLoss CStr(v)
  Next v
  Set SaveImages(Slot) = other
  asIs = MatchTrees(Image, other)
  FindDead Image
  BuildTree t, System, Slot, IIf(asIs, MODE_AS_IS, MODE_MATCHED)
End Sub

Private Function FindKeyText(c As Collection, ByVal Text As String) As Boolean
  Dim v As Variant
  For Each v In c
    If v = Text Then FindKeyText = True
  Next v
End Function

'An image with nothing but plain ISO 9660 cannot hold a name such as "Read me.txt". Joliet is added for it.
Private Sub AddJoliet()
  Dim i As Long, s As String
  With SaveTrees(TREE_ISO)
    For i = 1 To (.Count - 1)
      If .N(i).NewName Then
        s = StripVersion(.N(i).Id)
        If (.N(i).Kind <> nkFolder) And (Right$(s, 1) = ".") Then s = Left$(s, (Len(s) - 1))
        If StrComp(s, .N(i).Name, vbBinaryCompare) <> 0 Then
          s = .N(i).Name
          Exit For
        End If
      End If
    Next i
    If i >= .Count Then Exit Sub
  End With
  BuildTree TREE_JOLIET, itJoliet, 0, MODE_FRESH
  AddNote ("This image has only the short names of ISO 9660. Joliet is added to keep new names such as """ & s & """; DOS will show a short form of them.")
End Sub

Private Sub AddNotes(Image As IsoImage)
  If m_LeftOut = 1 Then AddNote ("Left out, because its data cannot be read: " & m_FirstLeftOut)
  If m_LeftOut > 1 Then AddNote (CStr(m_LeftOut) & " files are left out, because their data cannot be read, for example " & m_FirstLeftOut)
  If m_Shortened = 1 Then AddNote ("This name is too long for the image and is shortened: " & m_FirstShortened)
  If m_Shortened > 1 Then AddNote (CStr(m_Shortened) & " names are too long for the image and are shortened, for example " & m_FirstShortened)
  If SaveLabelChanged Then
    If (SaveTrees(TREE_ISO).System = itRockRidge) And (SaveBoot.EntryCount > 0) Then AddNote "The label is changed. Some Linux discs look for their own label when they start, and no longer start without it."
    If SaveTrees(TREE_JOLIET).Used And (Not SaveTrees(TREE_UDF).Used) And (Len(SaveLabel) > 16) Then AddNote ("Windows shows only the first 16 characters of the label: " & Left$(SaveLabel, 16))
  End If
End Sub

'What a CD has and an ISO has not, when its bytes are saved and no plan is made.
Public Sub LossNotes(Image As IsoImage)
  Dim i As Long
  Set m_Notes = New Collection
  For i = 1 To Image.CdLosses.Count
    AddNote ("Not kept: " & Image.CdLosses(i) & ".")
  Next i
End Sub

'--- Which file of another tree is which ---

Private Function AddKey(c As Collection, ByVal Key As String, ByVal Value As Long) As Boolean
  On Error Resume Next
  c.Add Value, Key
  AddKey = (Err.Number = 0)
  On Error GoTo 0
End Function

Private Function FindKey(c As Collection, ByVal Key As String) As Long
  FindKey = -1
  On Error Resume Next
  FindKey = c.Item(Key)
  On Error GoTo 0
End Function

'Where a file's data was and how much (also for one that has been replaced).
Private Sub OldData(Image As IsoImage, n As ISO_NODE, Pos As Currency, Size As Currency)
  Dim x As ISO_EXTENT, i As Long
  Pos = NO_DATA
  Size = 0
  For i = n.FirstExtent To ((n.FirstExtent + n.ExtentCount) - 1)
    Image.GetExtent i, x
    If (i = n.FirstExtent) And (x.Pos >= 0) Then Pos = x.Pos
    Size = (Size + x.Length)
  Next i
End Sub

'Per node the first data position of the files in it: it tells folders apart whose names differ.
Private Sub FirstPositions(Image As IsoImage, p() As Currency)
  Dim i As Long, n As ISO_NODE, size As Currency
  ReDim p(0 To (Image.NodeCount - 1))
  For i = 0 To (Image.NodeCount - 1)
    p(i) = NO_DATA
  Next i
  For i = (Image.NodeCount - 1) To 1 Step -1
    Image.GetNode i, n
    If Not n.Added Then
      If n.Kind <> nkFolder Then OldData Image, n, p(i), size
      If p(i) < p(n.Parent) Then p(n.Parent) = p(i)
    End If
  Next i
End Sub

'Fills m_Map and m_Back. True when the other tree is one of its own: fewer than half of the files are in it (a
'Windows disc has only a readme in its ISO 9660 tree).
Private Function MatchTrees(Image As IsoImage, Other As IsoImage) As Boolean
  Dim i As Long, mainPos() As Currency, otherPos() As Currency, files As Long, found As Long, n As ISO_NODE
  ReDim m_Map(0 To (Image.NodeCount - 1))
  ReDim m_Back(0 To (Other.NodeCount - 1))
  For i = 0 To UBound(m_Map)
    m_Map(i) = -1
  Next i
  For i = 0 To UBound(m_Back)
    m_Back(i) = -1
  Next i
  FirstPositions Image, mainPos
  FirstPositions Other, otherPos
  m_Map(0) = 0
  m_Back(0) = 0
  'A folder always has a lower number than what is in it.
  For i = 0 To UBound(m_Map)
    Image.GetNode i, n
    If n.Kind = nkFolder Then
      If m_Map(i) >= 0 Then MatchFolder Image, i, mainPos, Other, m_Map(i), otherPos
    ElseIf Not n.Added Then
      files = (files + 1)
      If m_Map(i) >= 0 Then found = (found + 1)
    End If
  Next i
  MatchTrees = ((found * 2) < files)
End Function

Private Sub MatchFolder(Image As IsoImage, ByVal Folder As Long, MainPos() As Currency, Other As IsoImage, ByVal OtherFolder As Long, OtherPos() As Currency)
  Dim keys As Collection, c As Long, n As ISO_NODE, pos As Currency, size As Currency, k As String, hit As Long
  Set keys = New Collection
  Other.GetNode OtherFolder, n
  c = n.FirstChild
  Do While c >= 0
    Other.GetNode c, n
    k = IIf(n.Kind = nkFolder, "d", "f")
    OldData Other, n, pos, size
    Call AddKey(keys, (k & "n" & n.Name), c)
    Call AddKey(keys, (k & "s" & ShortKey(n.Name)), c)
    If n.Kind = nkFolder Then
      If OtherPos(c) < NO_DATA Then Call AddKey(keys, ("dp" & CStr(OtherPos(c))), c)
    ElseIf size > 0 Then
      Call AddKey(keys, ("fp" & CStr(pos) & "/" & CStr(size)), c)
    End If
    c = n.NextSibling
  Loop
  Image.GetNode Folder, n
  c = n.FirstChild
  Do While c >= 0
    Image.GetNode c, n
    If Not n.Added Then
      If Len(n.OldName) > 0 Then n.Name = n.OldName
      k = IIf(n.Kind = nkFolder, "d", "f")
      OldData Image, n, pos, size
      hit = FreeMatch(keys, (k & "n" & n.Name), Other, n.Kind, pos, size)
      If hit < 0 Then
        If n.Kind = nkFolder Then
          If MainPos(c) < NO_DATA Then hit = FreeMatch(keys, ("dp" & CStr(MainPos(c))), Other, n.Kind, pos, size)
        ElseIf size > 0 Then
          hit = FreeMatch(keys, ("fp" & CStr(pos) & "/" & CStr(size)), Other, n.Kind, pos, size)
        End If
      End If
      If hit < 0 Then hit = FreeMatch(keys, (k & "s" & ShortKey(n.Name)), Other, n.Kind, pos, size)
      If hit >= 0 Then
        m_Map(c) = hit
        m_Back(hit) = c
      End If
    End If
    c = n.NextSibling
  Loop
End Sub

'The node a key names, when it is not taken yet and can be the same file.
Private Function FreeMatch(Keys As Collection, ByVal Key As String, Other As IsoImage, ByVal Kind As IsoNodeKind, ByVal Pos As Currency, ByVal Size As Currency) As Long
  Dim hit As Long, n As ISO_NODE, p As Currency, s As Currency
  FreeMatch = -1
  hit = FindKey(Keys, Key)
  If hit < 0 Then Exit Function
  If m_Back(hit) >= 0 Then Exit Function
  If Kind <> nkFolder Then
    Other.GetNode hit, n
    OldData Other, n, p, s
    If s <> Size Then Exit Function
    'Small files of UDF may lie in their file entry: for the same name another place is fine.
    If (p <> Pos) And (Left$(Key, 2) <> "fn") Then Exit Function
  End If
  FreeMatch = hit
End Function

'What is left of a name in the short names of ISO 9660.
Private Function ShortKey(ByVal Name As String) As String
  Dim i As Long, ext As String
  i = InStrRev(Name, ".")
  If i > 1 Then
    ext = Left$(CleanId(Mid$(Name, (i + 1))), 3)
    Name = Left$(Name, (i - 1))
  End If
  ShortKey = (Left$(CleanId(Name), 8) & "." & ext)
End Function

'The data only deleted and replaced files had. A file of another tree that has it and was not matched goes too.
Private Sub FindDead(Image As IsoImage)
  Dim i As Long, n As ISO_NODE, pos As Currency, size As Currency
  Set m_Dead = New Collection
  If Not Image.Unsaved Then Exit Sub
  For i = 1 To (Image.NodeCount - 1)
    Image.GetNode i, n
    If (n.Kind <> nkFolder) And (Not n.Added) Then
      If (Not Image.IsAlive(i)) Or (Len(n.Source) > 0) Then
        OldData Image, n, pos, size
        If pos < NO_DATA Then Call AddKey(m_Dead, ("p" & CStr(pos)), i)
      End If
    End If
  Next i
  If m_Dead.Count = 0 Then Exit Sub
  On Error Resume Next
  For i = 1 To (Image.NodeCount - 1)
    Image.GetNode i, n
    If (n.Kind <> nkFolder) And (Not n.Added) And (Len(n.Source) = 0) Then
      If Image.IsAlive(i) Then
        OldData Image, n, pos, size
        If pos < NO_DATA Then m_Dead.Remove ("p" & CStr(pos))
      End If
    End If
  Next i
  On Error GoTo 0
End Sub

Private Function IsDead(Other As IsoImage, ByVal Node As Long) As Boolean
  Dim n As ISO_NODE, pos As Currency, size As Currency
  If m_Dead.Count = 0 Then Exit Function
  Other.GetNode Node, n
  If n.Kind = nkFolder Then Exit Function
  OldData Other, n, pos, size
  If pos < NO_DATA Then IsDead = (FindKey(m_Dead, ("p" & CStr(pos))) >= 0)
End Function

'--- The trees ---

Private Sub BuildTree(ByVal t As Long, ByVal System As IsoTree, ByVal Slot As Long, ByVal Mode As Long)
  Dim i As Long
  With SaveTrees(t)
    .Used = True
    .System = System
    .Image = Slot
    .Mode = Mode
    .Count = 0
    .Folders = 0
    ReDim .N(0 To 255)
    LookAtIds t
    Select Case Mode
      Case MODE_OWN, MODE_FRESH
        AddOut t, -1, 0, -1
      Case MODE_MATCHED
        AddOut t, -1, 0, 0
      Case MODE_AS_IS
        AddOut t, -1, -1, 0
    End Select
    'The folders in the order they are found: that is also the order of the path tables.
    Do While i < .Count
      If .N(i).Kind = nkFolder Then
        .Folders = (.Folders + 1)
        .N(i).Number = .Folders
        FillFolder t, i
      End If
      i = (i + 1)
    Loop
  End With
End Sub

Private Sub FillFolder(ByVal t As Long, ByVal Folder As Long)
  Dim c As Long, mainNode As Long, oldNode As Long, n As ISO_NODE, i As Long
  With SaveTrees(t)
    mainNode = .N(Folder).Main
    oldNode = .N(Folder).Old
    .N(Folder).First = .Count
    If mainNode >= 0 Then
      c = SaveImages(0).FirstChild(mainNode)
      Do While c >= 0
        If .Mode <> MODE_MATCHED Then
          AddOut t, Folder, c, -1
        ElseIf m_Map(c) >= 0 Then
          AddOut t, Folder, c, m_Map(c)
        Else
          'A file this file system did not have before is not put into it now, only new ones.
          SaveImages(0).GetNode c, n
          If n.Added Then AddOut t, Folder, c, -1
        End If
        c = SaveImages(0).NextSibling(c)
      Loop
    End If
    If oldNode >= 0 Then
      SaveImages(.Image).GetNode oldNode, n
      c = n.FirstChild
      Do While c >= 0
        If .Mode = MODE_AS_IS Then
          AddOut t, Folder, -1, c
        ElseIf m_Back(c) < 0 Then
          If Not IsDead(SaveImages(.Image), c) Then AddOut t, Folder, -1, c
        End If
        SaveImages(.Image).GetNode c, n
        c = n.NextSibling
      Loop
    End If
    .N(Folder).Count = (.Count - .N(Folder).First)
    For i = .N(Folder).First To (.Count - 1)
      If .N(i).Kind = nkFolder Then .N(Folder).SubFolders = (.N(Folder).SubFolders + 1)
    Next i
    If .N(Folder).Count > 0 Then
      If .System = itUdf Then
        CheckLengths t, .N(Folder).First, (.Count - 1), 254, 127
      Else
        AssignIds t, .N(Folder).First, (.Count - 1)
        SortRange t, .N(Folder).First, (.Count - 1)
      End If
    End If
  End With
End Sub

'Adds a file or folder: its data and attributes are those of this file system's own old node when there is one, with
'what the user has changed.
Private Sub AddOut(ByVal t As Long, ByVal Parent As Long, ByVal MainNode As Long, ByVal OldNode As Long)
  Dim o As OUT_NODE, n As ISO_NODE, m As ISO_NODE, slot As Long, node As Long, blank As OUT_NODE
  o = blank
  With SaveTrees(t)
    If OldNode >= 0 Then
      slot = .Image
      node = OldNode
    Else
      node = MainNode
    End If
    SaveImages(slot).GetNode node, n
    If MainNode >= 0 Then SaveImages(0).GetNode MainNode, m
    o.Main = MainNode
    o.Old = OldNode
    o.Parent = Parent
    o.Item = -1
    o.Kind = n.Kind
    o.Name = n.Name
    o.Size = n.Size
    o.HasDate = n.HasDate
    o.Modified = n.Modified
    o.Hidden = n.Hidden
    o.HasMode = n.HasMode
    o.Mode = n.Mode
    o.Uid = n.Uid
    o.Gid = n.Gid
    If .Mode = MODE_FRESH Then
      o.NewName = True
      If (o.Kind = nkLink) Or (o.Kind = nkSpecial) Then Exit Sub
    Else
      o.Id = n.Id
      o.Extra = n.Extra
      o.Entry = n.Entry
    End If
    If MainNode > 0 Then
      If m.Added Or (Len(m.OldName) > 0) Then
        If StrComp(m.OldName, m.Name, vbBinaryCompare) <> 0 Then
          o.Name = m.Name
          o.Id = ""
          o.NewName = True
        End If
      End If
      If Len(m.Source) > 0 Then
        o.Kind = nkFile
        o.Size = m.Size
        o.HasDate = m.HasDate
        o.Modified = m.Modified
        o.Hidden = m.Hidden
        If n.Kind <> nkFile Then
          o.HasMode = False
          o.Entry = 0
          o.Extra = ""
        ElseIf .System = itRockRidge Then
          'The name and the permissions stay; the dates and a compression belonged to the old data.
          o.Extra = PickEntries(o.Extra, "NMPX", True)
        Else
          o.Extra = ""
        End If
        n.Incomplete = False
      End If
    End If
    If n.Incomplete Then
      If (slot = 0) Or (MainNode < 0) Then
        m_LeftOut = (m_LeftOut + 1)
        If m_LeftOut = 1 Then m_FirstLeftOut = SaveImages(slot).NodePath(node)
      End If
      If o.Kind <> nkFolder Then Exit Sub
    End If
    If (o.Kind <> nkFolder) And (o.Size > 0) Then
      If (MainNode >= 0) And (Len(m.Source) > 0) Then
        o.Item = DiskItem(MainNode, o.Size)
      Else
        o.Item = ImageItem(slot, node, o.Size)
      End If
    End If
    'ISO 9660 has one byte for the year, from 1900 on.
    If o.HasDate And (.System <> itUdf) Then o.HasDate = ((Year(o.Modified) >= 1900) And (Year(o.Modified) <= 2155))
    If .Count > UBound(.N) Then ReDim Preserve .N(0 To ((.Count * 2) - 1))
    .N(.Count) = o
    .Count = (.Count + 1)
  End With
End Sub

'--- Data ---

Private Function AddItem(ByVal Size As Currency, ByVal Slot As Long, ByVal Node As Long, ByVal Pos As Currency) As Long
  If SaveItemCount > UBound(SaveItems) Then ReDim Preserve SaveItems(0 To ((SaveItemCount * 2) - 1))
  SaveItems(SaveItemCount).Size = Size
  SaveItems(SaveItemCount).Image = Slot
  SaveItems(SaveItemCount).Node = Node
  SaveItems(SaveItemCount).Pos = Pos
  AddItem = SaveItemCount
  SaveItemCount = (SaveItemCount + 1)
End Function

Private Function DiskItem(ByVal Node As Long, ByVal Size As Currency) As Long
  Dim k As String
  k = ("n" & CStr(Node))
  DiskItem = FindKey(m_Keys, k)
  If DiskItem >= 0 Then Exit Function
  DiskItem = AddItem(Size, 0, Node, -1)
  Call AddKey(m_Keys, k, DiskItem)
End Function

'The data of a file in the image. Files whose data are the same pieces share one item, whichever tree they are in.
Private Function ImageItem(ByVal Slot As Long, ByVal Node As Long, ByVal Size As Currency) As Long
  Dim n As ISO_NODE, x As ISO_EXTENT, i As Long, k As String, first As Currency, start As Currency, length As Currency
  SaveImages(Slot).GetNode Node, n
  first = -1
  k = "p"
  For i = n.FirstExtent To ((n.FirstExtent + n.ExtentCount) - 1)
    SaveImages(Slot).GetExtent i, x
    If i = n.FirstExtent Then
      first = x.Pos
      start = x.Pos
    ElseIf (start >= 0) And (x.Pos = (start + length)) Then
      x.Length = (x.Length + length)
      x.Pos = start
    Else
      k = (k & CStr(start) & "+" & CStr(length) & ",")
      start = x.Pos
    End If
    length = x.Length
  Next i
  k = (k & CStr(start) & "+" & CStr(length))
  ImageItem = FindKey(m_Keys, k)
  If ImageItem >= 0 Then Exit Function
  If first < 0 Then first = 0
  ImageItem = AddItem(Size, Slot, Node, first)
  Call AddKey(m_Keys, k, ImageItem)
End Function

'The item whose data was at a position, or -1.
Private Function ItemAt(ByVal Pos As Currency) As Long
  Dim i As Long
  ItemAt = -1
  For i = 0 To (SaveItemCount - 1)
    If SaveItems(i).Pos = Pos Then
      ItemAt = i
      Exit Function
    End If
  Next i
End Function

'Bytes Offset to Offset + Count - 1 of an item into b, which must already hold them.
Public Function ReadItem(ByVal Item As Long, ByVal Offset As Currency, ByVal Count As Long, b() As Byte) As Boolean
  With SaveItems(Item)
    If Not (.Boot Is Nothing) Then
      ReadItem = .Boot.ReadInto(CLng(Offset), Count, b)
    ElseIf .Catalog And (.Pos < 0) And (.Node < 0) Then
      'A new catalog: BuildCatalog fills it.
      ReadItem = True
    ElseIf .Node >= 0 Then
      ReadItem = SaveImages(.Image).ReadData(.Node, Offset, Count, b)
    Else
      ReadItem = SaveImages(.Image).ReadRegion((.Pos + Offset), Count, b)
    End If
  End With
End Function

'What an item is, for messages.
Public Function ItemName(ByVal Item As Long) As String
  If SaveItems(Item).Node >= 0 Then
    ItemName = SaveImages(SaveItems(Item).Image).NodePath(SaveItems(Item).Node)
  ElseIf SaveItems(Item).Catalog Then
    ItemName = "the boot catalog"
  Else
    ItemName = "the boot image"
  End If
End Function

'--- Boot ---

'The boot images, the catalog and the partitions are data too. Those that are files are already in the list.
Private Sub PlanBoot()
  Dim k As Long, i As Long, it As Long, n As ISO_NODE, pos As Currency, length As Currency, imageSize As Currency, files As Currency
  imageSize = SaveImages(0).Size
  For i = 0 To (SaveItemCount - 1)
    If (SaveItems(i).Pos >= 0) And ((SaveItems(i).Pos + SaveItems(i).Size) > files) Then files = (SaveItems(i).Pos + SaveItems(i).Size)
  Next i
  If SaveBoot.EntryCount > 0 Then ReDim SaveEntryItem(0 To (SaveBoot.EntryCount - 1))
  For i = 0 To (SaveBoot.EntryCount - 1)
    it = -1
    With SaveBoot.Entries(i)
      pos = (.Sector * ISO_SECTOR)
      If Not (.NewData Is Nothing) Then
        it = AddItem(.Length, 0, -1, -1)
        Set SaveItems(it).Boot = .NewData
        SaveItems(it).InfoTable = .InfoTable
        SaveItems(it).Grub2Info = .Grub2Info
      ElseIf .Length > 0 Then
        If .Node >= 0 Then
          SaveImages(0).GetNode .Node, n
          If Not SaveImages(0).IsAlive(.Node) Then
            AddNote (SaveImages(0).NodeName(.Node) & " is deleted as a file, but its data stays in the image: " & PlatformName(.Platform) & " starts from it.")
          ElseIf Len(n.Source) > 0 Then
            it = DiskItem(.Node, n.Size)
          End If
        End If
        If it < 0 Then it = ItemAt(pos)
        If it < 0 Then it = AddItem(.Length, 0, -1, pos)
        If .InfoTable Then SaveItems(it).InfoTable = True
        If .Grub2Info Then SaveItems(it).Grub2Info = True
      Else
        AddNote ("The boot image for " & PlatformName(.Platform) & " is not in the image; its entry stays as it is.")
      End If
    End With
    SaveEntryItem(i) = it
  Next i
  If SaveBoot.Rebuilt And (SaveBoot.EntryCount = 0) Then
    'All are taken out: the image has no catalog any more.
  ElseIf SaveBoot.CatalogSector >= 0 Then
    pos = (SaveBoot.CatalogSector * ISO_SECTOR)
    it = ItemAt(pos)
    If it < 0 Then
      If (pos + ISO_SECTOR) <= imageSize Then it = AddItem(ISO_SECTOR, 0, -1, pos)
    End If
    If it >= 0 Then SaveItems(it).Catalog = True
  ElseIf SaveBoot.EntryCount > 0 Then
    it = AddItem(ISO_SECTOR, 0, -1, -1)
    SaveItems(it).Catalog = True
  End If
  'A partition after all files has data of its own (the volume's size does not tell: xorriso counts it in).
  If SaveBoot.PartCount > 0 Then ReDim SavePartItem(0 To (SaveBoot.PartCount - 1))
  For i = 0 To (SaveBoot.PartCount - 1)
    it = -1
    With SaveBoot.Parts(i)
      pos = (.Start * 512)
      length = (.Count * 512)
      If (pos > 32768) And (pos < imageSize) And (.MbrType <> &HEE) And (length > 0) Then
        it = ItemAt(pos)
        If (pos + length) > imageSize Then length = (imageSize - pos)
        For k = 0 To 1
          If (SaveBoot.MovedFrom(k) > 0) And ((SaveBoot.MovedFrom(k) * ISO_SECTOR) = pos) Then Exit For
        Next k
        If k <= 1 Then
          'The partition over a boot image that is replaced or taken out goes with it.
          it = -1
          If SaveBoot.MovedTo(k) >= 0 Then
            it = SaveEntryItem(SaveBoot.MovedTo(k))
            If pos >= files Then SaveItems(it).AtEnd = True
          End If
          length = 0
        End If
        If (it < 0) And (length > 0) And (Int(pos / ISO_SECTOR) = (pos / ISO_SECTOR)) Then
          If (.MbrType = &HEF) Or (.TypeGuid = GUID_EFI_SYSTEM) Or (pos >= files) Then it = AddItem(length, 0, -1, pos)
        End If
        If it >= 0 Then
          If SaveItems(it).Node < 0 Then
            If SaveItems(it).Size < length Then SaveItems(it).Size = length
            If (pos >= files) And (length > 0) Then SaveItems(it).AtEnd = True
          End If
        End If
      End If
    End With
    SavePartItem(i) = it
  Next i
  PlanSystemArea
End Sub

'--- The layout ---

Private Sub LayOut()
  Dim at As Long, t As Long, i As Long, keys() As String, idx() As Long, hybrid As Boolean
  hybrid = (SaveBoot.HasMbr Or SaveBoot.HasGpt)
  at = PlanDescriptors()
  If SaveTrees(TREE_UDF).Used Then at = LayOutUdf()
  For t = TREE_ISO To TREE_JOLIET
    If SaveTrees(t).Used Then at = LayOutIso(t, at)
  Next t
  If SaveItemCount > 0 Then
    ReDim keys(0 To (SaveItemCount - 1))
    ReDim SaveOrder(0 To (SaveItemCount - 1))
    'As they lay before, then what is new, then the partitions that follow the file system.
    For i = 0 To (SaveItemCount - 1)
      SaveOrder(i) = i
      With SaveItems(i)
        If .AtEnd Then
          keys(i) = ("2" & Format$(.Pos, "000000000000000"))
        ElseIf .Pos >= 0 Then
          keys(i) = ("0" & Format$(.Pos, "000000000000000"))
        Else
          keys(i) = ("1" & Format$(i, "000000000000000"))
        End If
      End With
    Next i
    ReDim idx(0 To (SaveItemCount - 1))
    MergeSort SaveOrder, idx, keys, 0, (SaveItemCount - 1)
    For i = 0 To (SaveItemCount - 1)
      SaveItems(SaveOrder(i)).Sector = at
      at = (at + SectorsOf(SaveItems(SaveOrder(i)).Size))
    Next i
  End If
  at = (at + PAD_SECTORS)
  If hybrid Then
    'Room for UDF's last anchor and GPT's second table; then whole MiB, which is a cylinder of such images.
    at = (at + 274)
    at = (((at + 511) \ 512) * 512)
  End If
  SaveSectors = at
End Sub

Public Function SectorsOf(ByVal Bytes As Currency) As Long
  SectorsOf = CLng(-Int(-(Bytes / ISO_SECTOR)))
End Function

'Sorts Idx by the keys it points to, in the order of their character codes.
Private Sub MergeSort(Idx() As Long, Tmp() As Long, Keys() As String, ByVal First As Long, ByVal Last As Long)
  Dim m As Long, i As Long, j As Long, k As Long
  If First >= Last Then Exit Sub
  m = ((First + Last) \ 2)
  MergeSort Idx, Tmp, Keys, First, m
  MergeSort Idx, Tmp, Keys, (m + 1), Last
  If StrComp(Keys(Idx(m)), Keys(Idx(m + 1)), vbBinaryCompare) <= 0 Then Exit Sub
  For i = First To Last
    Tmp(i) = Idx(i)
  Next i
  i = First
  j = (m + 1)
  For k = First To Last
    If j > Last Then
      Idx(k) = Tmp(i)
      i = (i + 1)
    ElseIf i > m Then
      Idx(k) = Tmp(j)
      j = (j + 1)
    ElseIf StrComp(Keys(Tmp(j)), Keys(Tmp(i)), vbBinaryCompare) < 0 Then
      Idx(k) = Tmp(j)
      j = (j + 1)
    Else
      Idx(k) = Tmp(i)
      i = (i + 1)
    End If
  Next k
End Sub

'A folder's files in the order ISO 9660 asks for.
Private Sub SortRange(ByVal t As Long, ByVal First As Long, ByVal Last As Long)
  Dim keys() As String, idx() As Long, tmp() As Long, i As Long, n As Long, s As String, k As Long, copy() As OUT_NODE
  n = ((Last - First) + 1)
  ReDim keys(0 To (n - 1))
  ReDim idx(0 To (n - 1))
  ReDim tmp(0 To (n - 1))
  With SaveTrees(t)
    For i = 0 To (n - 1)
      s = .N(First + i).Id
      If .N(First + i).Kind <> nkFolder Then
        'Name and extension are compared one after the other, the shorter one filled up.
        s = StripVersion(s)
        k = InStrRev(s, ".")
        If k > 0 Then s = (Left$(s, (k - 1)) & ChrW$(1) & Mid$(s, (k + 1)))
      End If
      keys(i) = s
      idx(i) = i
    Next i
    MergeSort idx, tmp, keys, 0, (n - 1)
    ReDim copy(0 To (n - 1))
    For i = 0 To (n - 1)
      copy(i) = .N(First + idx(i))
    Next i
    For i = 0 To (n - 1)
      .N(First + i) = copy(i)
    Next i
  End With
End Sub

'--- Stored names ---

'How the image names its files: 8.3 or longer, with or without versions. New names follow that.
Private Sub LookAtIds(ByVal t As Long)
  Dim i As Long, n As ISO_NODE, files As Long, s As String, k As Long, img As IsoImage
  With SaveTrees(t)
    .LongIds = False
    .Versions = False
    If (.Mode <> MODE_FRESH) And (.System <> itUdf) Then
      Set img = SaveImages(.Image)
      For i = 1 To (img.NodeCount - 1)
        img.GetNode i, n
        If Not n.Added Then
          s = StripVersion(n.Id)
          If n.Kind = nkFolder Then
            If Len(s) > 8 Then .LongIds = True
          Else
            files = (files + 1)
            If Len(s) < Len(n.Id) Then .Versions = True
            k = InStrRev(s, ".")
            If k = 0 Then k = (Len(s) + 1)
            If (k > 9) Or ((Len(s) - k) > 3) Then .LongIds = True
          End If
        End If
      Next i
    End If
    If files = 0 Then
      'A new image has 8.3 names there, for DOS; everything else reads the names of UDF or Joliet.
      .LongIds = Not SaveImages(0).IsNew
      .Versions = True
    End If
  End With
End Sub

Private Sub NoteShortened(ByVal Name As String)
  m_Shortened = (m_Shortened + 1)
  If m_Shortened = 1 Then m_FirstShortened = Name
End Sub

'Only letters, digits and "_".
Private Function CleanId(ByVal Text As String) As String
  Dim i As Long, c As String
  For i = 1 To Len(Text)
    c = UCase$(Mid$(Text, i, 1))
    If ((c >= "A") And (c <= "Z") And (AscW(c) < 128) And (AscW(c) > 0)) Or ((c >= "0") And (c <= "9") And (AscW(c) < 58) And (AscW(c) > 0)) Then CleanId = (CleanId & c) Else CleanId = (CleanId & "_")
  Next i
End Function

Private Function CleanJoliet(ByVal Text As String) As String
  Dim i As Long, c As Long
  For i = 1 To Len(Text)
    c = (AscW(Mid$(Text, i, 1)) And &HFFFF&)
    If (c < 32) Or (InStr("*/:;?\", Mid$(Text, i, 1)) > 0) Then Mid$(Text, i, 1) = "_"
  Next i
  CleanJoliet = Text
End Function

'Gives the new files and folders of one folder the names they are stored under.
Private Sub AssignIds(ByVal t As Long, ByVal First As Long, ByVal Last As Long)
  Dim used As Collection, i As Long, base As String, ext As String, k As Long, baseMax As Long, extMax As Long, id As String
  Dim number As Long, folder As Boolean, joliet As Boolean, digits As String
  Set used = New Collection
  With SaveTrees(t)
    joliet = (.System = itJoliet)
    For i = First To Last
      If Len(.N(i).Id) > 0 Then Call AddKey(used, StripVersion(.N(i).Id), i)
    Next i
    For i = First To Last
      If Len(.N(i).Id) = 0 Then
        folder = (.N(i).Kind = nkFolder)
        base = .N(i).Name
        ext = ""
        k = InStrRev(base, ".")
        If (k > 0) And (Not folder) Then
          ext = Mid$(base, (k + 1))
          base = Left$(base, (k - 1))
        End If
        If joliet Then
          'Up to 103 characters, as many programs write them and Windows and Linux read them.
          If (Len(.N(i).Name) > 103) And ((.Mode = MODE_OWN) Or (.Mode = MODE_FRESH)) And (Not SaveImages(0).IsNew) Then NoteShortened .N(i).Name
          base = CleanJoliet(base)
          ext = CleanJoliet(ext)
          If Len(ext) > 50 Then ext = Left$(ext, 50)
          baseMax = (102 - Len(ext))
        Else
          base = CleanId(base)
          ext = CleanId(ext)
          If .LongIds Then
            extMax = 10
            If Len(ext) > extMax Then ext = Left$(ext, extMax)
            If folder Then baseMax = 31 Else baseMax = (30 - Len(ext))
          Else
            baseMax = 8
            If Len(ext) > 3 Then ext = Left$(ext, 3)
          End If
          If (Len(base) = 0) And (Len(ext) = 0) Then base = "_"
        End If
        If Len(base) > baseMax Then base = Left$(base, baseMax)
        id = JoinId(base, ext, folder, joliet)
        Do While FindKey(used, id) >= 0
          digits = Format$(number, "000")
          number = (number + 1)
          If (Len(base) + Len(digits)) > baseMax Then
            id = JoinId((Left$(base, (baseMax - Len(digits))) & digits), ext, folder, joliet)
          Else
            id = JoinId((base & digits), ext, folder, joliet)
          End If
        Loop
        Call AddKey(used, id, i)
        If (Not folder) And .Versions Then id = (id & ";1")
        .N(i).Id = id
      End If
    Next i
  End With
End Sub

Private Function JoinId(ByVal Base As String, ByVal Ext As String, ByVal Folder As Boolean, ByVal Joliet As Boolean) As String
  JoinId = Base
  If Folder Then Exit Function
  'ISO 9660 asks for the "." also without an extension.
  If (Len(Ext) > 0) Or (Not Joliet) Then JoinId = (JoinId & "." & Ext)
End Function

'UDF: names that do not fit are shortened.
Private Sub CheckLengths(ByVal t As Long, ByVal First As Long, ByVal Last As Long, ByVal NarrowMax As Long, ByVal WideMax As Long)
  Dim i As Long, n As Long, k As Long, ext As String
  With SaveTrees(t)
    For i = First To Last
      If IsNarrow(.N(i).Name) Then n = NarrowMax Else n = WideMax
      If Len(.N(i).Name) > n Then
        NoteShortened .N(i).Name
        k = InStrRev(.N(i).Name, ".")
        If (k > 0) And ((Len(.N(i).Name) - k) < 20) Then ext = Mid$(.N(i).Name, k) Else ext = ""
        .N(i).Name = (Left$(.N(i).Name, (n - Len(ext))) & ext)
      End If
    Next i
  End With
End Sub

'All characters fit in 8 bits.
Public Function IsNarrow(ByVal Text As String) As Boolean
  Dim i As Long
  For i = 1 To Len(Text)
    If (AscW(Mid$(Text, i, 1)) And &HFF00&) <> 0 Then Exit Function
  Next i
  IsNarrow = True
End Function

'--- Writing ---

'Writes the new image to Path, a file that must not exist yet. Returns "" when all is written, "-" when the user has
'cancelled, else what went wrong. The unfinished file is deleted then.
Public Function WriteImage(ByVal Path As String, Progress As SaveProgress) As String
  Dim e As Long, s As String
  e = OutCreate(Path, SaveSize)
  If e <> 0 Then
    WriteImage = ErrorText(e)
    'The file is only this run's when it could be made: with "exists already" it is not.
    If (e <> 80) And (e <> 183) Then DropFile Path
    Exit Function
  End If
  On Error GoTo Failed
  If m_IsFat Then s = FatWrite(Progress) Else s = WriteAll(Progress)
  If Len(s) = 0 Then
    If Not OutFinish() Then s = ErrorText(OutError)
  End If
Done:
  If Len(s) > 0 Then DropFile Path
  WriteImage = s
  Exit Function
Failed:
  s = ("The new image could not be written: " & Err.Description & ".")
  Resume Done
End Function

Public Sub DropFile(ByVal Path As String)
  OutClose
  Call DeleteFileW(StrPtr(Path))
End Sub

Private Function WriteAll(Progress As SaveProgress) As String
  Dim b() As Byte, t As Long, i As Long
  BuildSystemArea b
  If Not OutWrite(b, 32768) Then GoTo Failed
  If Not WriteDescriptors() Then GoTo Failed
  If SaveTrees(TREE_UDF).Used Then
    If Not WriteUdf() Then GoTo Failed
  End If
  For t = TREE_ISO To TREE_JOLIET
    If SaveTrees(t).Used Then
      If Not WriteIso(t) Then GoTo Failed
    End If
  Next t
  For i = 0 To (SaveItemCount - 1)
    WriteAll = WriteItem(SaveOrder(i), Progress)
    If Len(WriteAll) > 0 Then Exit Function
  Next i
  If SaveTrees(TREE_UDF).Used Then
    If Not WriteLastAnchor() Then GoTo Failed
  End If
  If Not WriteSecondGpt() Then GoTo Failed
  If Not OutPadTo(SaveSize) Then GoTo Failed
  Exit Function
Failed:
  WriteAll = ErrorText(OutError)
End Function

Private Function WriteItem(ByVal Item As Long, Progress As SaveProgress) As String
  Dim b() As Byte, done As Currency, n As Long, name As String, whole As Boolean, tail() As Byte
  name = ItemName(Item)
  With SaveItems(Item)
    If Not OutPadTo(CCur(.Sector) * ISO_SECTOR) Then
      WriteItem = ErrorText(OutError)
      Exit Function
    End If
    whole = (.Catalog Or .InfoTable Or .Grub2Info)
    If whole And (.Size > 268435456) Then
      WriteItem = ("The boot image " & name & " is too large to be updated.")
      Exit Function
    End If
    If whole Then n = CLng(.Size) Else n = BLOCK_BYTES
    ReDim b(0 To (n - 1))
    .Crc = 0
    Do While done < .Size
      If Not Progress.Report((CCur(.Sector) * ISO_SECTOR) + done, (SaveSize * 2), ("Writing " & name)) Then
        WriteItem = "-"
        Exit Function
      End If
      If (.Size - done) < n Then n = CLng(.Size - done)
      If Not ReadItem(Item, done, n, b) Then
        WriteItem = ("The data of " & name & " could not be read.")
        If (.Pos < 0) Then WriteItem = (WriteItem & " The file on the disk has been changed, moved or is in use.")
        Exit Function
      End If
      If .Catalog Then PatchCatalog b
      If .Grub2Info Or .InfoTable Then PatchBootImage Item, b
      .Crc = CrcOf(.Crc, b, n)
      If Not OutWrite(b, n) Then
        WriteItem = ErrorText(OutError)
        Exit Function
      End If
      done = (done + n)
    Loop
  End With
End Function

'--- Checking ---

'Reads the new image back. Returns "", "-" when cancelled, or what is not as it was planned.
Public Function CheckImage(ByVal Path As String, Progress As SaveProgress) As String
  Dim img As IsoImage, t As Long, f As IsoFile, e As Long, i As Long
  On Error GoTo Failed
  If m_IsFat Then
    CheckImage = FatCheck(Path, Progress)
    Exit Function
  End If
  For t = TREE_ISO To TREE_UDF
    If SaveTrees(t).Used Then
      Set img = New IsoImage
      If Not img.OpenImage(Path, SaveTrees(t).System) Then
        CheckImage = (img.TreeName(SaveTrees(t).System) & " cannot be read back: " & img.ErrText)
        Exit Function
      End If
      If img.Size <> SaveSize Then
        CheckImage = "The size is wrong."
        Exit Function
      End If
      CheckImage = CheckTree(t, img)
      If Len(CheckImage) = 0 Then CheckImage = CheckBoot(img)
      If Len(CheckImage) > 0 Then Exit Function
      Set img = Nothing
    End If
  Next t
  Set f = New IsoFile
  e = f.OpenFile(Path)
  If e <> 0 Then
    CheckImage = ErrorText(e)
    Exit Function
  End If
  For i = 0 To (SaveItemCount - 1)
    CheckImage = CheckItem(SaveOrder(i), f, Progress)
    If Len(CheckImage) > 0 Then Exit For
  Next i
  f.CloseFile
  Exit Function
Failed:
  CheckImage = ("The new image could not be checked: " & Err.Description & ".")
End Function

'The reader finds the files in the order they were written.
Private Function CheckTree(ByVal t As Long, Image As IsoImage) As String
  Dim i As Long, n As ISO_NODE, x As ISO_EXTENT, pos As Currency, size As Currency, k As Long, bad As String, warnings As String
  With SaveTrees(t)
    If Image.WarningCount > 0 Then warnings = (" (" & Image.Warnings(1) & ")")
    If Image.NodeCount <> .Count Then
      CheckTree = (Image.TreeName(.System) & " has " & CStr(Image.NodeCount) & " files and folders and not " & CStr(.Count) & warnings & ".")
      Exit Function
    End If
    For i = 1 To (.Count - 1)
      Image.GetNode i, n
      bad = ""
      size = 0
      pos = -1
      For k = n.FirstExtent To ((n.FirstExtent + n.ExtentCount) - 1)
        Image.GetExtent k, x
        If k = n.FirstExtent Then pos = x.Pos
        If x.Pos <> (pos + size) Then bad = "data"
        size = (size + x.Length)
      Next k
      If n.Parent <> .N(i).Parent Then bad = "folder"
      If n.Kind <> .N(i).Kind Then bad = "kind"
      If .System = itUdf Then
        If StrComp(n.Name, .N(i).Name, vbBinaryCompare) <> 0 Then bad = "name"
      Else
        If StrComp(n.Id, .N(i).Id, vbBinaryCompare) <> 0 Then bad = "stored name"
        If (.System = itRockRidge) And (StrComp(n.Name, .N(i).Name, vbBinaryCompare) <> 0) Then bad = "name"
      End If
      If n.HasDate <> .N(i).HasDate Then
        If .N(i).HasDate Then bad = "date"
      ElseIf n.HasDate Then
        If Abs(DateDiff("s", n.Modified, .N(i).Modified)) > 1 Then bad = "date"
      End If
      If n.Hidden <> .N(i).Hidden Then bad = "hidden flag"
      If n.Kind = nkFolder Then
        If pos <> (CCur(IIf(.System = itUdf, .N(i).DataSector, .N(i).Sector)) * ISO_SECTOR) Then bad = "place"
      Else
        If n.Size <> .N(i).Size Then bad = "size"
        If .N(i).Item >= 0 Then
          If size <> SaveItems(.N(i).Item).Size Then bad = "length"
          If pos <> (CCur(SaveItems(.N(i).Item).Sector) * ISO_SECTOR) Then bad = "place"
        End If
      End If
      If n.Incomplete Then bad = "data"
      If Len(bad) > 0 Then
        CheckTree = ("In " & Image.TreeName(.System) & ", the " & bad & " of " & Image.NodePath(i) & " is not as it should be" & warnings & ".")
        Exit Function
      End If
    Next i
  End With
End Function

Private Function CheckBoot(Image As IsoImage) As String
  Dim b As BOOT_SETUP, i As Long, ok As Boolean
  Image.GetBoot b
  ok = ((b.EntryCount = SaveBoot.EntryCount) And ((b.HasMbr = SaveBoot.HasMbr) Or SaveBoot.Rebuilt) And (b.HasGpt = SaveBoot.HasGpt) And (b.CatalogGood = SaveBoot.CatalogGood))
  If ok Then ok = ((b.GptGood = SaveBoot.GptGood) And (b.GptUsable = SaveBoot.GptUsable))
  If ok Then
    For i = 0 To (b.EntryCount - 1)
      If SaveEntryItem(i) >= 0 Then
        If b.Entries(i).Sector <> SaveItems(SaveEntryItem(i)).Sector Then ok = False
        If b.Entries(i).Platform <> SaveBoot.Entries(i).Platform Then ok = False
        If (b.Entries(i).InfoTable <> SaveItems(SaveEntryItem(i)).InfoTable) And SaveBoot.Entries(i).InfoTable Then ok = False
        If (b.Entries(i).Grub2Info <> SaveItems(SaveEntryItem(i)).Grub2Info) And SaveBoot.Entries(i).Grub2Info Then ok = False
      End If
    Next i
  End If
  If Not ok Then CheckBoot = "The boot setup is not as it should be."
End Function

Private Function CheckItem(ByVal Item As Long, f As IsoFile, Progress As SaveProgress) As String
  Dim b() As Byte, done As Currency, n As Long, c As Long, name As String
  name = ItemName(Item)
  n = BLOCK_BYTES
  With SaveItems(Item)
    ReDim b(0 To (n - 1))
    Do While done < .Size
      If Not Progress.Report((SaveSize + (CCur(.Sector) * ISO_SECTOR) + done), (SaveSize * 2), ("Checking " & name)) Then
        CheckItem = "-"
        Exit Function
      End If
      If (.Size - done) < n Then n = CLng(.Size - done)
      If Not f.ReadInto(((CCur(.Sector) * ISO_SECTOR) + done), n, b, 0) Then
        CheckItem = ("The data of " & name & " cannot be read back: " & ErrorText(f.LastError))
        Exit Function
      End If
      c = CrcOf(c, b, n)
      done = (done + n)
    Loop
    If c <> .Crc Then CheckItem = ("The data of " & name & " is not what was written.")
  End With
End Function

'--- Replacing ---

'Can a file be replaced now? 0 or the Windows error. It is only asked for: the file is opened with the right to
'delete it and closed again.
Public Function TestReplace(ByVal Path As String) As Long
  Dim h As Long
  h = CreateFileW(StrPtr(Path), DELETE_ACCESS, 7&, 0&, OPEN_EXISTING, 0&, 0&)
  If h = -1 Then TestReplace = Err.LastDllError Else Call CloseHandle(h)
End Function

'Gives the new file its real name; a file of that name is replaced in one step. When it is the open image, that is
'closed for the moment. Returns 0 or the Windows error; then both files are as they were.
Public Function ReplaceImage(Image As IsoImage, ByVal NewFile As String, ByVal Target As String) As Long
  Dim i As Long
  'The other trees hold the same file open.
  For i = 1 To 2
    Set SaveImages(i) = Nothing
  Next i
  Image.DetachFile
  If MoveFileExW(StrPtr(NewFile), StrPtr(Target), (MOVEFILE_REPLACE_EXISTING Or MOVEFILE_WRITE_THROUGH)) = 0 Then ReplaceImage = Err.LastDllError
  If ReplaceImage <> 0 Then Call Image.AttachFile
End Function
