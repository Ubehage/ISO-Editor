Attribute VB_Name = "modFatSave"
Option Explicit

'Saves a floppy image (WORKPLAN T6.1); modSave.bas calls it. Unlike an ISO it is not laid out anew: files that are not
'changed stay in the clusters they are in, and the boot sector stays as it is, because a disk that starts a PC may look
'for its files at fixed places. New data goes to free clusters, folders with changes get new records, and the clusters
'of deleted files are cleared.

Private Type FAT_CHANGE            'per file or folder of the image
  Alive As Boolean
  NewName As Boolean               'added or renamed: it gets a new entry
  NewData As Boolean
  Dirty As Boolean                 'a folder whose records are written anew
  Name As String
  Short As String
  LongEntries As Long
  Entries As Long
  Have As Long                     'clusters
  Need As Long
  First As Long
  Data() As Byte                   'a dirty folder: its records
End Type

Private Const BLOCK As Long = 1048576
Private Const NOT_IN_LABEL As String = "*?/\|.,;:+=[]<>"""

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, Source As Any, ByVal Length As Long)
Private Declare Function RtlCompareMemory Lib "ntdll" (Source1 As Any, Source2 As Any, ByVal Length As Long) As Long

Private m_Image As IsoImage
Private m_V As FAT_VOLUME
Private m_N() As FAT_CHANGE
Private m_Table() As Long          'the new table
Private m_Item() As Long           'per cluster: the file or folder (+ 1) whose new data goes there; 0 = as it is, -1 = cleared
Private m_Part() As Long           'which part of that data
Private m_Meta() As Byte           'everything before the first cluster
Private m_Size As Currency
Private m_LowFree As Long
Private m_IsFull As Boolean

'The last plan failed because there is no room.
Public Property Get FatIsFull() As Boolean
  FatIsFull = m_IsFull
End Property

Public Property Get FatSaveSize() As Currency
  FatSaveSize = m_Size
End Property

Public Sub FatEndSave()
  Dim blank As FAT_VOLUME
  Set m_Image = Nothing
  m_V = blank
  Erase m_N
  Erase m_Table
  Erase m_Item
  Erase m_Part
  Erase m_Meta
  m_Size = 0
End Sub

'--- The plan ---

'"" or why the image cannot be saved.
Public Function FatPlan(Image As IsoImage) As String
  Dim i As Long, count As Long, n As ISO_NODE, keep() As Byte, s As String
  Set m_Image = Image
  m_IsFull = False
  Image.GetFat m_V
  m_Size = m_V.Size
  If Image.Size > m_Size Then m_Size = Image.Size
  If (Image.Size < m_V.Size) And Not Image.IsNew Then AddNote "The image is shorter than the disk it is from. The missing part will be filled with zeros."
  count = Image.NodeCount
  ReDim m_N(0 To (count - 1))
  ReDim keep(0 To (m_V.ClusterCount + 1))
  ReDim m_Item(0 To (m_V.ClusterCount + 1))
  ReDim m_Part(0 To (m_V.ClusterCount + 1))
  m_Table = m_V.Table
  m_N(0).Alive = True
  m_N(0).Dirty = Image.LabelChanged
  For i = 1 To (count - 1)
    Image.GetNode i, n
    With m_N(i)
      .Alive = Image.IsAlive(i)
      If .Alive Then
        .NewName = n.Added
        If Len(n.OldName) > 0 Then .NewName = (.NewName Or (StrComp(n.OldName, n.Name, vbBinaryCompare) <> 0))
        .NewData = (Len(n.Source) > 0)
        .Name = IIf(.NewName, SafeFileName(n.Name), n.Name)
        If n.Added And (n.Kind = nkFolder) Then .Dirty = True
        If Not n.Added Then .First = RawCluster(n)
        If Not (n.Added Or .NewData) And ((n.Kind = nkFolder) Or (n.Size > 0)) Then MarkChain .First, keep
        If .NewName Or .NewData Then m_N(n.Parent).Dirty = True
      ElseIf n.Removed And Not n.Added Then
        m_N(n.Parent).Dirty = True
      End If
    End With
  Next i
  For i = 1 To (count - 1)
    Image.GetNode i, n
    If (Not n.Added) And ((Not m_N(i).Alive) Or m_N(i).NewData) Then FreeChain RawCluster(n), keep
  Next i
  'A damaged disk can have a cluster marked as free that a file still ends in: nothing else may get it.
  For i = 2 To (m_V.ClusterCount + 1)
    If (keep(i) <> 0) And (m_Table(i) = 0) Then m_Table(i) = IIf(m_V.Fat16, &HFFFF&, &HFFF&)
  Next i
  s = PlanFolders()
  If Len(s) = 0 Then s = PlanClusters()
  If Len(s) = 0 Then
    ReDim m_Meta(0 To (m_V.DataPos - 1))
    If Not Image.ReadRegion(0, m_V.DataPos, m_Meta) Then s = "The open image can no longer be read."
  End If
  If Len(s) = 0 Then
    For i = 0 To (count - 1)
      If m_N(i).Alive And m_N(i).Dirty Then FillFolder i
    Next i
    FillMeta
  End If
  FatPlan = s
End Function

'The first cluster, from the entry as it is in the image.
Private Function RawCluster(n As ISO_NODE) As Long
  Dim p As Long
  p = ((Len(n.Extra) - FAT_ENTRY) + 27)
  If p > 0 Then RawCluster = (AscW(Mid$(n.Extra, p, 1)) + (AscW(Mid$(n.Extra, (p + 1), 1)) * 256&))
End Function

Private Sub MarkChain(ByVal Cluster As Long, Keep() As Byte)
  Do While FatIsCluster(m_V, Cluster)
    If Keep(Cluster) <> 0 Then Exit Do
    Keep(Cluster) = 1
    Cluster = m_V.Table(Cluster)
  Loop
End Sub

'What a file that stays has in common with one that goes is not freed.
Private Sub FreeChain(ByVal Cluster As Long, Keep() As Byte)
  Do While FatIsCluster(m_V, Cluster)
    If (Keep(Cluster) <> 0) Or (m_Table(Cluster) = 0) Then Exit Do
    m_Table(Cluster) = 0
    m_Item(Cluster) = -1
    Cluster = m_V.Table(Cluster)
  Loop
End Sub

'The new short names, and how many entries each changed folder will have.
Private Function PlanFolders() As String
  Dim i As Long, c As Long, n As ISO_NODE, names As Collection, e As Long
  For i = 0 To UBound(m_N)
    If m_N(i).Alive And m_N(i).Dirty Then
      m_Image.GetNode i, n
      If n.Incomplete Then
        PlanFolders = ("The folder " & m_Image.NodePath(i) & " is damaged, so nothing in it can be changed.")
        Exit Function
      End If
      If i > 0 Then e = 2 Else e = 1
      Set names = New Collection
      c = m_Image.FirstChild(i)
      Do While c >= 0
        If Not m_N(c).NewName Then
          m_Image.GetNode c, n
          FatKnownName n.Name, Mid$(n.Extra, ((Len(n.Extra) - FAT_ENTRY) + 1), 11), "", names
          e = (e + (Len(n.Extra) \ FAT_ENTRY))
        End If
        c = m_Image.NextSibling(c)
      Loop
      c = m_Image.FirstChild(i)
      Do While c >= 0
        If m_N(c).NewName Then
          If Not FatShortName(m_N(c).Name, "", names, m_N(c).Short, m_N(c).LongEntries) Then
            PlanFolders = ("There are two files named " & m_N(c).Name & " in one folder.")
            Exit Function
          End If
          e = (e + 1 + m_N(c).LongEntries)
        End If
        c = m_Image.NextSibling(c)
      Loop
      If (i = 0) And (Len(LabelEntry()) = 0) Then e = (e - 1)
      m_N(i).Entries = e
      If (i = 0) And (e > m_V.RootEntries) Then
        m_IsFull = True
        PlanFolders = ("The main folder of this disk has room for " & NumText(m_V.RootEntries) & " entries, and " & NumText(e) & " are needed (a long name takes more than one). Put files into other folders, or use shorter names.")
        Exit Function
      ElseIf e > 65536 Then
        PlanFolders = ("There are too many files in the folder " & m_Image.NodePath(i) & ".")
        Exit Function
      End If
    End If
  Next i
End Function

Private Function PlanClusters() As String
  Dim i As Long, n As ISO_NODE, total As Currency, free As Currency, c As Long, k As Long, last As Long
  For i = 1 To UBound(m_N)
    With m_N(i)
      If .Alive And (.Dirty Or .NewData) Then
        m_Image.GetNode i, n
        If .Dirty Then
          .Need = -Int(-((.Entries * CCur(FAT_ENTRY)) / m_V.ClusterBytes))
          c = .First
          'A folder that is there already keeps its clusters. The reader has checked that they come to an end.
          Do While (Not n.Added) And FatIsCluster(m_V, c) And (.Have <= m_V.ClusterCount)
            .Have = (.Have + 1)
            c = m_V.Table(c)
          Loop
          If .Need < .Have Then .Need = .Have
        Else
          If n.Size > m_V.Size Then total = (total + n.Size) Else .Need = -Int(-(n.Size / m_V.ClusterBytes))
        End If
        total = (total + ((.Need - .Have) * CCur(m_V.ClusterBytes)))
      End If
    End With
  Next i
  For c = 2 To (m_V.ClusterCount + 1)
    If m_Table(c) = 0 Then free = (free + m_V.ClusterBytes)
  Next c
  If total > free Then
    m_IsFull = True
    PlanClusters = ("The files do not fit on this disk. It holds " & SizeText(m_Image.FatCapacity) & ", and " & SizeText(total - free) & " is missing.")
    Exit Function
  End If
  m_LowFree = 2
  For i = 1 To UBound(m_N)
    With m_N(i)
      If .Alive And (.Dirty Or .NewData) Then
        last = 0
        If .Have > 0 Then
          c = .First
          For k = 0 To (.Have - 1)
            m_Item(c) = (i + 1)
            m_Part(c) = k
            last = c
            c = m_V.Table(c)
          Next k
        Else
          .First = 0
        End If
        If .Need > .Have Then Allocate i, last
      End If
    End With
  Next i
End Function

'More clusters for a file or folder, in one piece when there is one. The free ones have been counted.
Private Sub Allocate(ByVal Node As Long, ByVal Last As Long)
  Dim count As Long, c As Long, run As Long, k As Long, start As Long
  count = (m_N(Node).Need - m_N(Node).Have)
  Do While m_Table(m_LowFree) <> 0
    m_LowFree = (m_LowFree + 1)
  Loop
  For c = m_LowFree To (m_V.ClusterCount + 1)
    If m_Table(c) = 0 Then run = (run + 1) Else run = 0
    If run = count Then
      start = ((c - count) + 1)
      Exit For
    End If
  Next c
  If start = 0 Then start = m_LowFree
  c = start
  For k = 0 To (count - 1)
    Do While m_Table(c) <> 0
      c = (c + 1)
    Loop
    If Last = 0 Then m_N(Node).First = c Else m_Table(Last) = c
    m_Table(c) = IIf(m_V.Fat16, &HFFFF&, &HFFF&)
    m_Item(c) = (Node + 1)
    m_Part(c) = (m_N(Node).Have + k)
    Last = c
  Next k
End Sub

'--- The records ---

'The label as the disk holds it: 11 characters, "" = none.
Private Function LabelText() As String
  Dim s As String, i As Long
  s = UCase$(Trim$(m_Image.Label))
  For i = 1 To Len(s)
    If (InStr(NOT_IN_LABEL, Mid$(s, i, 1)) > 0) Or ((AscW(Mid$(s, i, 1)) >= 0) And (AscW(Mid$(s, i, 1)) < 32)) Then Mid$(s, i, 1) = "_"
  Next i
  If Len(s) > 0 Then LabelText = Left$((OemBytes(s) & Space$(FAT_LABEL_CHARS)), FAT_LABEL_CHARS)
End Function

Private Function LabelEntry() As String
  Dim b(0 To 31) As Byte, s As String
  If Not m_Image.LabelChanged Then
    LabelEntry = m_V.LabelRaw
    Exit Function
  End If
  s = LabelText()
  If Len(s) = 0 Then Exit Function
  PutFatEntry b, 0, s, 8, 0, 0, False, 0
  LabelEntry = ByteText(b, 0, FAT_ENTRY)
End Function

Private Sub FillFolder(ByVal Folder As Long)
  Dim b() As Byte, p As Long, n As ISO_NODE, c As Long, order As Long, label As String, up As Long, k As Long
  m_Image.GetNode Folder, n
  If Folder = 0 Then
    ReDim b(0 To ((m_V.RootEntries * FAT_ENTRY) - 1))
    label = LabelEntry()
  Else
    ReDim b(0 To (((m_N(Folder).Need * m_V.ClusterBytes) + 63)))
    If m_N(Folder).Have > 0 Then
      If m_Image.ReadRegion(FatClusterPos(m_V, m_N(Folder).First), 64, b) Then p = 64
      If p = 64 Then
        If (b(0) <> 46) Or (b(1) <> 32) Or (b(32) <> 46) Or (b(33) <> 46) Then p = 0
      End If
    End If
    If p = 0 Then
      PutZeros b, 0, 64
      If n.Parent > 0 Then up = m_N(n.Parent).First
      PutFatEntry b, 0, ".          ", 16, m_N(Folder).First, 0, n.HasDate, n.Modified
      PutFatEntry b, FAT_ENTRY, "..         ", 16, up, 0, n.HasDate, n.Modified
      p = 64
    End If
  End If
  'In the order they are in the image: a DOS disk needs its first two files first. A label it did not have comes last.
  c = n.FirstChild
  Do While c >= 0
    If (order = m_V.LabelAfter) And (Len(label) > 0) And (Len(m_V.LabelRaw) > 0) Then
      PutBytes b, p, label
      p = (p + FAT_ENTRY)
      label = ""
    End If
    order = (order + 1)
    m_Image.GetNode c, n
    If m_N(c).Alive Then
      With m_N(c)
        If Not .NewName Then
          PutBytes b, p, n.Extra
          p = (p + Len(n.Extra))
        Else
          For k = .LongEntries To 1 Step -1
            PutFatLong b, p, .Name, .Short, k, .LongEntries
            p = (p + FAT_ENTRY)
          Next k
          If n.Added Then
            PutFatEntry b, p, .Short, (IIf(n.Kind = nkFolder, 16, 32) Or IIf(n.Hidden, 2, 0)), .First, IIf(n.Kind = nkFolder, 0@, n.Size), n.HasDate, n.Modified
          Else
            PutBytes b, p, Mid$(n.Extra, ((Len(n.Extra) - FAT_ENTRY) + 1))
            PutBytes b, p, .Short
            b(p + 12) = 0
          End If
          p = (p + FAT_ENTRY)
        End If
        If .NewData And Not n.Added Then SetData b, (p - FAT_ENTRY), .First, n
      End With
    End If
    c = n.NextSibling
  Loop
  If Len(label) > 0 Then PutBytes b, p, label
  If Folder > 0 Then ReDim Preserve b(0 To ((m_N(Folder).Need * m_V.ClusterBytes) - 1))
  m_N(Folder).Data = b
End Sub

'The entry at p gets other data; its name, attributes and the date it was made stay.
Private Sub SetData(b() As Byte, ByVal p As Long, ByVal First As Long, n As ISO_NODE)
  Dim d As Long, t As Long
  FatDate IIf(n.HasDate, n.Modified, UtcNow()), d, t
  b(p + 11) = (b(p + 11) Or 32)
  PutU16 b, (p + 22), t
  PutU16 b, (p + 24), d
  PutU16 b, (p + 26), First
  PutU32 b, (p + 28), n.Size
End Sub

'The tables, the main folder, and the label in the boot sector.
Private Sub FillMeta()
  Dim i As Long, start As Long, s As String, old As String
  start = (m_V.Reserved * m_V.SectorBytes)
  For i = 2 To (m_V.ClusterCount + 1)
    If m_Table(i) <> m_V.Table(i) Then PutFat m_Meta, start, i, m_Table(i)
  Next i
  For i = 2 To m_V.FatCount
    CopyMemory m_Meta(start + ((i - 1) * m_V.FatBytes)), m_Meta(start), m_V.FatBytes
  Next i
  If Not m_N(0).Dirty Then Exit Sub
  CopyMemory m_Meta(m_V.RootPos), m_N(0).Data(0), (m_V.RootEntries * FAT_ENTRY)
  If Not (m_Image.LabelChanged And m_V.HasBpb) Then Exit Sub
  s = LabelText()
  If StrComp(UCase$(Trim$(m_Image.Label)), Trim$(OemText(s)), vbBinaryCompare) <> 0 Then AddNote ("The label is written as " & Trim$(OemText(s)) & ".")
  'The boot sector may hold it too. It is changed there only when it was the same.
  If m_Meta(38) <> &H29 Then Exit Sub
  old = ByteText(m_Meta, 43, FAT_LABEL_CHARS)
  If old = "NO NAME    " Then old = ""
  If RTrim$(old) = RTrim$(Left$(m_V.LabelRaw, FAT_LABEL_CHARS)) Then PutBytes m_Meta, 43, IIf(Len(s) > 0, s, "NO NAME    ")
End Sub

Private Sub PutFat(b() As Byte, ByVal Start As Long, ByVal Cluster As Long, ByVal Value As Long)
  Dim p As Long
  If m_V.Fat16 Then
    PutU16 b, (Start + (Cluster * 2)), Value
    Exit Sub
  End If
  p = (Start + ((Cluster * 3) \ 2))
  If (Cluster And 1) = 0 Then
    PutU16 b, p, ((U16(b, p) And &HF000&) Or (Value And &HFFF))
  Else
    PutU16 b, p, ((U16(b, p) And 15) Or ((Value And &HFFF) * 16))
  End If
End Sub

'--- Writing and checking ---

'Everything after OutCreate. "", "-" when cancelled, or what went wrong.
Public Function FatWrite(Progress As SaveProgress) As String
  Dim pos As Currency, b() As Byte, n As Long, s As String
  ReDim b(0 To (BLOCK - 1))
  Do While pos < m_Size
    If Not Progress.Report(pos, (m_Size * 2), "Writing the new image") Then
      FatWrite = "-"
      Exit Function
    End If
    n = NextBlock(pos, b, s)
    If Len(s) = 0 Then
      If Not OutWrite(b, n) Then s = ErrorText(OutError)
    End If
    If Len(s) > 0 Then
      FatWrite = s
      Exit Function
    End If
    pos = (pos + n)
  Loop
End Function

'The new image from byte Pos on, as much as fits b. What says why it cannot be read.
Private Function NextBlock(ByVal Pos As Currency, b() As Byte, What As String) As Long
  Dim c As Long, k As Long, n As Long, item As Long, last As Currency, at As Currency, size As Currency, i As Long
  If Pos < m_V.DataPos Then
    n = (m_V.DataPos - CLng(Pos))
    If n > BLOCK Then n = BLOCK
    CopyMemory b(0), m_Meta(CLng(Pos)), n
    NextBlock = n
    Exit Function
  End If
  last = (m_V.DataPos + (CCur(m_V.ClusterCount) * m_V.ClusterBytes))
  If Pos >= last Then
    If (m_Size - Pos) < BLOCK Then n = CLng(m_Size - Pos) Else n = BLOCK
    NextBlock = OldBytes(Pos, n, b, What)
    Exit Function
  End If
  c = (CLng(Int((Pos - m_V.DataPos) / m_V.ClusterBytes)) + 2)
  item = m_Item(c)
  k = 1
  Do While (((k + 1) * m_V.ClusterBytes) <= BLOCK) And ((c + k) <= (m_V.ClusterCount + 1))
    If m_Item(c + k) <> item Then Exit Do
    If (item > 0) And (m_Part(c + k) <> (m_Part(c) + k)) Then Exit Do
    k = (k + 1)
  Loop
  n = (k * m_V.ClusterBytes)
  NextBlock = n
  If item = 0 Then
    NextBlock = OldBytes(Pos, n, b, What)
  ElseIf item < 0 Then
    PutZeros b, 0, n
  ElseIf m_N(item - 1).Dirty Then
    CopyMemory b(0), m_N(item - 1).Data(m_Part(c) * m_V.ClusterBytes), n
  Else
    item = (item - 1)
    at = (CCur(m_Part(c)) * m_V.ClusterBytes)
    size = (m_Image.NodeSize(item) - at)
    If size > n Then size = n
    If Not m_Image.ReadData(item, at, CLng(size), b) Then
      What = ("The file " & m_N(item).Name & " cannot be read from the disk it is added from, or it was changed since then.")
    End If
    For i = CLng(size) To (n - 1)
      b(i) = 0
    Next i
  End If
End Function

'As the image has it; zeros where its file ends too early.
Private Function OldBytes(ByVal Pos As Currency, ByVal n As Long, b() As Byte, What As String) As Long
  Dim have As Long
  OldBytes = n
  have = n
  If Not m_Image.IsNew Then
    If Pos >= m_Image.Size Then
      have = 0
    ElseIf (Pos + n) > m_Image.Size Then
      have = CLng(m_Image.Size - Pos)
    End If
  End If
  If have > 0 Then
    If Not m_Image.ReadRegion(Pos, have, b) Then What = ("The open image can no longer be read: " & ErrorText(m_Image.ReadError))
  End If
  If have < n Then PutZeros b, have, (n - have)
End Function

'Reads the new file back: every byte must be as planned, and the image must show the files it should have.
Public Function FatCheck(ByVal Path As String, Progress As SaveProgress) As String
  Dim f As IsoFile, e As Long, pos As Currency, n As Long, b() As Byte, b2() As Byte, s As String, img As IsoImage
  Set f = New IsoFile
  e = f.OpenFile(Path)
  If e <> 0 Then
    FatCheck = ErrorText(e)
    Exit Function
  End If
  ReDim b(0 To (BLOCK - 1))
  ReDim b2(0 To (BLOCK - 1))
  If f.Size <> m_Size Then s = "The size of the new image is wrong."
  Do While (pos < m_Size) And (Len(s) = 0)
    If Not Progress.Report((m_Size + pos), (m_Size * 2), "Checking the new image") Then
      s = "-"
      Exit Do
    End If
    n = NextBlock(pos, b, s)
    If Len(s) = 0 Then
      If Not f.ReadInto(pos, n, b2, 0) Then
        s = ("The new image cannot be read back: " & ErrorText(f.LastError))
      ElseIf RtlCompareMemory(b(0), b2(0), n) <> n Then
        s = ("The new image is not what was written, at byte 0x" & HexText(pos) & " or after it.")
      End If
    End If
    pos = (pos + n)
  Loop
  f.CloseFile
  If Len(s) = 0 Then
    Set img = New IsoImage
    If img.OpenImage(Path) Then s = CheckTree(img) Else s = ("The new image cannot be opened: " & img.ErrText)
  End If
  FatCheck = s
End Function

'The planned image in memory instead of in a file (WORKPLAN T6.2). "" or what went wrong.
Public Function FatToBytes(b() As Byte) As String
  Dim pos As Currency, n As Long, part() As Byte, s As String, img As IsoImage
  If m_Size > MAX_BOOT_BYTES Then
    FatToBytes = "It is too large for a boot image."
    Exit Function
  End If
  ReDim b(0 To (CLng(m_Size) - 1))
  ReDim part(0 To (BLOCK - 1))
  Do While pos < m_Size
    n = NextBlock(pos, part, s)
    If Len(s) > 0 Then
      FatToBytes = s
      Exit Function
    End If
    CopyMemory b(CLng(pos)), part(0), n
    pos = (pos + n)
  Loop
  Set img = New IsoImage
  If img.OpenBytes(b, "") Then FatToBytes = CheckTree(img) Else FatToBytes = ("The new image cannot be opened: " & img.ErrText)
End Function

'A larger one with the same files and label, for UEFI, which has no fixed sizes: made anew (modFat.bas). "" or why not.
Public Function FatEnlarge(Image As IsoImage, b() As Byte) As String
  Dim items() As FAT_ITEM, at() As Long, i As Long, k As Long, n As ISO_NODE, img As IsoImage
  ReDim items(0 To Image.NodeCount)
  ReDim at(0 To Image.NodeCount)
  at(0) = -1
  For i = 1 To (Image.NodeCount - 1)
    If Image.IsAlive(i) Then
      Image.GetNode i, n
      items(k).Name = n.Name
      items(k).Parent = at(n.Parent)
      items(k).IsFolder = (n.Kind = nkFolder)
      items(k).Size = n.Size
      items(k).HasDate = n.HasDate
      items(k).Modified = n.Modified
      items(k).Node = i
      at(i) = k
      k = (k + 1)
    End If
  Next i
  FatEnlarge = FatBuild(items, k, Image, b)
  If (Len(FatEnlarge) > 0) Or (Len(Image.Label) = 0) Then Exit Function
  Set img = New IsoImage
  If Not img.OpenBytes(b, "") Then
    FatEnlarge = img.ErrText
    Exit Function
  End If
  img.SetLabel Image.Label
  FatEnlarge = FatPlan(img)
  If Len(FatEnlarge) = 0 Then FatEnlarge = FatToBytes(b)
End Function

Private Function CheckTree(img As IsoImage) As String
  Dim found As Collection, paths() As String, i As Long, k As Long
  If (Not img.IsFat) Or (img.FileCount <> m_Image.FileCount) Or (img.FolderCount <> m_Image.FolderCount) Then
    CheckTree = "The new image does not show the files it should have."
    Exit Function
  End If
  If img.WarningCount > m_Image.WarningCount Then
    CheckTree = ("The new image has a fault: " & img.Warnings(1))
    Exit Function
  End If
  Set found = New Collection
  On Error Resume Next    'a damaged image can have two of one name: the first counts
  For i = 1 To (img.NodeCount - 1)
    found.Add i, NameKey(img.NodePath(i))
  Next i
  On Error GoTo 0
  ReDim paths(0 To UBound(m_N))
  For i = 1 To UBound(m_N)
    If m_N(i).Alive Then
      paths(i) = (paths(m_Image.NodeParent(i)) & "\" & m_N(i).Name)
      k = 0
      On Error Resume Next
      k = found(NameKey(paths(i)))
      On Error GoTo 0
      If k = 0 Then
        CheckTree = ("The new image does not show " & paths(i) & ".")
        Exit Function
      End If
      If (img.NodeKind(k) <> m_Image.NodeKind(i)) Or ((img.NodeSize(k) <> m_Image.NodeSize(i)) And (m_Image.WarningCount = 0)) Then
        CheckTree = ("The new image shows " & paths(i) & " with another size.")
        Exit Function
      End If
    End If
  Next i
End Function
