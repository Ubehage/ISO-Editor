Attribute VB_Name = "modFatRead"
Option Explicit

'Reads a floppy image (WORKPLAN T6.1): a FAT12 or FAT16 file system that starts at the first byte of the file, with no
'partition table before it. Also makes an empty one. Nothing the image says is trusted: every number of the boot sector
'is checked, a cluster belongs to one file only, and so no chain can go round for ever.

Public Type FAT_VOLUME
  SectorBytes As Long
  ClusterBytes As Long
  Reserved As Long         'sectors before the first table, the boot sector included
  FatCount As Long
  FatBytes As Long         'one table
  RootEntries As Long
  RootPos As Long          'bytes from the start of the image
  DataPos As Long
  ClusterCount As Long     'they are numbered from 2
  Fat16 As Boolean
  Size As Currency         'by the boot sector; the file may be shorter or longer
  Sectors As Currency
  Media As Long
  HasBpb As Boolean        'False: a disk from before DOS 2, known by its size
  LabelRaw As String       'the root's label entry, one character per byte; "" = none
  LabelAfter As Long       'how many files and folders of the root come before it
  Table() As Long          '0 To ClusterCount + 1
End Type

Public Const FAT_ENTRY As Long = 32
Public Const FAT_LABEL_CHARS As Long = 11
Private Const MAX_FOLDER_ENTRIES As Long = 65536
Private Const MAX_META As Currency = 67108864   'more before the data than any FAT16 disk has
Private Const ATTR_HIDDEN As Long = 2
Private Const ATTR_LABEL As Long = 8
Private Const ATTR_FOLDER As Long = 16
Private Const ATTR_LONG As Long = 15

Private m_Used() As Byte         'per cluster: it belongs to a file or folder already

'--- The boot sector ---

'What the start of the image says. False when it is no FAT12 or FAT16 volume: Why is then what it is instead, or "".
Public Function FatDetect(Image As IsoImage, ByVal FileSize As Currency, v As FAT_VOLUME, Why As String) As Boolean
  Dim b() As Byte, ok As Boolean, i As Long
  Why = ""
  If FileSize < 1024 Then Exit Function
  If Not Image.ReadBytes(0, 1024, b) Then Exit Function
  v.HasBpb = True
  v.SectorBytes = U16(b, 11)
  v.ClusterBytes = b(13)
  v.Reserved = U16(b, 14)
  v.FatCount = b(16)
  v.RootEntries = U16(b, 17)
  v.Sectors = U16(b, 19)
  If v.Sectors = 0 Then v.Sectors = U32(b, 32)
  v.Media = b(21)
  v.FatBytes = U16(b, 22)
  ok = (v.SectorBytes >= 128) And (v.SectorBytes <= 4096) And IsPower(v.SectorBytes) And IsPower(v.ClusterBytes)
  ok = (ok And (v.Reserved > 0) And (v.FatCount >= 1) And (v.FatCount <= 4) And (v.Sectors > 0) And ((v.Media = 240) Or (v.Media >= 248)))
  If ok And (v.FatBytes = 0) And (v.RootEntries = 0) Then
    Why = "This disk image has a FAT32 file system. ISOEditor opens those with FAT12 or FAT16, as floppy disks have."
    Exit Function
  End If
  If (Not ok) Or (v.FatBytes = 0) Or (v.RootEntries = 0) Then
    If Not OldDisk(b, FileSize, v) Then
      If (b(510) = &H55) And (b(511) = &HAA) Then
        For i = 446 To 494 Step 16
          If ((b(i) And 127) = 0) And (b(i + 4) <> 0) And (U32(b, (i + 12)) > 0) Then Why = "This is the image of a disk with partitions. ISOEditor opens images of floppy disks, which have none."
        Next i
      End If
      Exit Function
    End If
  End If
  v.ClusterBytes = (v.ClusterBytes * v.SectorBytes)
  v.FatBytes = (v.FatBytes * v.SectorBytes)
  v.Size = (v.Sectors * v.SectorBytes)
  Why = "The boot sector of this floppy image is damaged."
  If ((CCur(v.Reserved) * v.SectorBytes) + (CCur(v.FatCount) * v.FatBytes) + (v.RootEntries * 32@)) > MAX_META Then Exit Function
  v.RootPos = ((v.Reserved * v.SectorBytes) + (v.FatCount * v.FatBytes))
  v.DataPos = (v.RootPos + (-Int(-((v.RootEntries * FAT_ENTRY) / v.SectorBytes)) * v.SectorBytes))
  If (v.Size < (CCur(v.DataPos) + v.ClusterBytes)) Or (FileSize < v.DataPos) Then Exit Function
  If Int((v.Size - v.DataPos) / v.ClusterBytes) > 65524 Then Exit Function
  v.ClusterCount = CLng(Int((v.Size - v.DataPos) / v.ClusterBytes))
  v.Fat16 = (v.ClusterCount >= 4085)
  'The table must have room for all of them.
  If ((v.ClusterCount + 2) * IIf(v.Fat16, 2, 1.5)) > v.FatBytes Then Exit Function
  Why = ""
  FatDetect = True
End Function

Private Function IsPower(ByVal n As Long) As Boolean
  If n > 0 Then IsPower = ((n And (n - 1)) = 0)
End Function

'Disks of DOS 1 have no numbers in the boot sector: the size of the disk and the first byte of the table tell them.
Private Function OldDisk(b() As Byte, ByVal FileSize As Currency, v As FAT_VOLUME) As Boolean
  If (b(513) <> 255) Or (b(514) <> 255) Then Exit Function
  Select Case FileSize
    Case 163840
      OldDisk = (b(512) = &HFE)
    Case 184320
      OldDisk = (b(512) = &HFC)
    Case 327680
      OldDisk = (b(512) = &HFF)
    Case 368640
      OldDisk = (b(512) = &HFD)
  End Select
  If Not OldDisk Then Exit Function
  v.HasBpb = False
  v.Media = b(512)
  v.SectorBytes = 512
  v.Sectors = (FileSize / 512)
  v.Reserved = 1
  v.FatCount = 2
  v.ClusterBytes = IIf(FileSize > 200000, 2, 1)
  v.RootEntries = IIf(FileSize > 200000, 112, 64)
  v.FatBytes = IIf((FileSize = 184320) Or (FileSize = 368640), 2, 1)
End Function

Public Function FatGet(b() As Byte, ByVal Start As Long, ByVal Fat16 As Boolean, ByVal Cluster As Long) As Long
  If Fat16 Then
    FatGet = U16(b, (Start + (Cluster * 2)))
  ElseIf (Cluster And 1) = 0 Then
    FatGet = (U16(b, (Start + ((Cluster * 3) \ 2))) And &HFFF)
  Else
    FatGet = (U16(b, (Start + ((Cluster * 3) \ 2))) \ 16)
  End If
End Function

'Where a cluster starts in the image.
Public Function FatClusterPos(v As FAT_VOLUME, ByVal Cluster As Long) As Currency
  FatClusterPos = (v.DataPos + ((Cluster - 2) * CCur(v.ClusterBytes)))
End Function

Public Function FatIsCluster(v As FAT_VOLUME, ByVal Cluster As Long) As Boolean
  FatIsCluster = (Cluster >= 2) And (Cluster <= (v.ClusterCount + 1))
End Function

'--- The files ---

'Fills the tree. "" or why nothing can be shown.
Public Function ReadFat(Image As IsoImage, v As FAT_VOLUME) As String
  Dim b() As Byte, b2() As Byte, i As Long, k As Long, start As Long, root As ISO_NODE, n As Long, same As Boolean
  start = (v.Reserved * v.SectorBytes)
  If Not Image.ReadBytes(start, v.FatBytes, b) Then
    ReadFat = "The table of the files cannot be read."
    Exit Function
  End If
  ReDim v.Table(0 To (v.ClusterCount + 1))
  For i = 0 To (v.ClusterCount + 1)
    v.Table(i) = FatGet(b, 0, v.Fat16, i)
  Next i
  same = True
  For k = 2 To v.FatCount
    If Image.ReadBytes((start + ((k - 1) * CCur(v.FatBytes))), v.FatBytes, b2) Then
      For i = 2 To (v.ClusterCount + 1)
        If FatGet(b2, 0, v.Fat16, i) <> v.Table(i) Then
          same = False
          Exit For
        End If
      Next i
    End If
  Next k
  If Not same Then Image.AddWarning "The copies of the file table (FAT) are not the same. The first one is used."
  ReDim m_Used(0 To (v.ClusterCount + 1))
  root.Parent = -1
  root.Kind = nkFolder
  Call Image.AddNode(root)
  Image.AddExtent v.RootPos, (v.RootEntries * CCur(FAT_ENTRY))
  'What is in the folders; those found on the way are at the end of the list, and get their turn.
  i = 0
  Do While i < Image.NodeCount
    If Image.NodeKind(i) = nkFolder Then
      n = FolderBytes(Image, i)
      If n > 0 Then
        ReDim b(0 To (n - 1))
        If Not Image.ReadData(i, 0, n, b) Then
          Image.AddWarning (Image.NodePath(i) & ": a part of the folder cannot be read")
          ReadWhatIsThere Image, i, n, b
        End If
        ReadFolder Image, v, i, b, (n \ FAT_ENTRY)
      End If
    End If
    i = (i + 1)
  Loop
  Erase m_Used
End Function

'A folder in an image that is cut off: the bytes that are missing are zeros, as they will be when it is saved.
Private Sub ReadWhatIsThere(Image As IsoImage, ByVal Node As Long, ByVal Count As Long, b() As Byte)
  Dim i As Long, k As Long, one() As Byte
  ReDim b(0 To (Count - 1))
  ReDim one(0 To (FAT_ENTRY - 1))
  For i = 0 To (Count - FAT_ENTRY) Step FAT_ENTRY
    If Image.ReadData(Node, i, FAT_ENTRY, one) Then
      For k = 0 To (FAT_ENTRY - 1)
        b(i + k) = one(k)
      Next k
    Else
      For k = 0 To (FAT_ENTRY - 1)
        If Image.ReadData(Node, (i + k), 1, one) Then b(i + k) = one(0)
      Next k
    End If
  Next i
End Sub

'The bytes of a folder's own records.
Private Function FolderBytes(Image As IsoImage, ByVal Node As Long) As Long
  Dim n As ISO_NODE, e As ISO_EXTENT, i As Long, total As Currency
  Image.GetNode Node, n
  For i = n.FirstExtent To ((n.FirstExtent + n.ExtentCount) - 1)
    Image.GetExtent i, e
    total = (total + e.Length)
  Next i
  If total > (CCur(MAX_FOLDER_ENTRIES) * FAT_ENTRY) Then total = (CCur(MAX_FOLDER_ENTRIES) * FAT_ENTRY)
  FolderBytes = CLng(total)
End Function

Private Sub ReadFolder(Image As IsoImage, v As FAT_VOLUME, ByVal Folder As Long, b() As Byte, ByVal Count As Long)
  Dim i As Long, p As Long, a As Long, longAt As Long, nd As ISO_NODE, blank As ISO_NODE, s As String, first As Long, added As Long
  longAt = -1
  For i = 0 To (Count - 1)
    p = (i * FAT_ENTRY)
    a = b(p + 11)
    If b(p) = 0 Then Exit For
    If b(p) = &HE5 Then
      longAt = -1
    ElseIf (a And 63) = ATTR_LONG Then
      If (b(p) And 64) <> 0 Then longAt = p
    ElseIf (a And ATTR_LABEL) <> 0 Then
      longAt = -1
      If (Folder = 0) And (Len(v.LabelRaw) = 0) Then
        v.LabelRaw = ByteText(b, p, FAT_ENTRY)
        v.LabelAfter = added
      End If
    ElseIf (b(p) = 46) And (Folder > 0) And (i < 2) Then
      'The folder itself, and the one it is in.
      longAt = -1
    Else
      nd = blank
      nd.Parent = Folder
      s = LongName(b, longAt, p)
      If Len(s) = 0 Then longAt = p
      If Len(s) = 0 Then s = ShortName(b, p)
      nd.Name = IIf(Len(s) > 0, s, "_")
      nd.Extra = ByteText(b, longAt, ((p + FAT_ENTRY) - longAt))
      longAt = -1
      nd.Hidden = ((a And ATTR_HIDDEN) <> 0)
      nd.HasDate = FatToUtc(U16(b, (p + 24)), U16(b, (p + 22)), nd.Modified)
      If (a And ATTR_FOLDER) <> 0 Then nd.Kind = nkFolder Else nd.Size = U32(b, (p + 28))
      first = U16(b, (p + 26))
      Call Image.AddNode(nd)
      added = (added + 1)
      AddChain Image, v, first, nd.Size, (nd.Kind = nkFolder)
    End If
  Next i
End Sub

'The clusters of the node added last, in pieces that lie together.
Private Sub AddChain(Image As IsoImage, v As FAT_VOLUME, ByVal Cluster As Long, ByVal Size As Currency, ByVal IsFolder As Boolean)
  Dim start As Long, n As Long, left As Currency, why As String
  If (Not IsFolder) And (Size = 0) Then Exit Sub
  If IsFolder Then left = (CCur(MAX_FOLDER_ENTRIES) * FAT_ENTRY) Else left = Size
  Do While left > 0
    If Not FatIsCluster(v, Cluster) Then
      If Not (IsFolder And (n > 0) And (Cluster >= IIf(v.Fat16, &HFFF8&, &HFF8&))) Then why = "some of its data is missing"
      Exit Do
    End If
    If m_Used(Cluster) <> 0 Then
      why = "it shares its place with another file or folder"
      Exit Do
    End If
    m_Used(Cluster) = 1
    If n = 0 Then start = Cluster
    n = (n + 1)
    left = (left - v.ClusterBytes)
    Cluster = v.Table(Cluster)
    If (Cluster <> (start + n)) And (left > 0) And FatIsCluster(v, Cluster) Then
      Image.AddExtent FatClusterPos(v, start), (CCur(n) * v.ClusterBytes)
      n = 0
    End If
  Loop
  If n > 0 Then
    'The last piece ends where the file does.
    If IsFolder Or (left > 0) Then left = 0
    Image.AddExtent FatClusterPos(v, start), ((CCur(n) * v.ClusterBytes) + left)
  End If
  If Len(why) > 0 Then
    Image.SetIncomplete why
  ElseIf n > 0 Then
    If v.Table((start + n) - 1) = 0 Then Image.AddWarning (Image.NodePath(Image.NodeCount - 1) & ": the disk says that the end of its data is free")
  End If
End Sub

'The long name in the entries from First up to the short one at Last; "" when they are not whole or belong to another.
Private Function LongName(b() As Byte, ByVal First As Long, ByVal Last As Long) As String
  Dim n As Long, i As Long, p As Long, sum As Long, s As String, k As Long, c As Long
  If First < 0 Then Exit Function
  n = ((Last - First) \ FAT_ENTRY)
  If (n < 1) Or (n > 20) Then Exit Function
  sum = FatNameSum(b, Last)
  For i = n To 1 Step -1
    p = (First + ((n - i) * FAT_ENTRY))
    If b(p) <> (i Or IIf(i = n, 64, 0)) Then Exit Function
    If (b(p + 11) <> ATTR_LONG) Or (b(p + 13) <> sum) Then Exit Function
  Next i
  For i = 1 To n
    p = (First + ((n - i) * FAT_ENTRY))
    For k = 0 To 12
      c = U16(b, (p + LongCharAt(k)))
      If c = 0 Then Exit For
      If c > 32767 Then c = (c - 65536)
      s = (s & ChrW$(c))
    Next k
  Next i
  If Len(s) <= 255 Then LongName = s
End Function

'Where the k-th letter of a long name's entry is.
Public Function LongCharAt(ByVal k As Long) As Long
  Select Case k
    Case Is < 5
      LongCharAt = (1 + (k * 2))
    Case Is < 11
      LongCharAt = (14 + ((k - 5) * 2))
    Case Else
      LongCharAt = (28 + ((k - 11) * 2))
  End Select
End Function

'The checksum of a short name, by which a long one knows it.
Public Function FatNameSum(b() As Byte, ByVal At As Long) As Long
  Dim i As Long, sum As Long
  For i = 0 To 10
    sum = ((((sum And 1) * 128) + (sum \ 2) + b(At + i)) And 255)
  Next i
  FatNameSum = sum
End Function

'"README.TXT". Windows notes in one byte that a name is meant in small letters.
Public Function ShortName(b() As Byte, ByVal At As Long) As String
  Dim stem As String, ext As String
  stem = ByteText(b, At, 8)
  If b(At) = 5 Then Mid$(stem, 1, 1) = ChrW$(&HE5)
  stem = RTrim$(OemText(stem))
  ext = RTrim$(OemText(ByteText(b, (At + 8), 3)))
  If (b(At + 12) And 8) <> 0 Then stem = LCase$(stem)
  If (b(At + 12) And 16) <> 0 Then ext = LCase$(ext)
  If Len(ext) > 0 Then ShortName = (stem & "." & ext) Else ShortName = stem
End Function

'--- A new one ---

'An empty floppy disk of Kib KiB (360, 720, 1200, 1440 or 2880), as FORMAT makes it. b gets what comes before the data.
Public Sub FatBlank(ByVal Kib As Long, v As FAT_VOLUME, b() As Byte)
  Dim per As Long, fat As Long, tracks As Long, i As Long
  per = 2
  tracks = 80
  v.Media = &HF9
  Select Case Kib
    Case 360
      v.RootEntries = 112
      fat = 2
      tracks = 40
      v.Media = &HFD
    Case 720
      v.RootEntries = 112
      fat = 3
    Case 1200
      v.RootEntries = 224
      fat = 7
      per = 1
    Case 2880
      v.RootEntries = 240
      fat = 9
      v.Media = &HF0
    Case Else
      Kib = 1440
      v.RootEntries = 224
      fat = 9
      per = 1
      v.Media = &HF0
  End Select
  v.HasBpb = True
  v.SectorBytes = 512
  v.ClusterBytes = (per * 512)
  v.Reserved = 1
  v.FatCount = 2
  v.FatBytes = (fat * 512)
  v.Sectors = (Kib * 2)
  v.Size = (v.Sectors * 512)
  v.RootPos = (512 + (2 * v.FatBytes))
  v.DataPos = (v.RootPos + (v.RootEntries * FAT_ENTRY))
  v.ClusterCount = CLng(Int((v.Size - v.DataPos) / v.ClusterBytes))
  ReDim v.Table(0 To (v.ClusterCount + 1))
  v.Table(0) = (&HF00 Or v.Media)
  v.Table(1) = &HFFF
  ReDim b(0 To (v.DataPos - 1))
  b(0) = &HEB
  b(1) = &H3C
  b(2) = &H90
  PutBytes b, 3, "MSDOS5.0"
  PutU16 b, 11, 512
  b(13) = per
  PutU16 b, 14, 1
  b(16) = 2
  PutU16 b, 17, v.RootEntries
  PutU16 b, 19, CLng(v.Sectors)
  b(21) = v.Media
  PutU16 b, 22, fat
  PutU16 b, 24, CLng(v.Sectors / (tracks * 2))
  PutU16 b, 26, 2
  b(38) = &H29
  PutU32 b, 39, FatSerial()
  PutBytes b, 43, "NO NAME    "
  PutBytes b, 54, "FAT12   "
  'A PC that starts it shows the text, waits for a key and tries again.
  '  xor ax,ax / mov ds,ax / cld / mov si,7C5Ch / next: lodsb / or al,al / jz done / mov ah,0Eh / mov bx,7 / int 10h /
  '  jmp next / done: xor ax,ax / int 16h / int 19h / jmp $
  PutHex b, 62, "31C08ED8FCBE5C7CAC08C07409B40EBB0700CD10EBF231C0CD16CD19EBFE"
  PutBytes b, 92, (vbCrLf & "This is not a bootable disk. Insert another one and press a key." & vbCrLf & vbNullChar)
  b(510) = &H55
  b(511) = &HAA
  For i = 0 To 1
    b(512 + (i * v.FatBytes)) = v.Media
    b(513 + (i * v.FatBytes)) = 255
    b(514 + (i * v.FatBytes)) = 255
  Next i
End Sub

Private Sub PutHex(b() As Byte, ByVal At As Long, ByVal Text As String)
  Dim i As Long
  For i = 0 To ((Len(Text) \ 2) - 1)
    b(At + i) = CByte("&H" & Mid$(Text, ((i * 2) + 1), 2))
  Next i
End Sub
