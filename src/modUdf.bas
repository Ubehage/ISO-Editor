Attribute VB_Name = "modUdf"
Option Explicit

'Reads UDF (ECMA-167; UDF 1.02 to 2.60 as images hold it) into an image's tree (WORKPLAN T1.1).
'Partitions: plain ones and the metadata partition of UDF 2.50 on. The virtual and sparable partitions of
'packet-written discs are refused: reading them as plain ones could give wrong data.

Private Const MAX_FOLDER_BYTES As Long = 67108864
Private Const MAX_PARTS As Long = 16

Private Const TAG_VOLUME As Long = 1
Private Const TAG_IMPLEMENTATION As Long = 4
Private Const TAG_ANCHOR As Long = 2
Private Const TAG_POINTER As Long = 3
Private Const TAG_PARTITION As Long = 5
Private Const TAG_LOGICAL As Long = 6
Private Const TAG_END As Long = 8
Private Const TAG_FILESET As Long = 256
Private Const TAG_NAME As Long = 257
Private Const TAG_MORE As Long = 258
Private Const TAG_FILE As Long = 261
Private Const TAG_EXTFILE As Long = 266

'A file entry: what the tree needs of it. Its data is in m_Ext.
Private Type UDF_ENTRY
  FileType As Long
  Size As Currency
  HasDate As Boolean
  Modified As Date
  Mode As Long
  Uid As Currency
  Gid As Currency
  Complete As Boolean      'the extents hold all of Size
  Entry As Currency        'byte position
End Type

'The partition maps of a volume: what a block number in its descriptors means.
Public Type UDF_MAPS
  Count As Long
  Start(0 To 15) As Currency     'first sector
  Meta(0 To 15) As Boolean       'through the metadata file
  MetaExtents() As ISO_EXTENT    'the metadata file's data
  MetaCount As Long
  MetaMap As Long                'the map MetaExtents belongs to, -1 = none
End Type

Private m_Img As IsoImage
Private m_Block As Long
Private m_PartNumber(0 To MAX_PARTS - 1) As Long       'the partition descriptors
Private m_PartStart(0 To MAX_PARTS - 1) As Currency
Private m_PartSeq(0 To MAX_PARTS - 1) As Currency
Private m_PartCount As Long
Private m_Maps As UDF_MAPS
Private m_Ext() As ISO_EXTENT                          'the data of the entry read last
Private m_ExtCount As Long
Private m_Crc(0 To 255) As Long
Private m_CrcReady As Boolean

'Reads the whole tree. Returns "" or what is wrong.
Public Function ReadUdf(Img As IsoImage) As String
  Set m_Img = Img
  ReadUdf = ReadAll()
  If Len(ReadUdf) = 0 Then Img.SetUdfMaps m_Maps
  Set m_Img = Nothing
End Function

Private Function ReadAll() As String
  Dim b() As Byte, d() As Byte, have As Boolean, i As Long, at As Currency, e As UDF_ENTRY, nd As ISO_NODE
  Dim p As Long, n As Long, k As Long, id As String, num As Long, seen As Collection, s As String
  m_PartCount = 0
  m_Maps.Count = 0
  m_Maps.MetaCount = 0
  m_Maps.MetaMap = -1
  'The anchor: sector 256, or 256 from the end, or the last one.
  For i = 0 To 3
    Select Case i
      Case 0
        at = 256
      Case 1
        at = (SectorCount() - 257)
      Case 2
        at = (SectorCount() - 1)
      Case 3
        at = 512
    End Select
    If at >= 0 Then
      If ReadTag((at * ISO_SECTOR), ISO_SECTOR, b, TAG_ANCHOR) Then
        have = ReadSequence(U32(b, 20), U32(b, 16), d)
        If Not have Then have = ReadSequence(U32(b, 28), U32(b, 24), d)
        If have Then Exit For
      End If
    End If
  Next i
  If Not have Then
    ReadAll = "the volume descriptors are missing or damaged."
    Exit Function
  End If
  If U32(d, 212) <> ISO_SECTOR Then
    ReadAll = ("the block size is " & CStr(U32(d, 212)) & " bytes.")
    Exit Function
  End If
  m_Block = ISO_SECTOR
  m_Img.SetUdfInfo U16(d, 240), DString(d, 84, 128)
  'The partition maps.
  p = 440
  n = CLng(U32(d, 268))
  If n > MAX_PARTS Then n = MAX_PARTS
  For i = 0 To (n - 1)
    If (p + 6) > ISO_SECTOR Then Exit For
    If (d(p + 1) < 6) Or ((p + d(p + 1)) > ISO_SECTOR) Then Exit For
    If d(p) = 1 Then
      num = U16(d, (p + 4))
    ElseIf (d(p) = 2) And (d(p + 1) = 64) Then
      num = U16(d, (p + 38))
      id = TrimField(ByteText(d, (p + 5), 23))
      If id <> "*UDF Metadata Partition" Then
        ReadAll = ("it uses a partition type ISOEditor cannot read (" & id & ").")
        Exit Function
      End If
      m_Maps.Meta(i) = True
    Else
      ReadAll = "it uses a partition type ISOEditor cannot read."
      Exit Function
    End If
    If d(p) = 1 Then m_Maps.Meta(i) = False
    m_Maps.Start(i) = -1
    For k = 0 To (m_PartCount - 1)
      If m_PartNumber(k) = num Then m_Maps.Start(i) = m_PartStart(k)
    Next k
    If m_Maps.Start(i) < 0 Then
      ReadAll = ("partition " & CStr(num) & " is missing.")
      Exit Function
    End If
    m_Maps.Count = (i + 1)
    If m_Maps.Meta(i) Then
      If Not ReadMetadata(i, U32(d, (p + 40)), U32(d, (p + 44))) Then
        ReadAll = "the metadata file is damaged."
        Exit Function
      End If
    End If
    p = (p + d(p + 1))
  Next i
  If m_Maps.Count = 0 Then
    ReadAll = "it has no partition."
    Exit Function
  End If
  'The file set and the root folder.
  at = BlockPos(U16(d, 256), U32(d, 252))
  If at >= 0 Then have = ReadTag(at, ISO_SECTOR, b, TAG_FILESET) Else have = False
  If Not have Then
    ReadAll = "the file set descriptor is missing or damaged."
    Exit Function
  End If
  m_Img.SetUdfRaw urFileSet, b
  m_Img.SetUdfRaw urLogical, d
  If U32(b, 464) <> 0 Then m_Img.NoteLoss "UDF system streams"
  If Not ReadEntry(U16(b, 408), U32(b, 404), e) Then
    ReadAll = "the root folder is missing or damaged."
    Exit Function
  End If
  If e.FileType <> 4 Then
    ReadAll = "the root folder is damaged."
    Exit Function
  End If
  Set seen = New Collection
  Call FirstVisit(seen, BlockPos(U16(b, 408), U32(b, 404)))
  nd.Parent = -1
  nd.Kind = nkFolder
  nd.HasDate = e.HasDate
  nd.Modified = e.Modified
  nd.HasMode = True
  nd.Mode = e.Mode
  nd.Uid = e.Uid
  nd.Gid = e.Gid
  nd.Entry = e.Entry
  Call m_Img.AddNode(nd)
  AddData e
  'Folders are read in the order they were found: the new ones are added at the end.
  i = 0
  Do While i < m_Img.NodeCount
    m_Img.GetNode i, nd
    If (nd.Kind = nkFolder) And (Not nd.Incomplete) Then ReadFolder i, seen
    i = (i + 1)
  Loop
End Function

Private Function SectorCount() As Currency
  SectorCount = Int(m_Img.Size / ISO_SECTOR)
End Function

Private Function FirstVisit(seen As Collection, ByVal Position As Currency) As Boolean
  On Error Resume Next
  seen.Add True, ("p" & CStr(Position))
  FirstVisit = (Err.Number = 0)
  On Error GoTo 0
End Function

'Reads the volume descriptor sequence: the partitions, and the logical volume descriptor into d. Of several
'versions of one descriptor the one with the highest sequence number holds.
Private Function ReadSequence(ByVal Sector As Currency, ByVal Length As Currency, d() As Byte) As Boolean
  Dim b() As Byte, i As Long, n As Long, k As Long, best As Currency, seq As Currency, hops As Long
  best = -1
  m_PartCount = 0
  n = SectorsIn(Length)
  Do While i < n
    If Not m_Img.ReadBytes(((Sector + i) * ISO_SECTOR), ISO_SECTOR, b) Then Exit Do
    i = (i + 1)
    If TagOk(b, 0, ISO_SECTOR) Then
      seq = U32(b, 16)
      Select Case U16(b, 0)
        Case TAG_VOLUME
          m_Img.SetUdfRaw urVolume, b
        Case TAG_IMPLEMENTATION
          m_Img.SetUdfRaw urImplementation, b
        Case TAG_POINTER
          hops = (hops + 1)
          If hops > 100 Then Exit Do
          Sector = U32(b, 24)
          n = SectorsIn(U32(b, 20))
          i = 0
        Case TAG_PARTITION
          For k = 0 To (m_PartCount - 1)
            If m_PartNumber(k) = U16(b, 22) Then Exit For
          Next k
          If k < MAX_PARTS Then
            If k = m_PartCount Then
              m_PartCount = (k + 1)
              m_PartSeq(k) = -1
            End If
            If seq > m_PartSeq(k) Then
              m_PartNumber(k) = U16(b, 22)
              m_PartStart(k) = U32(b, 188)
              m_PartSeq(k) = seq
            End If
          End If
        Case TAG_LOGICAL
          If seq > best Then
            best = seq
            d = b
          End If
        Case TAG_END
          Exit Do
      End Select
    End If
  Loop
  ReadSequence = ((best >= 0) And (m_PartCount > 0))
End Function

Private Function SectorsIn(ByVal Length As Currency) As Long
  If Length > (1024@ * ISO_SECTOR) Then Length = (1024@ * ISO_SECTOR)
  SectorsIn = CLng(Int(Length / ISO_SECTOR))
End Function

'The metadata file of a map (or its mirror): what the map's blocks are in the image.
Private Function ReadMetadata(ByVal Map As Long, ByVal Block As Currency, ByVal Mirror As Currency) As Boolean
  Dim e As UDF_ENTRY, i As Long, ok As Boolean
  m_Maps.Meta(Map) = False    'the file itself lies in the plain partition
  ok = ReadEntry(Map, Block, e)
  If ok Then ok = e.Complete
  If Not ok Then
    ok = ReadEntry(Map, Mirror, e)
    If ok Then ok = e.Complete
  End If
  m_Maps.Meta(Map) = True
  If (Not ok) Or (m_ExtCount = 0) Then Exit Function
  ReDim m_Maps.MetaExtents(0 To (m_ExtCount - 1))
  For i = 0 To (m_ExtCount - 1)
    m_Maps.MetaExtents(i) = m_Ext(i)
  Next i
  m_Maps.MetaCount = m_ExtCount
  m_Maps.MetaMap = Map
  ReadMetadata = True
End Function

'The byte position of a block of a partition map, -1 when it has none.
Private Function BlockPos(ByVal Map As Long, ByVal Block As Currency) As Currency
  Dim room As Currency
  BlockPos = MapBlock(m_Maps, Map, Block, room)
End Function

'As BlockPos; Room is how many bytes lie together from there.
Public Function MapBlock(Maps As UDF_MAPS, ByVal Map As Long, ByVal Block As Currency, Room As Currency) As Currency
  Dim i As Long, offset As Currency
  MapBlock = -1
  If (Map < 0) Or (Map >= Maps.Count) Then Exit Function
  If Not Maps.Meta(Map) Then
    MapBlock = ((Maps.Start(Map) + Block) * ISO_SECTOR)
    Room = 1E+14
    Exit Function
  End If
  If Map <> Maps.MetaMap Then Exit Function
  offset = (Block * ISO_SECTOR)
  For i = 0 To (Maps.MetaCount - 1)
    If offset < Maps.MetaExtents(i).Length Then
      If Maps.MetaExtents(i).Pos >= 0 Then
        MapBlock = (Maps.MetaExtents(i).Pos + offset)
        Room = (Maps.MetaExtents(i).Length - offset)
      End If
      Exit Function
    End If
    offset = (offset - Maps.MetaExtents(i).Length)
  Next i
End Function

'--- Descriptor tags ---

'Reads Count bytes and checks that they start with a good tag of this kind.
Private Function ReadTag(ByVal Position As Currency, ByVal Count As Long, b() As Byte, ByVal Id As Long) As Boolean
  If Not m_Img.ReadBytes(Position, Count, b) Then Exit Function
  If U16(b, 0) <> Id Then Exit Function
  ReadTag = TagOk(b, 0, Count)
End Function

'A tag's own checksum, and the CRC of the bytes it covers. Finish: where the bytes at hand end.
Public Function TagOk(b() As Byte, ByVal p As Long, ByVal Finish As Long) As Boolean
  Dim i As Long, s As Long, n As Long
  If (p + 16) > Finish Then Exit Function
  For i = 0 To 15
    If i <> 4 Then s = (s + b(p + i))
  Next i
  If (s And 255) <> b(p + 4) Then Exit Function
  If U16(b, p) = 0 Then Exit Function
  n = U16(b, (p + 10))
  If n = 0 Then
    TagOk = True
  ElseIf (p + 16 + n) <= Finish Then
    TagOk = (Crc16(b, (p + 16), n) = U16(b, (p + 8)))
  End If
End Function

'CRC-16 with the polynomial 1021, from 0 (ECMA-167 7.2.6).
Public Function Crc16(b() As Byte, ByVal p As Long, ByVal n As Long) As Long
  Dim i As Long, k As Long, c As Long
  If Not m_CrcReady Then
    For i = 0 To 255
      c = (i * 256&)
      For k = 1 To 8
        If (c And &H8000&) <> 0 Then c = (((c * 2) And &HFFFF&) Xor &H1021&) Else c = ((c * 2) And &HFFFF&)
      Next k
      m_Crc(i) = c
    Next i
    m_CrcReady = True
  End If
  c = 0
  For i = p To ((p + n) - 1)
    c = (((c And &HFF&) * 256&) Xor m_Crc((c \ 256&) Xor b(i)))
  Next i
  Crc16 = c
End Function

'--- File entries ---

'Reads the file entry at a block: its numbers into e, where its data lies into m_Ext.
Private Function ReadEntry(ByVal Map As Long, ByVal Block As Currency, e As UDF_ENTRY) As Boolean
  Dim b() As Byte, at As Currency, id As Long, eaLen As Currency, adLen As Currency, p As Long, blank As UDF_ENTRY, kind As Long
  Dim total As Currency, i As Long, over As Currency
  e = blank
  m_ExtCount = 0
  at = BlockPos(Map, Block)
  If at < 0 Then Exit Function
  If Not m_Img.ReadBytes(at, m_Block, b) Then Exit Function
  id = U16(b, 0)
  If (id <> TAG_FILE) And (id <> TAG_EXTFILE) Then Exit Function
  If Not TagOk(b, 0, m_Block) Then Exit Function
  e.Entry = at
  e.FileType = b(27)
  e.Uid = U32(b, 36)
  e.Gid = U32(b, 40)
  e.Mode = UnixMode(L32(b, 44), U16(b, 34))
  e.Size = U64(b, 56)
  If e.Size < 0 Then Exit Function
  If id = TAG_FILE Then
    e.HasDate = StampDate(b, 84, e.Modified)
    eaLen = U32(b, 168)
    adLen = U32(b, 172)
    p = 176
  Else
    e.HasDate = StampDate(b, 92, e.Modified)
    If U32(b, 152) <> 0 Then m_Img.NoteLoss "named streams (UDF)"
    eaLen = U32(b, 208)
    adLen = U32(b, 212)
    p = 216
  End If
  If (p + eaLen + adLen) > m_Block Then Exit Function
  p = (p + CLng(eaLen))
  kind = (U16(b, 34) And 7)
  Select Case kind
    Case 3
      'The data lies in the entry itself.
      If e.Size <= adLen Then
        AddExt (at + p), e.Size
        e.Complete = True
      End If
      ReadEntry = True
      Exit Function
    Case 0, 1
      If Not ReadAllocation(b, p, CLng(adLen), kind, Map) Then
        ReadEntry = True
        Exit Function
      End If
    Case Else
      ReadEntry = True
      Exit Function
  End Select
  'The last extent may go on past the file's end.
  For i = 0 To (m_ExtCount - 1)
    total = (total + m_Ext(i).Length)
    If total >= e.Size Then
      over = (total - e.Size)
      m_Ext(i).Length = (m_Ext(i).Length - over)
      m_ExtCount = (i + 1)
      If m_Ext(i).Length = 0 Then m_ExtCount = i
      Exit For
    End If
  Next i
  e.Complete = (total >= e.Size)
  ReadEntry = True
End Function

'The allocation descriptors (Kind 0: short, 1: long), and the blocks they go on in. False when damaged.
Private Function ReadAllocation(b() As Byte, ByVal p As Long, ByVal n As Long, ByVal Kind As Long, ByVal Map As Long) As Boolean
  Dim raw As Currency, t As Long, length As Currency, block As Currency, m As Long, c() As Byte, finish As Long, size As Long, hops As Long
  Dim at As Currency, room As Currency, part As Currency, moreAt As Currency
  If Kind = 0 Then size = 8 Else size = 16
  c = b
  finish = (p + n)
  Do
    moreAt = -1
    Do While (p + size) <= finish
      raw = U32(c, p)
      t = CLng(Int(raw / 1073741824@))
      length = (raw - (t * 1073741824@))
      If length = 0 Then
        ReadAllocation = True
        Exit Function
      End If
      block = U32(c, (p + 4))
      If Kind = 0 Then m = Map Else m = U16(c, (p + 8))
      p = (p + size)
      If t = 3 Then
        moreAt = BlockPos(m, block)
        If moreAt < 0 Then Exit Function
        Map = m
        Exit Do
      ElseIf t <> 0 Then
        AddExt -1, length      'no data recorded: it reads as zeros
      Else
        Do While length > 0
          at = MapBlock(m_Maps, m, block, room)
          If at < 0 Then Exit Function
          If room < length Then part = room Else part = length
          AddExt at, part
          length = (length - part)
          block = (block + Int(part / m_Block))
        Loop
      End If
    Loop
    If moreAt < 0 Then Exit Do
    hops = (hops + 1)
    If hops > 100000 Then Exit Function
    If Not ReadTag(moreAt, m_Block, c, TAG_MORE) Then Exit Function
    If U32(c, 20) > (m_Block - 24) Then Exit Function
    p = 24
    finish = (24 + CLng(U32(c, 20)))
  Loop
  ReadAllocation = True
End Function

Private Sub AddExt(ByVal Position As Currency, ByVal Length As Currency)
  If Length <= 0 Then Exit Sub
  If m_ExtCount = 0 Then
    ReDim m_Ext(0 To 15)
  Else
    'Pieces that lie together are one.
    With m_Ext(m_ExtCount - 1)
      If (Position >= 0) And (.Pos >= 0) And ((.Pos + .Length) = Position) Then
        .Length = (.Length + Length)
        Exit Sub
      End If
    End With
    If m_ExtCount > UBound(m_Ext) Then ReDim Preserve m_Ext(0 To ((m_ExtCount * 2) - 1))
  End If
  m_Ext(m_ExtCount).Pos = Position
  m_Ext(m_ExtCount).Length = Length
  m_ExtCount = (m_ExtCount + 1)
End Sub

'Gives the node added last the data of the entry read last.
Private Sub AddData(e As UDF_ENTRY)
  Dim i As Long
  For i = 0 To (m_ExtCount - 1)
    m_Img.AddExtent m_Ext(i).Pos, m_Ext(i).Length
  Next i
  If Not e.Complete Then m_Img.SetIncomplete "its data could not be located"
End Sub

'UDF permissions (5 bits for other, group and owner: execute, write, read, ...) and flags as a Unix mode.
Private Function UnixMode(ByVal Permissions As Long, ByVal Flags As Long) As Long
  Dim i As Long, v As Long, r As Long, m As Long
  m = 1
  For i = 0 To 2
    v = ((Permissions \ CLng(32 ^ i)) And 7)
    r = 0
    If (v And 1) <> 0 Then r = 1
    If (v And 2) <> 0 Then r = (r Or 2)
    If (v And 4) <> 0 Then r = (r Or 4)
    UnixMode = (UnixMode Or (r * m))
    m = (m * 8)
  Next i
  If (Flags And 64) <> 0 Then UnixMode = (UnixMode Or &H800&)
  If (Flags And 128) <> 0 Then UnixMode = (UnixMode Or &H400&)
  If (Flags And 256) <> 0 Then UnixMode = (UnixMode Or &H200&)
End Function

Private Function StampDate(b() As Byte, ByVal p As Long, Result As Date) As Boolean
  Dim z As Long
  z = (U16(b, p) And &HFFF&)
  If z > 2047 Then z = (z - 4096)
  If z = -2047 Then z = 0     'no time zone given
  StampDate = MakeDate(U16(b, (p + 2)), b(p + 4), b(p + 5), b(p + 6), b(p + 7), b(p + 8), z, Result)
End Function

'--- Folders and names ---

Private Sub ReadFolder(ByVal Index As Long, seen As Collection)
  Dim b() As Byte, size As Currency, p As Long, n As Long, total As Long, nd As ISO_NODE, blank As ISO_NODE, e As UDF_ENTRY
  Dim map As Long, block As Currency, flags As Long, i As Long, x As ISO_EXTENT, at As Currency
  m_Img.GetNode Index, nd
  For i = nd.FirstExtent To ((nd.FirstExtent + nd.ExtentCount) - 1)
    m_Img.GetExtent i, x
    size = (size + x.Length)
  Next i
  If size = 0 Then Exit Sub
  If size > MAX_FOLDER_BYTES Then
    m_Img.AddWarning (m_Img.NodePath(Index) & ": the folder is too large to be right; it is not shown")
    Exit Sub
  End If
  n = CLng(size)
  ReDim b(0 To (n - 1))
  If Not m_Img.ReadData(Index, 0, n, b) Then
    m_Img.AddWarning (m_Img.NodePath(Index) & ": the folder could not be read")
    Exit Sub
  End If
  Do While (p + 38) <= n
    total = (38 + U16(b, (p + 36)) + b(p + 19))
    If (U16(b, p) <> TAG_NAME) Or ((p + total) > n) Then
      m_Img.AddWarning (m_Img.NodePath(Index) & ": a damaged record at byte " & CStr(p) & "; the files after it are not shown")
      Exit Do
    End If
    If Not TagOk(b, p, n) Then m_Img.AddWarning (m_Img.NodePath(Index) & ": the record at byte " & CStr(p) & " has a wrong checksum")
    flags = b(p + 18)
    If (flags And 12) = 0 Then     'neither deleted nor the parent folder
      nd = blank
      nd.Parent = Index
      nd.Name = UdfText(b, (p + 38 + U16(b, (p + 36))), b(p + 19))
      nd.Hidden = ((flags And 1) <> 0)
      block = U32(b, (p + 24))
      map = U16(b, (p + 28))
      If Not ReadEntry(map, block, e) Then
        If (flags And 2) <> 0 Then nd.Kind = nkFolder
        Call m_Img.AddNode(nd)
        m_Img.SetIncomplete "its file entry is missing or damaged"
      Else
        nd.HasDate = e.HasDate
        nd.Modified = e.Modified
        nd.Entry = e.Entry
        nd.HasMode = True
        nd.Mode = e.Mode
        nd.Uid = e.Uid
        nd.Gid = e.Gid
        Select Case e.FileType
          Case 4
            nd.Kind = nkFolder
          Case 12
            nd.Kind = nkLink
          Case 6, 7, 9, 10
            nd.Kind = nkSpecial
        End Select
        If nd.Kind <> nkFolder Then nd.Size = e.Size
        If nd.Kind = nkLink Then nd.LinkTarget = LinkText(e)
        Call m_Img.AddNode(nd)
        If nd.Kind = nkFolder Then
          at = BlockPos(map, block)
          If FirstVisit(seen, at) Then AddData e Else m_Img.SetIncomplete "it is another folder's entry; it is shown empty"
        Else
          AddData e
        End If
      End If
    End If
    p = (p + (((total + 3) \ 4) * 4))
  Loop
End Sub

'UDF text: the first byte says 8 or 16 bits per character.
Public Function UdfText(b() As Byte, ByVal p As Long, ByVal n As Long) As String
  If n < 2 Then Exit Function
  If (b(p) = 16) Or (b(p) = 255) Then UdfText = WideText(b, (p + 1), (n - 1)) Else UdfText = ByteText(b, (p + 1), (n - 1))
End Function

'A text field of fixed size: its last byte is the length used.
Public Function DString(b() As Byte, ByVal p As Long, ByVal Size As Long) As String
  Dim n As Long
  n = b((p + Size) - 1)
  If n > (Size - 1) Then n = (Size - 1)
  DString = TrimField(UdfText(b, p, n))
End Function

'The target of the symbolic link whose entry was read last.
Private Function LinkText(e As UDF_ENTRY) As String
  Dim b() As Byte, p As Long, n As Long, s As String, part As String
  If (Not e.Complete) Or (m_ExtCount <> 1) Or (e.Size < 4) Or (e.Size > 32768) Then Exit Function
  If m_Ext(0).Pos < 0 Then Exit Function
  n = CLng(e.Size)
  If Not m_Img.ReadBytes(m_Ext(0).Pos, n, b) Then Exit Function
  Do While (p + 4) <= n
    If (p + 4 + b(p + 1)) > n Then Exit Do
    part = ""
    Select Case b(p)
      Case 1, 2
        s = "/"
      Case 3
        part = ".."
      Case 4
        part = "."
      Case 5
        part = UdfText(b, (p + 4), b(p + 1))
    End Select
    If Len(part) > 0 Then
      If (Len(s) > 0) And (Right$(s, 1) <> "/") Then s = (s & "/")
      s = (s & part)
    End If
    p = (p + 4 + b(p + 1))
  Loop
  LinkText = s
End Function
