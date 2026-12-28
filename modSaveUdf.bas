Attribute VB_Name = "modSaveUdf"
Option Explicit

'Writes UDF from the plan of modSave (WORKPLAN T2.2), in the revision the image had: up to 2.01 in one plain
'partition, from 2.50 on with a metadata partition, as those revisions ask for. Descriptors and file entries are the
'old ones with the changed fields set, so dates, owners and names stay.
'  sector 32  volume descriptors      257  the partition: file set, file entries and folders
'         48  the same again                 (2.50: inside the metadata file), then everything else
'         64  integrity descriptor   last   the second anchor
'        256  anchor

Private Const VDS_SECTOR As Long = 32
Private Const VDS_COPY As Long = 48
Private Const LVID_SECTOR As Long = 64
Private Const ANCHOR_SECTOR As Long = 256
Private Const PART_SECTOR As Long = 257
Private Const META_ALIGN As Long = 32          'blocks
Private Const MAX_AD As Currency = 1073739776@ 'the most whole blocks one allocation descriptor can hold

Private m_Rev As Long            '&H102 = 1.02
Private m_Meta As Boolean        'there is a metadata partition
Private m_Base As Long           'the sector of block 0 of the file entries' partition
Private m_MetaBlock As Long      'the metadata file's data, as a block of the plain partition
Private m_MetaBlocks As Long
Private m_NextId As Currency

'The mark between BEA01 and TEA01.
Public Function UdfMark() As String
  UdfMark = IIf(SaveImages(0).UdfRevision >= &H200, "NSR03", "NSR02")
End Function

'--- The layout ---

'Gives the file entries and folders their places. Returns the first sector after them.
Public Function LayOutUdf() As Long
  Dim i As Long, at As Long
  m_Rev = SaveImages(0).UdfRevision
  If m_Rev < &H102 Then m_Rev = &H102
  m_Meta = (m_Rev >= &H250)
  If m_Meta Then
    'Blocks 0 and 1 of the partition: the entries of the metadata file and of its mirror.
    m_MetaBlock = META_ALIGN
    m_Base = (PART_SECTOR + m_MetaBlock)
  Else
    m_Base = PART_SECTOR
  End If
  at = (m_Base + 2)        'the file set descriptor and the one that ends it
  With SaveTrees(TREE_UDF)
    For i = 0 To (.Count - 1)
      If .N(i).Kind = nkFolder Then
        .N(i).Bytes = FolderBytes(i)
        .N(i).Sector = at
        .N(i).DataSector = (at + 1)
        at = (at + 1 + SectorsOf(.N(i).Bytes))
      End If
    Next i
    For i = 0 To (.Count - 1)
      If .N(i).Kind <> nkFolder Then
        .N(i).Sector = at
        at = (at + 1)
      End If
    Next i
  End With
  m_NextId = (SaveTrees(TREE_UDF).Count + 16)
  If m_Meta Then
    m_MetaBlocks = (((((at - m_Base) + META_ALIGN) - 1) \ META_ALIGN) * META_ALIGN)
    at = (m_Base + m_MetaBlocks)
  End If
  LayOutUdf = at
End Function

Private Function NameBytes(ByVal Name As String) As Long
  If Len(Name) = 0 Then Exit Function
  If IsNarrow(Name) Then NameBytes = (1 + Len(Name)) Else NameBytes = (1 + (Len(Name) * 2))
End Function

Private Function FolderBytes(ByVal Folder As Long) As Long
  Dim i As Long, n As Long
  n = 40
  With SaveTrees(TREE_UDF)
    For i = .N(Folder).First To ((.N(Folder).First + .N(Folder).Count) - 1)
      n = (n + (((38 + NameBytes(.N(i).Name) + 3) \ 4) * 4))
    Next i
  End With
  FolderBytes = n
End Function

'--- Parts of descriptors ---

'The tag at p, over Count bytes in all; Location is the sector, or the block in its partition.
Private Sub PutTag(b() As Byte, ByVal p As Long, ByVal Id As Long, ByVal Count As Long, ByVal Location As Long)
  Dim i As Long, s As Long
  PutU16 b, p, Id
  PutU16 b, (p + 2), IIf(m_Rev >= &H200, 3, 2)
  b(p + 4) = 0
  b(p + 5) = 0
  PutU16 b, (p + 6), 0
  PutU16 b, (p + 8), Crc16(b, (p + 16), (Count - 16))
  PutU16 b, (p + 10), (Count - 16)
  PutU32 b, (p + 12), Location
  For i = 0 To 15
    s = (s + b(p + i))
  Next i
  b(p + 4) = (s And 255)
End Sub

Private Sub PutName(b() As Byte, ByVal p As Long, ByVal Name As String)
  If Len(Name) = 0 Then Exit Sub
  If IsNarrow(Name) Then
    b(p) = 8
    PutBytes b, (p + 1), Name
  Else
    b(p) = 16
    PutWide b, (p + 1), Name
  End If
End Sub

'A text field of n bytes whose last one is the length.
Private Sub PutDString(b() As Byte, ByVal p As Long, ByVal n As Long, ByVal Text As String)
  PutZeros b, p, n
  If IsNarrow(Text) Then Text = Left$(Text, (n - 2)) Else Text = Left$(Text, ((n - 2) \ 2))
  PutName b, p, Text
  b((p + n) - 1) = NameBytes(Text)
End Sub

Private Sub PutCharset(b() As Byte, ByVal p As Long)
  PutZeros b, p, 64
  PutBytes b, (p + 1), "OSTA Compressed Unicode"
End Sub

'An identifier; Suffix says what the 8 bytes after it hold: 0 = nothing, 1 = the revision, 2 = the system.
Private Sub PutRegId(b() As Byte, ByVal p As Long, ByVal Text As String, ByVal Suffix As Long)
  PutZeros b, p, 32
  PutBytes b, (p + 1), Text
  If Suffix = 1 Then PutU16 b, (p + 24), m_Rev
  If Suffix = 2 Then b(p + 24) = 6      'Windows NT
End Sub

Private Sub PutStamp(b() As Byte, ByVal p As Long, ByVal d As Date)
  PutZeros b, p, 12
  PutU16 b, p, 4096       'local time, 0 minutes from UTC
  PutU16 b, (p + 2), Year(d)
  b(p + 4) = Month(d)
  b(p + 5) = Day(d)
  b(p + 6) = Hour(d)
  b(p + 7) = Minute(d)
  b(p + 8) = Second(d)
End Sub

'A long allocation descriptor to a block of the partition the file entries are in.
Private Sub PutLongAd(b() As Byte, ByVal p As Long, ByVal Length As Currency, ByVal Block As Long, ByVal Part As Long)
  PutZeros b, p, 16
  PutU32 b, p, Length
  PutU32 b, (p + 4), Block
  PutU16 b, (p + 8), Part
End Sub

'The old descriptor, or an empty one. False when it is new.
Private Function OldOne(ByVal Which As UdfRaw, b() As Byte) As Boolean
  OldOne = SaveImages(0).GetUdfRaw(Which, b)
  If Not OldOne Then ReDim b(0 To (ISO_SECTOR - 1))
End Function

'--- Writing ---

Public Function WriteUdf() As Boolean
  If Not WriteSequence(VDS_SECTOR) Then Exit Function
  If Not WriteSequence(VDS_COPY) Then Exit Function
  If Not WriteIntegrity() Then Exit Function
  If Not WriteAnchor(ANCHOR_SECTOR) Then Exit Function
  If m_Meta Then
    If Not WriteMetaEntry(0, 250) Then Exit Function
    If Not WriteMetaEntry(1, 251) Then Exit Function
  End If
  If Not OutPadTo(CCur(m_Base) * ISO_SECTOR) Then Exit Function
  If Not WriteFileSet() Then Exit Function
  WriteUdf = WriteEntries()
End Function

Private Function WriteAt(ByVal Sector As Long, b() As Byte) As Boolean
  If Not OutPadTo(CCur(Sector) * ISO_SECTOR) Then Exit Function
  WriteAt = OutWrite(b, ISO_SECTOR)
End Function

Private Function WriteSequence(ByVal At As Long) As Boolean
  Dim b() As Byte, p As Long, i As Long
  'Primary volume descriptor.
  If Not OldOne(urVolume, b) Then
    PutU16 b, 56, 1
    PutU16 b, 58, 1
    PutU16 b, 60, 2
    PutU16 b, 62, 2
    PutU32 b, 64, 1
    PutU32 b, 68, 1
    PutDString b, 72, 128, (Right$(("0000000" & Hex$(CLng(Timer * 100))), 8) & Format$(UtcNow(), "yyyymmdd") & " " & SaveLabel)
    PutCharset b, 200
    PutCharset b, 264
    PutRegId b, 344, "*ISOEditor", 2
    PutStamp b, 376, UtcNow()
    PutRegId b, 388, "*ISOEditor", 2
    PutDString b, 24, 32, SaveLabel
  End If
  If SaveLabelChanged Then PutDString b, 24, 32, SaveLabel
  PutU32 b, 16, 1
  PutU32 b, 484, 0
  PutTag b, 0, 1, 512, At
  If Not WriteAt(At, b) Then Exit Function
  'Implementation use.
  If Not OldOne(urImplementation, b) Then
    PutRegId b, 20, "*UDF LV Info", 1
    PutCharset b, 52
    PutDString b, 116, 128, SaveLabel
    PutRegId b, 352, "*ISOEditor", 2
  End If
  If SaveLabelChanged Then PutDString b, 116, 128, SaveLabel
  PutU32 b, 16, 2
  PutTag b, 0, 4, 512, (At + 1)
  If Not WriteAt((At + 1), b) Then Exit Function
  'The partition.
  ReDim b(0 To (ISO_SECTOR - 1))
  PutU32 b, 16, 3
  PutU16 b, 20, 1
  PutRegId b, 24, IIf(m_Rev >= &H200, "+NSR03", "+NSR02"), 0
  PutU32 b, 184, 1        'read only
  PutU32 b, 188, PART_SECTOR
  PutU32 b, 192, (LastAnchor() - PART_SECTOR)
  PutRegId b, 196, "*ISOEditor", 2
  PutTag b, 0, 5, 512, (At + 2)
  If Not WriteAt((At + 2), b) Then Exit Function
  'The logical volume.
  If Not OldOne(urLogical, b) Then
    PutCharset b, 20
    PutDString b, 84, 128, SaveLabel
    PutRegId b, 216, "*OSTA UDF Compliant", 1
    b(242) = 3            'write protected
    PutRegId b, 272, "*ISOEditor", 2
  End If
  If SaveLabelChanged Then PutDString b, 84, 128, SaveLabel
  PutU32 b, 16, 4
  PutU32 b, 212, ISO_SECTOR
  PutLongAd b, 248, (2 * ISO_SECTOR), 0, IIf(m_Meta, 1, 0)
  PutU32 b, 432, (2 * ISO_SECTOR)
  PutU32 b, 436, LVID_SECTOR
  PutZeros b, 440, (ISO_SECTOR - 440)
  p = 440
  b(p) = 1
  b(p + 1) = 6
  PutU16 b, (p + 2), 1
  p = (p + 6)
  If m_Meta Then
    b(p) = 2
    b(p + 1) = 64
    PutRegId b, (p + 4), "*UDF Metadata Partition", 1
    PutU16 b, (p + 36), 1
    PutU32 b, (p + 40), 0
    PutU32 b, (p + 44), 1
    PutU32 b, (p + 48), 4294967295@
    PutU32 b, (p + 52), META_ALIGN
    PutU16 b, (p + 56), META_ALIGN
    p = (p + 64)
  End If
  PutU32 b, 264, (p - 440)
  PutU32 b, 268, IIf(m_Meta, 2, 1)
  PutTag b, 0, 6, p, (At + 3)
  If Not WriteAt((At + 3), b) Then Exit Function
  'No unallocated space, and the end.
  ReDim b(0 To (ISO_SECTOR - 1))
  PutU32 b, 16, 5
  PutTag b, 0, 7, 24, (At + 4)
  If Not WriteAt((At + 4), b) Then Exit Function
  ReDim b(0 To (ISO_SECTOR - 1))
  PutTag b, 0, 8, 512, (At + 5)
  WriteSequence = WriteAt((At + 5), b)
End Function

'The logical volume integrity descriptor: closed, nothing free, how many files.
Private Function WriteIntegrity() As Boolean
  Dim b() As Byte, parts As Long, p As Long, files As Long, i As Long
  With SaveTrees(TREE_UDF)
    For i = 0 To (.Count - 1)
      If .N(i).Kind <> nkFolder Then files = (files + 1)
    Next i
    ReDim b(0 To (ISO_SECTOR - 1))
    PutStamp b, 16, UtcNow()
    PutU32 b, 28, 1
    PutU64 b, 40, m_NextId
    parts = IIf(m_Meta, 2, 1)
    PutU32 b, 72, parts
    PutU32 b, 76, 46
    p = (80 + (parts * 4))
    PutU32 b, p, (LastAnchor() - PART_SECTOR)
    If m_Meta Then PutU32 b, (p + 4), m_MetaBlocks
    p = (p + (parts * 4))
    PutRegId b, p, "*ISOEditor", 2
    PutU32 b, (p + 32), files
    PutU32 b, (p + 36), .Folders
    PutU16 b, (p + 40), m_Rev
    PutU16 b, (p + 42), m_Rev
    PutU16 b, (p + 44), m_Rev
  End With
  PutTag b, 0, 9, (p + 46), LVID_SECTOR
  If Not WriteAt(LVID_SECTOR, b) Then Exit Function
  ReDim b(0 To (ISO_SECTOR - 1))
  PutTag b, 0, 8, 512, (LVID_SECTOR + 1)
  WriteIntegrity = WriteAt((LVID_SECTOR + 1), b)
End Function

'The last sector, or 256 before it when a partition table needs the end.
Private Function LastAnchor() As Long
  LastAnchor = CLng(SaveSectors - 1)
  If SaveBoot.HasMbr Or SaveBoot.HasGpt Then LastAnchor = (LastAnchor - 256)
End Function

Public Function WriteLastAnchor() As Boolean
  WriteLastAnchor = WriteAnchor(LastAnchor())
End Function

Private Function WriteAnchor(ByVal Sector As Long) As Boolean
  Dim b() As Byte
  ReDim b(0 To (ISO_SECTOR - 1))
  PutU32 b, 16, (16 * ISO_SECTOR)
  PutU32 b, 20, VDS_SECTOR
  PutU32 b, 24, (16 * ISO_SECTOR)
  PutU32 b, 28, VDS_COPY
  PutTag b, 0, 2, 512, Sector
  WriteAnchor = WriteAt(Sector, b)
End Function

Private Function WriteFileSet() As Boolean
  Dim b() As Byte
  If Not OldOne(urFileSet, b) Then
    PutStamp b, 16, UtcNow()
    PutU16 b, 28, 3
    PutU16 b, 30, 3
    PutU32 b, 32, 1
    PutU32 b, 36, 1
    PutCharset b, 48
    PutDString b, 112, 128, SaveLabel
    PutCharset b, 240
    PutDString b, 304, 32, SaveLabel
    PutRegId b, 416, "*OSTA UDF Compliant", 1
    b(442) = 3
  End If
  If SaveLabelChanged Then
    PutDString b, 112, 128, SaveLabel
    PutDString b, 304, 32, SaveLabel
  End If
  PutLongAd b, 400, ISO_SECTOR, (SaveTrees(TREE_UDF).N(0).Sector - m_Base), IIf(m_Meta, 1, 0)
  PutZeros b, 448, 64
  PutTag b, 0, 256, 512, 0
  If Not WriteAt(m_Base, b) Then Exit Function
  ReDim b(0 To (ISO_SECTOR - 1))
  PutTag b, 0, 8, 512, 1
  WriteFileSet = WriteAt((m_Base + 1), b)
End Function

'--- File entries ---

'The entry of the metadata file (type 250) or its mirror (251), which both name the same blocks.
Private Function WriteMetaEntry(ByVal Block As Long, ByVal FileType As Long) As Boolean
  Dim b() As Byte, left2 As Currency, p As Long, at As Long, n As Currency
  ReDim b(0 To (ISO_SECTOR - 1))
  PutU16 b, 20, 4
  PutU16 b, 24, 1
  b(27) = FileType
  PutU32 b, 36, 4294967295@
  PutU32 b, 40, 4294967295@
  left2 = (CCur(m_MetaBlocks) * ISO_SECTOR)
  PutU64 b, 56, left2
  PutU64 b, 64, left2
  PutU64 b, 72, m_MetaBlocks
  PutStamp b, 80, UtcNow()
  PutStamp b, 92, UtcNow()
  PutStamp b, 104, UtcNow()
  PutStamp b, 116, UtcNow()
  PutU32 b, 128, 1
  PutRegId b, 168, "*ISOEditor", 2
  p = 216
  at = m_MetaBlock
  Do While left2 > 0
    If left2 > MAX_AD Then n = MAX_AD Else n = left2
    PutU32 b, p, n
    PutU32 b, (p + 4), at
    at = (at + CLng(n / ISO_SECTOR))
    left2 = (left2 - n)
    p = (p + 8)
  Loop
  PutU32 b, 212, (p - 216)
  PutTag b, 0, 266, p, Block
  WriteMetaEntry = WriteAt((PART_SECTOR + Block), b)
End Function

Private Function WriteEntries() As Boolean
  Dim i As Long, b() As Byte
  With SaveTrees(TREE_UDF)
    For i = 0 To (.Count - 1)
      If .N(i).Kind = nkFolder Then
        BuildEntry i, b
        If Not WriteAt(.N(i).Sector, b) Then Exit Function
        BuildFolder i, b
        If Not OutWrite(b, .N(i).Bytes) Then Exit Function
      End If
    Next i
    For i = 0 To (.Count - 1)
      If .N(i).Kind <> nkFolder Then
        BuildEntry i, b
        If Not WriteAt(.N(i).Sector, b) Then Exit Function
      End If
    Next i
  End With
  WriteEntries = True
End Function

Private Function IdOf(ByVal Node As Long) As Currency
  If Node > 0 Then IdOf = (Node + 15)
End Function

'The file entry of a file or folder: the old one with its data in the new place, or a new one.
Private Sub BuildEntry(ByVal Node As Long, b() As Byte)
  Dim old() As Byte, extended As Boolean, haveOld As Boolean, i As Long, length As Currency, sector As Long, p As Long, base As Long
  Dim n As Currency, flags As Long, longAds As Boolean, stamp As Date
  With SaveTrees(TREE_UDF).N(Node)
    ReDim b(0 To (ISO_SECTOR - 1))
    extended = (m_Rev >= &H200)
    If .Entry > 0 Then haveOld = SaveImages(0).ReadBytes(.Entry, ISO_SECTOR, old)
    If haveOld Then extended = (U16(old, 0) = 266)
    If extended Then base = 216 Else base = 176
    If haveOld Then
      'Its numbers, dates and owner; not the extended attributes, whose place would be wrong.
      For i = 16 To (base - 1)
        b(i) = old(i)
      Next i
      flags = (U16(b, 34) And &HFFF8&)
    Else
      If extended Then PutRegId b, 168, "*ISOEditor", 2 Else PutRegId b, 128, "*ISOEditor", 2
      PutU32 b, IIf(extended, 128, 108), 1
      PutU32 b, 36, 4294967295@
      PutU32 b, 40, 4294967295@
      PutU32 b, 44, 5285       'everyone may read and execute
      flags = 32
      If .HasDate Then stamp = .Modified Else stamp = UtcNow()
      PutStamp b, IIf(extended, 80, 72), stamp
      PutStamp b, IIf(extended, 104, 96), stamp
      If extended Then PutStamp b, 116, stamp
      PutStamp b, IIf(extended, 92, 84), stamp
    End If
    If .Main > 0 Then
      If Len(SourceOf(.Main)) > 0 Then PutStamp b, IIf(extended, 92, 84), IIf(.HasDate, .Modified, UtcNow())
    End If
    'ICB tag: one direct entry.
    PutU32 b, 16, 0
    PutU16 b, 20, 4
    PutU16 b, 22, 0
    PutU16 b, 24, 1
    If .Kind = nkFolder Then
      b(27) = 4
    ElseIf (Not haveOld) Or (b(27) = 4) Then
      b(27) = 5
    End If
    PutZeros b, 28, 6
    'Data outside the metadata partition needs the descriptors that name a partition.
    longAds = (m_Meta And (.Kind <> nkFolder))
    PutU16 b, 34, (flags Or IIf(longAds, 1, 0))
    PutU16 b, 48, IIf(.Kind = nkFolder, (.SubFolders + 1), 1)
    If .Kind = nkFolder Then
      length = .Bytes
      sector = (.DataSector - m_Base)
    ElseIf .Item >= 0 Then
      length = SaveItems(.Item).Size
      sector = (SaveItems(.Item).Sector - PART_SECTOR)
    End If
    PutU64 b, 56, length
    If extended Then
      PutU64 b, 64, length
      PutU64 b, 72, SectorsOf(length)
      PutZeros b, 136, 32
      PutU64 b, 200, IdOf(Node)
      PutU32 b, 208, 0
    Else
      PutU64 b, 64, SectorsOf(length)
      PutZeros b, 112, 16
      PutU64 b, 160, IdOf(Node)
      PutU32 b, 168, 0
    End If
    p = base
    Do While length > 0
      If length > MAX_AD Then n = MAX_AD Else n = length
      If (p + 16) > ISO_SECTOR Then Err.Raise vbObjectError, , (.Name & " is too large for UDF")
      If longAds Then
        PutLongAd b, p, n, sector, 0
        p = (p + 16)
      Else
        PutU32 b, p, n
        PutU32 b, (p + 4), sector
        p = (p + 8)
      End If
      sector = (sector + SectorsOf(n))
      length = (length - n)
    Loop
    PutU32 b, (base - 4), (p - base)
    PutTag b, 0, IIf(extended, 266, 261), p, (.Sector - m_Base)
  End With
End Sub

Private Function SourceOf(ByVal Node As Long) As String
  Dim n As ISO_NODE
  SaveImages(0).GetNode Node, n
  SourceOf = n.Source
End Function

Private Sub BuildFolder(ByVal Folder As Long, b() As Byte)
  Dim i As Long, p As Long, up As Long
  With SaveTrees(TREE_UDF)
    ReDim b(0 To (.N(Folder).Bytes - 1))
    If Folder > 0 Then up = .N(Folder).Parent
    AddName b, p, Folder, up, ""
    For i = .N(Folder).First To ((.N(Folder).First + .N(Folder).Count) - 1)
      AddName b, p, Folder, i, .N(i).Name
    Next i
  End With
End Sub

'A file identifier at p, and p moved on. Without a name it is the one of the folder above.
Private Sub AddName(b() As Byte, p As Long, ByVal Folder As Long, ByVal Node As Long, ByVal Name As String)
  Dim n As Long, flags As Long
  With SaveTrees(TREE_UDF)
    n = (((38 + NameBytes(Name) + 3) \ 4) * 4)
    If .N(Node).Kind = nkFolder Then flags = 2
    If Len(Name) = 0 Then
      flags = 10
    ElseIf .N(Node).Hidden Then
      flags = (flags Or 1)
    End If
    PutU16 b, (p + 16), 1
    b(p + 18) = flags
    b(p + 19) = NameBytes(Name)
    PutLongAd b, (p + 20), ISO_SECTOR, (.N(Node).Sector - m_Base), IIf(m_Meta, 1, 0)
    PutU32 b, (p + 32), IdOf(Node)
    PutName b, (p + 38), Name
    PutTag b, p, 257, n, ((.N(Folder).DataSector - m_Base) + (p \ ISO_SECTOR))
    p = (p + n)
  End With
End Sub
