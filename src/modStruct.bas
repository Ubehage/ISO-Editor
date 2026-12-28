Attribute VB_Name = "modStruct"
Option Explicit

'The structures of an image, field by field, for the Structure panel and IsoTest (WORKPLAN T4.1): the partition tables,
'the volume descriptors, path tables and folder records of ISO 9660 and Joliet (with the entries of Rock Ridge), the
'boot catalog, and the descriptors, folder records and file entries of UDF. The panel's types and the partition tables
'are ../DiskEditor/modStruct.bas.
'StructLoad finds once per image where they are; StructAt says what holds a byte and DescribeAt gives its fields. All
'bytes come from the SectorReader, so changes that are not saved yet are shown too. Only reads.

Public Const CHECK_NONE As Long = 0
Public Const CHECK_OK As Long = 1
Public Const CHECK_FAILED As Long = 2

Public Type STRUCT_FIELD
  Pos As Currency          'its first byte in the image; -1 = none
  Length As Long
  Offset As Long           'its first byte within its sector, as the panel shows it; -1 = none
  Name As String
  Value As String
  Check As Long
  CheckText As String      '"OK", or what is wrong
  JumpPos As Currency      'the byte a double click goes to; -1 = none
  Both As Boolean          'stored twice, low byte first and then high byte first (modFix)
  Fix As String            'a checksum: the bytes it should have, one character per byte
  CoverStart As Currency   'the bytes it is made from; -1 = scattered
  CoverLength As Currency
End Type

Public Type STRUCT_INFO
  Title As String
  Where As String
  Start As Currency        'the structure's bytes: Start .. Start + Length - 1
  Length As Long
  FieldCount As Long
  Fields() As STRUCT_FIELD
End Type

Public PanelInfo As STRUCT_INFO   'what the Structure panel shows (frmMain sets it, StructView.ShowInfo reads it)

Public Enum StructKind
  skNone = 0
  skMbr = 1
  skGptHeader = 2
  skGptEntry = 3
  skSystemArea = 4
  skVolume = 5          'a volume descriptor of ISO 9660, or a mark of UDF
  skCatalog = 6
  skPathTable = 7
  skFolder = 8          'the records of a folder, ISO 9660 or Joliet
  skInfoTable = 9
  skUdf = 10            'a UDF descriptor that starts at a sector
  skUdfFolder = 11
  skFile = 12
  skBootImage = 13
  skRockRidge = 14      'a sector with entries that did not fit in the folder records
  skFatBoot = 15        'floppy images: the boot sector, a copy of the file table, the records of a folder
  skFatTable = 16
  skFatFolder = 17
End Enum

'What holds a byte. Start and Length: one descriptor, one record, or all of a file's piece.
Public Type STRUCT_PLACE
  Kind As StructKind
  Index As Long            'the GPT copy, path table, folder or boot entry; for files their node
  Number As Long           'the entry or record in it
  Start As Currency
  Length As Currency
  Name As String           'for the title and the line before the sector
End Type

Private Type PATH_TABLE
  Start As Currency
  Length As Currency
  Big As Boolean
  Joliet As Boolean
  FirstFolder As Long      'its folders in m_Folders
End Type

Private Type FOLDER_PLACE
  Start As Currency
  Length As Currency
  Parent As Long           '-1 = a root
  Name As String
  Joliet As Boolean
End Type

Private Type GPT_COPY
  Valid As Boolean
  Header As Currency       'sectors of 512 bytes
  Other As Currency
  Entries As Currency
  EntryCount As Long
  EntrySize As Long
End Type

Private Const LBA As Long = 512                 'the sectors of the partition tables
Private Const MAX_ENTRY_BYTES As Long = 1048576
Private Const MAX_FOLDERS As Long = 200000
Private Const MAX_LISTED As Long = 64           'extents listed of one file entry
Private Const MAX_INFO_BYTES As Long = 16777216 'boot images whose checksum is computed

Private m_Image As IsoImage
Private m_Reader As SectorReader
Private m_Sector As Long                       'its sectors: 2048, in a floppy image mostly 512
Private m_Fat As FAT_VOLUME
Private m_Boot As BOOT_SETUP
Private m_Maps As UDF_MAPS
Private m_LastVolume As Currency                'the last sector of the volume descriptors
Private m_Tables() As PATH_TABLE
Private m_TableCount As Long
Private m_Folders() As FOLDER_PLACE
Private m_FolderCount As Long
Private m_Gpt(0 To 1) As GPT_COPY

'--- Finding them ---

Public Sub StructLoad(Image As IsoImage, Reader As SectorReader)
  Dim b() As Byte, s As Currency, id As String, ended As Boolean, blank As GPT_COPY
  Set m_Image = Image
  Set m_Reader = Reader
  m_TableCount = 0
  m_FolderCount = 0
  m_LastVolume = 0
  m_Gpt(0) = blank
  m_Gpt(1) = blank
  ReDim m_Tables(0 To 7)
  ReDim m_Folders(0 To 255)
  If Reader Is Nothing Then Exit Sub
  If Not Reader.IsOpen Then Exit Sub
  m_Sector = Reader.SectorSize
  Image.GetFileBoot m_Boot
  If Image.IsFat Then
    Image.GetFat m_Fat
    Exit Sub
  End If
  Image.GetUdfMaps m_Maps
  For s = 16 To 127
    If Not m_Reader.ReadBytes((s * ISO_SECTOR), ISO_SECTOR, b) Then Exit For
    id = ByteText(b, 1, 5)
    If id = "CD001" Then
      m_LastVolume = s
      If Not ended Then
        If (b(0) = 1) Or (b(0) = 2) Then AddTables b
        If b(0) = 255 Then ended = True
      End If
    ElseIf IsUdfMark(id) Then
      m_LastVolume = s
      If id = "TEA01" Then Exit For
    ElseIf (Not ended) Or (s > 63) Then
      Exit For
    End If
  Next s
  If m_Boot.HasGpt Then
    LoadGpt 0, 1
    If m_Gpt(0).Valid Then LoadGpt 1, m_Gpt(0).Other
  End If
End Sub

Private Function IsUdfMark(ByVal Id As String) As Boolean
  Select Case Id
    Case "BEA01", "NSR02", "NSR03", "TEA01", "BOOT2", "CDW02"
      IsUdfMark = True
  End Select
End Function

'The path tables of a volume descriptor, and the folders the first one lists.
Private Sub AddTables(b() As Byte)
  Dim block As Long, k As Long, at As Currency, joliet As Boolean, first As Long
  block = U16(b, 128)
  If (block <> 2048) And (block <> 1024) And (block <> 512) Then Exit Sub
  joliet = (b(0) = 2)
  first = m_FolderCount
  AddFolder ((U32(b, 158) + b(157)) * block), -1, "", joliet
  For k = 0 To 3
    If k < 2 Then at = U32(b, (140 + (k * 4))) Else at = GetB32(b, (140 + (k * 4)))
    If (at > 0) And (U32(b, 132) >= 10) And (((at * block) + U32(b, 132)) <= m_Reader.Size) Then
      If m_TableCount > UBound(m_Tables) Then ReDim Preserve m_Tables(0 To ((m_TableCount * 2) - 1))
      With m_Tables(m_TableCount)
        .Start = (at * block)
        .Length = U32(b, 132)
        .Big = (k >= 2)
        .Joliet = joliet
        .FirstFolder = first
      End With
      m_TableCount = (m_TableCount + 1)
      If (k = 0) Then AddTableFolders (m_TableCount - 1), block
    End If
  Next k
End Sub

Private Sub AddTableFolders(ByVal Table As Long, ByVal Block As Long)
  Dim b() As Byte, p As Long, n As Long, first As Long, name As String, parent As Long
  With m_Tables(Table)
    If .Length > 16777216 Then Exit Sub
    n = CLng(.Length)
    If Not m_Reader.ReadBytes(.Start, n, b) Then Exit Sub
    first = .FirstFolder
    'The first record is the root, which is known: when it says something else, the table is not to be trusted.
    If ((U32(b, 2) + b(1)) * Block) <> m_Folders(first).Start Then Exit Sub
    p = (8 + b(0) + (b(0) And 1))
    Do While (p + 8) <= n
      If (b(p) = 0) Or ((p + 8 + b(p)) > n) Then Exit Do
      If .Joliet Then name = WideText(b, (p + 8), b(p)) Else name = OemText(ByteText(b, (p + 8), b(p)))
      parent = ((first + U16(b, (p + 6))) - 1)
      If (parent < first) Or (parent >= m_FolderCount) Then Exit Do
      If m_FolderCount >= MAX_FOLDERS Then Exit Do
      AddFolder ((U32(b, (p + 2)) + b(p + 1)) * Block), parent, name, .Joliet
      p = (p + 8 + b(p) + (b(p) And 1))
    Loop
  End With
End Sub

'A folder's length is in its own first record.
Private Sub AddFolder(ByVal Start As Currency, ByVal Parent As Long, ByVal Name As String, ByVal Joliet As Boolean)
  Dim r() As Byte
  If m_FolderCount > UBound(m_Folders) Then ReDim Preserve m_Folders(0 To ((m_FolderCount * 2) - 1))
  With m_Folders(m_FolderCount)
    .Start = Start
    .Parent = Parent
    .Name = Name
    .Joliet = Joliet
    .Length = 0
    If m_Reader.ReadBytes(Start, 34, r) Then
      If (r(0) >= 34) And (r(32) = 1) And (r(33) = 0) Then .Length = (-Int(-(U32(r, 10) / ISO_SECTOR)) * ISO_SECTOR)
    End If
  End With
  m_FolderCount = (m_FolderCount + 1)
End Sub

Private Function FolderPath(ByVal Index As Long) As String
  Dim s As String, i As Long
  i = Index
  Do While m_Folders(i).Parent >= 0
    s = ("\" & m_Folders(i).Name & s)
    i = m_Folders(i).Parent
  Loop
  If Len(s) = 0 Then s = "\"
  FolderPath = s
End Function

Private Sub LoadGpt(ByVal Copy As Long, ByVal At As Currency)
  Dim b() As Byte
  With m_Gpt(Copy)
    .Header = At
    If (At < 1) Or Not m_Reader.ReadBytes((At * LBA), LBA, b) Then Exit Sub
    If ByteText(b, 0, 8) <> "EFI PART" Then Exit Sub
    .Valid = True
    .Other = U64(b, 32)
    .Entries = U64(b, 72)
    If (U32(b, 80) <= 1024) And (U32(b, 84) >= 128) And (U32(b, 84) <= 4096) And (.Entries > 0) Then
      .EntryCount = CLng(U32(b, 80))
      .EntrySize = CLng(U32(b, 84))
    End If
  End With
End Sub

'--- What holds a byte ---

Private Function InRange(ByVal Pos As Currency, ByVal Start As Currency, ByVal Length As Currency) As Boolean
  If Pos >= Start Then InRange = (Pos < (Start + Length))
End Function

'Of overlapping things the most exact one counts: a boot catalog is often a file too.
Public Sub StructAt(ByVal Pos As Currency, Place As STRUCT_PLACE)
  Dim blank As STRUCT_PLACE, first As STRUCT_PLACE, sec As Currency, b() As Byte, old() As Byte, i As Long, start As Currency, offset As Currency, n As Long, length As Currency
  Place = blank
  If m_Reader Is Nothing Then Exit Sub
  If Not m_Reader.IsOpen Then Exit Sub
  If m_Image.IsFat Then
    FatStructAt Pos, Place
    Exit Sub
  End If
  sec = Int(Pos / ISO_SECTOR)
  Place.Start = (sec * ISO_SECTOR)
  Place.Length = ISO_SECTOR
  'The partition tables.
  If m_Boot.HasMbr And (Pos < LBA) Then
    SetPlace Place, skMbr, 0, 0, 0, LBA, "MBR"
    Exit Sub
  End If
  For i = 0 To 1
    If m_Gpt(i).Valid Then
      If InRange(Pos, (m_Gpt(i).Header * LBA), LBA) Then
        SetPlace Place, skGptHeader, i, 0, (m_Gpt(i).Header * LBA), LBA, IIf(i = 0, "GPT header", "GPT header (backup)")
        Exit Sub
      End If
      If InRange(Pos, (m_Gpt(i).Entries * LBA), (CCur(m_Gpt(i).EntryCount) * m_Gpt(i).EntrySize)) Then
        n = CLng(Int((Pos - (m_Gpt(i).Entries * LBA)) / m_Gpt(i).EntrySize))
        SetPlace Place, skGptEntry, i, n, ((m_Gpt(i).Entries * LBA) + (CCur(n) * m_Gpt(i).EntrySize)), m_Gpt(i).EntrySize, ("GPT entry " & CStr(n + 1) & IIf(i = 0, "", " (backup)"))
        Exit Sub
      End If
    End If
  Next i
  If sec < 16 Then
    Place.Kind = skSystemArea
    Place.Name = "System area"
    Exit Sub
  End If
  If sec <= m_LastVolume Then
    If m_Reader.ReadBytes(Place.Start, 128, b) Then
      Place.Name = VolumeName(b)
      If Len(Place.Name) > 0 Then
        Place.Kind = skVolume
        Exit Sub
      End If
    End If
  End If
  If sec = m_Boot.CatalogSector Then
    Place.Kind = skCatalog
    Place.Name = "Boot catalog"
    Exit Sub
  End If
  For i = 0 To (m_TableCount - 1)
    If InRange(Pos, m_Tables(i).Start, m_Tables(i).Length) Then
      SetPlace Place, skPathTable, i, 0, m_Tables(i).Start, m_Tables(i).Length, (IIf(m_Tables(i).Joliet, "Joliet p", "P") & "ath table" & IIf(m_Tables(i).Big, " (big-endian)", ""))
      Exit Sub
    End If
  Next i
  For i = 0 To (m_FolderCount - 1)
    If InRange(Pos, m_Folders(i).Start, m_Folders(i).Length) Then
      SetPlace Place, skFolder, i, 0, m_Folders(i).Start, m_Folders(i).Length, (IIf(m_Folders(i).Joliet, "Joliet folder ", "Folder ") & FolderPath(i))
      Exit Sub
    End If
  Next i
  'isolinux and GRUB: the table inside the boot image.
  For i = 0 To (m_Boot.EntryCount - 1)
    If m_Boot.Entries(i).InfoTable Then
      If InRange(Pos, ((m_Boot.Entries(i).Sector * ISO_SECTOR) + 8), 56) Then
        SetPlace Place, skInfoTable, i, 0, ((m_Boot.Entries(i).Sector * ISO_SECTOR) + 8), 56, "Boot info table"
        Exit Sub
      End If
    End If
  Next i
  i = m_Image.NodeHolding(Pos, start, offset, length)
  If i >= 0 Then
    If m_Image.NodeKind(i) = nkFolder Then
      If m_Image.Tree = itUdf Then
        SetPlace Place, skUdfFolder, i, 0, start, length, ("UDF folder " & m_Image.NodePath(i))
      Else
        'A folder the path tables do not list (a damaged table, or one that Rock Ridge has moved).
        SetPlace Place, skFolder, -1, 0, start, length, ("Folder " & m_Image.NodePath(i))
      End If
      Exit Sub
    End If
    'Data inside a UDF file entry does not start at a sector: there the entry is shown.
    If (start - (Int(start / ISO_SECTOR) * ISO_SECTOR)) = 0 Then
      SetPlace Place, skFile, i, 0, start, length, m_Image.NodePath(i)
      Exit Sub
    End If
  End If
  For i = 0 To (m_Boot.EntryCount - 1)
    If InRange(Pos, (m_Boot.Entries(i).Sector * ISO_SECTOR), m_Boot.Entries(i).Length) Then
      SetPlace Place, skBootImage, i, 0, (m_Boot.Entries(i).Sector * ISO_SECTOR), m_Boot.Entries(i).Length, (PlatformName(m_Boot.Entries(i).Platform) & " boot image")
      Exit Sub
    End If
  Next i
  If m_Image.HasTree(itUdf) Then
    If m_Reader.ReadBytes(Place.Start, ISO_SECTOR, b) Then
      Place.Name = UdfName(U16(b, 0))
      'While its tag is being changed it is still what it was.
      i = m_Reader.EditIndex(sec)
      If i >= 0 Then
        m_Reader.GetEdit i, old, b
        If TagOk(old, 0, ISO_SECTOR) And (Len(UdfName(U16(old, 0))) > 0) Then
          b = old
          If Len(Place.Name) = 0 Then Place.Name = UdfName(U16(old, 0))
        End If
      End If
      'The tag's version and its own number of the sector tell it from other data; wrong checksums are shown.
      If Len(Place.Name) > 0 Then
        If ((U16(b, 2) = 2) Or (U16(b, 2) = 3)) And (b(5) = 0) And (TagOk(b, 0, ISO_SECTOR) Or TagPlaceOk(b, sec)) Then
          Place.Kind = skUdf
          i = m_Image.NodeOfEntry(Place.Start)
          If i >= 0 Then Place.Name = (Place.Name & " " & m_Image.NodePath(i))
          Exit Sub
        End If
      End If
    End If
  End If
  Place.Name = ""
  If m_Image.HasTree(itRockRidge) Then
    If m_Reader.ReadBytes(Place.Start, ISO_SECTOR, b) Then
      If IsRockRidge(b) Then
        Place.Kind = skRockRidge
        Place.Name = "More Rock Ridge entries"
        Exit Sub
      End If
    End If
  End If
  'What is left of a sector after the thing that ends in it.
  If Pos > Place.Start Then
    StructAt Place.Start, first
    If first.Kind <> skNone Then Place.Name = ("After the end of " & IIf(first.Kind = skFile, first.Name, ("the " & LCase$(Left$(first.Name, 1)) & Mid$(first.Name, 2))))
  End If
End Sub

'Does the sector start with an entry that Rock Ridge continues elsewhere.
Private Function IsRockRidge(b() As Byte) As Boolean
  If (b(2) < 5) Or (b(3) <> 1) Then Exit Function
  Select Case ByteText(b, 0, 2)
    Case "ER", "NM", "SL", "TF", "PX", "CE", "ST"
      IsRockRidge = True
  End Select
End Function

Private Sub SetPlace(Place As STRUCT_PLACE, ByVal Kind As StructKind, ByVal Index As Long, ByVal Number As Long, ByVal Start As Currency, ByVal Length As Currency, ByVal Name As String)
  Place.Kind = Kind
  Place.Index = Index
  Place.Number = Number
  Place.Start = Start
  Place.Length = Length
  Place.Name = Name
End Sub

'A tag holds the number of its sector: counted from the start of the image, or of its partition.
Private Function TagPlaceOk(b() As Byte, ByVal Sector As Currency) As Boolean
  Dim i As Long, room As Currency
  If U16(b, 0) < 256 Then
    TagPlaceOk = (U32(b, 12) = Sector)
  Else
    For i = 0 To (m_Maps.Count - 1)
      If MapBlock(m_Maps, i, U32(b, 12), room) = (Sector * ISO_SECTOR) Then TagPlaceOk = True
    Next i
  End If
End Function

Private Function VolumeName(b() As Byte) As String
  Dim id As String
  id = ByteText(b, 1, 5)
  If id = "CD001" Then
    Select Case b(0)
      Case 0
        VolumeName = "Boot record (El Torito)"
        If Left$(ByteText(b, 7, 32), 23) <> "EL TORITO SPECIFICATION" Then VolumeName = "Boot record"
      Case 1
        VolumeName = "Primary volume descriptor"
      Case 2
        VolumeName = "Supplementary volume descriptor"
        If (b(88) = 37) And (b(89) = 47) Then VolumeName = "Joliet volume descriptor"
      Case 3
        VolumeName = "Volume partition descriptor"
      Case 255
        VolumeName = "End of the volume descriptors"
      Case Else
        VolumeName = ("Volume descriptor " & CStr(b(0)))
    End Select
  ElseIf IsUdfMark(id) Then
    VolumeName = ("UDF mark " & id)
  End If
End Function

Private Function UdfName(ByVal Id As Long) As String
  Select Case Id
    Case 1: UdfName = "UDF primary volume descriptor"
    Case 2: UdfName = "UDF anchor"
    Case 3: UdfName = "UDF volume descriptor pointer"
    Case 4: UdfName = "UDF implementation use descriptor"
    Case 5: UdfName = "UDF partition descriptor"
    Case 6: UdfName = "UDF logical volume descriptor"
    Case 7: UdfName = "UDF unallocated space descriptor"
    Case 8: UdfName = "End of the UDF descriptors"
    Case 9: UdfName = "UDF logical volume integrity"
    Case 256: UdfName = "UDF file set descriptor"
    Case 257: UdfName = "UDF folder record"
    Case 258: UdfName = "UDF allocation extent"
    Case 261: UdfName = "UDF file entry"
    Case 266: UdfName = "UDF extended file entry"
  End Select
End Function

'--- Its fields ---

Private Sub Clear(Info As STRUCT_INFO)
  Info.Title = ""
  Info.Where = ""
  Info.Start = 0
  Info.Length = 0
  Info.FieldCount = 0
  ReDim Info.Fields(0 To 31)
End Sub

'False when nothing is known about the byte: Title then says so. The Title is the panel's heading.
Public Function DescribeAt(ByVal Pos As Currency, Info As STRUCT_INFO) As Boolean
  Dim pl As STRUCT_PLACE
  Clear Info
  StructAt Pos, pl
  Info.Title = pl.Name
  Info.Start = pl.Start
  If pl.Length < 2147483647@ Then Info.Length = CLng(pl.Length)
  DescribeAt = True
  Select Case pl.Kind
    Case skMbr
      DescribeMbr Info
    Case skGptHeader
      DescribeGptHeader pl.Index, Info
    Case skGptEntry
      DescribeGptEntry pl, Info
    Case skVolume
      DescribeVolume pl.Start, Info
    Case skCatalog
      DescribeCatalog pl.Start, Info
    Case skPathTable
      DescribePathTable pl.Index, Pos, Info
    Case skFolder
      DescribeRecord pl, Pos, Info
    Case skInfoTable
      DescribeInfoTable pl, Info
    Case skUdf
      DescribeUdf pl.Start, Info
    Case skUdfFolder
      DescribeUdfRecord pl.Index, Pos, Info
    Case skFile
      DescribeFile pl.Index, Pos, Info
    Case skBootImage
      DescribeBootImage pl, Info
    Case skRockRidge
      DescribeMore pl.Start, Info
    Case skFatBoot
      DescribeFatBoot Info
    Case skFatTable
      DescribeFatTable pl, Pos, Info
    Case skFatFolder
      DescribeFatEntry pl, Pos, Info
    Case skSystemArea
      Info.Where = "The first 16 sectors are free for boot code. This part of them has no structure ISOEditor knows."
      DescribeAt = False
    Case Else
      DescribeAt = False
      If Len(pl.Name) > 0 Then Exit Function
      If IsEmptySector(pl.Start) Then Info.Title = "Empty sector" Else Info.Title = "No structure known here"
  End Select
End Function

'The field that holds a byte (of those in one another the smallest), or -1.
Public Function StructFieldAt(Info As STRUCT_INFO, ByVal Pos As Currency) As Long
  Dim i As Long, best As Long
  StructFieldAt = -1
  best = 2147483647
  For i = 0 To (Info.FieldCount - 1)
    If (Info.Fields(i).Pos >= 0) And (Info.Fields(i).Length < best) Then
      If InRange(Pos, Info.Fields(i).Pos, Info.Fields(i).Length) Then
        StructFieldAt = i
        best = Info.Fields(i).Length
      End If
    End If
  Next i
End Function

Private Function IsEmptySector(ByVal Start As Currency) As Boolean
  Dim b() As Byte, i As Long, n As Long
  n = m_Sector
  If (Start + n) > m_Reader.Size Then n = CLng(m_Reader.Size - Start)
  If Not m_Reader.ReadBytes(Start, n, b) Then Exit Function
  For i = 0 To (n - 1)
    If b(i) <> 0 Then Exit Function
  Next i
  IsEmptySector = True
End Function

Private Sub Add(Info As STRUCT_INFO, ByVal Pos As Currency, ByVal Length As Long, ByVal Name As String, ByVal Value As String)
  With Info
    If .FieldCount > UBound(.Fields) Then ReDim Preserve .Fields(0 To ((.FieldCount * 2) - 1))
    With .Fields(.FieldCount)
      .Pos = Pos
      .Length = Length
      If Pos < 0 Then .Offset = -1 Else .Offset = CLng(Pos - (Int(Pos / m_Sector) * m_Sector))
      .Name = Name
      .Value = Value
      .Check = CHECK_NONE
      .CheckText = ""
      .JumpPos = -1
    End With
    .FieldCount = (.FieldCount + 1)
  End With
End Sub

'The check of the field added last: "OK", or Wrong.
Private Sub SetCheck(Info As STRUCT_INFO, ByVal IsOK As Boolean, ByVal Wrong As String)
  With Info.Fields(Info.FieldCount - 1)
    If IsOK Then
      .Check = CHECK_OK
      .CheckText = "OK"
    Else
      .Check = CHECK_FAILED
      .CheckText = Wrong
    End If
  End With
End Sub

Private Sub SetJump(Info As STRUCT_INFO, ByVal Pos As Currency)
  If (Pos >= 0) And (Pos < m_Reader.Size) Then Info.Fields(Info.FieldCount - 1).JumpPos = Pos
End Sub

'"515 (etfsboot.com)": a sector, and the file whose data starts there.
Private Function SectorText(ByVal Pos As Currency) As String
  Dim i As Long, k As Long
  SectorText = NumText(Int(Pos / m_Sector))
  k = CLng(Pos - (Int(Pos / m_Sector) * m_Sector))
  If k <> 0 Then SectorText = (SectorText & ", byte " & HexN(k, 3))
  i = m_Image.NodeAt(Pos)
  If i >= 0 Then SectorText = (SectorText & " (" & m_Image.NodeName(i) & ")")
End Function

'A number that ISO 9660 stores twice, low byte first and high byte first.
Private Sub AddBoth32(Info As STRUCT_INFO, b() As Byte, ByVal o As Long, ByVal Base As Currency, ByVal Name As String, ByVal Value As String)
  Add Info, (Base + o), 8, Name, Value
  SetCheck Info, (U32(b, o) = GetB32(b, (o + 4))), ("second copy: " & NumText(GetB32(b, (o + 4))))
  Info.Fields(Info.FieldCount - 1).Both = True
End Sub

Private Sub AddBoth16(Info As STRUCT_INFO, b() As Byte, ByVal o As Long, ByVal Base As Currency, ByVal Name As String)
  Dim v As Long
  v = ((b(o + 2) * 256&) + b(o + 3))
  Add Info, (Base + o), 4, Name, CStr(U16(b, o))
  SetCheck Info, (U16(b, o) = v), ("second copy: " & CStr(v))
  Info.Fields(Info.FieldCount - 1).Both = True
End Sub

'The checksum just added should be Value, made from the CoverLength bytes at CoverStart.
Private Sub SetFix(Info As STRUCT_INFO, ByVal Value As Currency, ByVal CoverStart As Currency, ByVal CoverLength As Currency)
  Dim i As Long, q As Currency
  If Value < 0 Then Value = (Value + 4294967296@)
  With Info.Fields(Info.FieldCount - 1)
    For i = 1 To .Length
      q = Int(Value / 256)
      .Fix = (.Fix & ChrW$(CLng(Value - (q * 256))))
      Value = q
    Next i
    .CoverStart = CoverStart
    .CoverLength = CoverLength
  End With
End Sub

'--- Floppy images (WORKPLAN T6.1) ---

Private Sub FatStructAt(ByVal Pos As Currency, Place As STRUCT_PLACE)
  Dim i As Long, c As Long, start As Currency, offset As Currency, length As Currency, at As Currency
  Place.Start = (Int(Pos / m_Sector) * m_Sector)
  Place.Length = m_Sector
  If Pos < m_Sector Then
    SetPlace Place, skFatBoot, 0, 0, 0, m_Sector, "Boot sector"
    Exit Sub
  ElseIf Pos < (CCur(m_Fat.Reserved) * m_Sector) Then
    Place.Name = "Reserved sector"
    Exit Sub
  ElseIf Pos < m_Fat.RootPos Then
    i = CLng(Int((Pos - (CCur(m_Fat.Reserved) * m_Sector)) / m_Fat.FatBytes))
    SetPlace Place, skFatTable, i, 0, ((CCur(m_Fat.Reserved) * m_Sector) + (CCur(i) * m_Fat.FatBytes)), m_Fat.FatBytes, ("File table (FAT), copy " & CStr(i + 1))
    Exit Sub
  ElseIf Pos < m_Fat.DataPos Then
    SetPlace Place, skFatFolder, 0, 0, m_Fat.RootPos, (m_Fat.DataPos - m_Fat.RootPos), "Main folder"
    Exit Sub
  End If
  c = 0
  If Pos < (m_Fat.DataPos + (CCur(m_Fat.ClusterCount) * m_Fat.ClusterBytes)) Then c = (CLng(Int((Pos - m_Fat.DataPos) / m_Fat.ClusterBytes)) + 2)
  If c = 0 Then
    Place.Name = "After the last cluster"
    Exit Sub
  End If
  i = m_Image.NodeHolding(Pos, start, offset, length)
  If i > 0 Then
    If m_Image.NodeKind(i) = nkFolder Then
      SetPlace Place, skFatFolder, i, 0, start, length, ("Folder " & m_Image.NodePath(i))
    Else
      SetPlace Place, skFile, i, 0, start, length, m_Image.NodePath(i)
    End If
    Exit Sub
  End If
  at = FatClusterPos(m_Fat, c)
  If at > Place.Start Then Place.Start = at
  If (at + m_Fat.ClusterBytes) < (Place.Start + Place.Length) Then Place.Length = ((at + m_Fat.ClusterBytes) - Place.Start)
  If m_Fat.Table(c) = 0 Then
    Place.Name = ("Free (cluster " & CStr(c) & ")")
  ElseIf m_Fat.Table(c) = IIf(m_Fat.Fat16, &HFFF7&, &HFF7&) Then
    Place.Name = ("Marked as bad (cluster " & CStr(c) & ")")
  Else
    i = m_Image.NodeHolding(at, start, offset, length)
    If i > 0 Then Place.Name = ("Unused end of " & m_Image.NodePath(i)) Else Place.Name = ("In use, but by no file (cluster " & CStr(c) & ")")
  End If
End Sub

Private Sub DescribeFatBoot(Info As STRUCT_INFO)
  Dim b() As Byte, i As Long, code As Boolean
  If Not m_Reader.ReadBytes(0, m_Sector, b) Then Exit Sub
  Add Info, 0, 3, "Jump to the code", (HexN(b(0), 2) & " " & HexN(b(1), 2) & " " & HexN(b(2), 2))
  Add Info, 3, 8, "Made by", TrimField(ByteText(b, 3, 8))
  If Not m_Fat.HasBpb Then
    Add Info, -1, 0, "Disk", "as before DOS 2: known by its size"
    Exit Sub
  End If
  Add Info, 11, 2, "Bytes per sector", CStr(U16(b, 11))
  Add Info, 13, 1, "Sectors per cluster", CStr(b(13))
  Add Info, 14, 2, "Reserved sectors", CStr(U16(b, 14))
  Add Info, 16, 1, "File tables (FAT)", CStr(b(16))
  SetJump Info, (CCur(m_Fat.Reserved) * m_Sector)
  Add Info, 17, 2, "Entries in main folder", CStr(U16(b, 17))
  SetJump Info, m_Fat.RootPos
  Add Info, 19, 2, "Sectors", NumText(U16(b, 19))
  Add Info, 21, 1, "Kind of disk", HexN(b(21), 2)
  Add Info, 22, 2, "Sectors per table", CStr(U16(b, 22))
  Add Info, 24, 2, "Sectors per track", CStr(U16(b, 24))
  Add Info, 26, 2, "Heads", CStr(U16(b, 26))
  Add Info, -1, 0, "Data starts at sector", NumText(Int(m_Fat.DataPos / m_Sector))
  SetJump Info, m_Fat.DataPos
  Add Info, -1, 0, "Clusters", (NumText(m_Fat.ClusterCount) & " (" & IIf(m_Fat.Fat16, "FAT16", "FAT12") & ")")
  If U16(b, 19) = 0 Then Add Info, 32, 4, "Sectors (large)", NumText(U32(b, 32))
  If b(38) = &H29 Then
    Add Info, 36, 1, "BIOS drive", HexN(b(36), 2)
    Add Info, 39, 4, "Serial number", (HexRev(b, 41, 2) & "-" & HexRev(b, 39, 2))
    Add Info, 43, 11, "Label", TrimField(OemText(ByteText(b, 43, 11)))
    Add Info, 54, 8, "File system", TrimField(ByteText(b, 54, 8))
  End If
  If m_Sector < 512 Then Exit Sub
  For i = 62 To 509
    If b(i) <> 0 Then code = True
  Next i
  Add Info, 62, 448, "Boot code", IIf(code, "448 bytes", "none")
  Add Info, 510, 2, "Boot signature", (HexN(b(510), 2) & " " & HexN(b(511), 2))
End Sub

'Eight entries of the table: in FAT12 they fill 12 bytes, and two of them share one.
Private Sub DescribeFatTable(Place As STRUCT_PLACE, ByVal Pos As Currency, Info As STRUCT_INFO)
  Dim b() As Byte, size As Long, first As Long, i As Long, v As Long, s As String, at As Currency
  size = IIf(m_Fat.Fat16, 16, 12)
  first = (CLng(Int((Pos - Place.Start) / size)) * 8)
  Info.Start = (Place.Start + ((first \ 8) * CCur(size)))
  If (Info.Start + size) > (Place.Start + Place.Length) Then size = CLng((Place.Start + Place.Length) - Info.Start)
  Info.Length = size
  If first > (m_Fat.ClusterCount + 1) Then
    Info.Where = "This part of the table is not used."
    Exit Sub
  End If
  Info.Where = ("Clusters " & CStr(first) & " to " & CStr(IIf((first + 7) > (m_Fat.ClusterCount + 1), (m_Fat.ClusterCount + 1), (first + 7))) & ": where each file goes on")
  If Not m_Reader.ReadBytes(Info.Start, size, b) Then Exit Sub
  For i = 0 To 7
    If (first + i) > (m_Fat.ClusterCount + 1) Then Exit For
    v = FatGet(b, 0, m_Fat.Fat16, i)
    at = -1
    If (first + i) = 0 Then
      s = "kind of disk"
    ElseIf (first + i) = 1 Then
      s = "state of the disk"
    ElseIf v = 0 Then
      s = "free"
    ElseIf v >= IIf(m_Fat.Fat16, &HFFF8&, &HFF8&) Then
      s = "the last one of a file"
    ElseIf v = IIf(m_Fat.Fat16, &HFFF7&, &HFF7&) Then
      s = "bad"
    ElseIf FatIsCluster(m_Fat, v) Then
      s = ("goes on at " & CStr(v))
      at = FatClusterPos(m_Fat, v)
    Else
      s = "wrong: there is no such cluster"
    End If
    Add Info, (Info.Start + IIf(m_Fat.Fat16, (i * 2), ((i * 3) \ 2))), 2, ("Cluster " & CStr(first + i)), (HexN(v, IIf(m_Fat.Fat16, 4, 3)) & " " & s)
    SetJump Info, at
  Next i
End Sub

Private Sub DescribeFatEntry(Place As STRUCT_PLACE, ByVal Pos As Currency, Info As STRUCT_INFO)
  Dim b() As Byte, p As Currency, i As Long, s As String, c As Long, a As Long
  p = (Place.Start + (Int((Pos - Place.Start) / FAT_ENTRY) * FAT_ENTRY))
  Info.Start = p
  Info.Length = FAT_ENTRY
  Info.Where = IIf(Place.Index = 0, "Main folder", m_Image.NodePath(Place.Index))
  Info.Title = "Folder entry"
  If (p + FAT_ENTRY) > (Place.Start + Place.Length) Then
    Info.Length = CLng((Place.Start + Place.Length) - p)
    Exit Sub
  End If
  If Not m_Reader.ReadBytes(p, FAT_ENTRY, b) Then Exit Sub
  a = b(11)
  If b(0) = 0 Then
    Info.Title = "Unused folder entry"
    Exit Sub
  ElseIf b(0) = &HE5 Then
    Info.Title = "Deleted folder entry"
  End If
  If (a And 63) = 15 Then
    If b(0) <> &HE5 Then Info.Title = "Part of a long name"
    For i = 0 To 12
      c = U16(b, LongCharAt(i))
      If (c = 0) Or (c = 65535) Then Exit For
      If c > 32767 Then c = (c - 65536)
      s = (s & ChrW$(c))
    Next i
    Add Info, p, 1, "Part", (CStr(b(0) And 31) & IIf((b(0) And 64) <> 0, " (the last)", ""))
    Add Info, (p + 1), 10, "Letters", s
    Add Info, (p + 11), 1, "Attributes", "0F long name"
    Add Info, (p + 13), 1, "Sum of the short name", HexN(b(13), 2)
    Exit Sub
  End If
  If (a And 8) <> 0 Then
    If b(0) <> &HE5 Then Info.Title = "Label of the disk"
    Add Info, p, 11, "Label", TrimField(OemText(ByteText(b, 0, 11)))
  Else
    Add Info, p, 11, "Short name", ShortName(b, 0)
  End If
  If (a And 1) <> 0 Then s = (s & ", read-only")
  If (a And 2) <> 0 Then s = (s & ", hidden")
  If (a And 4) <> 0 Then s = (s & ", system")
  If (a And 8) <> 0 Then s = (s & ", label")
  If (a And 16) <> 0 Then s = (s & ", folder")
  If (a And 32) <> 0 Then s = (s & ", archive")
  Add Info, (p + 11), 1, "Attributes", (HexN(a, 2) & " " & Mid$(s, 3))
  If U16(b, 16) <> 0 Then Add Info, (p + 14), 4, "Made", FatDateText(U16(b, 16), U16(b, 14))
  If U16(b, 18) <> 0 Then Add Info, (p + 18), 2, "Last opened", Left$(FatDateText(U16(b, 18), 0), 10)
  Add Info, (p + 22), 4, "Changed", FatDateText(U16(b, 24), U16(b, 22))
  If (a And 8) <> 0 Then Exit Sub
  Add Info, (p + 26), 2, "First cluster", CStr(U16(b, 26))
  If FatIsCluster(m_Fat, U16(b, 26)) Then SetJump Info, FatClusterPos(m_Fat, U16(b, 26))
  Add Info, (p + 28), 4, "Size", (NumText(U32(b, 28)) & " bytes")
End Sub

Private Function FatDateText(ByVal D As Long, ByVal T As Long) As String
  FatDateText = (CStr((D \ 512) + 1980) & "-" & Format$(((D \ 32) And 15), "00") & "-" & Format$((D And 31), "00") & " " & Format$((T \ 2048), "00") & ":" & Format$(((T \ 32) And 63), "00") & ":" & Format$(((T And 31) * 2), "00"))
End Function

'--- Partition tables (../DiskEditor/modStruct.bas) ---

Private Sub DescribeMbr(Info As STRUCT_INFO)
  Dim b() As Byte, i As Long, k As Long, o As Long, p As String, start As Currency, used As Boolean
  If Not m_Reader.ReadBytes(0, LBA, b) Then Exit Sub
  Add Info, 0, 440, "Boot code", IIf(m_Boot.MbrCode, "440 bytes", "none")
  Add Info, 440, 4, "Disk signature", HexRev(b, 440, 4)
  For i = 0 To 3
    o = (446 + (i * 16))
    p = ("Entry " & CStr(i + 1))
    used = False
    For k = 0 To 15
      If b(o + k) <> 0 Then used = True
    Next k
    If Not used Then
      Add Info, o, 16, p, "unused"
    Else
      Add Info, o, 1, (p & " status"), IIf(b(o) = 128, "80 active", IIf(b(o) = 0, "00", (HexN(b(o), 2) & " invalid")))
      Add Info, (o + 4), 1, (p & " type"), (HexN(b(o + 4), 2) & " " & MbrTypeName(b(o + 4)))
      start = U32(b, (o + 8))
      Add Info, (o + 8), 4, (p & " start"), BlockText(start)
      SetJump Info, (start * LBA)
      Add Info, (o + 12), 4, (p & " blocks"), (NumText(U32(b, (o + 12))) & " (" & SizeText(U32(b, (o + 12)) * LBA) & ")")
    End If
  Next i
  Add Info, 510, 2, "Boot signature", (HexN(b(510), 2) & " " & HexN(b(511), 2))
  SetCheck Info, ((b(510) = &H55) And (b(511) = &HAA)), "should be 55 AA"
End Sub

'Partition tables count blocks of 512 bytes: "2060 = sector 515".
Private Function BlockText(ByVal Block As Currency) As String
  Dim k As Long
  BlockText = (NumText(Block) & " = sector " & NumText(Int(Block / 4)))
  k = CLng(Block - (Int(Block / 4) * 4))
  If k <> 0 Then BlockText = (BlockText & ", byte " & HexN((k * LBA), 3))
End Function

Private Sub DescribeGptHeader(ByVal Copy As Long, Info As STRUCT_INFO)
  Dim b() As Byte, h() As Byte, t() As Byte, at As Currency, i As Long, crc As Long
  at = (m_Gpt(Copy).Header * LBA)
  If Not m_Reader.ReadBytes(at, LBA, b) Then Exit Sub
  Add Info, at, 8, "Signature", Printable(b, 0, 8)
  SetCheck Info, (ByteText(b, 0, 8) = "EFI PART"), "should be EFI PART"
  Add Info, (at + 8), 4, "Revision", (CStr(U16(b, 10)) & "." & CStr(U16(b, 8)))
  Add Info, (at + 12), 4, "Header size", NumText(U32(b, 12))
  Add Info, (at + 16), 4, "Header CRC32", HexN(L32(b, 16), 8)
  If (U32(b, 12) >= 92) And (U32(b, 12) <= LBA) Then
    h = b
    For i = 16 To 19
      h(i) = 0
    Next i
    crc = Crc32(h, 0, CLng(U32(b, 12)))
    SetCheck Info, (crc = L32(b, 16)), ("computed " & HexN(crc, 8))
    SetFix Info, crc, at, U32(b, 12)
  End If
  Add Info, (at + 24), 8, "This header at", BlockText(U64(b, 24))
  SetCheck Info, (U64(b, 24) = m_Gpt(Copy).Header), ("read from " & NumText(m_Gpt(Copy).Header))
  Add Info, (at + 32), 8, "Other header at", BlockText(U64(b, 32))
  SetJump Info, (U64(b, 32) * LBA)
  Add Info, (at + 40), 8, "First usable", BlockText(U64(b, 40))
  Add Info, (at + 48), 8, "Last usable", BlockText(U64(b, 48))
  Add Info, (at + 56), 16, "Disk GUID", GuidText(b, 56)
  Add Info, (at + 72), 8, "Entries at", BlockText(U64(b, 72))
  SetJump Info, (U64(b, 72) * LBA)
  Add Info, (at + 80), 4, "Number of entries", NumText(U32(b, 80))
  Add Info, (at + 84), 4, "Entry size", NumText(U32(b, 84))
  Add Info, (at + 88), 4, "Entries CRC32", HexN(L32(b, 88), 8)
  With m_Gpt(Copy)
    If (.EntryCount > 0) And ((CCur(.EntryCount) * .EntrySize) <= MAX_ENTRY_BYTES) Then
      If m_Reader.ReadBytes((.Entries * LBA), (.EntryCount * .EntrySize), t) Then
        crc = Crc32(t, 0, (.EntryCount * .EntrySize))
        SetCheck Info, (crc = L32(b, 88)), ("computed " & HexN(crc, 8))
        SetFix Info, crc, (.Entries * LBA), (CCur(.EntryCount) * .EntrySize)
      End If
    End If
  End With
End Sub

Private Sub DescribeGptEntry(Place As STRUCT_PLACE, Info As STRUCT_INFO)
  Dim b() As Byte, at As Currency, g As String, first As Currency, last As Currency
  at = Place.Start
  If Not m_Reader.ReadBytes(at, 128, b) Then Exit Sub
  Info.Title = ("GPT entry " & CStr(Place.Number + 1) & " of " & CStr(m_Gpt(Place.Index).EntryCount) & IIf(Place.Index = 0, "", " (backup)"))
  g = GuidText(b, 0)
  If Left$(g, 8) = "00000000" Then
    Add Info, at, 128, "Unused entry", ""
    Exit Sub
  End If
  Add Info, at, 16, "Type", GptTypeName(g)
  Add Info, at, 16, "Type GUID", g
  Add Info, (at + 16), 16, "Unique GUID", GuidText(b, 16)
  first = U64(b, 32)
  last = U64(b, 40)
  Add Info, (at + 32), 8, "First block", BlockText(first)
  SetJump Info, (first * LBA)
  Add Info, (at + 40), 8, "Last block", BlockText(last)
  If last >= first Then Add Info, -1, 0, "Size", SizeText(((last - first) + 1) * LBA)
  Add Info, (at + 48), 8, "Attributes", HexRev(b, 48, 8)
  Add Info, (at + 56), 72, "Name", TrimField(LittleText(b, 56, 36))
End Sub

Private Function MbrTypeName(ByVal T As Long) As String
  Select Case T
    Case &H0: MbrTypeName = "empty"
    Case &H1: MbrTypeName = "FAT12"
    Case &H4, &H6, &HE: MbrTypeName = "FAT16"
    Case &H5, &HF: MbrTypeName = "extended"
    Case &H7: MbrTypeName = "NTFS / exFAT"
    Case &HB, &HC: MbrTypeName = "FAT32"
    Case &H17: MbrTypeName = "hidden NTFS"
    Case &H82: MbrTypeName = "Linux swap"
    Case &H83: MbrTypeName = "Linux"
    Case &H96: MbrTypeName = "ISO 9660"
    Case &HAF: MbrTypeName = "Apple HFS"
    Case &HCD: MbrTypeName = "ISO 9660"
    Case &HEE: MbrTypeName = "GPT protective"
    Case &HEF: MbrTypeName = "EFI system"
    Case Else: MbrTypeName = "unknown"
  End Select
End Function

Private Function GptTypeName(ByVal Guid As String) As String
  Select Case Guid
    Case GUID_EFI_SYSTEM: GptTypeName = "EFI system"
    Case "E3C9E316-0B5C-4DB8-817D-F92DF00215AE": GptTypeName = "Microsoft reserved"
    Case "EBD0A0A2-B9E5-4433-87C0-68B6B72699C7": GptTypeName = "Basic data"
    Case "0FC63DAF-8483-4772-8E79-3D69D8477DE4": GptTypeName = "Linux file system"
    Case "21686148-6449-6E6F-744E-656564454649": GptTypeName = "BIOS boot"
    Case "48465300-0000-11AA-AA11-00306543ECAC": GptTypeName = "Apple HFS+"
    Case Else: GptTypeName = "unknown type"
  End Select
End Function

'--- Volume descriptors ---

Private Sub DescribeVolume(ByVal At As Currency, Info As STRUCT_INFO)
  Dim b() As Byte, joliet As Boolean, block As Long, i As Long, name As Variant, o As Variant
  If Not m_Reader.ReadBytes(At, ISO_SECTOR, b) Then Exit Sub
  Add Info, At, 1, "Type", (CStr(b(0)) & IIf(b(0) = 255, " (the last one)", ""))
  Add Info, (At + 1), 5, "Standard", ByteText(b, 1, 5)
  Add Info, (At + 6), 1, "Version", CStr(b(6))
  If ByteText(b, 1, 5) <> "CD001" Then Exit Sub
  If b(0) = 0 Then
    Add Info, (At + 7), 32, "Boot system", Printable(b, 7, 32)
    Add Info, (At + 39), 32, "Boot ID", Printable(b, 39, 32)
    If Left$(ByteText(b, 7, 32), 23) = "EL TORITO SPECIFICATION" Then
      Add Info, (At + 71), 4, "Boot catalog at", NumText(U32(b, 71))
      SetJump Info, (U32(b, 71) * ISO_SECTOR)
    End If
    Exit Sub
  End If
  If (b(0) <> 1) And (b(0) <> 2) Then Exit Sub
  joliet = ((b(0) = 2) And (b(88) = 37) And (b(89) = 47))
  block = U16(b, 128)
  If b(0) = 2 Then Add Info, (At + 7), 1, "Flags", HexN(b(7), 2)
  AddText Info, b, 8, 32, At, "System", joliet
  AddText Info, b, 40, 32, At, "Label", joliet
  AddBoth32 Info, b, 80, At, "Blocks", (NumText(U32(b, 80)) & " (" & SizeText(U32(b, 80) * block) & ")")
  If b(0) = 2 Then Add Info, (At + 88), 32, "Escape sequences", (Printable(b, 88, 32) & JolietLevel(b))
  AddBoth16 Info, b, 120, At, "Discs in the set"
  AddBoth16 Info, b, 124, At, "Number of this disc"
  AddBoth16 Info, b, 128, At, "Block size"
  AddBoth32 Info, b, 132, At, "Path table size", (NumText(U32(b, 132)) & " bytes")
  AddTable Info, b, 140, At, "Path table at", block
  AddTable Info, b, 144, At, "Its copy at", block
  AddTable Info, b, 148, At, "Big-endian one at", block
  AddTable Info, b, 152, At, "Its copy at", block
  AddBoth32 Info, b, 158, At, "Root folder at", BlockSector(U32(b, 158), block)
  SetJump Info, (U32(b, 158) * block)
  AddBoth32 Info, b, 166, At, "Root folder size", (NumText(U32(b, 166)) & " bytes")
  Add Info, (At + 174), 7, "Root folder date", ShortDate(b, 174)
  AddText Info, b, 190, 128, At, "Volume set", joliet
  AddText Info, b, 318, 128, At, "Publisher", joliet
  AddText Info, b, 446, 128, At, "Prepared by", joliet
  AddText Info, b, 574, 128, At, "Program", joliet
  AddText Info, b, 702, 37, At, "Copyright file", joliet
  AddText Info, b, 739, 37, At, "Abstract file", joliet
  AddText Info, b, 776, 37, At, "Bibliography file", joliet
  name = Array("Created", "Changed", "Expires", "Valid from")
  o = Array(813, 830, 847, 864)
  For i = 0 To 3
    Add Info, (At + o(i)), 17, name(i), LongDate(b, o(i))
  Next i
  Add Info, (At + 881), 1, "Structure version", CStr(b(881))
End Sub

Private Function JolietLevel(b() As Byte) As String
  Select Case ByteText(b, 88, 3)
    Case "%/@": JolietLevel = " (Joliet level 1)"
    Case "%/C": JolietLevel = " (Joliet level 2)"
    Case "%/E": JolietLevel = " (Joliet level 3)"
  End Select
End Function

Private Sub AddText(Info As STRUCT_INFO, b() As Byte, ByVal o As Long, ByVal n As Long, ByVal Base As Currency, ByVal Name As String, ByVal Wide As Boolean)
  Add Info, (Base + o), n, Name, IIf(Wide, TrimField(WideText(b, o, n)), Printable(b, o, n))
End Sub

'Where a path table is: low byte first in the first two, high byte first in the others.
Private Sub AddTable(Info As STRUCT_INFO, b() As Byte, ByVal o As Long, ByVal Base As Currency, ByVal Name As String, ByVal Block As Long)
  Dim v As Currency
  If o < 148 Then v = U32(b, o) Else v = GetB32(b, o)
  Add Info, (Base + o), 4, Name, IIf(v = 0, "none", BlockSector(v, Block))
  If v > 0 Then SetJump Info, (v * Block)
End Sub

'A logical block, nearly always the sector itself.
Private Function BlockSector(ByVal Number As Currency, ByVal Block As Long) As String
  BlockSector = NumText(Number)
  If Block <> ISO_SECTOR Then BlockSector = (BlockSector & " = sector " & NumText(Int((Number * Block) / ISO_SECTOR)))
End Function

'The block size of the ISO 9660 file system: that of the descriptor in sector 16.
Private Function BlockSize() As Long
  Dim b() As Byte
  BlockSize = ISO_SECTOR
  If Not m_Reader.ReadBytes((16@ * ISO_SECTOR), 132, b) Then Exit Function
  If (U16(b, 128) = 512) Or (U16(b, 128) = 1024) Then BlockSize = U16(b, 128)
End Function

'"2026-12-27 14:05:09 +01:00". The time zone is in quarters of an hour.
Private Function ZoneText(ByVal Quarters As Long) As String
  If Quarters > 127 Then Quarters = (Quarters - 256)
  ZoneText = (IIf(Quarters < 0, " -", " +") & Format$((Abs(Quarters) \ 4), "00") & ":" & Format$(((Abs(Quarters) Mod 4) * 15), "00"))
End Function

Private Function ShortDate(b() As Byte, ByVal o As Long) As String
  If (b(o + 1) = 0) And (b(o + 2) = 0) Then
    ShortDate = "not set"
  Else
    ShortDate = (CStr(1900 + b(o)) & "-" & Format$(b(o + 1), "00") & "-" & Format$(b(o + 2), "00") & " " & Format$(b(o + 3), "00") & ":" & Format$(b(o + 4), "00") & ":" & Format$(b(o + 5), "00") & ZoneText(b(o + 6)))
  End If
End Function

Private Function LongDate(b() As Byte, ByVal o As Long) As String
  Dim s As String
  s = Printable(b, o, 16)
  If (Len(Replace$(s, "0", "")) = 0) Or (Len(s) < 16) Then
    LongDate = "not set"
  Else
    LongDate = (Left$(s, 4) & "-" & Mid$(s, 5, 2) & "-" & Mid$(s, 7, 2) & " " & Mid$(s, 9, 2) & ":" & Mid$(s, 11, 2) & ":" & Mid$(s, 13, 2) & "." & Right$(s, 2) & ZoneText(b(o + 16)))
  End If
End Function

'--- Boot catalog ---

Private Sub DescribeCatalog(ByVal At As Currency, Info As STRUCT_INFO)
  Dim b() As Byte, i As Long, sum As Long, p As Long, last As Boolean, left2 As Long, platform As Long, more As Boolean
  If Not m_Reader.ReadBytes(At, ISO_SECTOR, b) Then Exit Sub
  Add Info, At, 1, "Header ID", HexN(b(0), 2)
  SetCheck Info, (b(0) = 1), "should be 01"
  Add Info, (At + 1), 1, "Platform", PlatformName(b(1))
  Add Info, (At + 4), 24, "Maker", Printable(b, 4, 24)
  For i = 0 To 30 Step 2
    sum = ((sum + U16(b, i)) And &HFFFF&)
  Next i
  Add Info, (At + 28), 2, "Checksum", HexN(U16(b, 28), 4)
  SetCheck Info, (sum = 0), ("should be " & HexN(((U16(b, 28) - sum) And &HFFFF&), 4))
  SetFix Info, ((U16(b, 28) - sum) And &HFFFF&), At, 32
  Add Info, (At + 30), 2, "Key", (HexN(b(30), 2) & " " & HexN(b(31), 2))
  SetCheck Info, ((b(30) = &H55) And (b(31) = &HAA)), "should be 55 AA"
  platform = b(1)
  AddCatalogEntry Info, b, 32, At, platform
  p = 64
  Do While (p <= (ISO_SECTOR - 32)) And (Not last)
    If (b(p) <> &H90) And (b(p) <> &H91) Then Exit Do
    last = (b(p) = &H91)
    platform = b(p + 1)
    left2 = U16(b, (p + 2))
    Add Info, (At + p), 1, "Section", (IIf(last, "Last, ", "More follow, ") & PlatformName(platform))
    Add Info, (At + p + 1), 1, "Platform", HexN(platform, 2)
    Add Info, (At + p + 2), 2, "Entries in it", CStr(left2)
    Add Info, (At + p + 4), 28, "Section ID", Printable(b, (p + 4), 28)
    p = (p + 32)
    Do While (left2 > 0) And (p <= (ISO_SECTOR - 32))
      If (b(p) = &H90) Or (b(p) = &H91) Then Exit Do
      AddCatalogEntry Info, b, p, At, platform
      more = ((b(p + 1) And 32) <> 0)
      p = (p + 32)
      Do While more And (p <= (ISO_SECTOR - 32))
        If b(p) <> &H44 Then Exit Do
        Add Info, (At + p), 32, "Extension", "selection criteria"
        more = ((b(p + 1) And 32) <> 0)
        p = (p + 32)
      Loop
      left2 = (left2 - 1)
    Loop
  Loop
End Sub

Private Sub AddCatalogEntry(Info As STRUCT_INFO, b() As Byte, ByVal p As Long, ByVal At As Currency, ByVal Platform As Long)
  Dim media As Variant, m As Long
  Add Info, (At + p), 1, (PlatformName(Platform) & " entry"), IIf(b(p) = &H88, "Bootable", IIf(b(p) = 0, "Not bootable", (HexN(b(p), 2) & " (unknown)")))
  media = Array("No emulation", "Floppy, 1.2 MB", "Floppy, 1.44 MB", "Floppy, 2.88 MB", "Hard disk")
  m = (b(p + 1) And 15)
  If m <= 4 Then Add Info, (At + p + 1), 1, "Starts as", media(m) Else Add Info, (At + p + 1), 1, "Starts as", (HexN(m, 1) & " (unknown)")
  Add Info, (At + p + 2), 2, "Load segment", IIf(U16(b, (p + 2)) = 0, "0 (7C0)", HexN(U16(b, (p + 2)), 1))
  Add Info, (At + p + 4), 1, "System type", HexN(b(p + 4), 2)
  Add Info, (At + p + 6), 2, "Sectors to load", (CStr(U16(b, (p + 6))) & " of 512 bytes")
  Add Info, (At + p + 8), 4, "Starts at sector", SectorText(U32(b, (p + 8)) * ISO_SECTOR)
  SetJump Info, (U32(b, (p + 8)) * ISO_SECTOR)
End Sub

'isolinux and GRUB read these to find the rest of themselves.
Private Sub DescribeInfoTable(Place As STRUCT_PLACE, Info As STRUCT_INFO)
  Dim b() As Byte, at As Currency, sum As Currency
  at = Place.Start
  If Not m_Reader.ReadBytes(at, 56, b) Then Exit Sub
  Info.Where = (PlatformName(m_Boot.Entries(Place.Index).Platform) & " boot image" & NodeNote(m_Boot.Entries(Place.Index).Node))
  Add Info, at, 4, "Volume descriptor at", NumText(U32(b, 0))
  SetJump Info, (U32(b, 0) * ISO_SECTOR)
  Add Info, (at + 4), 4, "This file at", NumText(U32(b, 4))
  SetCheck Info, (U32(b, 4) = m_Boot.Entries(Place.Index).Sector), ("should be " & NumText(m_Boot.Entries(Place.Index).Sector))
  Add Info, (at + 8), 4, "Its length", (NumText(U32(b, 8)) & " bytes")
  Add Info, (at + 12), 4, "Its checksum", HexN(L32(b, 12), 8)
  If InfoTableSum((at - 8), U32(b, 8), sum) Then
    SetCheck Info, (sum = U32(b, 12)), ("should be " & HexN(CLng(IIf(sum > 2147483647@, (sum - 4294967296@), sum)), 8))
    SetFix Info, sum, (at + 56), (U32(b, 8) - 64)
  End If
  Add Info, (at + 16), 40, "Reserved", ""
End Sub

'The sum of the 32-bit words after the table, for a boot image of Length bytes; the last word is filled up with zeros.
Private Function InfoTableSum(ByVal Start As Currency, ByVal Length As Currency, Sum As Currency) As Boolean
  Dim b() As Byte, i As Long, n As Long
  Sum = 0
  If (Length <= 64) Or (Length > MAX_INFO_BYTES) Or ((Start + Length) > m_Reader.Size) Then Exit Function
  n = (CLng(Length) - 64)
  If Not m_Reader.ReadBytes((Start + 64), n, b) Then Exit Function
  ReDim Preserve b(0 To ((((n + 3) \ 4) * 4) - 1))
  For i = 0 To (n - 1) Step 4
    Sum = (Sum + U32(b, i))
    If Sum >= 4294967296@ Then Sum = (Sum - 4294967296@)
  Next i
  InfoTableSum = True
End Function

'Where the header is that has the checksum of a GPT copy's entries.
Public Function StructGptHeader(ByVal Copy As Long) As Currency
  StructGptHeader = (m_Gpt(Copy).Header * LBA)
End Function

'Where the boot info table of a boot entry is, -1 = it has none.
Public Function StructInfoTable(ByVal Index As Long) As Currency
  StructInfoTable = -1
  If m_Boot.Entries(Index).InfoTable Then StructInfoTable = ((m_Boot.Entries(Index).Sector * ISO_SECTOR) + 8)
End Function

Public Function StructBootCount() As Long
  StructBootCount = m_Boot.EntryCount
End Function

Private Function NodeNote(ByVal Node As Long) As String
  If Node >= 0 Then NodeNote = (", " & m_Image.NodePath(Node))
End Function

Private Sub DescribeBootImage(Place As STRUCT_PLACE, Info As STRUCT_INFO)
  Info.Where = "It is in no file: only the boot catalog says where it is."
  Add Info, -1, 0, "Starts at sector", NumText(Int(Place.Start / ISO_SECTOR))
  SetJump Info, Place.Start
  Add Info, -1, 0, "Length", SizeText(Place.Length)
End Sub

Private Sub DescribeFile(ByVal Node As Long, ByVal Pos As Currency, Info As STRUCT_INFO)
  Dim start As Currency, offset As Currency, length As Currency, i As Long
  If m_Image.NodeHolding(Pos, start, offset, length) < 0 Then Exit Sub
  Info.Title = "File data"
  Info.Where = m_Image.NodePath(Node)
  Add Info, -1, 0, "Byte in the file", ("0x" & HexText(offset) & " (" & NumText(offset) & ")")
  Add Info, -1, 0, "Size of the file", (NumText(m_Image.NodeSize(Node)) & " bytes")
  Add Info, -1, 0, IIf((offset - (Pos - start)) = 0, "Starts at sector", "This piece at sector"), NumText(Int(start / m_Sector))
  SetJump Info, start
  For i = 0 To (m_Boot.EntryCount - 1)
    If InRange(Pos, (m_Boot.Entries(i).Sector * ISO_SECTOR), m_Boot.Entries(i).Length) Then Add Info, -1, 0, "Also", ("the " & PlatformName(m_Boot.Entries(i).Platform) & " boot image")
  Next i
End Sub

'--- Path tables and folder records ---

Private Sub DescribePathTable(ByVal Table As Long, ByVal Pos As Currency, Info As STRUCT_INFO)
  Dim b() As Byte, n As Long, p As Long, size As Long, number As Long, at As Currency, block As Currency, parent As Long, bs As Long
  With m_Tables(Table)
    If .Length > 16777216 Then Exit Sub
    n = CLng(.Length)
    If Not m_Reader.ReadBytes(.Start, n, b) Then Exit Sub
    Do While (p + 8) <= n
      number = (number + 1)
      If b(p) = 0 Then Exit Do
      size = (8 + b(p) + (b(p) And 1))
      If (Pos < (.Start + p + size)) Or ((p + size) >= n) Then Exit Do
      p = (p + size)
    Loop
    If (p + 8 + b(p)) > n Then
      Info.Where = "The table is damaged from here on."
      Exit Sub
    End If
    at = (.Start + p)
    If .Big Then
      block = GetB32(b, (p + 2))
      parent = ((b(p + 6) * 256&) + b(p + 7))
    Else
      block = U32(b, (p + 2))
      parent = U16(b, (p + 6))
    End If
    bs = BlockSize()
    Info.Where = ("Record " & NumText(number))
    Info.Start = at
    Info.Length = size
    Add Info, at, 1, "Length of the name", CStr(b(p))
    Add Info, (at + 1), 1, "Extra attributes", CStr(b(p + 1))
    Add Info, (at + 2), 4, "Folder at", BlockSector(block, bs)
    SetJump Info, (block * bs)
    Add Info, (at + 6), 2, "Its parent", ("record " & CStr(parent))
    If (b(p) = 1) And (b(p + 8) = 0) Then
      Add Info, (at + 8), 1, "Name", "(root)"
    ElseIf .Joliet Then
      Add Info, (at + 8), b(p), "Name", WideText(b, (p + 8), b(p))
    Else
      Add Info, (at + 8), b(p), "Name", OemText(ByteText(b, (p + 8), b(p)))
    End If
  End With
End Sub

'The folder record that holds a byte. No record crosses a sector.
Private Sub DescribeRecord(Place As STRUCT_PLACE, ByVal Pos As Currency, Info As STRUCT_INFO)
  Dim b() As Byte, base As Currency, at As Currency, p As Long, o As Long, n As Long, name As String, joliet As Boolean, bs As Long, flags As String
  base = (Int(Pos / ISO_SECTOR) * ISO_SECTOR)
  If Not m_Reader.ReadBytes(base, ISO_SECTOR, b) Then Exit Sub
  o = CLng(Pos - base)
  Info.Where = Info.Title
  If Place.Index >= 0 Then joliet = m_Folders(Place.Index).Joliet Else joliet = (m_Image.Tree = itJoliet)
  Do While p < ISO_SECTOR
    n = b(p)
    If (n < 34) Or ((p + n) > ISO_SECTOR) Then
      Info.Title = IIf(n = 0, "Free space after the records", "Damaged folder record")
      Info.Start = (base + p)
      Info.Length = (ISO_SECTOR - p)
      Exit Sub
    End If
    If o < (p + n) Then Exit Do
    p = (p + n)
  Loop
  at = (base + p)
  bs = BlockSize()
  Info.Start = at
  Info.Length = n
  If (b(p + 32) = 1) And (b(p + 33) <= 1) Then
    name = IIf(b(p + 33) = 0, "this folder", "the folder above")
  ElseIf joliet Then
    name = WideText(b, (p + 33), b(p + 32))
  Else
    name = OemText(ByteText(b, (p + 33), b(p + 32)))
  End If
  Info.Title = ("Folder record: " & name)
  Add Info, at, 1, "Length", CStr(n)
  Add Info, (at + 1), 1, "Extra attributes", CStr(b(p + 1))
  AddBoth32 Info, b, (p + 2), base, "Data at sector", BlockSector(U32(b, (p + 2)), bs)
  SetJump Info, (U32(b, (p + 2)) * bs)
  AddBoth32 Info, b, (p + 10), base, "Size", (NumText(U32(b, (p + 10))) & " bytes")
  Add Info, (at + 18), 7, "Date", ShortDate(b, (p + 18))
  flags = IIf((b(p + 25) And 2) <> 0, "folder", "file")
  If (b(p + 25) And 1) <> 0 Then flags = (flags & ", hidden")
  If (b(p + 25) And 4) <> 0 Then flags = (flags & ", associated")
  If (b(p + 25) And 128) <> 0 Then flags = (flags & ", more parts follow")
  Add Info, (at + 25), 1, "Flags", (HexN(b(p + 25), 2) & " (" & flags & ")")
  Add Info, (at + 26), 1, "Interleave unit", CStr(b(p + 26))
  Add Info, (at + 27), 1, "Interleave gap", CStr(b(p + 27))
  AddBoth16 Info, b, (p + 28), base, "On disc number"
  Add Info, (at + 32), 1, "Length of the name", CStr(b(p + 32))
  If (33 + b(p + 32)) > n Then Exit Sub
  Add Info, (at + 33), b(p + 32), "Name", name
  o = (p + 33 + b(p + 32))
  If (b(p + 32) And 1) = 0 Then o = (o + 1)
  AddSystemUse Info, b, o, (p + n), base
End Sub

'What follows the name: the entries of Rock Ridge and its like, else bytes of the program that wrote the image.
Private Sub AddSystemUse(Info As STRUCT_INFO, b() As Byte, ByVal o As Long, ByVal Finish As Long, ByVal Base As Currency)
  Dim id As String, n As Long, v As String, jump As Currency
  Do While (o + 4) <= Finish
    n = b(o + 2)
    If (b(o) < 65) Or (b(o) > 90) Or (b(o + 1) < 65) Or (b(o + 1) > 90) Or (n < 4) Or ((o + n) > Finish) Then Exit Do
    id = ByteText(b, o, 2)
    v = (CStr(n) & " bytes")
    jump = -1
    Select Case id
      Case "NM"
        If n > 5 Then v = Utf8Text(ByteText(b, (o + 5), (n - 5)))
        id = "NM name"
      Case "PX"
        If n >= 12 Then v = Oct$(L32(b, (o + 4)))
        id = "PX mode (octal)"
      Case "CE"
        If n >= 28 Then
          v = ("sector " & NumText(U32(b, (o + 4))) & ", byte " & HexN(L32(b, (o + 12)), 3) & ", " & NumText(U32(b, (o + 20))) & " bytes")
          jump = ((U32(b, (o + 4)) * ISO_SECTOR) + U32(b, (o + 12)))
        End If
        id = "CE more entries at"
      Case "CL", "PL"
        If n >= 12 Then
          v = NumText(U32(b, (o + 4)))
          jump = (U32(b, (o + 4)) * ISO_SECTOR)
        End If
        id = IIf(id = "CL", "CL moved to sector", "PL its folder at sector")
      Case "TF"
        id = "TF dates"
      Case "SL"
        id = "SL link target"
      Case "SP"
        id = "SP start of the entries"
      Case "ER"
        id = "ER extension"
      Case "RR"
        id = "RR Rock Ridge"
      Case "RE"
        id = "RE moved here"
    End Select
    Add Info, (Base + o), n, id, v
    If jump >= 0 Then SetJump Info, jump
    o = (o + n)
  Loop
  If o < Finish Then Add Info, (Base + o), (Finish - o), "Other bytes", CStr(Finish - o)
End Sub

'The areas of several files may follow one another; they are shown as one list.
Private Sub DescribeMore(ByVal At As Currency, Info As STRUCT_INFO)
  Dim b() As Byte, i As Long
  If Not m_Reader.ReadBytes(At, ISO_SECTOR, b) Then Exit Sub
  Do While (i + 4) <= ISO_SECTOR
    If (b(i) < 65) Or (b(i) > 90) Or (b(i + 2) < 4) Then Exit Do
    i = (i + b(i + 2))
  Loop
  If i > ISO_SECTOR Then i = ISO_SECTOR
  AddSystemUse Info, b, 0, i, At
End Sub

'--- UDF ---

Private Sub AddTag(Info As STRUCT_INFO, b() As Byte, ByVal p As Long, ByVal Finish As Long, ByVal At As Currency)
  Dim i As Long, s As Long, n As Long, crc As Long
  Add Info, At, 2, "Tag", CStr(U16(b, p))
  Add Info, (At + 2), 2, "Tag version", CStr(U16(b, (p + 2)))
  For i = 0 To 15
    If i <> 4 Then s = (s + b(p + i))
  Next i
  Add Info, (At + 4), 1, "Tag checksum", HexN(b(p + 4), 2)
  SetCheck Info, ((s And 255) = b(p + 4)), ("should be " & HexN((s And 255), 2))
  SetFix Info, (s And 255), At, 16
  Add Info, (At + 6), 2, "Tag serial number", CStr(U16(b, (p + 6)))
  n = U16(b, (p + 10))
  Add Info, (At + 8), 2, "CRC", HexN(U16(b, (p + 8)), 4)
  If (p + 16 + n) <= Finish Then
    crc = Crc16(b, (p + 16), n)
    SetCheck Info, (crc = U16(b, (p + 8))), ("should be " & HexN(crc, 4))
    SetFix Info, crc, (At + 10), (n + 6)
  Else
    SetCheck Info, False, "covers more than there is"
  End If
  Add Info, (At + 10), 2, "Bytes under the CRC", CStr(n)
  Add Info, (At + 12), 4, "Tag location", NumText(U32(b, (p + 12)))
End Sub

'A block of a partition as a sector: "11 of partition 0 = sector 268".
Private Function UdfBlockText(ByVal Block As Currency, ByVal Part As Long, Pos As Currency) As String
  Dim room As Currency, i As Long
  Pos = MapBlock(m_Maps, Part, Block, room)
  UdfBlockText = (NumText(Block) & " of partition " & CStr(Part))
  If Pos < 0 Then Exit Function
  UdfBlockText = (NumText(Block) & " = sector " & NumText(Int(Pos / ISO_SECTOR)))
  i = m_Image.NodeOfEntry(Pos)
  If i > 0 Then UdfBlockText = (UdfBlockText & " (" & m_Image.NodeName(i) & ")")
End Function

'A long allocation descriptor: length, block, partition.
Private Sub AddLongAd(Info As STRUCT_INFO, b() As Byte, ByVal o As Long, ByVal At As Currency, ByVal Name As String)
  Dim pos As Currency
  If U32(b, o) = 0 Then
    Add Info, (At + o), 16, Name, "none"
  Else
    Add Info, (At + o + 4), 6, (Name & " at"), UdfBlockText(U32(b, (o + 4)), U16(b, (o + 8)), pos)
    SetJump Info, pos
    Add Info, (At + o), 4, (Name & " length"), (NumText(ExtentLength(b, o)) & " bytes")
  End If
End Sub

Private Function ExtentLength(b() As Byte, ByVal o As Long) As Currency
  ExtentLength = (U32(b, o) - (Int(U32(b, o) / 1073741824@) * 1073741824@))
End Function

Private Sub AddUdfText(Info As STRUCT_INFO, b() As Byte, ByVal o As Long, ByVal n As Long, ByVal At As Currency, ByVal Name As String)
  Add Info, (At + o), n, Name, DString(b, o, n)
End Sub

'An identifier with a name of 23 letters (a program, a standard).
Private Sub AddRegId(Info As STRUCT_INFO, b() As Byte, ByVal o As Long, ByVal At As Currency, ByVal Name As String)
  Add Info, (At + o), 32, Name, Printable(b, (o + 1), 23)
End Sub

'An extent of the image itself: length, then sector.
Private Sub AddExtentAd(Info As STRUCT_INFO, b() As Byte, ByVal o As Long, ByVal At As Currency, ByVal Name As String)
  Add Info, (At + o + 4), 4, (Name & " at sector"), NumText(U32(b, (o + 4)))
  If U32(b, o) > 0 Then SetJump Info, (U32(b, (o + 4)) * ISO_SECTOR)
  Add Info, (At + o), 4, (Name & " length"), (NumText(U32(b, o)) & " bytes")
End Sub

Private Function StampText(b() As Byte, ByVal o As Long) As String
  Dim z As Long
  If (U16(b, (o + 2)) = 0) And (b(o + 4) = 0) Then
    StampText = "not set"
    Exit Function
  End If
  StampText = (Format$(U16(b, (o + 2)), "0000") & "-" & Format$(b(o + 4), "00") & "-" & Format$(b(o + 5), "00") & " " & Format$(b(o + 6), "00") & ":" & Format$(b(o + 7), "00") & ":" & Format$(b(o + 8), "00"))
  z = (U16(b, o) And &HFFF&)
  If z > 2047 Then z = (z - 4096)
  If z <> -2047 Then StampText = (StampText & IIf(z < 0, " -", " +") & Format$((Abs(z) \ 60), "00") & ":" & Format$((Abs(z) Mod 60), "00"))
End Function

Private Sub AddStamp(Info As STRUCT_INFO, b() As Byte, ByVal o As Long, ByVal At As Currency, ByVal Name As String)
  Add Info, (At + o), 12, Name, StampText(b, o)
End Sub

Private Function VersionText(ByVal v As Long) As String
  VersionText = (Hex$(v \ 256) & "." & HexN((v And 255), 2))
End Function

Private Sub DescribeUdf(ByVal At As Currency, Info As STRUCT_INFO)
  Dim b() As Byte, p As Long, i As Long, n As Long, k As Long
  If Not m_Reader.ReadBytes(At, ISO_SECTOR, b) Then Exit Sub
  AddTag Info, b, 0, ISO_SECTOR, At
  Select Case U16(b, 0)
    Case 1
      Add Info, (At + 16), 4, "Sequence number", NumText(U32(b, 16))
      Add Info, (At + 20), 4, "Descriptor number", NumText(U32(b, 20))
      AddUdfText Info, b, 24, 32, At, "Volume"
      Add Info, (At + 56), 2, "Number of this disc", CStr(U16(b, 56))
      Add Info, (At + 58), 2, "Discs in the set", CStr(U16(b, 58))
      Add Info, (At + 60), 2, "Interchange level", CStr(U16(b, 60))
      Add Info, (At + 62), 2, "Highest level", CStr(U16(b, 62))
      AddUdfText Info, b, 72, 128, At, "Volume set"
      AddRegId Info, b, 344, At, "Application"
      AddStamp Info, b, 376, At, "Recorded"
      AddRegId Info, b, 388, At, "Written by"
      Add Info, (At + 488), 2, "Flags", HexN(U16(b, 488), 4)
    Case 2
      AddExtentAd Info, b, 16, At, "Descriptors"
      AddExtentAd Info, b, 24, At, "Their copy"
    Case 3
      Add Info, (At + 16), 4, "Sequence number", NumText(U32(b, 16))
      AddExtentAd Info, b, 20, At, "More descriptors"
    Case 4
      Add Info, (At + 16), 4, "Sequence number", NumText(U32(b, 16))
      AddRegId Info, b, 20, At, "Identifier"
      AddUdfText Info, b, 116, 128, At, "Label"
      AddUdfText Info, b, 244, 36, At, "Owner"
      AddUdfText Info, b, 280, 36, At, "Organization"
      AddUdfText Info, b, 316, 36, At, "Contact"
      AddRegId Info, b, 352, At, "Written by"
    Case 5
      Add Info, (At + 16), 4, "Sequence number", NumText(U32(b, 16))
      Add Info, (At + 20), 2, "Flags", (HexN(U16(b, 20), 4) & IIf((b(20) And 1) <> 0, " (space is allocated)", ""))
      Add Info, (At + 22), 2, "Partition number", CStr(U16(b, 22))
      AddRegId Info, b, 24, At, "Contents"
      Add Info, (At + 184), 4, "Access", AccessText(U32(b, 184))
      Add Info, (At + 188), 4, "Starts at sector", NumText(U32(b, 188))
      SetJump Info, (U32(b, 188) * ISO_SECTOR)
      Add Info, (At + 192), 4, "Sectors", (NumText(U32(b, 192)) & " (" & SizeText(U32(b, 192) * ISO_SECTOR) & ")")
      AddRegId Info, b, 196, At, "Written by"
    Case 6
      Add Info, (At + 16), 4, "Sequence number", NumText(U32(b, 16))
      AddUdfText Info, b, 84, 128, At, "Label"
      Add Info, (At + 212), 4, "Block size", NumText(U32(b, 212))
      Add Info, (At + 216), 32, "Domain", (Printable(b, 217, 23) & " " & VersionText(U16(b, 240)))
      AddLongAd Info, b, 248, At, "File set"
      Add Info, (At + 264), 4, "Bytes of the maps", NumText(U32(b, 264))
      Add Info, (At + 268), 4, "Partition maps", NumText(U32(b, 268))
      AddRegId Info, b, 272, At, "Written by"
      AddExtentAd Info, b, 432, At, "Integrity"
      p = 440
      Do While (i < U32(b, 268)) And ((p + 6) <= ISO_SECTOR)
        n = b(p + 1)
        If (n < 6) Or ((p + n) > ISO_SECTOR) Then Exit Do
        If b(p) = 1 Then
          Add Info, (At + p), n, ("Map " & CStr(i)), ("partition number " & CStr(U16(b, (p + 4))))
        Else
          Add Info, (At + p), n, ("Map " & CStr(i)), ("type " & CStr(b(p)) & " " & IIf(n >= 28, Printable(b, (p + 5), 23), ""))
        End If
        p = (p + n)
        i = (i + 1)
      Loop
    Case 7
      Add Info, (At + 16), 4, "Sequence number", NumText(U32(b, 16))
      Add Info, (At + 20), 4, "Free extents", NumText(U32(b, 20))
    Case 9
      AddStamp Info, b, 16, At, "Recorded"
      Add Info, (At + 28), 4, "State", IIf(U32(b, 28) = 0, "0 (open)", IIf(U32(b, 28) = 1, "1 (closed)", NumText(U32(b, 28))))
      Add Info, (At + 40), 8, "Next unique ID", Number64(b, 40)
      Add Info, (At + 72), 4, "Partitions", NumText(U32(b, 72))
      Add Info, (At + 76), 4, "Bytes of program use", NumText(U32(b, 76))
      If U32(b, 72) > 16 Then Exit Sub
      n = CLng(U32(b, 72))
      For i = 0 To (n - 1)
        Add Info, (At + 80 + (i * 4)), 4, ("Partition " & CStr(i) & " free"), IIf(U32(b, (80 + (i * 4))) = 4294967295@, "not known", NumText(U32(b, (80 + (i * 4)))))
        Add Info, (At + 80 + ((n + i) * 4)), 4, ("Partition " & CStr(i) & " sectors"), NumText(U32(b, (80 + ((n + i) * 4))))
      Next i
      p = (80 + (n * 8))
      If U32(b, 76) < 46 Then Exit Sub
      AddRegId Info, b, p, At, "Written by"
      Add Info, (At + p + 32), 4, "Files", NumText(U32(b, (p + 32)))
      Add Info, (At + p + 36), 4, "Folders", NumText(U32(b, (p + 36)))
      Add Info, (At + p + 40), 2, "UDF to read it", VersionText(U16(b, (p + 40)))
      Add Info, (At + p + 42), 2, "UDF to write it", VersionText(U16(b, (p + 42)))
      Add Info, (At + p + 44), 2, "Highest UDF used", VersionText(U16(b, (p + 44)))
    Case 256
      AddStamp Info, b, 16, At, "Recorded"
      Add Info, (At + 28), 2, "Interchange level", CStr(U16(b, 28))
      Add Info, (At + 40), 4, "File set number", NumText(U32(b, 40))
      AddUdfText Info, b, 112, 128, At, "Label"
      AddUdfText Info, b, 304, 32, At, "File set"
      AddUdfText Info, b, 336, 32, At, "Copyright file"
      AddUdfText Info, b, 368, 32, At, "Abstract file"
      AddLongAd Info, b, 400, At, "Root folder"
      Add Info, (At + 416), 32, "Domain", (Printable(b, 417, 23) & " " & VersionText(U16(b, 440)))
      AddLongAd Info, b, 448, At, "Next file set"
      AddLongAd Info, b, 464, At, "System streams"
    Case 258
      Add Info, (At + 16), 4, "Previous one at", NumText(U32(b, 16))
      Add Info, (At + 20), 4, "Bytes of extents", NumText(U32(b, 20))
    Case 261, 266
      DescribeFileEntry b, At, Info
  End Select
End Sub

Private Function AccessText(ByVal v As Currency) As String
  Select Case v
    Case 1: AccessText = "1 (read only)"
    Case 2: AccessText = "2 (write once)"
    Case 3: AccessText = "3 (rewritable)"
    Case 4: AccessText = "4 (overwritable)"
    Case Else: AccessText = NumText(v)
  End Select
End Function

Private Function Number64(b() As Byte, ByVal o As Long) As String
  If U64(b, o) < 0 Then Number64 = ("0x" & HexRev(b, o, 8)) Else Number64 = NumText(U64(b, o))
End Function

Private Sub DescribeFileEntry(b() As Byte, ByVal At As Currency, Info As STRUCT_INFO)
  Dim x As Long, ea As Currency, ad As Currency, p As Long, kind As Long, i As Long, n As Long, pos As Currency, size As Long, part As Long, s As String
  i = m_Image.NodeOfEntry(At)
  If i >= 0 Then Info.Where = m_Image.NodePath(i)
  If i >= 0 Then Info.Title = UdfName(U16(b, 0))
  Add Info, (At + 20), 2, "Strategy", CStr(U16(b, 20))
  Add Info, (At + 27), 1, "File type", FileTypeText(b(27))
  kind = (U16(b, 34) And 7)
  Add Info, (At + 34), 2, "Flags", (HexN(U16(b, 34), 4) & " (" & Choose((kind + 1), "short extents", "long extents", "extended extents", "data in the entry", "unknown", "unknown", "unknown", "unknown") & ")")
  Add Info, (At + 36), 4, "Owner", IdText(U32(b, 36))
  Add Info, (At + 40), 4, "Group", IdText(U32(b, 40))
  Add Info, (At + 44), 4, "Permissions", HexN(L32(b, 44), 8)
  Add Info, (At + 48), 2, "Links to it", CStr(U16(b, 48))
  Add Info, (At + 56), 8, "Size", (Number64(b, 56) & " bytes")
  If U16(b, 0) = 266 Then x = 8
  If x > 0 Then Add Info, (At + 64), 8, "Size with streams", (Number64(b, 64) & " bytes")
  Add Info, (At + 64 + x), 8, "Sectors", Number64(b, (64 + x))
  AddStamp Info, b, (72 + x), At, "Last opened"
  AddStamp Info, b, (84 + x), At, "Changed"
  If x > 0 Then
    AddStamp Info, b, 104, At, "Created"
    AddStamp Info, b, 116, At, "Attributes changed"
    AddLongAd Info, b, 152, At, "Streams"
    AddRegId Info, b, 168, At, "Written by"
    p = 200
  Else
    AddStamp Info, b, 96, At, "Attributes changed"
    AddRegId Info, b, 128, At, "Written by"
    p = 160
  End If
  Add Info, (At + p), 8, "Unique ID", Number64(b, p)
  ea = U32(b, (p + 8))
  ad = U32(b, (p + 12))
  Add Info, (At + p + 8), 4, "Bytes of attributes", NumText(ea)
  Add Info, (At + p + 12), 4, "Bytes of extents", NumText(ad)
  If (p + 16 + ea + ad) > ISO_SECTOR Then
    SetCheck Info, False, "more than the sector has"
    Exit Sub
  End If
  p = (p + 16)
  If ea > 0 Then Add Info, (At + p), CLng(ea), "Attributes", (NumText(ea) & " bytes")
  p = (p + CLng(ea))
  If kind = 3 Then
    If ad > 0 Then Add Info, (At + p), CLng(ad), "Data", (NumText(ad) & " bytes")
    Exit Sub
  End If
  If kind > 1 Then Exit Sub
  size = IIf(kind = 0, 8, 16)
  n = (CLng(ad) \ size)
  'A short extent is in the partition the entry itself is in.
  For i = 0 To (m_Maps.Count - 1)
    If MapBlock(m_Maps, i, U32(b, 12), pos) = At Then part = i
  Next i
  For i = 0 To (n - 1)
    If i = MAX_LISTED Then
      Add Info, (At + p), ((n - i) * size), "More extents", CStr(n - i)
      Exit For
    End If
    If U32(b, p) = 0 Then Exit For
    If kind = 1 Then part = U16(b, (p + 8))
    s = UdfBlockText(U32(b, (p + 4)), part, pos)
    If U32(b, p) >= 3221225472@ Then
      s = ("more extents at " & s)
    ElseIf U32(b, p) >= 1073741824@ Then
      s = "nothing recorded"
      pos = -1
    End If
    Add Info, (At + p), size, ("Extent " & CStr(i + 1)), (s & ", " & NumText(ExtentLength(b, p)) & " bytes")
    SetJump Info, pos
    p = (p + size)
  Next i
End Sub

Private Function IdText(ByVal v As Currency) As String
  If v = 4294967295@ Then IdText = "not set" Else IdText = NumText(v)
End Function

Private Function FileTypeText(ByVal t As Long) As String
  Select Case t
    Case 4: FileTypeText = "4 (folder)"
    Case 5: FileTypeText = "5 (file)"
    Case 6, 7: FileTypeText = (CStr(t) & " (device)")
    Case 12: FileTypeText = "12 (link)"
    Case 13: FileTypeText = "13 (stream folder)"
    Case 250: FileTypeText = "250 (metadata file)"
    Case 251: FileTypeText = "251 (metadata copy)"
    Case Else: FileTypeText = CStr(t)
  End Select
End Function

'The record of a UDF folder that holds a byte. Records cross sectors, and a folder may lie in several pieces.
Private Sub DescribeUdfRecord(ByVal Node As Long, ByVal Pos As Currency, Info As STRUCT_INFO)
  Dim b() As Byte, n As Long, start As Currency, offset As Currency, p As Long, size As Long, total As Long, name As String, flags As String, i As Long, first As Long, length As Currency
  Info.Where = Info.Title
  Info.Title = "UDF folder record"
  If m_Image.NodeHolding(Pos, start, offset, length) < 0 Then Exit Sub
  n = ReadFolder(Node, b)
  Do While (p + 38) <= n
    total = (38 + U16(b, (p + 36)) + b(p + 19))
    size = (((total + 3) \ 4) * 4)
    If (U16(b, p) <> 257) Or ((p + total) > n) Then Exit Do
    If offset < (p + size) Then
      name = UdfText(b, (p + 38 + U16(b, (p + 36))), b(p + 19))
      If (b(p + 18) And 8) <> 0 Then name = "the folder above"
      Info.Title = ("UDF folder record: " & name)
      Info.Start = FolderPos(Node, p)
      Info.Length = size
      first = Info.FieldCount
      'The fields' places are first counted in the folder's bytes.
      AddTag Info, b, p, n, p
      Add Info, (p + 16), 2, "Version", CStr(U16(b, (p + 16)))
      flags = IIf((b(p + 18) And 2) <> 0, "folder", "file")
      If (b(p + 18) And 1) <> 0 Then flags = (flags & ", hidden")
      If (b(p + 18) And 4) <> 0 Then flags = (flags & ", deleted")
      If (b(p + 18) And 8) <> 0 Then flags = (flags & ", the folder above")
      Add Info, (p + 18), 1, "Flags", (HexN(b(p + 18), 2) & " (" & flags & ")")
      Add Info, (p + 19), 1, "Length of the name", CStr(b(p + 19))
      AddLongAd Info, b, (p + 20), 0, "File entry"
      Add Info, (p + 36), 2, "Bytes of program use", CStr(U16(b, (p + 36)))
      If b(p + 19) > 0 Then Add Info, (p + 38 + U16(b, (p + 36))), b(p + 19), "Name", name
      For i = first To (Info.FieldCount - 1)
        With Info.Fields(i)
          .Pos = FolderPos(Node, .Pos)
          If .Pos >= 0 Then .Offset = CLng(.Pos - (Int(.Pos / ISO_SECTOR) * ISO_SECTOR))
          'A record that lies in two pieces: its checksums are looked at after every change.
          If FolderPos(Node, ((p + size) - 1)) = ((Info.Start + size) - 1) Then .CoverStart = FolderPos(Node, .CoverStart) Else .CoverStart = -1
        End With
      Next i
      Exit Sub
    End If
    p = (p + size)
  Loop
  Info.Title = "Damaged UDF folder"
End Sub

'All bytes of a folder of the image's tree, as the reader gives them.
Private Function ReadFolder(ByVal Node As Long, b() As Byte) As Long
  Dim nd As ISO_NODE, x As ISO_EXTENT, i As Long, k As Long, n As Currency, done As Long, t() As Byte
  m_Image.GetNode Node, nd
  For i = nd.FirstExtent To ((nd.FirstExtent + nd.ExtentCount) - 1)
    m_Image.GetExtent i, x
    n = (n + x.Length)
  Next i
  If (n = 0) Or (n > 67108864@) Then Exit Function
  ReDim b(0 To (CLng(n) - 1))
  For i = nd.FirstExtent To ((nd.FirstExtent + nd.ExtentCount) - 1)
    m_Image.GetExtent i, x
    If x.Pos >= 0 Then
      If Not m_Reader.ReadBytes(x.Pos, CLng(x.Length), t) Then Exit Function
      For k = 0 To (CLng(x.Length) - 1)
        b(done + k) = t(k)
      Next k
    End If
    done = (done + CLng(x.Length))
  Next i
  ReadFolder = CLng(n)
End Function

'Where a byte of a folder lies in the image, or -1.
Private Function FolderPos(ByVal Node As Long, ByVal Offset As Currency) As Currency
  Dim nd As ISO_NODE, x As ISO_EXTENT, i As Long
  FolderPos = -1
  m_Image.GetNode Node, nd
  For i = nd.FirstExtent To ((nd.FirstExtent + nd.ExtentCount) - 1)
    m_Image.GetExtent i, x
    If Offset < x.Length Then
      If x.Pos >= 0 Then FolderPos = (x.Pos + Offset)
      Exit Function
    End If
    Offset = (Offset - x.Length)
  Next i
End Function

'--- Bytes as text ---

Private Function HexN(ByVal v As Long, ByVal Digits As Long) As String
  HexN = Hex$(v)
  If Len(HexN) < Digits Then HexN = (String$((Digits - Len(HexN)), "0") & HexN)
End Function

'n bytes as one number, the last byte first.
Private Function HexRev(b() As Byte, ByVal o As Long, ByVal n As Long) As String
  Dim i As Long
  For i = (n - 1) To 0 Step -1
    HexRev = (HexRev & HexN(b(o + i), 2))
  Next i
End Function

'A text field without what fills it up; a dot for what cannot be shown.
Private Function Printable(b() As Byte, ByVal o As Long, ByVal n As Long) As String
  Dim s As String, i As Long, c As Long
  s = TrimField(ByteText(b, o, n))
  For i = 1 To Len(s)
    c = AscW(Mid$(s, i, 1))
    If (c < 32) Or ((c > 126) And (c < 160)) Then Mid$(s, i, 1) = "."
  Next i
  Printable = s
End Function
