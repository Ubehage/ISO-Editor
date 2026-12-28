Attribute VB_Name = "modSaveIso"
Option Explicit

'Writes ISO 9660, Joliet and Rock Ridge from the plan of modSave (WORKPLAN T2.2): the volume descriptors, the path
'tables and the folders' records. Descriptors are the old ones with the changed fields set, so names, dates and
'whatever else a disc says about itself stay. (GRUB finds a disc by the date in its first descriptor.)
'A folder is built twice by the same code: once to measure it, once to write it.

Private Const MAX_RECORD As Long = 254
Private Const MAX_EXTENT As Currency = 4294965248@     'the most one record can hold in whole sectors
Private Const CE_BYTES As Long = 28

Private Const DK_KEEP As Long = 0
Private Const DK_PRIMARY As Long = 1
Private Const DK_JOLIET As Long = 2
Private Const DK_ENHANCED As Long = 3
Private Const DK_BOOT As Long = 4

Private Type DESCRIPTOR
  Kind As Long
  B() As Byte
End Type

Private m_Desc() As DESCRIPTOR
Private m_DescCount As Long
Private m_LongPx As Boolean        'the newer form of Rock Ridge: PX with a serial number
Private m_Dir() As Byte            'the records of the folder that is built
Private m_DirBytes As Long
Private m_More() As Byte           'its Rock Ridge entries that do not fit in the records
Private m_MoreBytes As Long
Private m_MoreSector As Long
Private m_Parts() As String        'the entries of one record
Private m_PartCount As Long

'--- Volume descriptors ---

Private Sub AddDescriptor(ByVal Kind As Long, b() As Byte)
  ReDim Preserve m_Desc(0 To m_DescCount)
  m_Desc(m_DescCount).Kind = Kind
  m_Desc(m_DescCount).B = b
  m_DescCount = (m_DescCount + 1)
End Sub

'The boot record: the descriptor that says where the catalog is. A BIOS reads it from sector 17 and nowhere else.
Private Sub AddBootRecord()
  Dim b() As Byte, i As Long
  For i = 0 To (m_DescCount - 1)
    If m_Desc(i).Kind = DK_BOOT Then Exit Sub
  Next i
  ReDim b(0 To (ISO_SECTOR - 1))
  PutBytes b, 1, "CD001"
  b(6) = 1
  PutBytes b, 7, "EL TORITO SPECIFICATION"
  AddDescriptor DK_BOOT, b
  For i = (m_DescCount - 1) To 2 Step -1
    m_Desc(i) = m_Desc(i - 1)
  Next i
  m_Desc(1).Kind = DK_BOOT
  m_Desc(1).B = b
End Sub

'Takes over the old descriptors. Returns the first sector after them and UDF's marks.
Public Function PlanDescriptors() As Long
  Dim b() As Byte, i As Long, root As Currency, havePrimary As Boolean, haveJoliet As Boolean, e As String
  m_DescCount = 0
  Erase m_Desc
  If SaveTrees(TREE_ISO).Used Or SaveTrees(TREE_JOLIET).Used Then
    For i = 16 To 127
      If Not SaveImages(0).ReadBytes((CCur(i) * ISO_SECTOR), ISO_SECTOR, b) Then Exit For
      If ByteText(b, 1, 5) <> "CD001" Then Exit For
      If b(0) = 255 Then Exit For
      e = ByteText(b, 88, 3)
      Select Case b(0)
        Case 0
          If Left$(ByteText(b, 7, 32), 23) = "EL TORITO SPECIFICATION" Then
            If SaveBoot.EntryCount > 0 Then AddDescriptor DK_BOOT, b
          Else
            AddDescriptor DK_KEEP, b
          End If
        Case 1
          If Not havePrimary Then
            havePrimary = True
            root = U32(b, 158)
            AddDescriptor DK_PRIMARY, b
          End If
        Case 2
          If (e = "%/@") Or (e = "%/C") Or (e = "%/E") Then
            If (Not haveJoliet) And SaveTrees(TREE_JOLIET).Used Then
              haveJoliet = True
              AddDescriptor DK_JOLIET, b
            End If
          ElseIf (b(6) = 2) And havePrimary And (U32(b, 158) = root) Then
            'ISO 9660:1999: the same files with the same records.
            AddDescriptor DK_ENHANCED, b
          Else
            AddNote "Not kept: an additional ISO 9660 file system."
          End If
        Case Else
          AddNote "Not kept: a volume descriptor of an unknown kind."
      End Select
    Next i
    If SaveTrees(TREE_ISO).Used And (Not havePrimary) Then
      NewDescriptor 1, b
      AddDescriptor DK_PRIMARY, b
    End If
    If SaveBoot.EntryCount > 0 Then AddBootRecord
    If SaveTrees(TREE_JOLIET).Used And (Not haveJoliet) Then
      NewDescriptor 2, b
      AddDescriptor DK_JOLIET, b
    End If
    ReDim b(0 To (ISO_SECTOR - 1))
    b(0) = 255
    PutBytes b, 1, "CD001"
    b(6) = 1
    AddDescriptor DK_KEEP, b
  End If
  For i = 0 To (m_DescCount - 1)
    If m_Desc(i).Kind = DK_PRIMARY Then
      If InStr(ByteText(m_Desc(i).B, 883, 512), "ISO MD5SUM") > 0 Then
        PutField m_Desc(i).B, 883, 512, ""
        AddNote "Not kept: the checksum for the disc's own media check, which would no longer be right."
      End If
    End If
  Next i
  PlanDescriptors = (16 + m_DescCount)
  If SaveTrees(TREE_UDF).Used Then PlanDescriptors = (PlanDescriptors + 3)
End Function

'A descriptor for an image that had none. Kind 1 = ISO 9660, 2 = Joliet.
Private Sub NewDescriptor(ByVal Kind As Long, b() As Byte)
  Dim i As Long, wide As Boolean, d As String, p As Long, old As Long
  ReDim b(0 To (ISO_SECTOR - 1))
  wide = (Kind = 2)
  b(0) = Kind
  PutBytes b, 1, "CD001"
  b(6) = 1
  FieldText b, 8, 32, "", wide
  FieldText b, 40, 32, SaveLabel, wide
  If wide Then PutBytes b, 88, "%/E"
  PutBoth16 b, 120, 1
  PutBoth16 b, 124, 1
  FieldText b, 190, 128, "", wide
  FieldText b, 318, 128, "", wide
  FieldText b, 446, 128, "", wide
  FieldText b, 574, 128, "ISOEDITOR", wide
  FieldText b, 702, 37, "", wide
  FieldText b, 739, 37, "", wide
  FieldText b, 776, 37, "", wide
  'The dates of the first descriptor, when there is one, else now.
  old = -1
  For i = 0 To (m_DescCount - 1)
    If m_Desc(i).Kind = DK_PRIMARY Then old = i
  Next i
  If old >= 0 Then
    For i = 813 To 880
      b(i) = m_Desc(old).B(i)
    Next i
  Else
    d = (Format$(UtcNow(), "yyyymmddhhnnss") & "00")
    For p = 813 To 864 Step 17
      If p < 847 Then PutBytes b, p, d Else PutBytes b, p, String$(16, "0")
    Next p
  End If
  b(881) = 1
End Sub

Private Sub FieldText(b() As Byte, ByVal p As Long, ByVal n As Long, ByVal Text As String, ByVal Wide As Boolean)
  If Wide Then PutWideField b, p, n, Text Else PutField b, p, n, PlainText(Text)
End Sub

'A label for ISO 9660: what is not ASCII becomes "_".
Private Function PlainText(ByVal Text As String) As String
  Dim i As Long, c As Long
  For i = 1 To Len(Text)
    c = (AscW(Mid$(Text, i, 1)) And &HFFFF&)
    If (c < 32) Or (c > 126) Then Mid$(Text, i, 1) = "_"
  Next i
  PlainText = Text
End Function

Public Function WriteDescriptors() As Boolean
  Dim i As Long, t As Long, b() As Byte, k As Long
  For i = 0 To (m_DescCount - 1)
    With m_Desc(i)
      If .Kind = DK_BOOT Then
        k = CatalogItem()
        If k >= 0 Then PutU32 .B, 71, SaveItems(k).Sector
      ElseIf .Kind <> DK_KEEP Then
        If .Kind = DK_JOLIET Then t = TREE_JOLIET Else t = TREE_ISO
        If SaveLabelChanged Then FieldText .B, 40, 32, SaveLabel, (.Kind = DK_JOLIET)
        PutBoth32 .B, 80, SaveSectors
        PutBoth16 .B, 128, ISO_SECTOR
        PutBoth32 .B, 132, SaveTrees(t).PathBytes
        PutU32 .B, 140, SaveTrees(t).PathL
        PutU32 .B, 144, 0
        PutB32 .B, 148, SaveTrees(t).PathM
        PutB32 .B, 152, 0
        .B(156) = 34
        .B(157) = 0
        PutBoth32 .B, 158, SaveTrees(t).N(0).Sector
        PutBoth32 .B, 166, SaveTrees(t).N(0).Bytes
        If .B(175) = 0 Then PutDate .B, 174, SaveTrees(t).N(0).HasDate, SaveTrees(t).N(0).Modified
        .B(181) = 2
        .B(182) = 0
        .B(183) = 0
        PutBoth16 .B, 184, 1
        .B(188) = 1
        .B(189) = 0
      End If
      If Not OutWrite(.B, ISO_SECTOR) Then Exit Function
    End With
  Next i
  If SaveTrees(TREE_UDF).Used Then
    For i = 0 To 2
      ReDim b(0 To (ISO_SECTOR - 1))
      PutBytes b, 1, Choose((i + 1), "BEA01", UdfMark(), "TEA01")
      b(6) = 1
      If Not OutWrite(b, ISO_SECTOR) Then Exit Function
    Next i
  End If
  WriteDescriptors = True
End Function

'--- Folders ---

'Gives the path tables and folders of a tree their places from sector At on. Returns the first sector after them.
Public Function LayOutIso(ByVal t As Long, ByVal At As Long) As Long
  Dim i As Long, n As Long
  With SaveTrees(t)
    .PathBytes = 0
    For i = 0 To (.Count - 1)
      If .N(i).Kind = nkFolder Then
        n = PathIdBytes(t, i)
        .PathBytes = (.PathBytes + 8 + n + (n And 1))
      End If
    Next i
    .PathL = At
    .PathM = (.PathL + SectorsOf(.PathBytes))
    At = (.PathM + SectorsOf(.PathBytes))
    For i = 0 To (.Count - 1)
      If .N(i).Kind = nkFolder Then
        BuildFolder t, i
        .N(i).Bytes = m_DirBytes
        .N(i).MoreBytes = m_MoreBytes
        .N(i).Sector = At
        At = (At + (m_DirBytes \ ISO_SECTOR) + SectorsOf(m_MoreBytes))
      End If
    Next i
  End With
  LayOutIso = At
End Function

Private Function PathIdBytes(ByVal t As Long, ByVal Node As Long) As Long
  If Node = 0 Then
    PathIdBytes = 1
  ElseIf t = TREE_JOLIET Then
    PathIdBytes = (Len(SaveTrees(t).N(Node).Id) * 2)
  Else
    PathIdBytes = Len(SaveTrees(t).N(Node).Id)
  End If
End Function

Public Function WriteIso(ByVal t As Long) As Boolean
  Dim i As Long, b() As Byte
  With SaveTrees(t)
    PathTable t, b, False
    If Not OutPadTo(CCur(.PathL) * ISO_SECTOR) Then Exit Function
    If Not OutWrite(b, .PathBytes) Then Exit Function
    PathTable t, b, True
    If Not OutPadTo(CCur(.PathM) * ISO_SECTOR) Then Exit Function
    If Not OutWrite(b, .PathBytes) Then Exit Function
    For i = 0 To (.Count - 1)
      If .N(i).Kind = nkFolder Then
        BuildFolder t, i
        If (m_DirBytes <> .N(i).Bytes) Or (m_MoreBytes <> .N(i).MoreBytes) Then Err.Raise vbObjectError, , "a folder is not as long as it was planned"
        If Not OutPadTo(CCur(.N(i).Sector) * ISO_SECTOR) Then Exit Function
        If Not OutWrite(m_Dir, m_DirBytes) Then Exit Function
        If Not OutWrite(m_More, m_MoreBytes) Then Exit Function
      End If
    Next i
  End With
  WriteIso = True
End Function

Private Sub PathTable(ByVal t As Long, b() As Byte, ByVal HighFirst As Boolean)
  Dim i As Long, p As Long, n As Long, up As Long
  With SaveTrees(t)
    ReDim b(0 To (.PathBytes - 1))
    For i = 0 To (.Count - 1)
      If .N(i).Kind = nkFolder Then
        n = PathIdBytes(t, i)
        b(p) = n
        If i = 0 Then up = 1 Else up = .N(.N(i).Parent).Number
        'The table has 16 bits for this; more folders are reached through the records.
        If up > 65535 Then up = 65535
        If HighFirst Then
          PutB32 b, (p + 2), .N(i).Sector
          PutB16 b, (p + 6), up
        Else
          PutU32 b, (p + 2), .N(i).Sector
          PutU16 b, (p + 6), up
        End If
        If i > 0 Then
          If t = TREE_JOLIET Then PutWide b, (p + 8), .N(i).Id Else PutBytes b, (p + 8), .N(i).Id
        End If
        p = (p + 8 + n + (n And 1))
      End If
    Next i
  End With
End Sub

'The records of a folder into m_Dir (whole sectors) and m_More.
Private Sub BuildFolder(ByVal t As Long, ByVal Folder As Long)
  Dim i As Long, left2 As Currency, sector As Long, part As Currency, up As Long
  ReDim m_Dir(0 To 8191)
  ReDim m_More(0 To 2047)
  m_DirBytes = 0
  m_MoreBytes = 0
  With SaveTrees(t)
    m_LongPx = (InStr(SaveImages(.Image).Extensions, "1282") > 0)
    m_MoreSector = (.N(Folder).Sector + (.N(Folder).Bytes \ ISO_SECTOR))
    AddRecord t, Folder, 0, .N(Folder).Sector, .N(Folder).Bytes, 2
    If Folder = 0 Then up = 0 Else up = .N(Folder).Parent
    AddRecord t, up, 1, .N(up).Sector, .N(up).Bytes, 2
    For i = .N(Folder).First To ((.N(Folder).First + .N(Folder).Count) - 1)
      If .N(i).Kind = nkFolder Then
        AddRecord t, i, 2, .N(i).Sector, .N(i).Bytes, (2 Or IIf(.N(i).Hidden, 1, 0))
      Else
        left2 = 0
        sector = 0
        If .N(i).Item >= 0 Then
          left2 = SaveItems(.N(i).Item).Size
          sector = SaveItems(.N(i).Item).Sector
        End If
        'A file over 4 GB is several records of the same name.
        Do While left2 > MAX_EXTENT
          part = MAX_EXTENT
          AddRecord t, i, 2, sector, part, (128 Or IIf(.N(i).Hidden, 1, 0))
          sector = (sector + CLng(part / ISO_SECTOR))
          left2 = (left2 - part)
        Loop
        AddRecord t, i, 2, sector, left2, IIf(.N(i).Hidden, 1, 0)
      End If
    Next i
  End With
  m_DirBytes = (SectorsOf(m_DirBytes) * ISO_SECTOR)
  Reserve m_Dir, m_DirBytes
End Sub

Private Sub Reserve(b() As Byte, ByVal Bytes As Long)
  If Bytes > (UBound(b) + 1) Then ReDim Preserve b(0 To ((Bytes * 2) - 1))
End Sub

'Role: 0 = the folder itself ("."), 1 = the one it is in (".."), 2 = a file or folder in it.
Private Sub AddRecord(ByVal t As Long, ByVal Node As Long, ByVal Role As Long, ByVal Sector As Long, ByVal Length As Currency, ByVal Flags As Long)
  Dim n As Long, idBytes As Long, use As String, p As Long
  With SaveTrees(t).N(Node)
    If Role < 2 Then
      idBytes = 1
    ElseIf t = TREE_JOLIET Then
      idBytes = (Len(.Id) * 2)
    Else
      idBytes = Len(.Id)
    End If
    n = (33 + idBytes)
    n = (n + (n And 1))
    If SaveTrees(t).System = itRockRidge Then
      CollectParts t, Node, Role
      use = PackParts(MAX_RECORD - n)
    ElseIf Role = 2 Then
      If (n + Len(.Extra)) <= MAX_RECORD Then use = .Extra
    End If
    p = n
    n = (n + Len(use))
    n = (n + (n And 1))
    If n > 255 Then Err.Raise vbObjectError, , ("the name " & .Name & " does not fit")
    'No record crosses a sector.
    If ((m_DirBytes Mod ISO_SECTOR) + n) > ISO_SECTOR Then m_DirBytes = (((m_DirBytes \ ISO_SECTOR) + 1) * ISO_SECTOR)
    Reserve m_Dir, (m_DirBytes + n)
    m_Dir(m_DirBytes) = n
    PutBoth32 m_Dir, (m_DirBytes + 2), Sector
    PutBoth32 m_Dir, (m_DirBytes + 10), Length
    PutDate m_Dir, (m_DirBytes + 18), .HasDate, .Modified
    m_Dir(m_DirBytes + 25) = Flags
    PutBoth16 m_Dir, (m_DirBytes + 28), 1
    m_Dir(m_DirBytes + 32) = idBytes
    If Role = 1 Then
      m_Dir(m_DirBytes + 33) = 1
    ElseIf Role = 2 Then
      If t = TREE_JOLIET Then PutWide m_Dir, (m_DirBytes + 33), .Id Else PutBytes m_Dir, (m_DirBytes + 33), .Id
    End If
    PutBytes m_Dir, (m_DirBytes + p), use
    m_DirBytes = (m_DirBytes + n)
  End With
End Sub

'The 7-byte date of a record, in UTC.
Private Sub PutDate(b() As Byte, ByVal p As Long, ByVal HasDate As Boolean, ByVal d As Date)
  PutZeros b, p, 7
  If Not HasDate Then Exit Sub
  If (Year(d) < 1900) Or (Year(d) > 2155) Then Exit Sub
  b(p) = (Year(d) - 1900)
  b(p + 1) = Month(d)
  b(p + 2) = Day(d)
  b(p + 3) = Hour(d)
  b(p + 4) = Minute(d)
  b(p + 5) = Second(d)
End Sub

'--- Rock Ridge ---

Private Function Bytes7(ByVal d As Date) As String
  Dim b(0 To 6) As Byte, c() As Byte
  c = b
  PutDate c, 0, True, d
  Bytes7 = ByteText(c, 0, 7)
End Function

Private Function Both32Text(ByVal v As Currency) As String
  Dim b() As Byte
  ReDim b(0 To 7)
  PutBoth32 b, 0, v
  Both32Text = ByteText(b, 0, 8)
End Function

'The entries of Entries whose two letters are in Wanted ("NMPX"), or those that are not.
Public Function PickEntries(ByVal Entries As String, ByVal Wanted As String, ByVal Keep As Boolean) As String
  Dim p As Long, n As Long, hit As Boolean, i As Long
  p = 1
  Do While (p + 3) <= Len(Entries)
    n = AscW(Mid$(Entries, (p + 2), 1))
    If n < 4 Then Exit Do
    hit = False
    For i = 1 To (Len(Wanted) - 1) Step 2
      If Mid$(Entries, p, 2) = Mid$(Wanted, i, 2) Then hit = True
    Next i
    If hit = Keep Then PickEntries = (PickEntries & Mid$(Entries, p, n))
    p = (p + n)
  Loop
End Function

Private Sub AddPart(ByVal Part As String)
  If m_PartCount = 0 Then
    ReDim m_Parts(0 To 15)
  ElseIf m_PartCount > UBound(m_Parts) Then
    ReDim Preserve m_Parts(0 To ((m_PartCount * 2) - 1))
  End If
  m_Parts(m_PartCount) = Part
  m_PartCount = (m_PartCount + 1)
End Sub

Private Function Entry(ByVal Sign As String, ByVal Data As String) As String
  Entry = (Sign & ChrW$(Len(Data) + 4) & ChrW$(1) & Data)
End Function

Private Sub AddParts(ByVal Entries As String)
  Dim p As Long, n As Long
  p = 1
  Do While (p + 3) <= Len(Entries)
    n = AscW(Mid$(Entries, (p + 2), 1))
    If n < 4 Then Exit Do
    AddPart Mid$(Entries, p, n)
    p = (p + n)
  Loop
End Sub

'The entries for a record into m_Parts: what the file had, and new ones for what is new.
Private Sub CollectParts(ByVal t As Long, ByVal Node As Long, ByVal Role As Long)
  Dim s As String, k As String, mode As Long, links As Long, d As String
  m_PartCount = 0
  With SaveTrees(t).N(Node)
    If (Node = 0) And (Role = 0) Then AddPart ("SP" & ChrW$(7) & ChrW$(1) & ChrW$(190) & ChrW$(239) & ChrW$(0))
    If Role = 2 Then
      If Not .NewName Then k = PickEntries(.Extra, "NM", True)
      If Len(k) > 0 Then
        AddParts k
      Else
        s = Utf8Bytes(.Name)
        Do While Len(s) > 250
          AddPart Entry("NM", (ChrW$(1) & Left$(s, 250)))
          s = Mid$(s, 251)
        Loop
        AddPart Entry("NM", (ChrW$(0) & s))
      End If
    End If
    If .Kind = nkFolder Then links = (2 + .SubFolders) Else links = 1
    k = PickEntries(.Extra, "PX", True)
    If Len(k) >= 36 Then
      If .Kind = nkFolder Then Mid$(k, 13, 8) = Both32Text(links)
      AddPart k
    Else
      mode = .Mode
      If Not .HasMode Then mode = IIf(.Kind = nkFolder, &O40555, 33133)    '&O100555 would be a negative Integer
      d = (Both32Text(Unsigned(mode)) & Both32Text(links) & Both32Text(.Uid) & Both32Text(.Gid))
      If m_LongPx Then d = (d & Both32Text(1073741824@ + Node))
      AddPart Entry("PX", d)
    End If
    k = PickEntries(.Extra, "TF", True)
    If Len(k) > 0 Then
      AddParts k
    ElseIf .HasDate Then
      d = Bytes7(.Modified)
      AddPart Entry("TF", (ChrW$(14) & d & d & d))
    End If
    If Role = 2 Then AddParts PickEntries(.Extra, "NMPXTF", False)
    If (Node = 0) And (Role = 0) Then
      AddParts PickEntries(.Extra, "NMPXTF", False)
      k = SaveImages(SaveTrees(t).Image).Extensions
      If Len(k) = 0 Then
        s = "THE ROCK RIDGE INTERCHANGE PROTOCOL PROVIDES SUPPORT FOR POSIX FILE SYSTEM SEMANTICS"
        d = "PLEASE CONTACT DISC PUBLISHER FOR SPECIFICATION SOURCE.  SEE PUBLISHER IDENTIFIER IN PRIMARY VOLUME DESCRIPTOR FOR CONTACT INFORMATION."
        k = Entry("ER", (ChrW$(10) & ChrW$(Len(s)) & ChrW$(Len(d)) & ChrW$(1) & "RRIP_1991A" & s & d))
      End If
      AddParts k
    End If
  End With
End Sub

'What of m_Parts goes into the record, which has Room bytes for it; the rest goes to m_More, and CE says where.
Private Function PackParts(ByVal Room As Long) As String
  Dim total As Long, i As Long, s As String
  For i = 0 To (m_PartCount - 1)
    total = (total + Len(m_Parts(i)))
  Next i
  If total <= Room Then
    For i = 0 To (m_PartCount - 1)
      s = (s & m_Parts(i))
    Next i
    PackParts = s
    Exit Function
  End If
  For i = 0 To (m_PartCount - 1)
    If (Len(s) + Len(m_Parts(i))) > (Room - CE_BYTES) Then Exit For
    s = (s & m_Parts(i))
  Next i
  PackParts = (s & PlaceRest(i))
End Function

'Puts the entries from First on into m_More and returns the CE entry that points there. A piece stays in one sector.
Private Function PlaceRest(ByVal First As Long) As String
  Dim s As String, i As Long, p As Long
  For i = First To (m_PartCount - 1)
    If (Len(s) + Len(m_Parts(i))) > (ISO_SECTOR - CE_BYTES) Then Exit For
    s = (s & m_Parts(i))
  Next i
  If i < m_PartCount Then s = (s & PlaceRest(i))
  p = m_MoreBytes
  If ((p Mod ISO_SECTOR) + Len(s)) > ISO_SECTOR Then p = (((p \ ISO_SECTOR) + 1) * ISO_SECTOR)
  Reserve m_More, (p + Len(s))
  PutBytes m_More, p, s
  m_MoreBytes = (p + Len(s))
  PlaceRest = Entry("CE", (Both32Text(m_MoreSector + (p \ ISO_SECTOR)) & Both32Text(p Mod ISO_SECTOR) & Both32Text(Len(s))))
End Function
