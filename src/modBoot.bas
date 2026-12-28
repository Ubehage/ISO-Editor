Attribute VB_Name = "modBoot"
Option Explicit

'Reads an image's boot setup (WORKPLAN T1.3): the El Torito boot catalog with its boot images, and the partition
'tables (MBR, GPT) in the system area, the first 32 KiB, that let an image also start from a USB stick.
'Nothing is trusted: what lies outside the image is reported and not followed.

Public Const PLATFORM_BIOS As Long = 0
Public Const PLATFORM_EFI As Long = &HEF

Public Type BOOT_ENTRY
  Platform As Long            '0 = BIOS, 1 = PowerPC, 2 = Mac, &HEF = UEFI
  Bootable As Boolean
  Media As Long               '0 = no emulation, 1 to 3 = floppy 1.2/1.44/2.88 MB, 4 = hard disk
  LoadSegment As Long
  SystemType As Long
  SectorCount As Long         'of 512 bytes, as the catalog says it
  Sector As Currency          'of 2048 bytes: where the boot image starts
  Raw As String               '32 characters, one per byte: the entry itself
  CatalogOffset As Long       'its place in the catalog's sector
  Section As Long             'the section it is in; 0 = the default entry
  SectionId As String         'the section's ID text
  Extensions As String        'the raw bytes of the extension records after it
  Length As Currency          'bytes of the boot image, as far as they can be told; 0 = outside the image
  Node As Long                'the file whose data it is, or -1
  InfoTable As Boolean        'isolinux/GRUB: the boot image holds its own sector number (boot info table)
  Grub2Info As Boolean        'GRUB 2: the same at offset 2548
  NewData As BootSource       'not in the image yet: it comes in when the image is saved
End Type

Public Type PART_ENTRY
  Table As Long               '1 = MBR, 2 = GPT
  Number As Long
  Start As Currency           'of 512 bytes
  Count As Currency
  MbrType As Long
  Active As Boolean
  TypeGuid As String          'GPT: "C12A7328-F81F-11D2-BA4B-00A0C93EC93B" = EFI system partition
  Name As String
End Type

Public Type BOOT_SETUP
  CatalogSector As Currency   '-1 = no catalog
  CatalogGood As Boolean      'its header and checksum are right
  CatalogId As String         'the ID text of the header
  Entries() As BOOT_ENTRY
  EntryCount As Long
  HasMbr As Boolean
  MbrCode As Boolean          'there is boot code in it, not only partitions
  HasGpt As Boolean
  GptGood As Boolean          'both checksums are right
  GptUsable As Boolean        'the list of partitions is; isohybrid writes a wrong checksum over the header
  HasApple As Boolean         'an Apple partition map
  SystemAreaUsed As Boolean   'anything at all in the first 32 KiB
  Parts() As PART_ENTRY
  PartCount As Long
  'Changes that are not saved yet (IsoImage.SetBoot). MovedFrom: the sector of the first BIOS and the first UEFI
  'boot image that is replaced or taken out, 0 = none; MovedTo: the entry that takes its place, or -1.
  Rebuilt As Boolean
  MovedFrom(0 To 1) As Currency
  MovedTo(0 To 1) As Long
End Type

Public Const GUID_EFI_SYSTEM As String = "C12A7328-F81F-11D2-BA4B-00A0C93EC93B"

Private m_Crc(0 To 255) As Long
Private m_CrcReady As Boolean

Public Sub ReadBoot(Image As IsoImage, ByVal CatalogSector As Currency, Boot As BOOT_SETUP)
  Boot.CatalogSector = CatalogSector
  Boot.CatalogGood = False
  Boot.CatalogId = ""
  Boot.EntryCount = 0
  Boot.PartCount = 0
  Boot.HasMbr = False
  Boot.MbrCode = False
  Boot.HasGpt = False
  Boot.GptGood = False
  Boot.GptUsable = False
  Boot.HasApple = False
  Boot.SystemAreaUsed = False
  Boot.Rebuilt = False
  Boot.MovedFrom(0) = 0
  Boot.MovedFrom(1) = 0
  ReDim Boot.Entries(0 To 3)
  ReDim Boot.Parts(0 To 7)
  If CatalogSector >= 0 Then ReadCatalog Image, Boot
  ReadSystemArea Image, Boot
End Sub

'--- El Torito ---

Private Sub ReadCatalog(Image As IsoImage, Boot As BOOT_SETUP)
  Dim b() As Byte, i As Long, p As Long, sum As Long, platform As Long, left2 As Long, section As Long, id As String, last As Boolean
  If Not Image.ReadBytes((Boot.CatalogSector * ISO_SECTOR), ISO_SECTOR, b) Then
    Image.AddWarning "The boot catalog lies past the end of the image."
    Exit Sub
  End If
  For i = 0 To 30 Step 2
    sum = ((sum + U16(b, i)) And &HFFFF&)
  Next i
  Boot.CatalogGood = ((b(0) = 1) And (b(30) = &H55) And (b(31) = &HAA) And (sum = 0))
  If Not Boot.CatalogGood Then
    Image.AddWarning "The boot catalog is damaged: its header or checksum is wrong."
    If b(0) <> 1 Then Exit Sub
  End If
  Boot.CatalogId = TrimField(ByteText(b, 4, 24))
  platform = b(1)
  AddEntry Image, Boot, b, 32, platform, 0, ""
  'The sections: a header (&H90, the last one &H91), then its entries; an entry with bit 5 set is followed by
  'extension records (&H44).
  p = 64
  Do While (p <= (ISO_SECTOR - 32)) And (Not last)
    If (b(p) <> &H90) And (b(p) <> &H91) Then Exit Do
    last = (b(p) = &H91)
    platform = b(p + 1)
    left2 = U16(b, (p + 2))
    id = TrimField(ByteText(b, (p + 4), 28))
    section = (section + 1)
    p = (p + 32)
    Do While (left2 > 0) And (p <= (ISO_SECTOR - 32))
      'A header where an entry should be: the count was wrong.
      If (b(p) = &H90) Or (b(p) = &H91) Then Exit Do
      AddEntry Image, Boot, b, p, platform, section, id
      i = (b(p + 1) And 32)
      p = (p + 32)
      Do While (i <> 0) And (p <= (ISO_SECTOR - 32))
        If b(p) <> &H44 Then Exit Do
        Boot.Entries(Boot.EntryCount - 1).Extensions = (Boot.Entries(Boot.EntryCount - 1).Extensions & ByteText(b, p, 32))
        i = (b(p + 1) And 32)
        p = (p + 32)
      Loop
      left2 = (left2 - 1)
    Loop
  Loop
End Sub

Private Sub AddEntry(Image As IsoImage, Boot As BOOT_SETUP, b() As Byte, ByVal p As Long, ByVal Platform As Long, ByVal Section As Long, ByVal SectionId As String)
  Dim e As BOOT_ENTRY
  e.Platform = Platform
  e.Bootable = (b(p) = &H88)
  e.Media = (b(p + 1) And 15)
  e.LoadSegment = U16(b, (p + 2))
  e.SystemType = b(p + 4)
  e.SectorCount = U16(b, (p + 6))
  e.Sector = U32(b, (p + 8))
  e.Raw = ByteText(b, p, 32)
  e.CatalogOffset = p
  e.Section = Section
  e.SectionId = SectionId
  e.Node = -1
  'An empty default entry: some tools leave it when there is only a UEFI section.
  If (Section = 0) And (e.Sector = 0) And (Not e.Bootable) Then Exit Sub
  FindBootImage Image, e
  If e.Length = 0 Then Image.AddWarning ("The boot image of " & PlatformName(Platform) & " lies past the end of the image.")
  If Boot.EntryCount > UBound(Boot.Entries) Then ReDim Preserve Boot.Entries(0 To ((Boot.EntryCount * 2) - 1))
  Boot.Entries(Boot.EntryCount) = e
  Boot.EntryCount = (Boot.EntryCount + 1)
End Sub

Public Function PlatformName(ByVal Platform As Long) As String
  Select Case Platform
    Case PLATFORM_BIOS
      PlatformName = "BIOS"
    Case PLATFORM_EFI
      PlatformName = "UEFI"
    Case 1
      PlatformName = "PowerPC"
    Case 2
      PlatformName = "Mac"
    Case Else
      PlatformName = ("platform " & Hex$(Platform))
  End Select
End Function

'How long the boot image is, and which file it is. The catalog's sector count is often only what the BIOS loads
'first, so the best source is taken: the emulated disk, the file, the FAT file system in it, the boot info table
'(a boot image without a file, as ISOEditor writes it), then the count.
Private Sub FindBootImage(Image As IsoImage, e As BOOT_ENTRY)
  Dim b() As Byte, pos As Currency, room As Currency, n As Currency
  pos = (e.Sector * ISO_SECTOR)
  room = (Image.Size - pos)
  If (e.Sector < 1) Or (room < 512) Then Exit Sub
  e.Node = Image.NodeAt(pos)
  If Not Image.ReadBytes(pos, 512, b) Then Exit Sub
  Select Case e.Media
    Case 1
      n = 1228800
    Case 2
      n = 1474560
    Case 3
      n = 2949120
    Case 4
      'A disk with one partition: up to its end.
      n = ((U32(b, 454) + U32(b, 458)) * 512)
    Case Else
      If e.Node >= 0 Then n = Image.NodeSize(e.Node)
      If n = 0 Then n = FatLength(b)
      If (n = 0) And (U32(b, 8) = 16) And (U32(b, 12) = e.Sector) Then n = U32(b, 16)
      If n < (CCur(e.SectorCount) * 512) Then n = (CCur(e.SectorCount) * 512)
  End Select
  If n < 512 Then n = 2048
  If n > room Then n = room
  e.Length = n
  If (e.Media = 0) And (n >= 64) Then e.InfoTable = ((U32(b, 8) = 16) And (U32(b, 12) = e.Sector))
  If (e.Media = 0) And (n >= 2560) Then
    If Image.ReadBytes((pos + 2048), 512, b) Then e.Grub2Info = ((U32(b, 500) = ((e.Sector * 4) + 5)) And (U32(b, 504) = 0))
  End If
End Sub

'The size of a FAT file system from its first sector, or 0 when it is none.
Public Function FatLength(b() As Byte) As Currency
  Dim n As Currency, k As Long
  If (b(510) <> &H55) Or (b(511) <> &HAA) Then Exit Function
  If (b(0) <> &HEB) And (b(0) <> &HE9) Then Exit Function
  k = U16(b, 11)
  If (k <> 512) And (k <> 1024) And (k <> 2048) And (k <> 4096) Then Exit Function
  If (b(13) = 0) Or (U16(b, 14) = 0) Or (b(16) = 0) Or (b(16) > 2) Then Exit Function
  n = U16(b, 19)
  If n = 0 Then n = U32(b, 32)
  FatLength = (n * k)
End Function

'--- The system area ---

Private Sub ReadSystemArea(Image As IsoImage, Boot As BOOT_SETUP)
  Dim b() As Byte, i As Long, p As Long, e As PART_ENTRY, n As Long
  If Not Image.ReadBytes(0, 32768, b) Then Exit Sub
  For i = 0 To 32767
    If b(i) <> 0 Then
      Boot.SystemAreaUsed = True
      Exit For
    End If
  Next i
  If Not Boot.SystemAreaUsed Then Exit Sub
  If (b(510) = &H55) And (b(511) = &HAA) Then
    For i = 0 To 3
      p = (446 + (i * 16))
      'A partition table and not just any sector that ends so: each entry is empty or has flag 0 or &H80.
      If (b(p) <> 0) And (b(p) <> &H80) Then Exit For
      If (b(p + 4) <> 0) Or (U32(b, (p + 12)) <> 0) Then n = (n + 1)
    Next i
    If (i = 4) And (n > 0) Then
      Boot.HasMbr = True
      For i = 0 To 439
        If b(i) <> 0 Then
          Boot.MbrCode = True
          Exit For
        End If
      Next i
      For i = 0 To 3
        p = (446 + (i * 16))
        If (b(p + 4) <> 0) Or (U32(b, (p + 12)) <> 0) Then   'isohybrid makes its partition with type 0
          e.Table = 1
          e.Number = (i + 1)
          e.Active = (b(p) = &H80)
          e.MbrType = b(p + 4)
          e.Start = U32(b, (p + 8))
          e.Count = U32(b, (p + 12))
          e.TypeGuid = ""
          e.Name = ""
          AddPart Boot, e
        End If
      Next i
    End If
  End If
  If ByteText(b, 512, 8) = "EFI PART" Then ReadGpt Image, Boot, b
  Boot.HasApple = ((ByteText(b, 0, 2) = "ER") And ((ByteText(b, 512, 2) = "PM") Or (ByteText(b, 2048, 2) = "PM"))) Or (ByteText(b, 2048, 4) = ("PM" & vbNullChar & vbNullChar))
End Sub

Private Sub AddPart(Boot As BOOT_SETUP, e As PART_ENTRY)
  If Boot.PartCount > UBound(Boot.Parts) Then ReDim Preserve Boot.Parts(0 To ((Boot.PartCount * 2) - 1))
  Boot.Parts(Boot.PartCount) = e
  Boot.PartCount = (Boot.PartCount + 1)
End Sub

Private Sub ReadGpt(Image As IsoImage, Boot As BOOT_SETUP, b() As Byte)
  Dim h() As Byte, t() As Byte, i As Long, k As Long, n As Long, size As Long, c As Currency, e As PART_ENTRY
  Boot.HasGpt = True
  c = U32(b, 524)
  If (c < 92) Or (c > 512) Then Exit Sub
  size = CLng(c)
  ReDim h(0 To (size - 1))
  For i = 0 To (size - 1)
    h(i) = b(512 + i)
  Next i
  For i = 16 To 19
    h(i) = 0
  Next i
  Boot.GptGood = (Crc32(h, 0, size) = L32(b, 528))
  If (U32(b, 592) > 1024) Or (U32(b, 596) < 128) Or (U32(b, 596) > 4096) Or (U64(b, 584) < 0) Then Exit Sub
  n = CLng(U32(b, 592))
  k = CLng(U32(b, 596))
  If n = 0 Then Exit Sub
  If U64(b, 584) > (Image.Size / 512) Then
    Boot.GptGood = False
    Exit Sub
  End If
  If Not Image.ReadBytes((U64(b, 584) * 512), (n * k), t) Then
    Boot.GptGood = False
    Exit Sub
  End If
  Boot.GptUsable = (Crc32(t, 0, (n * k)) = L32(b, 600))
  If Not Boot.GptUsable Then Boot.GptGood = False
  For i = 0 To (n - 1)
    e.TypeGuid = GuidText(t, (i * k))
    If Left$(e.TypeGuid, 8) <> "00000000" Then
      e.Table = 2
      e.Number = (i + 1)
      e.Start = U64(t, ((i * k) + 32))
      e.Count = ((U64(t, ((i * k) + 40)) - e.Start) + 1)
      e.Name = TrimField(LittleText(t, ((i * k) + 56), 36))
      AddPart Boot, e
    End If
  Next i
End Sub

Public Function LittleText(b() As Byte, ByVal p As Long, ByVal n As Long) As String
  Dim i As Long, s As String, c As Long
  s = Space$(n)
  For i = 0 To (n - 1)
    c = U16(b, (p + (i * 2)))
    If c > 32767 Then c = (c - 65536)
    Mid$(s, (i + 1), 1) = ChrW$(c)
  Next i
  LittleText = s
End Function

'A GUID as it is written; the first three parts are stored low byte first.
Public Function GuidText(b() As Byte, ByVal p As Long) As String
  Dim i As Long, s As String, order As Variant
  order = Array(3, 2, 1, 0, 5, 4, 7, 6, 8, 9, 10, 11, 12, 13, 14, 15)
  For i = 0 To 15
    If (i = 4) Or (i = 6) Or (i = 8) Or (i = 10) Then s = (s & "-")
    s = (s & Right$(("0" & Hex$(b(p + order(i)))), 2))
  Next i
  GuidText = s
End Function

'CRC-32 as GPT and ZIP use it.
Public Function Crc32(b() As Byte, ByVal First As Long, ByVal Count As Long) As Long
  Dim i As Long, k As Long, c As Long
  If Not m_CrcReady Then
    For i = 0 To 255
      c = i
      For k = 1 To 8
        If (c And 1) <> 0 Then c = ((((c And &HFFFFFFFE) \ 2) And &H7FFFFFFF) Xor &HEDB88320) Else c = (((c And &HFFFFFFFE) \ 2) And &H7FFFFFFF)
      Next k
      m_Crc(i) = c
    Next i
    m_CrcReady = True
  End If
  c = -1
  For i = First To ((First + Count) - 1)
    c = ((((c And &HFFFFFF00) \ 256) And &HFFFFFF) Xor m_Crc((c And 255) Xor b(i)))
  Next i
  Crc32 = (Not c)
End Function
