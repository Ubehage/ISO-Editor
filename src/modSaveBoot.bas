Attribute VB_Name = "modSaveBoot"
Option Explicit

'Keeps an image startable when it is saved (WORKPLAN T2.2). Boot data name sectors, and the sectors have changed:
'  the boot catalog                       where each boot image starts
'  the boot info table in a boot image    isolinux and GRUB read the rest of themselves from there
'  the system area (first 32 KiB)         MBR, GPT and Apple partition table, and the sector the MBR's code loads
'so that an image that starts from a USB stick still does.

Private Const APPLE_NONE As Long = 0
Private Const APPLE_KEEP As Long = 1
Private Const APPLE_DROP As Long = 2     'an old Mac file system over the same files: its places are all wrong now

Private Type SPAN
  Start As Currency      'sectors of 512 bytes
  Count As Currency
End Type

Private m_Apple As Long
Private m_AppleBlock As Long

Public Function CatalogItem() As Long
  Dim i As Long
  CatalogItem = -1
  For i = 0 To (SaveItemCount - 1)
    If SaveItems(i).Catalog Then
      CatalogItem = i
      Exit Function
    End If
  Next i
End Function

'The new places of the boot images. A size that said how long the old boot image was follows a new one.
Public Sub PatchCatalog(b() As Byte)
  Dim i As Long, p As Long
  If SaveBoot.Rebuilt Then
    BuildCatalog b
    Exit Sub
  End If
  For i = 0 To (SaveBoot.EntryCount - 1)
    If SaveEntryItem(i) >= 0 Then
      p = SaveBoot.Entries(i).CatalogOffset
      PutU32 b, (p + 8), SaveItems(SaveEntryItem(i)).Sector
      PutU16 b, (p + 6), NewCount(i)
    End If
  Next i
End Sub

'A catalog with entries that were not in it: the first entry is the default one, the others follow in sections.
Private Sub BuildCatalog(b() As Byte)
  Dim i As Long, k As Long, n As Long, p As Long, head As Long, sum As Long, newSection As Boolean
  PutZeros b, 0, ISO_SECTOR
  b(0) = 1
  b(1) = SaveBoot.Entries(0).Platform
  PutBytes b, 4, Left$(SaveBoot.CatalogId, 24)
  b(30) = &H55
  b(31) = &HAA
  For i = 0 To 30 Step 2
    sum = ((sum + U16(b, i)) And &HFFFF&)
  Next i
  PutU16 b, 28, ((65536 - sum) And &HFFFF&)
  p = 32
  For i = 0 To (SaveBoot.EntryCount - 1)
    With SaveBoot.Entries(i)
      If i > 0 Then
        newSection = (i = 1)
        If i > 1 Then newSection = ((.Platform <> SaveBoot.Entries(i - 1).Platform) Or (.Section <> SaveBoot.Entries(i - 1).Section))
        If newSection Then
          If (p + 64) > ISO_SECTOR Then Exit Sub
          If head > 0 Then b(head) = &H90
          head = p
          b(p) = &H91
          b(p + 1) = .Platform
          PutBytes b, (p + 4), Left$(.SectionId, 28)
          p = (p + 32)
        End If
        If (p + 32 + Len(.Extensions)) > ISO_SECTOR Then Exit Sub
        PutU16 b, (head + 2), (U16(b, (head + 2)) + 1)
      End If
      'An entry that stays keeps its selection data.
      If Len(.Raw) = 32 Then PutBytes b, p, .Raw
      b(p) = IIf(.Bootable, &H88, 0)
      b(p + 1) = ((b(p + 1) And &HF0) Or .Media)
      PutU16 b, (p + 2), .LoadSegment
      b(p + 4) = .SystemType
      n = .SectorCount
      If SaveEntryItem(i) >= 0 Then
        PutU32 b, (p + 8), SaveItems(SaveEntryItem(i)).Sector
        If (.NewData Is Nothing) Then n = NewCount(i)
      End If
      PutU16 b, (p + 6), n
      p = (p + 32)
      If i = 0 Then
        b(33) = (b(33) And (Not 32))
      ElseIf Len(.Extensions) > 0 Then
        PutBytes b, p, .Extensions
        p = (p + Len(.Extensions))
      Else
        b(p - 31) = (b(p - 31) And (Not 32))
      End If
    End With
  Next i
End Sub

'The sector count of an entry whose file may have been replaced by a longer or shorter one.
Private Function NewCount(ByVal Entry As Long) As Long
  With SaveBoot.Entries(Entry)
    NewCount = .SectorCount
    If (SaveItems(SaveEntryItem(Entry)).Pos < 0) And (.Media = 0) Then
      If (CCur(.SectorCount) * 512) >= (.Length - 511) Then NewCount = CountFor(SaveItems(SaveEntryItem(Entry)).Size)
    End If
  End With
End Function

'b holds the whole boot image.
Public Sub PatchBootImage(ByVal Item As Long, b() As Byte)
  Dim i As Long, sum As Currency, n As Long, v As Currency, k As Long
  n = (UBound(b) + 1)
  With SaveItems(Item)
    If .Grub2Info And (n >= 2556) Then PutU64 b, 2548, ((CCur(.Sector) * 4) + 5)
    If .InfoTable And (n >= 64) Then
      PutU32 b, 8, 16
      PutU32 b, 12, .Sector
      PutU32 b, 16, n
      'The sum of the 32-bit words after the table; the last one is filled up with zeros.
      For i = 64 To (n - 1) Step 4
        v = 0
        For k = 3 To 0 Step -1
          v = (v * 256)
          If (i + k) < n Then v = (v + b(i + k))
        Next k
        sum = (sum + v)
        If sum >= 4294967296@ Then sum = (sum - 4294967296@)
      Next i
      PutU32 b, 20, sum
    End If
  End With
End Sub

'--- The system area ---

'Looks for what cannot be kept, before anything is written.
Public Sub PlanSystemArea()
  Dim b() As Byte, i As Long, p As Long, n As Long, start As Currency, count As Currency
  m_Apple = APPLE_NONE
  If Not SaveBoot.SystemAreaUsed Then Exit Sub
  If Not SaveImages(0).ReadBytes(0, 32768, b) Then Exit Sub
  If SaveBoot.HasMbr And SaveBoot.MbrCode And (SaveBoot.MovedFrom(BOOT_BIOS) > 0) Then AddNote "The start code for USB sticks belongs to the old BIOS boot image. From a stick, this image may no longer start on a PC with a BIOS."
  If (SaveBoot.HasMbr Or SaveBoot.HasGpt) And (SaveBoot.MovedTo(BOOT_UEFI) >= 0) And (SaveBoot.MovedFrom(BOOT_UEFI) = 0) Then AddNote "The UEFI boot image works from a disc. For starting from a USB stick with UEFI the image would need a partition for it, which is not made."
  If SaveBoot.HasGpt And (Not SaveBoot.GptUsable) Then AddNote "The GPT partition table is damaged and is copied as it is."
  If SaveBoot.HasApple Then
    m_Apple = APPLE_KEEP
    m_AppleBlock = 512
    If ByteText(b, 0, 2) = "ER" Then
      n = ((b(2) * 256&) + b(3))
      If (n = 512) Or (n = 1024) Or (n = 2048) Then m_AppleBlock = n
    End If
    If ByteText(b, m_AppleBlock, 2) <> "PM" Then m_AppleBlock = IIf(m_AppleBlock = 2048, 512, 2048)
    For i = 1 To 63
      p = (i * m_AppleBlock)
      If p > (32768 - 512) Then Exit For
      If ByteText(b, p, 2) <> "PM" Then Exit For
      start = ((GetB32(b, (p + 8)) * m_AppleBlock) / 512)
      count = ((GetB32(b, (p + 12)) * m_AppleBlock) / 512)
      If (Left$(ByteText(b, (p + 48), 32), 9) = "Apple_HFS") And (count > 0) Then
        If ItemOfStart(start) < 0 Then m_Apple = APPLE_DROP
      End If
    Next i
    If m_Apple = APPLE_DROP Then AddNote "Not kept: the old Mac file system (HFS). A Mac sees the ISO 9660 files instead."
  ElseIf (Not SaveBoot.HasMbr) And (Not SaveBoot.HasGpt) Then
    AddNote "The first 32 KB hold start code ISOEditor does not know (other than for a PC). It is copied as it is, but may not find its files any more."
  End If
End Sub

'The item whose data was at a sector of 512 bytes, or -1.
Private Function ItemOfStart(ByVal Start As Currency) As Long
  Dim i As Long
  ItemOfStart = -1
  If Start < 64 Then Exit Function
  For i = 0 To 1
    If (SaveBoot.MovedFrom(i) > 0) And ((SaveBoot.MovedFrom(i) * 4) = Start) Then
      If SaveBoot.MovedTo(i) >= 0 Then ItemOfStart = SaveEntryItem(SaveBoot.MovedTo(i))
      Exit Function
    End If
  Next i
  For i = 0 To (SaveItemCount - 1)
    If (SaveItems(i).Pos >= 0) And (SaveItems(i).Pos = (Start * 512)) Then
      ItemOfStart = i
      Exit Function
    End If
  Next i
End Function

Private Function EndOfImage() As Currency
  EndOfImage = (SaveSectors * 4)
End Function

'Where a partition goes. False when nothing is left for it: it only named a gap between others.
Private Function NewPlace(ByVal Start As Currency, ByVal Count As Currency, s As SPAN) As Boolean
  Dim i As Long, it As Long, pos As Currency, nextStart As Currency
  it = ItemOfStart(Start)
  If it >= 0 Then
    s.Start = (CCur(SaveItems(it).Sector) * 4)
    s.Count = Count
    If Not (SaveItems(it).Boot Is Nothing) Then s.Count = 0
    'The rest of the last sector belongs to it too; a replaced boot image may be longer.
    If (CCur(SectorsOf(SaveItems(it).Size)) * 4) > s.Count Then s.Count = (CCur(SectorsOf(SaveItems(it).Size)) * 4)
    NewPlace = True
    Exit Function
  End If
  If Start > 64 Then Exit Function
  If Count < 64 Then
    'Only there so that a BIOS finds a partition to start (xorriso).
    s.Start = Start
    s.Count = Count
    NewPlace = True
    Exit Function
  End If
  'The file system. "From sector 64 on" has a second set of descriptors for the partition's own numbering, which
  'is not written: it starts at 0 then, as isohybrid does it, where the first set is right.
  If Start = 64 Then s.Start = 0 Else s.Start = Start
  nextStart = EndOfImage()
  For i = 0 To (SaveItemCount - 1)
    If SaveItems(i).AtEnd And ((SaveItems(i).Pos >= ((Start + Count) * 512)) Or (SaveItems(i).Pos < 0)) Then
      pos = (CCur(SaveItems(i).Sector) * 4)
      If pos < nextStart Then nextStart = pos
    End If
  Next i
  s.Count = (nextStart - s.Start)
  NewPlace = True
End Function

Public Sub BuildSystemArea(b() As Byte)
  Dim i As Long, v As Currency, old As Currency
  If Not SaveImages(0).ReadBytes(0, 32768, b) Then ReDim b(0 To 32767)
  If Not SaveBoot.SystemAreaUsed Then Exit Sub
  If SaveBoot.HasMbr Then
    'isolinux's and GRUB 2's MBR code hold the sector of the boot image they load.
    v = U32(b, 432)
    If U32(b, 436) = 0 Then
      For i = 0 To (SaveBoot.EntryCount - 1)
        If (SaveEntryItem(i) >= 0) And (SaveBoot.Entries(i).Sector > 0) Then
          old = (SaveBoot.Entries(i).Sector * 4)
          If (v = old) Or (v = (old + 4)) Then
            PutU32 b, 432, ((CCur(SaveItems(SaveEntryItem(i)).Sector) * 4) + (v - old))
            Exit For
          End If
        End If
      Next i
    End If
    PatchMbr b
  End If
  If m_Apple = APPLE_KEEP Then PatchApple b
  If m_Apple = APPLE_DROP Then
    For i = 1 To 63
      If ((i + 1) * m_AppleBlock) > 32768 Then Exit For
      If ByteText(b, (i * m_AppleBlock), 2) = "PM" Then PutZeros b, (i * m_AppleBlock), 512
    Next i
    If (Not SaveBoot.HasMbr) And (ByteText(b, 0, 2) = "ER") Then PutZeros b, 0, 512
  End If
  If SaveBoot.HasGpt And SaveBoot.GptUsable Then PatchGpt b
End Sub

Private Sub PatchMbr(b() As Byte)
  Dim i As Long, p As Long, s As SPAN, heads As Long, perTrack As Long, last As Currency, cyl As Currency, moved As Boolean
  For i = 0 To 3
    p = (446 + (i * 16))
    If U32(b, (p + 12)) <> 0 Then
      moved = (ItemOfStart(U32(b, (p + 8))) >= 0)
      If b(p + 4) = &HEE Then
        PutU32 b, (p + 12), (EndOfImage() - U32(b, (p + 8)))
      ElseIf NewPlace(U32(b, (p + 8)), U32(b, (p + 12)), s) Then
        PutU32 b, (p + 8), s.Start
        PutU32 b, (p + 12), s.Count
        If moved Then
          'Too far for cylinders, heads and sectors, or not needed: "use the sector number".
          b(p + 1) = 254
          b(p + 2) = 255
          b(p + 3) = 255
          b(p + 5) = 254
          b(p + 6) = 255
          b(p + 7) = 255
        Else
          If s.Start = 0 Then
            b(p + 1) = 0
            b(p + 2) = 1
            b(p + 3) = 0
          End If
          'The disk's shape is that of the old last sector.
          heads = (b(p + 5) + 1)
          perTrack = (b(p + 6) And 63)
          If (perTrack > 0) And (heads < 255) Then
            last = ((s.Start + s.Count) - 1)
            cyl = Int(last / (heads * perTrack))
            If cyl > 1023 Then
              cyl = 1023
              b(p + 5) = (heads - 1)
              b(p + 6) = perTrack
            Else
              b(p + 5) = CByte(Int((last - (cyl * (heads * perTrack))) / perTrack))
              b(p + 6) = CByte((last - (Int(last / perTrack) * perTrack)) + 1)
            End If
            b(p + 6) = (b(p + 6) Or ((CLng(cyl) \ 256) * 64))
            b(p + 7) = (CLng(cyl) And 255)
          End If
        End If
      Else
        PutZeros b, p, 16
      End If
    End If
  Next i
End Sub

Private Sub PatchApple(b() As Byte)
  Dim i As Long, p As Long, start As Currency, count As Currency, s As SPAN, unit As Currency
  unit = (m_AppleBlock / 512)
  For i = 1 To 63
    p = (i * m_AppleBlock)
    If p > (32768 - 512) Then Exit For
    If ByteText(b, p, 2) <> "PM" Then Exit For
    start = (GetB32(b, (p + 8)) * unit)
    count = (GetB32(b, (p + 12)) * unit)
    If start >= 64 Then
      If NewPlace(start, count, s) Then
        PutB32 b, (p + 8), Int(s.Start / unit)
        PutB32 b, (p + 12), -Int(-(s.Count / unit))
      Else
        'A gap: it stays as an empty entry, because the entries are counted.
        PutB32 b, (p + 12), 0
      End If
    End If
  Next i
End Sub

'The first table, for which its own second copy at the end is made from the same bytes (WriteSecondGpt).
Private Sub PatchGpt(b() As Byte)
  Dim i As Long, n As Long, size As Long, at As Long, p As Long, s As SPAN, start As Currency, finish As Currency
  n = CLng(U32(b, 592))
  size = CLng(U32(b, 596))
  at = CLng(U64(b, 584) * 512)
  If (at + (n * size)) > 32768 Then Exit Sub
  For i = 0 To (n - 1)
    p = (at + (i * size))
    If (U32(b, p) <> 0) Or (U32(b, (p + 4)) <> 0) Then
      start = U64(b, (p + 32))
      finish = U64(b, (p + 40))
      If NewPlace(start, ((finish - start) + 1), s) Then
        PutU64 b, (p + 32), s.Start
        'The second table is not part of a partition.
        If (s.Start + s.Count) > (EndOfImage() - GptSectors(n, size)) Then s.Count = ((EndOfImage() - GptSectors(n, size)) - s.Start)
        PutU64 b, (p + 40), ((s.Start + s.Count) - 1)
      Else
        PutZeros b, p, size
      End If
    End If
  Next i
  PutU64 b, 536, 1
  PutU64 b, 544, (EndOfImage() - 1)
  PutU64 b, 560, ((EndOfImage() - GptSectors(n, size)) - 1)
  PutU32 b, 600, Unsigned(Crc32(b, at, (n * size)))
  HeaderCrc b, 512
End Sub

Private Function GptSectors(ByVal Entries As Long, ByVal EntryBytes As Long) As Long
  GptSectors = (1 + (((Entries * EntryBytes) + 511) \ 512))
End Function

'A header whose checksum was wrong keeps a wrong one: systems have passed over this table and used the MBR, and
'go on doing so.
Private Sub HeaderCrc(b() As Byte, ByVal p As Long)
  PutU32 b, (p + 16), 0
  If SaveBoot.GptGood Then
    PutU32 b, (p + 16), Unsigned(Crc32(b, p, CLng(U32(b, (p + 12)))))
  Else
    PutU32 b, (p + 16), Unsigned(Not Crc32(b, p, CLng(U32(b, (p + 12)))))
  End If
End Sub

'The second GPT, in the last sectors of the image.
Public Function WriteSecondGpt() As Boolean
  Dim b() As Byte, t() As Byte, i As Long, n As Long, size As Long, at As Long, tableBytes As Long
  WriteSecondGpt = True
  If (Not SaveBoot.HasGpt) Or (Not SaveBoot.GptUsable) Then Exit Function
  BuildSystemArea b
  n = CLng(U32(b, 592))
  size = CLng(U32(b, 596))
  at = CLng(U64(b, 584) * 512)
  If (at + (n * size)) > 32768 Then Exit Function
  tableBytes = ((GptSectors(n, size) - 1) * 512)
  ReDim t(0 To ((tableBytes + 512) - 1))
  For i = 0 To ((n * size) - 1)
    t(i) = b(at + i)
  Next i
  For i = 0 To 511
    t(tableBytes + i) = b(512 + i)
  Next i
  PutU64 t, (tableBytes + 24), (EndOfImage() - 1)
  PutU64 t, (tableBytes + 32), 1
  PutU64 t, (tableBytes + 72), (EndOfImage() - GptSectors(n, size))
  HeaderCrc t, tableBytes
  If Not OutPadTo((EndOfImage() - GptSectors(n, size)) * 512) Then
    WriteSecondGpt = False
    Exit Function
  End If
  WriteSecondGpt = OutWrite(t, (tableBytes + 512))
End Function
