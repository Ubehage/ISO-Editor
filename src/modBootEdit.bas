Attribute VB_Name = "modBootEdit"
Option Explicit

'Changing the boot setup (WORKPLAN T3.1): boot images from another ISO or from a file, and what they need beside them.

Public Const BOOT_BIOS As Long = 0
Public Const BOOT_UEFI As Long = 1
Public Const MAX_BOOT_BYTES As Long = 268435456

Private Const LOAD_SECTORS As Long = 4     'what a BIOS loads of isolinux and GRUB, which read the rest themselves
Private Const MAX_LOAD As Long = 1024      'what fits below 640 KB; no start program is larger

Public Function BootPlatform(ByVal Which As Long) As Long
  If Which = BOOT_UEFI Then BootPlatform = PLATFORM_EFI Else BootPlatform = PLATFORM_BIOS
End Function

'The first entry for BIOS or UEFI, or -1.
Public Function FindEntry(Boot As BOOT_SETUP, ByVal Which As Long) As Long
  Dim i As Long
  FindEntry = -1
  For i = 0 To (Boot.EntryCount - 1)
    If Boot.Entries(i).Platform = BootPlatform(Which) Then
      FindEntry = i
      Exit Function
    End If
  Next i
End Function

'The data of an image's boot image. "" or why not.
Public Function ReadBootData(Image As IsoImage, ByVal Which As Long, b() As Byte) As String
  Dim boot As BOOT_SETUP, i As Long
  Image.GetBoot boot
  i = FindEntry(boot, Which)
  If i < 0 Then
    ReadBootData = "There is no such boot image."
  ElseIf Not (boot.Entries(i).NewData Is Nothing) Then
    boot.Entries(i).NewData.GetData b
  ElseIf boot.Entries(i).Length < 1 Then
    ReadBootData = "The boot image lies outside the ISO."
  ElseIf boot.Entries(i).Length > MAX_BOOT_BYTES Then
    ReadBootData = "The boot image is too large (over 256 MiB)."
  ElseIf Not Image.ReadBytes((boot.Entries(i).Sector * ISO_SECTOR), CLng(boot.Entries(i).Length), b) Then
    ReadBootData = "The boot image could not be read."
  End If
End Function

'The boot image of another ISO, to be put into this one. "" or why not.
Public Function BootFromImage(Image As IsoImage, ByVal Which As Long, Result As BootSource) As String
  Dim b() As Byte
  BootFromImage = ReadBootData(Image, Which, b)
  If Len(BootFromImage) > 0 Then Exit Function
  Set Result = BootWithData(Image, Which, b)
  Result.Origin = Mid$(Image.Path, (InStrRev(Image.Path, "\") + 1))
End Function

'The boot image that Image has, started in the same way, with the data b (its own, or with other files in it).
Public Function BootWithData(Image As IsoImage, ByVal Which As Long, b() As Byte) As BootSource
  Dim boot As BOOT_SETUP, s As BootSource
  Image.GetBoot boot
  Set s = New BootSource
  With boot.Entries(FindEntry(boot, Which))
    s.Media = .Media
    s.LoadSegment = .LoadSegment
    s.SystemType = .SystemType
    s.SectorCount = .SectorCount
    s.InfoTable = .InfoTable
    s.Grub2Info = .Grub2Info
  End With
  s.SetData b
  If (Which = BOOT_UEFI) And (boot.Entries(FindEntry(boot, Which)).Length <> s.Size) Then s.SectorCount = CountFor(s.Size)
  'It gets no file here, so without a boot info table only the count can tell how long it is.
  If (Which = BOOT_BIOS) And (s.Media = 0) And (Not s.InfoTable) And ((CCur(s.SectorCount) * 512) < s.Size) And (s.Size <= (MAX_LOAD * 512&)) Then s.SectorCount = CountFor(s.Size)
  Set BootWithData = s
End Function

'A boot image in a file on a disk. "" or why not.
Public Function BootFromFile(ByVal Path As String, ByVal Which As Long, Result As BootSource) As String
  Dim f As IsoFile, e As Long, b() As Byte, s As BootSource
  Set f = New IsoFile
  e = f.OpenFile(Path)
  If e <> 0 Then
    BootFromFile = ErrorText(e)
    Exit Function
  End If
  If (f.Size < 512) Or (f.Size > MAX_BOOT_BYTES) Then
    BootFromFile = "This is no boot image: it is " & IIf(f.Size < 512, "smaller than 512 bytes.", "larger than 256 MiB.")
    Exit Function
  End If
  If Not f.ReadBytes(0, CLng(f.Size), b) Then
    BootFromFile = ErrorText(f.LastError)
    Exit Function
  End If
  f.CloseFile
  Set s = New BootSource
  If Which = BOOT_UEFI Then
    If (b(0) = 77) And (b(1) = 90) Then
      BootFromFile = "This is a program for UEFI and not a boot image. ""Set up UEFI..."" makes a boot image from it."
      Exit Function
    End If
    If FatLength(b) = 0 Then
      BootFromFile = "This is no boot image for UEFI: that must hold a FAT file system."
      Exit Function
    End If
    s.SectorCount = CountFor(UBound(b) + 1)
  Else
    If (b(0) = 77) And (b(1) = 90) Then
      BootFromFile = "This is a Windows or DOS program and not a boot image for a BIOS."
      Exit Function
    End If
    'A floppy image is shown to the PC as a floppy drive.
    Select Case (UBound(b) + 1)
      Case 1228800
        s.Media = 1
      Case 1474560
        s.Media = 2
      Case 2949120
        s.Media = 3
    End Select
    If s.Media > 0 Then
      s.SectorCount = 1
    Else
      s.InfoTable = (HasText(b, "ISOLINUX") Or HasText(b, "GRUB"))
      s.Grub2Info = (HasText(b, "GRUB") And (Not HasText(b, "ISOLINUX")) And ((UBound(b) + 1) >= 2560))
      If s.InfoTable Then
        s.SectorCount = LOAD_SECTORS
      ElseIf (UBound(b) + 1) > (MAX_LOAD * 512&) Then
        BootFromFile = "This is no boot image for a BIOS: it is too large to be loaded, and it is neither isolinux, GRUB nor the image of a floppy disk."
        Exit Function
      Else
        s.SectorCount = CountFor(UBound(b) + 1)
      End If
    End If
  End If
  s.Origin = Mid$(Path, (InStrRev(Path, "\") + 1))
  s.SetData b
  Set Result = s
End Function

'The catalog's sector count for a whole boot image; 0 ("up to the end") when the field is too small for it.
Public Function CountFor(ByVal Bytes As Currency) As Long
  Bytes = -Int(-(Bytes / 512))
  If Bytes <= 65535 Then CountFor = CLng(Bytes)
End Function

Public Function HasText(b() As Byte, ByVal Text As String, Optional ByVal Wide As Boolean = False) As Boolean
  Dim s As String
  s = b
  If Not Wide Then Text = StrConv(Text, vbFromUnicode)
  HasText = (InStrB(1, s, Text, vbBinaryCompare) > 0)
End Function

'The files a boot image is known to load that Image does not have: "\bootmgr, \boot\bcd", or "".
Public Function MissingFiles(Source As BootSource, ByVal Which As Long, Image As IsoImage) As String
  Dim b() As Byte, a() As String, i As Long, s As String
  Source.GetData b
  If Which = BOOT_UEFI Then
    If HasText(b, "\EFI\Microsoft\Boot", True) Then s = "\efi\microsoft\boot\bcd;\boot\boot.sdi;\sources\boot.wim"
  ElseIf HasText(b, "ISOLINUX") Then
    s = "\isolinux\isolinux.cfg|\boot\isolinux\isolinux.cfg|\isolinux.cfg|\boot\syslinux\isolinux.cfg|\syslinux\isolinux.cfg|\isolinux\syslinux.cfg|\boot\syslinux\syslinux.cfg|\syslinux\syslinux.cfg|\syslinux.cfg"
    If HasText(b, "ldlinux.c32") Then s = (s & ";\isolinux\ldlinux.c32|\boot\isolinux\ldlinux.c32|\ldlinux.c32|\boot\syslinux\ldlinux.c32|\syslinux\ldlinux.c32")
  ElseIf HasText(b, "GRUB") Then
    s = "\boot\grub\grub.cfg|\boot\grub2\grub.cfg|\grub\grub.cfg|\boot\grub\menu.lst"
  ElseIf HasText(b, "BOOTMGR") Then
    s = "\bootmgr;\boot\bcd;\boot\boot.sdi;\sources\boot.wim"
  ElseIf HasText(b, "SETUPLDR") Then
    s = "\i386\setupldr.bin|\amd64\setupldr.bin|\ia64\setupldr.bin"
  End If
  If Len(s) = 0 Then Exit Function
  a = Split(s, ";")
  s = ""
  For i = 0 To UBound(a)
    If Not HasOneOf(Image, a(i)) Then s = (s & ", " & Split(a(i), "|")(0))
  Next i
  MissingFiles = Mid$(s, 3)
End Function

Private Function HasOneOf(Image As IsoImage, ByVal Paths As String) As Boolean
  Dim a() As String, i As Long
  a = Split(Paths, "|")
  For i = 0 To UBound(a)
    If FindFile(Image, a(i)) >= 0 Then
      HasOneOf = True
      Exit Function
    End If
  Next i
End Function

'The file with a path in the image as it is now, in capitals or not; -1 = none.
Public Function FindFile(Image As IsoImage, ByVal Path As String) As Long
  Dim a() As String, i As Long, c As Long
  FindFile = -1
  a = Split(Mid$(Path, 2), "\")
  For i = 0 To UBound(a)
    c = Image.FirstChild(c)
    Do While c >= 0
      If StrComp(Image.NodeName(c), a(i), vbTextCompare) = 0 Then
        If (Image.NodeKind(c) = nkFolder) = (i < UBound(a)) Then Exit Do
      End If
      c = Image.NextSibling(c)
    Loop
    If c < 0 Then Exit Function
  Next i
  FindFile = c
End Function
