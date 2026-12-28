Attribute VB_Name = "modFat"
Option Explicit

'Makes a boot image for UEFI (WORKPLAN T3.2): a FAT12 or FAT16 file system in memory with given files and folders.
'It has no partition table, as UEFI expects it in the boot catalog. All data lie in one piece, in the order of the
'items; names that are not plain 8.3 names get long ones.

Public Type FAT_ITEM
  Name As String
  Parent As Long          'the item of the folder it is in, which comes before it; -1 = the root
  IsFolder As Boolean
  Size As Currency
  HasDate As Boolean
  Modified As Date        'UTC
  Path As String          'the data: a file on a disk ("\\?\C:\..."), or when "" the file Node of the image
  Node As Long
End Type

Private Type SYSTEMTIME
  wYear As Integer
  wMonth As Integer
  wDayOfWeek As Integer
  wDay As Integer
  wHour As Integer
  wMinute As Integer
  wSecond As Integer
  wMilliseconds As Integer
End Type

Private Type FAT_PLACE
  ShortName As String     '11 characters
  LongEntries As Long
  FirstCluster As Long
  Clusters As Long
  Entries As Long         'a folder: how many directory entries are in it
  Used As Long            'while the entries are written
End Type

Private Const SECTOR As Long = 512
Private Const MIB As Long = 1048576
Private Const MAX_MIB As Long = 256        'MAX_BOOT_BYTES
Private Const COPY_BLOCK As Long = 1048576
Private Const SHORT_CHARS As String = "ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789$%'-_@~`!(){}^#&"

Private Declare Function SystemTimeToTzSpecificLocalTime Lib "kernel32" (ByVal lpTimeZone As Long, lpUniversalTime As SYSTEMTIME, lpLocalTime As SYSTEMTIME) As Long
Private Declare Function TzSpecificLocalTimeToSystemTime Lib "kernel32" (ByVal lpTimeZone As Long, lpLocalTime As SYSTEMTIME, lpUniversalTime As SYSTEMTIME) As Long
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, Source As Any, ByVal Length As Long)

Private m_Place() As FAT_PLACE
Private m_RootEntries As Long
Private m_RootUsed As Long
Private m_FatSectors As Long
Private m_RootStart As Long       'sectors
Private m_DataStart As Long
Private m_ClusterBytes As Long
Private m_ClusterCount As Long
Private m_SizeMiB As Long

'How large the image will be, in MiB; 0 when it would be too large.
Public Function FatSize(Items() As FAT_ITEM, ByVal Count As Long) As Long
  If Len(PlaceItems(Items, Count)) = 0 Then FatSize = m_SizeMiB
End Function

'The image in b. "" or why it cannot be made.
Public Function FatBuild(Items() As FAT_ITEM, ByVal Count As Long, Image As IsoImage, b() As Byte) As String
  Dim i As Long, k As Long, p As Long, fat16 As Boolean
  FatBuild = PlaceItems(Items, Count)
  If Len(FatBuild) > 0 Then Exit Function
  fat16 = (m_ClusterCount >= 4085)
  ReDim b(0 To ((m_SizeMiB * MIB) - 1))
  WriteBootSector b, fat16
  'The table: each file and folder is a chain of clusters that follow each other.
  SetFat b, fat16, 0, &HFFF8&
  SetFat b, fat16, 1, &HFFFF&
  For i = 0 To (Count - 1)
    For k = 0 To (m_Place(i).Clusters - 1)
      p = (m_Place(i).FirstCluster + k)
      SetFat b, fat16, p, IIf(k = (m_Place(i).Clusters - 1), &HFFFF&, (p + 1))
    Next k
  Next i
  CopyMemory b((1 + m_FatSectors) * SECTOR), b(SECTOR), (m_FatSectors * SECTOR)
  For i = 0 To (Count - 1)
    If Items(i).IsFolder Then
      WriteEntry b, i, ".          ", 16, m_Place(i).FirstCluster, 0, Items(i)
      k = 0
      If Items(i).Parent >= 0 Then k = m_Place(Items(i).Parent).FirstCluster
      WriteEntry b, i, "..         ", 16, k, 0, Items(i)
    End If
    If m_Place(i).LongEntries > 0 Then WriteLongName b, Items(i).Parent, Items(i).Name, i
    WriteEntry b, Items(i).Parent, m_Place(i).ShortName, IIf(Items(i).IsFolder, 16, 32), m_Place(i).FirstCluster, IIf(Items(i).IsFolder, 0@, Items(i).Size), Items(i)
    If (Not Items(i).IsFolder) And (Items(i).Size > 0) Then
      If Not CopyData(b, ClusterPos(m_Place(i).FirstCluster), Items(i), Image) Then
        FatBuild = ("The data of " & Items(i).Name & " cannot be read.")
        Exit Function
      End If
    End If
  Next i
End Function

'--- The plan ---

Private Function PlaceItems(Items() As FAT_ITEM, ByVal Count As Long) As String
  Dim i As Long, names As Collection, total As Currency, need As Currency, per As Long, sectors As Long, k As Long
  ReDim m_Place(0 To IIf(Count > 0, (Count - 1), 0))
  Set names = New Collection
  m_RootEntries = 0
  m_RootUsed = 0
  For i = 0 To (Count - 1)
    If Not PlaceName(Items(i), i, names) Then
      PlaceItems = ("There are two files named " & Items(i).Name & " in one folder.")
      Exit Function
    End If
    k = (1 + m_Place(i).LongEntries)
    If Items(i).Parent < 0 Then
      m_RootEntries = (m_RootEntries + k)
    Else
      m_Place(Items(i).Parent).Entries = (m_Place(Items(i).Parent).Entries + k)
    End If
    If Items(i).IsFolder Then m_Place(i).Entries = 2 Else total = (total + Items(i).Size)
  Next i
  PlaceItems = "The files are too large for a boot image: it can have 256 MiB."
  If total > (CCur(MAX_MIB) * MIB) Then Exit Function
  If m_RootEntries > 65520 Then Exit Function
  m_RootEntries = IIf(m_RootEntries < 512, 512, (-Int(-(m_RootEntries / 16)) * 16))
  'The smallest size in whole MiB that holds everything. The cluster size goes with it so that the number of clusters
  'stays away from 4085 and 65525, where the type of FAT changes and systems have counted differently.
  For m_SizeMiB = IIf(total < MIB, 1, Int(total / MIB)) To MAX_MIB
    Select Case m_SizeMiB
      Case 1
        per = 1
      Case Is <= 3
        per = 2
      Case Is <= 7
        per = 4
      Case Is <= 15
        per = 8
      Case Is <= 120
        per = 4
      Case Else
        per = 8
    End Select
    m_ClusterBytes = (per * SECTOR)
    sectors = (m_SizeMiB * 2048&)
    k = (sectors \ per)
    If (m_SizeMiB <= 15) Then m_FatSectors = -Int(-(((k + 2) * 1.5) / SECTOR)) Else m_FatSectors = -Int(-(((k + 2) * 2) / SECTOR))
    m_RootStart = (1 + (2 * m_FatSectors))
    m_DataStart = (m_RootStart + -Int(-((m_RootEntries * 32) / SECTOR)))
    m_ClusterCount = ((sectors - m_DataStart) \ per)
    need = 0
    For i = 0 To (Count - 1)
      If Items(i).IsFolder Then
        m_Place(i).Clusters = -Int(-((m_Place(i).Entries * 32@) / m_ClusterBytes))
      Else
        m_Place(i).Clusters = -Int(-(Items(i).Size / m_ClusterBytes))
      End If
      m_Place(i).FirstCluster = IIf(m_Place(i).Clusters > 0, CLng(need + 2), 0)
      need = (need + m_Place(i).Clusters)
    Next i
    If need <= m_ClusterCount Then
      PlaceItems = ""
      Exit Function
    End If
  Next m_SizeMiB
End Function

'Gives an item its short name. False when its folder has a file of that name already.
Private Function PlaceName(Item As FAT_ITEM, ByVal Index As Long, Names As Collection) As Boolean
  Item.Name = SafeFileName(Item.Name)
  PlaceName = FatShortName(Item.Name, CStr(Item.Parent), Names, m_Place(Index).ShortName, m_Place(Index).LongEntries)
End Function

'The short name for Name (11 characters) and how many entries a long one takes besides (0 = none is needed). Names
'holds those there are, with Folder before each. False when the folder has a file of that name already.
Public Function FatShortName(ByVal Name As String, ByVal Folder As String, Names As Collection, Short As String, LongEntries As Long) As Boolean
  Dim stem As String, ext As String, p As Long, p2 As Long, n As Long, s As String, tail As String
  LongEntries = 0
  If Not Fresh(Names, ("L" & Folder & "|" & NameKey(Name))) Then Exit Function
  FatShortName = True
  s = UCase$(Name)
  p = InStrRev(s, ".")
  If p > 0 Then
    stem = Left$(s, (p - 1))
    ext = Mid$(s, (p + 1))
  Else
    stem = s
  End If
  If (Len(stem) >= 1) And (Len(stem) <= 8) And (Len(ext) <= 3) And ((p = 0) Or (Len(ext) > 0)) Then
    If (CleanShort(stem) = stem) And (CleanShort(ext) = ext) Then
      If Fresh(Names, ("S" & Folder & "|" & stem & "." & ext)) Then
        Short = Padded(stem, ext)
        If s <> Name Then LongEntries = LongCount(Name)
        Exit Function
      End If
    End If
  End If
  stem = CleanShort(Replace$(Replace$(stem, " ", ""), ".", ""))
  ext = Left$(CleanShort(Replace$(ext, " ", "")), 3)
  If Len(stem) = 0 Then stem = "_"
  Do
    n = (n + 1)
    If n = 5 Then
      'Many names that start alike: four digits made from the whole name keep the search short.
      p = 0
      For p2 = 1 To Len(Name)
        p = (((p * 31) + (AscW(Mid$(Name, p2, 1)) And &HFFFF&)) And &HFFFF&)
      Next p2
      stem = (Left$(stem, 2) & Right$(("000" & Hex$(p)), 4))
    End If
    tail = ("~" & CStr(IIf(n < 5, n, (n - 4))))
    s = (Left$(stem, (8 - Len(tail))) & tail)
  Loop Until Fresh(Names, ("S" & Folder & "|" & s & "." & ext))
  Short = Padded(s, ext)
  LongEntries = LongCount(Name)
End Function

'A short name that is in the folder already; "README  TXT" and the long one.
Public Sub FatKnownName(ByVal Name As String, ByVal Short As String, ByVal Folder As String, Names As Collection)
  Call Fresh(Names, ("L" & Folder & "|" & NameKey(Name)))
  Call Fresh(Names, ("S" & Folder & "|" & RTrim$(Left$(Short, 8)) & "." & RTrim$(Mid$(Short, 9, 3))))
End Sub

Private Function Fresh(Names As Collection, Key As String) As Boolean
  On Error Resume Next
  Names.Add 0&, Key
  Fresh = (Err.Number = 0)
  On Error GoTo 0
End Function

Private Function CleanShort(ByVal Text As String) As String
  Dim i As Long
  For i = 1 To Len(Text)
    If InStr(1, SHORT_CHARS, Mid$(Text, i, 1), vbBinaryCompare) = 0 Then Mid$(Text, i, 1) = "_"
  Next i
  CleanShort = Text
End Function

Private Function Padded(ByVal Stem As String, ByVal Ext As String) As String
  Padded = (Left$((Stem & Space$(8)), 8) & Left$((Ext & Space$(3)), 3))
End Function

Private Function LongCount(ByVal Name As String) As Long
  LongCount = ((Len(Name) + 12) \ 13)
End Function

'--- Writing ---

Private Function ClusterPos(ByVal Cluster As Long) As Long
  ClusterPos = ((m_DataStart * SECTOR) + ((Cluster - 2) * m_ClusterBytes))
End Function

Private Sub WriteBootSector(b() As Byte, ByVal Fat16 As Boolean)
  Dim n As Long
  n = (m_SizeMiB * 2048&)
  b(0) = &HEB
  b(1) = &H3C
  b(2) = &H90
  PutBytes b, 3, "MSDOS5.0"
  PutU16 b, 11, SECTOR
  b(13) = (m_ClusterBytes \ SECTOR)
  PutU16 b, 14, 1
  b(16) = 2
  PutU16 b, 17, m_RootEntries
  If n < 65536 Then PutU16 b, 19, n Else PutU32 b, 32, n
  b(21) = &HF8
  PutU16 b, 22, m_FatSectors
  PutU16 b, 24, 63
  PutU16 b, 26, 255
  b(36) = &H80
  b(38) = &H29
  PutU32 b, 39, FatSerial()
  PutBytes b, 43, "NO NAME    "
  PutBytes b, 54, IIf(Fat16, "FAT16   ", "FAT12   ")
  'A PC with a BIOS that starts this waits here.
  b(62) = &HEB
  b(63) = &HFE
  b(510) = &H55
  b(511) = &HAA
End Sub

'A serial number for a new volume, from the date and time.
Public Function FatSerial() As Currency
  Dim t As Double
  t = CDbl(UtcNow())
  FatSerial = Int((t - Int(t / 40000) * 40000) * 86400)
End Function

Private Sub SetFat(b() As Byte, ByVal Fat16 As Boolean, ByVal Cluster As Long, ByVal Value As Long)
  Dim p As Long
  If Fat16 Then
    PutU16 b, (SECTOR + (Cluster * 2)), Value
    Exit Sub
  End If
  Value = (Value And &HFFF)
  p = (SECTOR + ((Cluster * 3) \ 2))
  If (Cluster And 1) = 0 Then
    b(p) = (Value And 255)
    b(p + 1) = ((b(p + 1) And &HF0) Or (Value \ 256))
  Else
    b(p) = ((b(p) And 15) Or ((Value And 15) * 16))
    b(p + 1) = (Value \ 16)
  End If
End Sub

'Where the next entry of a folder goes (-1 = the root).
Private Function NextEntry(ByVal Folder As Long) As Long
  If Folder < 0 Then
    NextEntry = ((m_RootStart * SECTOR) + (m_RootUsed * 32))
    m_RootUsed = (m_RootUsed + 1)
  Else
    NextEntry = (ClusterPos(m_Place(Folder).FirstCluster) + (m_Place(Folder).Used * 32))
    m_Place(Folder).Used = (m_Place(Folder).Used + 1)
  End If
End Function

Private Sub WriteEntry(b() As Byte, ByVal Folder As Long, ByVal ShortName As String, ByVal Attributes As Long, ByVal Cluster As Long, ByVal Size As Currency, Item As FAT_ITEM)
  PutFatEntry b, NextEntry(Folder), ShortName, Attributes, Cluster, Size, Item.HasDate, Item.Modified
End Sub

'One entry of a folder at byte p.
Public Sub PutFatEntry(b() As Byte, ByVal p As Long, ByVal ShortName As String, ByVal Attributes As Long, ByVal Cluster As Long, ByVal Size As Currency, ByVal HasDate As Boolean, ByVal Modified As Date)
  Dim d As Long, t As Long
  PutBytes b, p, ShortName
  b(p + 11) = Attributes
  FatDate IIf(HasDate, Modified, UtcNow()), d, t
  PutU16 b, (p + 14), t
  PutU16 b, (p + 16), d
  PutU16 b, (p + 18), d
  PutU16 b, (p + 22), t
  PutU16 b, (p + 24), d
  PutU16 b, (p + 26), Cluster
  PutU32 b, (p + 28), Size
End Sub

'The entries of the long name stand before the short one, the last part first.
Private Sub WriteLongName(b() As Byte, ByVal Folder As Long, ByVal Name As String, ByVal Index As Long)
  Dim i As Long
  For i = m_Place(Index).LongEntries To 1 Step -1
    PutFatLong b, NextEntry(Folder), Name, m_Place(Index).ShortName, i, m_Place(Index).LongEntries
  Next i
End Sub

'Entry Number of the Count that hold a long name, at byte p.
Public Sub PutFatLong(b() As Byte, ByVal p As Long, ByVal Name As String, ByVal ShortName As String, ByVal Number As Long, ByVal Count As Long)
  Dim k As Long, c As Long, sum As Long, at As Long, s(0 To 10) As Byte
  PutBytes s, 0, ShortName
  sum = FatNameSum(s, 0)
  b(p) = (Number Or IIf(Number = Count, 64, 0))
  b(p + 11) = 15
  b(p + 13) = sum
  For k = 0 To 12
    at = (((Number - 1) * 13) + k + 1)
    If at <= Len(Name) Then
      c = (AscW(Mid$(Name, at, 1)) And &HFFFF&)
    ElseIf at = (Len(Name) + 1) Then
      c = 0
    Else
      c = &HFFFF&
    End If
    PutU16 b, (p + LongCharAt(k)), c
  Next k
End Sub

'FAT has local time from 1980 to 2107, in steps of two seconds.
Public Sub FatDate(ByVal Utc As Date, DatePart As Long, TimePart As Long)
  Dim u As SYSTEMTIME, t As SYSTEMTIME
  If (Year(Utc) < 1980) Or (Year(Utc) > 2106) Then Utc = UtcNow()
  u.wYear = Year(Utc)
  u.wMonth = Month(Utc)
  u.wDay = Day(Utc)
  u.wHour = Hour(Utc)
  u.wMinute = Minute(Utc)
  u.wSecond = Second(Utc)
  If SystemTimeToTzSpecificLocalTime(0&, u, t) = 0 Then t = u
  If t.wYear < 1980 Then t = u
  DatePart = (((CLng(t.wYear) - 1980) * 512) + (t.wMonth * 32&) + t.wDay)
  TimePart = ((t.wHour * 2048&) + (t.wMinute * 32&) + (t.wSecond \ 2))
End Sub

'And back. False when it is no date.
Public Function FatToUtc(ByVal DatePart As Long, ByVal TimePart As Long, Result As Date) As Boolean
  Dim t As SYSTEMTIME, u As SYSTEMTIME, d As Date
  If Not MakeDate(((DatePart \ 512) + 1980), ((DatePart \ 32) And 15), (DatePart And 31), (TimePart \ 2048), ((TimePart \ 32) And 63), ((TimePart And 31) * 2), 0, d) Then Exit Function
  t.wYear = Year(d)
  t.wMonth = Month(d)
  t.wDay = Day(d)
  t.wHour = Hour(d)
  t.wMinute = Minute(d)
  t.wSecond = Second(d)
  If TzSpecificLocalTimeToSystemTime(0&, t, u) = 0 Then u = t
  Result = (DateSerial(u.wYear, u.wMonth, u.wDay) + TimeSerial(u.wHour, u.wMinute, u.wSecond))
  FatToUtc = True
End Function

Private Function CopyData(b() As Byte, ByVal At As Long, Item As FAT_ITEM, Image As IsoImage) As Boolean
  Dim f As IsoFile, pos As Currency, n As Long, t() As Byte
  If Len(Item.Path) > 0 Then
    Set f = New IsoFile
    If f.OpenFile(Item.Path) <> 0 Then Exit Function
    'It must be the file that was looked at.
    If f.Size = Item.Size Then CopyData = f.ReadInto(0, CLng(Item.Size), b, At)
    f.CloseFile
    Exit Function
  End If
  ReDim t(0 To (COPY_BLOCK - 1))
  Do While pos < Item.Size
    If (Item.Size - pos) < COPY_BLOCK Then n = CLng(Item.Size - pos) Else n = COPY_BLOCK
    If Not Image.ReadData(Item.Node, pos, n, t) Then
      Image.ReleaseSource
      Exit Function
    End If
    CopyMemory b(At + CLng(pos)), t(0), n
    pos = (pos + n)
  Loop
  Image.ReleaseSource
  CopyData = True
End Function
