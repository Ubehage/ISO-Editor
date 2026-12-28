VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "IsoImage"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'An open ISO image: its file systems and one tree of files and folders, with the place of each one's data in
'the image (WORKPLAN T1.1). modIso9660.bas and modUdf.bas read the file systems and fill the tree through the
'Friend members. Which one gives the tree: UDF (Windows images keep their real files there), else Rock Ridge,
'else Joliet, else plain ISO 9660. An image of a floppy disk has FAT12 or FAT16 instead (modFatRead.bas, WORKPLAN T6.1).
'What an image says is never trusted: every position and length is checked, and what cannot be right becomes
'a warning (the rest is still shown) or, when nothing can be shown, ErrText.

Private Const MAX_NODES As Long = 4000000
Private Const MAX_WARNINGS As Long = 200
Private Const NEW_BYTES As Currency = 921600   'about what a new image takes with nothing in it

'What a change can be taken back with: the node as it was (its place in the tree does not count: nodes are never
'moved or taken out, only marked). Node -1 is the label, -2 and -3 are the BIOS and the UEFI boot image.
Private Type EDIT_STEP
  Node As Long
  Data As ISO_NODE
  Boot As BootSource
End Type

'The steps of one thing the user did.
Private Type EDIT_GROUP
  FirstStep As Long
  Text As String
End Type

Private Type RAW_SECTOR
  Have As Boolean
  B() As Byte
End Type

Private Const FLAG_ALIVE As Byte = 1    'neither the node nor a folder it is in is removed
Private Const FLAG_MARKED As Byte = 2   'it is changed, or something in it is

Private m_File As IsoFile
Private m_Nodes() As ISO_NODE
Private m_NodeCount As Long
Private m_Extents() As ISO_EXTENT
Private m_ExtentCount As Long
Private m_Warnings As Collection
Private m_WarningCount As Long
Private m_FileCount As Long
Private m_FolderCount As Long
Private m_ErrText As String

Private m_Tree As IsoTree         'the file system the tree is from
Private m_HasIso As Boolean
Private m_HasJoliet As Boolean
Private m_HasRockRidge As Boolean
Private m_HasUdf As Boolean
Private m_UdfRevision As Long     '&H102 = 1.02
Private m_Label As String
Private m_IsoRoot As Currency     'byte position of the root record of the primary and the Joliet descriptor
Private m_JolietRoot As Currency
Private m_IsoBlock As Long
Private m_JolietBlock As Long
Private m_IsoLabel As String
Private m_JolietLabel As String
Private m_BootCatalog As Currency 'sector of the El Torito boot catalog, -1 = none
Private m_Boot As BOOT_SETUP
Private m_BootNew(0 To 1) As BootSource  'BIOS and UEFI: what is to replace the first entry; Nothing = no change
Private m_CdLosses As Collection
Private m_Losses As Collection    'what was read past and cannot be kept when the image is saved
Private m_Extensions As String    'Rock Ridge: the ER entries
Private m_UdfRaw(0 To 3) As RAW_SECTOR
Private m_UdfMaps As UDF_MAPS

Private m_Steps() As EDIT_STEP
Private m_StepCount As Long
Private m_Groups() As EDIT_GROUP
Private m_GroupCount As Long      'done; those up to m_GroupTotal were undone and can be done again
Private m_GroupTotal As Long
Private m_Flags() As Byte         'per node, once something has been changed
Private m_HasFlags As Boolean
Private m_FirstLabel As String
Private m_Unsaved As Boolean
Private m_NewSize As Currency
Private m_AddedCount As Long      'what the user did: a new folder counts once, with all that is in it
Private m_ReplacedCount As Long
Private m_RenamedCount As Long
Private m_DeletedCount As Long
Private m_OldData As Currency     'bytes of the files' data in the image; -1 = not counted yet
Private m_Source As IsoFile       'the file on a disk that is being read
Private m_DetachedPath As String
Private m_IsNew As Boolean        'made here and not saved yet: there is no file
Private m_Fat As FAT_VOLUME       'a floppy image (m_Tree = itFat), and what a new one starts with
Private m_Blank() As Byte
Private m_FatUsed As Currency     'bytes of its clusters that are taken
Private m_Name As String          'of an image in memory
Private m_CdBytes As Currency     'what its files take as an ISO, about; 0 = not counted yet
Private m_Cd As CdImage           'the image of a whole CD (WORKPLAN T6.3); Nothing = an ISO or a floppy image

Private Sub Class_Initialize()
  Set m_File = New IsoFile
  Set m_Source = New IsoFile
  Clear
End Sub

Private Sub Clear()
  Dim noFat As FAT_VOLUME, noBoot As BOOT_SETUP
  m_File.CloseFile
  m_Fat = noFat
  m_Boot = noBoot
  m_Boot.CatalogSector = -1
  Erase m_Blank
  m_FatUsed = 0
  m_Name = ""
  Set m_Cd = Nothing
  m_CdBytes = 0
  ClearTree
  Set m_Warnings = New Collection
  Set m_Losses = New Collection
  Set m_CdLosses = New Collection
  m_Extensions = ""
  Erase m_UdfRaw
  m_UdfMaps.Count = 0
  m_WarningCount = 0
  m_ErrText = ""
  m_Tree = itAuto
  m_HasIso = False
  m_HasJoliet = False
  m_HasRockRidge = False
  m_HasUdf = False
  m_UdfRevision = 0
  m_Label = ""
  m_BootCatalog = -1
  m_Source.CloseFile
  Erase m_Steps
  Erase m_Groups
  Erase m_Flags
  m_StepCount = 0
  m_GroupCount = 0
  m_GroupTotal = 0
  m_HasFlags = False
  m_Unsaved = False
  m_OldData = -1
  m_IsNew = False
  Set m_BootNew(0) = Nothing
  Set m_BootNew(1) = Nothing
End Sub

Private Sub ClearTree()
  ReDim m_Nodes(0 To 255)
  ReDim m_Extents(0 To 255)
  m_NodeCount = 0
  m_ExtentCount = 0
  m_FileCount = 0
  m_FolderCount = 0
End Sub

Public Sub CloseImage()
  Clear
End Sub

'An empty image that is not in a file yet. It gets the three file systems that together are read everywhere: UDF
'(files over 4 GB, any name), Joliet and ISO 9660 with short names (old systems and DOS).
Public Sub MakeNew(ByVal NewLabel As String)
  Dim n As ISO_NODE
  Clear
  m_IsNew = True
  m_HasUdf = True
  m_UdfRevision = &H102
  m_HasIso = True
  m_HasJoliet = True
  m_Tree = itUdf
  m_Label = NewLabel
  m_FirstLabel = NewLabel
  n.Parent = -1
  n.Kind = nkFolder
  n.HasDate = True
  n.Modified = UtcNow()
  Call AddNode(n)
  ReadBootSetup
  m_NewSize = NEW_BYTES
End Sub

'An empty floppy image of Kib KiB that is not in a file yet.
Public Sub MakeNewFloppy(ByVal Kib As Long)
  Dim n As ISO_NODE
  Clear
  m_IsNew = True
  m_Tree = itFat
  FatBlank Kib, m_Fat, m_Blank
  n.Parent = -1
  n.Kind = nkFolder
  Call AddNode(n)
  m_NewSize = m_Fat.Size
End Sub

'Opens an image and reads its tree; Want asks for one file system (itAuto: the best one there is). False when
'nothing can be shown: ErrText says why, and the image is closed again.
Public Function OpenImage(ByVal Path As String, Optional ByVal Want As IsoTree = itAuto) As Boolean
  Dim e As Long
  Clear
  e = OpenAny(Path)
  If e > 0 Then
    m_ErrText = ("The file could not be opened: " & ErrorText(e))
  ElseIf e = 0 Then
    OpenImage = ReadOpened(Want)
  End If
End Function

'The file, or the CD it is the image of. Returns 0, the Windows error, or -1 (m_ErrText).
Private Function OpenAny(ByVal Path As String) As Long
  Dim cd As CdImage, s As String
  On Error GoTo Failed
  Set cd = New CdImage
  Select Case cd.OpenCd(Path)
    Case 1
      If cd.HasData Then
        m_File.OpenCd cd, Path
      Else
        s = "This CD has audio tracks only, and no files."
      End If
      Set m_Cd = cd
    Case -1
      s = cd.ErrText
    Case Else
      On Error GoTo 0
      OpenAny = m_File.OpenFile(Path)
      Exit Function
  End Select
Done:
  If Len(s) > 0 Then
    m_ErrText = s
    OpenAny = -1
  End If
  Exit Function
Failed:
  s = ("The CD image is damaged and could not be read (" & Err.Description & ").")
  Resume Done
End Function

'The CD this is the image of, or Nothing. It is there after an audio CD could not be opened, too.
Friend Property Get Cd() As CdImage
  Set Cd = m_Cd
End Property

'The same for an image in memory: the boot image of an ISO (WORKPLAN T6.2). Name is what to call it.
Friend Function OpenBytes(b() As Byte, ByVal Name As String) As Boolean
  Clear
  m_File.OpenBytes b
  m_Name = Name
  OpenBytes = ReadOpened(itAuto)
End Function

Private Function ReadOpened(ByVal Want As IsoTree) As Boolean
  Dim s As String, why As String, keep As CdImage
  On Error GoTo Failed
  s = ScanDescriptors()
  If Len(s) = 0 Then
    s = ReadTree(Want)
  ElseIf FatDetect(Me, m_File.Size, m_Fat, why) Then
    m_Tree = itFat
    s = ReadFat(Me, m_Fat)
  ElseIf Len(why) > 0 Then
    s = why
  End If
  On Error GoTo 0
Done:
  If Len(s) = 0 Then
    If m_Tree = itFat Then
      m_Label = TrimField(OemText(Left$(m_Fat.LabelRaw, FAT_LABEL_CHARS)))
      CountFat
    Else
      ReadBootSetup
    End If
    m_FirstLabel = m_Label
    If Not (m_Cd Is Nothing) Then CheckCd
    m_NewSize = ImageBytes()
    If m_WarningCount > MAX_WARNINGS Then m_Warnings.Add ("... and " & CStr(m_WarningCount - MAX_WARNINGS) & " more")
    ReadOpened = True
  Else
    'Its audio tracks can still be exported.
    Set keep = m_Cd
    Clear
    Set m_Cd = keep
    m_ErrText = s
  End If
  Exit Function
Failed:
  'The checks above should have caught it: an image must never end the program.
  s = ("The image is damaged and could not be read (" & Err.Description & ").")
  Resume Done
End Function

'What an ISO has no place for: audio tracks, and files in the larger sectors of Video CDs.
Private Sub CheckCd()
  Dim i As Long, n As Long, first As String
  For i = 0 To (m_NodeCount - 1)
    If (m_Nodes(i).Kind = nkFile) And (m_Nodes(i).ExtentCount > 0) Then
      If (m_Extents(m_Nodes(i).FirstExtent).Pos >= 0) And (m_Extents(m_Nodes(i).FirstExtent).Pos < m_File.Size) Then
        If m_Cd.IsForm2(CLng(Int(m_Extents(m_Nodes(i).FirstExtent).Pos / ISO_SECTOR))) Then
          If n = 0 Then first = NodePath(i)
          n = (n + 1)
        End If
      End If
    End If
  Next i
  If n > 0 Then
    AddWarning (IIf(n = 1, "1 file is", (CStr(n) & " files are")) & " stored in the larger sectors of Video CDs (Mode 2 Form 2), for example " & first & ". Only a part of each sector can be read here: such files come out damaged.")
    NoteCdLoss "files in the larger sectors of Video CDs (Mode 2 Form 2): they will be damaged"
  End If
  If m_Cd.AudioCount > 0 Then NoteCdLoss (IIf(m_Cd.AudioCount = 1, "the audio track", ("the " & CStr(m_Cd.AudioCount) & " audio tracks")) & " of the CD. ""Extract..."" makes MP3 or WAV files of " & IIf(m_Cd.AudioCount = 1, "it", "them"))
End Sub

Private Sub NoteCdLoss(ByVal Text As String)
  NoteLoss Text
  m_CdLosses.Add Text
End Sub

'A boot setup too damaged to read must not keep the files from being shown.
Private Sub ReadBootSetup()
  On Error GoTo Failed
  ReadBoot Me, m_BootCatalog, m_Boot
  Exit Sub
Failed:
  AddWarning ("The boot setup is damaged (" & Err.Description & ").")
End Sub

'The volume descriptors from sector 16 on: ISO 9660, Joliet, El Torito, and the marks of UDF.
Private Function ScanDescriptors() As String
  Dim b() As Byte, i As Long, id As String, ended As Boolean, e As String, last As Long
  m_IsoRoot = -1
  m_JolietRoot = -1
  If m_File.Size < (17@ * ISO_SECTOR) Then
    ScanDescriptors = "This is not an ISO image or a floppy image: the file is too small."
    Exit Function
  End If
  last = 127
  If Not (m_Cd Is Nothing) Then last = m_Cd.DescriptorEnd
  For i = 16 To last
    If Not m_File.ReadBytes((CCur(i) * ISO_SECTOR), ISO_SECTOR, b) Then Exit For
    id = ByteText(b, 1, 5)
    Select Case id
      Case "CD001"
        If Not ended Then
          Select Case b(0)
            Case 0
              If Left$(ByteText(b, 7, 32), 23) = "EL TORITO SPECIFICATION" Then m_BootCatalog = U32(b, 71)
            Case 1
              If m_IsoRoot < 0 Then
                m_IsoRoot = ((CCur(i) * ISO_SECTOR) + 156)
                m_IsoBlock = U16(b, 128)
                m_IsoLabel = TrimField(ByteText(b, 40, 32))
              End If
            Case 2
              e = ByteText(b, 88, 3)
              If (m_JolietRoot < 0) And ((e = "%/@") Or (e = "%/C") Or (e = "%/E")) Then
                m_JolietRoot = ((CCur(i) * ISO_SECTOR) + 156)
                m_JolietBlock = U16(b, 128)
                m_JolietLabel = TrimField(WideText(b, 40, 32))
              End If
            Case 255
              ended = True
          End Select
        End If
      Case "NSR02", "NSR03"
        m_HasUdf = True
      Case "BEA01", "BOOT2", "CDW02"
      Case Else
        'Other sectors may lie between the end of ISO 9660's descriptors and UDF's.
        If id = "TEA01" Then Exit For
        If (Not ended) Or (i > 63) Then Exit For
    End Select
  Next i
  m_HasIso = (m_IsoRoot >= 0)
  m_HasJoliet = (m_JolietRoot >= 0)
  If m_HasIso Then m_HasRockRidge = IsoHasRockRidge(Me, m_IsoRoot, m_IsoBlock)
  If m_HasIso Or m_HasJoliet Or m_HasUdf Then Exit Function
  ScanDescriptors = "This is not an ISO image or a floppy image: no file system was found that ISOEditor can read (ISO 9660, UDF, FAT12, FAT16)."
End Function

Private Function ReadTree(ByVal Want As IsoTree) As String
  Dim t As Long, s As String, firstError As String
  For t = itUdf To itIso9660
    If (Want = itAuto) Or (Want = t) Then
      If HasTree(t) Then
        s = ReadOneTree(t)
        If Len(s) = 0 Then
          m_Tree = t
          Exit Function
        End If
        If Len(firstError) = 0 Then firstError = s
        AddWarning (TreeName(t) & " could not be read: " & s)
      End If
    End If
  Next t
  If Len(firstError) = 0 Then firstError = "The image does not have this file system."
  ReadTree = firstError
End Function

'A file system so damaged that reading it fails must not keep the next one from being tried.
Private Function ReadOneTree(ByVal t As IsoTree) As String
  On Error GoTo Failed
  ClearTree
  Select Case t
    Case itUdf
      ReadOneTree = ReadUdf(Me)
    Case itJoliet
      m_Label = m_JolietLabel
      ReadOneTree = ReadIso9660(Me, m_JolietRoot, m_JolietBlock, itJoliet)
    Case Else
      m_Label = m_IsoLabel
      ReadOneTree = ReadIso9660(Me, m_IsoRoot, m_IsoBlock, t)
  End Select
  Exit Function
Failed:
  ReadOneTree = ("it is damaged (" & Err.Description & ").")
End Function

Public Function HasTree(ByVal t As IsoTree) As Boolean
  Select Case t
    Case itUdf
      HasTree = m_HasUdf
    Case itRockRidge
      HasTree = m_HasRockRidge
    Case itJoliet
      HasTree = m_HasJoliet
    Case itIso9660
      HasTree = m_HasIso
    Case itFat
      HasTree = (m_Tree = itFat)
  End Select
End Function

Public Function TreeName(ByVal t As IsoTree) As String
  Select Case t
    Case itUdf
      TreeName = "UDF"
    Case itRockRidge
      TreeName = "Rock Ridge"
    Case itJoliet
      TreeName = "Joliet"
    Case itIso9660
      TreeName = "ISO 9660"
    Case itFat
      TreeName = IIf(m_Fat.Fat16, "FAT16", "FAT12")
  End Select
End Function

'--- What the image holds ---

'One field of a node, without copying the whole node.
Public Property Get NodeName(ByVal Index As Long) As String
  NodeName = m_Nodes(Index).Name
End Property

Public Property Get NodeKind(ByVal Index As Long) As IsoNodeKind
  NodeKind = m_Nodes(Index).Kind
End Property

Public Property Get NodeSize(ByVal Index As Long) As Currency
  NodeSize = m_Nodes(Index).Size
End Property

Public Property Get NodeParent(ByVal Index As Long) As Long
  NodeParent = m_Nodes(Index).Parent
End Property

'The files and folders in a folder, without the deleted ones.
Public Property Get FirstChild(ByVal Index As Long) As Long
  Index = m_Nodes(Index).FirstChild
  Do While Index >= 0
    If Not m_Nodes(Index).Removed Then Exit Do
    Index = m_Nodes(Index).NextSibling
  Loop
  FirstChild = Index
End Property

Public Property Get NextSibling(ByVal Index As Long) As Long
  Do
    Index = m_Nodes(Index).NextSibling
    If Index < 0 Then Exit Do
  Loop While m_Nodes(Index).Removed
  NextSibling = Index
End Property

Public Property Get IsOpen() As Boolean
  IsOpen = m_File.IsOpen
End Property

Public Property Get Path() As String
  Path = m_File.Path
End Property

'Made here and not saved yet.
Public Property Get IsNew() As Boolean
  IsNew = m_IsNew
End Property

'What to call it on the screen.
Public Property Get Title() As String
  If m_IsNew Then
    Title = "New image"
  ElseIf m_File.InMemory Then
    Title = m_Name
  Else
    Title = m_File.Path
  End If
End Property

Public Property Get Size() As Currency
  Size = m_File.Size
End Property

Public Property Get ErrText() As String
  ErrText = m_ErrText
End Property

Public Property Get Label() As String
  Label = m_Label
End Property

Public Property Get Tree() As IsoTree
  Tree = m_Tree
End Property

'"UDF 1.02 + ISO 9660 + Joliet".
Public Property Get SystemsText() As String
  Dim s As String
  If m_Tree = itFat Then
    SystemsText = (TreeName(itFat) & ", " & SizeText(m_Fat.Size) & " disk")
    Exit Property
  End If
  If m_HasUdf Then
    s = " + UDF"
    If m_UdfRevision > 0 Then s = (s & " " & Hex$(m_UdfRevision \ 256) & "." & Right$(("0" & Hex$(m_UdfRevision And 255)), 2))
  End If
  If m_HasIso Then s = (s & " + ISO 9660")
  If m_HasRockRidge Then s = (s & " + Rock Ridge")
  If m_HasJoliet Then s = (s & " + Joliet")
  SystemsText = Mid$(s, 4)
  If Not (m_Cd Is Nothing) Then SystemsText = (m_Cd.Format & ": " & SystemsText)
End Property

'A floppy image: FAT12 or FAT16.
Public Property Get IsFat() As Boolean
  IsFat = (m_Tree = itFat)
End Property

'How the Sectors view divides the image.
Public Property Get SectorBytes() As Long
  If m_Tree = itFat Then SectorBytes = m_Fat.SectorBytes Else SectorBytes = ISO_SECTOR
End Property

Friend Sub GetFat(v As FAT_VOLUME)
  v = m_Fat
End Sub

'What the files take on the disk of a floppy image, and what it holds.
Public Property Get FatUsed() As Currency
  FatUsed = m_FatUsed
End Property

Public Property Get FatCapacity() As Currency
  FatCapacity = (CCur(m_Fat.ClusterCount) * m_Fat.ClusterBytes)
End Property

'What is taken now, and after the changes. A folder that gets larger is not counted.
Private Sub CountFat()
  Dim i As Long, k As Long, n As Currency, c As Long
  c = m_Fat.ClusterBytes
  For i = 2 To (m_Fat.ClusterCount + 1)
    If m_Fat.Table(i) <> 0 Then n = (n + 1)
  Next i
  If m_HasFlags Then
    For i = 1 To (m_NodeCount - 1)
      With m_Nodes(i)
        If ((m_Flags(i) And FLAG_ALIVE) = 0) Or (Len(.Source) > 0) Then
          For k = .FirstExtent To ((.FirstExtent + .ExtentCount) - 1)
            n = (n + Int(-m_Extents(k).Length / c))
          Next k
        End If
        If (m_Flags(i) And FLAG_ALIVE) <> 0 Then
          If Len(.Source) > 0 Then
            n = (n - Int(-.Size / c))
          ElseIf .Added And (.Kind = nkFolder) Then
            n = (n + 1)
          End If
        End If
      End With
    Next i
  End If
  m_FatUsed = (n * c)
End Sub

Public Property Get UdfRevision() As Long
  UdfRevision = m_UdfRevision
End Property

Public Property Get LabelChanged() As Boolean
  LabelChanged = (StrComp(m_Label, m_FirstLabel, vbBinaryCompare) <> 0)
End Property

'Of those the ones of a CD, which are lost too when its bytes are saved as they are.
Public Property Get CdLosses() As Collection
  Set CdLosses = m_CdLosses
End Property

'The label's length when the image was opened: longer than others, it may stay so.
Public Property Get FirstLabelLength() As Long
  FirstLabelLength = Len(m_FirstLabel)
End Property

Public Property Get Losses() As Collection
  Set Losses = m_Losses
End Property

Public Property Get Extensions() As String
  Extensions = m_Extensions
End Property

Friend Function GetUdfRaw(ByVal Which As UdfRaw, b() As Byte) As Boolean
  If m_UdfRaw(Which).Have Then b = m_UdfRaw(Which).B
  GetUdfRaw = m_UdfRaw(Which).Have
End Function

'The file itself is closed and opened again while a saved image takes its place; everything else stays.
Public Sub DetachFile()
  If m_File.InMemory Then Exit Sub
  m_DetachedPath = m_File.Path
  m_File.CloseFile
End Sub

Public Function AttachFile() As Boolean
  If m_IsNew Or m_File.InMemory Then AttachFile = True Else AttachFile = (OpenAny(m_DetachedPath) = 0)
End Function

Public Property Get BootCatalog() As Currency
  BootCatalog = m_BootCatalog
End Property

'With the changes that are not saved yet.
Friend Sub GetBoot(Boot As BOOT_SETUP)
  Dim w As Long, i As Long, k As Long, e As BOOT_ENTRY, blank As BOOT_ENTRY
  Boot = m_Boot
  For w = 0 To 1
    Boot.MovedFrom(w) = 0
    Boot.MovedTo(w) = -1
  Next w
  If (m_BootNew(0) Is Nothing) And (m_BootNew(1) Is Nothing) Then Exit Sub
  Boot.Rebuilt = True
  For w = 0 To 1
    If Not (m_BootNew(w) Is Nothing) Then
      k = FindEntry(Boot, w)
      If k >= 0 Then Boot.MovedFrom(w) = Boot.Entries(k).Sector
      If m_BootNew(w).Removed Then
        If k >= 0 Then
          For i = (k + 1) To (Boot.EntryCount - 1)
            Boot.Entries(i - 1) = Boot.Entries(i)
          Next i
          Boot.EntryCount = (Boot.EntryCount - 1)
        End If
      Else
        If k >= 0 Then e = Boot.Entries(k) Else e = blank
        e.Platform = BootPlatform(w)
        e.Bootable = True
        e.Media = m_BootNew(w).Media
        e.LoadSegment = m_BootNew(w).LoadSegment
        e.SystemType = m_BootNew(w).SystemType
        e.SectorCount = m_BootNew(w).SectorCount
        e.InfoTable = m_BootNew(w).InfoTable
        e.Grub2Info = m_BootNew(w).Grub2Info
        e.Length = m_BootNew(w).Size
        e.Node = -1
        e.Raw = ""
        e.Extensions = ""
        Set e.NewData = m_BootNew(w)
        If k < 0 Then
          If Boot.EntryCount > UBound(Boot.Entries) Then ReDim Preserve Boot.Entries(0 To ((Boot.EntryCount * 2) - 1))
          'BIOS first: many a BIOS looks at the first entry only. UEFI last.
          k = Boot.EntryCount
          If w = BOOT_BIOS Then
            For i = k To 1 Step -1
              Boot.Entries(i) = Boot.Entries(i - 1)
            Next i
            k = 0
          End If
          Boot.EntryCount = (Boot.EntryCount + 1)
        End If
        Boot.Entries(k) = e
      End If
    End If
  Next w
  'Which entry took the old one's place is only known now: a removal moves those after it.
  For w = 0 To 1
    If Not (m_BootNew(w) Is Nothing) Then
      If Not m_BootNew(w).Removed Then Boot.MovedTo(w) = FindEntry(Boot, w)
    End If
  Next w
  Boot.CatalogGood = (Boot.EntryCount > 0)
End Sub

'As the file has it, without those changes.
Friend Sub GetFileBoot(Boot As BOOT_SETUP)
  Boot = m_Boot
End Sub

'Which: BOOT_BIOS or BOOT_UEFI. Within BeginEdit and EndEdit.
Friend Sub SetBoot(ByVal Which As Long, Source As BootSource)
  SaveStep (-2 - Which)
  Set m_BootNew(Which) = Source
End Sub

'The file whose data starts at a byte position, or -1.
Public Function NodeAt(ByVal Position As Currency) As Long
  Dim i As Long
  NodeAt = -1
  For i = 1 To (m_NodeCount - 1)
    If (m_Nodes(i).Kind = nkFile) And (m_Nodes(i).ExtentCount > 0) Then
      If m_Extents(m_Nodes(i).FirstExtent).Pos = Position Then
        NodeAt = i
        Exit Function
      End If
    End If
  Next i
End Function

'The file or folder whose data in the image holds a byte, or -1. Start and Length: that piece of it; Offset: the byte's
'place in the file.
Public Function NodeHolding(ByVal Position As Currency, Start As Currency, Offset As Currency, Length As Currency) As Long
  Dim i As Long, k As Long, before As Currency
  NodeHolding = -1
  For k = 0 To (m_ExtentCount - 1)
    If (Position >= m_Extents(k).Pos) And (m_Extents(k).Pos >= 0) Then
      If Position < (m_Extents(k).Pos + m_Extents(k).Length) Then Exit For
    End If
  Next k
  If k >= m_ExtentCount Then Exit Function
  Start = m_Extents(k).Pos
  Length = m_Extents(k).Length
  'The extents are in the order of the nodes, but an added node starts where the last one ended.
  For i = 0 To (m_NodeCount - 1)
    If (k >= m_Nodes(i).FirstExtent) And (k < (m_Nodes(i).FirstExtent + m_Nodes(i).ExtentCount)) Then Exit For
  Next i
  If i >= m_NodeCount Then Exit Function
  NodeHolding = i
  Do While k > m_Nodes(i).FirstExtent
    k = (k - 1)
    before = (before + m_Extents(k).Length)
  Loop
  Offset = (before + (Position - Start))
End Function

'Where the data of a file or folder starts in the image, or -1 when it has none there (added, replaced, empty).
Public Function DataPos(ByVal Index As Long) As Currency
  DataPos = -1
  With m_Nodes(Index)
    If (.ExtentCount > 0) And (Len(.Source) = 0) Then DataPos = m_Extents(.FirstExtent).Pos
  End With
End Function

'The file or folder whose UDF file entry is at a byte position, or -1.
Public Function NodeOfEntry(ByVal Position As Currency) As Long
  Dim i As Long
  NodeOfEntry = -1
  For i = 0 To (m_NodeCount - 1)
    If (m_Nodes(i).Entry = Position) And (Position > 0) Then
      NodeOfEntry = i
      Exit Function
    End If
  Next i
End Function

Public Property Get WarningCount() As Long
  WarningCount = m_WarningCount
End Property

Public Property Get Warnings() As Collection
  Set Warnings = m_Warnings
End Property

Public Property Get NodeCount() As Long
  NodeCount = m_NodeCount
End Property

Public Property Get FileCount() As Long
  FileCount = m_FileCount
End Property

'Without the root.
Public Property Get FolderCount() As Long
  FolderCount = m_FolderCount
End Property

Friend Sub GetNode(ByVal Index As Long, Node As ISO_NODE)
  Node = m_Nodes(Index)
End Sub

Friend Sub GetExtent(ByVal Index As Long, Extent As ISO_EXTENT)
  Extent = m_Extents(Index)
End Sub

'"\sources\install.wim"; the root is "\".
Public Function NodePath(ByVal Index As Long) As String
  Dim s As String
  Do While Index > 0
    s = ("\" & m_Nodes(Index).Name & s)
    Index = m_Nodes(Index).Parent
  Loop
  If Len(s) = 0 Then s = "\"
  NodePath = s
End Function

'Count bytes of a file from Offset into Buffer, which must already hold them. False when they are not all in
'the image or cannot be read.
Public Function ReadData(ByVal Index As Long, ByVal Offset As Currency, ByVal Count As Long, Buffer() As Byte) As Boolean
  Dim i As Long, n As Long, done As Long, start As Currency, k As Long
  If Len(m_Nodes(Index).Source) > 0 Then
    ReadData = ReadSource(Index, Offset, Count, Buffer)
    Exit Function
  End If
  With m_Nodes(Index)
    For i = .FirstExtent To ((.FirstExtent + .ExtentCount) - 1)
      If done = Count Then Exit For
      If Offset < (start + m_Extents(i).Length) Then
        If (start + m_Extents(i).Length - Offset) < (Count - done) Then n = CLng(start + m_Extents(i).Length - Offset) Else n = (Count - done)
        If m_Extents(i).Pos < 0 Then
          For k = done To ((done + n) - 1)
            Buffer(k) = 0
          Next k
        ElseIf Not m_File.ReadInto((m_Extents(i).Pos + (Offset - start)), n, Buffer, done) Then
          Exit Function
        End If
        done = (done + n)
        Offset = (Offset + n)
      End If
      start = (start + m_Extents(i).Length)
    Next i
  End With
  ReadData = (done = Count)
End Function

'As ReadData, for a file that was added: from the disk. The file is opened when it is first asked for and closed at
'its end (or by ReleaseSource), so that it is not kept from other programs. One that has another size now than when
'it was added is not read.
Private Function ReadSource(ByVal Index As Long, ByVal Offset As Currency, ByVal Count As Long, Buffer() As Byte) As Boolean
  With m_Nodes(Index)
    If m_Source.Path <> .Source Then
      If m_Source.OpenFile(.Source) <> 0 Then Exit Function
    End If
    If m_Source.Size = .Size Then ReadSource = m_Source.ReadInto(Offset, Count, Buffer, 0)
    If (Not ReadSource) Or ((Offset + Count) >= .Size) Then m_Source.CloseFile
  End With
End Function

Public Sub ReleaseSource()
  m_Source.CloseFile
End Sub

'--- Changes (WORKPLAN T2.1) ---

'The changes stay in memory until the image is saved. BeginEdit, the changes, EndEdit make one step for undo.
'Text says what is done: "Delete readme.txt".
Public Sub BeginEdit(ByVal Text As String)
  'What was undone cannot be done again after this.
  If m_GroupCount < m_GroupTotal Then m_StepCount = m_Groups(m_GroupCount).FirstStep
  If m_GroupCount = 0 Then
    ReDim m_Groups(0 To 15)
    ReDim m_Steps(0 To 63)
  ElseIf m_GroupCount > UBound(m_Groups) Then
    ReDim Preserve m_Groups(0 To ((m_GroupCount * 2) - 1))
  End If
  m_Groups(m_GroupCount).FirstStep = m_StepCount
  m_Groups(m_GroupCount).Text = Text
  m_GroupCount = (m_GroupCount + 1)
  m_GroupTotal = m_GroupCount
End Sub

'False when nothing was changed.
Public Function EndEdit() As Boolean
  If m_Groups(m_GroupCount - 1).FirstStep = m_StepCount Then
    m_GroupCount = (m_GroupCount - 1)
    m_GroupTotal = m_GroupCount
    Exit Function
  End If
  Recount
  EndEdit = True
End Function

'What Undo and Redo would do, or "".
Public Property Get UndoText() As String
  If m_GroupCount > 0 Then UndoText = m_Groups(m_GroupCount - 1).Text
End Property

Public Property Get RedoText() As String
  If m_GroupCount < m_GroupTotal Then RedoText = m_Groups(m_GroupCount).Text
End Property

Public Function UndoEdit() As Boolean
  Dim i As Long, last As Long
  If m_GroupCount = 0 Then Exit Function
  last = LastStep(m_GroupCount - 1)
  m_GroupCount = (m_GroupCount - 1)
  For i = last To m_Groups(m_GroupCount).FirstStep Step -1
    SwapStep i
  Next i
  Recount
  UndoEdit = True
End Function

Public Function RedoEdit() As Boolean
  Dim i As Long
  If m_GroupCount >= m_GroupTotal Then Exit Function
  For i = m_Groups(m_GroupCount).FirstStep To LastStep(m_GroupCount)
    SwapStep i
  Next i
  m_GroupCount = (m_GroupCount + 1)
  Recount
  RedoEdit = True
End Function

Private Function LastStep(ByVal Group As Long) As Long
  If Group < (m_GroupTotal - 1) Then LastStep = (m_Groups(Group + 1).FirstStep - 1) Else LastStep = (m_StepCount - 1)
End Function

'The first node that the last undo, redo or edit changed, or -1: the window shows it.
Public Property Get ChangedNode(ByVal Redone As Boolean) As Long
  Dim g As Long
  ChangedNode = -1
  If Redone Then g = (m_GroupCount - 1) Else g = m_GroupCount
  If (g >= 0) And (g < m_GroupTotal) Then ChangedNode = m_Steps(m_Groups(g).FirstStep).Node
End Property

Private Sub SaveStep(ByVal Index As Long)
  If m_StepCount > UBound(m_Steps) Then ReDim Preserve m_Steps(0 To ((m_StepCount * 2) - 1))
  m_Steps(m_StepCount).Node = Index
  Set m_Steps(m_StepCount).Boot = Nothing
  If Index >= 0 Then
    m_Steps(m_StepCount).Data = m_Nodes(Index)
  ElseIf Index = -1 Then
    m_Steps(m_StepCount).Data.Name = m_Label
  Else
    Set m_Steps(m_StepCount).Boot = m_BootNew(-2 - Index)
  End If
  m_StepCount = (m_StepCount + 1)
End Sub

Private Sub SwapStep(ByVal Index As Long)
  Dim n As ISO_NODE, i As Long, s As BootSource
  i = m_Steps(Index).Node
  If i < -1 Then
    Set s = m_BootNew(-2 - i)
    Set m_BootNew(-2 - i) = m_Steps(Index).Boot
    Set m_Steps(Index).Boot = s
    Exit Sub
  End If
  If i < 0 Then
    n.Name = m_Label
    m_Label = m_Steps(Index).Data.Name
    m_Steps(Index).Data.Name = n.Name
    Exit Sub
  End If
  n = m_Nodes(i)
  m_Nodes(i) = m_Steps(Index).Data
  'Files may have been added to the folder, or after this node, since then.
  m_Nodes(i).FirstChild = n.FirstChild
  m_Nodes(i).LastChild = n.LastChild
  m_Nodes(i).NextSibling = n.NextSibling
  m_Steps(Index).Data = n
End Sub

'Adds a file or folder (Name, Kind, Parent, Size, date, Hidden and Source are set). InNewFolder: its folder was added
'in the same edit, and undo takes it away with that.
Friend Function AddNew(Node As ISO_NODE, ByVal InNewFolder As Boolean) As Long
  Dim i As Long
  Node.Added = True
  Node.Removed = (Not InNewFolder)
  i = AddNode(Node)
  If Not InNewFolder Then
    SaveStep i
    m_Nodes(i).Removed = False
  End If
  AddNew = i
End Function

'Gives a file other data from a disk: size, date, Hidden and Source are taken from Node.
Friend Sub ReplaceData(ByVal Index As Long, Node As ISO_NODE)
  SaveStep Index
  With m_Nodes(Index)
    .Kind = nkFile
    .LinkTarget = ""
    .Size = Node.Size
    .HasDate = Node.HasDate
    .Modified = Node.Modified
    .Hidden = Node.Hidden
    .Source = Node.Source
    .Incomplete = False
  End With
End Sub

Public Sub RenameNode(ByVal Index As Long, ByVal NewName As String)
  SaveStep Index
  If (Not m_Nodes(Index).Added) And (Len(m_Nodes(Index).OldName) = 0) Then m_Nodes(Index).OldName = m_Nodes(Index).Name
  m_Nodes(Index).Name = NewName
End Sub

Public Sub RemoveNode(ByVal Index As Long)
  If m_Nodes(Index).Removed Or (Index = 0) Then Exit Sub
  SaveStep Index
  m_Nodes(Index).Removed = True
End Sub

'A new label. While the user types, the letters are one step for undo.
Public Sub SetLabel(ByVal NewLabel As String)
  If NewLabel = m_Label Then Exit Sub
  If (m_GroupCount > 0) And (m_GroupCount = m_GroupTotal) Then
    If m_Steps(m_Groups(m_GroupCount - 1).FirstStep).Node = -1 Then
      m_Label = NewLabel
      Recount
      Exit Sub
    End If
  End If
  BeginEdit "Change the label"
  SaveStep -1
  m_Label = NewLabel
  Call EndEdit
End Sub

Public Property Get Unsaved() As Boolean
  Unsaved = m_Unsaved
End Property

'Is it still in the image: neither deleted nor in a deleted folder.
Public Property Get IsAlive(ByVal Index As Long) As Boolean
  IsAlive = True
  If m_HasFlags Then IsAlive = ((m_Flags(Index) And FLAG_ALIVE) <> 0)
End Property

'A folder that is changed or has changes in it.
Public Property Get IsMarked(ByVal Index As Long) As Boolean
  If m_HasFlags Then IsMarked = ((m_Flags(Index) And FLAG_MARKED) <> 0)
End Property

Private Function IsRenamed(ByVal Index As Long) As Boolean
  If Len(m_Nodes(Index).OldName) > 0 Then IsRenamed = (StrComp(m_Nodes(Index).OldName, m_Nodes(Index).Name, vbBinaryCompare) <> 0)
End Function

Public Property Get StateText(ByVal Index As Long) As String
  If m_Nodes(Index).Added Then
    StateText = "Added"
  ElseIf Len(m_Nodes(Index).Source) > 0 Then
    StateText = "Replaced"
  ElseIf IsRenamed(Index) Then
    StateText = "Renamed"
  End If
End Property

Private Property Get BootChanged() As Boolean
  BootChanged = Not ((m_BootNew(0) Is Nothing) And (m_BootNew(1) Is Nothing))
End Property

'"2 added, 1 replaced", or "" when there is nothing to save.
Public Property Get ChangesText() As String
  Dim s As String
  If m_AddedCount > 0 Then s = (s & ", " & CStr(m_AddedCount) & " added")
  If m_ReplacedCount > 0 Then s = (s & ", " & CStr(m_ReplacedCount) & " replaced")
  If m_RenamedCount > 0 Then s = (s & ", " & CStr(m_RenamedCount) & " renamed")
  If m_DeletedCount > 0 Then s = (s & ", " & CStr(m_DeletedCount) & " deleted")
  If StrComp(m_Label, m_FirstLabel, vbBinaryCompare) <> 0 Then s = (s & ", label changed")
  If BootChanged Then s = (s & ", boot changed")
  If m_Unsaved Then ChangesText = Mid$(s, 3)
End Property

'The size the image will have, about: the sectors of the files' data are counted, what the folders' records take
'is estimated.
Public Property Get NewSize() As Currency
  NewSize = m_NewSize
End Property

'Everything that follows from the nodes' marks, after each change. A folder always has a lower number than what is
'in it.
Private Sub Recount()
  Dim i As Long, p As Long, perNode As Long, nodes As Long, added As Currency, base As Currency
  ReDim m_Flags(0 To (m_NodeCount - 1))
  m_FileCount = 0
  m_FolderCount = 0
  m_AddedCount = 0
  m_ReplacedCount = 0
  m_RenamedCount = 0
  m_DeletedCount = 0
  m_Flags(0) = FLAG_ALIVE
  For i = 1 To (m_NodeCount - 1)
    With m_Nodes(i)
      p = .Parent
      If (m_Flags(p) And FLAG_ALIVE) <> 0 Then
        If .Removed Then
          If Not .Added Then
            m_DeletedCount = (m_DeletedCount + 1)
            m_Flags(p) = (m_Flags(p) Or FLAG_MARKED)
            nodes = (nodes - 1)
          End If
        Else
          m_Flags(i) = FLAG_ALIVE
          If .Kind = nkFolder Then m_FolderCount = (m_FolderCount + 1) Else m_FileCount = (m_FileCount + 1)
          If .Added Then
            m_Flags(i) = (FLAG_ALIVE Or FLAG_MARKED)
            nodes = (nodes + 1)
            If Not m_Nodes(p).Added Then m_AddedCount = (m_AddedCount + 1)
          ElseIf Len(.Source) > 0 Then
            m_Flags(i) = (FLAG_ALIVE Or FLAG_MARKED)
            m_ReplacedCount = (m_ReplacedCount + 1)
          ElseIf IsRenamed(i) Then
            m_Flags(i) = (FLAG_ALIVE Or FLAG_MARKED)
            m_RenamedCount = (m_RenamedCount + 1)
          End If
          If Len(.Source) > 0 Then added = (added + WholeSectors(.Size))
        End If
      ElseIf Not .Added Then
        nodes = (nodes - 1)
      End If
    End With
  Next i
  For i = (m_NodeCount - 1) To 1 Step -1
    If (m_Flags(i) And FLAG_MARKED) <> 0 Then m_Flags(m_Nodes(i).Parent) = (m_Flags(m_Nodes(i).Parent) Or FLAG_MARKED)
  Next i
  m_HasFlags = True
  m_Unsaved = (((m_Flags(0) And FLAG_MARKED) <> 0) Or (StrComp(m_Label, m_FirstLabel, vbBinaryCompare) <> 0) Or BootChanged)
  If m_Tree = itFat Then
    CountFat
    m_NewSize = m_Fat.Size
    If m_File.Size > m_NewSize Then m_NewSize = m_File.Size
    Exit Sub
  End If
  If m_IsNew Then base = NEW_BYTES Else base = ImageBytes()
  For i = 0 To 1
    If Not (m_BootNew(i) Is Nothing) Then base = (base + WholeSectors(m_BootNew(i).Size))
  Next i
  m_NewSize = base
  If (m_Flags(0) And FLAG_MARKED) = 0 Then Exit Sub
  If m_OldData < 0 Then m_OldData = DataInImage(False)
  perNode = 200
  If m_HasUdf Then perNode = (perNode + ISO_SECTOR)
  m_NewSize = ((base - m_OldData) + (DataInImage(True) + added))
  m_NewSize = (m_NewSize + (CCur(nodes) * perNode))
  If m_NewSize < 0 Then m_NewSize = 0
End Sub

'What the image takes as an ISO. On a CD the sound of other sessions lies between, and is not saved.
Private Function ImageBytes() As Currency
  Dim n As Currency
  ImageBytes = m_File.Size
  If m_Cd Is Nothing Then Exit Function
  If m_CdBytes = 0 Then
    n = 200
    If m_HasUdf Then n = (n + ISO_SECTOR)
    m_CdBytes = ((DataInImage(False) + NEW_BYTES) + (m_NodeCount * n))
  End If
  If m_CdBytes < ImageBytes Then ImageBytes = m_CdBytes
End Function

Private Function WholeSectors(ByVal Bytes As Currency) As Currency
  WholeSectors = (-Int(-(Bytes / ISO_SECTOR)) * ISO_SECTOR)
End Function

'The bytes the files' data takes in the image; data that several files share (hard links) counts once.
'OnlyKept: without deleted and replaced files.
Private Function DataInImage(ByVal OnlyKept As Boolean) As Currency
  Dim seen() As Long, mask As Long, i As Long, k As Long, h As Long, v As Long, total As Currency
  mask = 1023
  Do While mask < (m_ExtentCount * 2)
    mask = ((mask * 2) + 1)
  Loop
  ReDim seen(0 To mask)
  For i = 1 To (m_NodeCount - 1)
    With m_Nodes(i)
      If (.ExtentCount > 0) And (.Kind <> nkFolder) Then
        k = 0
        If OnlyKept Then
          If (Len(.Source) > 0) Or ((m_Flags(i) And FLAG_ALIVE) = 0) Then k = -1
        End If
        If k = 0 Then
          For k = .FirstExtent To ((.FirstExtent + .ExtentCount) - 1)
            If (m_Extents(k).Pos >= ISO_SECTOR) And (m_Extents(k).Pos < m_File.Size) Then
              v = CLng(Int(m_Extents(k).Pos / ISO_SECTOR))
              h = (v And mask)
              Do While (seen(h) <> 0) And (seen(h) <> v)
                h = ((h + 1) And mask)
              Loop
              If seen(h) = 0 Then
                seen(h) = v
                total = (total + WholeSectors(m_Extents(k).Length))
              End If
            End If
          Next k
        End If
      End If
    End With
  Next i
  DataInImage = total
End Function

'--- For the readers ---

Friend Function ReadBytes(ByVal Position As Currency, ByVal Count As Long, Buffer() As Byte) As Boolean
  ReadBytes = m_File.ReadBytes(Position, Count, Buffer)
End Function

Friend Sub SetUdfMaps(Maps As UDF_MAPS)
  m_UdfMaps = Maps
End Sub

Friend Sub GetUdfMaps(Maps As UDF_MAPS)
  Maps = m_UdfMaps
End Sub

Friend Sub SetUdfRaw(ByVal Which As UdfRaw, b() As Byte)
  m_UdfRaw(Which).Have = True
  m_UdfRaw(Which).B = b
End Sub

'Rock Ridge: what the root folder's own record says.
Friend Sub SetRoot(ByVal Extra As String, ByVal Extensions As String, ByVal HasMode As Boolean, ByVal Mode As Long, ByVal Uid As Currency, ByVal Gid As Currency)
  m_Extensions = Extensions
  m_Nodes(0).Extra = Extra
  m_Nodes(0).HasMode = HasMode
  m_Nodes(0).Mode = Mode
  m_Nodes(0).Uid = Uid
  m_Nodes(0).Gid = Gid
End Sub

'Something the image has that is not kept when it is saved; each is named once.
Friend Sub NoteLoss(ByVal Text As String)
  On Error Resume Next
  m_Losses.Add Text, Text
  On Error GoTo 0
End Sub

'Part of the image as it is, into Buffer, which must already hold it.
Friend Function ReadRegion(ByVal Position As Currency, ByVal Count As Long, Buffer() As Byte) As Boolean
  Dim i As Long
  If m_IsNew And (m_Tree = itFat) Then
    For i = 0 To (Count - 1)
      If (Position + i) <= UBound(m_Blank) Then Buffer(i) = m_Blank(CLng(Position) + i) Else Buffer(i) = 0
    Next i
    ReadRegion = True
    Exit Function
  End If
  ReadRegion = m_File.ReadInto(Position, Count, Buffer, 0)
End Function

'As ReadRegion, into Buffer from Index on; ReadError is the Windows error when it is False.
Friend Function ReadPart(ByVal Position As Currency, ByVal Count As Long, Buffer() As Byte, ByVal Index As Long) As Boolean
  ReadPart = m_File.ReadInto(Position, Count, Buffer, Index)
End Function

Public Property Get ReadError() As Long
  ReadError = m_File.LastError
End Property

Friend Sub SetUdfInfo(ByVal Revision As Long, ByVal VolumeLabel As String)
  m_UdfRevision = Revision
  m_Label = VolumeLabel
End Sub

Friend Sub AddWarning(ByVal Text As String)
  m_WarningCount = (m_WarningCount + 1)
  If m_WarningCount <= MAX_WARNINGS Then m_Warnings.Add Text
End Sub

'Adds a file or folder as the last one in its folder (Node.Parent; -1 for the root). Its extents follow
'through AddExtent, before the next node is added.
Friend Function AddNode(Node As ISO_NODE) As Long
  Dim i As Long
  If m_NodeCount >= MAX_NODES Then Err.Raise vbObjectError, , "too many files"
  If m_NodeCount > UBound(m_Nodes) Then ReDim Preserve m_Nodes(0 To ((m_NodeCount * 2) - 1))
  i = m_NodeCount
  m_NodeCount = (m_NodeCount + 1)
  m_Nodes(i) = Node
  With m_Nodes(i)
    .FirstChild = -1
    .LastChild = -1
    .NextSibling = -1
    .FirstExtent = m_ExtentCount
    .ExtentCount = 0
    If .Parent >= 0 Then
      If m_Nodes(.Parent).LastChild < 0 Then m_Nodes(.Parent).FirstChild = i Else m_Nodes(m_Nodes(.Parent).LastChild).NextSibling = i
      m_Nodes(.Parent).LastChild = i
      If .Kind = nkFolder Then m_FolderCount = (m_FolderCount + 1) Else m_FileCount = (m_FileCount + 1)
    End If
  End With
  AddNode = i
End Function

'More of the size of the node added last (a file in several parts).
Friend Sub AddSize(ByVal Length As Currency)
  m_Nodes(m_NodeCount - 1).Size = (m_Nodes(m_NodeCount - 1).Size + Length)
End Sub

'Adds data to the node added last. Data past the end of the image marks the node as incomplete.
Friend Sub AddExtent(ByVal Position As Currency, ByVal Length As Currency)
  If Length <= 0 Then Exit Sub
  If m_ExtentCount > UBound(m_Extents) Then ReDim Preserve m_Extents(0 To ((m_ExtentCount * 2) - 1))
  m_Extents(m_ExtentCount).Pos = Position
  m_Extents(m_ExtentCount).Length = Length
  m_ExtentCount = (m_ExtentCount + 1)
  m_Nodes(m_NodeCount - 1).ExtentCount = (m_Nodes(m_NodeCount - 1).ExtentCount + 1)
  If (Position + Length) > m_File.Size Then SetIncomplete "its data lies past the end of the image"
End Sub

'Marks the node added last.
Friend Sub SetIncomplete(ByVal Reason As String)
  If m_Nodes(m_NodeCount - 1).Incomplete Then Exit Sub
  m_Nodes(m_NodeCount - 1).Incomplete = True
  AddWarning (NodePath(m_NodeCount - 1) & ": " & Reason)
End Sub
