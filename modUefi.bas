Attribute VB_Name = "modUefi"
Option Explicit

'"Set up UEFI" (WORKPLAN T3.2): what a PC with UEFI is to start. From one program for UEFI (or a folder that is laid out
'like a USB stick) a FAT boot image is made with \EFI\BOOT\BOOTX64.EFI in it, the only path UEFI looks for on a disc. A
'finished boot image is used as it is. A program that lies in a folder \EFI\BOOT gets the other files of that folder
'along: Linux' first program (shim) loads GRUB from there.

Public Type UEFI_PLAN
  Items() As FAT_ITEM     'what goes into the FAT image
  Count As Long
  Finished As Boolean     'Items(0) is a boot image already
  Machine As String       '"64-bit PC (x64)"
  Starters As String      '"\EFI\BOOT\BOOTX64.EFI"
  Others As Long          'files beside those
  OtherNames As String    'the first ones
  Links As Long           'left out
  Size As Currency        'of the file, or of all files
  SizeMiB As Long         'of the image to be made
  Origin As String
End Type

Private Const MACHINES As String = "8664,BOOTX64.EFI,64-bit PC (x64)|14C,BOOTIA32.EFI,32-bit PC (x86)|AA64,BOOTAA64.EFI,64-bit ARM|1C2,BOOTARM.EFI,32-bit ARM|1C4,BOOTARM.EFI,32-bit ARM|200,BOOTIA64.EFI,Itanium|5064,BOOTRISCV64.EFI,64-bit RISC-V|6264,BOOTLOONGARCH64.EFI,64-bit LoongArch"
Private Const MAX_LOOKS As Long = 400      'files looked into when the ISO is searched
Private Const MAX_IMAGE As Currency = 67108864

'--- The three kinds of sources. All give "" or why not. ---

Public Function UefiFromIso(Image As IsoImage, ByVal Path As String, Plan As UEFI_PLAN) As String
  Dim node As Long, c As Long
  ClearPlan Plan
  Path = Replace$(Trim$(Path), "/", "\")
  If Len(Path) = 0 Then
    UefiFromIso = "Choose a program for UEFI (*.efi) or a boot image."
    Exit Function
  End If
  If Left$(Path, 1) <> "\" Then Path = ("\" & Path)
  node = FindFile(Image, Path)
  If node < 0 Then
    UefiFromIso = "There is no such file in this ISO."
    Exit Function
  End If
  AddNodeItem Plan, Image, node, -1
  UefiFromIso = LookAt(Plan, Image)
  If (Len(UefiFromIso) > 0) Or Plan.Finished Then Exit Function
  If InBootFolder(Image.NodePath(node)) Then
    c = Image.FirstChild(Image.NodeParent(node))
    Do While c >= 0
      If (Image.NodeKind(c) = nkFile) And (c <> node) Then
        If StrComp(Image.NodeName(c), Plan.Items(0).Name, vbTextCompare) <> 0 Then AddNodeItem Plan, Image, c, -1
      End If
      c = Image.NextSibling(c)
    Loop
  End If
  UefiFromIso = PutInBootFolder(Plan)
End Function

Public Function UefiFromDisk(ByVal Path As String, Plan As UEFI_PLAN) As String
  Dim f As IsoFile, e As Long, scan As ADD_PLAN, a(0 To 0) As String, i As Long, name As String
  ClearPlan Plan
  Path = Trim$(Path)
  If Len(Path) = 0 Then
    UefiFromDisk = "Choose a program for UEFI (*.efi) or a boot image."
    Exit Function
  End If
  If Not IsFullPath(Path) Then
    UefiFromDisk = "This is not a full path."
    Exit Function
  End If
  Set f = New IsoFile
  e = f.OpenFile(LongPath(Path))
  If e <> 0 Then
    UefiFromDisk = ErrorText(e)
    Exit Function
  End If
  name = Mid$(Path, (InStrRev(Path, "\") + 1))
  AddItemTo Plan, name, -1, False
  Plan.Items(0).Size = f.Size
  Plan.Items(0).Path = LongPath(Path)
  f.CloseFile
  Plan.Origin = name
  UefiFromDisk = LookAt(Plan, Nothing)
  If (Len(UefiFromDisk) > 0) Or Plan.Finished Then Exit Function
  a(0) = Left$(Path, (InStrRev(Path, "\") - 1))
  If InBootFolder(Path) Then a(0) = (a(0) & "\*") Else a(0) = Path
  If ScanPaths(a, 1, scan) Then
    For i = 0 To (scan.Count - 1)
      With scan.Items(i)
        If (Not .IsFolder) And (.Parent < 0) Then
          If StrComp(.Name, name, vbTextCompare) = 0 Then
            Plan.Items(0).HasDate = .HasDate
            Plan.Items(0).Modified = .Modified
          ElseIf StrComp(.Name, Plan.Items(0).Name, vbTextCompare) <> 0 Then
            AddScanItem Plan, scan.Items(i), -1
          End If
        End If
      End With
    Next i
  End If
  UefiFromDisk = PutInBootFolder(Plan)
End Function

'A folder laid out like a USB stick (with \EFI\BOOT in it), or its EFI or BOOT folder. Only what is found there at once
'decides; a folder without a starter is not searched.
Public Function UefiFromFolder(ByVal Path As String, Plan As UEFI_PLAN) As String
  Dim scan As ADD_PLAN, a(0 To 0) As String, i As Long, k As Long, base As Long, map() As Long, last As String
  ClearPlan Plan
  Path = Trim$(Path)
  Do While (Right$(Path, 1) = "\") And (Len(Path) > 3)
    Path = Left$(Path, (Len(Path) - 1))
  Loop
  If Len(Path) = 0 Then
    UefiFromFolder = "Choose a folder with \EFI\BOOT in it, as on a USB stick."
    Exit Function
  End If
  If Not IsFullPath(Path) Then
    UefiFromFolder = "This is not a full path."
    Exit Function
  End If
  If Right$(Path, 1) = "\" Then Path = Left$(Path, (Len(Path) - 1))
  If Not PathExists(Path & "\") Then
    UefiFromFolder = "There is no such folder."
    Exit Function
  End If
  last = UCase$(Mid$(Path, (InStrRev(Path, "\") + 1)))
  base = -1
  If HasStarter(Path & "\EFI\BOOT\") Then
    base = 0
  ElseIf (last = "EFI") And HasStarter(Path & "\BOOT\") Then
    base = 1
  ElseIf HasStarter(Path & "\") Then
    base = 2
  End If
  If base < 0 Then
    UefiFromFolder = "There is no \EFI\BOOT\BOOTX64.EFI in this folder (or the like for another kind of PC)."
    Exit Function
  End If
  a(0) = (Path & "\*")
  If Not ScanPaths(a, 1, scan) Then
    UefiFromFolder = "Stopped."
    Exit Function
  End If
  If scan.ErrorCount > 0 Then
    UefiFromFolder = scan.Errors(1)
    Exit Function
  End If
  Plan.Links = scan.Links
  If base >= 1 Then AddItemTo Plan, "EFI", -1, True
  If base = 2 Then AddItemTo Plan, "BOOT", 0, True
  base = (Plan.Count - 1)
  ReDim map(0 To scan.Count)
  For i = 0 To (scan.Count - 1)
    map(i) = Plan.Count
    If scan.Items(i).Parent < 0 Then k = base Else k = map(scan.Items(i).Parent)
    AddScanItem Plan, scan.Items(i), k
  Next i
  Plan.Origin = Mid$(Path, (InStrRev(Path, "\") + 1))
  If Len(Plan.Origin) = 0 Then Plan.Origin = Path
  UefiFromFolder = LookAtFolder(Plan)
End Function

'--- Making it ---

Public Function UefiMake(Image As IsoImage, Plan As UEFI_PLAN, Result As BootSource) As String
  Dim b() As Byte, s As BootSource
  If Plan.Finished Then
    ReDim b(0 To (CLng(Plan.Items(0).Size) - 1))
    If Not ReadItem(Plan.Items(0), Image, 0, CLng(Plan.Items(0).Size), b) Then UefiMake = ("The data of " & Plan.Items(0).Name & " cannot be read.")
  Else
    UefiMake = FatBuild(Plan.Items, Plan.Count, Image, b)
  End If
  If Len(UefiMake) > 0 Then Exit Function
  Set s = New BootSource
  s.Origin = Plan.Origin
  s.SectorCount = CountFor(UBound(b) + 1)
  s.SetData b
  Set Result = s
End Function

'What there is in the ISO to start from, the likeliest first. Paths(0 To n - 1); returns n.
Public Function UefiCandidates(Image As IsoImage, Paths() As String) As Long
  Dim i As Long, k As Long, n As Long, looks As Long, s As String, ext As String, plan As UEFI_PLAN, keys() As String, t As String, rank As String
  ReDim keys(0 To MAX_LOOKS)
  For i = 1 To (Image.NodeCount - 1)
    If looks >= MAX_LOOKS Then Exit For
    If Image.IsAlive(i) Then
      If Image.NodeKind(i) = nkFile Then
        s = Image.NodeName(i)
        ext = LCase$(Mid$(s, (InStrRev(s, ".") + 1)))
        If (ext = "efi") Or (((ext = "img") Or (ext = "bin") Or (ext = "ima")) And (Image.NodeSize(i) <= MAX_IMAGE)) Then
          looks = (looks + 1)
          ClearPlan plan
          AddNodeItem plan, Image, i, -1
          If Len(LookAt(plan, Image)) = 0 Then
            If plan.Finished Then
              rank = IIf(InStr(1, s, "noprompt", vbTextCompare) > 0, "1", "0")
            ElseIf InBootFolder(Image.NodePath(i)) And (LCase$(Left$(s, 4)) = "boot") Then
              rank = "2"
            Else
              rank = "3"
            End If
            keys(n) = (rank & Image.NodePath(i))
            n = (n + 1)
          End If
        End If
      End If
    End If
  Next i
  'In order; there are few.
  For i = 1 To (n - 1)
    t = keys(i)
    k = (i - 1)
    Do While k >= 0
      If StrComp(keys(k), t, vbTextCompare) <= 0 Then Exit Do
      keys(k + 1) = keys(k)
      k = (k - 1)
    Loop
    keys(k + 1) = t
  Next i
  If n > 0 Then ReDim Paths(0 To (n - 1))
  For i = 0 To (n - 1)
    Paths(i) = Mid$(keys(i), 2)
  Next i
  UefiCandidates = n
End Function

'--- Items ---

Private Sub ClearPlan(Plan As UEFI_PLAN)
  Dim blank As UEFI_PLAN
  Plan = blank
  ReDim Plan.Items(0 To 15)
End Sub

Private Sub AddItemTo(Plan As UEFI_PLAN, ByVal Name As String, ByVal Parent As Long, ByVal IsFolder As Boolean)
  Dim blank As FAT_ITEM
  If Plan.Count > UBound(Plan.Items) Then ReDim Preserve Plan.Items(0 To ((Plan.Count * 2) - 1))
  Plan.Items(Plan.Count) = blank
  Plan.Items(Plan.Count).Name = Name
  Plan.Items(Plan.Count).Parent = Parent
  Plan.Items(Plan.Count).IsFolder = IsFolder
  Plan.Items(Plan.Count).Node = -1
  Plan.Count = (Plan.Count + 1)
End Sub

Private Sub AddNodeItem(Plan As UEFI_PLAN, Image As IsoImage, ByVal Node As Long, ByVal Parent As Long)
  Dim n As ISO_NODE
  Image.GetNode Node, n
  AddItemTo Plan, n.Name, Parent, False
  With Plan.Items(Plan.Count - 1)
    .Node = Node
    .Size = n.Size
    .HasDate = n.HasDate
    .Modified = n.Modified
  End With
  If Plan.Count = 1 Then Plan.Origin = n.Name
End Sub

Private Sub AddScanItem(Plan As UEFI_PLAN, Found As ADD_ITEM, ByVal Parent As Long)
  AddItemTo Plan, Found.Name, Parent, Found.IsFolder
  With Plan.Items(Plan.Count - 1)
    .Path = Found.Path
    .Size = Found.Size
    .HasDate = Found.HasDate
    .Modified = Found.Modified
  End With
End Sub

Private Function ReadItem(Item As FAT_ITEM, Image As IsoImage, ByVal Offset As Currency, ByVal Count As Long, b() As Byte) As Boolean
  Dim f As IsoFile
  If (Offset < 0) Or ((Offset + Count) > Item.Size) Then Exit Function
  If Len(Item.Path) > 0 Then
    Set f = New IsoFile
    If f.OpenFile(Item.Path) <> 0 Then Exit Function
    ReadItem = f.ReadInto(Offset, Count, b, 0)
    f.CloseFile
  Else
    ReadItem = Image.ReadData(Item.Node, Offset, Count, b)
    Image.ReleaseSource
  End If
End Function

Private Function IsFullPath(ByVal Path As String) As Boolean
  IsFullPath = ((Path Like "[A-Za-z]:\*") Or (Path Like "\\?*\?*"))
End Function

'Does a path name a file in a folder \EFI\BOOT?
Private Function InBootFolder(ByVal Path As String) As Boolean
  InBootFolder = (UCase$(Path) Like "*\EFI\BOOT\*") And (InStr(InStr(1, UCase$(Path), "\EFI\BOOT\") + 10, Path, "\") = 0)
End Function

Private Function HasStarter(ByVal Folder As String) As Boolean
  Dim a() As String, i As Long
  a = Split(MACHINES, "|")
  For i = 0 To UBound(a)
    If PathExists(Folder & Split(a(i), ",")(1)) Then HasStarter = True
  Next i
End Function

'--- Looking into the files ---

'Item 0: a program for UEFI (it gets the name UEFI looks for) or a finished boot image.
Private Function LookAt(Plan As UEFI_PLAN, Image As IsoImage) As String
  Dim b() As Byte, a() As String, i As Long, fits As Boolean, file As String
  With Plan.Items(0)
    Plan.Size = .Size
    If .Size < 512 Then
      LookAt = "This is neither a program for UEFI nor a boot image: it is too small."
      Exit Function
    End If
    ReDim b(0 To 511)
    If Not ReadItem(Plan.Items(0), Image, 0, 512, b) Then
      LookAt = "The file cannot be read."
      Exit Function
    End If
    If (b(0) = 77) And (b(1) = 90) Then
      LookAt = ProgramKind(Plan.Items(0), Image, Plan.Machine, file)
      If Len(LookAt) = 0 Then
        .Name = file
        Plan.Starters = ("\EFI\BOOT\" & file)
      End If
      Exit Function
    End If
    If FatLength(b) = 0 Then
      LookAt = "This is neither a program for UEFI nor a boot image with a FAT file system."
      Exit Function
    End If
    If .Size > MAX_IMAGE Then
      LookAt = "This boot image is too large: UEFI images from a disc are at most 64 MiB here."
      Exit Function
    End If
    ReDim b(0 To (CLng(.Size) - 1))
    If Not ReadItem(Plan.Items(0), Image, 0, CLng(.Size), b) Then
      LookAt = "The file cannot be read."
      Exit Function
    End If
  End With
  'A folder of a FAT file system holds the names in this form.
  a = Split(MACHINES, "|")
  For i = 0 To UBound(a)
    file = Replace$(Split(a(i), ",")(1), ".EFI", "")
    If (Len(file) <= 8) And (InStr(Plan.Starters, file) = 0) Then
      fits = HasText(b, (Left$((file & Space$(8)), 8) & "EFI"))
      If fits Then
        Plan.Machine = (Plan.Machine & IIf(Len(Plan.Machine) > 0, ", ", "") & Split(a(i), ",")(2))
        Plan.Starters = (Plan.Starters & IIf(Len(Plan.Starters) > 0, ", ", "") & "\EFI\BOOT\" & file & ".EFI")
      End If
    End If
  Next i
  If Len(Plan.Machine) = 0 Then
    LookAt = "This boot image holds no program that UEFI would start (\EFI\BOOT\BOOTX64.EFI)."
    Exit Function
  End If
  Plan.Finished = True
End Function

'What kind of PC a program is for and the name UEFI looks for there. "" or why UEFI cannot start it.
Private Function ProgramKind(Item As FAT_ITEM, Image As IsoImage, Machine As String, File As String) As String
  Dim b() As Byte, p As Currency, a() As String, c() As String, i As Long, kind As Long
  ProgramKind = "This is no program for UEFI: it is damaged or made for DOS."
  ReDim b(0 To 63)
  If Not ReadItem(Item, Image, 0, 64, b) Then Exit Function
  p = U32(b, 60)
  ReDim b(0 To 95)
  If Not ReadItem(Item, Image, p, 96, b) Then Exit Function
  If ByteText(b, 0, 4) <> ("PE" & vbNullChar & vbNullChar) Then Exit Function
  kind = U16(b, 92)
  Select Case kind
    Case 10
      ProgramKind = ""
    Case 1, 2, 3
      ProgramKind = "This is a program for Windows. UEFI cannot start it."
    Case 11, 12
      ProgramKind = "This is a driver for UEFI and not a program that starts something."
    Case 16
      ProgramKind = "This is started by Windows' boot manager and not by UEFI itself."
  End Select
  If Len(ProgramKind) > 0 Then Exit Function
  a = Split(MACHINES, "|")
  For i = 0 To UBound(a)
    c = Split(a(i), ",")
    If Hex$(U16(b, 4)) = c(0) Then
      File = c(1)
      Machine = c(2)
      Exit Function
    End If
  Next i
  ProgramKind = "This program is for a kind of PC that ISOEditor does not know."
End Function

'The files are to lie in \EFI\BOOT: the two folders come before them.
Private Function PutInBootFolder(Plan As UEFI_PLAN) As String
  Dim old() As FAT_ITEM, i As Long, n As Long
  old = Plan.Items
  n = Plan.Count
  Plan.Count = 0
  AddItemTo Plan, "EFI", -1, True
  AddItemTo Plan, "BOOT", 0, True
  For i = 0 To (n - 1)
    AddItemTo Plan, "", 1, False
    Plan.Items(Plan.Count - 1) = old(i)
    Plan.Items(Plan.Count - 1).Parent = 1
    If i > 0 Then NoteOther Plan, old(i).Name
  Next i
  PutInBootFolder = Measure(Plan)
End Function

Private Sub NoteOther(Plan As UEFI_PLAN, ByVal Name As String)
  Plan.Others = (Plan.Others + 1)
  If Plan.Others <= 3 Then Plan.OtherNames = (Plan.OtherNames & IIf(Plan.Others > 1, ", ", "") & Name)
End Sub

'Every starter in \EFI\BOOT must be what its name says.
Private Function LookAtFolder(Plan As UEFI_PLAN) As String
  Dim i As Long, p As Long, a() As String, k As Long, starter As Boolean, machine As String, file As String
  a = Split(MACHINES, "|")
  For i = 0 To (Plan.Count - 1)
    If Not Plan.Items(i).IsFolder Then
      starter = False
      p = Plan.Items(i).Parent
      If p >= 0 Then
        If (UCase$(Plan.Items(p).Name) = "BOOT") And (Plan.Items(p).Parent >= 0) Then
          If (UCase$(Plan.Items(Plan.Items(p).Parent).Name) = "EFI") And (Plan.Items(Plan.Items(p).Parent).Parent < 0) Then
            For k = 0 To UBound(a)
              If UCase$(Plan.Items(i).Name) = Split(a(k), ",")(1) Then starter = True
            Next k
          End If
        End If
      End If
      If starter Then
        LookAtFolder = ProgramKind(Plan.Items(i), Nothing, machine, file)
        If (Len(LookAtFolder) = 0) And (UCase$(Plan.Items(i).Name) <> file) Then LookAtFolder = ("It is made for " & machine & " and should be named " & file & ".")
        If Len(LookAtFolder) > 0 Then
          LookAtFolder = ("\EFI\BOOT\" & Plan.Items(i).Name & ": " & LookAtFolder)
          Exit Function
        End If
        If InStr(Plan.Machine, machine) = 0 Then Plan.Machine = (Plan.Machine & IIf(Len(Plan.Machine) > 0, ", ", "") & machine)
        Plan.Starters = (Plan.Starters & IIf(Len(Plan.Starters) > 0, ", ", "") & "\EFI\BOOT\" & file)
      Else
        NoteOther Plan, Plan.Items(i).Name
      End If
    End If
  Next i
  If Len(Plan.Starters) = 0 Then LookAtFolder = "There is no \EFI\BOOT\BOOTX64.EFI in this folder." Else LookAtFolder = Measure(Plan)
End Function

Private Function Measure(Plan As UEFI_PLAN) As String
  Dim i As Long
  Plan.Size = 0
  For i = 0 To (Plan.Count - 1)
    Plan.Size = (Plan.Size + Plan.Items(i).Size)
  Next i
  Plan.SizeMiB = FatSize(Plan.Items, Plan.Count)
  If Plan.SizeMiB = 0 Then Measure = "The files are too large for a boot image, which can have 256 MiB."
End Function
