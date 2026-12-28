Attribute VB_Name = "modIso9660"
Option Explicit

'Reads ISO 9660 folders, plain, as Joliet or with Rock Ridge (WORKPLAN T1.1).

Private Const MAX_FOLDER_BYTES As Long = 67108864   'the largest folder read: 64 MiB of records

Private Type RR_INFO
  HasName As Boolean
  Name As String
  HasMode As Boolean
  Mode As Long
  Uid As Currency
  Gid As Currency
  HasLink As Boolean
  Link As String
  LinkSep As Boolean       'the next part of the link needs a "/" before it
  HasDate As Boolean
  Modified As Date
  ChildBlock As Currency   'CL: the folder was moved to this block; -1 = no
  Moved As Boolean         'RE: a moved folder's own record, shown where its CL is
  Compressed As Boolean    'ZF: zisofs
  Sparse As Boolean        'SF
  Raw As String            'all entries that say something about the file, as they are stored
  Extensions As String     'the ER entries (in the root folder)
End Type

Private m_Skip As Long     'bytes to skip in each system use area (SP)

'True when the root folder's own record carries Rock Ridge (or the SUSP entry that announces it).
Public Function IsoHasRockRidge(Img As IsoImage, ByVal RootRecord As Currency, ByVal Block As Long) As Boolean
  Dim r() As Byte, b() As Byte, p As Long, n As Long
  m_Skip = 0
  If Not GoodBlock(Block) Then Exit Function
  If Not Img.ReadBytes(RootRecord, 34, r) Then Exit Function
  If Not Img.ReadBytes(((U32(r, 2) + r(1)) * Block), ISO_SECTOR, b) Then Exit Function
  p = SystemUse(b, 0)
  n = b(0)
  If (n < 34) Or ((p + 7) > n) Then Exit Function
  If (b(p) = 83) And (b(p + 1) = 80) And (b(p + 4) = 190) And (b(p + 5) = 239) Then   '"SP", BE EF
    m_Skip = b(p + 6)
    If m_Skip > 0 Then Img.NoteLoss "CD-ROM XA attributes"
    IsoHasRockRidge = True
  ElseIf ((b(p) = 82) And (b(p + 1) = 82)) Or ((b(p) = 80) And (b(p + 1) = 88)) Then   '"RR", "PX"
    IsoHasRockRidge = True
  End If
End Function

Private Function GoodBlock(ByVal Block As Long) As Boolean
  GoodBlock = ((Block = 2048) Or (Block = 1024) Or (Block = 512))
End Function

'Where the system use area of the record at p starts.
Private Function SystemUse(b() As Byte, ByVal p As Long) As Long
  SystemUse = (p + 33 + b(p + 32))
  If (b(p + 32) And 1) = 0 Then SystemUse = (SystemUse + 1)
End Function

'Reads the whole tree from the root record. Returns "" or what is wrong.
Public Function ReadIso9660(Img As IsoImage, ByVal RootRecord As Currency, ByVal Block As Long, ByVal Tree As IsoTree) As String
  Dim r() As Byte, nd As ISO_NODE, i As Long, seen As Collection
  If Not GoodBlock(Block) Then
    ReadIso9660 = ("the block size is " & CStr(Block) & " bytes.")
    Exit Function
  End If
  If Not Img.ReadBytes(RootRecord, 34, r) Then
    ReadIso9660 = "the root folder's record is missing."
    Exit Function
  End If
  If (r(0) < 34) Or ((r(25) And 2) = 0) Or (U32(r, 10) <= 0) Then
    ReadIso9660 = "the root folder's record is damaged."
    Exit Function
  End If
  If (((U32(r, 2) + r(1)) * Block) + U32(r, 10)) > Img.Size Then
    ReadIso9660 = "the root folder lies past the end of the image."
    Exit Function
  End If
  Set seen = New Collection
  nd.Kind = nkFolder
  nd.Parent = -1
  nd.HasDate = RecordDate(r, 18, nd.Modified)
  Call Img.AddNode(nd)
  Img.AddExtent ((U32(r, 2) + r(1)) * Block), WholeSectors(Img, ((U32(r, 2) + r(1)) * Block), U32(r, 10))
  Call FirstVisit(seen, ((U32(r, 2) + r(1)) * Block))
  'Folders are read in the order they were found: the new ones are added at the end.
  Do While i < Img.NodeCount
    Img.GetNode i, nd
    If (nd.Kind = nkFolder) And (nd.ExtentCount > 0) And (Not nd.Incomplete) Then ReadFolder Img, i, nd, Block, Tree, seen
    i = (i + 1)
  Loop
End Function

'False when a folder at this position was met before (a damaged image could loop for ever).
Private Function FirstVisit(seen As Collection, ByVal Position As Currency) As Boolean
  On Error Resume Next
  seen.Add True, ("p" & CStr(Position))
  FirstVisit = (Err.Number = 0)
  On Error GoTo 0
End Function

Private Sub ReadFolder(Img As IsoImage, ByVal Index As Long, Folder As ISO_NODE, ByVal Block As Long, ByVal Tree As IsoTree, seen As Collection)
  Dim b() As Byte, p As Long, n As Long, size As Long, rr As RR_INFO, blank As RR_INFO, nd As ISO_NODE, none As ISO_NODE
  Dim pos As Currency, length As Currency, more As Boolean, isDot As Boolean, bad As Boolean
  length = ExtentLength(Img, Folder)
  If length > MAX_FOLDER_BYTES Then
    Img.AddWarning (Img.NodePath(Index) & ": the folder is too large to be right; it is not shown")
    Exit Sub
  End If
  size = CLng(length)
  If size <= 0 Then Exit Sub
  ReDim b(0 To (size - 1))
  If Not Img.ReadData(Index, 0, size, b) Then
    Img.AddWarning (Img.NodePath(Index) & ": the folder could not be read")
    Exit Sub
  End If
  Do While p < size
    n = b(p)
    If n = 0 Then
      'No record crosses a sector: the rest of this one is empty.
      p = (((p \ ISO_SECTOR) + 1) * ISO_SECTOR)
    Else
      bad = ((n < 34) Or ((p + n) > size))
      If Not bad Then bad = ((33 + b(p + 32)) > n)
      If bad Then
        Img.AddWarning (Img.NodePath(Index) & ": a damaged record at byte " & CStr(p) & "; the files after it are not shown")
        Exit Do
      End If
      isDot = ((b(p + 32) = 1) And (b(p + 33) <= 1))
      If isDot And (Index = 0) And (b(p + 33) = 0) And (Tree = itRockRidge) Then
        'The root folder has no record elsewhere.
        rr = blank
        rr.ChildBlock = -1
        ReadRockRidge Img, b, SystemUse(b, p), (p + n), Block, rr
        Img.SetRoot rr.Raw, rr.Extensions, rr.HasMode, rr.Mode, rr.Uid, rr.Gid
      End If
      If (Not isDot) And ((b(p + 25) And 4) <> 0) Then Img.NoteLoss "associated files (the resource forks of old Mac files)"
      If (Not isDot) And (b(p + 1) <> 0) Then Img.NoteLoss "extended attribute records of ISO 9660"
      If (Not isDot) And ((b(p + 25) And 4) = 0) Then   'an associated file (a Mac's resource fork) is no file of its own
        pos = ((U32(b, (p + 2)) + b(p + 1)) * Block)
        length = U32(b, (p + 10))
        If more Then
          'The next part of a file over 4 GB.
          Img.AddExtent pos, length
          Img.AddSize length
        Else
          nd = none
          rr = blank
          rr.ChildBlock = -1
          nd.Parent = Index
          nd.Size = length
          nd.Hidden = ((b(p + 25) And 1) <> 0)
          If (b(p + 25) And 2) <> 0 Then nd.Kind = nkFolder
          nd.HasDate = RecordDate(b, (p + 18), nd.Modified)
          If Tree = itJoliet Then
            nd.Id = WideText(b, (p + 33), b(p + 32))
            nd.Name = StripVersion(nd.Id)
          Else
            nd.Id = ByteText(b, (p + 33), b(p + 32))
            nd.Name = OemText(StripVersion(nd.Id))
            If Tree = itIso9660 Then nd.Extra = ByteText(b, SystemUse(b, p), ((p + n) - SystemUse(b, p)))
            If (nd.Kind = nkFile) And (Right$(nd.Name, 1) = ".") Then nd.Name = Left$(nd.Name, (Len(nd.Name) - 1))
          End If
          If Tree = itRockRidge Then ReadRockRidge Img, b, (SystemUse(b, p) + m_Skip), (p + n), Block, rr
          If Tree = itRockRidge Then nd.Extra = rr.Raw
          If rr.HasName Then nd.Name = Utf8Text(rr.Name)
          If rr.HasDate Then
            nd.HasDate = True
            nd.Modified = rr.Modified
          End If
          If rr.HasMode Then
            nd.HasMode = True
            nd.Mode = rr.Mode
            nd.Uid = rr.Uid
            nd.Gid = rr.Gid
            Select Case (rr.Mode And &HF000&)
              Case &HA000&
                nd.Kind = nkLink
              Case &H1000&, &H2000&, &H6000&, &HC000&
                nd.Kind = nkSpecial
            End Select
          End If
          If nd.Kind = nkLink Then nd.LinkTarget = Utf8Text(rr.Link)
          If rr.ChildBlock >= 0 Then
            nd.Kind = nkFolder
            pos = (rr.ChildBlock * Block)
            length = FolderLength(Img, pos)
          End If
          If (b(p + 26) <> 0) Or (b(p + 27) <> 0) Then Img.AddWarning (Img.NodePath(Index) & "\" & nd.Name & ": the file is interleaved, which ISOEditor cannot read")
          If rr.Compressed Then Img.AddWarning (Img.NodePath(Index) & "\" & nd.Name & ": the file is compressed (zisofs); its data is shown as it is stored")
          If rr.Sparse Then Img.AddWarning (Img.NodePath(Index) & "\" & nd.Name & ": the file is sparse, which ISOEditor cannot read")
          If Not rr.Moved Then
            If nd.Kind = nkFolder Then
              nd.Size = 0
              Call Img.AddNode(nd)
              If length <= 0 Then
                Img.SetIncomplete "the folder has no records"
              ElseIf FirstVisit(seen, pos) Then
                Img.AddExtent pos, WholeSectors(Img, pos, length)
              Else
                Img.SetIncomplete "the folder's records are those of another folder; it is shown empty"
              End If
            Else
              Call Img.AddNode(nd)
              Img.AddExtent pos, length
              If (b(p + 26) <> 0) Or (b(p + 27) <> 0) Or rr.Sparse Then Img.SetIncomplete "its data cannot be read"
            End If
          End If
        End If
        more = (((b(p + 25) And 128) <> 0) And ((b(p + 25) And 2) = 0) And (Not rr.Moved))
      End If
      p = (p + n)
    End If
  Loop
End Sub

Private Function ExtentLength(Img As IsoImage, Node As ISO_NODE) As Currency
  Dim i As Long, x As ISO_EXTENT
  For i = Node.FirstExtent To ((Node.FirstExtent + Node.ExtentCount) - 1)
    Img.GetExtent i, x
    ExtentLength = (ExtentLength + x.Length)
  Next i
End Function

'A folder's length up to the end of its last sector: some writers (Windows' own) store the exact length, and
'Windows shows records after it. Kept as it is when the image ends before that.
Private Function WholeSectors(Img As IsoImage, ByVal Position As Currency, ByVal Length As Currency) As Currency
  WholeSectors = (-Int(-Length / ISO_SECTOR) * ISO_SECTOR)
  If (Position + WholeSectors) > Img.Size Then WholeSectors = Length
End Function

'The length of the folder at Position, from its own first record.
Private Function FolderLength(Img As IsoImage, ByVal Position As Currency) As Currency
  Dim r() As Byte
  If Not Img.ReadBytes(Position, 34, r) Then Exit Function
  If (r(0) >= 34) And (r(32) = 1) And (r(33) = 0) Then FolderLength = U32(r, 10)
End Function

'Without the ";1" at the end.
Public Function StripVersion(ByVal Name As String) As String
  Dim i As Long, k As Long
  StripVersion = Name
  i = InStrRev(Name, ";")
  If (i = 0) Or (i = Len(Name)) Then Exit Function
  For k = (i + 1) To Len(Name)
    If (Mid$(Name, k, 1) < "0") Or (Mid$(Name, k, 1) > "9") Then Exit Function
  Next k
  StripVersion = Left$(Name, (i - 1))
End Function

'The 7-byte date of a record, with its time zone in quarters of an hour.
Private Function RecordDate(b() As Byte, ByVal p As Long, Result As Date) As Boolean
  Dim z As Long
  z = b(p + 6)
  If z > 127 Then z = (z - 256)
  RecordDate = MakeDate((1900 + b(p)), b(p + 1), b(p + 2), b(p + 3), b(p + 4), b(p + 5), (z * 15), Result)
End Function

'The 17-byte date of digits Rock Ridge may use.
Private Function LongDate(b() As Byte, ByVal p As Long, Result As Date) As Boolean
  Dim s As String, i As Long, z As Long
  s = ByteText(b, p, 16)
  For i = 1 To 14
    If (Mid$(s, i, 1) < "0") Or (Mid$(s, i, 1) > "9") Then Exit Function
  Next i
  z = b(p + 16)
  If z > 127 Then z = (z - 256)
  LongDate = MakeDate(CLng(Left$(s, 4)), CLng(Mid$(s, 5, 2)), CLng(Mid$(s, 7, 2)), CLng(Mid$(s, 9, 2)), CLng(Mid$(s, 11, 2)), CLng(Mid$(s, 13, 2)), (z * 15), Result)
End Function

'The Rock Ridge entries of a record, from Start up to (not including) Finish, and where they go on (CE).
Private Sub ReadRockRidge(Img As IsoImage, b() As Byte, ByVal Start As Long, ByVal Finish As Long, ByVal Block As Long, rr As RR_INFO)
  Dim p As Long, n As Long, c() As Byte, hops As Long, nextPos As Currency, nextLen As Long
  nextPos = -1
  ReadEntries b, Start, Finish, Block, rr, nextPos, nextLen
  Do While nextPos >= 0
    hops = (hops + 1)
    If (hops > 200) Or (nextLen <= 0) Or (nextLen > 65536) Then Exit Do
    If Not Img.ReadBytes(nextPos, nextLen, c) Then Exit Do
    nextPos = -1
    n = nextLen
    ReadEntries c, 0, n, Block, rr, nextPos, nextLen
  Loop
End Sub

Private Sub ReadEntries(b() As Byte, ByVal p As Long, ByVal Finish As Long, ByVal Block As Long, rr As RR_INFO, NextPos As Currency, NextLen As Long)
  Dim n As Long, sig As String, k As Long, f As Long, size As Long, d As Date
  Do While (p + 4) <= Finish
    n = b(p + 2)
    If (n < 4) Or ((p + n) > Finish) Then Exit Do
    sig = (Chr$(b(p)) & Chr$(b(p + 1)))
    Select Case sig
      Case "SP", "CE", "ST", "RR", "ER", "ES", "PD", "CL", "PL", "RE"
        If sig = "ER" Then rr.Extensions = (rr.Extensions & ByteText(b, p, n))
      Case Else
        rr.Raw = (rr.Raw & ByteText(b, p, n))
    End Select
    Select Case sig
      Case "ST"
        Exit Do
      Case "CE"
        If n >= 28 Then
          NextPos = ((U32(b, (p + 4)) * Block) + U32(b, (p + 12)))
          If U32(b, (p + 20)) <= 65536 Then NextLen = CLng(U32(b, (p + 20))) Else NextLen = 0
        End If
      Case "NM"
        If n >= 5 Then
          If (b(p + 4) And 6) = 0 Then
            rr.Name = (rr.Name & ByteText(b, (p + 5), (n - 5)))
            rr.HasName = (Len(rr.Name) > 0)
          End If
        End If
      Case "PX"
        If n >= 36 Then
          rr.HasMode = True
          rr.Mode = L32(b, (p + 4))
          rr.Uid = U32(b, (p + 20))
          rr.Gid = U32(b, (p + 28))
        End If
      Case "SL"
        If n >= 5 Then
          rr.HasLink = True
          AddLink b, (p + 5), (p + n), rr
        End If
      Case "TF"
        If n >= 5 Then
          f = b(p + 4)
          If (f And 128) <> 0 Then size = 17 Else size = 7
          k = (p + 5)
          If (f And 1) <> 0 Then k = (k + size)   'the creation date comes first
          If ((f And 2) <> 0) And ((k + size) <= (p + n)) Then
            If size = 7 Then rr.HasDate = RecordDate(b, k, d) Else rr.HasDate = LongDate(b, k, d)
            If rr.HasDate Then rr.Modified = d
          End If
        End If
      Case "CL"
        If n >= 12 Then rr.ChildBlock = U32(b, (p + 4))
      Case "RE"
        rr.Moved = True
      Case "ZF"
        rr.Compressed = True
      Case "SF"
        rr.Sparse = True
    End Select
    p = (p + n)
  Loop
End Sub

'The parts of a link's target in one SL entry.
Private Sub AddLink(b() As Byte, ByVal p As Long, ByVal Finish As Long, rr As RR_INFO)
  Dim f As Long, n As Long, s As String
  Do While (p + 2) <= Finish
    f = b(p)
    n = b(p + 1)
    If (p + 2 + n) > Finish Then Exit Do
    If (f And 8) <> 0 Then
      rr.Link = "/"
      rr.LinkSep = False
    Else
      If (f And 2) <> 0 Then
        s = "."
      ElseIf (f And 4) <> 0 Then
        s = ".."
      Else
        s = ByteText(b, (p + 2), n)
      End If
      If rr.LinkSep Then rr.Link = (rr.Link & "/")
      rr.Link = (rr.Link & s)
      rr.LinkSep = ((f And 1) = 0)
    End If
    p = (p + 2 + n)
  Loop
End Sub
