VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CdImage"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'The image of a whole CD (WORKPLAN T6.3): CUE sheets with their files, CloneCD (CCD and IMG), Nero (NRG), and a raw BIN
'or IMG that is alone. It gives the disc as an ISO has it: 2048 bytes for each sector, at the sector's number (LBA) times
'2048. Audio and what is between two sessions reads as zeros. IsoFile reads through it, so the rest of the program sees an
'ISO. ReadAudio gives the audio tracks as they are on the disc. The files are only read.
'
'What kind a track is comes from its sectors, not from what the sheet says: a raw data sector starts with a fixed
'pattern, and there are images whose sheet is wrong.
'
'The files on a disc with more than one session are those of the last one, as Windows shows them: its descriptors lie 16
'sectors after its start, and are given at sector 16 too.

Private Const RAW_SECTOR As Long = 2352
Private Const PREGAP As Long = 150              'sectors: two seconds
Private Const READ_AT_ONCE As Long = 64         'raw sectors
Private Const MAX_ALIAS As Long = 32            'sectors looked at for its descriptors
Private Const MAX_TRACKS As Long = 99           'on a disc
Private Const MAX_SHEET As Long = 1048576
Private Const ERROR_HANDLE_EOF As Long = 38

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, Source As Any, ByVal Length As Long)
Private Declare Sub ZeroMemory Lib "kernel32" Alias "RtlZeroMemory" (Destination As Any, ByVal Length As Long)

Private m_Files() As IsoFile
Private m_FileCount As Long
Private m_Tracks() As CD_TRACK
Private m_TrackCount As Long
Private m_Sectors As Long         'where the last data track ends
Private m_Alias As Long           'where the last session's data starts; 0 = there is only one, at the start
Private m_AliasCount As Long      'its descriptors: so many sectors from 16 on are those of the last session
Private m_Format As String
Private m_ErrText As String
Private m_LastError As Long
Private m_Path As String
Private m_NoSheet As Boolean
Private m_Sheet As String

Public Property Get ErrText() As String
  ErrText = m_ErrText
End Property

Public Property Get LastError() As Long
  LastError = m_LastError
End Property

'True when Path is one of the files it is read from.
Friend Function Uses(ByVal Path As String) As Boolean
  Dim i As Long
  Uses = ((LCase$(Path) = LCase$(m_Path)) Or (LCase$(Path) = LCase$(m_Sheet)))
  For i = 0 To (m_FileCount - 1)
    If LCase$(m_Files(i).Path) = LCase$(Path) Then Uses = True
  Next i
End Function

'"BIN/CUE", "CloneCD", "Nero" or "raw CD image".
Public Property Get Format() As String
  Format = m_Format
End Property

'The last sector where the disc's descriptors can be: on a disc with more sessions what follows is an earlier one's.
Friend Property Get DescriptorEnd() As Long
  If m_Alias > 0 Then DescriptorEnd = (15 + m_AliasCount) Else DescriptorEnd = 127
End Property

'True when no sheet tells where the audio tracks start.
Public Property Get NoSheet() As Boolean
  NoSheet = m_NoSheet
End Property

Public Property Get TrackCount() As Long
  TrackCount = m_TrackCount
End Property

Friend Sub GetTrack(ByVal Index As Long, Track As CD_TRACK)
  Track = m_Tracks(Index)
End Sub

Public Property Get AudioCount() As Long
  Dim i As Long
  For i = 0 To (m_TrackCount - 1)
    If m_Tracks(i).Audio Then AudioCount = (AudioCount + 1)
  Next i
End Property

Public Property Get HasData() As Boolean
  HasData = (m_Sectors > 0)
End Property

Public Property Get Size() As Currency
  Size = (CCur(m_Sectors) * ISO_SECTOR)
End Property

'Opens Path when it is the image of a CD. 0 = it is none (an ISO, a floppy image, anything else); 1 = it is open;
'-1 = it is one and cannot be read (ErrText).
Public Function OpenCd(ByVal Path As String) As Long
  Dim ext As String, base As String, s As String
  Class_Terminate
  m_ErrText = ""
  m_Path = Path
  ext = LCase$(Mid$(Path, (InStrRev(Path, ".") + 1)))
  If InStrRev(Path, ".") > InStrRev(Path, "\") Then base = Left$(Path, (InStrRev(Path, ".") - 1)) Else base = Path
  Select Case ext
    Case "cue"
      m_ErrText = ReadCue(Path)
    Case "ccd"
      m_ErrText = ReadCcd(Path, base)
    Case Else
      'A sheet beside it knows more than the file itself.
      If IsNero(Path) Then
        m_ErrText = ReadNero()
      ElseIf WithSheet(Path, base, ext) Then
        OpenCd = 1
        Exit Function
      ElseIf IsRaw(Path) Then
        m_ErrText = ReadAlone(Path)
      Else
        Class_Terminate
        Exit Function
      End If
  End Select
  If Len(m_ErrText) = 0 Then m_ErrText = FinishTracks()
  If Len(m_ErrText) > 0 Then
    s = m_ErrText
    Class_Terminate
    m_ErrText = s
    OpenCd = -1
  Else
    OpenCd = 1
  End If
End Function

'The file by the sheet that lies beside it. False when there is none, or it is of no use: the file is then read as it
'is. An ISO stays an ISO whatever lies beside it.
Private Function WithSheet(ByVal Path As String, ByVal Base As String, ByVal Ext As String) As Boolean
  Dim s As String
  On Error GoTo Failed
  If (Ext <> "bin") And (Ext <> "img") And (Ext <> "iso") Then Exit Function
  If (Ext = "iso") And Not IsRaw(Path) Then Exit Function
  s = "-"
  If (Ext = "img") And PathExists(Base & ".ccd") Then
    s = ReadCcd((Base & ".ccd"), Base)
  ElseIf PathExists(Base & ".cue") Then
    If NamedIn((Base & ".cue"), Path) Then s = ReadCue(Base & ".cue")
  End If
  If Len(s) = 0 Then s = FinishTracks()
  WithSheet = (Len(s) = 0)
  If Not WithSheet Then Class_Terminate
  Exit Function
Failed:
  WithSheet = False
  Class_Terminate
End Function

Private Sub Class_Terminate()
  Dim i As Long
  For i = 0 To (m_FileCount - 1)
    m_Files(i).CloseFile
  Next i
  Erase m_Files
  Erase m_Tracks
  m_FileCount = 0
  m_TrackCount = 0
  m_Sectors = 0
  m_Alias = 0
  m_AliasCount = 0
  m_Sheet = ""
  m_NoSheet = False
End Sub

'--- Reading ---

'Count bytes from Position into Buffer at Offset. All of them or none.
Friend Function ReadInto(ByVal Position As Currency, ByVal Count As Long, Buffer() As Byte, ByVal Offset As Long) As Boolean
  Dim lba As Long, skip As Long, n As Long, k As Long, done As Long, t As Long, raw() As Byte, sectors As Long, run As Long
  m_LastError = 0
  If (Position < 0) Or ((Position + Count) > Size) Then
    m_LastError = ERROR_HANDLE_EOF
    Exit Function
  End If
  Do While done < Count
    lba = CLng(Int((Position + done) / ISO_SECTOR))
    skip = CLng((Position + done) - (CCur(lba) * ISO_SECTOR))
    sectors = (((skip + (Count - done)) + (ISO_SECTOR - 1)) \ ISO_SECTOR)
    If sectors > READ_AT_ONCE Then sectors = READ_AT_ONCE
    If (m_Alias > 0) And (lba >= 16) And (lba < (16 + m_AliasCount)) Then
      If sectors > ((16 + m_AliasCount) - lba) Then sectors = ((16 + m_AliasCount) - lba)
      lba = (lba + m_Alias)
    ElseIf (m_Alias > 0) And (lba < 16) Then
      If sectors > (16 - lba) Then sectors = (16 - lba)
    End If
    t = DataTrackAt(lba, run)
    If sectors > run Then sectors = run
    If t >= 0 Then
      With m_Tracks(t)
        If Not m_Files(.File).ReadBytes((.Pos + (CCur(lba - .Lba) * .Stride)), (((sectors - 1) * .Stride) + (.Skip + ISO_SECTOR)), raw) Then
          m_LastError = m_Files(.File).LastError
          Exit Function
        End If
      End With
    End If
    For k = 0 To (sectors - 1)
      n = (ISO_SECTOR - skip)
      If n > (Count - done) Then n = (Count - done)
      If t >= 0 Then
        CopyMemory Buffer(Offset + done), raw(((k * m_Tracks(t).Stride) + m_Tracks(t).Skip) + skip), n
      Else
        ZeroMemory Buffer(Offset + done), n
      End If
      done = (done + n)
      skip = 0
    Next k
  Loop
  ReadInto = True
End Function

'The data track that holds a sector, or -1; Run = how many sectors from it on are in the same place.
Private Function DataTrackAt(ByVal Lba As Long, Run As Long) As Long
  Dim i As Long
  DataTrackAt = -1
  Run = READ_AT_ONCE
  For i = 0 To (m_TrackCount - 1)
    With m_Tracks(i)
      If Not .Audio Then
        If (Lba >= .Lba) And (Lba < (.Lba + .Count)) Then
          DataTrackAt = i
          Run = ((.Lba + .Count) - Lba)
          Exit Function
        End If
        If (.Lba > Lba) And ((.Lba - Lba) < Run) Then Run = (.Lba - Lba)
      End If
    End With
  Next i
End Function

'True when the sector is one of those that hold 2324 bytes (Mode 2 Form 2: video and sound on Video CDs and games). An
'ISO has no place for them.
Friend Function IsForm2(ByVal Lba As Long) As Boolean
  Dim t As Long, n As Long, b() As Byte
  t = DataTrackAt(Lba, n)
  If t < 0 Then Exit Function
  With m_Tracks(t)
    If Not .Mode2 Then Exit Function
    If Not m_Files(.File).ReadBytes((.Pos + ((CCur(Lba - .Lba) * .Stride) + (.Skip - 8))), 4, b) Then Exit Function
  End With
  IsForm2 = ((b(2) And &H20) <> 0)
End Function

'Count sectors of an audio track from its sector First on, 2352 bytes each: 44100 Hz, stereo, 16 bits, low byte first.
Friend Function ReadAudio(ByVal Index As Long, ByVal First As Long, ByVal Count As Long, Buffer() As Byte) As Boolean
  Dim raw() As Byte, i As Long, b As Byte
  With m_Tracks(Index)
    If (First < 0) Or (Count <= 0) Or ((First + Count) > .Count) Then Exit Function
    If .Stride = RAW_SECTOR Then
      ReadAudio = m_Files(.File).ReadBytes((.Pos + (CCur(First) * RAW_SECTOR)), (Count * RAW_SECTOR), Buffer)
    Else
      If m_Files(.File).ReadBytes((.Pos + (CCur(First) * .Stride)), (((Count - 1) * .Stride) + RAW_SECTOR), raw) Then
        ReDim Buffer(0 To ((Count * RAW_SECTOR) - 1))
        For i = 0 To (Count - 1)
          CopyMemory Buffer(i * RAW_SECTOR), raw(i * .Stride), RAW_SECTOR
        Next i
        ReadAudio = True
      End If
    End If
    If Not ReadAudio Then
      m_LastError = m_Files(.File).LastError
    ElseIf .Swap Then
      For i = 0 To (UBound(Buffer) - 1) Step 2
        b = Buffer(i)
        Buffer(i) = Buffer(i + 1)
        Buffer(i + 1) = b
      Next i
    End If
  End With
End Function

'--- What the tracks are ---

'After a sheet has been read: what each track holds, by its first sector, and where it is on the disc.
Private Function FinishTracks() As String
  Dim i As Long, b() As Byte, last As Long, start As Long, k As Long, v() As Byte
  If m_TrackCount = 0 Then
    FinishTracks = "No tracks were found in it."
    Exit Function
  End If
  For i = 0 To (m_TrackCount - 1)
    With m_Tracks(i)
      'What the file does not have is not read.
      If (.Pos + (CCur(.Count) * .Stride)) > m_Files(.File).Size Then .Count = CLng(Int((m_Files(.File).Size - .Pos) / .Stride))
      If (.Pos < 0) Or (.Count <= 0) Then
        FinishTracks = ("Track " & CStr(.Number) & " is not in the file " & NamePart(m_Files(.File).Path) & ": the file is too short, or belongs to another disc.")
        Exit Function
      End If
      If .Stride >= RAW_SECTOR Then
        If Not m_Files(.File).ReadBytes(.Pos, 24, b) Then
          FinishTracks = ("Track " & CStr(.Number) & " cannot be read.")
          Exit Function
        End If
        .Audio = (Not HasSync(b, 0))
        If Not .Audio Then
          .Mode2 = (b(15) = 2)
          .Skip = IIf(.Mode2, 24, 16)
          'Its sectors tell their number. The first track starts the disc.
          If i > 0 Then
            k = HeaderLba(b)
            If k >= 0 Then .Lba = k
          End If
        End If
      End If
    End With
  Next i
  For i = 0 To (m_TrackCount - 1)
    If i < (m_TrackCount - 1) Then
      If (m_Tracks(i).Audio <> m_Tracks(i + 1).Audio) And (m_Tracks(i).GapAfter < m_Tracks(i).Count) Then m_Tracks(i).Count = (m_Tracks(i).Count - m_Tracks(i).GapAfter)
    End If
    With m_Tracks(i)
      If .Audio Then
        If i < (m_TrackCount - 1) Then
          If Not m_Tracks(i + 1).Audio Then CutData i
        End If
      Else
        If (.Lba + .Count) > m_Sectors Then m_Sectors = (.Lba + .Count)
      End If
    End With
  Next i
  'The last session with a file system.
  last = -1
  For i = 0 To (m_TrackCount - 1)
    With m_Tracks(i)
      If (Not .Audio) And (.Lba > 0) And (.Count > 16) Then
        If StartsSession(i) Then
          If m_Files(.File).ReadBytes((.Pos + ((CCur(16) * .Stride) + .Skip)), 6, v) Then
            If ByteText(v, 1, 5) = "CD001" Then last = i
          End If
        End If
      End If
    End With
  Next i
  If last < 0 Then Exit Function
  'Only the descriptors: the files of an earlier session can start right after them, and are still in use.
  With m_Tracks(last)
    Do While m_AliasCount < MAX_ALIAS
      If (16 + m_AliasCount) >= .Count Then Exit Do
      If Not m_Files(.File).ReadBytes((.Pos + ((CCur(16 + m_AliasCount) * .Stride) + .Skip)), 6, v) Then Exit Do
      If InStr(" CD001 CDW02 BEA01 BOOT2 NSR02 NSR03 TEA01 ", (" " & ByteText(v, 1, 5) & " ")) = 0 Then Exit Do
      m_AliasCount = (m_AliasCount + 1)
    Loop
    m_Alias = .Lba
  End With
End Function

'The gap before a data track is data too, and not every sheet tells of it: it is no part of the sound before it.
Private Sub CutData(ByVal Index As Long)
  Dim b() As Byte
  With m_Tracks(Index)
    Do While .Count > 1
      If Not m_Files(.File).ReadBytes((.Pos + (CCur(.Count - 1) * .Stride)), 16, b) Then Exit Do
      If Not HasSync(b, 0) Then Exit Do
      .Count = (.Count - 1)
    Loop
  End With
End Sub

'True for the first data track after audio or in a new session: only there a file system can start.
Private Function StartsSession(ByVal Index As Long) As Boolean
  If Index = 0 Then
    StartsSession = True
    Exit Function
  End If
  StartsSession = (m_Tracks(Index).Session <> m_Tracks(Index - 1).Session) Or m_Tracks(Index - 1).Audio Or (m_Tracks(Index).Lba > (m_Tracks(Index - 1).Lba + m_Tracks(Index - 1).Count))
End Function

Private Function HasSync(b() As Byte, ByVal At As Long) As Boolean
  Dim i As Long
  If (b(At) <> 0) Or (b(At + 11) <> 0) Then Exit Function
  For i = 1 To 10
    If b(At + i) <> 255 Then Exit Function
  Next i
  HasSync = True
End Function

'The number a raw data sector has in its header, or -1.
Private Function HeaderLba(b() As Byte) As Long
  Dim m As Long, s As Long, f As Long
  m = Bcd(b(12))
  s = Bcd(b(13))
  f = Bcd(b(14))
  HeaderLba = -1
  If (m < 0) Or (s < 0) Or (s > 59) Or (f < 0) Or (f > 74) Then Exit Function
  HeaderLba = ((((m * 60) + s) * 75) + (f - PREGAP))
End Function

Private Function Bcd(ByVal b As Byte) As Long
  If ((b And 15) > 9) Or ((b \ 16) > 9) Then Bcd = -1 Else Bcd = (((b \ 16) * 10) + (b And 15))
End Function

'--- The files ---

Private Function AddFile(ByVal Path As String, Text As String) As Long
  Dim f As IsoFile, i As Long, e As Long
  For i = 0 To (m_FileCount - 1)
    If LCase$(m_Files(i).Path) = LCase$(Path) Then
      AddFile = i
      Exit Function
    End If
  Next i
  Set f = New IsoFile
  e = f.OpenFile(Path)
  If e <> 0 Then
    Text = (Path & " could not be opened: " & ErrorText(e))
    AddFile = -1
    Exit Function
  End If
  ReDim Preserve m_Files(0 To m_FileCount)
  Set m_Files(m_FileCount) = f
  AddFile = m_FileCount
  m_FileCount = (m_FileCount + 1)
End Function

Private Function AddTrack() As Long
  If m_TrackCount >= MAX_TRACKS Then Err.Raise vbObjectError, , "more than 99 tracks"
  ReDim Preserve m_Tracks(0 To m_TrackCount)
  AddTrack = m_TrackCount
  m_TrackCount = (m_TrackCount + 1)
End Function

Private Function NamePart(ByVal Path As String) As String
  NamePart = Mid$(Path, (InStrRev(Path, "\") + 1))
End Function

'A sheet's text; UTF-8 when it is that, else the PC's own letters.
Private Function SheetText(ByVal Path As String, Text As String) As String
  Dim f As IsoFile, e As Long, b() As Byte
  Set f = New IsoFile
  e = f.OpenFile(Path)
  If e <> 0 Then
    SheetText = (Path & " could not be opened: " & ErrorText(e))
    Exit Function
  End If
  If (f.Size = 0) Or (f.Size > MAX_SHEET) Then
    SheetText = "It is not a sheet of a CD image."
    Exit Function
  End If
  If Not f.ReadBytes(0, CLng(f.Size), b) Then
    SheetText = "It cannot be read."
    Exit Function
  End If
  Text = SheetDecode(b)
  Text = Replace$(Replace$(Text, vbCrLf, vbLf), vbCr, vbLf)
End Function

'--- CUE ---

'True when the sheet is about this file: so an ISO beside a sheet of something else stays an ISO.
Private Function NamedIn(ByVal Sheet As String, ByVal Path As String) As Boolean
  Dim s As String, a() As String, i As Long, name As String, kind As String
  If Len(SheetText(Sheet, s)) > 0 Then Exit Function
  a = Split(s, vbLf)
  For i = 0 To UBound(a)
    If CueFile(a(i), name, kind) Then
      If LCase$(NamePart(name)) = LCase$(NamePart(Path)) Then NamedIn = True
    End If
  Next i
End Function

'FILE "name" BINARY
Private Function CueFile(ByVal Line As String, Name As String, Kind As String) As Boolean
  Dim i As Long
  Line = Trim$(Replace$(Line, vbTab, " "))
  If UCase$(Left$(Line, 5)) <> "FILE " Then Exit Function
  Line = Trim$(Mid$(Line, 6))
  If Left$(Line, 1) = """" Then
    i = InStr(2, Line, """")
    If i = 0 Then Exit Function
    Name = Mid$(Line, 2, (i - 2))
  Else
    i = InStrRev(Line, " ")
    If i = 0 Then Exit Function
    Name = Left$(Line, (i - 1))
  End If
  Kind = UCase$(Trim$(Mid$(Line, (i + 1))))
  CueFile = (Len(Name) > 0)
End Function

Private Function ReadCue(ByVal Path As String) As String
  Dim s As String, a() As String, w() As String, i As Long, t As Long, name As String, kind As String, folder As String, one As String
  Dim file As Long, dataAt As Currency, dataEnd As Currency, session As Long, frames As Long, first() As Long, start() As Long
  Dim pos As Currency, lba As Long, swap As Boolean, gap() As Long, n As Long, bad As String
  m_Format = "BIN/CUE"
  m_Sheet = Path
  ReadCue = SheetText(Path, s)
  If Len(ReadCue) > 0 Then Exit Function
  folder = Left$(Path, InStrRev(Path, "\"))
  a = Split(s, vbLf)
  file = -1
  t = -1
  session = 1
  For i = 0 To UBound(a)
    s = Trim$(Replace$(a(i), vbTab, " "))
    Do While InStr(s, "  ") > 0
      s = Replace$(s, "  ", " ")
    Loop
    w = Split(UCase$(s), " ")
    If UBound(w) < 1 Then
    ElseIf w(0) = "FILE" Then
      If Not CueFile(a(i), name, kind) Then
        ReadCue = ("A line of the sheet cannot be read: " & s)
        Exit Function
      End If
      If (InStr(name, ":") = 0) And (Left$(name, 1) <> "\") Then name = (folder & name)
      'Some sheets name the file as it was called, or where it was, when the disc was read.
      If Not PathExists(name) Then
        one = (folder & NamePart(name))
        If Not PathExists(one) Then one = (Left$(Path, (InStrRev(Path, ".") - 1)) & ".bin")
        If PathExists(one) And (LCase$(one) <> LCase$(Path)) Then name = one
      End If
      If Not PathExists(name) Then
        ReadCue = ("The sheet belongs to the file " & NamePart(name) & ", which is not in the same folder.")
        Exit Function
      End If
      If (kind <> "BINARY") And (kind <> "MOTOROLA") And (kind <> "WAVE") Then
        ReadCue = ("The file " & NamePart(name) & " is of the type " & kind & ". ISOEditor reads BINARY, MOTOROLA and WAVE.")
        Exit Function
      End If
      file = AddFile(name, bad)
      If file < 0 Then
        ReadCue = bad
        Exit Function
      End If
      swap = (kind = "MOTOROLA")
      dataAt = 0
      dataEnd = m_Files(file).Size
      If kind = "WAVE" Then
        ReadCue = WaveData(m_Files(file), dataAt, dataEnd)
        If Len(ReadCue) > 0 Then Exit Function
      End If
    ElseIf (w(0) = "REM") And (w(1) = "SESSION") And (UBound(w) >= 2) Then
      session = CLng(Val(w(2)))
    ElseIf (w(0) = "TRACK") And (UBound(w) >= 2) Then
      If file < 0 Then
        ReadCue = "The sheet names no file for its tracks."
        Exit Function
      End If
      t = AddTrack()
      ReDim Preserve first(0 To t)
      ReDim Preserve start(0 To t)
      ReDim Preserve gap(0 To t)
      first(t) = -1
      start(t) = -1
      With m_Tracks(t)
        .Number = CLng(Val(w(1)))
        .Session = session
        .File = file
        .Swap = swap
        .FileStart = dataAt
        .FileEnd = dataEnd
        Select Case w(2)
          Case "AUDIO", "MODE1/2352", "MODE2/2352", "CDI/2352"
            .Stride = RAW_SECTOR
          Case "CDG", "MODE1/2448", "MODE2/2448"
            .Stride = 2448
          Case "MODE1/2048", "MODE2/2048"
            .Stride = ISO_SECTOR
          Case "MODE2/2336", "CDI/2336"
            .Stride = 2336
            .Skip = 8
            .Mode2 = True
          Case Else
            ReadCue = ("Track " & CStr(.Number) & " is of the type " & w(2) & ", which ISOEditor does not know.")
            Exit Function
        End Select
      End With
    ElseIf (t >= 0) And (w(0) = "TITLE") Then
      m_Tracks(t).Title = Trim$(Replace$(Mid$(s, 7), """", ""))
    ElseIf (t >= 0) And ((w(0) = "INDEX") Or (w(0) = "PREGAP")) Then
      frames = CueTime(w(UBound(w)))
      If frames < 0 Then
        ReadCue = ("A line of the sheet cannot be read: " & s)
        Exit Function
      End If
      If w(0) = "PREGAP" Then
        gap(t) = frames
      Else
        If first(t) < 0 Then first(t) = frames
        If CLng(Val(w(1))) = 1 Then start(t) = frames
      End If
    End If
  Next i
  'The times are sectors in the file; sectors of different sizes may follow each other in it.
  For t = 0 To (m_TrackCount - 1)
    If start(t) < 0 Then
      ReadCue = ("The sheet does not say where track " & CStr(m_Tracks(t).Number) & " starts.")
      Exit Function
    End If
    With m_Tracks(t)
      If t = 0 Then
        n = -1
      ElseIf m_Tracks(t - 1).File <> .File Then
        n = -1
      Else
        n = (t - 1)
      End If
      If n < 0 Then
        pos = (.FileStart + (CCur(first(t)) * .Stride))
        'The gap before the first track is not counted: the disc starts with that track.
        If t > 0 Then lba = (lba + m_Tracks(t - 1).Count)
      Else
        'The gap belongs to the audio track before it, so that nothing of a disc is lost.
        EndTrack n, t, first, start
        pos = (m_Tracks(n).Pos + (CCur(first(t) - start(n)) * m_Tracks(n).Stride))
        lba = (lba + (first(t) - start(n)))
      End If
      .Pos = (pos + (CCur(start(t) - first(t)) * .Stride))
      lba = ((lba + gap(t)) + (start(t) - first(t)))
      If t = 0 Then lba = 0
      .Lba = lba
      If (.FileEnd > .Pos) Then .Count = CLng(Int((.FileEnd - .Pos) / .Stride)) Else .Count = 0
      If n >= 0 Then
        If start(t) <= start(n) Then
          ReadCue = "The tracks in the sheet are not in order."
          Exit Function
        End If
      End If
    End With
  Next t
End Function

'A track that another one follows in the same file ends where that one starts (INDEX 01), as players show it. The gap
'before the next one is taken off again when one of them is audio and the other data (FinishTracks).
Private Sub EndTrack(ByVal Before As Long, ByVal Track As Long, First() As Long, Start() As Long)
  If m_Tracks(Before).Stride = m_Tracks(Track).Stride Then
    m_Tracks(Before).Count = (Start(Track) - Start(Before))
    m_Tracks(Before).GapAfter = (Start(Track) - First(Track))
  Else
    m_Tracks(Before).Count = (First(Track) - Start(Before))
  End If
End Sub

'mm:ss:ff as sectors, or -1.
Private Function CueTime(ByVal Text As String) As Long
  Dim a() As String
  CueTime = -1
  a = Split(Text, ":")
  If UBound(a) <> 2 Then Exit Function
  If Not (IsDigits(a(0)) And IsDigits(a(1)) And IsDigits(a(2))) Then Exit Function
  CueTime = ((((CLng(a(0)) * 60) + CLng(a(1))) * 75) + CLng(a(2)))
End Function

Private Function IsDigits(ByVal Text As String) As Boolean
  Dim i As Long
  If (Len(Text) = 0) Or (Len(Text) > 4) Then Exit Function
  For i = 1 To Len(Text)
    If (Mid$(Text, i, 1) < "0") Or (Mid$(Text, i, 1) > "9") Then Exit Function
  Next i
  IsDigits = True
End Function

'Where the sound of a WAV file is. Only what a CD holds: 44100 Hz, stereo, 16 bits.
Private Function WaveData(f As IsoFile, DataAt As Currency, DataEnd As Currency) As String
  Dim b() As Byte, p As Currency, n As Currency, id As String, good As Boolean
  WaveData = (NamePart(f.Path) & " is not a WAV file as a CD has them (44100 Hz, stereo, 16 bits).")
  If Not f.ReadBytes(0, 12, b) Then Exit Function
  If (ByteText(b, 0, 4) <> "RIFF") Or (ByteText(b, 8, 4) <> "WAVE") Then Exit Function
  p = 12
  Do While (p + 8) <= f.Size
    If Not f.ReadBytes(p, 8, b) Then Exit Function
    id = ByteText(b, 0, 4)
    n = U32(b, 4)
    If id = "fmt " Then
      If (n < 16) Or (Not f.ReadBytes((p + 8), 16, b)) Then Exit Function
      good = ((U16(b, 2) = 2) And (U32(b, 4) = 44100) And (U16(b, 14) = 16))
    ElseIf id = "data" Then
      If Not good Then Exit Function
      DataAt = (p + 8)
      DataEnd = (DataAt + n)
      If DataEnd > f.Size Then DataEnd = f.Size
      WaveData = ""
      Exit Function
    End If
    p = ((p + 8) + (Int((n + 1) / 2) * 2))
  Loop
End Function

'--- CloneCD ---

Private Function ReadCcd(ByVal Path As String, ByVal Base As String) As String
  Dim s As String, a() As String, i As Long, k As Long, key As String, value As String, section As String, img As String
  Dim session As Long, point As Long, plba As Long, file As Long, sectors As Long, ends(1 To 99) As Long, at As Long, t As Long, b() As Byte, c As Long
  m_Format = "CloneCD"
  m_Sheet = Path
  ReadCcd = SheetText(Path, s)
  If Len(ReadCcd) > 0 Then Exit Function
  img = (Base & ".img")
  If Not PathExists(img) Then
    ReadCcd = ("The sheet belongs to the file " & NamePart(img) & ", which is not in the same folder.")
    Exit Function
  End If
  file = AddFile(img, ReadCcd)
  If file < 0 Then Exit Function
  a = Split((s & vbLf & "[END]"), vbLf)
  For i = 0 To UBound(a)
    s = Trim$(a(i))
    If Left$(s, 1) = "[" Then
      If Left$(section, 6) = "[ENTRY" Then
        If (session < 1) Or (session > 99) Then session = 1
        If (point >= 1) And (point <= 99) Then
          t = AddTrack()
          m_Tracks(t).Number = point
          m_Tracks(t).Session = session
          m_Tracks(t).File = file
          m_Tracks(t).Stride = RAW_SECTOR
          m_Tracks(t).Lba = plba
        ElseIf point = &HA2 Then
          ends(session) = plba
        End If
      End If
      section = UCase$(s)
      session = 1
      point = -1
      plba = 0
    Else
      k = InStr(s, "=")
      If k > 0 Then
        key = UCase$(Trim$(Left$(s, (k - 1))))
        value = Trim$(Mid$(s, (k + 1)))
        If LCase$(Left$(value, 2)) = "0x" Then value = ("&H" & Mid$(value, 3) & "&")
        If Left$(section, 6) = "[ENTRY" Then
          Select Case key
            Case "SESSION"
              session = CLng(Val(value))
            Case "POINT"
              point = CLng(Val(value))
            Case "PLBA"
              plba = CLng(Val(value))
          End Select
        End If
      End If
    End If
  Next i
  SortTracks
  'The sectors of all sessions follow each other in the file, without what lies between two sessions.
  For t = 0 To (m_TrackCount - 1)
    With m_Tracks(t)
      If t = 0 Then
        at = 0
      ElseIf m_Tracks(t - 1).Session = .Session Then
        at = (at + (.Lba - m_Tracks(t - 1).Lba))
      Else
        at = (at + m_Tracks(t - 1).Count)
        'With or without the two seconds before the track: a data sector tells its number.
        For c = 0 To 1
          If m_Files(file).ReadBytes((CCur(at + (c * PREGAP)) * RAW_SECTOR), 24, b) Then
            If HasSync(b, 0) Then
              If HeaderLba(b) = .Lba Then
                at = (at + (c * PREGAP))
                Exit For
              End If
            End If
          End If
        Next c
      End If
      .Pos = (CCur(at) * RAW_SECTOR)
      .Count = CLng(Int((m_Files(file).Size - .Pos) / RAW_SECTOR))
      If t < (m_TrackCount - 1) Then
        If m_Tracks(t + 1).Session = .Session Then .Count = (m_Tracks(t + 1).Lba - .Lba) Else .Count = (ends(.Session) - .Lba)
      ElseIf (ends(.Session) > .Lba) And ((ends(.Session) - .Lba) < .Count) Then
        .Count = (ends(.Session) - .Lba)
      End If
      If .Count <= 0 Then
        ReadCcd = "The tracks in the sheet are not in order."
        Exit Function
      End If
    End With
  Next t
End Function

Private Sub SortTracks()
  Dim i As Long, k As Long, t As CD_TRACK
  For i = 1 To (m_TrackCount - 1)
    t = m_Tracks(i)
    k = i
    Do While k > 0
      If m_Tracks(k - 1).Lba <= t.Lba Then Exit Do
      m_Tracks(k) = m_Tracks(k - 1)
      k = (k - 1)
    Loop
    m_Tracks(k) = t
  Next i
End Sub

'--- Nero ---

'Its table is at the end of the file, and the last bytes say where.
Private Function IsNero(ByVal Path As String) As Boolean
  Dim f As IsoFile, b() As Byte
  Set f = New IsoFile
  If f.OpenFile(Path) <> 0 Then Exit Function
  If f.Size < 4096 Then Exit Function
  If Not f.ReadBytes((f.Size - 12), 12, b) Then Exit Function
  IsNero = ((ByteText(b, 0, 4) = "NER5") Or (ByteText(b, 4, 4) = "NERO"))
End Function

Private Function ReadNero() As String
  Dim f As IsoFile, b() As Byte, at As Currency, n As Long, p As Long, id As String, size As Long, old As Boolean, file As Long
  Dim starts(1 To 99) As Long, k As Long, t As Long, session As Long, sum As Currency, wide As Long
  m_Format = "Nero"
  file = AddFile(m_Path, ReadNero)
  If file < 0 Then Exit Function
  Set f = m_Files(file)
  ReadNero = "The table at the end of this Nero image is damaged."
  If Not f.ReadBytes((f.Size - 12), 12, b) Then Exit Function
  old = (ByteText(b, 0, 4) <> "NER5")
  If old Then at = U32BE(b, 8) Else at = U64BE(b, 4)
  sum = ((f.Size - at) - IIf(old, 8, 12))
  If (at < 0) Or (sum < 8) Or (sum > 16777216) Then Exit Function
  n = CLng(sum)
  If Not f.ReadBytes(at, n, b) Then Exit Function
  session = 1
  Do While (p + 8) <= n
    id = ByteText(b, p, 4)
    If U32BE(b, (p + 4)) > (n - (p + 8)) Then Exit Function
    size = CLng(U32BE(b, (p + 4)))
    p = (p + 8)
    Select Case id
      Case "CUEX", "CUES"
        For k = 0 To ((size \ 8) - 1)
          t = Bcd(b((p + (k * 8)) + 1))
          If (t >= 1) And (t <= 99) And (b((p + (k * 8)) + 2) = 1) Then
            If id = "CUEX" Then
              If U32BE(b, ((p + (k * 8)) + 4)) < 1000000 Then starts(t) = CLng(U32BE(b, ((p + (k * 8)) + 4)))
            Else
              starts(t) = ((((b((p + (k * 8)) + 5) * 60&) + b((p + (k * 8)) + 6)) * 75&) + (b((p + (k * 8)) + 7) - PREGAP))
            End If
          End If
        Next k
      Case "DAOX", "DAOI"
        wide = IIf(id = "DAOX", 42, 30)
        If size >= 22 Then
          For k = 0 To (((size - 22) \ wide) - 1)
            t = AddTrack()
            With m_Tracks(t)
              .Number = (b(p + 20) + k)
              .Session = session
              .File = file
              If Not NeroMode(b(((p + 22) + (k * wide)) + 14), t) Then
                ReadNero = ("Track " & CStr(.Number) & " is of a type that ISOEditor does not know.")
                Exit Function
              End If
              If (.Number >= 1) And (.Number <= 99) Then .Lba = starts(.Number)
              If id = "DAOX" Then
                .Pos = U64BE(b, (((p + 22) + (k * wide)) + 26))
                sum = U64BE(b, (((p + 22) + (k * wide)) + 34))
              Else
                .Pos = U32BE(b, (((p + 22) + (k * wide)) + 22))
                sum = U32BE(b, (((p + 22) + (k * wide)) + 26))
              End If
              If (sum <= .Pos) Or (sum > at) Then Exit Function
              .Count = CLng(Int((sum - .Pos) / .Stride))
            End With
          Next k
        End If
      Case "ETN2", "ETNF"
        wide = IIf(id = "ETN2", 32, 20)
        For k = 0 To ((size \ wide) - 1)
          t = AddTrack()
          With m_Tracks(t)
            .Number = (t + 1)
            .Session = session
            .File = file
            If id = "ETN2" Then
              .Pos = U64BE(b, (p + (k * wide)))
              sum = U64BE(b, ((p + (k * wide)) + 8))
              wide = 32
              If Not NeroMode(b((p + (k * wide)) + 19), t) Then Exit Function
              If U32BE(b, ((p + (k * wide)) + 20)) < 1000000 Then .Lba = CLng(U32BE(b, ((p + (k * wide)) + 20)))
            Else
              .Pos = U32BE(b, (p + (k * wide)))
              sum = U32BE(b, ((p + (k * wide)) + 4))
              If Not NeroMode(b((p + (k * wide)) + 11), t) Then Exit Function
              If U32BE(b, ((p + (k * wide)) + 12)) < 1000000 Then .Lba = CLng(U32BE(b, ((p + (k * wide)) + 12)))
            End If
            If (sum <= 0) Or ((.Pos + sum) > at) Then Exit Function
            .Count = CLng(Int(sum / .Stride))
          End With
        Next k
      Case "SINF"
        session = (session + 1)
      Case "END!"
        Exit Do
    End Select
    p = (p + size)
  Loop
  ReadNero = ""
End Function

'The codes are those libmirage found. False for others.
Private Function NeroMode(ByVal Code As Long, ByVal Track As Long) As Boolean
  NeroMode = True
  With m_Tracks(Track)
    Select Case Code
      Case 0, 2
        .Stride = ISO_SECTOR
      Case 3
        .Stride = 2336
        .Skip = 8
        .Mode2 = True
      Case 5, 6, 7
        .Stride = RAW_SECTOR
      Case 15, 16, 17
        .Stride = 2448
      Case Else
        NeroMode = False
    End Select
  End With
End Function

'--- A raw file alone ---

Private Function IsRaw(ByVal Path As String) As Boolean
  Dim f As IsoFile, b() As Byte
  Set f = New IsoFile
  If f.OpenFile(Path) <> 0 Then Exit Function
  If f.Size < (17@ * RAW_SECTOR) Then Exit Function
  If f.ReadBytes(0, 16, b) Then IsRaw = HasSync(b, 0)
End Function

'The data starts at its first sector; what follows it is audio, in tracks nobody has told of: it is given as one.
Private Function ReadAlone(ByVal Path As String) As String
  Dim file As Long, f As IsoFile, b() As Byte, wide As Long, n As Long, lo As Long, hi As Long, m As Long, t As Long
  m_Format = "raw CD image"
  file = AddFile(Path, ReadAlone)
  If file < 0 Then Exit Function
  Set f = m_Files(file)
  wide = 2448
  If f.ReadBytes(RAW_SECTOR, 16, b) Then
    If HasSync(b, 0) Then wide = RAW_SECTOR
  End If
  n = CLng(Int(f.Size / wide))
  'The last sector that starts as data does.
  lo = 0
  hi = (n - 1)
  Do While lo < hi
    m = (((lo + hi) + 1) \ 2)
    If Not f.ReadBytes((CCur(m) * wide), 16, b) Then Exit Do
    If HasSync(b, 0) Then lo = m Else hi = (m - 1)
  Loop
  t = AddTrack()
  With m_Tracks(t)
    .Number = 1
    .Session = 1
    .File = file
    .Stride = wide
    .Count = (lo + 1)
  End With
  If (lo + 1) < n Then
    m_NoSheet = True
    t = AddTrack()
    With m_Tracks(t)
      .Number = 2
      .Session = 1
      .File = file
      .Stride = wide
      .Lba = (lo + 1)
      .Pos = (CCur(lo + 1) * wide)
      .Count = (n - (lo + 1))
    End With
  End If
End Function
