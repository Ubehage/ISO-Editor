VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "SectorReader"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'The open image as sectors of 2048 bytes (512 in a floppy image), for the hex view, the structures and Find (WORKPLAN T4.1). It reads through
'the IsoImage, so the file is opened once only. Bytes the user changes are kept here, in memory, per sector: the bytes
'as first read (Old) and as they are now (Cur), and every read gives the changed ones. That part is
'../DiskEditor/DiskReader.cls. Nothing is written here.

Private Const READ_SECTORS As Long = 32      'the most read at once

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, ByVal Source As Long, ByVal Length As Long)
Private Declare Function RtlCompareMemory Lib "ntdll" (ByVal Source1 As Long, ByVal Source2 As Long, ByVal Length As Long) As Long

'A changed sector, and one step of the changes (for Undo and Redo).
Private Type EDIT_SECTOR
  Sector As Currency
  Old() As Byte                   'as read when it was first changed
  Cur() As Byte                   'as it is now
End Type

Private Type EDIT_STEP
  Pos As Currency
  Before() As Byte
  After() As Byte
  Linked As Boolean               'done and taken back together with the step before it (modFix)
End Type

Private Const EDIT_MAX_BYTES As Long = 16777216    'the most changed sectors kept: 16 MiB
Private Const UNDO_MAX_BYTES As Long = 67108864    'the most the steps keep; the oldest go first

Private m_Edits() As EDIT_SECTOR  'sorted by Sector
Private m_EditCount As Long
Private m_ChangedBytes As Currency
Private m_Steps() As EDIT_STEP
Private m_StepCount As Long       'steps kept
Private m_StepPos As Long         'steps done (those above it can be redone)
Private m_StepBytes As Currency

Private m_Image As IsoImage
Private m_Size As Currency        'bytes
Private m_SectorSize As Long
Private m_SectorCount As Currency 'whole sectors, plus one for the rest

'An image that is in no file yet has no sectors.
Public Sub SetImage(Image As IsoImage)
  DropChanges
  Set m_Image = Nothing
  m_Size = 0
  m_SectorCount = 0
  m_SectorSize = ISO_SECTOR
  If Not (Image Is Nothing) Then m_SectorSize = Image.SectorBytes
  If Image Is Nothing Then Exit Sub
  If Image.IsNew Then Exit Sub
  Set m_Image = Image
  m_Size = Image.Size
  m_SectorCount = -Int(-(m_Size / m_SectorSize))
End Sub

Public Property Get IsOpen() As Boolean
  IsOpen = Not (m_Image Is Nothing)
End Property

Public Property Get Size() As Currency
  Size = m_Size
End Property

Public Property Get SectorSize() As Long
  SectorSize = m_SectorSize
End Property

'The last sector may be partly past the end (those bytes are given as zeros).
Public Property Get SectorCount() As Currency
  SectorCount = m_SectorCount
End Property

'Reads Count sectors from FirstSector into Buffer (sized here). Sectors past the end are not read: returns the number
'of sectors given. SectorErrors(i) is 0 for a sector read, or the Windows error (its bytes are then zeros).
Public Function ReadSectors(ByVal FirstSector As Currency, ByVal Count As Long, Buffer() As Byte, SectorErrors() As Long) As Long
  Dim done As Long, n As Long, k As Long, fnd As Boolean
  If (m_Image Is Nothing) Or (Count <= 0) Or (FirstSector < 0) Then Exit Function
  If FirstSector >= m_SectorCount Then Exit Function
  If (FirstSector + Count) > m_SectorCount Then Count = CLng(m_SectorCount - FirstSector)
  ReDim Buffer(0 To ((Count * m_SectorSize) - 1))
  ReDim SectorErrors(0 To (Count - 1))
  Do While done < Count
    n = (Count - done)
    If n > READ_SECTORS Then n = READ_SECTORS
    If ReadRaw((FirstSector + done), n, Buffer, (done * m_SectorSize)) <> 0 Then
      'One sector at a time, so that only the bad ones are lost.
      For k = 0 To (n - 1)
        SectorErrors(done + k) = ReadRaw((FirstSector + done + k), 1, Buffer, ((done + k) * m_SectorSize))
      Next k
    End If
    done = (done + n)
  Loop
  k = FindEdit(FirstSector, fnd)
  Do While k < m_EditCount
    If m_Edits(k).Sector >= (FirstSector + Count) Then Exit Do
    n = CLng(m_Edits(k).Sector - FirstSector)
    CopyMemory Buffer(n * m_SectorSize), VarPtr(m_Edits(k).Cur(0)), m_SectorSize
    SectorErrors(n) = 0
    k = (k + 1)
  Loop
  ReadSectors = Count
End Function

'Count bytes from any position, changes included, into Buffer (sized here). False when they are not all there.
Public Function ReadBytes(ByVal Pos As Currency, ByVal Count As Long, Buffer() As Byte) As Boolean
  Dim s As String
  ReadBytes = CurrentBytes(Pos, Count, Buffer, s)
End Function

'n whole sectors into Buffer at Offset. Returns 0 or the Windows error (then those bytes are zeros).
Private Function ReadRaw(ByVal Sector As Currency, ByVal n As Long, Buffer() As Byte, ByVal Offset As Long) As Long
  Dim want As Long, pos As Currency, i As Long
  pos = (Sector * m_SectorSize)
  want = (n * m_SectorSize)
  If (pos + want) > m_Size Then want = CLng(m_Size - pos)
  If m_Image.ReadPart(pos, want, Buffer, Offset) Then Exit Function
  ReadRaw = m_Image.ReadError
  If ReadRaw = 0 Then ReadRaw = 38
  For i = Offset To ((Offset + (n * m_SectorSize)) - 1)
    Buffer(i) = 0
  Next i
End Function

'--- Changes in memory ---

'The index of a sector's change; when there is none, Found is False and the index is where it would go.
Private Function FindEdit(ByVal Sector As Currency, Found As Boolean) As Long
  Dim lo As Long, hi As Long, m As Long
  Found = False
  lo = 0
  hi = (m_EditCount - 1)
  Do While lo <= hi
    m = ((lo + hi) \ 2)
    If m_Edits(m).Sector = Sector Then
      Found = True
      FindEdit = m
      Exit Function
    End If
    If m_Edits(m).Sector < Sector Then lo = (m + 1) Else hi = (m - 1)
  Loop
  FindEdit = lo
End Function

'The sectors changed in memory (each differs from the source in at least one byte), and their bytes that do.
Public Property Get ChangedSectors() As Long
  ChangedSectors = m_EditCount
End Property

Public Property Get ChangedBytes() As Currency
  ChangedBytes = m_ChangedBytes
End Property

Public Property Get CanUndo() As Boolean
  CanUndo = (m_StepPos > 0)
End Property

Public Property Get CanRedo() As Boolean
  CanRedo = (m_StepPos < m_StepCount)
End Property

'The index of a sector's change, -1 = not changed: for the view's marks and the list of changes.
Public Function EditIndex(ByVal Sector As Currency) As Long
  Dim f As Boolean, i As Long
  i = FindEdit(Sector, f)
  If f Then EditIndex = i Else EditIndex = -1
End Function

Public Function EditSector(ByVal Index As Long) As Currency
  EditSector = m_Edits(Index).Sector
End Function

'True when a byte of a changed sector (Offset in the sector) differs from the source.
Public Function ByteChanged(ByVal Index As Long, ByVal Offset As Long) As Boolean
  ByteChanged = (m_Edits(Index).Old(Offset) <> m_Edits(Index).Cur(Offset))
End Function

'A changed sector's bytes: as read (OldBytes) and as they are now (NewBytes).
Public Sub GetEdit(ByVal Index As Long, OldBytes() As Byte, NewBytes() As Byte)
  OldBytes = m_Edits(Index).Old
  NewBytes = m_Edits(Index).Cur
End Sub

'Puts Bytes (all of it) at Pos, in memory, as one step that UndoStep takes back. False with ErrText when
'nothing was changed: past the end, a sector that cannot be read, more than EDIT_MAX_BYTES of sectors.
'Linked: it belongs to the change before it.
Public Function ChangeBytes(ByVal Pos As Currency, Bytes() As Byte, ErrText As String, Optional ByVal Linked As Boolean = False) As Boolean
  Dim prev() As Byte
  If Not CurrentBytes(Pos, (UBound(Bytes) + 1), prev, ErrText) Then Exit Function
  If Not ApplyBytes(Pos, Bytes, ErrText) Then Exit Function
  AddStep Pos, prev, Bytes, Linked
  ChangeBytes = True
End Function

'Takes back the last step and those linked to it. Pos and Length: the bytes it changed back.
Public Function UndoStep(Pos As Currency, Length As Long, ErrText As String) As Boolean
  If m_StepPos = 0 Then
    ErrText = "Nothing to undo."
    Exit Function
  End If
  If Not ApplyBytes(m_Steps(m_StepPos - 1).Pos, m_Steps(m_StepPos - 1).Before, ErrText) Then Exit Function
  Pos = m_Steps(m_StepPos - 1).Pos
  Length = (UBound(m_Steps(m_StepPos - 1).Before) + 1)
  m_StepPos = (m_StepPos - 1)
  UndoStep = True
  If m_Steps(m_StepPos).Linked And (m_StepPos > 0) Then UndoStep = UndoStep(Pos, Length, ErrText)
End Function

'Does the step taken back last again.
Public Function RedoStep(Pos As Currency, Length As Long, ErrText As String) As Boolean
  If m_StepPos >= m_StepCount Then
    ErrText = "Nothing to redo."
    Exit Function
  End If
  If Not ApplyBytes(m_Steps(m_StepPos).Pos, m_Steps(m_StepPos).After, ErrText) Then Exit Function
  Pos = m_Steps(m_StepPos).Pos
  Length = (UBound(m_Steps(m_StepPos).After) + 1)
  m_StepPos = (m_StepPos + 1)
  RedoStep = True
  Do While m_StepPos < m_StepCount
    If Not m_Steps(m_StepPos).Linked Then Exit Do
    If Not ApplyBytes(m_Steps(m_StepPos).Pos, m_Steps(m_StepPos).After, ErrText) Then
      RedoStep = False
      Exit Function
    End If
    m_StepPos = (m_StepPos + 1)
  Loop
End Function

'Forgets every change and every step.
Public Sub DropChanges()
  Erase m_Edits
  m_EditCount = 0
  m_ChangedBytes = 0
  ForgetSteps
End Sub

Private Sub ForgetSteps()
  Erase m_Steps
  m_StepCount = 0
  m_StepPos = 0
  m_StepBytes = 0
End Sub

'Length bytes from Pos as they are now (changes included); False with ErrText when they go past the end or
'one of their sectors cannot be read.
Private Function CurrentBytes(ByVal Pos As Currency, ByVal Length As Long, Bytes() As Byte, ErrText As String) As Boolean
  Dim first As Currency, cnt As Long, buf() As Byte, errs() As Long, i As Long
  If (Not IsOpen) Or (Length <= 0) Or (Pos < 0) Or ((Pos + Length) > m_Size) Then
    ErrText = "Those bytes lie past the end."
    Exit Function
  End If
  first = Int(Pos / m_SectorSize)
  cnt = (CLng(Int(((Pos + Length) - 1) / m_SectorSize) - first) + 1)
  If ReadSectors(first, cnt, buf, errs) <> cnt Then
    ErrText = "Those bytes lie past the end."
    Exit Function
  End If
  For i = 0 To (cnt - 1)
    If errs(i) <> 0 Then
      ErrText = ("Sector " & NumText(first + i) & " cannot be read, so it cannot be changed: " & ErrorText(errs(i)))
      Exit Function
    End If
  Next i
  ReDim Bytes(0 To (Length - 1))
  CopyMemory Bytes(0), VarPtr(buf(CLng(Pos - (first * m_SectorSize)))), Length
  CurrentBytes = True
End Function

'Puts Bytes at Pos into the changed sectors: a sector gets its change when it has none (its bytes as read
'kept as Old), and loses it when it is back to those bytes.
Private Function ApplyBytes(ByVal Pos As Currency, Bytes() As Byte, ErrText As String) As Boolean
  Dim n As Long, first As Currency, last As Currency, s As Currency, f As Boolean, i As Long, more As Long
  Dim done As Long, off As Long, k As Long, tmp() As Byte, e As Long
  n = (UBound(Bytes) + 1)
  first = Int(Pos / m_SectorSize)
  last = Int(((Pos + n) - 1) / m_SectorSize)
  For s = first To last
    i = FindEdit(s, f)
    If Not f Then more = (more + 1)
  Next s
  If ((CDbl(m_EditCount) + more) * m_SectorSize) > EDIT_MAX_BYTES Then
    ErrText = ("That would keep more than " & NumText(EDIT_MAX_BYTES \ 1048576) & " MiB of changed sectors in memory. Save them (Ctrl+S) or undo some first.")
    Exit Function
  End If
  ReDim tmp(0 To (m_SectorSize - 1))
  s = first
  Do While done < n
    off = CLng((Pos + done) - (s * m_SectorSize))
    k = (m_SectorSize - off)
    If k > (n - done) Then k = (n - done)
    i = FindEdit(s, f)
    If Not f Then
      e = ReadRaw(s, 1, tmp, 0)
      If e <> 0 Then
        ErrText = ("Sector " & NumText(s) & " cannot be read, so it cannot be changed: " & ErrorText(e))
        Exit Function
      End If
      InsertEdit i, s, tmp
    End If
    m_ChangedBytes = (m_ChangedBytes - DiffCount(i))
    CopyMemory m_Edits(i).Cur(off), VarPtr(Bytes(done)), k
    e = DiffCount(i)
    If e = 0 Then RemoveEdit i Else m_ChangedBytes = (m_ChangedBytes + e)
    done = (done + k)
    s = (s + 1)
  Loop
  ApplyBytes = True
End Function

'The bytes of a changed sector that differ from its bytes as read.
Private Function DiffCount(ByVal Index As Long) As Long
  Dim j As Long, c As Long
  If RtlCompareMemory(VarPtr(m_Edits(Index).Old(0)), VarPtr(m_Edits(Index).Cur(0)), m_SectorSize) = m_SectorSize Then Exit Function
  For j = 0 To (m_SectorSize - 1)
    If m_Edits(Index).Old(j) <> m_Edits(Index).Cur(j) Then c = (c + 1)
  Next j
  DiffCount = c
End Function

Private Sub InsertEdit(ByVal Index As Long, ByVal Sector As Currency, Bytes() As Byte)
  Dim j As Long
  If m_EditCount = 0 Then
    ReDim m_Edits(0 To 63)
  ElseIf m_EditCount > UBound(m_Edits) Then
    ReDim Preserve m_Edits(0 To (((UBound(m_Edits) + 1) * 2) - 1))
  End If
  For j = m_EditCount To (Index + 1) Step -1
    m_Edits(j) = m_Edits(j - 1)
  Next j
  m_Edits(Index).Sector = Sector
  m_Edits(Index).Old = Bytes
  m_Edits(Index).Cur = Bytes
  m_EditCount = (m_EditCount + 1)
End Sub

Private Sub RemoveEdit(ByVal Index As Long)
  Dim j As Long
  For j = Index To (m_EditCount - 2)
    m_Edits(j) = m_Edits(j + 1)
  Next j
  m_EditCount = (m_EditCount - 1)
  Erase m_Edits(m_EditCount).Old
  Erase m_Edits(m_EditCount).Cur
End Sub

'A new step drops those that could be redone; the oldest go while the steps keep too much (never the new one).
Private Sub AddStep(ByVal Pos As Currency, Before() As Byte, After() As Byte, ByVal Linked As Boolean)
  Dim j As Long
  For j = m_StepPos To (m_StepCount - 1)
    m_StepBytes = (m_StepBytes - (2@ * (UBound(m_Steps(j).After) + 1)))
    Erase m_Steps(j).Before
    Erase m_Steps(j).After
  Next j
  m_StepCount = m_StepPos
  If m_StepCount = 0 Then
    ReDim m_Steps(0 To 63)
  ElseIf m_StepCount > UBound(m_Steps) Then
    ReDim Preserve m_Steps(0 To (((UBound(m_Steps) + 1) * 2) - 1))
  End If
  m_Steps(m_StepCount).Pos = Pos
  m_Steps(m_StepCount).Before = Before
  m_Steps(m_StepCount).After = After
  m_Steps(m_StepCount).Linked = Linked
  m_StepBytes = (m_StepBytes + (2@ * (UBound(After) + 1)))
  m_StepCount = (m_StepCount + 1)
  m_StepPos = m_StepCount
  Do While ((m_StepBytes > UNDO_MAX_BYTES) Or m_Steps(0).Linked) And (m_StepCount > 1)
    m_StepBytes = (m_StepBytes - (2@ * (UBound(m_Steps(0).After) + 1)))
    For j = 0 To (m_StepCount - 2)
      m_Steps(j) = m_Steps(j + 1)
    Next j
    m_StepCount = (m_StepCount - 1)
    Erase m_Steps(m_StepCount).Before
    Erase m_Steps(m_StepCount).After
    m_StepPos = m_StepCount
  Loop
End Sub
