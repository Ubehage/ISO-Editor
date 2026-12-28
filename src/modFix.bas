Attribute VB_Name = "modFix"
Option Explicit

'After bytes were changed in the Sectors view (WORKPLAN T4.2):
'  - FixBytes keeps right what depends on them: the second copy of numbers that are stored twice, and checksums.
'    modStruct says which fields those are and what they should be. What it changes is one step with the change itself.
'  - WriteBytes and CheckBytes save them: a copy of the image with those bytes changed, and nothing else. frmSave then
'    puts it in the place of the old one, as every save (modSave).

Private Const BLOCK_SECTORS As Long = 512      '1 MiB at once
Private Const MAX_FIXES As Long = 64

Private Declare Function RtlCompareMemory Lib "ntdll" (Source1 As Any, Source2 As Any, ByVal Length As Long) As Long

Private m_Reader As SectorReader
Private m_From(0 To MAX_FIXES) As Currency     'what was changed: first by the user, then here
Private m_To(0 To MAX_FIXES) As Currency
Private m_Count As Long
Private m_Text As String

'Length bytes at Pos were changed. Returns what was updated with them ("Blocks (second copy), Checksum"), or "".
Public Function FixBytes(Reader As SectorReader, ByVal Pos As Currency, ByVal Length As Long) As String
  Dim p As Currency, finish As Currency, after As Currency, place As STRUCT_PLACE, info As STRUCT_INFO, i As Long, at As Currency
  Set m_Reader = Reader
  m_Text = ""
  finish = (Pos + Length)
  p = Pos
  Do While p < finish
    StructAt p, place
    after = (Int(p / m_Reader.SectorSize) + 1) * Reader.SectorSize
    'Every structure starts its own list: a checksum is made only from bytes near it.
    m_Count = 1
    m_From(0) = p
    m_To(0) = finish
    Select Case place.Kind
      Case skVolume, skFolder
        Call DescribeAt(p, info)
        If (info.Start + info.Length) > p Then after = (info.Start + info.Length)
        If m_To(0) > after Then m_To(0) = after
        Mirror info
      Case skUdf, skCatalog, skGptHeader
        FixAt p
        If (place.Start + place.Length) > p Then after = (place.Start + place.Length)
      Case skUdfFolder
        Call DescribeAt(p, info)
        FixAt p
        If ((info.Start + info.Length) > p) And ((info.Start + info.Length) < after) Then after = (info.Start + info.Length)
        'A small folder may lie in its own file entry, which has a checksum over it.
        FixAt (Int(p / m_Reader.SectorSize) * Reader.SectorSize)
      Case skGptEntry
        m_To(0) = finish
        FixAt StructGptHeader(place.Index)
        after = (place.Start + place.Length)
      Case skFile, skBootImage
        For i = 0 To (StructBootCount() - 1)
          at = StructInfoTable(i)
          If at >= 0 Then FixAt at
        Next i
        after = (place.Start + place.Length)
    End Select
    p = after
  Loop
  FixBytes = m_Text
  Set m_Reader = Nothing
End Function

'The other half of numbers that are stored low byte first and then high byte first.
Private Sub Mirror(Info As STRUCT_INFO)
  Dim i As Long, k As Long, n As Long, b() As Byte, c() As Byte, src As Long
  For i = 0 To (Info.FieldCount - 1)
    With Info.Fields(i)
      If .Both And (m_From(0) < (.Pos + .Length)) And (m_To(0) > .Pos) Then
        n = (.Length \ 2)
        If m_Reader.ReadBytes(.Pos, .Length, b) Then
          If m_From(0) >= (.Pos + n) Then src = n Else src = 0
          ReDim c(0 To (n - 1))
          For k = 0 To (n - 1)
            c(k) = b((src + (n - 1)) - k)
          Next k
          PutFix (.Pos + (n - src)), c, (.Name & " (second copy)")
        End If
      End If
    End With
  Next i
End Sub

'The checksums of the structure at Pos that are made from changed bytes. One may be part of another one's bytes, so it is
'looked at until nothing changes. A checksum the user has just typed stays as typed.
Private Sub FixAt(ByVal Pos As Currency)
  Dim info As STRUCT_INFO, i As Long, again As Boolean, b() As Byte, k As Long
  Do
    again = False
    Call DescribeAt(Pos, info)
    i = 0
    'Not left from within the With: that would keep the list locked, and the next DescribeAt fills it anew.
    Do While (i < info.FieldCount) And (Not again)
      With info.Fields(i)
        If (.Check = CHECK_FAILED) And (Len(.Fix) > 0) And (.Pos >= 0) Then
          If Touched(.Pos, .Length, .CoverStart, .CoverLength) Then
            ReDim b(0 To (Len(.Fix) - 1))
            For k = 0 To (Len(.Fix) - 1)
              b(k) = AscW(Mid$(.Fix, (k + 1), 1))
            Next k
            again = PutFix(.Pos, b, .Name)
          End If
        End If
      End With
      i = (i + 1)
    Loop
  Loop While again And (m_Count < MAX_FIXES)
End Sub

'Were bytes changed that a checksum at Pos is made from.
Private Function Touched(ByVal Pos As Currency, ByVal Length As Long, ByVal CoverStart As Currency, ByVal CoverLength As Currency) As Boolean
  Dim i As Long
  If (m_From(0) >= Pos) And (m_To(0) <= (Pos + Length)) Then Exit Function
  For i = 0 To (m_Count - 1)
    If (m_From(i) >= Pos) And (m_To(i) <= (Pos + Length)) Then
      'Put here already.
    ElseIf CoverStart < 0 Then
      Touched = True
    ElseIf (m_From(i) < (CoverStart + CoverLength)) And (m_To(i) > CoverStart) Then
      Touched = True
    End If
  Next i
End Function

Private Function PutFix(ByVal Pos As Currency, b() As Byte, ByVal Name As String) As Boolean
  Dim old() As Byte, i As Long, same As Boolean, s As String
  If Not m_Reader.ReadBytes(Pos, (UBound(b) + 1), old) Then Exit Function
  same = True
  For i = 0 To UBound(b)
    If b(i) <> old(i) Then same = False
  Next i
  If same Then Exit Function
  If Not m_Reader.ChangeBytes(Pos, b, s, True) Then Exit Function
  PutFix = True
  If m_Count <= MAX_FIXES Then
    m_From(m_Count) = Pos
    m_To(m_Count) = (Pos + UBound(b) + 1)
    m_Count = (m_Count + 1)
  End If
  If InStr((", " & m_Text & ","), (", " & Name & ",")) = 0 Then
    If Len(m_Text) < 100 Then m_Text = (m_Text & IIf(Len(m_Text) > 0, ", ", "") & Name)
  End If
End Function

'--- Saving ---

'Writes the image with the changed bytes to Path, a file that must not exist yet. Returns "" when all is written, "-"
'when the user has cancelled, else what went wrong. The unfinished file is deleted then.
Public Function WriteBytes(Reader As SectorReader, ByVal Path As String, Progress As SaveProgress) As String
  Dim e As Long, s As String, b() As Byte, errs() As Long, at As Currency, n As Long, i As Long, count As Long
  e = OutCreate(Path, Reader.Size)
  If e <> 0 Then
    WriteBytes = ErrorText(e)
    If (e <> 80) And (e <> 183) Then DropFile Path
    Exit Function
  End If
  On Error GoTo Failed
  Do While at < Reader.SectorCount
    If Not Progress.Report((at * Reader.SectorSize), (Reader.Size * 2), "Copying the image") Then
      s = "-"
      Exit Do
    End If
    n = Reader.ReadSectors(at, BLOCK_SECTORS, b, errs)
    If n = 0 Then s = "The open image can no longer be read."
    For i = 0 To (n - 1)
      If errs(i) <> 0 Then
        s = ("Sector " & NumText(at + i) & " cannot be read: " & ErrorText(errs(i)))
        Exit For
      End If
    Next i
    If Len(s) > 0 Then Exit Do
    'The last sector may be a part of one.
    count = (n * Reader.SectorSize)
    If ((at * Reader.SectorSize) + count) > Reader.Size Then count = CLng(Reader.Size - (at * Reader.SectorSize))
    If Not OutWrite(b, count) Then
      s = ErrorText(OutError)
      Exit Do
    End If
    at = (at + n)
  Loop
  If Len(s) = 0 Then
    If Not OutFinish() Then s = ErrorText(OutError)
  End If
Done:
  If Len(s) > 0 Then DropFile Path
  WriteBytes = s
  Exit Function
Failed:
  s = ("The new image could not be written: " & Err.Description & ".")
  Resume Done
End Function

'Compares the new file with the open image itself: the changed bytes, and only those, must differ. Returns "", "-" when
'cancelled, or what is wrong.
Public Function CheckBytes(Image As IsoImage, Reader As SectorReader, ByVal Path As String, Progress As SaveProgress) As String
  Dim f As IsoFile, e As Long, old() As Byte, new2() As Byte, at As Currency, n As Long, i As Long, differ As Currency
  On Error GoTo Failed
  Set f = New IsoFile
  e = f.OpenFile(Path)
  If e <> 0 Then
    CheckBytes = ErrorText(e)
    Exit Function
  End If
  If f.Size <> Image.Size Then CheckBytes = "The size is wrong."
  n = (BLOCK_SECTORS * Reader.SectorSize)
  ReDim old(0 To (n - 1))
  ReDim new2(0 To (n - 1))
  Do While (at < Image.Size) And (Len(CheckBytes) = 0)
    If Not Progress.Report((Image.Size + at), (Image.Size * 2), "Checking the new image") Then CheckBytes = "-"
    If (Image.Size - at) < n Then n = CLng(Image.Size - at)
    If Not Image.ReadPart(at, n, old, 0) Then
      CheckBytes = "The open image can no longer be read."
    ElseIf Not f.ReadInto(at, n, new2, 0) Then
      CheckBytes = ("The new image cannot be read back: " & ErrorText(f.LastError))
    ElseIf RtlCompareMemory(old(0), new2(0), n) <> n Then
      For i = 0 To (n - 1)
        If old(i) <> new2(i) Then
          differ = (differ + 1)
          If Not IsChange(Reader, (at + i), new2(i)) Then
            CheckBytes = ("The byte at 0x" & HexText(at + i) & " is not what was written.")
            Exit For
          End If
        End If
      Next i
    End If
    at = (at + n)
  Loop
  If (Len(CheckBytes) = 0) And (differ <> Reader.ChangedBytes) Then CheckBytes = "Not all changed bytes are in it."
  f.CloseFile
  Exit Function
Failed:
  CheckBytes = ("The new image could not be checked: " & Err.Description & ".")
End Function

Private Function IsChange(Reader As SectorReader, ByVal Pos As Currency, ByVal Value As Byte) As Boolean
  Dim i As Long, old() As Byte, cur() As Byte
  i = Reader.EditIndex(Int(Pos / Reader.SectorSize))
  If i < 0 Then Exit Function
  Reader.GetEdit i, old, cur
  IsChange = (cur(CLng(Pos - (Int(Pos / Reader.SectorSize) * Reader.SectorSize))) = Value)
End Function
