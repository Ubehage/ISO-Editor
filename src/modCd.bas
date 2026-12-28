Attribute VB_Name = "modCd"
Option Explicit

'What the images of whole CDs share (WORKPLAN T6.3): a track, and reading the numbers and texts of their sheets.
'CdImage.cls reads the images.

Public Type CD_TRACK
  Number As Long
  Session As Long
  Audio As Boolean
  Mode2 As Boolean        'its sectors have the 8 bytes before the data that tell Form 1 from Form 2
  File As Long            'index of the file it is in
  Pos As Currency         'where its first sector is in the file
  Stride As Long          'bytes from one sector to the next
  Skip As Long            'where the data is in a sector
  Lba As Long             'its first sector's number on the disc
  Count As Long           'sectors
  GapAfter As Long        'how many of its last sectors are the gap before the next track
  Title As String         'the name a cue sheet gives it, or ""
  Swap As Boolean         'audio with the high byte first
  FileStart As Currency   'the part of the file that holds tracks
  FileEnd As Currency
End Type

Private Const CP_ACP As Long = 0
Private Declare Function MultiByteToWideChar Lib "kernel32" (ByVal CodePage As Long, ByVal dwFlags As Long, lpMultiByteStr As Any, ByVal cbMultiByte As Long, ByVal lpWideCharStr As Long, ByVal cchWideChar As Long) As Long

Public Function U32BE(b() As Byte, ByVal p As Long) As Currency
  U32BE = ((((((CCur(b(p)) * 256) + b(p + 1)) * 256) + b(p + 2)) * 256) + b(p + 3))
End Function

'Up to 2^47; more is given as -1.
Public Function U64BE(b() As Byte, ByVal p As Long) As Currency
  If U32BE(b, p) > 32767 Then U64BE = -1 Else U64BE = ((U32BE(b, p) * 4294967296@) + U32BE(b, (p + 4)))
End Function

'A sheet's bytes as text: UTF-8 when they are valid UTF-8, else the PC's own letters.
Public Function SheetDecode(b() As Byte) As String
  Dim n As Long, s As String, i As Long, plain As Boolean
  s = ByteText(b, 0, (UBound(b) + 1))
  If Left$(s, 3) = (ChrW$(&HEF) & ChrW$(&HBB) & ChrW$(&HBF)) Then
    SheetDecode = Utf8Text(Mid$(s, 4))
    Exit Function
  End If
  SheetDecode = Utf8Text(s)
  plain = True
  For i = 0 To UBound(b)
    If b(i) > 127 Then plain = False
  Next i
  If plain Or (SheetDecode <> s) Then Exit Function
  n = MultiByteToWideChar(CP_ACP, 0&, b(0), (UBound(b) + 1), 0&, 0&)
  If n <= 0 Then Exit Function
  SheetDecode = String$(n, vbNullChar)
  Call MultiByteToWideChar(CP_ACP, 0&, b(0), (UBound(b) + 1), StrPtr(SheetDecode), n)
End Function

'Sectors of an audio track as minutes and seconds.
Public Function TrackTime(ByVal Sectors As Long) As String
  TrackTime = (CStr((Sectors \ 75) \ 60) & ":" & Format$(((Sectors \ 75) Mod 60), "00"))
End Function
