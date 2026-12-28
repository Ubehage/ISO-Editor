Attribute VB_Name = "modBytes"
Option Explicit

'Numbers and text in the bytes of an image, and the types the readers share (WORKPLAN T1.1).

Public Const ISO_SECTOR As Long = 2048

Public Enum IsoTree
  itAuto = 0
  itUdf = 1
  itRockRidge = 2
  itJoliet = 3
  itIso9660 = 4
  itFat = 5       'a floppy image
End Enum

Public Enum IsoNodeKind
  nkFile = 0
  nkFolder = 1
  nkLink = 2      'a symbolic link (Rock Ridge, UDF): LinkTarget
  nkSpecial = 3   'a device, pipe or socket
End Enum

'The UDF descriptors kept for saving, as they are stored.
Public Enum UdfRaw
  urVolume = 0            'primary volume descriptor
  urImplementation = 1    'implementation use volume descriptor
  urLogical = 2           'logical volume descriptor
  urFileSet = 3
End Enum

'A file or folder of an image. Folders have extents too: where their own records lie.
Public Type ISO_NODE
  Name As String
  Kind As IsoNodeKind
  Parent As Long          'index of the folder it is in; -1 for the root
  FirstChild As Long      '-1 = none
  LastChild As Long
  NextSibling As Long
  Size As Currency
  HasDate As Boolean
  Modified As Date        'UTC
  FirstExtent As Long     'index in the image's extents
  ExtentCount As Long
  Hidden As Boolean
  Incomplete As Boolean   'some of its data lies past the end of the image, or could not be located
  HasMode As Boolean      'Rock Ridge or UDF owner and permissions
  Mode As Long
  Uid As Currency
  Gid As Currency
  LinkTarget As String
  Added As Boolean        'changes that are not saved yet (IsoImage, "Changes"):
  Removed As Boolean
  OldName As String       'the name in the image, once it has been changed
  Source As String        'a file on a disk ("\\?\C:\...") that gives the data instead of the extents
  Id As String            'for saving: ISO 9660 and Joliet: the name as it is stored, with its version
  Extra As String         'ISO 9660: the rest of its record (the Rock Ridge entries), one character per byte
  Entry As Currency       'UDF: byte position of its file entry; 0 = none
End Type

Public Type ISO_EXTENT
  Pos As Currency         'byte position in the image; -1 = not recorded, reads as zeros
  Length As Currency
End Type

Private Const CP_OEMCP As Long = 1
Private Const CP_UTF8 As Long = 65001
Private Const MB_ERR_INVALID_CHARS As Long = 8
Private Declare Function MultiByteToWideChar Lib "kernel32" (ByVal CodePage As Long, ByVal dwFlags As Long, lpMultiByteStr As Any, ByVal cbMultiByte As Long, ByVal lpWideCharStr As Long, ByVal cchWideChar As Long) As Long

Public Function U16(b() As Byte, ByVal p As Long) As Long
  U16 = (b(p) + (b(p + 1) * 256&))
End Function

'32 bits without a sign, as Currency.
Public Function U32(b() As Byte, ByVal p As Long) As Currency
  U32 = ((b(p) + (b(p + 1) * 256&) + (b(p + 2) * 65536)) + (b(p + 3) * 16777216@))
End Function

'64 bits; -1 when it is more than any image can hold (over 2^48).
Public Function U64(b() As Byte, ByVal p As Long) As Currency
  If (b(p + 6) <> 0) Or (b(p + 7) <> 0) Then
    U64 = -1
  Else
    U64 = (U32(b, p) + ((b(p + 4) + (b(p + 5) * 256&)) * 4294967296@))
  End If
End Function

'32 bits as Long (the top bit is the sign): for flags and modes.
Public Function L32(b() As Byte, ByVal p As Long) As Long
  Dim c As Currency
  c = U32(b, p)
  If c > 2147483647@ Then L32 = CLng(c - 4294967296@) Else L32 = CLng(c)
End Function

'n bytes as text, one character per byte.
Public Function ByteText(b() As Byte, ByVal p As Long, ByVal n As Long) As String
  Dim i As Long, s As String
  If n <= 0 Then Exit Function
  s = Space$(n)
  For i = 0 To (n - 1)
    Mid$(s, (i + 1), 1) = ChrW$(b(p + i))
  Next i
  ByteText = s
End Function

'n bytes of UTF-16, high byte first (Joliet, UDF). An odd last byte is ignored.
Public Function WideText(b() As Byte, ByVal p As Long, ByVal n As Long) As String
  Dim i As Long, s As String, c As Long
  n = (n \ 2)
  If n <= 0 Then Exit Function
  s = Space$(n)
  For i = 0 To (n - 1)
    c = ((b(p + (i * 2)) * 256&) + b(p + (i * 2) + 1))
    If c > 32767 Then c = (c - 65536)
    Mid$(s, (i + 1), 1) = ChrW$(c)
  Next i
  WideText = s
End Function

'Text from ByteText whose bytes are UTF-8 (Rock Ridge). Bytes that are not valid UTF-8 are left one by one.
Public Function Utf8Text(ByVal Text As String) As String
  Dim b() As Byte, i As Long, n As Long, s As String, plain As Boolean
  Utf8Text = Text
  If Len(Text) = 0 Then Exit Function
  ReDim b(0 To (Len(Text) - 1))
  plain = True
  For i = 1 To Len(Text)
    b(i - 1) = (AscW(Mid$(Text, i, 1)) And 255)
    If b(i - 1) > 127 Then plain = False
  Next i
  If plain Then Exit Function
  n = MultiByteToWideChar(CP_UTF8, MB_ERR_INVALID_CHARS, b(0), Len(Text), 0&, 0&)
  If n = 0 Then Exit Function
  s = Space$(n)
  Call MultiByteToWideChar(CP_UTF8, MB_ERR_INVALID_CHARS, b(0), Len(Text), StrPtr(s), n)
  Utf8Text = s
End Function

'Text from ByteText in the PC's DOS code page: old discs have such names, and Windows shows them so.
Public Function OemText(ByVal Text As String) As String
  Dim b() As Byte, i As Long, n As Long, s As String, plain As Boolean
  OemText = Text
  If Len(Text) = 0 Then Exit Function
  ReDim b(0 To (Len(Text) - 1))
  plain = True
  For i = 1 To Len(Text)
    b(i - 1) = (AscW(Mid$(Text, i, 1)) And 255)
    If b(i - 1) > 127 Then plain = False
  Next i
  If plain Then Exit Function
  n = MultiByteToWideChar(CP_OEMCP, 0&, b(0), Len(Text), 0&, 0&)
  If n = 0 Then Exit Function
  s = Space$(n)
  Call MultiByteToWideChar(CP_OEMCP, 0&, b(0), Len(Text), StrPtr(s), n)
  OemText = s
End Function

'Text without the spaces and zeros that fill up a field.
Public Function TrimField(ByVal Text As String) As String
  Dim n As Long
  n = InStr(Text, vbNullChar)
  If n > 0 Then Text = Left$(Text, (n - 1))
  TrimField = Trim$(Text)
End Function

'A date from its parts, moved by OffsetMinutes to UTC. False when the parts are no date.
Public Function MakeDate(ByVal y As Long, ByVal m As Long, ByVal d As Long, ByVal h As Long, ByVal n As Long, ByVal s As Long, ByVal OffsetMinutes As Long, Result As Date) As Boolean
  If (y < 1900) Or (y > 9000) Or (m < 1) Or (m > 12) Or (d < 1) Or (d > 31) Then Exit Function
  If (h > 23) Or (n > 59) Or (s > 60) Or (Abs(OffsetMinutes) > 1440) Then Exit Function
  If Day(DateSerial(y, m, d)) <> d Then Exit Function
  Result = DateAdd("n", -OffsetMinutes, (DateSerial(y, m, d) + TimeSerial(h, n, s)))
  MakeDate = True
End Function
