Attribute VB_Name = "modPut"
Option Explicit

'Writes numbers and text into bytes, and bytes into a new image file (WORKPLAN T2.2). The file is always a new one:
'CREATE_NEW fails when the name is taken, so nothing that exists can be opened for writing here.

Private Const GENERIC_READ As Long = &H80000000
Private Const GENERIC_WRITE As Long = &H40000000
Private Const CREATE_NEW As Long = 1
Private Const FILE_ATTRIBUTE_NORMAL As Long = &H80
Private Const FILE_FLAG_SEQUENTIAL_SCAN As Long = &H8000000
Private Const FILE_BEGIN As Long = 0
Private Const INVALID_HANDLE_VALUE As Long = -1
Private Const BUFFER_SIZE As Long = 1048576
Private Const CP_OEMCP As Long = 1
Private Const CP_UTF8 As Long = 65001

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

Private Declare Sub GetSystemTime Lib "kernel32" (lpSystemTime As SYSTEMTIME)
Private Declare Function CreateFileW Lib "kernel32" (ByVal lpFileName As Long, ByVal dwDesiredAccess As Long, ByVal dwShareMode As Long, ByVal lpSecurityAttributes As Long, ByVal dwCreationDisposition As Long, ByVal dwFlagsAndAttributes As Long, ByVal hTemplateFile As Long) As Long
Private Declare Function WriteFile Lib "kernel32" (ByVal hFile As Long, lpBuffer As Any, ByVal nNumberOfBytesToWrite As Long, lpNumberOfBytesWritten As Long, ByVal lpOverlapped As Long) As Long
Private Declare Function SetFilePointerEx Lib "kernel32" (ByVal hFile As Long, ByVal liDistanceToMove As Currency, ByVal lpNewFilePointer As Long, ByVal dwMoveMethod As Long) As Long
Private Declare Function SetEndOfFile Lib "kernel32" (ByVal hFile As Long) As Long
Private Declare Function FlushFileBuffers Lib "kernel32" (ByVal hFile As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal hObject As Long) As Long
Private Declare Function WideCharToMultiByte Lib "kernel32" (ByVal CodePage As Long, ByVal dwFlags As Long, ByVal lpWideCharStr As Long, ByVal cchWideChar As Long, lpMultiByteStr As Any, ByVal cbMultiByte As Long, ByVal lpDefaultChar As Long, ByVal lpUsedDefaultChar As Long) As Long
Private Declare Function RtlComputeCrc32 Lib "ntdll" (ByVal dwInitial As Long, pData As Any, ByVal iLen As Long) As Long
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, Source As Any, ByVal Length As Long)

Private m_File As Long           '0 = none
Private m_Buffer() As Byte
Private m_Used As Long
Private m_Position As Currency   'bytes written, those in the buffer included
Private m_Error As Long

'--- Numbers ---

Public Sub PutU16(b() As Byte, ByVal p As Long, ByVal v As Long)
  b(p) = (v And 255)
  b(p + 1) = ((v \ 256) And 255)
End Sub

Public Sub PutU32(b() As Byte, ByVal p As Long, ByVal v As Currency)
  Dim i As Long, q As Currency
  For i = 0 To 3
    q = Int(v / 256)
    b(p + i) = CByte(v - (q * 256))
    v = q
  Next i
End Sub

Public Sub PutU64(b() As Byte, ByVal p As Long, ByVal v As Currency)
  Dim q As Currency
  q = Int(v / 4294967296@)
  PutU32 b, p, (v - (q * 4294967296@))
  PutU32 b, (p + 4), q
End Sub

'High byte first.
Public Sub PutB16(b() As Byte, ByVal p As Long, ByVal v As Long)
  b(p) = ((v \ 256) And 255)
  b(p + 1) = (v And 255)
End Sub

Public Sub PutB32(b() As Byte, ByVal p As Long, ByVal v As Currency)
  Dim i As Long, q As Currency
  For i = 3 To 0 Step -1
    q = Int(v / 256)
    b(p + i) = CByte(v - (q * 256))
    v = q
  Next i
End Sub

'Both ways, one after the other, as ISO 9660 stores most numbers.
Public Sub PutBoth16(b() As Byte, ByVal p As Long, ByVal v As Long)
  PutU16 b, p, v
  PutB16 b, (p + 2), v
End Sub

Public Sub PutBoth32(b() As Byte, ByVal p As Long, ByVal v As Currency)
  PutU32 b, p, v
  PutB32 b, (p + 4), v
End Sub

Public Function GetB32(b() As Byte, ByVal p As Long) As Currency
  GetB32 = ((b(p) * 16777216@) + (b(p + 1) * 65536) + (b(p + 2) * 256&) + b(p + 3))
End Function

'A Long as 32 bits without a sign.
Public Function Unsigned(ByVal v As Long) As Currency
  Unsigned = v
  If v < 0 Then Unsigned = (Unsigned + 4294967296@)
End Function

'--- Text ---

'Text of one character per byte.
Public Sub PutBytes(b() As Byte, ByVal p As Long, ByVal Text As String)
  Dim i As Long
  For i = 1 To Len(Text)
    b((p + i) - 1) = (AscW(Mid$(Text, i, 1)) And 255)
  Next i
End Sub

'UTF-16 with the high byte first.
Public Sub PutWide(b() As Byte, ByVal p As Long, ByVal Text As String)
  Dim i As Long, c As Long
  For i = 1 To Len(Text)
    c = (AscW(Mid$(Text, i, 1)) And &HFFFF&)
    b(p + ((i - 1) * 2)) = (c \ 256)
    b(p + ((i - 1) * 2) + 1) = (c And 255)
  Next i
End Sub

'A field of n bytes filled up with spaces.
Public Sub PutField(b() As Byte, ByVal p As Long, ByVal n As Long, ByVal Text As String)
  PutBytes b, p, Left$((Text & Space$(n)), n)
End Sub

Public Sub PutWideField(b() As Byte, ByVal p As Long, ByVal n As Long, ByVal Text As String)
  PutWide b, p, Left$((Text & Space$(n \ 2)), (n \ 2))
  If (n And 1) <> 0 Then b((p + n) - 1) = 0
End Sub

Public Sub PutZeros(b() As Byte, ByVal p As Long, ByVal n As Long)
  Dim i As Long
  For i = p To ((p + n) - 1)
    b(i) = 0
  Next i
End Sub

'Text as the bytes of a code page, one character per byte.
Private Function ToBytes(ByVal Text As String, ByVal CodePage As Long) As String
  Dim b() As Byte, n As Long
  If Len(Text) = 0 Then Exit Function
  ReDim b(0 To ((Len(Text) * 4) - 1))
  n = WideCharToMultiByte(CodePage, 0&, StrPtr(Text), Len(Text), b(0), (UBound(b) + 1), 0&, 0&)
  ToBytes = ByteText(b, 0, n)
End Function

Public Function Utf8Bytes(ByVal Text As String) As String
  Utf8Bytes = ToBytes(Text, CP_UTF8)
End Function

Public Function OemBytes(ByVal Text As String) As String
  OemBytes = ToBytes(Text, CP_OEMCP)
End Function

'--- Checksums ---

'CRC-32, continued from Seed (0 to begin).
Public Function CrcOf(ByVal Seed As Long, b() As Byte, ByVal Count As Long) As Long
  If Count > 0 Then CrcOf = RtlComputeCrc32(Seed, b(0), Count) Else CrcOf = Seed
End Function

'--- The new file ---

'Makes the file and gives it its full size, so that a full disk is known at once. 0 or the Windows error.
Public Function OutCreate(ByVal Path As String, ByVal Size As Currency) As Long
  Dim h As Long
  OutClose
  h = CreateFileW(StrPtr(Path), (GENERIC_READ Or GENERIC_WRITE), 0&, 0&, CREATE_NEW, (FILE_ATTRIBUTE_NORMAL Or FILE_FLAG_SEQUENTIAL_SCAN), 0&)
  If h = INVALID_HANDLE_VALUE Then
    OutCreate = Err.LastDllError
    Exit Function
  End If
  m_File = h
  m_Used = 0
  m_Position = 0
  m_Error = 0
  ReDim m_Buffer(0 To (BUFFER_SIZE - 1))
  If SetFilePointerEx(h, (Size / 10000@), 0&, FILE_BEGIN) = 0 Then
    OutCreate = Err.LastDllError
  ElseIf SetEndOfFile(h) = 0 Then
    OutCreate = Err.LastDllError
  ElseIf SetFilePointerEx(h, 0@, 0&, FILE_BEGIN) = 0 Then
    OutCreate = Err.LastDllError
  End If
End Function

Public Property Get OutError() As Long
  OutError = m_Error
End Property

Public Property Get OutPosition() As Currency
  OutPosition = m_Position
End Property

Private Function Flush() As Boolean
  Dim done As Long
  Flush = True
  If m_Used = 0 Then Exit Function
  If WriteFile(m_File, m_Buffer(0), m_Used, done, 0&) = 0 Then
    m_Error = Err.LastDllError
    Flush = False
  ElseIf done <> m_Used Then
    m_Error = 112     'the disk is full
    Flush = False
  End If
  m_Used = 0
End Function

'The first Count bytes of b, after what was written before.
Public Function OutWrite(b() As Byte, ByVal Count As Long) As Boolean
  Dim done As Long, n As Long
  Do While done < Count
    If m_Used = BUFFER_SIZE Then
      If Not Flush() Then Exit Function
    End If
    n = (Count - done)
    If n > (BUFFER_SIZE - m_Used) Then n = (BUFFER_SIZE - m_Used)
    CopyMemory m_Buffer(m_Used), b(done), n
    m_Used = (m_Used + n)
    done = (done + n)
  Loop
  m_Position = (m_Position + Count)
  OutWrite = True
End Function

'Zeros up to a byte position. What was already written past it is a fault in the plan.
Public Function OutPadTo(ByVal Position As Currency) As Boolean
  Dim z() As Byte, n As Long
  If Position < m_Position Then Err.Raise vbObjectError, , ("the plan overlaps at " & CStr(Position))
  ReDim z(0 To 65535)
  Do While m_Position < Position
    If (Position - m_Position) > 65536 Then n = 65536 Else n = CLng(Position - m_Position)
    If Not OutWrite(z, n) Then Exit Function
  Loop
  OutPadTo = True
End Function

'The rest is written, down to the disk itself. False: OutError.
Public Function OutFinish() As Boolean
  If Not Flush() Then Exit Function
  If FlushFileBuffers(m_File) = 0 Then
    m_Error = Err.LastDllError
    Exit Function
  End If
  OutClose
  OutFinish = True
End Function

Public Sub OutClose()
  If m_File <> 0 Then Call CloseHandle(m_File)
  m_File = 0
  m_Used = 0
  Erase m_Buffer
End Sub

'The dates in an image are in UTC.
Public Function UtcNow() As Date
  Dim u As SYSTEMTIME
  Call GetSystemTime(u)
  UtcNow = (DateSerial(u.wYear, u.wMonth, u.wDay) + TimeSerial(u.wHour, u.wMinute, u.wSecond))
End Function
