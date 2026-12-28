VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "IsoFile"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'Reads the bytes of an image file (WORKPLAN T1.1). Its handle is opened with GENERIC_READ and nothing else.
'Positions are 64-bit, kept as Currency of whole bytes, as ../DiskEditor/DiskReader.cls does.

Private Const GENERIC_READ As Long = &H80000000
Private Const FILE_SHARE_READ As Long = &H1
Private Const OPEN_EXISTING As Long = 3
Private Const FILE_BEGIN As Long = 0
Private Const INVALID_HANDLE_VALUE As Long = -1
Private Const ERROR_HANDLE_EOF As Long = 38
Private Const ERROR_INVALID_HANDLE As Long = 6

Private Declare Function CreateFileW Lib "kernel32" (ByVal lpFileName As Long, ByVal dwDesiredAccess As Long, ByVal dwShareMode As Long, ByVal lpSecurityAttributes As Long, ByVal dwCreationDisposition As Long, ByVal dwFlagsAndAttributes As Long, ByVal hTemplateFile As Long) As Long
Private Declare Function ReadFile Lib "kernel32" (ByVal hFile As Long, ByVal lpBuffer As Long, ByVal nNumberOfBytesToRead As Long, lpNumberOfBytesRead As Long, ByVal lpOverlapped As Long) As Long
Private Declare Function SetFilePointerEx Lib "kernel32" (ByVal hFile As Long, ByVal liDistanceToMove As Currency, ByVal lpNewFilePointer As Long, ByVal dwMoveMethod As Long) As Long
Private Declare Function GetFileSizeEx Lib "kernel32" (ByVal hFile As Long, lpFileSize As Currency) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal hObject As Long) As Long
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, Source As Any, ByVal Length As Long)

Private m_Handle As Long
Private m_Path As String
Private m_Size As Currency
Private m_LastError As Long
Private m_InMemory As Boolean     'no file: the boot image of an ISO, in m_Data
Private m_Data() As Byte
Private m_Cd As CdImage           'no plain file: the image of a CD (WORKPLAN T6.3)

Private Sub Class_Initialize()
  m_Handle = INVALID_HANDLE_VALUE
End Sub

Private Sub Class_Terminate()
  CloseFile
End Sub

Public Property Get IsOpen() As Boolean
  IsOpen = ((m_Handle <> INVALID_HANDLE_VALUE) Or m_InMemory Or Not (m_Cd Is Nothing))
End Property

Public Property Get InMemory() As Boolean
  InMemory = m_InMemory
End Property

'Bytes instead of a file.
Friend Sub OpenBytes(b() As Byte)
  CloseFile
  m_Data = b
  m_InMemory = True
  m_Size = (UBound(b) + 1)
End Sub

'A CD image that is open, read as an ISO of it would be.
Friend Sub OpenCd(Cd As CdImage, ByVal FilePath As String)
  CloseFile
  Set m_Cd = Cd
  m_Path = FilePath
  m_Size = Cd.Size
End Sub

Public Property Get Path() As String
  Path = m_Path
End Property

'The size in bytes.
Public Property Get Size() As Currency
  Size = m_Size
End Property

'The Windows error of the last read that failed.
Public Property Get LastError() As Long
  LastError = m_LastError
End Property

'Opens a file for reading; no other program can write to it while it is open. Returns 0 or the Windows error.
Public Function OpenFile(ByVal FilePath As String) As Long
  Dim h As Long, c As Currency
  CloseFile
  h = CreateFileW(StrPtr(FilePath), GENERIC_READ, FILE_SHARE_READ, 0&, OPEN_EXISTING, 0&, 0&)
  If h = INVALID_HANDLE_VALUE Then
    OpenFile = Err.LastDllError
    Exit Function
  End If
  If GetFileSizeEx(h, c) = 0 Then
    OpenFile = Err.LastDllError
    Call CloseHandle(h)
    Exit Function
  End If
  m_Handle = h
  m_Path = FilePath
  m_Size = (c * 10000@)
End Function

Public Sub CloseFile()
  If m_Handle <> INVALID_HANDLE_VALUE Then Call CloseHandle(m_Handle)
  m_Handle = INVALID_HANDLE_VALUE
  m_Path = ""
  m_Size = 0
  m_InMemory = False
  Erase m_Data
  Set m_Cd = Nothing
End Sub

'Reads Count bytes from Position into Buffer, which must already hold (Offset + Count) bytes from index 0.
'All of them or none: False (and LastError) when the file ends before them or cannot be read.
Public Function ReadInto(ByVal Position As Currency, ByVal Count As Long, Buffer() As Byte, ByVal Offset As Long) As Boolean
  Dim got As Long
  m_LastError = 0
  If Count = 0 Then
    ReadInto = True
    Exit Function
  End If
  If Not IsOpen Then
    m_LastError = ERROR_INVALID_HANDLE
  ElseIf (Position < 0) Or (Count < 0) Or ((Position + Count) > m_Size) Then
    m_LastError = ERROR_HANDLE_EOF
  ElseIf m_InMemory Then
    CopyMemory Buffer(Offset), m_Data(CLng(Position)), Count
    ReadInto = True
  ElseIf Not (m_Cd Is Nothing) Then
    ReadInto = m_Cd.ReadInto(Position, Count, Buffer, Offset)
    m_LastError = m_Cd.LastError
  ElseIf SetFilePointerEx(m_Handle, (Position / 10000@), 0&, FILE_BEGIN) = 0 Then
    m_LastError = Err.LastDllError
  ElseIf ReadFile(m_Handle, VarPtr(Buffer(Offset)), Count, got, 0&) = 0 Then
    m_LastError = Err.LastDllError
  ElseIf got <> Count Then
    m_LastError = ERROR_HANDLE_EOF
  Else
    ReadInto = True
  End If
End Function

'As ReadInto, into Buffer sized here to Count bytes.
Public Function ReadBytes(ByVal Position As Currency, ByVal Count As Long, Buffer() As Byte) As Boolean
  If Count <= 0 Then Exit Function
  ReDim Buffer(0 To (Count - 1))
  ReadBytes = ReadInto(Position, Count, Buffer, 0)
End Function
