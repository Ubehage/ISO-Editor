VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior = 0  'vbNone
  MTSTransactionMode = 0  'NotAnMTSObject
END
Attribute VB_Name = "BootSource"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'A boot image that is to come into the image, or the order to take the old one out (WORKPLAN T3.1). It is held in
'memory, so the file it came from may change or go away. It is not changed any more once an image has it.

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, Source As Any, ByVal Length As Long)

Public Removed As Boolean
Public Origin As String         'where it is from, for the window: "Windows 11.iso"
Public Media As Long            'as in BOOT_ENTRY
Public LoadSegment As Long
Public SystemType As Long
Public SectorCount As Long
Public InfoTable As Boolean
Public Grub2Info As Boolean

Private m_Data() As Byte
Private m_Size As Long

Public Property Get Size() As Long
  Size = m_Size
End Property

Friend Sub SetData(b() As Byte)
  m_Data = b
  m_Size = (UBound(b) + 1)
End Sub

Friend Sub GetData(b() As Byte)
  b = m_Data
End Sub

'Count bytes from Offset on into b, which must already hold them.
Friend Function ReadInto(ByVal Offset As Long, ByVal Count As Long, b() As Byte) As Boolean
  If (Offset < 0) Or (Count < 1) Or ((Offset + Count) > m_Size) Then Exit Function
  CopyMemory b(0), m_Data(Offset), Count
  ReadInto = True
End Function
