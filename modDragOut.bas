Attribute VB_Name = "modDragOut"
Option Explicit

'Dragging files and folders of the image out to Explorer (WORKPLAN T1.2), without temporary files: Explorer is
'offered a list of names (CFSTR_FILEDESCRIPTORW) and reads each file's data from this program while it copies
'(CFSTR_FILECONTENTS, one IStream per file).
'
'VB6 cannot offer these formats itself, so the three COM objects are made by hand: a block of memory whose first
'four bytes point to a table of the functions below, and whose next four are the object's number (slot) in the
'arrays here. IDataObject and IStream live until the last Release: Explorer may keep them after the drop. All
'calls arrive on the program's only thread. No function here may raise an error: each one catches its own.

Private Type GUID_LONGS
  D1 As Long
  D2 As Long
  D3 As Long
  D4 As Long
End Type

Private Type FORMATETC
  cfFormat As Integer
  Reserved As Integer
  ptd As Long
  dwAspect As Long
  lindex As Long
  tymed As Long
End Type

Private Type DATA_OBJECT
  Refs As Long            '0 = the slot is free
  Image As IsoImage
  Plan As EXTRACT_PLAN
End Type

Private Type STREAM_OBJECT
  Refs As Long
  Image As IsoImage
  Node As Long
  Size As Currency
  Pos As Currency
End Type

'A drag of more than this is refused: every entry takes 592 bytes at once. "Extract..." has no limit.
Public Const DRAG_MAX_ITEMS As Long = 100000

Private Const S_OK As Long = 0
Private Const S_FALSE As Long = 1
Private Const E_NOTIMPL As Long = &H80004001
Private Const E_NOINTERFACE As Long = &H80004002
Private Const E_POINTER As Long = &H80004003
Private Const E_OUTOFMEMORY As Long = &H8007000E
Private Const DV_E_FORMATETC As Long = &H80040064
Private Const DV_E_LINDEX As Long = &H80040068
Private Const OLE_E_ADVISENOTSUPPORTED As Long = &H80040003
Private Const DRAGDROP_S_DROP As Long = &H40100
Private Const DRAGDROP_S_CANCEL As Long = &H40101
Private Const DRAGDROP_S_USEDEFAULTCURSORS As Long = &H40102
Private Const STG_E_INVALIDFUNCTION As Long = &H80030001
Private Const STG_E_ACCESSDENIED As Long = &H80030005
Private Const STG_E_READFAULT As Long = &H8003001E
Private Const TYMED_HGLOBAL As Long = 1
Private Const TYMED_ISTREAM As Long = 4
Private Const DVASPECT_CONTENT As Long = 1
Private Const DATADIR_GET As Long = 1
Private Const DROPEFFECT_COPY As Long = 1
Private Const MK_LBUTTON As Long = 1
Private Const GMEM_MOVEABLE_ZERO As Long = &H42
Private Const FD_ATTRIBUTES As Long = &H4
Private Const FD_WRITESTIME As Long = &H20
Private Const FD_FILESIZE As Long = &H40
Private Const FD_PROGRESSUI As Long = &H4000
Private Const FD_UNICODE As Long = &H80000000
Private Const FILE_ATTRIBUTE_HIDDEN As Long = 2
Private Const FILE_ATTRIBUTE_DIRECTORY As Long = 16
Private Const FILE_ATTRIBUTE_NORMAL As Long = 128
Private Const DESCRIPTOR_SIZE As Long = 592
Private Const DESCRIPTOR_NAME As Long = 72     'where cFileName starts in it
Private Const MAX_NAME As Long = 259
Private Const READ_BLOCK As Long = 1048576
Private Const CC_STDCALL As Long = 4

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, Source As Any, ByVal Length As Long)
Private Declare Function CoTaskMemAlloc Lib "ole32" (ByVal cb As Long) As Long
Private Declare Sub CoTaskMemFree Lib "ole32" (ByVal pv As Long)
Private Declare Function DoDragDrop Lib "ole32" (ByVal pDataObj As Long, ByVal pDropSource As Long, ByVal dwOKEffects As Long, pdwEffect As Long) As Long
Private Declare Function SHCreateStdEnumFmtEtc Lib "shell32" (ByVal cfmt As Long, afmt As FORMATETC, ppenumFormatEtc As Long) As Long
Private Declare Function RegisterClipboardFormatW Lib "user32" (ByVal lpszFormat As Long) As Long
Private Declare Function GlobalAlloc Lib "kernel32" (ByVal wFlags As Long, ByVal dwBytes As Long) As Long
Private Declare Function GlobalLock Lib "kernel32" (ByVal hMem As Long) As Long
Private Declare Function GlobalUnlock Lib "kernel32" (ByVal hMem As Long) As Long
Private Declare Function DispCallFunc Lib "oleaut32" (ByVal pvInstance As Long, ByVal oVft As Long, ByVal cc As Long, ByVal vtReturn As Integer, ByVal cActuals As Long, prgvt As Integer, prgpvarg As Long, pvargResult As Variant) As Long

Private m_DataTable(0 To 11) As Long
Private m_SourceTable(0 To 4) As Long
Private m_StreamTable(0 To 13) As Long
Private m_Ready As Boolean
Private m_FormatNames As Integer      'CFSTR_FILEDESCRIPTORW
Private m_FormatData As Integer       'CFSTR_FILECONTENTS
Private m_Data() As DATA_OBJECT       'by slot, from 1
Private m_Streams() As STREAM_OBJECT
Private m_Source(0 To 1) As Long      'the IDropSource: needs no data, lives for ever
Private m_Block() As Byte

Private Function Addr(ByVal Address As Long) As Long
  Addr = Address
End Function

Private Sub Prepare()
  If m_Ready Then Exit Sub
  m_DataTable(0) = Addr(AddressOf DataQueryInterface)
  m_DataTable(1) = Addr(AddressOf DataAddRef)
  m_DataTable(2) = Addr(AddressOf DataRelease)
  m_DataTable(3) = Addr(AddressOf DataGetData)
  m_DataTable(4) = Addr(AddressOf DataGetDataHere)
  m_DataTable(5) = Addr(AddressOf DataQueryGetData)
  m_DataTable(6) = Addr(AddressOf DataGetCanonicalFormatEtc)
  m_DataTable(7) = Addr(AddressOf DataSetData)
  m_DataTable(8) = Addr(AddressOf DataEnumFormatEtc)
  m_DataTable(9) = Addr(AddressOf DataDAdvise)
  m_DataTable(10) = Addr(AddressOf DataDUnadvise)
  m_DataTable(11) = Addr(AddressOf DataEnumDAdvise)
  m_SourceTable(0) = Addr(AddressOf SourceQueryInterface)
  m_SourceTable(1) = Addr(AddressOf SourceAddRef)
  m_SourceTable(2) = Addr(AddressOf SourceAddRef)     'Release: it is never freed either
  m_SourceTable(3) = Addr(AddressOf SourceQueryContinueDrag)
  m_SourceTable(4) = Addr(AddressOf SourceGiveFeedback)
  m_StreamTable(0) = Addr(AddressOf StreamQueryInterface)
  m_StreamTable(1) = Addr(AddressOf StreamAddRef)
  m_StreamTable(2) = Addr(AddressOf StreamRelease)
  m_StreamTable(3) = Addr(AddressOf StreamRead)
  m_StreamTable(4) = Addr(AddressOf StreamWrite)
  m_StreamTable(5) = Addr(AddressOf StreamSeek)
  m_StreamTable(6) = Addr(AddressOf StreamSetSize)
  m_StreamTable(7) = Addr(AddressOf StreamCopyTo)
  m_StreamTable(8) = Addr(AddressOf StreamCommit)
  m_StreamTable(9) = Addr(AddressOf StreamRevert)
  m_StreamTable(10) = Addr(AddressOf StreamLockRegion)
  m_StreamTable(11) = Addr(AddressOf StreamLockRegion)  'UnlockRegion: the same parameters, the same answer
  m_StreamTable(12) = Addr(AddressOf StreamStat)
  m_StreamTable(13) = Addr(AddressOf StreamClone)
  m_Source(0) = VarPtr(m_SourceTable(0))
  m_FormatNames = LowWord(RegisterClipboardFormatW(StrPtr("FileGroupDescriptorW")))
  m_FormatData = LowWord(RegisterClipboardFormatW(StrPtr("FileContents")))
  ReDim m_Data(1 To 1)
  ReDim m_Streams(1 To 1)
  m_Ready = True
End Sub

Private Function LowWord(ByVal Value As Long) As Integer
  Call CopyMemory(LowWord, Value, 2)
End Function

'Drags the plan's files and waits until they are dropped (Explorer then copies them) or the drag is
'cancelled. Returns True when they were dropped. Names too long for a drag are left out: LeftOut.
Public Function DragOut(Image As IsoImage, Plan As EXTRACT_PLAN, LeftOut As Long) As Boolean
  Dim p As Long, i As Long, k As Long, effect As Long
  Prepare
  For i = 1 To UBound(m_Data)
    If m_Data(i).Refs = 0 Then Exit For
  Next i
  If i > UBound(m_Data) Then ReDim Preserve m_Data(1 To i)
  p = NewObject(VarPtr(m_DataTable(0)), i)
  If p = 0 Then Exit Function
  LeftOut = 0
  With m_Data(i)
    Set .Image = Image
    .Plan = Plan
    For k = 0 To (Plan.Count - 1)
      If Len(Plan.Items(k).RelPath) <= MAX_NAME Then
        .Plan.Items(k - LeftOut) = Plan.Items(k)
      Else
        LeftOut = (LeftOut + 1)
      End If
    Next k
    .Plan.Count = (Plan.Count - LeftOut)
    .Refs = 1
  End With
  If m_Data(i).Plan.Count > 0 Then DragOut = ((DoDragDrop(p, VarPtr(m_Source(0)), DROPEFFECT_COPY, effect) = DRAGDROP_S_DROP) And (effect <> 0))
  Call DataRelease(p)
End Function

'A block of memory that is a COM object: the table, then its slot.
Private Function NewObject(ByVal Table As Long, ByVal Slot As Long) As Long
  Dim p As Long
  p = CoTaskMemAlloc(8)
  If p = 0 Then Exit Function
  Call CopyMemory(ByVal p, Table, 4)
  Call CopyMemory(ByVal (p + 4), Slot, 4)
  NewObject = p
End Function

Private Function SlotOf(ByVal This As Long) As Long
  Call CopyMemory(SlotOf, ByVal (This + 4), 4)
End Function

Private Sub PutLong(ByVal Address As Long, ByVal Value As Long)
  If Address <> 0 Then Call CopyMemory(ByVal Address, Value, 4)
End Sub

'Is it {Data1-0000-0000-C000-000000000046}?
Private Function IsOleGuid(ByVal riid As Long, ByVal Data1 As Long) As Boolean
  Dim g As GUID_LONGS
  Call CopyMemory(g, ByVal riid, 16)
  IsOleGuid = ((g.D1 = Data1) And (g.D2 = 0) And (g.D3 = &HC0&) And (g.D4 = &H46000000))
End Function

'--- IDataObject ---

Public Function DataQueryInterface(ByVal This As Long, ByVal riid As Long, ByVal ppv As Long) As Long
  If ppv = 0 Then
    DataQueryInterface = E_POINTER
  ElseIf IsOleGuid(riid, 0) Or IsOleGuid(riid, &H10E) Then
    PutLong ppv, This
    Call DataAddRef(This)
  Else
    PutLong ppv, 0
    DataQueryInterface = E_NOINTERFACE
  End If
End Function

Public Function DataAddRef(ByVal This As Long) As Long
  Dim i As Long
  i = SlotOf(This)
  m_Data(i).Refs = (m_Data(i).Refs + 1)
  DataAddRef = m_Data(i).Refs
End Function

Public Function DataRelease(ByVal This As Long) As Long
  Dim i As Long
  i = SlotOf(This)
  m_Data(i).Refs = (m_Data(i).Refs - 1)
  DataRelease = m_Data(i).Refs
  If m_Data(i).Refs > 0 Then Exit Function
  Set m_Data(i).Image = Nothing
  Erase m_Data(i).Plan.Items
  m_Data(i).Plan.Count = 0
  Call CoTaskMemFree(This)
End Function

Public Function DataGetData(ByVal This As Long, ByVal pFormat As Long, ByVal pMedium As Long) As Long
  Dim f As FORMATETC, h As Long, i As Long
  On Error GoTo Failed
  If (pFormat = 0) Or (pMedium = 0) Then
    DataGetData = E_POINTER
    Exit Function
  End If
  Call CopyMemory(f, ByVal pFormat, 20)
  i = SlotOf(This)
  If (f.cfFormat = m_FormatNames) And ((f.tymed And TYMED_HGLOBAL) <> 0) Then
    h = MakeNameList(i)
    If h = 0 Then
      DataGetData = E_OUTOFMEMORY
      Exit Function
    End If
    PutLong pMedium, TYMED_HGLOBAL
  ElseIf (f.cfFormat = m_FormatData) And ((f.tymed And TYMED_ISTREAM) <> 0) Then
    If f.lindex = -1 Then f.lindex = 0
    If (f.lindex < 0) Or (f.lindex >= m_Data(i).Plan.Count) Then
      DataGetData = DV_E_LINDEX
      Exit Function
    End If
    h = MakeStream(m_Data(i).Image, m_Data(i).Plan.Items(f.lindex))
    If h = 0 Then
      DataGetData = E_OUTOFMEMORY
      Exit Function
    End If
    PutLong pMedium, TYMED_ISTREAM
  Else
    DataGetData = DV_E_FORMATETC
    Exit Function
  End If
  PutLong (pMedium + 4), h
  PutLong (pMedium + 8), 0      'pUnkForRelease: the receiver frees it
  Exit Function
Failed:
  DataGetData = E_OUTOFMEMORY
End Function

'The names, sizes and dates: a count, then one FILEDESCRIPTORW each.
Private Function MakeNameList(ByVal Slot As Long) As Long
  Dim h As Long, p As Long, i As Long, a As Long, n As ISO_NODE, t As Currency, s As String
  With m_Data(Slot).Plan
    h = GlobalAlloc(GMEM_MOVEABLE_ZERO, (4 + (.Count * DESCRIPTOR_SIZE)))
    If h = 0 Then Exit Function
    p = GlobalLock(h)
    PutLong p, .Count
    p = (p + 4)
    For i = 0 To (.Count - 1)
      m_Data(Slot).Image.GetNode .Items(i).Node, n
      a = (FD_UNICODE Or FD_ATTRIBUTES Or FD_PROGRESSUI)
      If n.HasDate Then a = (a Or FD_WRITESTIME)
      If Not .Items(i).IsFolder Then a = (a Or FD_FILESIZE)
      PutLong p, a
      If .Items(i).IsFolder Then a = FILE_ATTRIBUTE_DIRECTORY Else a = FILE_ATTRIBUTE_NORMAL
      If n.Hidden Then a = ((a And FILE_ATTRIBUTE_DIRECTORY) Or FILE_ATTRIBUTE_HIDDEN)
      PutLong (p + 36), a
      If n.HasDate Then
        t = FileTimeOf(n.Modified)
        Call CopyMemory(ByVal (p + 56), t, 8)
      End If
      If Not .Items(i).IsFolder Then
        t = (.Items(i).Size / 10000@)      'its 64 bits are the number of bytes
        Call CopyMemory(ByVal (p + 68), t, 4)               'nFileSizeLow
        Call CopyMemory(ByVal (p + 64), ByVal (VarPtr(t) + 4), 4)  'nFileSizeHigh
      End If
      s = .Items(i).RelPath
      Call CopyMemory(ByVal (p + DESCRIPTOR_NAME), ByVal StrPtr(s), (Len(s) * 2))
      p = (p + DESCRIPTOR_SIZE)
    Next i
  End With
  Call GlobalUnlock(h)
  MakeNameList = h
End Function

Public Function DataGetDataHere(ByVal This As Long, ByVal pFormat As Long, ByVal pMedium As Long) As Long
  DataGetDataHere = E_NOTIMPL
End Function

Public Function DataQueryGetData(ByVal This As Long, ByVal pFormat As Long) As Long
  Dim f As FORMATETC
  DataQueryGetData = DV_E_FORMATETC
  If pFormat = 0 Then Exit Function
  Call CopyMemory(f, ByVal pFormat, 20)
  If (f.cfFormat = m_FormatNames) And ((f.tymed And TYMED_HGLOBAL) <> 0) Then DataQueryGetData = S_OK
  If (f.cfFormat = m_FormatData) And ((f.tymed And TYMED_ISTREAM) <> 0) Then DataQueryGetData = S_OK
End Function

Public Function DataGetCanonicalFormatEtc(ByVal This As Long, ByVal pFormatIn As Long, ByVal pFormatOut As Long) As Long
  If pFormatOut <> 0 Then PutLong (pFormatOut + 4), 0
  DataGetCanonicalFormatEtc = E_NOTIMPL
End Function

Public Function DataSetData(ByVal This As Long, ByVal pFormat As Long, ByVal pMedium As Long, ByVal fRelease As Long) As Long
  DataSetData = E_NOTIMPL
End Function

Public Function DataEnumFormatEtc(ByVal This As Long, ByVal dwDirection As Long, ByVal ppEnum As Long) As Long
  Dim f(0 To 1) As FORMATETC, p As Long
  On Error GoTo Failed
  PutLong ppEnum, 0
  If dwDirection <> DATADIR_GET Then
    DataEnumFormatEtc = E_NOTIMPL
    Exit Function
  End If
  f(0).cfFormat = m_FormatNames
  f(0).dwAspect = DVASPECT_CONTENT
  f(0).lindex = -1
  f(0).tymed = TYMED_HGLOBAL
  f(1) = f(0)
  f(1).cfFormat = m_FormatData
  f(1).tymed = TYMED_ISTREAM
  DataEnumFormatEtc = SHCreateStdEnumFmtEtc(2, f(0), p)
  PutLong ppEnum, p
  Exit Function
Failed:
  DataEnumFormatEtc = E_NOTIMPL
End Function

Public Function DataDAdvise(ByVal This As Long, ByVal pFormat As Long, ByVal advf As Long, ByVal pSink As Long, ByVal pdwConnection As Long) As Long
  DataDAdvise = OLE_E_ADVISENOTSUPPORTED
End Function

Public Function DataDUnadvise(ByVal This As Long, ByVal dwConnection As Long) As Long
  DataDUnadvise = OLE_E_ADVISENOTSUPPORTED
End Function

Public Function DataEnumDAdvise(ByVal This As Long, ByVal ppEnum As Long) As Long
  PutLong ppEnum, 0
  DataEnumDAdvise = OLE_E_ADVISENOTSUPPORTED
End Function

'--- IDropSource ---

Public Function SourceQueryInterface(ByVal This As Long, ByVal riid As Long, ByVal ppv As Long) As Long
  If ppv = 0 Then
    SourceQueryInterface = E_POINTER
  ElseIf IsOleGuid(riid, 0) Or IsOleGuid(riid, &H121) Then
    PutLong ppv, This
  Else
    PutLong ppv, 0
    SourceQueryInterface = E_NOINTERFACE
  End If
End Function

Public Function SourceAddRef(ByVal This As Long) As Long
  SourceAddRef = 1
End Function

Public Function SourceQueryContinueDrag(ByVal This As Long, ByVal fEscapePressed As Long, ByVal grfKeyState As Long) As Long
  If fEscapePressed <> 0 Then
    SourceQueryContinueDrag = DRAGDROP_S_CANCEL
  ElseIf (grfKeyState And MK_LBUTTON) = 0 Then
    SourceQueryContinueDrag = DRAGDROP_S_DROP
  End If
End Function

Public Function SourceGiveFeedback(ByVal This As Long, ByVal dwEffect As Long) As Long
  SourceGiveFeedback = DRAGDROP_S_USEDEFAULTCURSORS
End Function

'--- IStream: one file's data, for reading only ---

Private Function MakeStream(Image As IsoImage, Item As EXTRACT_ITEM) As Long
  Dim i As Long
  For i = 1 To UBound(m_Streams)
    If m_Streams(i).Refs = 0 Then Exit For
  Next i
  If i > UBound(m_Streams) Then ReDim Preserve m_Streams(1 To i)
  MakeStream = NewObject(VarPtr(m_StreamTable(0)), i)
  If MakeStream = 0 Then Exit Function
  With m_Streams(i)
    Set .Image = Image
    .Node = Item.Node
    .Size = Item.Size
    .Pos = 0
    .Refs = 1
  End With
End Function

'Files are still being read by a program they were dropped on.
Public Function DragIsReading() As Boolean
  Dim i As Long
  If Not m_Ready Then Exit Function
  For i = 1 To UBound(m_Streams)
    If m_Streams(i).Refs > 0 Then DragIsReading = True
  Next i
End Function

Public Function StreamQueryInterface(ByVal This As Long, ByVal riid As Long, ByVal ppv As Long) As Long
  Dim g As GUID_LONGS
  If ppv = 0 Then
    StreamQueryInterface = E_POINTER
    Exit Function
  End If
  Call CopyMemory(g, ByVal riid, 16)
  'IUnknown, IStream, ISequentialStream {0C733A30-2A1C-11CE-ADE5-00AA0044773D}.
  If IsOleGuid(riid, 0) Or IsOleGuid(riid, &HC) Or ((g.D1 = &HC733A30) And (g.D2 = &H11CE2A1C) And (g.D3 = &HAA00E5AD) And (g.D4 = &H3D774400)) Then
    PutLong ppv, This
    Call StreamAddRef(This)
  Else
    PutLong ppv, 0
    StreamQueryInterface = E_NOINTERFACE
  End If
End Function

Public Function StreamAddRef(ByVal This As Long) As Long
  Dim i As Long
  i = SlotOf(This)
  m_Streams(i).Refs = (m_Streams(i).Refs + 1)
  StreamAddRef = m_Streams(i).Refs
End Function

Public Function StreamRelease(ByVal This As Long) As Long
  Dim i As Long
  i = SlotOf(This)
  m_Streams(i).Refs = (m_Streams(i).Refs - 1)
  StreamRelease = m_Streams(i).Refs
  If m_Streams(i).Refs > 0 Then Exit Function
  Set m_Streams(i).Image = Nothing
  Call CoTaskMemFree(This)
End Function

'The next block of a stream (at most Wanted bytes) into m_Block. -1 when the image cannot be read.
Private Function NextBlock(ByVal Slot As Long, ByVal Wanted As Currency) As Long
  Dim n As Long
  With m_Streams(Slot)
    If Wanted > (.Size - .Pos) Then Wanted = (.Size - .Pos)
    If Wanted <= 0 Then Exit Function
    If Wanted > READ_BLOCK Then n = READ_BLOCK Else n = CLng(Wanted)
    ReDim m_Block(0 To (n - 1))
    If .Image.ReadData(.Node, .Pos, n, m_Block) Then
      .Pos = (.Pos + n)
      NextBlock = n
    Else
      NextBlock = -1
    End If
  End With
End Function

Public Function StreamRead(ByVal This As Long, ByVal pv As Long, ByVal cb As Long, ByVal pcbRead As Long) As Long
  Dim n As Long, done As Long, left2 As Currency
  On Error GoTo Failed
  PutLong pcbRead, 0
  left2 = cb
  If left2 < 0 Then left2 = (left2 + 4294967296@)
  Do While left2 > 0
    n = NextBlock(SlotOf(This), left2)
    If n < 0 Then GoTo Failed
    If n = 0 Then Exit Do
    Call CopyMemory(ByVal (pv + done), m_Block(0), n)
    done = (done + n)
    left2 = (left2 - n)
  Loop
  PutLong pcbRead, done
  If left2 > 0 Then StreamRead = S_FALSE
  Exit Function
Failed:
  StreamRead = STG_E_READFAULT
End Function

Public Function StreamWrite(ByVal This As Long, ByVal pv As Long, ByVal cb As Long, ByVal pcbWritten As Long) As Long
  PutLong pcbWritten, 0
  StreamWrite = STG_E_ACCESSDENIED
End Function

'Move is 64 bits passed by value, as a Currency is.
Public Function StreamSeek(ByVal This As Long, ByVal Move As Currency, ByVal dwOrigin As Long, ByVal plibNewPosition As Long) As Long
  Dim p As Currency, i As Long
  On Error GoTo Failed
  i = SlotOf(This)
  p = (Move * 10000@)
  Select Case dwOrigin
    Case 0
    Case 1
      p = (m_Streams(i).Pos + p)
    Case 2
      p = (m_Streams(i).Size + p)
    Case Else
      GoTo Failed
  End Select
  If p < 0 Then GoTo Failed
  m_Streams(i).Pos = p
  If plibNewPosition <> 0 Then
    p = (p / 10000@)
    Call CopyMemory(ByVal plibNewPosition, p, 8)
  End If
  Exit Function
Failed:
  StreamSeek = STG_E_INVALIDFUNCTION
End Function

Public Function StreamSetSize(ByVal This As Long, ByVal NewSize As Currency) As Long
  StreamSetSize = STG_E_ACCESSDENIED
End Function

Public Function StreamCopyTo(ByVal This As Long, ByVal pstm As Long, ByVal cb As Currency, ByVal pcbRead As Long, ByVal pcbWritten As Long) As Long
  Dim n As Long, total As Currency, wanted As Currency, e As Long, written As Long
  On Error GoTo Failed
  wanted = 900000000000000@
  If (cb >= 0) And (cb < 90000000000@) Then wanted = (cb * 10000@)
  Do While wanted > 0
    n = NextBlock(SlotOf(This), wanted)
    If n < 0 Then GoTo Failed
    If n = 0 Then Exit Do
    e = CallWrite(pstm, VarPtr(m_Block(0)), n, written)
    total = (total + n)
    wanted = (wanted - n)
    If (e < 0) Or (written <> n) Then
      If e >= 0 Then e = STG_E_READFAULT
      StreamCopyTo = e
      Exit Function
    End If
  Loop
  total = (total / 10000@)
  If pcbRead <> 0 Then Call CopyMemory(ByVal pcbRead, total, 8)
  If pcbWritten <> 0 Then Call CopyMemory(ByVal pcbWritten, total, 8)
  Exit Function
Failed:
  StreamCopyTo = STG_E_READFAULT
End Function

'pstm->Write(Address, Count, &Written)
Private Function CallWrite(ByVal pstm As Long, ByVal Address As Long, ByVal Count As Long, Written As Long) As Long
  Dim v(0 To 2) As Variant, t(0 To 2) As Integer, a(0 To 2) As Long, i As Long, r As Variant
  v(0) = Address
  v(1) = Count
  v(2) = VarPtr(Written)
  For i = 0 To 2
    t(i) = vbLong
    a(i) = VarPtr(v(i))
  Next i
  If DispCallFunc(pstm, 16, CC_STDCALL, vbLong, 3, t(0), a(0), r) <> 0 Then
    CallWrite = STG_E_READFAULT
  Else
    CallWrite = r
  End If
End Function

Public Function StreamCommit(ByVal This As Long, ByVal grfCommitFlags As Long) As Long
  StreamCommit = S_OK
End Function

Public Function StreamRevert(ByVal This As Long) As Long
  StreamRevert = S_OK
End Function

Public Function StreamLockRegion(ByVal This As Long, ByVal libOffset As Currency, ByVal cb As Currency, ByVal dwLockType As Long) As Long
  StreamLockRegion = STG_E_INVALIDFUNCTION
End Function

Public Function StreamStat(ByVal This As Long, ByVal pstatstg As Long, ByVal grfStatFlag As Long) As Long
  Dim b(0 To 71) As Byte, t As Currency
  On Error GoTo Failed
  b(4) = 2      'STGTY_STREAM
  t = (m_Streams(SlotOf(This)).Size / 10000@)
  Call CopyMemory(b(8), t, 8)
  Call CopyMemory(ByVal pstatstg, b(0), 72)
  Exit Function
Failed:
  StreamStat = STG_E_INVALIDFUNCTION
End Function

Public Function StreamClone(ByVal This As Long, ByVal ppstm As Long) As Long
  PutLong ppstm, 0
  StreamClone = E_NOTIMPL
End Function
