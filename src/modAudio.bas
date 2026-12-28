Attribute VB_Name = "modAudio"
Option Explicit

'Writes the audio tracks of a CD image to WAV and MP3 files (WORKPLAN T6.4). WAV is written here, byte for byte as the
'track is. MP3 is made by the encoder that is a part of Windows (Media Foundation): nothing is added to the program, and
'a Windows without it (XP, Vista, 7, N editions) can still have WAV. Its objects have no type library, so their
'functions are called by their place in the object's table (DispCallFunc), as the headers of Windows list them.

Public Const AUDIO_WAV As Long = 0              'else: MP3 with this many kbit/s

Private Const RAW_SECTOR As Long = 2352
Private Const MAX_WAV As Long = 900000          'sectors: just below 2 GB
Private Const SECTORS_AT_ONCE As Long = 64
Private Const MF_VERSION As Long = &H20070
Private Const MFT_ENUM_FLAG_ALL As Long = &H3F
Private Const CC_STDCALL As Long = 4
Private Const NO_ENCODER As Long = &HC00D5212   'MF_E_TOPO_CODEC_NOT_FOUND

'Places in the objects' tables.
Private Const V_RELEASE As Long = 2
Private Const V_GETUINT32 As Long = 7
Private Const V_SETUINT32 As Long = 21
Private Const V_SETGUID As Long = 24
Private Const V_COLLECTION_COUNT As Long = 3
Private Const V_COLLECTION_ITEM As Long = 4
Private Const V_BUFFER_LOCK As Long = 3
Private Const V_BUFFER_UNLOCK As Long = 4
Private Const V_BUFFER_SETLENGTH As Long = 6
Private Const V_SAMPLE_SETTIME As Long = 36
Private Const V_SAMPLE_SETDURATION As Long = 38
Private Const V_SAMPLE_ADDBUFFER As Long = 42
Private Const V_WRITER_ADDSTREAM As Long = 3
Private Const V_WRITER_SETINPUT As Long = 4
Private Const V_WRITER_BEGIN As Long = 5
Private Const V_WRITER_WRITE As Long = 6
Private Const V_WRITER_FINALIZE As Long = 11

Private Const GUID_MAJOR As String = "{48EBA18E-F8C9-4687-BF11-0A74C9F96A8F}"
Private Const GUID_SUBTYPE As String = "{F7E34C9A-42E8-4714-B74B-CB29D72C35E5}"
Private Const GUID_CHANNELS As String = "{37E48BF5-645E-4C5B-89DE-ADA9E29B696A}"
Private Const GUID_RATE As String = "{5FAEEAE7-0290-4C31-9E8A-C534F68D9DBA}"
Private Const GUID_BYTES As String = "{1AAB75C8-CFEF-451C-AB95-AC034B8E1731}"
Private Const GUID_ALIGN As String = "{322DE230-9EEB-43BD-AB7A-FF412251541D}"
Private Const GUID_BITS As String = "{F2DEB57F-40FA-4764-AA33-ED4F2D1FF669}"
Private Const GUID_AUDIO As String = "{73647561-0000-0010-8000-00AA00389B71}"
Private Const GUID_PCM As String = "{00000001-0000-0010-8000-00AA00389B71}"
Private Const GUID_MP3 As String = "{00000055-0000-0010-8000-00AA00389B71}"

Private Type GUID
  A As Long
  B As Long
  C As Long
  D As Long
End Type

Private Const GENERIC_WRITE As Long = &H40000000
Private Const CREATE_ALWAYS As Long = 2
Private Const INVALID_HANDLE_VALUE As Long = -1

Private Declare Function MFStartup Lib "mfplat" (ByVal Version As Long, ByVal dwFlags As Long) As Long
Private Declare Function MFShutdown Lib "mfplat" () As Long
Private Declare Function MFCreateMediaType Lib "mfplat" (ppMFType As Long) As Long
Private Declare Function MFCreateSample Lib "mfplat" (ppIMFSample As Long) As Long
Private Declare Function MFCreateMemoryBuffer Lib "mfplat" (ByVal cbMaxLength As Long, ppBuffer As Long) As Long
Private Declare Function MFCreateSinkWriterFromURL Lib "mfreadwrite" (ByVal pwszOutputURL As Long, ByVal pByteStream As Long, ByVal pAttributes As Long, ppSinkWriter As Long) As Long
Private Declare Function MFTranscodeGetAudioOutputAvailableTypes Lib "mf" (guidSubType As GUID, ByVal dwMFTFlags As Long, ByVal pCodecConfig As Long, ppAvailableTypes As Long) As Long
Private Declare Function DispCallFunc Lib "oleaut32" (ByVal pvInstance As Long, ByVal oVft As Long, ByVal cc As Long, ByVal vtReturn As Integer, ByVal cActuals As Long, prgvt As Any, prgpvarg As Any, pvargResult As Variant) As Long
Private Declare Function CLSIDFromString Lib "ole32" (ByVal lpsz As Long, pclsid As GUID) As Long
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal Destination As Long, Source As Any, ByVal Length As Long)
Private Declare Function CreateFileW Lib "kernel32" (ByVal lpFileName As Long, ByVal dwDesiredAccess As Long, ByVal dwShareMode As Long, ByVal lpSecurityAttributes As Long, ByVal dwCreationDisposition As Long, ByVal dwFlagsAndAttributes As Long, ByVal hTemplateFile As Long) As Long
Private Declare Function WriteFile Lib "kernel32" (ByVal hFile As Long, lpBuffer As Any, ByVal nNumberOfBytesToWrite As Long, lpNumberOfBytesWritten As Long, ByVal lpOverlapped As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal hObject As Long) As Long
Private Const MOVEFILE_REPLACE_EXISTING As Long = 1
Private Declare Function MoveFileExW Lib "kernel32" (ByVal lpExistingFileName As Long, ByVal lpNewFileName As Long, ByVal dwFlags As Long) As Long
Private Declare Function DeleteFileW Lib "kernel32" (ByVal lpFileName As Long) As Long

'Is there an MP3 encoder for the sound of a CD? Kbits(0 To n - 1): the bit rates it has, the lowest first. Returns n.
Public Function Mp3Rates(Kbits() As Long) As Long
  Dim types As Long, n As Long, i As Long, k As Long, t As Long, rate As Long, g As GUID
  On Error GoTo Failed      'a Windows without the DLLs
  If MFStartup(MF_VERSION, 0&) < 0 Then Exit Function
  g = GuidOf(GUID_MP3)
  If MFTranscodeGetAudioOutputAvailableTypes(g, MFT_ENUM_FLAG_ALL, 0&, types) >= 0 Then
    Call Invoke(types, V_COLLECTION_COUNT, VarPtr(n))
    For i = 0 To (n - 1)
      If Invoke(types, V_COLLECTION_ITEM, i, VarPtr(t)) >= 0 Then
        If (Number(t, GUID_CHANNELS) = 2) And (Number(t, GUID_RATE) = 44100) Then
          rate = ((Number(t, GUID_BYTES) * 8) \ 1000)
          If rate > 0 Then
            ReDim Preserve Kbits(0 To Mp3Rates)
            k = Mp3Rates
            Do While k > 0
              If Kbits(k - 1) <= rate Then Exit Do
              Kbits(k) = Kbits(k - 1)
              k = (k - 1)
            Loop
            Kbits(k) = rate
            Mp3Rates = (Mp3Rates + 1)
          End If
        End If
        Free t
      End If
    Next i
    Free types
  End If
  Call MFShutdown
  Exit Function
Failed:
  Mp3Rates = 0
End Function

'Writes track Index of Cd to FilePath; a file that is there is replaced when the new one is whole. Returns "" or what
'went wrong; "-" = cancelled. Then nothing has changed.
Public Function ExportTrack(Cd As CdImage, ByVal Index As Long, ByVal FilePath As String, ByVal Kbits As Long, Window As Object) As String
  Dim temp As String, i As Long
  On Error GoTo Failed
  'Windows sees by the last letters of the name what to write.
  Do
    temp = (FilePath & ".new" & IIf(i > 0, CStr(i), "") & Mid$(FilePath, InStrRev(FilePath, ".")))
    i = (i + 1)
  Loop While PathExists(temp)
  If Kbits = AUDIO_WAV Then ExportTrack = WriteWav(Cd, Index, temp, Window) Else ExportTrack = WriteMp3(Cd, Index, temp, Kbits, Window)
  If Len(ExportTrack) = 0 Then
    If MoveFileExW(StrPtr(LongPath(temp)), StrPtr(LongPath(FilePath)), MOVEFILE_REPLACE_EXISTING) = 0 Then ExportTrack = ErrorText(Err.LastDllError)
  End If
Done:
  If (Len(ExportTrack) > 0) And (Len(temp) > 0) Then Call DeleteFileW(StrPtr(LongPath(temp)))
  Exit Function
Failed:
  ExportTrack = Err.Description
  Resume Done
End Function

Private Function WriteWav(Cd As CdImage, ByVal Index As Long, ByVal FilePath As String, Window As Object) As String
  Dim h As Long, t As CD_TRACK, b() As Byte, head(0 To 43) As Byte, n As Long, at As Long, got As Long, size As Long
  Cd.GetTrack Index, t
  If t.Count > MAX_WAV Then
    WriteWav = "the track is too long for a WAV file"
    Exit Function
  End If
  h = CreateFileW(StrPtr(LongPath(FilePath)), GENERIC_WRITE, 0&, 0&, CREATE_ALWAYS, 0&, 0&)
  If h = INVALID_HANDLE_VALUE Then
    WriteWav = ErrorText(Err.LastDllError)
    Exit Function
  End If
  size = (t.Count * RAW_SECTOR)
  PutText head, 0, "RIFF"
  PutNumber head, 4, (size + 36)
  PutText head, 8, "WAVEfmt "
  PutNumber head, 16, 16
  head(20) = 1
  head(22) = 2
  PutNumber head, 24, 44100
  PutNumber head, 28, 176400
  head(32) = 4
  head(34) = 16
  PutText head, 36, "data"
  PutNumber head, 40, size
  If WriteFile(h, head(0), 44&, got, 0&) = 0 Then WriteWav = ErrorText(Err.LastDllError)
  Do While (at < t.Count) And (Len(WriteWav) = 0)
    n = (t.Count - at)
    If n > SECTORS_AT_ONCE Then n = SECTORS_AT_ONCE
    If Not Cd.ReadAudio(Index, at, n, b) Then
      WriteWav = "the track cannot be read"
    ElseIf WriteFile(h, b(0), (n * RAW_SECTOR), got, 0&) = 0 Then
      WriteWav = ErrorText(Err.LastDllError)
    ElseIf Not Window.Advance(n) Then
      WriteWav = "-"
    End If
    at = (at + n)
  Loop
  Call CloseHandle(h)
End Function

Private Function WriteMp3(Cd As CdImage, ByVal Index As Long, ByVal FilePath As String, ByVal Kbits As Long, Window As Object) As String
  Dim e As Long
  e = MFStartup(MF_VERSION, 0&)
  If e < 0 Then
    WriteMp3 = MfText(e)
    Exit Function
  End If
  WriteMp3 = EncodeMp3(Cd, Index, FilePath, Kbits, Window)
  Call MFShutdown
End Function

Private Function EncodeMp3(Cd As CdImage, ByVal Index As Long, ByVal FilePath As String, ByVal Kbits As Long, Window As Object) As String
  Dim e As Long, writer As Long, kind As Long, pcm As Long, stream As Long, t As CD_TRACK, b() As Byte, at As Long, n As Long
  Cd.GetTrack Index, t
  kind = Mp3Type(Kbits)
  If kind = 0 Then
    EncodeMp3 = MfText(NO_ENCODER)
    Exit Function
  End If
  e = MFCreateSinkWriterFromURL(StrPtr(FilePath), 0&, 0&, writer)
  If e >= 0 Then e = Invoke(writer, V_WRITER_ADDSTREAM, kind, VarPtr(stream))
  If e >= 0 Then e = MFCreateMediaType(pcm)
  If e >= 0 Then
    SetGuid pcm, GUID_MAJOR, GUID_AUDIO
    SetGuid pcm, GUID_SUBTYPE, GUID_PCM
    SetNumber pcm, GUID_CHANNELS, 2
    SetNumber pcm, GUID_RATE, 44100
    SetNumber pcm, GUID_BITS, 16
    SetNumber pcm, GUID_ALIGN, 4
    SetNumber pcm, GUID_BYTES, 176400
    e = Invoke(writer, V_WRITER_SETINPUT, stream, pcm, 0&)
  End If
  If e >= 0 Then e = Invoke(writer, V_WRITER_BEGIN)
  Do While (e >= 0) And (at < t.Count) And (Len(EncodeMp3) = 0)
    n = (t.Count - at)
    If n > SECTORS_AT_ONCE Then n = SECTORS_AT_ONCE
    If Not Cd.ReadAudio(Index, at, n, b) Then
      EncodeMp3 = "the track cannot be read"
    Else
      e = WriteSample(writer, stream, b, at, n)
      If e >= 0 Then
        If Not Window.Advance(n) Then EncodeMp3 = "-"
      End If
    End If
    at = (at + n)
  Loop
  If (e >= 0) And (Len(EncodeMp3) = 0) Then e = Invoke(writer, V_WRITER_FINALIZE)
  Free pcm
  Free kind
  Free writer
  If (e < 0) And (Len(EncodeMp3) = 0) Then EncodeMp3 = MfText(e)
End Function

'Sectors First to First + Count - 1 of the track, with their place in time.
Private Function WriteSample(ByVal Writer As Long, ByVal Stream As Long, b() As Byte, ByVal First As Long, ByVal Count As Long) As Long
  Dim e As Long, buffer As Long, sample As Long, p As Long, start As Currency, span As Currency
  'A sector is 1/75 second. A Currency holds a 64-bit number divided by 10000; the time's unit is 1/10000000 second.
  start = Ticks(First)
  span = (Ticks(First + Count) - start)
  e = MFCreateMemoryBuffer((UBound(b) + 1), buffer)
  If e >= 0 Then e = Invoke(buffer, V_BUFFER_LOCK, VarPtr(p), 0&, 0&)
  If e >= 0 Then
    CopyMemory p, b(0), (UBound(b) + 1)
    Call Invoke(buffer, V_BUFFER_UNLOCK)
    e = Invoke(buffer, V_BUFFER_SETLENGTH, (UBound(b) + 1))
  End If
  If e >= 0 Then e = MFCreateSample(sample)
  If e >= 0 Then e = Invoke(sample, V_SAMPLE_ADDBUFFER, buffer)
  If e >= 0 Then e = Invoke(sample, V_SAMPLE_SETTIME, start)
  If e >= 0 Then e = Invoke(sample, V_SAMPLE_SETDURATION, span)
  If e >= 0 Then e = Invoke(Writer, V_WRITER_WRITE, Stream, sample)
  Free sample
  Free buffer
  WriteSample = e
End Function

Private Function Ticks(ByVal Sector As Long) As Currency
  Ticks = (Int((CDbl(Sector) * 10000000#) / 75#) / 10000#)
End Function

'The encoder's own description of MP3 at this bit rate, or 0.
Private Function Mp3Type(ByVal Kbits As Long) As Long
  Dim types As Long, n As Long, i As Long, t As Long, g As GUID
  g = GuidOf(GUID_MP3)
  If MFTranscodeGetAudioOutputAvailableTypes(g, MFT_ENUM_FLAG_ALL, 0&, types) < 0 Then Exit Function
  Call Invoke(types, V_COLLECTION_COUNT, VarPtr(n))
  For i = 0 To (n - 1)
    If Mp3Type = 0 Then
      If Invoke(types, V_COLLECTION_ITEM, i, VarPtr(t)) >= 0 Then
        If (Number(t, GUID_CHANNELS) = 2) And (Number(t, GUID_RATE) = 44100) And (((Number(t, GUID_BYTES) * 8) \ 1000) = Kbits) Then Mp3Type = t Else Free t
      End If
    End If
  Next i
  Free types
End Function

'--- Calling the objects ---

'Calls function Place of the object: each argument is passed by value, a Long as 4 bytes and a Currency as 8.
Private Function Invoke(ByVal Obj As Long, ByVal Place As Long, ParamArray Arguments() As Variant) As Long
  Dim v() As Variant, kinds() As Integer, at() As Long, i As Long, n As Long, r As Variant
  n = (UBound(Arguments) + 1)
  ReDim v(0 To n)
  ReDim kinds(0 To n)
  ReDim at(0 To n)
  For i = 0 To (n - 1)
    If VarType(Arguments(i)) = vbCurrency Then v(i) = CCur(Arguments(i)) Else v(i) = CLng(Arguments(i))
    kinds(i) = VarType(v(i))
    at(i) = VarPtr(v(i))
  Next i
  i = DispCallFunc(Obj, (Place * 4), CC_STDCALL, vbLong, n, kinds(0), at(0), r)
  If i < 0 Then Invoke = i Else Invoke = CLng(r)
End Function

Private Sub Free(Obj As Long)
  If Obj <> 0 Then Call Invoke(Obj, V_RELEASE)
  Obj = 0
End Sub

Private Function GuidOf(ByVal Text As String) As GUID
  Call CLSIDFromString(StrPtr(Text), GuidOf)
End Function

Private Function Number(ByVal MediaType As Long, ByVal Key As String) As Long
  Dim g As GUID, n As Long
  g = GuidOf(Key)
  If Invoke(MediaType, V_GETUINT32, VarPtr(g), VarPtr(n)) >= 0 Then Number = n
End Function

Private Sub SetNumber(ByVal MediaType As Long, ByVal Key As String, ByVal Value As Long)
  Dim g As GUID
  g = GuidOf(Key)
  Call Invoke(MediaType, V_SETUINT32, VarPtr(g), Value)
End Sub

Private Sub SetGuid(ByVal MediaType As Long, ByVal Key As String, ByVal Value As String)
  Dim g As GUID, v As GUID
  g = GuidOf(Key)
  v = GuidOf(Value)
  Call Invoke(MediaType, V_SETGUID, VarPtr(g), VarPtr(v))
End Sub

Private Function MfText(ByVal Code As Long) As String
  If Code = NO_ENCODER Then
    MfText = "This Windows has no MP3 encoder. Choose WAV."
  Else
    MfText = ("Windows' MP3 encoder reported the error 0x" & Hex$(Code) & ".")
  End If
End Function

Private Sub PutText(b() As Byte, ByVal At As Long, ByVal Text As String)
  Dim i As Long
  For i = 1 To Len(Text)
    b(At + (i - 1)) = Asc(Mid$(Text, i, 1))
  Next i
End Sub

Private Sub PutNumber(b() As Byte, ByVal At As Long, ByVal Value As Long)
  CopyMemory VarPtr(b(At)), Value, 4
End Sub
