Attribute VB_Name = "modNames"
Option Explicit

'Names of files: what Windows can hold, which ones it sees as the same, and paths of any length.

Private Declare Function GetFileAttributesW Lib "kernel32" (ByVal lpFileName As Long) As Long

'A name Windows can hold, as close to Name as possible: characters it does not allow become "_", and so do
'dots and spaces at the end; a name reserved for a device (CON, NUL, COM1.txt) gets "_" in front.
Public Function SafeFileName(ByVal Name As String) As String
  Dim i As Long, c As Long, s As String, stem As String, p As Long
  s = Name
  For i = 1 To Len(s)
    c = AscW(Mid$(s, i, 1))
    If (c >= 0) And (c < 32) Then
      Mid$(s, i, 1) = "_"
    ElseIf c < 128 Then
      If InStr("<>:""/\|?*", Mid$(s, i, 1)) > 0 Then Mid$(s, i, 1) = "_"
    End If
  Next i
  If Len(s) > 255 Then
    'Keep the extension.
    p = InStrRev(s, ".")
    If (p > 1) And ((Len(s) - p) < 40) Then
      s = (Left$(s, (255 - ((Len(s) - p) + 1))) & Mid$(s, p))
    Else
      s = Left$(s, 255)
    End If
  End If
  i = Len(s)
  Do While i > 0
    If (Mid$(s, i, 1) <> ".") And (Mid$(s, i, 1) <> " ") Then Exit Do
    Mid$(s, i, 1) = "_"
    i = (i - 1)
  Loop
  If Len(s) = 0 Then s = "_"
  p = InStr(s, ".")
  If p > 0 Then stem = Left$(s, (p - 1)) Else stem = s
  stem = UCase$(RTrim$(stem))
  Select Case stem
    Case "CON", "PRN", "AUX", "NUL", "CONIN$", "CONOUT$", "CLOCK$"
      s = ("_" & Left$(s, 254))
    Case Else
      If (Len(stem) = 4) And ((Left$(stem, 3) = "COM") Or (Left$(stem, 3) = "LPT")) Then
        c = AscW(Mid$(stem, 4, 1))
        '1 to 9, and the small raised 1, 2 and 3, which Windows counts as digits here.
        If ((c >= 49) And (c <= 57)) Or (c = 185) Or (c = 178) Or (c = 179) Then s = ("_" & Left$(s, 254))
      End If
  End Select
  SafeFileName = s
End Function

'A key that is the same for two names Windows sees as one. In hex, because a Collection compares its keys by
'the rules of the user's language, which would mix up different names ("aa" and a-ring in Danish).
Public Function NameKey(Name As String) As String
  Dim b() As Byte, i As Long, s As String
  b = UCase$(Name)
  s = Space$((UBound(b) + 1) * 2)
  For i = 0 To UBound(b)
    Mid$(s, ((i * 2) + 1), 2) = Right$(("0" & Hex$(b(i))), 2)
  Next i
  NameKey = s
End Function

'The path in the form that has no limit of 260 characters.
Public Function LongPath(Path As String) As String
  If Left$(Path, 4) = "\\?\" Then
    LongPath = Path
  ElseIf Left$(Path, 2) = "\\" Then
    LongPath = ("\\?\UNC\" & Mid$(Path, 3))
  Else
    LongPath = ("\\?\" & Path)
  End If
End Function

Public Function PathExists(Path As String) As Boolean
  PathExists = (GetFileAttributesW(StrPtr(LongPath(Path))) <> -1)
End Function
