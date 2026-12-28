VERSION 5.00
Begin VB.Form frmAudio
   BackColor       =   &H00202020&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Audio tracks"
   ClientHeight    =   5500
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   8500
   BeginProperty Font
      Name            =   "Consolas"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmAudio.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5500
   ScaleWidth      =   8500
   ShowInTaskbar   =   0   'False
   StartUpPosition =   0  'Manual
   Begin ISOEditor.Frame fraTracks
      Height          =   3000
      Left            =   45
      TabIndex        =   0
      Top             =   45
      Width           =   8400
      Caption         =   "Audio tracks"
      Begin ISOEditor.ListView lstTracks
         Height          =   2500
         Left            =   120
         TabIndex        =   1
         Top             =   300
         Width           =   8100
      End
   End
   Begin ISOEditor.Frame fraFormat
      Height          =   1500
      Left            =   45
      TabIndex        =   2
      Top             =   3100
      Width           =   8400
      Caption         =   "Export as"
      Begin ISOEditor.RadioButton optFormat
         Height          =   660
         Index           =   0
         Left            =   120
         TabIndex        =   3
         Top             =   300
         Width           =   2000
         Caption         =   "MP3 128 kbps"
      End
      Begin ISOEditor.RadioButton optFormat
         Height          =   660
         Index           =   1
         Left            =   2120
         TabIndex        =   4
         Top             =   300
         Width           =   2000
         Caption         =   "MP3 192 kbps"
      End
      Begin ISOEditor.RadioButton optFormat
         Height          =   660
         Index           =   2
         Left            =   4120
         TabIndex        =   5
         Top             =   300
         Width           =   2000
         Caption         =   "MP3 320 kbps"
      End
      Begin ISOEditor.RadioButton optFormat
         Height          =   660
         Index           =   3
         Left            =   6120
         TabIndex        =   6
         Top             =   300
         Width           =   2000
         Caption         =   "WAV, no loss"
      End
      Begin ISOEditor.LabelW lblNote
         Height          =   225
         Left            =   120
         TabIndex        =   7
         Top             =   1100
         Width           =   8100
      End
      Begin ISOEditor.SizeBar barDone
         Height          =   225
         Left            =   120
         TabIndex        =   8
         Top             =   1300
         Width           =   8100
      End
   End
   Begin ISOEditor.Button cmdExport
      Height          =   540
      Left            =   3500
      TabIndex        =   9
      Top             =   5000
      Width           =   2400
      Caption         =   "Export..."
      FontName        =   "Consolas"
      FontSize        =   11.25
      FontBold        =   -1  'True
   End
   Begin ISOEditor.Button cmdClose
      Height          =   540
      Left            =   6000
      TabIndex        =   10
      Top             =   5000
      Width           =   2400
      Caption         =   "Close"
      FontName        =   "Consolas"
      FontSize        =   11.25
      FontBold        =   -1  'True
   End
End
Attribute VB_Name = "frmAudio"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'The audio tracks of a CD image, exported to MP3 or WAV files (WORKPLAN T6.4). ShowTracks shows the window and returns a
'line for the status bar, or "". The image is only read. Make a new one each time, and unload it after.

Private Const FRAME_WIDTH_PX As Long = 516
Private Const UPDATE_MS As Long = 100
Private Const FORMAT_WAV As Long = 3
Private Const RAW_SECTOR As Long = 2352

Private Declare Function GetTickCount Lib "kernel32" () As Long

Private m_Cd As CdImage
Private m_Tracks() As Long        'per row, its index in the image
Private m_Rows As Long
Private m_Format As Long
Private m_Has(0 To 2) As Boolean  'this Windows makes MP3 with these bit rates
Private m_Working As Boolean
Private m_Cancel As Boolean
Private m_Closing As Boolean
Private m_All As Long             'sectors to be exported, and those done
Private m_Done As Long
Private m_LastUpdate As Long
Private m_Folder As String
Private m_Result As String

Friend Function ShowTracks(Owner As Form, Cd As CdImage) As String
  Dim i As Long, t As CD_TRACK, r() As Long, n As Long, k As Long
  Set m_Cd = Cd
  ReDim m_Tracks(0 To (Cd.TrackCount - 1))
  For i = 0 To (Cd.TrackCount - 1)
    Cd.GetTrack i, t
    If t.Audio Then
      m_Tracks(m_Rows) = i
      m_Rows = (m_Rows + 1)
    End If
  Next i
  lstTracks.AddColumn "Track", 260
  lstTracks.AddColumn "Length", 80, lvaRight
  lstTracks.AddColumn "Size as WAV", 110, lvaRight
  lstTracks.MultiSelect = True
  lstTracks.RowCount = m_Rows
  lstTracks.SelectAll
  n = Mp3Rates(r)
  For i = 0 To (n - 1)
    For k = 0 To 2
      If r(i) = RateOf(k) Then m_Has(k) = True
    Next k
  Next i
  m_Format = FORMAT_WAV
  For k = 0 To 2
    optFormat(k).Enabled = m_Has(k)
    If m_Has(k) And ((m_Format = FORMAT_WAV) Or (k = 1)) Then m_Format = k
  Next k
  optFormat(m_Format).Value = True
  cmdExport.ButtonStyle = bsGreen
  barDone.Visible = False
  MoveObjects
  ShowNote
  Me.Move (Owner.Left + ((Owner.Width - Me.Width) \ 2)), (Owner.Top + ((Owner.Height - Me.Height) \ 2))
  Me.Show vbModal, Owner
  ShowTracks = m_Result
End Function

Private Function RateOf(ByVal Index As Long) As Long
  Select Case Index
    Case 0
      RateOf = 128
    Case 1
      RateOf = 192
    Case 2
      RateOf = 320
    Case Else
      RateOf = AUDIO_WAV
  End Select
End Function

Private Sub MoveObjects()
  Dim pX As Long, pY As Long, w As Long, i As Long
  pX = Screen.TwipsPerPixelX
  pY = Screen.TwipsPerPixelY
  On Error GoTo MoveError
  w = (pX * FRAME_WIDTH_PX)
  fraTracks.Move (pX * 3), (pY * 3), w, (pY * 260)
  lstTracks.Move (pX * 8), (pY * 22), (w - (pX * 16)), (pY * 230)
  fraFormat.Move (pX * 3), (pY * 269), w, (pY * 116)
  For i = 0 To 3
    optFormat(i).Move ((pX * 8) + (i * (pX * 125))), (pY * 20), (pX * 125), (pY * 44)
  Next i
  lblNote.Move (pX * 8), (pY * 70), (w - (pX * 16)), (pY * 15)
  barDone.Move (pX * 8), (pY * 90), (w - (pX * 16)), (pY * 15)
  cmdExport.Move (w - (pX * 305)), (pY * 393), (pX * 150), (pY * 36)
  cmdClose.Move (w - (pX * 147)), (pY * 393), (pX * 150), (pY * 36)
  Me.Width = ((Me.Width - Me.ScaleWidth) + (w + (pX * 6)))
  Me.Height = ((Me.Height - Me.ScaleHeight) + (pY * 435))
MoveError:
  On Error GoTo 0
End Sub

'"02 First sound", or "Track 02" when the sheet has no title. The number is as it was on the disc.
Private Function TrackName(ByVal Row As Long) As String
  Dim t As CD_TRACK
  m_Cd.GetTrack m_Tracks(Row), t
  If Len(t.Title) > 0 Then TrackName = (Format$(t.Number, "00") & " " & t.Title) Else TrackName = ("Track " & Format$(t.Number, "00"))
End Function

Private Sub lstTracks_GetCell(ByVal Row As Long, ByVal Column As Long, Text As String, Icon As Long)
  Dim t As CD_TRACK
  Icon = -1
  If Row >= m_Rows Then Exit Sub
  m_Cd.GetTrack m_Tracks(Row), t
  Select Case Column
    Case 0
      Text = TrackName(Row)
    Case 1
      Text = TrackTime(t.Count)
    Case 2
      Text = SizeText(CCur(t.Count) * RAW_SECTOR)
  End Select
End Sub

Private Sub lstTracks_SelectionChanged()
  If Not m_Working Then ShowNote
End Sub

Private Sub optFormat_Click(Index As Integer)
  If m_Working Then Exit Sub
  m_Format = Index
  ShowNote
End Sub

'How much is chosen, and about how large the files will be.
Private Sub ShowNote()
  Dim i As Long, t As CD_TRACK, n As Long, sum As Currency, s As String, bytes As Currency
  i = lstTracks.NextSelected(-1)
  Do While i >= 0
    m_Cd.GetTrack m_Tracks(i), t
    n = (n + 1)
    sum = (sum + t.Count)
    i = lstTracks.NextSelected(i)
  Loop
  cmdExport.Enabled = (n > 0)
  lblNote.ForeColor = COLOR_TEXT_DISABLED
  If n = 0 Then
    s = "Choose the tracks to export."
  Else
    If m_Format = FORMAT_WAV Then bytes = (sum * RAW_SECTOR) Else bytes = ((sum * (RateOf(m_Format) * 125)) / 75)
    s = (CStr(n) & IIf(n = 1, " track, ", " tracks, ") & TrackTime(CLng(sum)) & ", about " & SizeText(Int(bytes)))
  End If
  If Not (m_Has(0) Or m_Has(1) Or m_Has(2)) Then s = (s & ". This Windows has no MP3 encoder.")
  lblNote.Caption = lblNote.FitText(s)
End Sub

'--- Exporting ---

Private Sub cmdExport_Click()
  Dim i As Long
  If m_Working Then
    m_Cancel = True
    Exit Sub
  End If
  If lstTracks.SelectedCount = 0 Then Exit Sub
  m_Folder = BrowseFolder(Me.hWnd, "Export the audio tracks to:")
  If Len(m_Folder) = 0 Then Exit Sub
  If Right$(m_Folder, 1) <> "\" Then m_Folder = (m_Folder & "\")
  m_Working = True
  For i = 0 To FORMAT_WAV
    optFormat(i).Enabled = False
    optFormat(i).Refresh
  Next i
  Work
  m_Working = False
  For i = 0 To FORMAT_WAV
    If i = FORMAT_WAV Then optFormat(i).Enabled = True Else optFormat(i).Enabled = m_Has(i)
  Next i
  cmdExport.Caption = "Export..."
  cmdExport.ButtonStyle = bsGreen
  cmdClose.Enabled = True
  barDone.Visible = False
  If m_Closing Then Me.Hide
End Sub

Private Sub Work()
  Dim rows() As Long, files() As String, n As Long, i As Long, there As Long, k As Long, f As frmAsk, r As String, e As Long
  Dim skip As Boolean, good As Long, skipped As Long, errors As Collection, t As CD_TRACK, s As String
  Set errors = New Collection
  m_Cancel = False
  m_All = 0
  m_Done = 0
  i = lstTracks.NextSelected(-1)
  Do While i >= 0
    ReDim Preserve rows(0 To n)
    ReDim Preserve files(0 To n)
    rows(n) = i
    files(n) = (m_Folder & SafeFileName(TrackName(i) & IIf(m_Format = FORMAT_WAV, ".wav", ".mp3")))
    If PathExists(files(n)) Then there = (there + 1)
    m_Cd.GetTrack m_Tracks(i), t
    m_All = (m_All + t.Count)
    n = (n + 1)
    i = lstTracks.NextSelected(i)
  Loop
  e = MakeFolderPath(Left$(m_Folder, (Len(m_Folder) - 1)))
  If (Len(m_Folder) > 3) And (e <> 0) Then
    Tell "The folder could not be made", m_Folder, ErrorText(e)
    Exit Sub
  End If
  If there > 0 Then
    Set f = New frmAsk
    f.AddLine (IIf(there = 1, "1 file is", (CStr(there) & " files are")) & " already in the folder:")
    f.AddLine m_Folder
    k = f.Ask(Me, "Replace files?", "Replace|Skip|Cancel")
    Unload f
    If (k <> 1) And (k <> 2) Then Exit Sub
    skip = (k = 2)
  End If
  cmdExport.Caption = "Cancel"
  cmdExport.ButtonStyle = bsNormalDark
  cmdClose.Enabled = False
  barDone.Visible = True
  For i = 0 To (n - 1)
    m_Cd.GetTrack m_Tracks(rows(i)), t
    k = m_Done
    lblNote.Caption = lblNote.FitText(Mid$(files(i), (Len(m_Folder) + 1)))
    barDone.SetShare (m_Done / m_All), COLOR_GREEN
    If skip And PathExists(files(i)) Then
      skipped = (skipped + 1)
    Else
      r = ExportTrack(m_Cd, m_Tracks(rows(i)), files(i), RateOf(m_Format), Me)
      If r = "-" Then Exit For
      If Len(r) = 0 Then good = (good + 1) Else errors.Add (TrackName(rows(i)) & ": " & r)
    End If
    m_Done = (k + t.Count)
  Next i
  s = (CStr(good) & IIf(good = 1, " audio track", " audio tracks") & " exported to " & m_Folder)
  If m_Cancel Then s = ("Cancelled: " & s)
  If skipped > 0 Then s = (s & " (" & CStr(skipped) & " skipped)")
  m_Result = s
  lblNote.ForeColor = IIf(errors.Count > 0, COLOR_YELLOW, COLOR_GREEN)
  lblNote.Caption = lblNote.FitText(s)
  If errors.Count > 0 Then
    Set f = New frmAsk
    f.AddLine s
    f.AddLine ""
    For i = 1 To errors.Count
      If i <= 12 Then f.AddLine errors(i), COLOR_YELLOW
    Next i
    Call f.Ask(Me, "Not everything was exported", "OK")
    Unload f
  End If
End Sub

Private Sub Tell(ByVal Heading As String, ByVal Line1 As String, ByVal Line2 As String)
  Dim f As frmAsk
  Set f = New frmAsk
  f.AddLine Line1
  f.AddLine Line2
  Call f.Ask(Me, Heading, "OK")
  Unload f
End Sub

'Sectors more are done (modAudio tells every block). Shows it now and then, and keeps the window alive. False when the
'user has cancelled.
Public Function Advance(ByVal Sectors As Long) As Boolean
  Dim t As Long
  m_Done = (m_Done + Sectors)
  t = GetTickCount()
  If (t < m_LastUpdate) Or ((t - m_LastUpdate) >= UPDATE_MS) Then
    m_LastUpdate = t
    barDone.SetShare (m_Done / m_All), COLOR_GREEN
    DoEvents
  End If
  Advance = (Not m_Cancel)
End Function

'--- The window ---

Private Sub cmdClose_Click()
  If m_Working Then m_Cancel = True Else Me.Hide
End Sub

Private Sub lstTracks_KeyDown(KeyCode As Integer, Shift As Integer)
  Form_KeyDown KeyCode, Shift
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
  Select Case KeyCode
    Case vbKeyEscape
      KeyCode = 0
      cmdClose_Click
    Case vbKeyReturn
      KeyCode = 0
      If Me.ActiveControl Is cmdClose Then
        cmdClose_Click
      ElseIf Not m_Working Then
        cmdExport_Click
      End If
    Case vbKeyA
      If (Shift = vbCtrlMask) And (Not m_Working) Then lstTracks.SelectAll
  End Select
End Sub

'No beep for Enter and Esc.
Private Sub Form_KeyPress(KeyAscii As Integer)
  If (KeyAscii = vbKeyReturn) Or (KeyAscii = vbKeyEscape) Then KeyAscii = 0
End Sub

'The close button stops the work first; then the window goes.
Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
  If UnloadMode = vbFormControlMenu Then
    Cancel = 1
    If m_Working Then
      m_Cancel = True
      m_Closing = True
    Else
      Me.Hide
    End If
  End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
  Set m_Cd = Nothing
End Sub
