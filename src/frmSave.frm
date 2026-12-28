VERSION 5.00
Begin VB.Form frmSave
   BackColor       =   &H00202020&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "ISOEditor"
   ClientHeight    =   2100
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
   Icon            =   "frmSave.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2100
   ScaleWidth      =   8500
   ShowInTaskbar   =   0   'False
   StartUpPosition =   0  'Manual
   Begin VB.Timer tmrStart
      Enabled         =   0   'False
      Interval        =   20
      Left            =   0
      Top             =   0
   End
   Begin ISOEditor.Frame fraSave
      Height          =   1995
      Left            =   45
      TabIndex        =   0
      Top             =   45
      Width           =   8400
      Caption         =   "Saving"
      Begin ISOEditor.LabelW lblTo
         Height          =   225
         Left            =   120
         TabIndex        =   1
         Top             =   390
         Width           =   8160
      End
      Begin ISOEditor.LabelW lblFile
         Height          =   225
         Left            =   120
         TabIndex        =   2
         Top             =   615
         Width           =   8160
      End
      Begin ISOEditor.SizeBar barDone
         Height          =   225
         Left            =   120
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   945
         Width           =   8160
      End
      Begin ISOEditor.LabelW lblDone
         Height          =   225
         Left            =   120
         TabIndex        =   4
         Top             =   1230
         Width           =   8160
      End
      Begin ISOEditor.Button cmdCancel
         Height          =   360
         Left            =   2200
         TabIndex        =   5
         Top             =   1545
         Width           =   4000
         Caption         =   "Cancel"
         FontName        =   "Consolas"
         FontSize        =   9
         FontBold        =   -1  'True
      End
   End
End
Attribute VB_Name = "frmSave"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'Saves the image to a file, with progress and Cancel (WORKPLAN T2.2). The new image is written beside the target,
'read back, and only then given the target's name: until that moment the old one is not touched.
'Make a new one each time: Set f = New frmSave, f.SaveTo(...), read Saved, WantsOther and Result, Unload f.

Private Const UPDATE_MS As Long = 100
Private Const LIST_LINES As Long = 12
Private Const FAT32_MAX As Currency = 4294967295@
Private Const FILE_ATTRIBUTE_READONLY As Long = 1
Private Const INVALID_FILE_ATTRIBUTES As Long = -1
Private Const ERROR_ACCESS_DENIED As Long = 5
Private Const ERROR_WRITE_PROTECT As Long = 19
Private Const ERROR_SHARING_VIOLATION As Long = 32

Private Declare Function GetTickCount Lib "kernel32" () As Long
Private Declare Function GetFileAttributesW Lib "kernel32" (ByVal lpFileName As Long) As Long
Private Declare Function GetVolumePathNameW Lib "kernel32" (ByVal lpszFileName As Long, ByVal lpszVolumePathName As Long, ByVal cchBufferLength As Long) As Long
Private Declare Function GetVolumeInformationW Lib "kernel32" (ByVal lpRootPathName As Long, ByVal lpVolumeNameBuffer As Long, ByVal nVolumeNameSize As Long, ByVal lpVolumeSerialNumber As Long, ByVal lpMaximumComponentLength As Long, ByVal lpFileSystemFlags As Long, ByVal lpFileSystemNameBuffer As Long, ByVal nFileSystemNameSize As Long) As Long

Private m_Image As IsoImage
Private m_Target As String
Private m_Reader As SectorReader     'changed bytes to save instead of changed files (WORKPLAN T4.2), or Nothing
Private m_Size As Currency
Private WithEvents m_Progress As SaveProgress
Attribute m_Progress.VB_VarHelpID = -1
Private m_Cancel As Boolean
Private m_Working As Boolean
Private m_LastUpdate As Long
Private m_Saved As Boolean
Private m_WantsOther As Boolean
Private m_Result As String

'Saves Image to the file Target and waits. With Reader: the image as it is, with the bytes changed there.
Friend Sub SaveTo(Owner As Form, Image As IsoImage, ByVal Target As String, Optional Reader As SectorReader = Nothing)
  Set m_Reader = Reader
  Set m_Image = Image
  m_Target = Target
  lblTo.Caption = lblTo.FitText("To " & Target)
  lblFile.ForeColor = COLOR_TEXT_DISABLED
  lblFile.Caption = IIf(Reader Is Nothing, "Planning the new image", "")
  Me.Move (Owner.Left + ((Owner.Width - Me.Width) \ 2)), (Owner.Top + ((Owner.Height - Me.Height) \ 2))
  tmrStart.Enabled = True
  Me.Show vbModal, Owner
End Sub

Friend Property Get Saved() As Boolean
  Saved = m_Saved
End Property

'The user wants to choose another place.
Friend Property Get WantsOther() As Boolean
  WantsOther = m_WantsOther
End Property

'A line for the status bar.
Friend Property Get Result() As String
  Result = m_Result
End Property

'The work starts once the window is shown.
Private Sub tmrStart_Timer()
  tmrStart.Enabled = False
  m_Working = True
  m_Result = ("Nothing was saved." & IIf(m_Image.IsNew, "", " The image is as it was."))
  Me.Refresh
  Work
  EndSave
  m_Image.ReleaseSource
  m_Working = False
  Set m_Image = Nothing
  Set m_Reader = Nothing
  Me.Hide
End Sub

Private Sub Work()
  Dim s As String, e As Long, temp As String, i As Long, exists As Boolean
  exists = PathExists(m_Target)
  If exists Then
    i = GetFileAttributesW(StrPtr(LongPath(m_Target)))
    If (i <> INVALID_FILE_ATTRIBUTES) And ((i And FILE_ATTRIBUTE_READONLY) <> 0) Then
      Problem "The file is read-only.", True
      Exit Sub
    End If
    m_Image.DetachFile
    e = TestReplace(LongPath(m_Target))
    If Not m_Image.AttachFile() Then
      Problem "The open image can no longer be read.", False
      Exit Sub
    End If
    If e = ERROR_SHARING_VIOLATION Then
      Problem "The file is in use. If Windows shows it as a drive, eject that drive first.", True
      Exit Sub
    ElseIf e <> 0 Then
      Problem ErrorText(e), True
      Exit Sub
    End If
  End If
  If m_Reader Is Nothing Then
    Screen.MousePointer = vbHourglass
    s = PlanSave(m_Image)
    Screen.MousePointer = vbDefault
    If Len(s) > 0 Then
      Problem s, False
      Exit Sub
    End If
    If Not NotesAccepted() Then Exit Sub
    m_Size = SaveSize
  Else
    If Not (m_Image.Cd Is Nothing) Then
      LossNotes m_Image
      If Not NotesAccepted() Then Exit Sub
    End If
    m_Size = m_Image.Size
  End If
  If Not RoomEnough() Then Exit Sub
  'A name that is not taken, beside the target.
  temp = (m_Target & ".new")
  Do While PathExists(temp)
    i = (i + 1)
    temp = (m_Target & ".new" & CStr(i))
  Loop
  Set m_Progress = New SaveProgress
  If m_Reader Is Nothing Then
    s = WriteImage(LongPath(temp), m_Progress)
  Else
    s = WriteBytes(m_Reader, LongPath(temp), m_Progress)
  End If
  If Len(s) = 0 Then
    'The file is there now, and it is this run's.
    If m_Reader Is Nothing Then
      s = CheckImage(LongPath(temp), m_Progress)
    Else
      s = CheckBytes(m_Image, m_Reader, LongPath(temp), m_Progress)
      If Len(s) = 0 Then
        If Not StillReadable(LongPath(temp)) Then s = "-"
      End If
    End If
    If Len(s) > 0 Then DropFile LongPath(temp)
  End If
  If s = "-" Then
    m_Result = ("Cancelled." & IIf(m_Image.IsNew, " Nothing was saved.", " The image is as it was."))
    Exit Sub
  ElseIf Len(s) > 0 Then
    Problem s, True
    Exit Sub
  End If
  lblFile.Caption = "Putting the new image in its place"
  e = ReplaceImage(m_Image, LongPath(temp), LongPath(m_Target))
  If e <> 0 Then
    DropFile LongPath(temp)
    Problem ("The new image could not take the place of the old one: " & ErrorText(e)), True
    Exit Sub
  End If
  m_Saved = True
  m_Result = ("Saved to " & m_Target & " and checked: " & SizeText(m_Size) & ".")
End Sub

'Changed bytes can damage an image. When it reads worse than before, the user decides. True: go on.
Private Function StillReadable(ByVal Path As String) As Boolean
  Dim img As IsoImage, f As frmAsk, s As String, a As BOOT_SETUP, b As BOOT_SETUP
  StillReadable = True
  Set img = New IsoImage
  If Not img.OpenImage(Path) Then
    s = ("ISOEditor cannot open the image any more: " & img.ErrText)
  Else
    m_Image.GetFileBoot a
    img.GetFileBoot b
    If (img.FileCount <> m_Image.FileCount) Or (img.FolderCount <> m_Image.FolderCount) Then
      s = ("The image shows " & NumText(img.FileCount) & " files and " & NumText(img.FolderCount) & " folders, and before " & NumText(m_Image.FileCount) & " and " & NumText(m_Image.FolderCount) & ".")
    ElseIf img.WarningCount > m_Image.WarningCount Then
      s = ("The image has a fault it did not have before: " & img.Warnings(1))
    ElseIf (b.EntryCount < a.EntryCount) Or (a.CatalogGood And Not b.CatalogGood) Or (a.GptGood And Not b.GptGood) Or (a.HasMbr And Not b.HasMbr) Then
      s = "The boot setup is damaged."
    End If
  End If
  Set img = Nothing
  If Len(s) = 0 Then Exit Function
  Set f = New frmAsk
  f.AddLine "With the changed bytes:"
  f.AddLine ""
  f.AddLine s, COLOR_YELLOW
  StillReadable = (f.Ask(Me, "Save it like this?", "Save anyway|Cancel") = 1)
  Unload f
End Function

'Tells why nothing was saved; Elsewhere: another place may work.
Private Sub Problem(ByVal Text As String, ByVal Elsewhere As Boolean)
  Dim f As frmAsk
  Set f = New frmAsk
  f.AddLine m_Target
  f.AddLine ""
  f.AddLine Text, COLOR_YELLOW
  f.AddLine ""
  f.AddLine IIf(m_Image.IsNew, "Nothing was saved. Your files are still in the window.", "The old image is as it was, and your changes are still there.")
  If Elsewhere Then
    m_WantsOther = (f.Ask(Me, "The image could not be saved", "Save as...|Cancel") = 1)
  Else
    Call f.Ask(Me, "The image could not be saved", "OK")
  End If
  Unload f
End Sub

'What cannot be kept is told before anything is written.
Private Function NotesAccepted() As Boolean
  Dim f As frmAsk, i As Long
  NotesAccepted = True
  If SaveNotes.Count = 0 Then Exit Function
  Set f = New frmAsk
  For i = 1 To SaveNotes.Count
    If i > LIST_LINES Then
      f.AddLine ("... and " & NumText(SaveNotes.Count - LIST_LINES) & " more"), COLOR_TEXT_DISABLED
      Exit For
    End If
    If i > 1 Then f.AddLine ""
    f.AddLine SaveNotes(i)
  Next i
  NotesAccepted = (f.Ask(Me, "Before saving", "Save|Cancel") = 1)
  Unload f
End Function

'The old image stays until the new one is finished, so both must fit.
Private Function RoomEnough() As Boolean
  Dim folder As String, free As Currency, root As String, system As String, i As Long
  folder = Left$(m_Target, InStrRev(m_Target, "\"))
  free = FreeSpace(folder)
  If (free >= 0) And (free < m_Size) Then
    Problem ("The new image takes " & SizeText(m_Size) & ", but only " & SizeText(free) & " is free there." & IIf(PathExists(m_Target), " The old image is only replaced when the new one is finished, so there must be room for both.", "")), True
    Exit Function
  End If
  If m_Size > FAT32_MAX Then
    root = String$(300, vbNullChar)
    system = String$(64, vbNullChar)
    If GetVolumePathNameW(StrPtr(folder), StrPtr(root), 300) <> 0 Then
      If GetVolumeInformationW(StrPtr(root), 0&, 0&, 0&, 0&, 0&, StrPtr(system), 64) <> 0 Then
        i = InStr(system, vbNullChar)
        If i > 0 Then system = Left$(system, (i - 1))
        If (system = "FAT32") Or (system = "FAT") Then
          Problem ("The new image takes " & SizeText(m_Size) & ". That drive is formatted with " & system & ", which holds no files over 4 GB."), True
          Exit Function
        End If
      End If
    End If
  End If
  RoomEnough = True
End Function

'modSave tells every block. Shown now and then, and the window is kept alive.
Private Sub m_Progress_Progress(ByVal Done As Currency, ByVal Total As Currency, ByVal Text As String, Cancel As Boolean)
  Dim t As Long
  t = GetTickCount()
  If (t < m_LastUpdate) Or ((t - m_LastUpdate) >= UPDATE_MS) Then
    m_LastUpdate = t
    If Total > 0 Then barDone.SetShare (Done / Total), COLOR_GREEN
    lblFile.Caption = lblFile.FitText(Text)
    If Done < (Total / 2) Then
      lblDone.Caption = (SizeText(Done) & " of " & SizeText(Total / 2) & " written")
    Else
      lblDone.Caption = (SizeText(Done - (Total / 2)) & " of " & SizeText(Total / 2) & " checked")
    End If
    DoEvents
  End If
  Cancel = m_Cancel
End Sub

Private Sub cmdCancel_Click()
  m_Cancel = True
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = vbKeyEscape Then
    KeyCode = 0
    m_Cancel = True
  End If
End Sub

Private Sub Form_Load()
  Me.Width = ((Me.Width - Me.ScaleWidth) + (fraSave.Width + (Screen.TwipsPerPixelX * 6)))
  Me.Height = ((Me.Height - Me.ScaleHeight) + (fraSave.Height + (Screen.TwipsPerPixelY * 6)))
End Sub

'The close button cancels; the window closes when the work has stopped.
Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
  If m_Working Then
    m_Cancel = True
    Cancel = 1
  End If
End Sub
