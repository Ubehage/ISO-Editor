VERSION 5.00
Begin VB.Form frmExtract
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
   Icon            =   "frmExtract.frx":0000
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
   Begin ISOEditor.Frame fraExtract
      Height          =   1995
      Left            =   45
      TabIndex        =   0
      Top             =   45
      Width           =   8400
      Caption         =   "Extracting"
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
Attribute VB_Name = "frmExtract"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'Extracts files and folders of the image to a folder, with progress and Cancel (WORKPLAN T1.2). Modal: the
'image cannot be changed or closed meanwhile. What could not be extracted is listed at the end.
'Make a new one each time: Set f = New frmExtract, f.Extract(...), Unload f.

Private Const UPDATE_MS As Long = 100
Private Const LIST_LINES As Long = 12
Private Const ERROR_DISK_FULL As Long = 112

Private Declare Function GetTickCount Lib "kernel32" () As Long

Private m_Image As IsoImage
Private m_Plan As EXTRACT_PLAN
Private m_Target As String
Private m_Done As Currency        'bytes
Private m_FilesDone As Long
Private m_Skipped As Long
Private m_Cancel As Boolean
Private m_Errors As Collection
Private m_ErrorCount As Long
Private m_LastUpdate As Long
Private m_Current As String
Private m_Result As String
Private m_Working As Boolean

'Extracts Nodes(0 To Count - 1) into the folder Target and waits. Returns a line for the status bar.
Friend Function Extract(Owner As Form, Image As IsoImage, Nodes() As Long, ByVal Count As Long, ByVal Target As String) As String
  Set m_Image = Image
  Set m_Errors = New Collection
  m_Target = Target
  Do While (Right$(m_Target, 1) = "\") And (Len(m_Target) > 0)
    m_Target = Left$(m_Target, (Len(m_Target) - 1))
  Loop
  Screen.MousePointer = vbHourglass
  BuildPlan Image, Nodes, Count, m_Plan
  Screen.MousePointer = vbDefault
  lblTo.Caption = lblTo.FitText("To " & Target)
  lblFile.ForeColor = COLOR_TEXT_DISABLED
  Me.Move (Owner.Left + ((Owner.Width - Me.Width) \ 2)), (Owner.Top + ((Owner.Height - Me.Height) \ 2))
  ShowProgress
  tmrStart.Enabled = True
  Me.Show vbModal, Owner
  Extract = m_Result
End Function

'The work starts once the window is shown.
Private Sub tmrStart_Timer()
  tmrStart.Enabled = False
  m_Working = True
  Work
  m_Working = False
  Set m_Image = Nothing
  Me.Hide
End Sub

Private Sub Work()
  Dim i As Long, e As Long, replace As Boolean, there As Long, path As String, f As frmAsk, free As Currency, s As String
  Dim exists As Boolean
  If m_Plan.Count = 0 Then
    ShowEnd
    Exit Sub
  End If
  'A folder typed in the folder dialog may not be there yet. (A drive itself, "D:", is.)
  If Len(m_Target) > 2 Then
    e = MakeFolderPath(m_Target)
    If e <> 0 Then
      Set f = New frmAsk
      f.AddLine m_Target
      f.AddLine ErrorText(e)
      Call f.Ask(Me, "The folder could not be made", "OK")
      Unload f
      m_Result = "Nothing was extracted."
      Exit Sub
    End If
  End If
  free = FreeSpace(m_Target & "\")
  If (free >= 0) And (free < m_Plan.Bytes) Then
    Set f = New frmAsk
    f.AddLine "The files take " & SizeText(m_Plan.Bytes) & ", but only " & SizeText(free) & " is free in"
    f.AddLine m_Target
    e = f.Ask(Me, "Not enough room", "Extract anyway|Cancel")
    Unload f
    If e <> 1 Then
      m_Result = "Nothing was extracted."
      Exit Sub
    End If
  End If
  'Files that are there already: one question for all of them.
  there = CountExisting()
  If m_Cancel Then
    m_Result = "Nothing was extracted."
    Exit Sub
  End If
  If there > 0 Then
    Set f = New frmAsk
    If there = 1 Then s = "1 file is" Else s = (NumText(there) & " files are")
    f.AddLine s & " already in the folder:"
    f.AddLine m_Target
    Select Case f.Ask(Me, "Replace files?", "Replace|Skip|Cancel")
      Case 1
        replace = True
      Case 2
      Case Else
        Unload f
        m_Result = "Nothing was extracted."
        Exit Sub
    End Select
    Unload f
  End If
  For i = 0 To (m_Plan.Count - 1)
    If m_Cancel Then Exit For
    path = (m_Target & "\" & m_Plan.Items(i).RelPath)
    m_Current = m_Plan.Items(i).RelPath
    If m_Plan.Items(i).IsFolder Then
      e = MakeFolder(path)
      If e <> 0 Then AddError m_Current, ErrorText(e)
      If Not Advance(0) Then Exit For
    Else
      exists = False
      If there > 0 Then exists = PathExists(path)
      If exists And (Not replace) Then
        m_Skipped = (m_Skipped + 1)
        If Not Advance(m_Plan.Items(i).Size) Then Exit For
      Else
        free = m_Done
        e = ExtractFile(m_Image, m_Plan.Items(i).Node, path, exists, Me)
        Select Case e
          Case 0
            m_FilesDone = (m_FilesDone + 1)
            If m_Plan.Items(i).Size = 0 Then Call Advance(0)
          Case -1
            Exit For
          Case -2
            AddError m_Current, "its data cannot be read"
          Case Else
            AddError m_Current, ErrorText(e)
        End Select
        'The bar goes on past a file that failed.
        If e <> 0 Then m_Done = (free + m_Plan.Items(i).Size)
        If e = ERROR_DISK_FULL Then Exit For
      End If
    End If
  Next i
  'From the last to the first: a folder gets its date after the folders in it.
  m_Current = "Setting the dates of the folders"
  For i = (m_Plan.Count - 1) To 0 Step -1
    If m_Plan.Items(i).IsFolder Then FinishFolder m_Image, m_Plan.Items(i).Node, (m_Target & "\" & m_Plan.Items(i).RelPath)
    If (i And 63) = 0 Then Call Advance(0)
  Next i
  ShowEnd
End Sub

'How many of the files are there already. Below a folder that is not there, nothing needs to be looked for.
Private Function CountExisting() As Long
  Dim i As Long, n As Long, missing As String, p As String
  m_Current = "Looking for files that are there already"
  For i = 0 To (m_Plan.Count - 1)
    p = m_Plan.Items(i).RelPath
    If (Len(missing) = 0) Or (Left$(p, Len(missing)) <> missing) Then
      If Not PathExists(m_Target & "\" & p) Then
        If m_Plan.Items(i).IsFolder Then missing = (p & "\")
      ElseIf Not m_Plan.Items(i).IsFolder Then
        n = (n + 1)
      End If
    End If
    If (i And 63) = 0 Then
      If Not Advance(0) Then Exit For
    End If
  Next i
  CountExisting = n
End Function

Private Sub AddError(Path As String, Text As String)
  m_ErrorCount = (m_ErrorCount + 1)
  If m_Errors.Count < LIST_LINES Then m_Errors.Add (Path & ": " & Text)
End Sub

'The line for the status bar, and a window when something is to be told.
Private Sub ShowEnd()
  Dim f As frmAsk, i As Long, s As String
  If m_Cancel Or (m_ErrorCount > 0) Or (m_Skipped > 0) Then s = (NumText(m_FilesDone) & " of " & NumText(m_Plan.Files)) Else s = NumText(m_FilesDone)
  s = (s & IIf(m_Plan.Files = 1, " file", " files") & " extracted to " & m_Target & "\")
  If m_Cancel Then s = ("Cancelled: " & s)
  m_Result = s
  If (m_ErrorCount = 0) And (m_Plan.Links = 0) And (m_Plan.Renamed = 0) Then Exit Sub
  Set f = New frmAsk
  f.AddLine s
  If m_ErrorCount > 0 Then
    f.AddLine ""
    f.AddLine (NumText(m_ErrorCount) & " could not be extracted:"), COLOR_YELLOW
    For i = 1 To m_Errors.Count
      f.AddLine m_Errors(i)
    Next i
    If m_ErrorCount > m_Errors.Count Then f.AddLine ("... and " & NumText(m_ErrorCount - m_Errors.Count) & " more"), COLOR_TEXT_DISABLED
  End If
  If m_Plan.Links > 0 Then
    f.AddLine ""
    f.AddLine IIf(m_Plan.Links = 1, "1 link was left out: it points to another file and has no data of its own.", (NumText(m_Plan.Links) & " links were left out: they point to other files and have no data of their own."))
  End If
  If m_Plan.Renamed > 0 Then
    f.AddLine ""
    f.AddLine IIf(m_Plan.Renamed = 1, "1 name was changed, because Windows cannot hold it here:", (NumText(m_Plan.Renamed) & " names were changed, because Windows cannot hold them here, for example:"))
    f.AddLine m_Plan.FirstRenamed
  End If
  Call f.Ask(Me, IIf(m_ErrorCount > 0, "Not everything was extracted", "Extracted"), "OK")
  Unload f
End Sub

'Bytes more are done (modExtract tells every block). Shows it now and then, and keeps the window alive.
'False when the user has cancelled.
Friend Function Advance(ByVal Bytes As Currency) As Boolean
  Dim t As Long
  m_Done = (m_Done + Bytes)
  t = GetTickCount()
  If (t < m_LastUpdate) Or ((t - m_LastUpdate) >= UPDATE_MS) Then
    m_LastUpdate = t
    ShowProgress
    DoEvents
  End If
  Advance = (Not m_Cancel)
End Function

Private Sub ShowProgress()
  Dim share As Double
  If m_Plan.Bytes > 0 Then share = (m_Done / m_Plan.Bytes)
  barDone.SetShare share, COLOR_GREEN
  lblFile.Caption = lblFile.FitText(m_Current)
  lblDone.Caption = (SizeText(m_Done) & " of " & SizeText(m_Plan.Bytes) & ", " & NumText(m_FilesDone) & " of " & NumText(m_Plan.Files) & " files")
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
  Me.Width = ((Me.Width - Me.ScaleWidth) + (fraExtract.Width + (Screen.TwipsPerPixelX * 6)))
  Me.Height = ((Me.Height - Me.ScaleHeight) + (fraExtract.Height + (Screen.TwipsPerPixelY * 6)))
End Sub

'The close button cancels; the window closes when the current file has stopped.
Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
  If m_Working Then
    m_Cancel = True
    Cancel = 1
  End If
End Sub
