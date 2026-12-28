VERSION 5.00
Begin VB.Form frmMain
   BackColor       =   &H00202020&
   BorderStyle     =   2  'Sizable
   Caption         =   "ISOEditor"
   ClientHeight    =   10320
   ClientLeft      =   60
   ClientTop       =   360
   ClientWidth     =   15000
   BeginProperty Font
      Name            =   "Consolas"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmMain.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   10320
   ScaleWidth      =   15000
   StartUpPosition =   3  'Windows Default
   Begin ISOEditor.StatusBar Status1
      Align           =   2  'Align Bottom
      Height          =   345
      Left            =   0
      TabIndex        =   20
      Top             =   9975
      Width           =   15000
   End
   Begin ISOEditor.Frame fraFolders
      Height          =   9000
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   3000
      Caption         =   "Folders"
      Begin ISOEditor.FolderTree treFolders
         Height          =   8000
         Left            =   0
         TabIndex        =   21
         Top             =   0
         Width           =   2800
      End
   End
   Begin ISOEditor.Frame fraFiles
      Height          =   9000
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   7000
      Caption         =   "No image open"
      Begin ISOEditor.Button cmdAdd
         Height          =   360
         Left            =   0
         TabIndex        =   22
         Top             =   0
         Width           =   1200
         Caption         =   "Add..."
         Enabled         =   0   'False
         FontName        =   "Consolas"
         FontSize        =   9
         FontBold        =   -1  'True
      End
      Begin ISOEditor.Button cmdExtract
         Height          =   360
         Left            =   0
         TabIndex        =   23
         Top             =   0
         Width           =   1200
         Caption         =   "Extract..."
         Enabled         =   0   'False
         FontName        =   "Consolas"
         FontSize        =   9
         FontBold        =   -1  'True
      End
      Begin ISOEditor.Button cmdNewFolder
         Height          =   360
         Left            =   0
         TabIndex        =   24
         Top             =   0
         Width           =   1200
         Caption         =   "New folder"
         Enabled         =   0   'False
         FontName        =   "Consolas"
         FontSize        =   9
         FontBold        =   -1  'True
      End
      Begin ISOEditor.Button cmdRename
         Height          =   360
         Left            =   0
         TabIndex        =   25
         Top             =   0
         Width           =   1200
         Caption         =   "Rename"
         Enabled         =   0   'False
         FontName        =   "Consolas"
         FontSize        =   9
         FontBold        =   -1  'True
      End
      Begin ISOEditor.Button cmdDelete
         Height          =   360
         Left            =   0
         TabIndex        =   26
         Top             =   0
         Width           =   1200
         Caption         =   "Delete"
         Enabled         =   0   'False
         FontName        =   "Consolas"
         FontSize        =   9
         FontBold        =   -1  'True
      End
      Begin ISOEditor.LabelW lblHint
         Height          =   225
         Left            =   0
         TabIndex        =   27
         Top             =   0
         Width           =   3000
      End
      Begin ISOEditor.ListView lstFiles
         Height          =   8000
         Left            =   0
         TabIndex        =   1
         Top             =   0
         Width           =   6800
      End
   End
   Begin ISOEditor.Frame fraHex
      Height          =   6000
      Left            =   0
      TabIndex        =   53
      Top             =   0
      Visible         =   0   'False
      Width           =   7000
      Caption         =   "Sectors"
      Begin ISOEditor.HexView hexMain
         Height          =   5000
         Left            =   0
         TabIndex        =   54
         Top             =   0
         Width           =   6800
      End
      Begin ISOEditor.LabelW lblHex
         Height          =   225
         Left            =   0
         TabIndex        =   55
         Top             =   0
         Visible         =   0   'False
         Width           =   3000
      End
      Begin ISOEditor.CheckBox chkFix
         Height          =   300
         Left            =   0
         TabIndex        =   69
         Top             =   0
         Width           =   6000
         Caption         =   "Update checksums and second copies too"
      End
   End
   Begin ISOEditor.Frame fraStruct
      Height          =   3000
      Left            =   0
      TabIndex        =   56
      Top             =   0
      Visible         =   0   'False
      Width           =   5000
      Caption         =   "Structure"
      Begin ISOEditor.StructView structMain
         Height          =   2500
         Left            =   0
         TabIndex        =   57
         Top             =   0
         Width           =   4800
      End
   End
   Begin ISOEditor.Frame fraGoto
      Height          =   3000
      Left            =   0
      TabIndex        =   58
      Top             =   0
      Visible         =   0   'False
      Width           =   3390
      Caption         =   "Go to"
      Begin ISOEditor.TextBoxW txtGoto
         Height          =   345
         Left            =   0
         TabIndex        =   59
         Top             =   0
         Width           =   2000
         MaxLength       =   20
      End
      Begin ISOEditor.Button cmdGo
         Height          =   360
         Left            =   0
         TabIndex        =   61
         Top             =   0
         Width           =   1200
         Caption         =   "Go"
         Enabled         =   0   'False
         FontName        =   "Consolas"
         FontSize        =   9
         FontBold        =   -1  'True
      End
      Begin ISOEditor.Button cmdPrev
         Height          =   360
         Left            =   0
         TabIndex        =   62
         Top             =   0
         Width           =   1200
         Caption         =   "< Previous"
         Enabled         =   0   'False
         FontName        =   "Consolas"
         FontSize        =   9
         FontBold        =   -1  'True
      End
      Begin ISOEditor.Button cmdNext
         Height          =   360
         Left            =   0
         TabIndex        =   63
         Top             =   0
         Width           =   1200
         Caption         =   "Next >"
         Enabled         =   0   'False
         FontName        =   "Consolas"
         FontSize        =   9
         FontBold        =   -1  'True
      End
      Begin ISOEditor.Button cmdToVolume
         Height          =   360
         Left            =   0
         TabIndex        =   64
         Top             =   0
         Width           =   1200
         Caption         =   "Volume descriptors"
         Enabled         =   0   'False
         FontName        =   "Consolas"
         FontSize        =   9
         FontBold        =   -1  'True
      End
      Begin ISOEditor.Button cmdToCatalog
         Height          =   360
         Left            =   0
         TabIndex        =   65
         Top             =   0
         Width           =   1200
         Caption         =   "Boot catalog"
         Enabled         =   0   'False
         FontName        =   "Consolas"
         FontSize        =   9
         FontBold        =   -1  'True
      End
      Begin ISOEditor.Button cmdToBios
         Height          =   360
         Left            =   0
         TabIndex        =   66
         Top             =   0
         Width           =   1200
         Caption         =   "BIOS boot image"
         Enabled         =   0   'False
         FontName        =   "Consolas"
         FontSize        =   9
         FontBold        =   -1  'True
      End
      Begin ISOEditor.Button cmdToUefi
         Height          =   360
         Left            =   0
         TabIndex        =   67
         Top             =   0
         Width           =   1200
         Caption         =   "UEFI boot image"
         Enabled         =   0   'False
         FontName        =   "Consolas"
         FontSize        =   9
         FontBold        =   -1  'True
      End
      Begin ISOEditor.Button cmdFind
         Height          =   360
         Left            =   0
         TabIndex        =   68
         Top             =   0
         Width           =   1200
         Caption         =   "Find..."
         Enabled         =   0   'False
         FontName        =   "Consolas"
         FontSize        =   9
         FontBold        =   -1  'True
      End
   End
   Begin ISOEditor.Frame fraImage
      Height          =   2000
      Left            =   0
      TabIndex        =   3
      Top             =   0
      Width           =   4500
      Caption         =   "Image"
      Begin ISOEditor.LabelW lblFile
         Height          =   225
         Left            =   0
         TabIndex        =   28
         Top             =   0
         Width           =   3000
      End
      Begin ISOEditor.LabelW lblLabel
         Height          =   225
         Left            =   0
         TabIndex        =   29
         Top             =   0
         Width           =   3000
      End
      Begin ISOEditor.TextBoxW txtLabel
         Height          =   345
         Left            =   0
         TabIndex        =   30
         Top             =   0
         Width           =   3000
      End
      Begin ISOEditor.LabelW lblSystems
         Height          =   225
         Left            =   0
         TabIndex        =   31
         Top             =   0
         Width           =   3000
      End
      Begin ISOEditor.LabelW lblCounts
         Height          =   225
         Left            =   0
         TabIndex        =   32
         Top             =   0
         Width           =   3000
      End
      Begin ISOEditor.LabelW lblSize
         Height          =   225
         Left            =   0
         TabIndex        =   33
         Top             =   0
         Width           =   3000
      End
      Begin ISOEditor.LabelW lblShare
         Height          =   225
         Left            =   0
         TabIndex        =   34
         Top             =   0
         Width           =   3000
      End
      Begin ISOEditor.SizeBar barSize
         Height          =   225
         Left            =   0
         TabIndex        =   35
         TabStop         =   0   'False
         Top             =   0
         Width           =   3000
      End
      Begin ISOEditor.LabelW lblMedium
         Height          =   225
         Left            =   0
         TabIndex        =   36
         Top             =   0
         Width           =   3000
      End
   End
   Begin ISOEditor.Frame fraBoot
      Height          =   3000
      Left            =   0
      TabIndex        =   4
      Top             =   0
      Width           =   4500
      Caption         =   "Boot"
      Begin ISOEditor.LabelW lblBoot
         Height          =   225
         Index           =   0
         Left            =   0
         TabIndex        =   40
         Top             =   0
         Width           =   3000
      End
      Begin ISOEditor.LabelW lblBoot
         Height          =   225
         Index           =   1
         Left            =   0
         TabIndex        =   41
         Top             =   0
         Width           =   3000
      End
      Begin ISOEditor.LabelW lblBoot
         Height          =   225
         Index           =   2
         Left            =   0
         TabIndex        =   42
         Top             =   0
         Width           =   3000
      End
      Begin ISOEditor.LabelW lblBoot
         Height          =   225
         Index           =   3
         Left            =   0
         TabIndex        =   43
         Top             =   0
         Width           =   3000
      End
      Begin ISOEditor.LabelW lblBoot
         Height          =   225
         Index           =   4
         Left            =   0
         TabIndex        =   44
         Top             =   0
         Width           =   3000
      End
      Begin ISOEditor.LabelW lblBoot
         Height          =   225
         Index           =   5
         Left            =   0
         TabIndex        =   45
         Top             =   0
         Width           =   3000
      End
      Begin ISOEditor.LabelW lblBoot
         Height          =   225
         Index           =   6
         Left            =   0
         TabIndex        =   46
         Top             =   0
         Width           =   3000
      End
      Begin ISOEditor.LabelW lblBoot
         Height          =   225
         Index           =   7
         Left            =   0
         TabIndex        =   47
         Top             =   0
         Width           =   3000
      End
      Begin ISOEditor.Button cmdBoot
         Height          =   360
         Index           =   0
         Left            =   0
         TabIndex        =   48
         Top             =   0
         Width           =   1200
         Caption         =   "Change"
         FontName        =   "Consolas"
         FontSize        =   9
         FontBold        =   -1  'True
      End
      Begin ISOEditor.Button cmdBoot
         Height          =   360
         Index           =   1
         Left            =   0
         TabIndex        =   49
         Top             =   0
         Width           =   1200
         Caption         =   "Change"
         FontName        =   "Consolas"
         FontSize        =   9
         FontBold        =   -1  'True
      End
      Begin ISOEditor.Button cmdCopyBoot
         Height          =   360
         Left            =   0
         TabIndex        =   50
         Top             =   0
         Width           =   1200
         Caption         =   "Copy boot from another ISO..."
         FontName        =   "Consolas"
         FontSize        =   9
         FontBold        =   -1  'True
      End
      Begin ISOEditor.Button cmdUefi
         Height          =   360
         Left            =   0
         TabIndex        =   51
         Top             =   0
         Width           =   1200
         Caption         =   "Set up UEFI..."
         Enabled         =   0   'False
         FontName        =   "Consolas"
         FontSize        =   9
         FontBold        =   -1  'True
      End
      Begin ISOEditor.SizeBar linBoot
         Height          =   15
         Left            =   0
         TabIndex        =   52
         TabStop         =   0   'False
         Top             =   0
         Width           =   3000
      End
   End
   Begin ISOEditor.Frame fraView
      Height          =   1000
      Left            =   0
      TabIndex        =   7
      Top             =   0
      Width           =   4500
      Caption         =   "View"
      Begin ISOEditor.RadioButton optFiles
         Height          =   660
         Left            =   0
         TabIndex        =   5
         Top             =   0
         Width           =   1500
         Caption         =   "Files"
         Value           =   -1  'True
      End
      Begin ISOEditor.RadioButton optSectors
         Height          =   660
         Left            =   0
         TabIndex        =   6
         Top             =   0
         Width           =   1500
         Caption         =   "Sectors"
      End
   End
   Begin ISOEditor.Button cmdNew
      Height          =   540
      Left            =   0
      TabIndex        =   8
      Top             =   0
      Width           =   2200
      Caption         =   "New..."
      FontName        =   "Consolas"
      FontSize        =   11.25
      FontBold        =   -1  'True
   End
   Begin ISOEditor.Button cmdOpen
      Height          =   540
      Left            =   0
      TabIndex        =   9
      Top             =   0
      Width           =   2200
      Caption         =   "Open..."
      FontName        =   "Consolas"
      FontSize        =   11.25
      FontBold        =   -1  'True
   End
   Begin ISOEditor.Button cmdSave
      Height          =   540
      Left            =   0
      TabIndex        =   10
      Top             =   0
      Width           =   2200
      Caption         =   "Save"
      Enabled         =   0   'False
      FontName        =   "Consolas"
      FontSize        =   11.25
      FontBold        =   -1  'True
   End
   Begin ISOEditor.Button cmdSaveAs
      Height          =   540
      Left            =   0
      TabIndex        =   11
      Top             =   0
      Width           =   2200
      Caption         =   "Save as..."
      Enabled         =   0   'False
      FontName        =   "Consolas"
      FontSize        =   11.25
      FontBold        =   -1  'True
   End
   Begin ISOEditor.CheckBox chkOnTop
      Height          =   300
      Left            =   0
      TabIndex        =   12
      Top             =   0
      Width           =   3300
      Caption         =   "Keep this window on top"
   End
End
Attribute VB_Name = "frmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'ISOEditor's main window (design/mockup-files.png and mockup-sectors.png): the folders and files of the image
'at the left (they grow with the window), and a column of fixed width at the right.

Private Const RIGHT_WIDTH_PX As Long = 290
Private Const FOLDERS_WIDTH_PX As Long = 216
Private Const FOLDERS_MIN_PX As Long = 150   'in a small window the folders give way first
Private Const FILES_MIN_PX As Long = 412     'five buttons with their whole text
Private Const MIN_WIDTH_PX As Long = 900
Private Const MIN_HEIGHT_PX As Long = 560

Private Const COL_NAME As Long = 0
Private Const COL_SIZE As Long = 1
Private Const COL_DATE As Long = 2
Private Const COL_STATE As Long = 3

Private m_Image As IsoImage       'the open image, or Nothing
Private m_BootWhich As Long       'the menu is for: BOOT_BIOS or BOOT_UEFI
Private m_Outer As IsoImage       'the ISO, while m_Image is its boot image (WORKPLAN T6.2); else Nothing
Private m_InnerWhich As Long      'which one: BOOT_BIOS or BOOT_UEFI
Private m_OuterFolder As Long
Private m_Folder As Long          'the folder shown in the list (a node of the image)
Private m_Rows() As Long          'the nodes in the list, in its order
Private m_RowCount As Long
Private m_SortColumn As Long
Private m_SortAscending As Boolean
Private m_NameWidthSet As Boolean 'the user has dragged a column: the first one no longer follows the window
Private m_Blocked As Boolean      'started as administrator: Windows allows no dragging to and from Explorer
Private m_Busy As Boolean         'a drag is going on
Private m_Selecting As Boolean    'the tree's selection is set by code

Private m_LabelByCode As Boolean  'the label box is filled by code
Private WithEvents m_Menu As frmMenu
Attribute m_Menu.VB_VarHelpID = -1
Private m_MenuOnTree As Boolean   'the menu is for the shown folder itself, not for the rows of the list
Private m_ScanTime As Long        'the last time ScanGoesOn did something

'The Sectors view (WORKPLAN T4.1).
Private m_SectorView As Boolean
Private m_Reader As SectorReader
Private m_SectorsPath As String    'its file: a saved image has let go of it (IsoImage.DetachFile)
Private m_SectorsFor As IsoImage  'the image m_Reader reads, or Nothing
Private m_StructKey As String     'which structure the panel shows
Private WithEvents m_Find As frmFind
Attribute m_Find.VB_VarHelpID = -1
Private m_FindKind As FindKind    'what was searched last (F3 searches it again)
Private m_FindText As String
Private m_FindCase As Boolean
Private m_Searching As Boolean
Private m_CancelFind As Boolean
Private m_CloseAfterFind As Boolean
Private m_LastFound As Currency   'the match found last (-1 = none): Find next goes on after it
Private m_LastLength As Long
Private m_ByteNote As String      'what was updated with the byte just changed (modFix)

Private Const MENU_ADDFILES As Long = 1
Private Const MENU_ADDFOLDER As Long = 2
Private Const MENU_NEWFOLDER As Long = 3
Private Const MENU_RENAME As Long = 4
Private Const MENU_DELETE As Long = 5
Private Const MENU_UNDO As Long = 6
Private Const MENU_REDO As Long = 7
Private Const MENU_EXTRACT As Long = 8
Private Const MENU_OPEN As Long = 9
Private Const MENU_NEWEMPTY As Long = 10
Private Const MENU_NEWFROM As Long = 11
Private Const MENU_BOOTCOPY As Long = 12
Private Const MENU_BOOTFILE As Long = 13
Private Const MENU_BOOTEXPORT As Long = 14
Private Const MENU_BOOTREMOVE As Long = 15
Private Const MENU_SECTORS As Long = 16
Private Const MENU_COPYHEX As Long = 17
Private Const MENU_COPYTEXT As Long = 18
Private Const MENU_PASTE As Long = 19
Private Const MENU_BOOTEDIT As Long = 20
Private Const MENU_AUDIO As Long = 21
Private Const MENU_NEWFLOPPY As Long = 10000   'and the size in KiB

Private Const COPY_MAX_BYTES As Long = 1048576

Private Const NEW_LABEL As String = "NEW_IMAGE"
Private Const MAX_LABEL As Long = 32

Private Type SCAN_MSG
  hWnd As Long
  Message As Long
  wParam As Long
  lParam As Long
  Time As Long
  X As Long
  Y As Long
End Type

Private Declare Function PeekMessageW Lib "user32" (lpMsg As SCAN_MSG, ByVal hWnd As Long, ByVal wMsgFilterMin As Long, ByVal wMsgFilterMax As Long, ByVal wRemoveMsg As Long) As Long
Private Declare Function GetAsyncKeyState Lib "user32" (ByVal vKey As Long) As Integer
Private Declare Function GetForegroundWindow Lib "user32" () As Long
Private Declare Function SetForegroundWindow Lib "user32" (ByVal hWnd As Long) As Long
Private Declare Function IsWindowEnabled Lib "user32" (ByVal hWnd As Long) As Long
Private Declare Function GetTickCount Lib "kernel32" () As Long

'The keys of the rows while they are sorted.
Private m_KeyName() As String
Private m_KeyFolder() As Boolean
Private m_KeyValue() As Double

Friend Sub SetForm()
  Dim s As String
  Me.Caption = GetApplicationName
  Status1.Text = "No image open."
  m_Blocked = DraggingIsBlocked()
  m_SortAscending = True
  chkFix.Value = vbChecked
  lstFiles.AddColumn "Name", 170
  lstFiles.AddColumn "Size", 84, lvaRight
  lstFiles.AddColumn "Modified", 130
  lstFiles.AddColumn "", 70
  lstFiles.SortColumn = COL_NAME
  lstFiles.SortAscending = True
  lstFiles.StateColumn = COL_STATE
  Status1.RightColor = COLOR_YELLOW
  lblHint.ForeColor = COLOR_TEXT_DISABLED
  lblMedium.ForeColor = COLOR_TEXT_DISABLED
  lblHex.ForeColor = COLOR_TEXT_DISABLED
  lblLabel.Caption = "Label"
  Set m_Reader = New SectorReader
  m_LastFound = -1
  ShowImage
  LoadUISettings
  MoveObjects
  Me.Show
  WindowOnTop Me.hWnd, (chkOnTop.Value = vbChecked)
  MinTrackWidth = MIN_WIDTH_PX
  MinTrackHeight = MIN_HEIGHT_PX
  WindowHook Me.hWnd
  s = CommandLineFile()
  If Len(s) > 0 Then OpenPath s
End Sub

'--- The image ---

Private Sub cmdOpen_Click()
  Dim s As String
  If m_Busy Then Exit Sub
  s = BrowseOpenFile(Me.hWnd, "Open an image", "ISO, CD and floppy images (*.iso;*.cue;*.bin;*.ccd;*.nrg;*.img;*.ima)|*.iso;*.cue;*.bin;*.ccd;*.nrg;*.img;*.ima")
  If Len(s) > 0 Then OpenPath s
End Sub

'Opens an image. When that fails, the one that was open stays open.
Private Sub OpenPath(ByVal Path As String)
  Dim img As IsoImage, ok As Boolean, f As frmAsk, i As Long, audio As Boolean
  If Not MayDiscard() Then Exit Sub
  Status1.Text = ("Reading " & Path & "...")
  Screen.MousePointer = vbHourglass
  Set img = New IsoImage
  ok = img.OpenImage(Path)
  Screen.MousePointer = vbDefault
  If Not ok Then
    ShowSelection
    Set f = New frmAsk
    f.AddLine Path
    f.AddLine ""
    f.AddLine img.ErrText
    If Not (img.Cd Is Nothing) Then audio = (img.Cd.AudioCount > 0)
    If audio Then
      audio = (f.Ask(Me, "No files to show", "Export the audio tracks...|Cancel") = 1)
    Else
      Call f.Ask(Me, "The image could not be opened", "OK")
    End If
    Unload f
    If audio Then ExportAudio img.Cd
    Exit Sub
  End If
  Set m_Image = img
  m_Folder = 0
  ShowImage
  treFolders.SetRoot 0
  ShowFolder 0
  If m_Image.WarningCount > 0 Then
    Set f = New frmAsk
    f.AddLine "The files that could be read are shown. These problems were found:", COLOR_YELLOW
    f.AddLine ""
    For i = 1 To m_Image.Warnings.Count
      If i > 10 Then Exit For
      f.AddLine m_Image.Warnings(i)
    Next i
    If m_Image.WarningCount > 10 Then f.AddLine ("... and " & NumText(m_Image.WarningCount - 10) & " more"), COLOR_TEXT_DISABLED
    Call f.Ask(Me, "The image has problems", "OK")
    Unload f
  End If
End Sub

Private Sub cmdNew_Click()
  If m_Busy Then Exit Sub
  NewMenu False
  m_Menu.MenuAdd "Empty image" & vbTab & "  Ctrl+N", MENU_NEWEMPTY
  m_Menu.MenuAdd "From a folder...", MENU_NEWFROM
  m_Menu.MenuAddSeparator
  m_Menu.MenuAdd "Floppy disk, 1.44 MB", (MENU_NEWFLOPPY + 1440)
  m_Menu.MenuAdd "Floppy disk, 2.88 MB", (MENU_NEWFLOPPY + 2880)
  m_Menu.MenuAdd "Floppy disk, 1.2 MB", (MENU_NEWFLOPPY + 1200)
  m_Menu.MenuAdd "Floppy disk, 720 KB", (MENU_NEWFLOPPY + 720)
  m_Menu.MenuAdd "Floppy disk, 360 KB", (MENU_NEWFLOPPY + 360)
  m_Menu.MenuShow Me
End Sub

'An image that is in no file until it is saved.
Private Sub NewImage(ByVal Label As String, Optional ByVal FloppyKib As Long = 0)
  Dim img As IsoImage
  Set img = New IsoImage
  If FloppyKib > 0 Then img.MakeNewFloppy FloppyKib Else img.MakeNew Label
  Set m_Image = img
  m_Folder = 0
  ShowImage
  treFolders.SetRoot 0
  ShowFolder 0
  Status1.Text = "A new image. Add files and folders, then save it."
End Sub

Private Sub NewFloppy(ByVal Kib As Long)
  If m_Busy Then Exit Sub
  If MayDiscard() Then NewImage "", Kib
End Sub

Private Sub NewEmpty()
  If m_Busy Then Exit Sub
  If MayDiscard() Then NewImage NEW_LABEL
End Sub

'A new image with what is in a folder; its name becomes the label.
Private Sub NewFromFolder()
  Dim a(0 To 0) As String, s As String
  If m_Busy Then Exit Sub
  If Not MayDiscard() Then Exit Sub
  s = BrowseFolder(Me.hWnd, "Make an image of everything in this folder:")
  If Len(s) = 0 Then Exit Sub
  If Right$(s, 1) = "\" Then s = Left$(s, (Len(s) - 1))
  a(0) = (s & "\*")
  s = Mid$(s, (InStrRev(s, "\") + 1))
  If (Len(s) = 0) Or (InStr(s, ":") > 0) Then s = NEW_LABEL
  NewImage Left$(s, MAX_LABEL)
  AddPaths a, 1, 0
End Sub

'Asks when there are changes that are not saved. False: the image must stay open.
Private Function MayDiscard() As Boolean
  Dim f As frmAsk
  MayDiscard = True
  If m_Image Is Nothing Then Exit Function
  If Not (m_Outer Is Nothing) Then
    MayDiscard = LeaveBoot()
    If Not MayDiscard Then Exit Function
  End If
  If Not (m_Image.Unsaved Or HasBytes()) Then Exit Function
  Set f = New frmAsk
  f.AddLine m_Image.Title
  f.AddLine ("Changes: " & IIf(HasBytes(), BytesText(), m_Image.ChangesText) & "."), COLOR_YELLOW
  Select Case f.Ask(Me, "Save the changes?", "Save|Don't save|Cancel")
    Case 1
      Unload f
      MayDiscard = SaveImage(IIf(m_Image.Cd Is Nothing, m_Image.Path, ""))
      Exit Function
    Case 2
    Case Else
      MayDiscard = False
  End Select
  Unload f
End Function

Private Sub cmdSave_Click()
  If Not CanSave() Then Exit Sub
  If Not (m_Outer Is Nothing) Then
    Call PutBack
  ElseIf m_Image.Cd Is Nothing Then
    Call SaveImage(m_Image.Path)
  Else
    'The image of a CD is only read: its files and changes are saved as an ISO.
    Call SaveImage("")
  End If
End Sub

Private Sub cmdSaveAs_Click()
  Dim s As String
  If Not CanSave() Then Exit Sub
  If Not (m_Outer Is Nothing) Then
    Call LeaveBoot
    Exit Sub
  End If
  s = AskTarget()
  If Len(s) > 0 Then Call SaveImage(s)
End Sub

Private Function AskTarget() As String
  Dim s As String, i As Long
  s = m_Image.Path
  If m_Image.IsNew Then
    s = Trim$(m_Image.Label)
    For i = 1 To Len(s)
      If (InStr("\/:*?""<>|", Mid$(s, i, 1)) > 0) Or ((AscW(Mid$(s, i, 1)) >= 0) And (AscW(Mid$(s, i, 1)) < 32)) Then Mid$(s, i, 1) = "_"
    Next i
    If Len(s) = 0 Then s = NEW_LABEL
    s = (s & IIf(m_Image.IsFat, ".img", ".iso"))
  ElseIf Not (m_Image.Cd Is Nothing) Then
    If InStrRev(s, ".") > InStrRev(s, "\") Then s = Left$(s, (InStrRev(s, ".") - 1))
    s = (s & ".iso")
  End If
  If m_Image.IsFat Then
    AskTarget = BrowseSaveFile(Me.hWnd, "Save the image as", s, "Floppy images (*.img;*.ima)|*.img;*.ima", "img")
  Else
    AskTarget = BrowseSaveFile(Me.hWnd, "Save the image as", s)
  End If
End Function

'Saves to Target and opens what was saved. True when it is saved.
Private Function SaveImage(ByVal Target As String) As Boolean
  Dim f As frmSave, folder As String, again As Boolean, text As String
  If Len(Target) = 0 Then Target = AskTarget()
  If Len(Target) = 0 Then Exit Function
  folder = m_Image.NodePath(m_Folder)
  Do
    If Not (m_Image.Cd Is Nothing) Then
      If m_Image.Cd.Uses(Target) Then
        TellProblem Target, "This file is a part of the CD image that is open. ISOEditor saves CD images as ISO images: choose another name.", "The image was not saved"
        Exit Function
      End If
    End If
    m_Busy = True
    Set f = New frmSave
    If HasBytes() Then f.SaveTo Me, m_Image, Target, m_Reader Else f.SaveTo Me, m_Image, Target
    SaveImage = f.Saved
    again = f.WantsOther
    text = f.Result
    Unload f
    Set f = Nothing
    m_Busy = False
    If again Then
      Target = AskTarget()
      again = (Len(Target) > 0)
    End If
  Loop While again
  If SaveImage Then
    m_SectorsPath = Target
    ShowSaved Target, folder
  End If
  Status1.Text = text
End Function

'The saved image takes the place of the edited one: its files are no longer read from the disk, and there is nothing
'to undo. The same folder is shown again.
Private Sub ShowSaved(ByVal Path As String, ByVal Folder As String)
  Dim img As IsoImage, ok As Boolean, f As frmAsk, i As Long
  Screen.MousePointer = vbHourglass
  Set img = New IsoImage
  ok = img.OpenImage(Path)
  Screen.MousePointer = vbDefault
  If Not ok Then
    Set f = New frmAsk
    f.AddLine Path
    f.AddLine ""
    f.AddLine ("The image is saved, but could not be opened again: " & img.ErrText)
    Call f.Ask(Me, "The image could not be opened", "OK")
    Unload f
  End If
  If ok Then Set m_Image = img Else Set m_Image = Nothing
  m_Folder = 0
  If ok Then
    For i = 1 To (m_Image.NodeCount - 1)
      If m_Image.NodeKind(i) = nkFolder Then
        If StrComp(m_Image.NodePath(i), Folder, vbBinaryCompare) = 0 Then
          m_Folder = i
          Exit For
        End If
      End If
    Next i
  End If
  ShowImage
  If Not ok Then Exit Sub
  i = m_Folder
  treFolders.SetRoot 0
  If i > 0 Then SelectInTree i
  ShowFolder i
End Sub

'The Image panel, and what can be used now.
Private Sub ShowImage()
  Dim open2 As Boolean, medium As String, capacity As Currency, share As Double, color As Long, s As String
  Dim size As Currency, iso As Boolean, most As Long
  open2 = Not (m_Image Is Nothing)
  If open2 Then iso = Not m_Image.IsFat
  cmdExtract.Enabled = open2
  cmdAdd.Enabled = open2
  cmdNewFolder.Enabled = open2
  cmdSaveAs.Enabled = open2
  cmdCopyBoot.Enabled = iso
  cmdBoot(0).Enabled = iso
  cmdBoot(1).Enabled = iso
  cmdUefi.Enabled = iso
  cmdSave.Caption = IIf(m_Outer Is Nothing, "Save", "Put it back")
  cmdSaveAs.Caption = IIf(m_Outer Is Nothing, "Save as...", "Back to the ISO")
  ShowUnsaved
  barSize.Visible = open2
  If open2 Then
    lblFile.Caption = lblFile.FitText(Mid$(m_Image.Title, (InStrRev(m_Image.Title, "\") + 1)))
    m_LabelByCode = True
    most = IIf(iso, MAX_LABEL, FAT_LABEL_CHARS)
    If m_Image.FirstLabelLength > most Then most = m_Image.FirstLabelLength
    If Len(m_Image.Label) > most Then most = Len(m_Image.Label)
    txtLabel.MaxLength = most
    If txtLabel.Text <> m_Image.Label Then txtLabel.Text = m_Image.Label
    m_LabelByCode = False
    lblSystems.Caption = lblSystems.FitText(m_Image.SystemsText)
    lblCounts.Caption = (NumText(m_Image.FileCount) & IIf(m_Image.FileCount = 1, " file, ", " files, ") & NumText(m_Image.FolderCount) & IIf(m_Image.FolderCount = 1, " folder", " folders"))
    If Not (m_Image.Cd Is Nothing) Then
      If m_Image.Cd.AudioCount > 0 Then lblCounts.Caption = (lblCounts.Caption & ", " & CStr(m_Image.Cd.AudioCount) & IIf(m_Image.Cd.AudioCount = 1, " audio track", " audio tracks"))
    End If
    If iso Then
      size = m_Image.NewSize
      MediumFor size, medium, capacity
    Else
      size = m_Image.FatUsed
      capacity = m_Image.FatCapacity
      medium = IIf(size > capacity, "Too much for this disk", (SizeText(capacity - size) & " free"))
    End If
    share = (size / capacity)
    color = LoadColor(share)
    lblSize.Caption = (IIf((m_Image.Unsaved Or m_Image.IsNew), "About ", "") & SizeText(size) & " of " & SizeText(capacity))
    s = (Format$((Int(share * 1000) / 10), "0") & "%")
    lblShare.Caption = s
    lblShare.ForeColor = color
    lblMedium.Caption = medium
    barSize.SetShare share, color
    lblHint.Caption = IIf(m_Blocked, "Started as administrator: dragging is not available", "Drag files here to add them, or out to extract them")
    lstFiles.EmptyText = "This folder is empty."
  Else
    lblFile.Caption = ""
    lblHint.Caption = ""
    lstFiles.EmptyText = "Open an ISO, CD or floppy image, or make a new one."
  End If
  ShowBoot
  lblLabel.Visible = open2
  txtLabel.Visible = open2
  SyncSectors
  MoveObjects
End Sub

'The Boot panel: the first BIOS and the first UEFI entry of the boot catalog, and the partition tables.
Private Sub ShowBoot()
  Dim b As BOOT_SETUP, i As Long, open2 As Boolean, s As String
  open2 = Not (m_Image Is Nothing)
  For i = 0 To 7
    lblBoot(i).Caption = ""
  Next i
  linBoot.Visible = open2
  If Not open2 Then Exit Sub
  If m_Image.IsFat Then
    lblBoot(0).Caption = "Boot"
    If m_Outer Is Nothing Then
      lblBoot(1).Caption = "The boot sector stays as it is"
      lblBoot(1).ForeColor = COLOR_TEXT_DISABLED
    Else
      lblBoot(1).Caption = ("Inside the " & BootName(m_InnerWhich) & " boot image")
      lblBoot(1).ForeColor = COLOR_GREEN
    End If
    Exit Sub
  End If
  m_Image.GetBoot b
  lblBoot(0).Caption = "BIOS"
  lblBoot(3).Caption = "UEFI"
  lblBoot(6).Caption = "USB"
  ShowBootEntry b, PLATFORM_BIOS, 1
  ShowBootEntry b, PLATFORM_EFI, 4
  If b.HasMbr Then s = "MBR"
  If b.HasGpt Then s = (s & IIf(Len(s) > 0, " and ", "") & "GPT")
  If Len(s) = 0 Then
    lblBoot(7).Caption = "No partition table in this ISO"
    lblBoot(7).ForeColor = COLOR_TEXT_DISABLED
  Else
    lblBoot(7).Caption = (s & " partition table")
    lblBoot(7).ForeColor = COLOR_GREEN
  End If
End Sub

'--- Changing the boot setup (WORKPLAN T3.1) ---

Private Sub cmdBoot_Click(Index As Integer)
  Dim b As BOOT_SETUP
  If Not CanEdit() Then Exit Sub
  m_BootWhich = Index
  m_Image.GetBoot b
  NewMenu False
  m_Menu.MenuAdd "Copy from another ISO...", MENU_BOOTCOPY
  m_Menu.MenuAdd "Use a boot image file...", MENU_BOOTFILE
  If FindEntry(b, m_BootWhich) >= 0 Then
    m_Menu.MenuAddSeparator
    m_Menu.MenuAdd "Edit the files in it...", MENU_BOOTEDIT
    m_Menu.MenuAdd "Export...", MENU_BOOTEXPORT
    m_Menu.MenuAdd "Remove", MENU_BOOTREMOVE
  End If
  m_Menu.MenuShow Me
End Sub

'--- The files in a boot image (WORKPLAN T6.2) ---

'The window shows the boot image as it shows a floppy image. The ISO waits in m_Outer until the user goes back.
Private Sub EditBoot()
  Dim b() As Byte, r As String, img As IsoImage
  If Not CanEdit() Then Exit Sub
  r = ReadBootData(m_Image, m_BootWhich, b)
  If Len(r) = 0 Then
    Set img = New IsoImage
    If Not img.OpenBytes(b, (BootName(m_BootWhich) & " boot image")) Then r = img.ErrText
    If (Len(r) = 0) And (Not img.IsFat) Then r = "It is an ISO itself."
    If (Len(r) > 0) And (m_BootWhich = BOOT_BIOS) Then r = "This boot image has no files in it that ISOEditor can read. Most boot images for a BIOS are one program."
  End If
  If Len(r) > 0 Then
    TellProblem m_Image.Title, r, "The files cannot be shown"
    Exit Sub
  End If
  Set m_Outer = m_Image
  m_InnerWhich = m_BootWhich
  m_OuterFolder = m_Folder
  ShowOther img, 0
  Status1.Text = ("These are the files in the " & BootName(m_InnerWhich) & " boot image. ""Put it back"" puts the changed ones into the ISO.")
End Sub

'Another image in the window, with Folder open.
Private Sub ShowOther(Image As IsoImage, ByVal Folder As Long)
  Set m_Image = Image
  m_Folder = 0
  ShowImage
  treFolders.SetRoot 0
  If Folder > 0 Then SelectInTree Folder
  ShowFolder Folder
End Sub

'Back to the ISO; asks when the boot image has changes. False: the user stays in it.
Private Function LeaveBoot() As Boolean
  Dim f As frmAsk, k As Long, img As IsoImage
  If m_Image.Unsaved Or HasBytes() Then
    Set f = New frmAsk
    f.AddLine m_Image.Title
    f.AddLine ("Changes: " & IIf(HasBytes(), BytesText(), m_Image.ChangesText) & "."), COLOR_YELLOW
    k = f.Ask(Me, "Put the changed boot image into the ISO?", "Put it back|Drop the changes|Cancel")
    Unload f
    If k = 1 Then
      LeaveBoot = PutBack()
      Exit Function
    ElseIf k <> 2 Then
      Exit Function
    End If
  End If
  Set img = m_Outer
  Set m_Outer = Nothing
  ShowOther img, m_OuterFolder
  LeaveBoot = True
End Function

'The changed boot image becomes a change of the ISO. True when it is there.
Private Function PutBack() As Boolean
  Dim b() As Byte, r As String, s As BootSource, img As IsoImage, old As Currency, f As frmAsk, larger As Boolean, notes As Collection, i As Long
  Set notes = New Collection
  old = m_Image.Size
  Screen.MousePointer = vbHourglass
  If HasBytes() Then
    If Not m_Reader.ReadBytes(0, CLng(m_Image.Size), b) Then r = "The boot image can no longer be read."
  Else
    r = PlanSave(m_Image)
    Set notes = SaveNotes
    If Len(r) = 0 Then
      r = FatToBytes(b)
    ElseIf FatIsFull And (m_InnerWhich = BOOT_UEFI) Then
      r = FatEnlarge(m_Image, b)
      larger = (Len(r) = 0)
    End If
    EndSave
    m_Image.ReleaseSource
  End If
  Screen.MousePointer = vbDefault
  If Len(r) > 0 Then
    TellProblem m_Image.Title, r, "The boot image could not be put back"
    Exit Function
  End If
  If larger Then
    Set f = New frmAsk
    f.AddLine ("The files need more room than the boot image has (" & SizeText(old) & ").")
    f.AddLine ("It can be made anew with " & SizeText(UBound(b) + 1) & ". UEFI starts boot images of any size.")
    f.AddLine "Only its files, folders and label are kept: not its boot sector, and not the marks for system and read-only files."
    For i = 1 To notes.Count
      f.AddLine notes(i)
    Next i
    larger = (f.Ask(Me, "Make the boot image larger?", "Make it larger|Cancel") = 1)
    Unload f
    If Not larger Then Exit Function
  ElseIf notes.Count > 0 Then
    Set f = New frmAsk
    For i = 1 To notes.Count
      f.AddLine notes(i)
    Next i
    i = f.Ask(Me, "Put the changed boot image into the ISO?", "Put it back|Cancel")
    Unload f
    If i <> 1 Then Exit Function
  End If
  Set s = BootWithData(m_Outer, m_InnerWhich, b)
  Set img = m_Outer
  Set m_Outer = Nothing
  ShowOther img, m_OuterFolder
  ApplyBoot IIf(m_InnerWhich = BOOT_BIOS, s, Nothing), IIf(m_InnerWhich = BOOT_UEFI, s, Nothing), ("Change the files in the " & BootName(m_InnerWhich) & " boot image"), (BootName(m_InnerWhich) & " boot image changed. Save the ISO to keep it.")
  PutBack = True
End Function

Private Function BootName(ByVal Which As Long) As String
  BootName = PlatformName(BootPlatform(Which))
End Function

'A UEFI boot image made here (frmUefi.frm).
Private Sub cmdUefi_Click()
  Dim f As frmUefi, s As BootSource
  If Not CanEdit() Then Exit Sub
  Set f = New frmUefi
  Set s = f.SetUp(Me, m_Image)
  Unload f
  Status1.Text = ""
  If Not (s Is Nothing) Then ApplyBoot Nothing, s, "Set up UEFI", "UEFI boot set up."
End Sub

Private Sub cmdCopyBoot_Click()
  m_BootWhich = -1
  CopyBoot
End Sub

'Puts boot images into the image; Nothing leaves one as it is.
Private Sub ApplyBoot(Bios As BootSource, Uefi As BootSource, ByVal Text As String, ByVal Status As String)
  m_Image.BeginEdit Text
  If Not (Bios Is Nothing) Then m_Image.SetBoot BOOT_BIOS, Bios
  If Not (Uefi Is Nothing) Then m_Image.SetBoot BOOT_UEFI, Uefi
  Call m_Image.EndEdit
  ShowImage
  Status1.Text = Status
End Sub

Private Sub TellProblem(ByVal Path As String, ByVal Text As String, ByVal Heading As String)
  Dim f As frmAsk
  Set f = New frmAsk
  f.AddLine Path
  f.AddLine ""
  f.AddLine Text, COLOR_YELLOW
  Call f.Ask(Me, Heading, "OK")
  Unload f
End Sub

'From another ISO: the BIOS boot image, the UEFI one, or both (m_BootWhich = -1).
Private Sub CopyBoot()
  Dim path As String, img As IsoImage, s(0 To 1) As BootSource, r(0 To 1) As String, b As BOOT_SETUP, w As Long, f As frmAsk, k As Long, ok As Boolean
  If Not CanEdit() Then Exit Sub
  path = BrowseOpenFile(Me.hWnd, "Copy the boot setup from this ISO")
  If Len(path) = 0 Then Exit Sub
  Status1.Text = ("Reading " & path & "...")
  Screen.MousePointer = vbHourglass
  Set img = New IsoImage
  ok = img.OpenImage(path)
  If ok Then
    img.GetBoot b
    For w = BOOT_BIOS To BOOT_UEFI
      If FindEntry(b, w) >= 0 Then r(w) = BootFromImage(img, w, s(w))
    Next w
  End If
  Screen.MousePointer = vbDefault
  Status1.Text = ""
  If Not ok Then
    TellProblem path, img.ErrText, "The ISO could not be opened"
    Exit Sub
  End If
  If m_BootWhich >= 0 Then Set s(1 - m_BootWhich) = Nothing
  If (s(0) Is Nothing) And (s(1) Is Nothing) Then
    path = Mid$(path, (InStrRev(path, "\") + 1))
    If m_BootWhich < 0 Then
      TellProblem path, IIf(Len(r(0) & r(1)) > 0, Trim$(r(0) & " " & r(1)), "This ISO is not bootable: it has no boot images."), "Nothing to copy"
    Else
      TellProblem path, IIf(Len(r(m_BootWhich)) > 0, r(m_BootWhich), ("This ISO has no boot image for " & BootName(m_BootWhich) & ".")), "Nothing to copy"
    End If
    Exit Sub
  End If
  m_Image.GetBoot b
  Set f = New frmAsk
  For w = BOOT_BIOS To BOOT_UEFI
    If (m_BootWhich < 0) Or (m_BootWhich = w) Then
      If s(w) Is Nothing Then
        f.AddLine (BootName(w) & "  " & IIf(Len(r(w)) > 0, r(w), "Not in that ISO.")), COLOR_TEXT_DISABLED
      Else
        AddSourceLines f, s(w), w, b
      End If
      If (w = BOOT_BIOS) And (m_BootWhich < 0) Then f.AddLine ""
    End If
  Next w
  f.AddLine ""
  f.AddLine "Nothing is written until you save the ISO.", COLOR_TEXT_DISABLED
  path = ("Copy boot from " & ShortText(Mid$(path, (InStrRev(path, "\") + 1)), 40))
  If (s(0) Is Nothing) Or (s(1) Is Nothing) Then
    ok = (f.Ask(Me, path, "Copy|Cancel") = 1)
  Else
    k = f.Ask(Me, path, "Copy both|BIOS only|UEFI only|Cancel")
    ok = ((k >= 1) And (k <= 3))
    If k = 2 Then Set s(BOOT_UEFI) = Nothing
    If k = 3 Then Set s(BOOT_BIOS) = Nothing
  End If
  Unload f
  If Not ok Then Exit Sub
  ApplyBoot s(0), s(1), "Copy boot from another ISO", "Boot setup copied."
End Sub

'What a new boot image is, what it replaces and what it will not find.
Private Sub AddSourceLines(f As frmAsk, Source As BootSource, ByVal Which As Long, Old As BOOT_SETUP)
  Dim s As String
  s = (BootName(Which) & "  Boot image, " & SizeText(Source.Size))
  If Source.Media > 0 Then s = (s & IIf(Source.Media = 4, ", starts as a hard disk", ", starts as a floppy disk"))
  f.AddLine s
  If FindEntry(Old, Which) >= 0 Then f.AddLine ("      Replaces the one this ISO has."), COLOR_YELLOW
  s = MissingFiles(Source, Which, m_Image)
  If Len(s) > 0 Then f.AddLine ("      It also needs files that are not in this ISO: " & s & "."), COLOR_YELLOW
End Sub

Private Sub BootFile()
  Dim path As String, r As String, s As BootSource, b As BOOT_SETUP, f As frmAsk, ok As Boolean
  If Not CanEdit() Then Exit Sub
  path = BrowseOpenFile(Me.hWnd, ("Boot image for " & BootName(m_BootWhich)), "Boot images (*.bin;*.img;*.ima;*.com)|*.bin;*.img;*.ima;*.com")
  If Len(path) = 0 Then Exit Sub
  r = BootFromFile(path, m_BootWhich, s)
  If Len(r) > 0 Then
    TellProblem path, r, "This file cannot be used"
    Exit Sub
  End If
  m_Image.GetBoot b
  If (FindEntry(b, m_BootWhich) >= 0) Or (Len(MissingFiles(s, m_BootWhich, m_Image)) > 0) Then
    Set f = New frmAsk
    AddSourceLines f, s, m_BootWhich, b
    f.AddLine ""
    f.AddLine "Nothing is written until you save the ISO.", COLOR_TEXT_DISABLED
    ok = (f.Ask(Me, ("Use " & ShortText(s.Origin, 40)), "Use it|Cancel") = 1)
    Unload f
    If Not ok Then Exit Sub
  End If
  If m_BootWhich = BOOT_BIOS Then ApplyBoot s, Nothing, "Set the BIOS boot image", "BIOS boot image set." Else ApplyBoot Nothing, s, "Set the UEFI boot image", "UEFI boot image set."
End Sub

Private Sub ExportBoot()
  Dim b() As Byte, r As String, path As String, e As Long
  If Not CanEdit() Then Exit Sub
  r = ReadBootData(m_Image, m_BootWhich, b)
  If Len(r) = 0 Then
    path = BrowseSaveFile(Me.hWnd, ("Export the " & BootName(m_BootWhich) & " boot image"), IIf(m_BootWhich = BOOT_BIOS, "bios-boot.bin", "uefi-boot.img"), IIf(m_BootWhich = BOOT_BIOS, "Boot images (*.bin)|*.bin", "Boot images (*.img)|*.img"), IIf(m_BootWhich = BOOT_BIOS, "bin", "img"))
    If Len(path) = 0 Then Exit Sub
    e = WriteWhole(path, b)
    If e <> 0 Then r = ErrorText(e)
  End If
  If Len(r) > 0 Then
    TellProblem path, r, "The boot image was not exported"
  Else
    Status1.Text = ("Exported to " & path & ": " & SizeText(UBound(b) + 1) & ".")
  End If
End Sub

Private Sub RemoveBoot()
  Dim s As BootSource
  If Not CanEdit() Then Exit Sub
  Set s = New BootSource
  s.Removed = True
  If m_BootWhich = BOOT_BIOS Then
    ApplyBoot s, Nothing, "Remove BIOS boot", "BIOS boot removed. Ctrl+Z brings it back."
  Else
    ApplyBoot Nothing, s, "Remove UEFI boot", "UEFI boot removed. Ctrl+Z brings it back."
  End If
End Sub

'A size with as few digits as fit the narrow panel: "4 KiB", "1.4 MiB".
Private Function ShortSize(ByVal Bytes As Currency) As String
  If Bytes < 10240 Then
    ShortSize = IIf(Bytes < 1024, (CStr(Bytes) & " bytes"), (CStr(Int(Bytes / 1024)) & " KiB"))
  ElseIf Bytes < 1048576 Then
    ShortSize = (CStr(Int(Bytes / 1024)) & " KiB")
  Else
    ShortSize = (Replace$(Format$((Bytes / 1048576), "0.0"), ",", ".") & " MiB")
  End If
End Function

Private Sub ShowBootEntry(b As BOOT_SETUP, ByVal Platform As Long, ByVal First As Long)
  Dim i As Long, n As Long, k As Long, s As String, named As Boolean
  k = -1
  For i = 0 To (b.EntryCount - 1)
    If b.Entries(i).Platform = Platform Then
      n = (n + 1)
      If k < 0 Then k = i
    End If
  Next i
  If k < 0 Then
    lblBoot(First).Caption = "Not set up"
    lblBoot(First).ForeColor = COLOR_TEXT_DISABLED
    Exit Sub
  End If
  With b.Entries(k)
    If .Length = 0 Then
      lblBoot(First).Caption = "Damaged"
      lblBoot(First).ForeColor = COLOR_RED
      s = "outside the image"
    Else
      lblBoot(First).Caption = IIf(.Bootable, "Bootable", "Turned off")
      lblBoot(First).ForeColor = IIf(.Bootable, COLOR_GREEN, COLOR_YELLOW)
      If .Node >= 0 Then named = m_Image.IsAlive(.Node)
      If named Then s = m_Image.NodeName(.Node) Else s = "Boot image"
      If Not (.NewData Is Nothing) Then s = IIf(Len(.NewData.Origin) > 0, ("New, from " & .NewData.Origin), "Changed")
      s = (s & ", " & ShortSize(.Length))
    End If
    If n > 1 Then s = (s & ", 1 of " & CStr(n))
  End With
  lblBoot(First + 1).ForeColor = IIf(b.Entries(k).NewData Is Nothing, COLOR_TEXT_DISABLED, COLOR_GREEN)
  lblBoot(First + 1).Caption = lblBoot(First + 1).FitText(s)
End Sub

'--- Folders and files ---

'A folder in the list, sorted as the header says; nothing is selected.
Private Sub ShowFolder(ByVal Node As Long)
  Dim i As Long, n As Long, c As Long
  m_Folder = Node
  c = m_Image.FirstChild(Node)
  Do While c >= 0
    n = (n + 1)
    c = m_Image.NextSibling(c)
  Loop
  ReDim m_Rows(0 To n)
  c = m_Image.FirstChild(Node)
  For i = 0 To (n - 1)
    m_Rows(i) = c
    c = m_Image.NextSibling(c)
  Next i
  m_RowCount = n
  SortRows m_Rows, m_RowCount, m_SortColumn, m_SortAscending
  lstFiles.RowCount = 0
  lstFiles.RowCount = n
  lstFiles.TopRow = 0
  lstFiles.FocusRow = IIf(n > 0, 0, -1)
  ShowFolderName
  ShowSelection
End Sub

Private Sub ShowFolderName()
  Dim s As String
  If m_Folder = 0 Then s = RootName() Else s = m_Image.NodePath(m_Folder)
  If Len(s) > 56 Then s = ("..." & Right$(s, 53))
  fraFiles.Caption = s
End Sub

Private Function RootName() As String
  RootName = m_Image.Label
  If Len(RootName) = 0 Then RootName = "(no label)"
End Function

'Opens a folder in the tree too.
Private Sub GoToFolder(ByVal Node As Long)
  SelectInTree Node
  ShowFolder Node
End Sub

Private Sub SelectInTree(ByVal Node As Long)
  Dim a() As Long, n As Long, p As Long
  ReDim a(0 To 255)
  p = m_Image.NodeParent(Node)
  Do While p >= 0
    If n > UBound(a) Then ReDim Preserve a(0 To (n * 2))
    a(n) = p
    n = (n + 1)
    p = m_Image.NodeParent(p)
  Loop
  m_Selecting = True
  treFolders.SelectId Node, a, n
  m_Selecting = False
End Sub

Private Sub GoUp()
  Dim old As Long, i As Long
  If m_Image Is Nothing Then Exit Sub
  old = m_Folder
  If m_Image.NodeParent(old) < 0 Then Exit Sub
  GoToFolder m_Image.NodeParent(old)
  'The folder just left is selected.
  For i = 0 To (m_RowCount - 1)
    If m_Rows(i) = old Then
      lstFiles.Selected(i) = True
      lstFiles.FocusRow = i
      lstFiles.EnsureVisible i
      ShowSelection
      Exit For
    End If
  Next i
End Sub

'Sorts nodes for the list: folders first, then by the column; names decide between equal ones.
Private Sub SortRows(Rows() As Long, ByVal Count As Long, ByVal Column As Long, ByVal Ascending As Boolean)
  Dim i As Long, idx() As Long, tmp() As Long, copy() As Long, n As ISO_NODE
  If Count < 2 Then Exit Sub
  ReDim m_KeyName(0 To (Count - 1))
  ReDim m_KeyFolder(0 To (Count - 1))
  ReDim m_KeyValue(0 To (Count - 1))
  ReDim idx(0 To (Count - 1))
  ReDim tmp(0 To (Count - 1))
  copy = Rows
  For i = 0 To (Count - 1)
    idx(i) = i
    m_KeyName(i) = m_Image.NodeName(Rows(i))
    m_KeyFolder(i) = (m_Image.NodeKind(Rows(i)) = nkFolder)
    If Column = COL_SIZE Then
      If Not m_KeyFolder(i) Then m_KeyValue(i) = m_Image.NodeSize(Rows(i))
    ElseIf Column = COL_DATE Then
      m_Image.GetNode Rows(i), n
      If n.HasDate Then m_KeyValue(i) = n.Modified
    End If
  Next i
  MergeSort idx, tmp, 0, (Count - 1), Ascending
  For i = 0 To (Count - 1)
    Rows(i) = copy(idx(i))
  Next i
  Erase m_KeyName
  Erase m_KeyFolder
  Erase m_KeyValue
End Sub

Private Sub MergeSort(Idx() As Long, Tmp() As Long, ByVal First As Long, ByVal Last As Long, ByVal Ascending As Boolean)
  Dim m As Long, i As Long, j As Long, k As Long
  If First >= Last Then Exit Sub
  m = ((First + Last) \ 2)
  MergeSort Idx, Tmp, First, m, Ascending
  MergeSort Idx, Tmp, (m + 1), Last, Ascending
  i = First
  j = (m + 1)
  For k = First To Last
    If j > Last Then
      Tmp(k) = Idx(i)
      i = (i + 1)
    ElseIf i > m Then
      Tmp(k) = Idx(j)
      j = (j + 1)
    ElseIf CompareRows(Idx(i), Idx(j), Ascending) <= 0 Then
      Tmp(k) = Idx(i)
      i = (i + 1)
    Else
      Tmp(k) = Idx(j)
      j = (j + 1)
    End If
  Next k
  For k = First To Last
    Idx(k) = Tmp(k)
  Next k
End Sub

Private Function CompareRows(ByVal a As Long, ByVal b As Long, ByVal Ascending As Boolean) As Long
  If m_KeyFolder(a) <> m_KeyFolder(b) Then
    CompareRows = IIf(m_KeyFolder(a), -1, 1)
    Exit Function
  End If
  If m_KeyValue(a) < m_KeyValue(b) Then
    CompareRows = -1
  ElseIf m_KeyValue(a) > m_KeyValue(b) Then
    CompareRows = 1
  Else
    CompareRows = CompareNames(m_KeyName(a), m_KeyName(b))
  End If
  If Not Ascending Then CompareRows = -CompareRows
End Function

Private Sub treFolders_GetFolder(ByVal Id As Long, Text As String, HasChildren As Boolean, Marked As Boolean)
  Dim c As Long
  If Id = 0 Then Text = RootName() Else Text = m_Image.NodeName(Id)
  Marked = m_Image.IsMarked(Id)
  HasChildren = False
  c = m_Image.FirstChild(Id)
  Do While c >= 0
    If m_Image.NodeKind(c) = nkFolder Then
      HasChildren = True
      Exit Do
    End If
    c = m_Image.NextSibling(c)
  Loop
End Sub

Private Sub treFolders_GetChildren(ByVal Id As Long, Ids() As Long, Count As Long)
  Dim c As Long
  ReDim Ids(0 To 63)
  Count = 0
  c = m_Image.FirstChild(Id)
  Do While c >= 0
    If m_Image.NodeKind(c) = nkFolder Then
      If Count > UBound(Ids) Then ReDim Preserve Ids(0 To ((Count * 2) - 1))
      Ids(Count) = c
      Count = (Count + 1)
    End If
    c = m_Image.NextSibling(c)
  Loop
  SortRows Ids, Count, COL_NAME, True
End Sub

Private Sub treFolders_SelectionChanged()
  If m_Selecting Then Exit Sub
  ShowFolder treFolders.SelectedId
End Sub

Private Sub lstFiles_GetCell(ByVal Row As Long, ByVal Column As Long, Text As String, Icon As Long)
  Dim n As ISO_NODE
  If (m_Image Is Nothing) Or (Row >= m_RowCount) Then Exit Sub
  Select Case Column
    Case COL_NAME
      Text = m_Image.NodeName(m_Rows(Row))
    Case COL_SIZE
      Select Case m_Image.NodeKind(m_Rows(Row))
        Case nkFolder
          Text = "Folder"
        Case nkLink
          Text = "Link"
        Case nkSpecial
          Text = "Device"
        Case Else
          Text = SizeText(m_Image.NodeSize(m_Rows(Row)))
      End Select
    Case COL_DATE
      m_Image.GetNode m_Rows(Row), n
      If n.HasDate Then Text = LocalDateText(n.Modified)
    Case COL_STATE
      m_Image.GetNode m_Rows(Row), n
      If n.Incomplete Then Text = "Damaged" Else Text = m_Image.StateText(m_Rows(Row))
  End Select
End Sub

Private Sub lstFiles_CellColor(ByVal Row As Long, Color As Long)
  Dim n As ISO_NODE
  If (m_Image Is Nothing) Or (Row >= m_RowCount) Then Exit Sub
  m_Image.GetNode m_Rows(Row), n
  Color = IIf(n.Incomplete, COLOR_YELLOW, COLOR_GREEN)
End Sub

Private Sub lstFiles_ColumnClick(ByVal Column As Long)
  If (m_Image Is Nothing) Or (Column = COL_STATE) Then Exit Sub
  If Column = m_SortColumn Then m_SortAscending = (Not m_SortAscending) Else m_SortAscending = True
  m_SortColumn = Column
  lstFiles.SortColumn = Column
  lstFiles.SortAscending = m_SortAscending
  ShowFolder m_Folder
End Sub

Private Sub lstFiles_ColumnResized(ByVal Column As Long)
  m_NameWidthSet = True
End Sub

Private Sub lstFiles_SelectionChanged()
  ShowSelection
End Sub

Private Sub lstFiles_ItemDblClick(ByVal Row As Long)
  OpenRow Row
End Sub

Private Sub lstFiles_KeyDown(KeyCode As Integer, Shift As Integer)
  Select Case KeyCode
    Case vbKeyReturn
      OpenRow lstFiles.FocusRow
    Case vbKeyDelete
      cmdDelete_Click
    Case vbKeyF2
      cmdRename_Click
  End Select
End Sub

'In the tree: the shown folder itself.
Private Sub treFolders_KeyDown(KeyCode As Integer, Shift As Integer)
  If m_Folder = 0 Then Exit Sub
  If KeyCode = vbKeyDelete Then
    DeleteFolder
  ElseIf KeyCode = vbKeyF2 Then
    RenameOne m_Folder
  End If
End Sub

'A folder is opened; a file does nothing.
Private Sub OpenRow(ByVal Row As Long)
  If m_Busy Or (Row < 0) Or (Row >= m_RowCount) Then Exit Sub
  If m_Image.NodeKind(m_Rows(Row)) = nkFolder Then GoToFolder m_Rows(Row)
End Sub

'The status bar: what is selected, or what the folder holds.
Private Sub ShowSelection()
  Dim r As Long, n As Long, bytes As Currency, folders As Long, s As String
  If m_SectorView Then
    ShowSectorStatus
    Exit Sub
  End If
  If m_Image Is Nothing Then
    Status1.Text = "No image open."
    Exit Sub
  End If
  n = lstFiles.SelectedCount
  cmdRename.Enabled = (n = 1)
  cmdDelete.Enabled = (n > 0)
  If n = 1 Then
    r = lstFiles.NextSelected(-1)
    s = m_Image.NodeName(m_Rows(r))
    Select Case m_Image.NodeKind(m_Rows(r))
      Case nkFolder
      Case nkLink
        s = (s & " -> " & LinkTargetOf(m_Rows(r)))
      Case nkSpecial
        s = (s & ", a device")
      Case Else
        s = (s & ", " & SizeText(m_Image.NodeSize(m_Rows(r))))
        If m_Image.NodeSize(m_Rows(r)) >= 1024 Then s = (s & " (" & NumText(m_Image.NodeSize(m_Rows(r))) & " bytes)")
    End Select
    Status1.Text = s
    Exit Sub
  End If
  For r = 0 To (m_RowCount - 1)
    If (n = 0) Or lstFiles.Selected(r) Then
      If m_Image.NodeKind(m_Rows(r)) = nkFolder Then folders = (folders + 1) Else bytes = (bytes + m_Image.NodeSize(m_Rows(r)))
    End If
  Next r
  If n = 0 Then r = m_RowCount Else r = n
  s = ""
  If folders > 0 Then s = (NumText(folders) & IIf(folders = 1, " folder", " folders"))
  If (r - folders) > 0 Then s = (s & IIf(Len(s) > 0, ", ", "") & NumText(r - folders) & IIf((r - folders) = 1, " file, ", " files, ") & SizeText(bytes))
  If n > 0 Then s = ("Selected: " & s)
  If Len(s) = 0 Then s = "This folder is empty."
  Status1.Text = s
End Sub

Private Function LinkTargetOf(ByVal Node As Long) As String
  Dim n As ISO_NODE
  m_Image.GetNode Node, n
  LinkTargetOf = n.LinkTarget
End Function

'--- Extracting ---

'The selected files and folders; when nothing is selected, everything in the shown folder.
Private Function ChosenNodes(Nodes() As Long) As Long
  Dim r As Long, n As Long, all As Boolean
  ReDim Nodes(0 To m_RowCount)
  all = (lstFiles.SelectedCount = 0)
  For r = 0 To (m_RowCount - 1)
    If all Or lstFiles.Selected(r) Then
      Nodes(n) = m_Rows(r)
      n = (n + 1)
    End If
  Next r
  ChosenNodes = n
End Function

Private Sub cmdExtract_Click()
  If m_Busy Or (m_Image Is Nothing) Then Exit Sub
  If Not (m_Image.Cd Is Nothing) Then
    If m_Image.Cd.AudioCount > 0 Then
      NewMenu False
      m_Menu.MenuAdd "Files...", MENU_EXTRACT
      m_Menu.MenuAdd "Audio tracks...", MENU_AUDIO
      m_Menu.MenuShow Me
      Exit Sub
    End If
  End If
  ExtractChosen
End Sub

Private Sub ExportAudio(Cd As CdImage)
  Dim f As frmAudio, s As String
  Set f = New frmAudio
  s = f.ShowTracks(Me, Cd)
  Unload f
  If Len(s) > 0 Then Status1.Text = s
End Sub

Private Sub ExtractChosen()
  Dim nodes() As Long, n As Long, s As String
  n = ChosenNodes(nodes)
  If n = 0 Then
    Status1.Text = "This folder is empty: there is nothing to extract."
    Exit Sub
  End If
  If lstFiles.SelectedCount = 0 Then
    s = "Extract everything in this folder to:"
  ElseIf n = 1 Then
    s = ("Extract " & m_Image.NodeName(nodes(0)) & " to:")
  Else
    s = ("Extract the " & NumText(n) & " selected files and folders to:")
  End If
  ExtractNodes nodes, n, s
End Sub

Private Sub ExtractNodes(Nodes() As Long, ByVal Count As Long, ByVal Title As String)
  Dim target As String, f As frmExtract, s As String
  target = BrowseFolder(Me.hWnd, Title)
  If Len(target) = 0 Then Exit Sub
  Set f = New frmExtract
  s = f.Extract(Me, m_Image, Nodes, Count, target)
  Unload f
  Status1.Text = s
End Sub

Private Sub lstFiles_ItemDrag()
  Dim nodes() As Long, n As Long, plan As EXTRACT_PLAN, leftOut As Long, f As frmAsk, dropped As Boolean
  If m_Busy Or (m_Image Is Nothing) Then Exit Sub
  If m_Blocked Then
    Status1.Text = "Windows does not let a program started as administrator drag to Explorer. Use ""Extract...""."
    Exit Sub
  End If
  n = ChosenNodes(nodes)
  m_Busy = True
  Screen.MousePointer = vbHourglass
  BuildPlan m_Image, nodes, n, plan
  Screen.MousePointer = vbDefault
  If plan.Count = 0 Then
    Status1.Text = "Links cannot be extracted: they have no data of their own."
  ElseIf plan.Count > DRAG_MAX_ITEMS Then
    Status1.Text = ("These are " & NumText(plan.Count) & " files and folders, too many to drag. Use ""Extract..."".")
  Else
    dropped = DragOut(m_Image, plan, leftOut)
    If dropped And ((leftOut > 0) Or (plan.Links > 0)) Then
      Set f = New frmAsk
      If leftOut > 0 Then f.AddLine (NumText(leftOut) & " could not be dragged, because the path is too long. ""Extract..."" can write them.")
      If plan.Links > 0 Then f.AddLine IIf(plan.Links = 1, "1 link was left out: it has no data of its own.", (NumText(plan.Links) & " links were left out: they have no data of their own."))
      Call f.Ask(Me, "Not everything was dragged", "OK")
      Unload f
    End If
  End If
  m_Busy = False
End Sub

'--- Changing files (WORKPLAN T2.1) ---

'Can the image be changed now. Files dragged out are still read from it.
Private Function CanEdit() As Boolean
  If Not CanSave() Then Exit Function
  If HasBytes() Then
    Status1.Text = "Save the changed bytes first, or take them back: Sectors, Ctrl+Z."
    Exit Function
  End If
  CanEdit = True
End Function

'What is not saved yet, and whether Save has something to do.
Private Sub ShowUnsaved()
  Dim s As String
  cmdSave.Enabled = False
  Me.Caption = (GetApplicationName & IIf(m_Outer Is Nothing, "", " - boot image"))
  txtLabel.Enabled = (Not HasBytes())
  If Not (m_Image Is Nothing) Then
    cmdSave.Enabled = (m_Image.Unsaved Or m_Image.IsNew Or HasBytes())
    If HasBytes() Then s = BytesText() Else s = m_Image.ChangesText
    If Len(s) > 0 Then s = (UCase$(Left$(s, 1)) & Mid$(s, 2) & ". Not saved.")
    If (Len(s) = 0) And m_Image.IsNew Then s = "Not saved."
  End If
  Status1.RightText = s
End Sub

'Files and bytes are not changed at the same time: a save with changed files lays the whole image out anew, so the
'changed bytes would have no place in it.
Private Function HasBytes() As Boolean
  If (m_Image Is Nothing) Or (m_SectorsFor Is Nothing) Then Exit Function
  If m_SectorsFor Is m_Image Then HasBytes = (m_Reader.ChangedSectors > 0)
End Function

Private Function BytesText() As String
  BytesText = (NumText(m_Reader.ChangedBytes) & IIf(m_Reader.ChangedBytes = 1, " byte changed", " bytes changed"))
End Function

Private Function CanSave() As Boolean
  If m_Busy Or (m_Image Is Nothing) Then Exit Function
  If DragIsReading() Then
    Status1.Text = "Files dragged out of the image are still being copied. Try again when that is done."
    Exit Function
  End If
  CanSave = True
End Function

'Shows the image after a change: the folder that was shown (or the nearest one that is left), with Nodes selected.
Private Sub AfterEdit(Nodes() As Long, ByVal Count As Long)
  Dim p As Long, top As Long, focus As Long, i As Long, chosen() As Byte, first As Long
  p = m_Folder
  Do While Not m_Image.IsAlive(p)
    p = m_Image.NodeParent(p)
  Loop
  If p = treFolders.SelectedId Then
    top = lstFiles.TopRow
    focus = lstFiles.FocusRow
  End If
  treFolders.Rebuild
  SelectInTree p
  ShowFolder p
  lstFiles.TopRow = top
  first = -1
  If Count > 0 Then
    ReDim chosen(0 To (m_Image.NodeCount - 1))
    For i = 0 To (Count - 1)
      chosen(Nodes(i)) = 1
    Next i
    For i = (m_RowCount - 1) To 0 Step -1
      If chosen(m_Rows(i)) <> 0 Then
        lstFiles.Selected(i) = True
        first = i
      End If
    Next i
  End If
  If first >= 0 Then
    lstFiles.FocusRow = first
    lstFiles.EnsureVisible first
  ElseIf m_RowCount > 0 Then
    lstFiles.FocusRow = IIf(focus < m_RowCount, focus, (m_RowCount - 1))
  End If
  ShowImage
  ShowSelection
End Sub

Private Sub cmdAdd_Click()
  If Not CanEdit() Then Exit Sub
  NewMenu False
  m_Menu.MenuAdd "Files...", MENU_ADDFILES
  m_Menu.MenuAdd "Folder...", MENU_ADDFOLDER
  m_Menu.MenuShow Me
End Sub

Private Sub NewMenu(ByVal OnTree As Boolean)
  If m_Menu Is Nothing Then Set m_Menu = New frmMenu
  m_Menu.MenuClear
  m_Menu.KeepClickFrom = 0
  m_MenuOnTree = OnTree
End Sub

Private Sub lstFiles_ItemRightClick(ByVal Row As Long, ByVal ScreenX As Long, ByVal ScreenY As Long)
  Dim n As Long
  If m_Busy Or (m_Image Is Nothing) Then Exit Sub
  n = lstFiles.SelectedCount
  NewMenu False
  If (n = 1) And (Row >= 0) Then
    If m_Image.NodeKind(m_Rows(Row)) = nkFolder Then m_Menu.MenuAdd "Open", MENU_OPEN
  End If
  m_Menu.MenuAdd "Extract...", MENU_EXTRACT
  If (n = 1) And (Row >= 0) Then
    If m_Image.DataPos(m_Rows(Row)) >= 0 Then m_Menu.MenuAdd "Show sectors", MENU_SECTORS
  End If
  If n > 0 Then
    m_Menu.MenuAddSeparator
    If n = 1 Then m_Menu.MenuAdd "Rename" & vbTab & "  F2", MENU_RENAME
    m_Menu.MenuAdd "Delete" & vbTab & "  Del", MENU_DELETE
  End If
  AddCommonItems
End Sub

Private Sub treFolders_ItemRightClick(ByVal Id As Long, ByVal ScreenX As Long, ByVal ScreenY As Long)
  If m_Busy Or (m_Image Is Nothing) Then Exit Sub
  NewMenu True
  m_Menu.MenuAdd "Extract...", MENU_EXTRACT
  If m_Image.DataPos(m_Folder) >= 0 Then m_Menu.MenuAdd "Show sectors", MENU_SECTORS
  If m_Folder <> 0 Then
    m_Menu.MenuAddSeparator
    m_Menu.MenuAdd "Rename" & vbTab & "  F2", MENU_RENAME
    m_Menu.MenuAdd "Delete" & vbTab & "  Del", MENU_DELETE
  End If
  AddCommonItems
End Sub

Private Sub AddCommonItems()
  m_Menu.MenuAddSeparator
  m_Menu.MenuAdd "Add files...", MENU_ADDFILES
  m_Menu.MenuAdd "Add a folder...", MENU_ADDFOLDER
  m_Menu.MenuAdd "New folder...", MENU_NEWFOLDER
  If Len(m_Image.UndoText & m_Image.RedoText) > 0 Then m_Menu.MenuAddSeparator
  If Len(m_Image.UndoText) > 0 Then m_Menu.MenuAdd ("Undo: " & ShortText(m_Image.UndoText, 40)) & vbTab & "  Ctrl+Z", MENU_UNDO
  If Len(m_Image.RedoText) > 0 Then m_Menu.MenuAdd ("Redo: " & ShortText(m_Image.RedoText, 40)) & vbTab & "  Ctrl+Y", MENU_REDO
  m_Menu.MenuShow Me
End Sub

Private Function ShortText(ByVal Text As String, ByVal Length As Long) As String
  If Len(Text) > Length Then ShortText = (Left$(Text, (Length - 3)) & "...") Else ShortText = Text
End Function

Private Sub m_Menu_Chosen(ByVal Id As Long)
  Dim a() As Long
  If Id > MENU_NEWFLOPPY Then
    NewFloppy (Id - MENU_NEWFLOPPY)
    Exit Sub
  End If
  Select Case Id
    Case MENU_ADDFILES
      AddFiles
    Case MENU_ADDFOLDER
      AddFolder
    Case MENU_BOOTCOPY
      CopyBoot
    Case MENU_BOOTFILE
      BootFile
    Case MENU_AUDIO
      ExportAudio m_Image.Cd
    Case MENU_BOOTEDIT
      EditBoot
    Case MENU_BOOTEXPORT
      ExportBoot
    Case MENU_BOOTREMOVE
      RemoveBoot
    Case MENU_NEWEMPTY
      NewEmpty
    Case MENU_NEWFROM
      NewFromFolder
    Case MENU_NEWFOLDER
      cmdNewFolder_Click
    Case MENU_RENAME
      If m_MenuOnTree Then RenameOne m_Folder Else cmdRename_Click
    Case MENU_DELETE
      If m_MenuOnTree Then DeleteFolder Else cmdDelete_Click
    Case MENU_UNDO
      TakeBack False
    Case MENU_REDO
      TakeBack True
    Case MENU_OPEN
      OpenRow lstFiles.NextSelected(-1)
    Case MENU_COPYHEX
      CopyBytes True
    Case MENU_COPYTEXT
      CopyBytes False
    Case MENU_PASTE
      PasteBytes
    Case MENU_SECTORS
      If m_MenuOnTree Then ShowNodeSectors m_Folder Else ShowNodeSectors m_Rows(lstFiles.NextSelected(-1))
    Case MENU_EXTRACT
      If m_MenuOnTree And (m_Folder <> 0) Then
        ReDim a(0 To 0)
        a(0) = m_Folder
        ExtractNodes a, 1, ("Extract " & m_Image.NodeName(m_Folder) & " to:")
      Else
        If m_MenuOnTree Then lstFiles.ClearSelection
        ExtractChosen
      End If
  End Select
End Sub

Private Sub AddFiles()
  Dim a() As String, n As Long
  If Not CanEdit() Then Exit Sub
  n = BrowseOpenFiles(Me.hWnd, "Add files to the image", a)
  If n > 0 Then AddPaths a, n, m_Folder
End Sub

Private Sub AddFolder()
  Dim a(0 To 0) As String
  If Not CanEdit() Then Exit Sub
  a(0) = BrowseFolder(Me.hWnd, "Add this folder, with everything in it, to the image:")
  If Len(a(0)) > 0 Then AddPaths a, 1, m_Folder
End Sub

'Files and folders dropped on the window (modWindow): into the folder of the tree they were dropped on, else into the
'shown one. With no image open, one that is dropped is opened.
Friend Sub FilesDropped(Files() As String, ByVal Count As Long)
  Dim p As POINTAPI, target As Long
  Call GetCursorPos(p)
  'A question is on the screen.
  If m_Busy Or (IsWindowEnabled(Me.hWnd) = 0) Then Exit Sub
  Call SetForegroundWindow(Me.hWnd)
  If m_Image Is Nothing Then
    If Count = 1 Then OpenPath Files(0) Else Status1.Text = "Open an image or make a new one first."
    Exit Sub
  End If
  If Not CanEdit() Then Exit Sub
  target = m_Folder
  If WindowFromPoint(p.X, p.Y) = treFolders.hWnd Then
    If treFolders.IdAt(p.X, p.Y) >= 0 Then target = treFolders.IdAt(p.X, p.Y)
  End If
  AddPaths Files, Count, target
End Sub

Private Sub AddPaths(Paths() As String, ByVal Count As Long, ByVal Target As Long)
  Dim plan As ADD_PLAN, ok As Boolean, f As frmAsk, replace As Boolean, i As Long, n As Long, a() As Long, s As String
  m_Busy = True
  Screen.MousePointer = vbHourglass
  m_ScanTime = GetTickCount()
  Call GetAsyncKeyState(vbKeyEscape)   'an Escape from before does not count
  ok = ScanPaths(Paths, Count, plan)
  If ok Then MatchPlan m_Image, Target, plan
  Screen.MousePointer = vbDefault
  m_Busy = False
  If Not ok Then
    Status1.Text = "Stopped: nothing was added."
    Exit Sub
  End If
  If plan.Conflicts > 0 Then
    Set f = New frmAsk
    f.AddLine IIf(plan.Conflicts = 1, "1 file is", (NumText(plan.Conflicts) & " files are")) & " already in the image, in this folder or below it:"
    f.AddLine m_Image.NodePath(Target)
    i = f.Ask(Me, "Replace files?", "Replace|Skip|Cancel")
    Unload f
    If (i < 1) Or (i > 2) Then
      Status1.Text = "Nothing was added."
      Exit Sub
    End If
    replace = (i = 1)
  End If
  If Count = 1 Then s = Mid$(Paths(0), (InStrRev(Paths(0), "\") + 1))
  If s = "*" Then s = "the folder's files"
  If Len(s) = 0 Then s = IIf(Count = 1, Paths(0), (NumText(Count) & " files and folders"))
  m_Image.BeginEdit "Add " & s
  n = ApplyPlan(m_Image, Target, plan, replace)
  If m_Image.EndEdit() Then
    m_Folder = Target
    ReDim a(0 To plan.Count)
    Count = 0
    For i = 0 To (plan.Count - 1)
      If (plan.Items(i).Parent < 0) And (plan.Items(i).Node >= 0) Then
        a(Count) = plan.Items(i).Node
        Count = (Count + 1)
      End If
    Next i
    AfterEdit a, Count
    s = (IIf(n = 1, "1 file", (NumText(n) & " files")) & " added.")
    If n = 0 Then s = "Folders added, with no files in them."
  Else
    s = "Nothing was added."
  End If
  Status1.Text = s
  If (plan.ErrorCount = 0) And (plan.Links = 0) Then Exit Sub
  Set f = New frmAsk
  f.AddLine s
  If plan.ErrorCount > 0 Then
    f.AddLine ""
    f.AddLine (NumText(plan.ErrorCount) & " could not be added:"), COLOR_YELLOW
    For i = 1 To plan.Errors.Count
      f.AddLine plan.Errors(i)
    Next i
    If plan.ErrorCount > plan.Errors.Count Then f.AddLine ("... and " & NumText(plan.ErrorCount - plan.Errors.Count) & " more"), COLOR_TEXT_DISABLED
  End If
  If plan.Links > 0 Then
    f.AddLine ""
    f.AddLine IIf(plan.Links = 1, "1 link was left out: it leads to another place on the disk.", (NumText(plan.Links) & " links were left out: they lead to other places on the disk."))
  End If
  Call f.Ask(Me, "Not everything was added", "OK")
  Unload f
End Sub

'modAdd calls this for each folder it reads. Shows how far it is; False when the user has pressed Escape. Looking
'at the message queue keeps Windows from calling the window "not responding"; nothing is taken from it.
Friend Function ScanGoesOn(ByVal Count As Long) As Boolean
  Dim t As Long, m As SCAN_MSG
  ScanGoesOn = True
  t = GetTickCount()
  If (t >= m_ScanTime) And ((t - m_ScanTime) < 100) Then Exit Function
  m_ScanTime = t
  Call PeekMessageW(m, 0&, 0&, 0&, 0&)
  Status1.Text = ("Looking for files: " & NumText(Count) & " so far. Esc stops.")
  If GetForegroundWindow() = Me.hWnd Then
    If GetAsyncKeyState(vbKeyEscape) <> 0 Then ScanGoesOn = False
  End If
End Function

'Why a file or folder cannot have this name in that folder, or "". Self: the one that is renamed.
Private Function NameError(ByVal Name As String, ByVal Folder As Long, ByVal Self As Long) As String
  Dim c As Long, k As String
  If Len(Name) = 0 Then
    NameError = "A name is needed."
  ElseIf Len(Name) > 255 Then
    NameError = "The name is too long: 255 characters is the most."
  ElseIf SafeFileName(Name) <> Name Then
    NameError = "Windows could not read this name. Not allowed: \ / : * ? "" < > |, a dot or a space at the end, and names of devices such as CON."
  Else
    k = NameKey(Name)
    c = m_Image.FirstChild(Folder)
    Do While c >= 0
      If c <> Self Then
        If Len(m_Image.NodeName(c)) = Len(Name) Then
          If NameKey(m_Image.NodeName(c)) = k Then
            NameError = "There is already a file or folder of this name."
            Exit Function
          End If
        End If
      End If
      c = m_Image.NextSibling(c)
    Loop
  End If
End Function

'Asks for a name until it can be used. "" when cancelled.
Private Function AskName(ByVal Heading As String, ByVal Button As String, ByVal Name As String, ByVal Folder As Long, ByVal Self As Long) As String
  Dim f As frmAsk, e As String, old As String
  old = Name
  Do
    Set f = New frmAsk
    f.AddLine IIf(Self >= 0, "New name for " & old & ":", "Name:")
    If Len(e) > 0 Then f.AddLine e, COLOR_YELLOW
    f.InputText = Name
    If f.Ask(Me, Heading, Button & "|Cancel", True) <> 1 Then
      Unload f
      Exit Function
    End If
    Name = Trim$(f.InputText)
    Unload f
    e = NameError(Name, Folder, Self)
  Loop While Len(e) > 0
  AskName = Name
End Function

Private Sub cmdNewFolder_Click()
  Dim s As String, n As ISO_NODE, a(0 To 0) As Long
  If Not CanEdit() Then Exit Sub
  s = AskName("New folder", "Create", "New folder", m_Folder, -1)
  If Len(s) = 0 Then Exit Sub
  n.Name = s
  n.Kind = nkFolder
  n.Parent = m_Folder
  n.HasDate = True
  n.Modified = UtcNow()
  m_Image.BeginEdit "New folder " & s
  a(0) = m_Image.AddNew(n, False)
  Call m_Image.EndEdit
  AfterEdit a, 1
End Sub

Private Sub cmdRename_Click()
  If lstFiles.SelectedCount = 1 Then RenameOne m_Rows(lstFiles.NextSelected(-1))
End Sub

Private Sub RenameOne(ByVal Node As Long)
  Dim s As String, old As String, a(0 To 0) As Long
  If Not CanEdit() Then Exit Sub
  old = m_Image.NodeName(Node)
  s = AskName("New name", "Rename", old, m_Image.NodeParent(Node), Node)
  If (Len(s) = 0) Or (s = old) Then Exit Sub
  m_Image.BeginEdit "Rename " & old
  m_Image.RenameNode Node, s
  Call m_Image.EndEdit
  a(0) = Node
  AfterEdit a, 1
End Sub

Private Sub cmdDelete_Click()
  Dim a() As Long, n As Long
  If lstFiles.SelectedCount = 0 Then Exit Sub
  If Not CanEdit() Then Exit Sub
  n = ChosenNodes(a)
  DeleteNodes a, n
End Sub

'The shown folder itself.
Private Sub DeleteFolder()
  Dim a(0 To 0) As Long
  If (m_Folder = 0) Or (Not CanEdit()) Then Exit Sub
  a(0) = m_Folder
  DeleteNodes a, 1
End Sub

'No question: undo brings everything back, and the file on the disk changes only when it is saved.
Private Sub DeleteNodes(Nodes() As Long, ByVal Count As Long)
  Dim i As Long, s As String
  If Count = 1 Then s = m_Image.NodeName(Nodes(0)) Else s = (NumText(Count) & " files and folders")
  m_Image.BeginEdit "Delete " & s
  For i = 0 To (Count - 1)
    m_Image.RemoveNode Nodes(i)
  Next i
  Call m_Image.EndEdit
  AfterEdit Nodes, 0
  Status1.Text = ("Deleted: " & s & ". Ctrl+Z brings it back.")
End Sub

'Undo and redo. The folder where the change is, is shown.
Private Sub TakeBack(ByVal Again As Boolean)
  Dim s As String, ok As Boolean, a(0 To 0) As Long, n As Long
  If TakeBytesBack(Again) Then Exit Sub
  If Not CanEdit() Then Exit Sub
  If Again Then
    s = ("Done again: " & m_Image.RedoText)
    ok = m_Image.RedoEdit()
  Else
    s = ("Undone: " & m_Image.UndoText)
    ok = m_Image.UndoEdit()
  End If
  If Not ok Then
    Status1.Text = IIf(Again, "There is nothing to do again.", "There is nothing to undo.")
    Exit Sub
  End If
  a(0) = m_Image.ChangedNode(Again)
  If a(0) > 0 Then
    m_Folder = m_Image.NodeParent(a(0))
    If m_Image.IsAlive(a(0)) Then n = 1
  End If
  AfterEdit a, n
  Status1.Text = s
End Sub

Private Sub txtLabel_Change()
  If m_LabelByCode Or (m_Image Is Nothing) Then Exit Sub
  m_Image.SetLabel txtLabel.Text
  treFolders.Rebuild
  ShowFolderName
  ShowImage
End Sub

Private Sub txtLabel_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode <> vbKeyReturn Then Exit Sub
  KeyCode = 0
  On Error Resume Next
  lstFiles.SetFocus
  On Error GoTo 0
End Sub

'--- The Sectors view (WORKPLAN T4.1) ---

Private Sub optFiles_Click()
  ShowView False
End Sub

Private Sub optSectors_Click()
  ShowView True
End Sub

'Shows the files or the sectors; the right column stays.
Private Sub ShowView(ByVal Sectors As Boolean)
  If Sectors = m_SectorView Then Exit Sub
  m_CancelFind = True
  m_SectorView = Sectors
  If Sectors Then
    SyncSectors
  ElseIf Not (m_Find Is Nothing) Then
    m_Find.Hide
  End If
  fraFolders.Visible = (Not Sectors)
  fraFiles.Visible = (Not Sectors)
  fraHex.Visible = Sectors
  fraStruct.Visible = Sectors
  fraGoto.Visible = Sectors
  ShowSelection
  If Sectors Then FocusHex
End Sub

Private Sub FocusHex()
  On Error Resume Next
  If hexMain.HasSource Then hexMain.SetFocus
  On Error GoTo 0
End Sub

'Gives the view the image that is open now. An image that is not shown any more is let go: it keeps its file open.
Private Sub SyncSectors()
  Dim pos As Currency
  If m_SectorsFor Is m_Image Then
    If m_SectorView Then ShowSectorState
    Exit Sub
  End If
  pos = FirstPlace()
  If Not ((m_SectorsFor Is Nothing) Or (m_Image Is Nothing)) Then
    'The same file, saved: the view stays where it is.
    If (Len(m_SectorsPath) > 0) And (StrComp(m_SectorsPath, m_Image.Path, vbTextCompare) = 0) Then pos = hexMain.CursorPos
  End If
  m_SectorsPath = ""
  If m_SectorView Then Set m_SectorsFor = m_Image Else Set m_SectorsFor = Nothing
  If Not (m_SectorsFor Is Nothing) Then m_SectorsPath = m_SectorsFor.Path
  m_Reader.SetImage m_SectorsFor
  StructLoad m_SectorsFor, m_Reader
  m_StructKey = ""
  m_LastFound = -1
  hexMain.SetSource m_Reader
  If hexMain.HasSource Then hexMain.ShowAt pos, (Int(pos / m_Reader.SectorSize) * m_Reader.SectorSize)
  If m_SectorView Then ShowSectorState
End Sub

'An ISO's volume descriptors, or the boot sector of a floppy disk.
Private Function FirstPlace() As Currency
  FirstPlace = (16@ * ISO_SECTOR)
  If Not (m_Image Is Nothing) Then
    If m_Image.IsFat Then FirstPlace = 0
  End If
End Function

'What can be used, and why nothing is shown.
Private Sub ShowSectorState()
  Dim b As BOOT_SETUP, has As Boolean, fat As Boolean
  has = hexMain.HasSource
  If Not (m_Image Is Nothing) Then fat = m_Image.IsFat
  cmdToVolume.Caption = IIf(fat, "Boot sector", "Volume descriptors")
  cmdToCatalog.Caption = IIf(fat, "File table (FAT)", "Boot catalog")
  cmdToBios.Caption = IIf(fat, "Main folder", "BIOS boot image")
  cmdToUefi.Caption = IIf(fat, "First cluster", "UEFI boot image")
  hexMain.Visible = has
  lblHex.Visible = (Not has)
  If m_Image Is Nothing Then
    lblHex.Caption = "Open an image to see its sectors."
  Else
    lblHex.Caption = "The new image has no sectors yet. Save it first."
    m_Image.GetFileBoot b
    'Files were changed: what was done to bytes before that cannot be done again.
    If m_Image.Unsaved Then m_Reader.DropChanges
    hexMain.Editable = (has And Not m_Image.Unsaved)
  End If
  chkFix.Visible = has
  txtGoto.Enabled = has
  cmdGo.Enabled = has
  cmdPrev.Enabled = has
  cmdNext.Enabled = has
  cmdFind.Enabled = has
  cmdToVolume.Enabled = has
  If has And fat Then
    cmdToCatalog.Enabled = True
    cmdToBios.Enabled = True
    cmdToUefi.Enabled = True
  ElseIf has Then
    cmdToCatalog.Enabled = (b.CatalogSector >= 0)
    cmdToBios.Enabled = (FindEntry(b, BOOT_BIOS) >= 0)
    cmdToUefi.Enabled = (FindEntry(b, BOOT_UEFI) >= 0)
  Else
    cmdToCatalog.Enabled = False
    cmdToBios.Enabled = False
    cmdToUefi.Enabled = False
    fraHex.Caption = "Sectors"
    fraStruct.Caption = "Structure"
    structMain.Clear
  End If
End Sub

Private Sub ShowSectorStatus()
  If hexMain.HasSource Then
    Status1.Text = ("Sector " & NumText(hexMain.CursorSector) & "  Offset 0x" & HexText(hexMain.CursorPos) & "  " & PanelInfo.Title & m_ByteNote)
    m_ByteNote = ""
  ElseIf m_Image Is Nothing Then
    Status1.Text = "No image open."
  Else
    Status1.Text = ""
  End If
End Sub

Private Sub hexMain_CursorMoved()
  Dim info As STRUCT_INFO, key As String, i As Long
  If Not hexMain.HasSource Then Exit Sub
  fraHex.Caption = ("Sector " & NumText(hexMain.CursorSector) & " of " & NumText(m_Reader.SectorCount))
  Call DescribeAt(hexMain.CursorPos, info)
  'In a file's data the place in the file changes with every byte.
  key = (info.Title & "|" & info.Where & "|" & CStr(info.Start))
  If (key <> m_StructKey) Or (info.Title = "File data") Then
    PanelInfo = info
    structMain.ShowInfo
    i = (fraStruct.Width \ (9 * Screen.TwipsPerPixelX))
    fraStruct.Caption = ShortText(("Structure: " & info.Title), IIf(i < 24, 24, i))
    m_StructKey = key
  End If
  i = StructFieldAt(PanelInfo, hexMain.CursorPos)
  structMain.Current = i
  If i >= 0 Then hexMain.SetField PanelInfo.Fields(i).Pos, PanelInfo.Fields(i).Length Else hexMain.SetField 0, 0
  If m_SectorView Then ShowSectorStatus
End Sub

'A byte was typed. The view moves the cursor after this, and the status bar shows the note with the new place.
Private Sub hexMain_Changed(ByVal Pos As Currency, ByVal Length As Long)
  Dim s As String
  If chkFix.Value = vbChecked Then s = FixBytes(m_Reader, Pos, Length)
  If Len(s) > 0 Then
    m_ByteNote = ("  Also updated: " & s)
    hexMain.Reload
  End If
  BytesChanged
End Sub

'The panels after a change of bytes.
Private Sub BytesChanged()
  m_StructKey = ""
  m_LastFound = -1
  ShowUnsaved
End Sub

Private Sub hexMain_EditMessage(ByVal Text As String)
  If Not hexMain.Editable Then Text = "Files were changed. Save them first: then bytes can be changed too."
  Status1.Text = Text
End Sub

'Keys typed in the bytes.
Private Sub Form_KeyPress(KeyAscii As Integer)
  If (Not m_SectorView) Or m_Busy Then Exit Sub
  If Not HexHasFocus() Then Exit Sub
  If hexMain.TypeChar(KeyAscii) Then KeyAscii = 0
End Sub

Private Function HexHasFocus() As Boolean
  On Error Resume Next
  HexHasFocus = (Me.ActiveControl.Name = "hexMain")
  On Error GoTo 0
End Function

'Ctrl+Z and Ctrl+Y in the Sectors view. False when no change of bytes is there to be taken back or done again.
Private Function TakeBytesBack(ByVal Again As Boolean) As Boolean
  Dim p As Currency, n As Long, s As String, ok As Boolean
  If (Not m_SectorView) Or m_Busy Or (Not hexMain.HasSource) Then Exit Function
  If Again Then
    If Not m_Reader.CanRedo Then Exit Function
    ok = m_Reader.RedoStep(p, n, s)
  Else
    If Not m_Reader.CanUndo Then Exit Function
    ok = m_Reader.UndoStep(p, n, s)
  End If
  TakeBytesBack = True
  hexMain.Reload
  BytesChanged
  If ok Then
    hexMain.MoveTo p
    s = (IIf(Again, "Done again: ", "Undone: ") & NumText(n) & IIf(n = 1, " byte", " bytes") & " at offset 0x" & HexText(p) & ".")
  End If
  Status1.Text = s
End Function

'Ctrl+C copies what the part the cursor is in shows: hex digits, or text.
Private Sub hexMain_KeyDown(KeyCode As Integer, Shift As Integer)
  If (KeyCode = vbKeyC) And (Shift = vbCtrlMask) Then
    KeyCode = 0
    CopyBytes (Not hexMain.InText)
  ElseIf (KeyCode = vbKeyV) And (Shift = vbCtrlMask) Then
    KeyCode = 0
    PasteBytes
  End If
End Sub

Private Sub hexMain_ContextMenu()
  If m_Busy Or (Not hexMain.HasSource) Then Exit Sub
  NewMenu False
  m_Menu.MenuAdd "Copy as hex", MENU_COPYHEX
  m_Menu.MenuAdd "Copy as text", MENU_COPYTEXT
  If hexMain.Editable Then
    m_Menu.MenuAdd IIf(hexMain.InText, "Paste text", "Paste hex") & vbTab & "  Ctrl+V", MENU_PASTE
    If m_Reader.CanUndo Or m_Reader.CanRedo Then m_Menu.MenuAddSeparator
    If m_Reader.CanUndo Then m_Menu.MenuAdd "Undo" & vbTab & "  Ctrl+Z", MENU_UNDO
    If m_Reader.CanRedo Then m_Menu.MenuAdd "Redo" & vbTab & "  Ctrl+Y", MENU_REDO
  End If
  m_Menu.MenuShow Me
End Sub

'The selection to the clipboard. Hex: 16 bytes on a line. Text: one character per byte, a dot for what is none.
Private Sub CopyBytes(ByVal AsHex As Boolean)
  Dim b() As Byte, n As Long, i As Long, s As String
  If m_Busy Or (Not hexMain.HasSource) Then Exit Sub
  If hexMain.SelLength > COPY_MAX_BYTES Then
    Status1.Text = "At most 1 MiB is copied at once."
    Exit Sub
  End If
  n = CLng(hexMain.SelLength)
  If Not m_Reader.ReadBytes(hexMain.SelStart, n, b) Then
    Status1.Text = "Nothing was copied: the bytes cannot be read."
    Exit Sub
  End If
  If AsHex Then
    s = String$((n * 3), " ")
    For i = 0 To (n - 1)
      Mid$(s, ((i * 3) + 1), 2) = Right$(("0" & Hex$(b(i))), 2)
      If ((i Mod 16) = 15) And (i < (n - 1)) Then Mid$(s, ((i * 3) + 3), 1) = vbLf
    Next i
    s = Replace$(Left$(s, (Len(s) - 1)), vbLf, vbCrLf)
  Else
    For i = 0 To (n - 1)
      If (b(i) < 32) Or ((b(i) > 126) And (b(i) < 160)) Then b(i) = 46
    Next i
    s = StrConv(b, vbUnicode)
  End If
  On Error GoTo Failed
  Clipboard.Clear
  Clipboard.SetText s
  Status1.Text = ("Copied " & NumText(n) & IIf(n = 1, " byte", " bytes") & IIf(AsHex, " as hex.", " as text."))
  Exit Sub
Failed:
  Status1.Text = "The clipboard is in use by another program. Try again."
End Sub

'Puts the clipboard's bytes over those from the cursor on; nothing is moved.
Private Sub PasteBytes()
  Dim s As String, b() As Byte, i As Long, d As Long, n As Long, st As Currency
  If m_Busy Or (Not hexMain.HasSource) Then Exit Sub
  If Not hexMain.Editable Then
    hexMain_EditMessage ""
    Exit Sub
  End If
  On Error GoTo Failed
  s = Clipboard.GetText()
  On Error GoTo 0
  If Not hexMain.InText Then
    s = UCase$(Replace$(Replace$(Replace$(Replace$(s, " ", ""), vbTab, ""), vbCr, ""), vbLf, ""))
    For i = 1 To Len(s)
      If InStr("0123456789ABCDEF", Mid$(s, i, 1)) = 0 Then Exit For
    Next i
    If (Len(s) = 0) Or (i <= Len(s)) Or ((Len(s) Mod 2) <> 0) Then
      Status1.Text = "The clipboard holds no bytes in hex. To paste text, click in the text at the right first."
      Exit Sub
    End If
    n = (Len(s) \ 2)
  Else
    n = Len(s)
  End If
  If n = 0 Then
    Status1.Text = "The clipboard holds no text."
    Exit Sub
  ElseIf n > COPY_MAX_BYTES Then
    Status1.Text = "At most 1 MiB is pasted at once."
    Exit Sub
  End If
  If hexMain.InText Then
    b = StrConv(s, vbFromUnicode)
  Else
    ReDim b(0 To (n - 1))
    For i = 0 To (n - 1)
      d = (InStr("0123456789ABCDEF", Mid$(s, ((i * 2) + 1), 1)) - 1)
      b(i) = ((d * 16) + (InStr("0123456789ABCDEF", Mid$(s, ((i * 2) + 2), 1)) - 1))
    Next i
  End If
  n = (UBound(b) + 1)
  st = hexMain.SelStart
  If Not m_Reader.ChangeBytes(st, b, s) Then
    Status1.Text = s
    Exit Sub
  End If
  s = ""
  If chkFix.Value = vbChecked Then s = FixBytes(m_Reader, st, n)
  hexMain.Reload
  BytesChanged
  hexMain.MoveTo st
  If n > 1 Then hexMain.MoveTo ((st + n) - 1), True
  Status1.Text = ("Pasted " & NumText(n) & IIf(n = 1, " byte.", " bytes.") & IIf(Len(s) > 0, ("  Also updated: " & s), ""))
  Exit Sub
Failed:
  Status1.Text = "The clipboard is in use by another program. Try again."
End Sub

'The line before each sector: what is in it.
Private Sub hexMain_GetSectorLabel(ByVal Sector As Currency, Text As String)
  Dim p As STRUCT_PLACE
  StructAt (Sector * m_Reader.SectorSize), p
  If Len(p.Name) > 0 Then Text = (Text & " " & Chr$(183) & " " & ShortText(p.Name, 48))
End Sub

Private Sub structMain_FieldClick(ByVal Index As Long)
  If (Index < 0) Or (Index >= PanelInfo.FieldCount) Then Exit Sub
  If PanelInfo.Fields(Index).Pos < 0 Then Exit Sub
  hexMain.MoveTo PanelInfo.Fields(Index).Pos
  FocusHex
End Sub

'A field that says where something is: goes there.
Private Sub structMain_FieldDblClick(ByVal Index As Long)
  If (Index < 0) Or (Index >= PanelInfo.FieldCount) Then Exit Sub
  If PanelInfo.Fields(Index).JumpPos < 0 Then structMain_FieldClick Index Else GoToByte PanelInfo.Fields(Index).JumpPos
End Sub

'Puts the cursor on a byte, with its sector at the top.
Private Sub GoToByte(ByVal Pos As Currency)
  hexMain.ShowAt Pos, (Int(Pos / m_Reader.SectorSize) * m_Reader.SectorSize)
  FocusHex
End Sub

'From the list or the tree: where a file's data starts in the image.
Private Sub ShowNodeSectors(ByVal Node As Long)
  Dim p As Currency
  p = m_Image.DataPos(Node)
  If p < 0 Then Exit Sub
  optSectors.Value = True
  ShowView True
  GoToByte p
End Sub

Private Sub cmdGo_Click()
  Dim v As Currency
  If Not hexMain.HasSource Then Exit Sub
  If Not ParseNumber(txtGoto.Text, v) Then
    Status1.Text = "Type the number of a sector, as 22 or in hex as 0x16."
  ElseIf v >= m_Reader.SectorCount Then
    Status1.Text = ("The last sector is " & NumText(m_Reader.SectorCount - 1) & ".")
  Else
    GoToByte (v * m_Reader.SectorSize)
  End If
End Sub

Private Sub txtGoto_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode <> vbKeyReturn Then Exit Sub
  KeyCode = 0
  cmdGo_Click
End Sub

Private Sub cmdPrev_Click()
  StepSector -1
End Sub

Private Sub cmdNext_Click()
  StepSector 1
End Sub

'The same byte of the sector before or after.
Private Sub StepSector(ByVal Direction As Long)
  Dim s As Currency
  s = (hexMain.CursorSector + Direction)
  If s < 0 Then
    Status1.Text = "This is the first sector."
  ElseIf s >= m_Reader.SectorCount Then
    Status1.Text = "This is the last sector."
  Else
    hexMain.ShowAt (hexMain.CursorPos + (Direction * m_Reader.SectorSize)), (s * m_Reader.SectorSize)
  End If
End Sub

Private Sub cmdToVolume_Click()
  GoToByte FirstPlace()
End Sub

Private Sub cmdToCatalog_Click()
  Dim b As BOOT_SETUP, v As FAT_VOLUME
  If m_Image.IsFat Then
    m_Image.GetFat v
    GoToByte (CCur(v.Reserved) * v.SectorBytes)
    Exit Sub
  End If
  m_Image.GetFileBoot b
  If b.CatalogSector < m_Reader.SectorCount Then GoToByte (b.CatalogSector * ISO_SECTOR)
End Sub

Private Sub cmdToBios_Click()
  GoToBoot BOOT_BIOS
End Sub

Private Sub cmdToUefi_Click()
  GoToBoot BOOT_UEFI
End Sub

Private Sub GoToBoot(ByVal Which As Long)
  Dim b As BOOT_SETUP, i As Long, v As FAT_VOLUME
  If m_Image.IsFat Then
    m_Image.GetFat v
    GoToByte IIf(Which = BOOT_BIOS, v.RootPos, v.DataPos)
    Exit Sub
  End If
  m_Image.GetFileBoot b
  i = FindEntry(b, Which)
  If i < 0 Then Exit Sub
  If b.Entries(i).Sector < m_Reader.SectorCount Then
    GoToByte (b.Entries(i).Sector * ISO_SECTOR)
  Else
    Status1.Text = "That boot image lies past the end of the image."
  End If
End Sub

'"22", "2 048", "0x16" or "16h" (../DiskEditor/frmMain.frm).
Private Function ParseNumber(ByVal Text As String, Value As Currency) As Boolean
  Dim i As Long, d As Long, v As Currency, nBase As Long, maxLen As Long
  Text = Replace$(Replace$(Replace$(Trim$(Text), " ", ""), ",", ""), ChrW$(160), "")
  nBase = 10
  maxLen = 14
  If LCase$(Left$(Text, 2)) = "0x" Then
    nBase = 16
    Text = Mid$(Text, 3)
  ElseIf LCase$(Right$(Text, 1)) = "h" Then
    nBase = 16
    Text = Left$(Text, (Len(Text) - 1))
  End If
  If nBase = 16 Then maxLen = 11
  If (Len(Text) = 0) Or (Len(Text) > maxLen) Then Exit Function
  For i = 1 To Len(Text)
    d = (InStr("0123456789ABCDEF", UCase$(Mid$(Text, i, 1))) - 1)
    If (d < 0) Or (d >= nBase) Then Exit Function
    v = ((v * nBase) + d)
  Next i
  Value = v
  ParseNumber = True
End Function

'The keys of the Sectors view, wherever the focus is.
Private Sub SectorKey(KeyCode As Integer, ByVal Shift As Integer)
  If (KeyCode = vbKeyF3) And ((Shift = 0) Or (Shift = vbShiftMask)) Then
    KeyCode = 0
    If Len(m_FindText) = 0 Then ShowFind Else RunFind (Shift = 0)
  ElseIf (KeyCode = vbKeyF) And (Shift = vbCtrlMask) Then
    KeyCode = 0
    ShowFind
  ElseIf (KeyCode = vbKeyG) And (Shift = vbCtrlMask) Then
    KeyCode = 0
    On Error Resume Next
    txtGoto.SelStart = 0
    txtGoto.SelLength = Len(txtGoto.Text)
    txtGoto.SetFocus
    On Error GoTo 0
  ElseIf (KeyCode = vbKeyEscape) And m_Searching Then
    KeyCode = 0
    m_CancelFind = True
  End If
End Sub

Private Sub cmdFind_Click()
  ShowFind
End Sub

'The Find window lies over Go to the first time.
Private Sub ShowFind()
  Dim edge As Long
  If (Not hexMain.HasSource) Or (m_Busy And Not m_Searching) Then Exit Sub
  If m_Find Is Nothing Then
    Set m_Find = New frmFind
    Load m_Find
    m_Find.SetValues m_FindKind, m_FindText, m_FindCase
    edge = ((Me.Width - Me.ScaleWidth) \ 2)
    m_Find.Move (((Me.Left + edge) + (fraGoto.Left + fraGoto.Width)) - m_Find.Width), (((Me.Top + (Me.Height - Me.ScaleHeight)) - edge) + fraGoto.Top)
  End If
  If Not m_Find.Visible Then m_Find.Show vbModeless, Me
  FindOnTop
  m_Find.FocusPattern
End Sub

'A window that is always on top would cover its own Find window.
Private Sub FindOnTop()
  If m_Find Is Nothing Then Exit Sub
  If m_Find.Visible Then WindowOnTop m_Find.hWnd, (chkOnTop.Value = vbChecked)
End Sub

Private Sub m_Find_Find(ByVal Forward As Boolean)
  m_FindKind = m_Find.Kind
  m_FindText = m_Find.Pattern
  m_FindCase = m_Find.MatchCase
  RunFind Forward
End Sub

Private Sub m_Find_CancelFind()
  m_CancelFind = True
End Sub

Private Sub m_Find_Closed()
  Call SetForegroundWindow(Me.hWnd)
  FocusHex
End Sub

'Searches from the cursor on, in steps (modFind), so that Esc, Cancel and closing the window work. Nothing else can be
'done with the image meanwhile.
Private Sub RunFind(ByVal Forward As Boolean)
  Dim s As String, r As Long, from As Currency, way As String
  If m_Busy Or (Not hexMain.HasSource) Then Exit Sub
  If Not FindSetPattern(m_FindKind, m_FindText, m_FindCase, s) Then
    Status1.Text = s
    Exit Sub
  End If
  from = hexMain.SelStart
  If Forward And (from = m_LastFound) And (hexMain.SelLength = m_LastLength) Then from = (from + 1)
  way = IIf(Forward, "forward", "backward")
  FindStart m_Reader, from, Forward
  m_Busy = True
  m_Searching = True
  m_CancelFind = False
  If Not (m_Find Is Nothing) Then m_Find.SetSearching True, Forward
  Do
    r = FindStep(100)
    If r = FIND_BUSY Then
      Status1.Text = ("Searching " & way & " for " & FindPatternText & ": " & Format$(Int(FindProgress() * 100), "0") & "%. Esc stops it.")
      DoEvents
    End If
  Loop While (r = FIND_BUSY) And (Not m_CancelFind)
  m_Searching = False
  m_Busy = False
  If r = FIND_FOUND Then
    hexMain.ShowAt FindResult
    If FindLength > 1 Then hexMain.MoveTo (FindResult + (FindLength - 1)), True
    m_LastFound = FindResult
    m_LastLength = FindLength
    s = ("Found " & FindPatternText & " in sector " & NumText(Int(FindResult / m_Reader.SectorSize)) & ", offset 0x" & HexText(FindResult) & ".")
  ElseIf r = FIND_BUSY Then
    s = ("The search was stopped at sector " & NumText(FindSector) & ".")
  ElseIf Forward Then
    s = ("Not found from the cursor to the end: " & FindPatternText & ".")
  Else
    s = ("Not found from the cursor back to the start: " & FindPatternText & ".")
  End If
  If FindBadSectors > 0 Then s = (s & " " & NumText(FindBadSectors) & " sectors could not be read.")
  If m_SectorView Then Status1.Text = s Else ShowSelection
  If Not (m_Find Is Nothing) Then m_Find.SetSearching False, Forward
  If m_CloseAfterFind Then Unload Me
End Sub

'--- The window ---

'The mouse wheel (modWindow): the list or the tree, whichever the cursor is over.
Friend Sub WheelScroll(ByVal Notches As Double)
  Dim p As POINTAPI, h As Long
  Call GetCursorPos(p)
  h = WindowFromPoint(p.X, p.Y)
  If m_SectorView Then
    If (h = structMain.hWnd) Or (GetParent(h) = structMain.hWnd) Then structMain.Wheel Notches Else hexMain.Wheel Notches
  ElseIf (h = treFolders.hWnd) Or (GetParent(h) = treFolders.hWnd) Then
    treFolders.Wheel Notches
  Else
    lstFiles.Wheel Notches
  End If
End Sub

'All positions come from here (Design.md, section 4).
Private Sub MoveObjects()
  Dim pX As Long, pY As Long, w As Long, h As Long, rx As Long, rw As Long, bw As Long, x As Long, y As Long, i As Long
  Dim hint As StdFont
  pX = Screen.TwipsPerPixelX
  pY = Screen.TwipsPerPixelY
  On Error GoTo MoveError
  w = Me.ScaleWidth
  h = (Me.ScaleHeight - Status1.Height)
  rw = (pX * RIGHT_WIDTH_PX)
  rx = ((w - (pX * 3)) - rw)
  x = (((rx \ pX) - 19) - FILES_MIN_PX)
  If x > FOLDERS_WIDTH_PX Then x = FOLDERS_WIDTH_PX
  If x < FOLDERS_MIN_PX Then x = FOLDERS_MIN_PX
  fraFolders.Move (pX * 3), (pY * 3), (pX * x), (h - (pY * 6))
  treFolders.Move (pX * 8), (pY * 26), (fraFolders.Width - (pX * 16)), (fraFolders.Height - (pY * 34))
  fraFiles.Move ((fraFolders.Left + fraFolders.Width) + (pX * 8)), (pY * 3)
  fraFiles.Width = ((rx - (pX * 8)) - fraFiles.Left)
  fraFiles.Height = fraFolders.Height
  'The buttons, the list and the hint below it.
  bw = (((fraFiles.Width - (pX * 16)) - (pX * 24)) \ 5)
  cmdAdd.Move (pX * 8), (pY * 26), bw, (pY * 24)
  cmdExtract.Move ((pX * 8) + (bw + (pX * 6))), cmdAdd.Top, bw, cmdAdd.Height
  cmdNewFolder.Move ((pX * 8) + (2 * (bw + (pX * 6)))), cmdAdd.Top, bw, cmdAdd.Height
  cmdRename.Move ((pX * 8) + (3 * (bw + (pX * 6)))), cmdAdd.Top, bw, cmdAdd.Height
  cmdDelete.Move ((pX * 8) + (4 * (bw + (pX * 6)))), cmdAdd.Top, bw, cmdAdd.Height
  lstFiles.Move (pX * 8), (pY * 58), (fraFiles.Width - (pX * 16)), (fraFiles.Height - (pY * 86))
  Set hint = New StdFont
  hint.Name = FONT_SECONDARY
  hint.Size = FONTSIZE_SECONDARY
  x = DrawTextWidth(lblHint.Caption, hint)
  lblHint.Move ((fraFiles.Width - x) \ 2), (fraFiles.Height - (pY * 22)), (x + (pX * 4)), (pY * 15)
  If Not m_NameWidthSet Then
    i = (((lstFiles.Width \ pX) - 19) - 284)
    If i < 120 Then i = 120
    If lstFiles.ColumnWidth(COL_NAME) <> i Then lstFiles.ColumnWidth(COL_NAME) = i
  End If
  'The Sectors view: the bytes, and below them the structure and Go to.
  fraGoto.Move ((rx - (pX * 8)) - (pX * 226)), ((h - (pY * 3)) - (pY * 240)), (pX * 226), (pY * 240)
  fraStruct.Move (pX * 3), fraGoto.Top, ((fraGoto.Left - (pX * 8)) - (pX * 3)), fraGoto.Height
  fraHex.Move (pX * 3), (pY * 3), ((rx - (pX * 8)) - (pX * 3)), ((fraGoto.Top - (pY * 8)) - (pY * 3))
  hexMain.Move (pX * 6), (pY * 24), (fraHex.Width - (pX * 12)), (fraHex.Height - (pY * 57))
  chkFix.Move (pX * 8), (fraHex.Height - (pY * 28)), (fraHex.Width - (pX * 16))
  lblHex.Move (pX * 12), (pY * 30), (fraHex.Width - (pX * 24)), (pY * 15)
  structMain.Move (pX * 6), (pY * 24), (fraStruct.Width - (pX * 12)), (fraStruct.Height - (pY * 31))
  w = (fraGoto.Width - (pX * 16))
  cmdGo.Move ((pX * 8) + (w - (pX * 46))), (pY * 25), (pX * 46), (pY * 23)
  txtGoto.Move (pX * 8), (pY * 26), (w - (pX * 52)), (pY * 21)
  i = ((w - (pX * 6)) \ 2)
  cmdPrev.Move (pX * 8), (pY * 56), i, (pY * 23)
  cmdNext.Move ((pX * 8) + (w - i)), (pY * 56), i, (pY * 23)
  cmdToVolume.Move (pX * 8), (pY * 89), w, (pY * 23)
  cmdToCatalog.Move (pX * 8), (pY * 116), w, (pY * 23)
  cmdToBios.Move (pX * 8), (pY * 143), w, (pY * 23)
  cmdToUefi.Move (pX * 8), (pY * 170), w, (pY * 23)
  cmdFind.Move (pX * 8), (pY * 205), w, (pY * 23)
  'From the bottom up: "Keep this window on top", the buttons, View, Boot; Image at the top.
  bw = ((rw - (pX * 6)) \ 2)
  chkOnTop.Move (rx + (pX * 2)), ((h - (pY * 3)) - chkOnTop.Height)
  cmdSave.Move rx, ((chkOnTop.Top - (pY * 8)) - (pY * 36)), bw, (pY * 36)
  cmdSaveAs.Move ((rx + rw) - bw), cmdSave.Top, bw, cmdSave.Height
  cmdNew.Move rx, ((cmdSave.Top - (pY * 6)) - (pY * 36)), bw, (pY * 36)
  cmdOpen.Move cmdSaveAs.Left, cmdNew.Top, bw, cmdNew.Height
  fraView.Move rx, ((cmdNew.Top - (pY * 8)) - (pY * 82)), rw, (pY * 82)
  optFiles.Move (pX * 8), (pY * 24), ((rw - (pX * 16)) \ 2)
  optSectors.Move (optFiles.Left + optFiles.Width), optFiles.Top, optFiles.Width
  fraImage.Move rx, (pY * 3), rw, (pY * 182)
  w = (rw - (pX * 16))
  y = (pY * 28)
  lblFile.Move (pX * 8), y, w, (pY * 15)
  y = (y + (pY * 21))
  lblLabel.Move (pX * 8), (y + (pY * 3)), (pX * 38), (pY * 15)
  txtLabel.Move (pX * 48), y, (w - (pX * 40)), (pY * 21)
  y = (y + (pY * 31))
  lblSystems.Move (pX * 8), y, w, (pY * 15)
  lblCounts.Move (pX * 8), (y + (pY * 17)), w, (pY * 15)
  y = (y + (pY * 40))
  x = DrawTextWidth(lblShare.Caption, hint)
  lblSize.Move (pX * 8), y, (w - (x + (pX * 8))), (pY * 15)
  lblShare.Move (((pX * 8) + w) - x), y, (x + pX), (pY * 15)
  barSize.Move (pX * 8), (y + (pY * 17)), w, (pY * 15)
  lblMedium.Move (pX * 8), (y + (pY * 36)), w, (pY * 15)
  fraBoot.Move rx, ((fraImage.Top + fraImage.Height) + (pY * 8)), rw
  fraBoot.Height = ((fraView.Top - (pY * 8)) - fraBoot.Top)
  y = (pY * 28)
  For i = 0 To 3 Step 3
    lblBoot(i).Move (pX * 8), y, (pX * 42), (pY * 15)
    lblBoot(i + 1).Move (pX * 56), y, (w - (pX * 48)), (pY * 15)
    lblBoot(i + 2).Move (pX * 56), (y + (pY * 22)), (w - (pX * 130)), (pY * 15)
    cmdBoot(i \ 3).Move ((pX * 8) + (w - (pX * 74))), (y + (pY * 17)), (pX * 74), (pY * 23)
    y = (y + (pY * 50))
  Next i
  lblBoot(6).Move (pX * 8), y, (pX * 42), (pY * 15)
  lblBoot(7).Move (pX * 56), y, (w - (pX * 48)), (pY * 15)
  linBoot.Move (pX * 8), (y + (pY * 21)), w, pY
  cmdCopyBoot.Move (pX * 8), (y + (pY * 29)), w, (pY * 26)
  cmdUefi.Move (pX * 8), (y + (pY * 61)), w, (pY * 26)
MoveError:
  On Error GoTo 0
End Sub

Private Sub chkOnTop_Click()
  WindowOnTop Me.hWnd, (chkOnTop.Value = vbChecked)
  FindOnTop
End Sub

Private Sub LoadUISettings()
  Dim pX As Long, pY As Long, x As Long, y As Long, w As Long, h As Long, r As RECT
  pX = Screen.TwipsPerPixelX
  pY = Screen.TwipsPerPixelY
  ChangedByCode = True
  chkOnTop.Value = IIf(CBool(GetSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_ONTOP, False)), vbChecked, vbUnchecked)
  ChangedByCode = False
  On Error Resume Next
  'The approved size: a client area of 1000 x 688 px.
  w = ((Me.Width - Me.ScaleWidth) + (pX * 1000))
  h = ((Me.Height - Me.ScaleHeight) + (pY * 688))
  x = Me.Left
  y = Me.Top
  x = CLng(GetSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_LEFT, x))
  y = CLng(GetSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_TOP, y))
  w = CLng(GetSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_WIDTH, w))
  h = CLng(GetSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_HEIGHT, h))
  'Never larger than the screen without its taskbar, nor partly outside it.
  If WorkArea(x, y, w, h, r) Then
    If w > (r.Right - r.Left) Then w = (r.Right - r.Left)
    If h > (r.Bottom - r.Top) Then h = (r.Bottom - r.Top)
    If (x + w) > r.Right Then x = (r.Right - w)
    If (y + h) > r.Bottom Then y = (r.Bottom - h)
    If x < r.Left Then x = r.Left
    If y < r.Top Then y = r.Top
  End If
  Me.Move x, y, w, h
  If CBool(GetSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_MAXIMIZED, False)) Then Me.WindowState = vbMaximized
  On Error GoTo 0
End Sub

Private Sub SaveUISettings()
  SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_ONTOP, (chkOnTop.Value = vbChecked)
  SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_MAXIMIZED, (Me.WindowState = vbMaximized)
  If Me.WindowState = vbNormal Then
    SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_LEFT, Me.Left
    SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_TOP, Me.Top
    SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_WIDTH, Me.Width
    SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_HEIGHT, Me.Height
  End If
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
  If (KeyCode = vbKeyO) And (Shift = vbCtrlMask) Then
    KeyCode = 0
    cmdOpen_Click
  ElseIf (KeyCode = vbKeyN) And (Shift = vbCtrlMask) Then
    KeyCode = 0
    NewEmpty
  ElseIf (KeyCode = vbKeyS) And (Shift = vbCtrlMask) Then
    KeyCode = 0
    If cmdSave.Enabled Then cmdSave_Click
  ElseIf ((KeyCode = vbKeyZ) Or (KeyCode = vbKeyY)) And (Shift = vbCtrlMask) Then
    If Not (m_Image Is Nothing) Then TakeBack (KeyCode = vbKeyY)
    KeyCode = 0
  ElseIf m_SectorView Then
    SectorKey KeyCode, Shift
  ElseIf (KeyCode = vbKeyBack) And (Shift = 0) Then
    'In the label box it deletes a character.
    If LabelHasFocus() Then Exit Sub
    KeyCode = 0
    If Not m_Busy Then GoUp
  End If
End Sub

Private Function LabelHasFocus() As Boolean
  On Error Resume Next
  LabelHasFocus = (Me.ActiveControl.Name = "txtLabel")
  On Error GoTo 0
End Function

Private Sub Form_Resize()
  If Me.WindowState = vbMinimized Then Exit Sub
  MoveObjects
End Sub

'Explorer may still be copying files that were dragged out: it reads them from this program.
Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
  Dim f As frmAsk
  If m_Searching Then
    'The search ends first, then the window closes (RunFind).
    m_CancelFind = True
    m_CloseAfterFind = True
    Cancel = 1
    Exit Sub
  End If
  If m_Busy Then
    Cancel = 1
    Exit Sub
  End If
  If DragIsReading() Then
    Set f = New frmAsk
    f.AddLine "Files dragged out of the image are still being copied. They will not be"
    f.AddLine "complete if ISOEditor closes now."
    If f.Ask(Me, "Files are being copied", "Keep open|Close anyway") <> 2 Then Cancel = 1
    Unload f
  End If
  If Cancel = 0 Then
    If Not MayDiscard() Then Cancel = 1
  End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
  WindowUnhook
  SaveUISettings
  If Not (m_Menu Is Nothing) Then
    Unload m_Menu
    Set m_Menu = Nothing
  End If
  If Not (m_Find Is Nothing) Then
    Unload m_Find
    Set m_Find = Nothing
  End If
End Sub
