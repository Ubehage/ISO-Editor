VERSION 5.00
Begin VB.Form frmUefi
   BackColor       =   &H00202020&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Set up UEFI"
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
   Icon            =   "frmUefi.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5500
   ScaleWidth      =   8500
   ShowInTaskbar   =   0   'False
   StartUpPosition =   0  'Manual
   Begin VB.Timer tmrLook
      Enabled         =   0   'False
      Interval        =   400
      Left            =   0
      Top             =   0
   End
   Begin ISOEditor.Frame fraFrom
      Height          =   2100
      Left            =   45
      TabIndex        =   0
      Top             =   45
      Width           =   8400
      Caption         =   "Boot from"
      Begin ISOEditor.RadioButton optFrom
         Height          =   660
         Index           =   0
         Left            =   120
         TabIndex        =   1
         Top             =   300
         Width           =   2700
         Caption         =   "File in this ISO"
         Value           =   -1  'True
      End
      Begin ISOEditor.RadioButton optFrom
         Height          =   660
         Index           =   1
         Left            =   2820
         TabIndex        =   2
         Top             =   300
         Width           =   2700
         Caption         =   "File on this PC"
      End
      Begin ISOEditor.RadioButton optFrom
         Height          =   660
         Index           =   2
         Left            =   5520
         TabIndex        =   3
         Top             =   300
         Width           =   2700
         Caption         =   "Folder"
      End
      Begin ISOEditor.TextBoxW txtPath
         Height          =   345
         Left            =   120
         TabIndex        =   4
         Top             =   1100
         Width           =   6700
      End
      Begin ISOEditor.Button cmdBrowse
         Height          =   345
         Left            =   6900
         TabIndex        =   5
         Top             =   1100
         Width           =   1260
         Caption         =   "Browse..."
         FontName        =   "Consolas"
         FontSize        =   9
         FontBold        =   -1  'True
      End
      Begin ISOEditor.LabelW lblState
         Height          =   225
         Index           =   0
         Left            =   120
         TabIndex        =   6
         Top             =   1550
         Width           =   8100
      End
      Begin ISOEditor.LabelW lblState
         Height          =   225
         Index           =   1
         Left            =   120
         TabIndex        =   7
         Top             =   1775
         Width           =   8100
      End
   End
   Begin ISOEditor.Frame fraMade
      Height          =   2100
      Left            =   45
      TabIndex        =   8
      Top             =   2200
      Width           =   8400
      Caption         =   "What will be made"
      Begin ISOEditor.LabelW lblMade
         Height          =   225
         Index           =   0
         Left            =   120
         TabIndex        =   9
         Top             =   390
         Width           =   8100
      End
   End
   Begin ISOEditor.Button cmdSetUp
      Height          =   540
      Left            =   3500
      TabIndex        =   10
      Top             =   4700
      Width           =   2400
      Caption         =   "Set up"
      FontName        =   "Consolas"
      FontSize        =   11.25
      FontBold        =   -1  'True
   End
   Begin ISOEditor.Button cmdCancel
      Height          =   540
      Left            =   6000
      TabIndex        =   11
      Top             =   4700
      Width           =   2400
      Caption         =   "Cancel"
      FontName        =   "Consolas"
      FontSize        =   11.25
      FontBold        =   -1  'True
   End
End
Attribute VB_Name = "frmUefi"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'"Set up UEFI..." (WORKPLAN T3.2, design/mockup-uefi.png): the user says what to start, and sees what will be made
'from it. SetUp shows the window and returns the boot image, or Nothing. Nothing is changed here.

Private Const FRAME_WIDTH_PX As Long = 516
Private Const MADE_LINES As Long = 6
Private Const MAX_CHOICES As Long = 20
Private Const FROM_ISO As Long = 0
Private Const FROM_PC As Long = 1
Private Const FROM_FOLDER As Long = 2

Private m_Image As IsoImage
Private m_From As Long
Private m_Paths(0 To 2) As String    'what was entered for each kind
Private m_Plan As UEFI_PLAN
Private m_Ready As Boolean           'm_Plan can be made
Private m_Loading As Boolean
Private m_Result As BootSource
Private m_Choices() As String
Private m_ChoiceCount As Long
Private WithEvents m_Menu As frmMenu
Attribute m_Menu.VB_VarHelpID = -1

Friend Function SetUp(Owner As Form, Image As IsoImage) As BootSource
  Dim i As Long
  Set m_Image = Image
  m_Loading = True
  For i = 1 To (MADE_LINES - 1)
    Load lblMade(i)
    lblMade(i).Visible = True
  Next i
  cmdSetUp.ButtonStyle = bsGreen
  Screen.MousePointer = vbHourglass
  m_ChoiceCount = UefiCandidates(m_Image, m_Choices)
  Screen.MousePointer = vbDefault
  If m_ChoiceCount > 0 Then m_Paths(FROM_ISO) = m_Choices(0)
  m_From = IIf(m_ChoiceCount > 0, FROM_ISO, FROM_PC)
  optFrom(m_From).Value = True
  txtPath.Text = m_Paths(m_From)
  MoveObjects
  m_Loading = False
  Look
  Me.Move (Owner.Left + ((Owner.Width - Me.Width) \ 2)), (Owner.Top + ((Owner.Height - Me.Height) \ 2))
  Me.Show vbModal, Owner
  Set SetUp = m_Result
End Function

Private Sub MoveObjects()
  Dim pX As Long, pY As Long, w As Long, i As Long, y As Long
  pX = Screen.TwipsPerPixelX
  pY = Screen.TwipsPerPixelY
  On Error GoTo MoveError
  w = (pX * FRAME_WIDTH_PX)
  fraFrom.Move (pX * 3), (pY * 3), w, (pY * 144)
  For i = 0 To 2
    optFrom(i).Move ((pX * 8) + (i * (pX * 166))), (pY * 22), (pX * 166), (pY * 44)
  Next i
  txtPath.Move (pX * 8), (pY * 76), (w - (pX * 108)), (pY * 23)
  cmdBrowse.Move (w - (pX * 94)), (pY * 76), (pX * 86), (pY * 23)
  lblState(0).Move (pX * 8), (pY * 106), (w - (pX * 16)), (pY * 15)
  lblState(1).Move (pX * 8), (pY * 122), (w - (pX * 16)), (pY * 15)
  fraMade.Move (pX * 3), (pY * 153), w, (pY * 134)
  y = (pY * 24)
  For i = 0 To (MADE_LINES - 1)
    lblMade(i).Move (pX * 8), y, (w - (pX * 16)), (pY * 15)
    y = (y + (pY * 17))
  Next i
  cmdSetUp.Move (w - (pX * 305)), (pY * 295), (pX * 150), (pY * 36)
  cmdCancel.Move (w - (pX * 147)), (pY * 295), (pX * 150), (pY * 36)
  Me.Width = ((Me.Width - Me.ScaleWidth) + (w + (pX * 6)))
  Me.Height = ((Me.Height - Me.ScaleHeight) + (pY * 337))
MoveError:
  On Error GoTo 0
End Sub

'--- What is entered ---

'Looks at what is entered and shows what it is.
Private Sub Look()
  Dim r As String, i As Long
  tmrLook.Enabled = False
  Screen.MousePointer = vbHourglass
  Select Case m_From
    Case FROM_ISO
      r = UefiFromIso(m_Image, txtPath.Text, m_Plan)
    Case FROM_PC
      r = UefiFromDisk(txtPath.Text, m_Plan)
    Case FROM_FOLDER
      r = UefiFromFolder(txtPath.Text, m_Plan)
  End Select
  Screen.MousePointer = vbDefault
  m_Ready = (Len(r) = 0)
  lblState(1).Caption = ""
  For i = 0 To (MADE_LINES - 1)
    lblMade(i).Caption = ""
  Next i
  If m_Ready Then
    lblState(0).ForeColor = COLOR_GREEN
    lblState(0).Caption = lblState(0).FitText("OK  " & IIf(m_Plan.Finished, "Finished boot image for ", "") & m_Plan.Machine & ", " & SizeText(m_Plan.Size))
    ShowMade
  Else
    lblState(0).ForeColor = IIf(Len(Trim$(txtPath.Text)) = 0, COLOR_TEXT_DISABLED, COLOR_YELLOW)
    lblState(1).ForeColor = lblState(0).ForeColor
    Wrap r
  End If
  cmdSetUp.Enabled = m_Ready
End Sub

'A message in the two lines.
Private Sub Wrap(ByVal Text As String)
  Dim cut As Long
  If lblState(0).FitText(Text) = Text Then
    lblState(0).Caption = Text
    Exit Sub
  End If
  cut = Len(Text)
  Do
    cut = InStrRev(Text, " ", (cut - 1))
    If cut < 2 Then Exit Do
  Loop Until lblState(0).FitText(Left$(Text, (cut - 1))) = Left$(Text, (cut - 1))
  If cut < 2 Then
    lblState(0).Caption = lblState(0).FitText(Text)
  Else
    lblState(0).Caption = Left$(Text, (cut - 1))
    lblState(1).Caption = lblState(1).FitText(Mid$(Text, (cut + 1)))
  End If
End Sub

Private Sub ShowMade()
  Dim b As BOOT_SETUP, k As Long, n As Long, s As String
  If m_Plan.Finished Then
    MadeLine n, "The boot image is used as it is. It starts:", COLOR_TEXT
  Else
    MadeLine n, ("A UEFI boot image (FAT, " & CStr(m_Plan.SizeMiB) & " MiB) that starts:"), COLOR_TEXT
  End If
  MadeLine n, ("  " & m_Plan.Starters), COLOR_TEXT
  If m_Plan.Others > 0 Then
    s = m_Plan.OtherNames
    If m_Plan.Others > 3 Then s = (s & " and " & NumText(m_Plan.Others - 3) & " more")
    MadeLine n, ("  With it: " & s), COLOR_TEXT
  End If
  If m_Plan.Links > 0 Then MadeLine n, "  Links to other places are left out.", COLOR_YELLOW
  m_Image.GetBoot b
  k = FindEntry(b, BOOT_UEFI)
  If k >= 0 Then
    MadeLine n, "Replaces the UEFI boot image this ISO has.", COLOR_YELLOW
  Else
    MadeLine n, "A UEFI entry in the boot catalog.", COLOR_TEXT
  End If
  MadeLine n, "Nothing is written until you save the ISO.", COLOR_TEXT_DISABLED
End Sub

Private Sub MadeLine(n As Long, ByVal Text As String, ByVal Color As Long)
  lblMade(n).ForeColor = Color
  lblMade(n).Caption = lblMade(n).FitText(Text)
  n = (n + 1)
End Sub

Private Sub optFrom_Click(Index As Integer)
  If m_Loading Or (Index = m_From) Then Exit Sub
  m_Paths(m_From) = txtPath.Text
  m_From = Index
  m_Loading = True
  txtPath.Text = m_Paths(m_From)
  m_Loading = False
  Look
End Sub

'Typing: looked at when there is a pause.
Private Sub txtPath_Change()
  If m_Loading Then Exit Sub
  m_Ready = False
  tmrLook.Enabled = False
  tmrLook.Enabled = True
End Sub

Private Sub tmrLook_Timer()
  Look
End Sub

Private Sub cmdBrowse_Click()
  Dim s As String, i As Long
  Select Case m_From
    Case FROM_ISO
      If m_Menu Is Nothing Then Set m_Menu = New frmMenu
      m_Menu.MenuClear
      If m_ChoiceCount = 0 Then m_Menu.MenuAddHeading "This ISO has nothing that UEFI can start"
      For i = 0 To (IIf(m_ChoiceCount > MAX_CHOICES, MAX_CHOICES, m_ChoiceCount) - 1)
        m_Menu.MenuAdd m_Choices(i), (i + 1), (StrComp(m_Choices(i), txtPath.Text, vbTextCompare) = 0)
      Next i
      If m_ChoiceCount > MAX_CHOICES Then m_Menu.MenuAddHeading (NumText(m_ChoiceCount - MAX_CHOICES) & " more: type the path")
      m_Menu.MenuShow Me, True
      Exit Sub
    Case FROM_PC
      s = BrowseOpenFile(Me.hWnd, "What UEFI is to start", "Programs for UEFI and boot images (*.efi;*.img;*.bin)|*.efi;*.img;*.bin;*.ima")
    Case FROM_FOLDER
      s = BrowseFolder(Me.hWnd, "A folder with \EFI\BOOT in it, as on a USB stick")
  End Select
  If Len(s) > 0 Then PutPath s
End Sub

Private Sub m_Menu_Chosen(ByVal Id As Long)
  PutPath m_Choices(Id - 1)
End Sub

Private Sub PutPath(ByVal Path As String)
  m_Loading = True
  txtPath.Text = Path
  m_Loading = False
  Look
End Sub

'--- The buttons ---

Private Sub cmdSetUp_Click()
  Dim r As String
  If tmrLook.Enabled Then Look
  If Not m_Ready Then Exit Sub
  Screen.MousePointer = vbHourglass
  r = UefiMake(m_Image, m_Plan, m_Result)
  Screen.MousePointer = vbDefault
  If Len(r) = 0 Then
    Me.Hide
    Exit Sub
  End If
  lblState(0).ForeColor = COLOR_RED
  lblState(1).ForeColor = COLOR_RED
  lblState(1).Caption = ""
  Wrap r
End Sub

Private Sub cmdCancel_Click()
  Set m_Result = Nothing
  Me.Hide
End Sub

Private Sub Form_Activate()
  On Error Resume Next
  txtPath.SetFocus
  On Error GoTo 0
End Sub

'The box is not a VB control: its keys come here, the others through KeyPreview.
Private Sub txtPath_KeyDown(KeyCode As Integer, Shift As Integer)
  Form_KeyDown KeyCode, Shift
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
  Select Case KeyCode
    Case vbKeyReturn
      KeyCode = 0
      If Me.ActiveControl Is cmdCancel Then
        cmdCancel_Click
      ElseIf Me.ActiveControl Is cmdBrowse Then
        cmdBrowse_Click
      Else
        cmdSetUp_Click
      End If
    Case vbKeyEscape
      KeyCode = 0
      cmdCancel_Click
  End Select
End Sub

'No beep for Enter and Esc.
Private Sub Form_KeyPress(KeyAscii As Integer)
  If (KeyAscii = vbKeyReturn) Or (KeyAscii = vbKeyEscape) Then KeyAscii = 0
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
  If UnloadMode = vbFormControlMenu Then
    Cancel = 1
    cmdCancel_Click
  End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
  tmrLook.Enabled = False
  If Not (m_Menu Is Nothing) Then Unload m_Menu
  Set m_Menu = Nothing
  Set m_Image = Nothing
End Sub
