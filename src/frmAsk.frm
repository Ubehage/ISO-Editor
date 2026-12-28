VERSION 5.00
Begin VB.Form frmAsk
   BackColor       =   &H00202020&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "ISOEditor"
   ClientHeight    =   2700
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
   Icon            =   "frmAsk.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2700
   ScaleWidth      =   8500
   ShowInTaskbar   =   0   'False
   StartUpPosition =   0  'Manual
   Begin ISOEditor.Frame fraAsk
      Height          =   2595
      Left            =   45
      TabIndex        =   0
      Top             =   45
      Width           =   8400
      Caption         =   "Question"
      Begin ISOEditor.TextBoxW txtInput
         Height          =   315
         Left            =   120
         TabIndex        =   2
         Top             =   1000
         Visible         =   0   'False
         Width           =   8100
      End
      Begin ISOEditor.LabelW lblLine
         Height          =   225
         Index           =   0
         Left            =   120
         TabIndex        =   1
         Top             =   400
         Width           =   8100
      End
      Begin ISOEditor.Button cmdAnswer
         Height          =   360
         Index           =   0
         Left            =   120
         TabIndex        =   3
         Top             =   2000
         Width           =   4000
         Caption         =   "OK"
         FontName        =   "Consolas"
         FontSize        =   9
         FontBold        =   -1  'True
      End
      Begin ISOEditor.Button cmdAnswer
         Height          =   360
         Index           =   1
         Left            =   120
         TabIndex        =   4
         Top             =   2000
         Visible         =   0   'False
         Width           =   4000
         Caption         =   "OK"
         FontName        =   "Consolas"
         FontSize        =   9
         FontBold        =   -1  'True
      End
      Begin ISOEditor.Button cmdAnswer
         Height          =   360
         Index           =   2
         Left            =   120
         TabIndex        =   5
         Top             =   2000
         Visible         =   0   'False
         Width           =   4000
         Caption         =   "OK"
         FontName        =   "Consolas"
         FontSize        =   9
         FontBold        =   -1  'True
      End
   End
End
Attribute VB_Name = "frmAsk"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'A message or question in the window's own look (after ../DiskEditor/frmAsk.frm): a heading, lines of text
'(each in its own color, long ones wrapped), one to four buttons and, as needed, a box for a text.
'Modal and owned by the window that asks. Enter = the first button, Esc and the close button = no answer (0).
'Make a new one for each question: Set f = New frmAsk, AddLine..., f.Ask(...), read InputText, Unload f.

Private Const FRAME_WIDTH_PX As Long = 560
Private Const WRAP_CHARS As Long = 76         'Consolas: the characters a line holds

Private m_Lines() As String
Private m_Colors() As Long
Private m_LineCount As Long
Private m_ButtonCount As Long
Private m_ShowInput As Boolean
Private m_Answer As Long

'A line of text (wrapped at spaces when it is too long).
Friend Sub AddLine(ByVal Text As String, Optional ByVal Color As Long = COLOR_TEXT)
  Dim cut As Long
  Do
    If Len(Text) <= WRAP_CHARS Then
      PutLine Text, Color
      Exit Do
    End If
    cut = InStrRev(Left$(Text, (WRAP_CHARS + 1)), " ")
    If cut <= 1 Then cut = (WRAP_CHARS + 1)
    PutLine RTrim$(Left$(Text, (cut - 1))), Color
    Text = LTrim$(Mid$(Text, cut))
  Loop While Len(Text) > 0
End Sub

Private Sub PutLine(ByVal Text As String, ByVal Color As Long)
  ReDim Preserve m_Lines(0 To m_LineCount)
  ReDim Preserve m_Colors(0 To m_LineCount)
  m_Lines(m_LineCount) = Text
  m_Colors(m_LineCount) = Color
  m_LineCount = (m_LineCount + 1)
End Sub

'Shows the question over Owner and waits. Buttons: "Replace|Skip|Cancel". Returns the button, 1 to 4, or 0.
Friend Function Ask(Owner As Form, ByVal Heading As String, ByVal Buttons As String, Optional ByVal ShowInput As Boolean = False, Optional ByVal FirstStyle As Button_Style = bsNormalDark) As Long
  Dim i As Long, a() As String
  m_ShowInput = ShowInput
  Me.Caption = "ISOEditor"
  fraAsk.Caption = Heading
  a = Split(Buttons, "|")
  m_ButtonCount = (UBound(a) + 1)
  If m_ButtonCount > 3 Then Load cmdAnswer(3)
  For i = 0 To (m_ButtonCount - 1)
    cmdAnswer(i).Caption = a(i)
    cmdAnswer(i).Visible = True
  Next i
  cmdAnswer(0).ButtonStyle = FirstStyle
  For i = 1 To (m_LineCount - 1)
    Load lblLine(i)
    lblLine(i).Visible = True
  Next i
  MoveObjects
  Me.Move (Owner.Left + ((Owner.Width - Me.Width) \ 2)), (Owner.Top + ((Owner.Height - Me.Height) \ 2))
  m_Answer = 0
  Me.Show vbModal, Owner
  Ask = m_Answer
End Function

Friend Property Get InputText() As String
  InputText = txtInput.Text
End Property

Friend Property Let InputText(ByVal New_Text As String)
  txtInput.Text = New_Text
End Property

Private Sub MoveObjects()
  Dim pX As Long, pY As Long, fw As Long, y As Long, i As Long, bw As Long
  pX = Screen.TwipsPerPixelX
  pY = Screen.TwipsPerPixelY
  On Error GoTo MoveError
  fw = (pX * FRAME_WIDTH_PX)
  fraAsk.Move (pX * 3), (pY * 3), fw
  y = (pY * 26)
  For i = 0 To (m_LineCount - 1)
    lblLine(i).Move (pX * 8), y, (fw - (pX * 16)), (pY * 15)
    lblLine(i).ForeColor = m_Colors(i)
    lblLine(i).Caption = lblLine(i).FitText(m_Lines(i))
    y = (y + (pY * 15))
  Next i
  lblLine(0).Visible = (m_LineCount > 0)
  txtInput.Visible = m_ShowInput
  If m_ShowInput Then
    y = (y + (pY * 8))
    txtInput.Move (pX * 8), y, (fw - (pX * 16)), (pY * 21)
    y = (y + (pY * 21))
  End If
  y = (y + (pY * 12))
  'One button: as wide as one of two, in the middle.
  bw = (((fw - (pX * 16)) - ((IIf(m_ButtonCount < 2, 2, m_ButtonCount) - 1) * (pX * 5))) \ IIf(m_ButtonCount < 2, 2, m_ButtonCount))
  For i = 0 To (m_ButtonCount - 1)
    cmdAnswer(i).Move ((pX * 8) + (i * (bw + (pX * 5)))), y, bw, (pY * 24)
  Next i
  If m_ButtonCount = 1 Then cmdAnswer(0).Left = ((fw - bw) \ 2)
  fraAsk.Height = ((y + (pY * 24)) + (pY * 9))
  Me.Width = ((Me.Width - Me.ScaleWidth) + (fraAsk.Width + (pX * 6)))
  Me.Height = ((Me.Height - Me.ScaleHeight) + (fraAsk.Height + (pY * 6)))
MoveError:
  On Error GoTo 0
End Sub

Private Sub Form_Activate()
  On Error Resume Next
  If m_ShowInput Then
    txtInput.SelStart = 0
    txtInput.SelLength = Len(txtInput.Text)
    txtInput.SetFocus
  Else
    cmdAnswer(0).SetFocus
  End If
  On Error GoTo 0
End Sub

Private Sub Answer(ByVal Button As Long)
  m_Answer = Button
  Me.Hide
End Sub

Private Sub cmdAnswer_Click(Index As Integer)
  Answer (Index + 1)
End Sub

'The box is not a VB control: its keys come here, the others through KeyPreview.
Private Sub txtInput_KeyDown(KeyCode As Integer, Shift As Integer)
  Form_KeyDown KeyCode, Shift
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
  Dim i As Long
  Select Case KeyCode
    Case vbKeyReturn
      KeyCode = 0
      'Enter on another button is that button.
      For i = 0 To (m_ButtonCount - 1)
        If Me.ActiveControl Is cmdAnswer(i) Then
          Answer (i + 1)
          Exit Sub
        End If
      Next i
      Answer 1
    Case vbKeyEscape
      KeyCode = 0
      Answer 0
  End Select
End Sub

'No beep for Enter and Esc.
Private Sub Form_KeyPress(KeyAscii As Integer)
  If (KeyAscii = vbKeyReturn) Or (KeyAscii = vbKeyEscape) Then KeyAscii = 0
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
  If UnloadMode = vbFormControlMenu Then
    Cancel = 1
    Answer 0
  End If
End Sub
