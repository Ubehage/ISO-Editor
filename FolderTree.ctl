VERSION 5.00
Begin VB.UserControl FolderTree
   AutoRedraw      =   0   'False
   BackColor       =   &H00202020&
   ClientHeight    =   3600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4800
   ScaleHeight     =   3600
   ScaleWidth      =   4800
   Begin ISOEditor.ScrollBar sbV
      Height          =   3000
      Left            =   4500
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   0
      Visible         =   0   'False
      Width           =   255
   End
   Begin ISOEditor.ScrollBar sbH
      Height          =   255
      Left            =   0
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   3330
      Visible         =   0   'False
      Width           =   4500
      Orientation     =   1
   End
End
Attribute VB_Name = "FolderTree"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'An owner-drawn tree of folders in the look of ListView.ctl (WORKPLAN T1.2; design/mockup-files.png).
'  - Virtual: the program keeps the folders, each with a number (Id, 0 and up). The control asks for a folder's
'    text with GetFolder, and for the folders in it with GetChildren when it is opened. It keeps only the rows
'    that are open. After the folders have changed, the program calls Rebuild (what was open stays open).
'  - A click selects; a click on + or - and a double click open and close. Keys as Windows' tree: up, down,
'    Page Up/Down, Home, End, right (open, then the first folder in it), left (close, then the folder it is
'    in), + and -. The other keys go to KeyDown.
'  - SelectionChanged after each change made by the user, not for SelectId.
'Needs ScrollBar.ctl, modDraw.bas, modMouse.bas, IMouseClient.cls and the palette constants (modMain.bas).

Implements IMouseClient

Public Event GetFolder(ByVal Id As Long, Text As String, HasChildren As Boolean, Marked As Boolean)
Public Event GetChildren(ByVal Id As Long, Ids() As Long, Count As Long)
Public Event SelectionChanged()
Public Event ItemRightClick(ByVal Id As Long, ByVal ScreenX As Long, ByVal ScreenY As Long)
Public Event KeyDown(KeyCode As Integer, Shift As Integer)

Private Const ROW_HEIGHT As Long = 20      'pixels
Private Const BAR_SIZE As Long = 17
Private Const INDENT As Long = 14          'pixels a level is moved to the right
Private Const GLYPH_WIDTH As Long = 16     'the room of + and -
Private Const MARK_SIZE As Long = 5        'the green square of a folder with changes

Private Type FT_POINT
  X As Long
  Y As Long
End Type

Private Declare Function FT_ClientToScreen Lib "user32" Alias "ClientToScreen" (ByVal hWnd As Long, lpPoint As FT_POINT) As Long
Private Declare Function FT_GetTickCount Lib "kernel32" Alias "GetTickCount" () As Long
Private Declare Function FT_GetDoubleClickTime Lib "user32" Alias "GetDoubleClickTime" () As Long

Dim m_Buffer As DRAW_BUFFER
Dim m_MouseModule As Boolean
Dim m_Font As StdFont
Dim m_Root As Long             '-1 = no folders
Dim m_Sel As Long              'the selected folder's Id, -1 = none
Dim m_Open() As Byte           'by Id: 1 = open
Dim m_RowCount As Long
Dim m_Id() As Long
Dim m_Level() As Long
Dim m_Has() As Boolean
Dim m_Top As Long
Dim m_ScrollX As Long
Dim m_TextWidth As Long        'pixels the widest row takes
Dim m_HotRow As Long
Dim m_HasFocus As Boolean
Dim m_Updating As Boolean
Dim m_RightRow As Long
Dim m_RightDown As Boolean
Dim m_LastClickTime As Long
Dim m_LastClickRow As Long
Dim m_W As Long                'the layout in pixels; Right and Bottom are exclusive
Dim m_H As Long
Dim m_Right As Long
Dim m_Bottom As Long
Dim m_VisibleRows As Long
Dim m_ShowV As Boolean
Dim m_ShowH As Boolean
Dim m_BarV As Boolean           'sbV was made visible
Dim m_BarH As Boolean
Dim m_State As String          'the hidden window text now

'--- The folders ---

'A new tree: only the root is open, and it is selected. -1 empties the control.
Public Sub SetRoot(ByVal Id As Long)
  ReDim m_Open(0 To 255)
  m_Root = Id
  m_Sel = Id
  m_Top = 0
  m_ScrollX = 0
  If Id >= 0 Then SetOpen Id, True
  Rebuild
End Sub

'Asks for all rows again. A selected folder that is no longer shown is left selected: the program calls
'SelectId when it is gone.
Public Sub Rebuild()
  m_RowCount = 0
  m_TextWidth = 0
  ReDim m_Id(0 To 63)
  ReDim m_Level(0 To 63)
  ReDim m_Has(0 To 63)
  If m_Root >= 0 Then AddRows m_Root, 0
  m_HotRow = -1
  m_LastClickRow = -1
  Refresh
End Sub

Private Sub AddRows(ByVal Id As Long, ByVal Level As Long)
  Dim t As String, has As Boolean, mark As Boolean, w As Long, i As Long, n As Long, ids() As Long
  RaiseEvent GetFolder(Id, t, has, mark)
  If m_RowCount > UBound(m_Id) Then
    ReDim Preserve m_Id(0 To ((m_RowCount * 2) - 1))
    ReDim Preserve m_Level(0 To ((m_RowCount * 2) - 1))
    ReDim Preserve m_Has(0 To ((m_RowCount * 2) - 1))
  End If
  m_Id(m_RowCount) = Id
  m_Level(m_RowCount) = Level
  m_Has(m_RowCount) = has
  m_RowCount = (m_RowCount + 1)
  w = ((((Level * INDENT) + GLYPH_WIDTH) + (DrawTextWidth(t, m_Font) \ Screen.TwipsPerPixelX)) + (MARK_SIZE + 14))
  If w > m_TextWidth Then m_TextWidth = w
  If (Not has) Or (Not IsOpen(Id)) Then Exit Sub
  RaiseEvent GetChildren(Id, ids, n)
  For i = 0 To (n - 1)
    AddRows ids(i), (Level + 1)
  Next i
End Sub

Private Function IsOpen(ByVal Id As Long) As Boolean
  If Id <= UBound(m_Open) Then IsOpen = (m_Open(Id) <> 0)
End Function

Private Sub SetOpen(ByVal Id As Long, ByVal Value As Boolean)
  If Id > UBound(m_Open) Then ReDim Preserve m_Open(0 To (Id * 2))
  m_Open(Id) = IIf(Value, 1, 0)
End Sub

Public Property Get SelectedId() As Long
  SelectedId = m_Sel
End Property

'Selects a folder and opens every folder it is in: Ancestors(0 To Count - 1), in any order.
Public Sub SelectId(ByVal Id As Long, Ancestors() As Long, ByVal Count As Long)
  Dim i As Long, changed As Boolean
  For i = 0 To (Count - 1)
    If Not IsOpen(Ancestors(i)) Then
      SetOpen Ancestors(i), True
      changed = True
    End If
  Next i
  m_Sel = Id
  If changed Then Rebuild
  EnsureVisible RowOf(Id)
End Sub

Private Function RowOf(ByVal Id As Long) As Long
  Dim i As Long
  RowOf = -1
  For i = 0 To (m_RowCount - 1)
    If m_Id(i) = Id Then
      RowOf = i
      Exit Function
    End If
  Next i
End Function

Private Sub EnsureVisible(ByVal Row As Long)
  If Row >= 0 Then
    Layout
    If Row < m_Top Then
      m_Top = Row
    ElseIf Row >= (m_Top + m_VisibleRows) Then
      m_Top = ((Row - m_VisibleRows) + 1)
    End If
  End If
  Refresh
End Sub

Private Sub SelectRow(ByVal Row As Long)
  If (Row < 0) Or (Row >= m_RowCount) Then Exit Sub
  If m_Id(Row) = m_Sel Then
    EnsureVisible Row
    Exit Sub
  End If
  m_Sel = m_Id(Row)
  EnsureVisible Row
  RaiseEvent SelectionChanged
End Sub

'Opens or closes a row. A selected folder that disappears with it hands the selection to this row.
Private Sub Toggle(ByVal Row As Long)
  Dim id As Long
  If (Row < 0) Or (Row >= m_RowCount) Then Exit Sub
  If Not m_Has(Row) Then Exit Sub
  id = m_Id(Row)
  SetOpen id, (Not IsOpen(id))
  Rebuild
  If RowOf(m_Sel) < 0 Then SelectRow Row
End Sub

'The mouse wheel: Notches as modWindow gives them.
Public Sub Wheel(ByVal Notches As Double)
  If m_ShowV Then sbV.Wheel Notches
End Sub

'The folder at a place on the screen, or -1.
Public Function IdAt(ByVal ScreenX As Long, ByVal ScreenY As Long) As Long
  Dim p As FT_POINT, r As Long
  IdAt = -1
  Call FT_ClientToScreen(UserControl.hWnd, p)
  Layout
  r = RowAt((ScreenX - p.X), (ScreenY - p.Y))
  If r >= 0 Then IdAt = m_Id(r)
End Function

Public Property Get hWnd() As Long
  hWnd = UserControl.hWnd
End Property

'--- Layout and drawing ---

Private Sub Layout()
  Dim k As Long, w As Long, h As Long, m As Long
  m_W = (UserControl.ScaleWidth \ Screen.TwipsPerPixelX)
  m_H = (UserControl.ScaleHeight \ Screen.TwipsPerPixelY)
  m_ShowV = False
  m_ShowH = False
  'Each scroll bar takes room and may make the other one necessary.
  For k = 1 To 3
    w = (m_W - 2)
    If m_ShowV Then w = (w - BAR_SIZE)
    h = (m_H - 2)
    If m_ShowH Then h = (h - BAR_SIZE)
    m_ShowH = (m_TextWidth > w)
    m_ShowV = (m_RowCount > (h \ ROW_HEIGHT))
  Next k
  w = (m_W - 2)
  If m_ShowV Then w = (w - BAR_SIZE)
  h = (m_H - 2)
  If m_ShowH Then h = (h - BAR_SIZE)
  If w < 1 Then w = 1
  If h < 1 Then h = 1
  m_Right = (1 + w)
  m_Bottom = (1 + h)
  m_VisibleRows = (h \ ROW_HEIGHT)
  If m_VisibleRows < 1 Then m_VisibleRows = 1
  m = (m_RowCount - m_VisibleRows)
  If m < 0 Then m = 0
  If m_Top > m Then m_Top = m
  If m_Top < 0 Then m_Top = 0
  If m_ScrollX > (m_TextWidth - w) Then m_ScrollX = (m_TextWidth - w)
  If m_ScrollX < 0 Then m_ScrollX = 0
  If UserControl.Ambient.UserMode = False Then Exit Sub
  m_Updating = True
  If m_ShowV Then
    MoveBar sbV, m_Right, 1, BAR_SIZE, h
    sbV.Max = m
    sbV.LargeChange = m_VisibleRows
    sbV.Value = m_Top
  End If
  'Compared with what was set, not with Visible: that is False when the view around the control is hidden.
  If m_BarV <> m_ShowV Then sbV.Visible = m_ShowV
  m_BarV = m_ShowV
  If m_ShowH Then
    MoveBar sbH, 1, m_Bottom, w, BAR_SIZE
    sbH.Max = (m_TextWidth - w)
    sbH.LargeChange = w
    sbH.SmallChange = 20
    sbH.Value = m_ScrollX
  End If
  If m_BarH <> m_ShowH Then sbH.Visible = m_ShowH
  m_BarH = m_ShowH
  m_Updating = False
End Sub

Private Sub MoveBar(Ctl As Object, ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal H As Long)
  Dim pX As Long, pY As Long
  pX = Screen.TwipsPerPixelX
  pY = Screen.TwipsPerPixelY
  If (Ctl.Left <> (X * pX)) Or (Ctl.Top <> (Y * pY)) Or (Ctl.Width <> (W * pX)) Or (Ctl.Height <> (H * pY)) Then
    Ctl.Move (X * pX), (Y * pY), (W * pX), (H * pY)
  End If
End Sub

Public Sub Refresh()
  Dim i As Long, r As Long, x As Long, y As Long, pX As Long, pY As Long, back As Long, fore As Long, dim2 As Long
  Dim t As String, has As Boolean, mark As Boolean, isSel As Boolean, th As Long, s As String
  If DrawEnsure(m_Buffer, UserControl.hWnd, UserControl.ScaleWidth, UserControl.ScaleHeight, COLOR_BACKGROUND) = False Then Exit Sub
  Layout
  pX = Screen.TwipsPerPixelX
  pY = Screen.TwipsPerPixelY
  th = (DrawTextHeight(m_Font) \ pY)
  DrawClear m_Buffer, COLOR_BACKGROUND
  s = ("Tree: top " & CStr(m_Top) & " of " & CStr(m_RowCount))
  For i = 0 To m_VisibleRows
    r = (m_Top + i)
    If r >= m_RowCount Then Exit For
    y = (1 + (i * ROW_HEIGHT))
    mark = False
    RaiseEvent GetFolder(m_Id(r), t, has, mark)
    isSel = (m_Id(r) = m_Sel)
    s = (s & vbLf & CStr(r) & vbTab & t & vbTab & CStr(m_Level(r)) & IIf(m_Has(r), IIf(IsOpen(m_Id(r)), "-", "+"), "") & IIf(isSel, (vbTab & "selected"), ""))
    back = -1
    If isSel Then
      back = COLOR_BUTTON_HOVER
    ElseIf r = m_HotRow Then
      back = COLOR_CONTROLS
    End If
    If back <> -1 Then FillPx 1, y, (m_Right - 1), ((y + ROW_HEIGHT) - 1), back
    fore = IIf(isSel, COLOR_TEXT_HOVER, COLOR_TEXT)
    dim2 = IIf(isSel Or (r = m_HotRow), COLOR_TEXT, COLOR_TEXT_DISABLED)
    x = ((1 + (m_Level(r) * INDENT)) - m_ScrollX)
    If m_Has(r) Then DrawText m_Buffer, ((x + 5) * pX), ((y + ((ROW_HEIGHT - th) \ 2)) * pY), IIf(IsOpen(m_Id(r)), "-", "+"), m_Font, dim2
    DrawText m_Buffer, ((x + GLYPH_WIDTH) * pX), ((y + ((ROW_HEIGHT - th) \ 2)) * pY), t, m_Font, fore
    If mark Then
      If back = -1 Then back = COLOR_BACKGROUND
      FillPx (m_Right - (MARK_SIZE + 9)), y, (m_Right - 1), ((y + ROW_HEIGHT) - 1), back
      FillPx (m_Right - (MARK_SIZE + 5)), (y + ((ROW_HEIGHT - MARK_SIZE) \ 2)), (m_Right - 6), (((y + ((ROW_HEIGHT - MARK_SIZE) \ 2)) + MARK_SIZE) - 1), COLOR_GREEN
    End If
    If isSel And m_HasFocus Then DrawFrame m_Buffer, pX, (y * pY), ((m_Right - 1) * pX), (((y + ROW_HEIGHT) - 1) * pY), COLOR_OUTLINE_LIGHT
  Next i
  If m_ShowH Then FillPx 1, m_Bottom, (m_W - 2), (m_H - 2), COLOR_CONTROLS
  If m_ShowV Then FillPx m_Right, 1, (m_W - 2), (m_H - 2), COLOR_CONTROLS
  DrawFrame m_Buffer, 0, 0, (UserControl.ScaleWidth - pX), (UserControl.ScaleHeight - pY), COLOR_OUTLINE_LIGHT
  DrawPresent m_Buffer
  'For the tests in the VM (modWindow.SetHiddenText): per row its number, text, level and + or -.
  If s <> m_State Then
    m_State = s
    SetHiddenText UserControl.hWnd, m_State
  End If
End Sub

'A filled rectangle in pixels, inclusive.
Private Sub FillPx(ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long, ByVal Color As Long)
  If (X2 < X1) Or (Y2 < Y1) Then Exit Sub
  DrawFill m_Buffer, (X1 * Screen.TwipsPerPixelX), (Y1 * Screen.TwipsPerPixelY), (X2 * Screen.TwipsPerPixelX), (Y2 * Screen.TwipsPerPixelY), Color
End Sub

'--- The mouse (pixels) ---

'The row at (X, Y), or -1.
Private Function RowAt(ByVal X As Long, ByVal Y As Long) As Long
  RowAt = -1
  If (X < 1) Or (X >= m_Right) Or (Y < 1) Or (Y >= m_Bottom) Then Exit Function
  RowAt = (m_Top + ((Y - 1) \ ROW_HEIGHT))
  If RowAt >= m_RowCount Then RowAt = -1
End Function

Private Sub HandleDown(ByVal MouseButton As MouseClientButton, ByVal X As Long, ByVal Y As Long)
  Dim r As Long, gx As Long, dbl As Boolean, t As Double
  On Error Resume Next
  UserControl.SetFocus
  On Error GoTo 0
  Layout
  r = RowAt(X, Y)
  If MouseButton = mcbRight Then
    If r >= 0 Then SelectRow r
    m_RightRow = r
    m_RightDown = True
    Exit Sub
  End If
  If r < 0 Then Exit Sub
  gx = ((1 + (m_Level(r) * INDENT)) - m_ScrollX)
  If m_Has(r) And (X >= gx) And (X < (gx + GLYPH_WIDTH)) Then
    Toggle r
    Exit Sub
  End If
  t = (CDbl(FT_GetTickCount()) - CDbl(m_LastClickTime))
  If t < 0 Then t = (t + 4294967296#)
  dbl = ((r = m_LastClickRow) And (t <= FT_GetDoubleClickTime()))
  SelectRow r
  If dbl Then
    m_LastClickRow = -1
    Toggle r
  Else
    m_LastClickRow = r
    m_LastClickTime = FT_GetTickCount()
  End If
End Sub

Private Sub HandleMove(ByVal X As Long, ByVal Y As Long)
  Dim r As Long
  r = RowAt(X, Y)
  If r = m_HotRow Then Exit Sub
  m_HotRow = r
  Refresh
End Sub

Private Sub HandleUp(ByVal MouseButton As MouseClientButton, ByVal X As Long, ByVal Y As Long)
  Dim p As FT_POINT
  If (MouseButton <> mcbRight) Or (Not m_RightDown) Then Exit Sub
  m_RightDown = False
  If (m_RightRow < 0) Or (m_RightRow >= m_RowCount) Then Exit Sub
  p.X = X
  p.Y = Y
  Call FT_ClientToScreen(UserControl.hWnd, p)
  RaiseEvent ItemRightClick(m_Id(m_RightRow), p.X, p.Y)
End Sub

Private Sub IMouseClient_MouseEnter()
End Sub

Private Sub IMouseClient_MouseExit()
  If m_HotRow = -1 Then Exit Sub
  m_HotRow = -1
  Refresh
End Sub

Private Sub IMouseClient_MouseMove(ByVal X As Long, ByVal Y As Long)
  HandleMove X, Y
End Sub

Private Sub IMouseClient_MouseDown(ByVal MouseButton As MouseClientButton, ByVal X As Long, ByVal Y As Long)
  HandleDown MouseButton, X, Y
End Sub

Private Sub IMouseClient_MouseUp(ByVal MouseButton As MouseClientButton, ByVal X As Long, ByVal Y As Long)
  HandleUp MouseButton, X, Y
End Sub

Private Sub IMouseClient_Click()
End Sub

'Own mouse handling, used when modMouse is not available (IDE).
Private Sub UserControl_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
  If m_MouseModule Then Exit Sub
  HandleDown IIf(Button = vbRightButton, mcbRight, mcbLeft), (X \ Screen.TwipsPerPixelX), (Y \ Screen.TwipsPerPixelY)
End Sub

Private Sub UserControl_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
  If m_MouseModule Then Exit Sub
  HandleMove (X \ Screen.TwipsPerPixelX), (Y \ Screen.TwipsPerPixelY)
End Sub

Private Sub UserControl_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
  If m_MouseModule Then Exit Sub
  HandleUp IIf(Button = vbRightButton, mcbRight, mcbLeft), (X \ Screen.TwipsPerPixelX), (Y \ Screen.TwipsPerPixelY)
End Sub

'--- The keyboard ---

Private Sub UserControl_KeyDown(KeyCode As Integer, Shift As Integer)
  HandleKey KeyCode, Shift
End Sub

'The scroll bars take the focus when they are shown (as in ListView.ctl): they pass every key here first.
Private Sub sbV_KeyDown(KeyCode As Integer, Shift As Integer)
  HandleKey KeyCode, Shift
  KeyCode = 0
End Sub

Private Sub sbH_KeyDown(KeyCode As Integer, Shift As Integer)
  HandleKey KeyCode, Shift
  KeyCode = 0
End Sub

Private Sub HandleKey(KeyCode As Integer, Shift As Integer)
  Dim r As Long, n As Long, i As Long
  If KeyCode = 0 Then Exit Sub
  r = RowOf(m_Sel)
  If (r < 0) Or ((Shift And (vbCtrlMask Or vbAltMask)) <> 0) Then
    RaiseEvent KeyDown(KeyCode, Shift)
    Exit Sub
  End If
  n = r
  Layout
  Select Case KeyCode
    Case vbKeyUp
      n = (r - 1)
    Case vbKeyDown
      n = (r + 1)
    Case vbKeyPageUp
      n = (r - (m_VisibleRows - 1))
    Case vbKeyPageDown
      n = (r + (m_VisibleRows - 1))
    Case vbKeyHome
      n = 0
    Case vbKeyEnd
      n = (m_RowCount - 1)
    Case vbKeyRight, vbKeyAdd
      If m_Has(r) And (Not IsOpen(m_Id(r))) Then
        Toggle r
      ElseIf (KeyCode = vbKeyRight) And m_Has(r) Then
        n = (r + 1)
      End If
    Case vbKeyLeft, vbKeySubtract
      If m_Has(r) And IsOpen(m_Id(r)) Then
        Toggle r
      ElseIf (KeyCode = vbKeyLeft) And (m_Level(r) > 0) Then
        For i = (r - 1) To 0 Step -1
          If m_Level(i) < m_Level(r) Then Exit For
        Next i
        n = i
      End If
    Case Else
      RaiseEvent KeyDown(KeyCode, Shift)
      Exit Sub
  End Select
  KeyCode = 0
  If n < 0 Then n = 0
  If n >= m_RowCount Then n = (m_RowCount - 1)
  If n <> r Then SelectRow n
End Sub

'--- The scroll bars ---

Private Sub sbV_Change()
  If m_Updating Then Exit Sub
  m_Top = sbV.Value
  Refresh
End Sub

Private Sub sbV_Scroll()
  sbV_Change
End Sub

Private Sub sbH_Change()
  If m_Updating Then Exit Sub
  m_ScrollX = sbH.Value
  Refresh
End Sub

Private Sub sbH_Scroll()
  sbH_Change
End Sub

'--- The control ---

Private Sub UserControl_Initialize()
  Set m_Font = New StdFont
  m_Font.Name = "Consolas"
  m_Font.Size = 9
  m_Root = -1
  m_Sel = -1
  m_HotRow = -1
  m_LastClickRow = -1
  ReDim m_Open(0 To 255)
End Sub

Private Sub UserControl_ReadProperties(PropBag As PropertyBag)
  If m_MouseModule Or (UserControl.Ambient.UserMode = False) Then Exit Sub
  m_MouseModule = MouseRegister(UserControl.hWnd, Me)
End Sub

Private Sub UserControl_EnterFocus()
  m_HasFocus = True
  Refresh
End Sub

Private Sub UserControl_ExitFocus()
  m_HasFocus = False
  Refresh
End Sub

Private Sub UserControl_Resize()
  Refresh
End Sub

Private Sub UserControl_Show()
  Refresh
End Sub

Private Sub UserControl_Paint()
  If DrawIsCurrent(m_Buffer, UserControl.ScaleWidth, UserControl.ScaleHeight) Then
    DrawPresent m_Buffer
  Else
    Refresh
  End If
End Sub

Private Sub UserControl_Terminate()
  If m_MouseModule = True Then MouseUnregister UserControl.hWnd
  DrawFree m_Buffer
End Sub
