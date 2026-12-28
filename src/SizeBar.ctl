VERSION 5.00
Begin VB.UserControl SizeBar
   AutoRedraw      =   0   'False
   BackColor       =   &H00202020&
   ClientHeight    =   225
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4000
   ScaleHeight     =   225
   ScaleWidth      =   4000
End
Attribute VB_Name = "SizeBar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'A bar that shows a share of a whole (0 to 1) in Color, as the bars of Design.md, section 5: the empty part in
'COLOR_CONTROLS and a one-pixel light edge. The program chooses the color (LoadColor in modText.bas).

Dim m_Buffer As DRAW_BUFFER
Dim m_Share As Double
Dim m_Color As Long

Public Sub SetShare(ByVal Share As Double, ByVal Color As Long)
  If Share < 0 Then Share = 0
  If Share > 1 Then Share = 1
  m_Share = Share
  m_Color = Color
  Refresh
End Sub

Public Sub Refresh()
  Dim w As Long, r As Long, b As Long
  If DrawEnsure(m_Buffer, UserControl.hWnd, UserControl.ScaleWidth, UserControl.ScaleHeight, COLOR_CONTROLS) = False Then Exit Sub
  r = (UserControl.ScaleWidth - Screen.TwipsPerPixelX)
  b = (UserControl.ScaleHeight - Screen.TwipsPerPixelY)
  DrawClear m_Buffer, COLOR_CONTROLS
  w = CLng(r * m_Share)
  If w >= Screen.TwipsPerPixelX Then DrawFill m_Buffer, 0, 0, w, b, m_Color
  DrawFrame m_Buffer, 0, 0, r, b, COLOR_OUTLINE_LIGHT
  DrawPresent m_Buffer
End Sub

Private Sub UserControl_Resize()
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
  DrawFree m_Buffer
End Sub
