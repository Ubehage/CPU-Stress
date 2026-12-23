VERSION 5.00
Begin VB.UserControl CPUView 
   AutoRedraw      =   0   'False
   BackColor       =   &H00202020&
   ClientHeight    =   3600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4800
   EditAtDesignTime=   -1  'True
   BeginProperty Font 
      Name            =   "Segoe UI"
      Size            =   11.25
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   ForeColor       =   &H00E0E0E0&
   ScaleHeight     =   3600
   ScaleWidth      =   4800
End
Attribute VB_Name = "CPUView"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Implements IMouseClient

Private Const PROPNAME_AUTOUPDATE As String = "AutoUpdate"
Private Const PROPNAME_UPDATEINTERVAL As String = "UpdateInterval"
Private Const PROPNAME_AUTOSIZE As String = "AutoSize"

Private Const CPU_UPDATE_INTERVAL As Long = 1000

Private Const CPUVIEW_TITLE As String = "CPU Overview"

Private Const TOP_INDENT As Long = 23
Private Const KERNEL_PIXEL_WIDTH As Long = 20
Private Const KERNEL_PIXEL_HEIGHT As Long = 40
Private Const KERNEL_PIXEL_SPACING As Long = 7
Private Const KERNEL_PIXEL_INDENT = 5
Private Const PACKAGE_PIXEL_PAD As Long = 4   'Space between a package frame and its cores.
Private Const CORE_PIXEL_GAP As Long = 6      'Space between core tiles.
Private Const CORE_PIXEL_PAD As Long = 3      'Space between a core tile's edge and its bars.
Private Const BAR_PIXEL_GAP As Long = 2       'Space between the bars of one core.

Private Const HISTORY_STORE As Long = 1024    'Load samples kept per logical processor (one per pixel column).
Private Const NEWEST_PX As Long = 3           'Width of the newest sample's column: 3 times a sample's (owner, 2026-12-06).
Private Const GRAPH_MIN_PX As Long = 12       'Narrower bars show only the newest sample.

Private Const PDH_FMT_DOUBLE As Long = &H200

Public Enum CPUView_Autosize
  NoAutoSize = &H0
  FixedSize = &H1
  ViewAutoSize = &H2
End Enum

Private Type PDH_FMT_COUNTERVALUE
  CStatus As Long
  Padding As Long
  DoubleValue As Double
End Type

Private Declare Function PdhOpenQuery Lib "pdh.dll" Alias "PdhOpenQueryA" (ByVal dataSource As String, ByVal userData As Long, query As Long) As Long
Private Declare Function PdhAddCounter Lib "pdh.dll" Alias "PdhAddEnglishCounterA" (ByVal query As Long, ByVal counterPath As String, ByVal userData As Long, ByRef Counter As Long) As Long
Private Declare Function PdhCollectQueryData Lib "pdh.dll" (ByVal query As Long) As Long
Private Declare Function PdhGetFormattedCounterValue Lib "pdh.dll" (ByVal Counter As Long, ByVal format As Long, lpdwType As Long, ByRef Value As PDH_FMT_COUNTERVALUE) As Long
Private Declare Function PdhCloseQuery Lib "pdh.dll" (ByVal query As Long) As Long

'GDI drawing on a memory DC (the control has AutoRedraw = False). Everything is drawn into the memory
'bitmap and then copied to the window with BitBlt, either the changed bar or the whole view.
Private Type GDI_SIZE
  cx As Long
  cy As Long
End Type

Private Const SRCCOPY As Long = &HCC0020
Private Const TRANSPARENT_BK As Long = 1
Private Const LOGPIXELSY As Long = 90
Private Const FW_NORMAL As Long = 400
Private Const FW_BOLD As Long = 700
Private Const MAX_BRUSHES As Long = 48
Private Const PINFAIL_EDGE_PX As Long = 3  'Width of the edge on a processor that could not be used (CPUIsPinFailed).

Private Declare Function GetDC Lib "user32" (ByVal hWnd As Long) As Long
Private Declare Function ReleaseDC Lib "user32" (ByVal hWnd As Long, ByVal hDC As Long) As Long
Private Declare Function FillRect Lib "user32" (ByVal hDC As Long, lpRect As RECT, ByVal hBrush As Long) As Long
Private Declare Function FrameRect Lib "user32" (ByVal hDC As Long, lpRect As RECT, ByVal hBrush As Long) As Long
Private Declare Function CreateCompatibleDC Lib "gdi32" (ByVal hDC As Long) As Long
Private Declare Function CreateCompatibleBitmap Lib "gdi32" (ByVal hDC As Long, ByVal nWidth As Long, ByVal nHeight As Long) As Long
Private Declare Function SelectObject Lib "gdi32" (ByVal hDC As Long, ByVal hObject As Long) As Long
Private Declare Function DeleteObject Lib "gdi32" (ByVal hObject As Long) As Long
Private Declare Function DeleteDC Lib "gdi32" (ByVal hDC As Long) As Long
Private Declare Function BitBlt Lib "gdi32" (ByVal hDestDC As Long, ByVal X As Long, ByVal Y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal hSrcDC As Long, ByVal xSrc As Long, ByVal ySrc As Long, ByVal dwRop As Long) As Long
Private Declare Function CreateSolidBrush Lib "gdi32" (ByVal crColor As Long) As Long
Private Declare Function CreateFont Lib "gdi32" Alias "CreateFontA" (ByVal nHeight As Long, ByVal nWidth As Long, ByVal nEscapement As Long, ByVal nOrientation As Long, ByVal fnWeight As Long, ByVal fdwItalic As Long, ByVal fdwUnderline As Long, ByVal fdwStrikeOut As Long, ByVal fdwCharSet As Long, ByVal fdwOutputPrecision As Long, ByVal fdwClipPrecision As Long, ByVal fdwQuality As Long, ByVal fdwPitchAndFamily As Long, ByVal lpszFace As String) As Long
Private Declare Function TextOut Lib "gdi32" Alias "TextOutA" (ByVal hDC As Long, ByVal X As Long, ByVal Y As Long, ByVal lpString As String, ByVal nCount As Long) As Long
Private Declare Function GetTextExtentPoint32 Lib "gdi32" Alias "GetTextExtentPoint32A" (ByVal hDC As Long, ByVal lpsz As String, ByVal cbString As Long, lpSize As GDI_SIZE) As Long
Private Declare Function SetBkMode Lib "gdi32" (ByVal hDC As Long, ByVal nBkMode As Long) As Long
Private Declare Function SetTextColor Lib "gdi32" (ByVal hDC As Long, ByVal crColor As Long) As Long
Private Declare Function GetDeviceCaps Lib "gdi32" (ByVal hDC As Long, ByVal nIndex As Long) As Long
Private Declare Function MulDiv Lib "kernel32" (ByVal nNumber As Long, ByVal nNumerator As Long, ByVal nDenominator As Long) As Long

Private Enum ViewFont
  vfTitle = 0     'FONT_MAIN, FONTSIZE_MAIN, bold
  vfCPUName = 1   'FONT_SECONDARY, FONTSIZE_SECONDARY, bold
  vfLoad = 2      'FONT_SECONDARY, FONTSIZE_SECONDARY
End Enum

Private Enum BarShade
  bsNormal = 0
  bsHover = 1
  bsPressed = 2
End Enum

Dim m_AutoUpdate As Boolean
Dim m_UpdateInterval As Long
Dim m_AutoSize As CPUView_Autosize

Dim cpuRECTs() As RECT      'Per logical processor (1-based): its bar.
Dim CoreRECTs() As RECT     'Per physical core: its tile.
Dim PackageRECTs() As RECT  'Per package: its frame.
Dim MaxThreadsPerCore As Long
Dim HasGroupLayout As Boolean 'CoreRECTs/PackageRECTs are allocated.
Dim CPULoad() As Double
Dim History() As Single     'Load history, HISTORY_STORE slots per logical processor: ((CPU - 1) * HISTORY_STORE) + slot.
Dim HistHead As Long        'Slot the next sample goes to (the same for all processors).
Dim HistCount As Long       'Valid samples, 0 to HISTORY_STORE.
Dim CPUBusy() As Boolean
Dim CPUHibernating() As Boolean
Dim CPUPinFailed() As Boolean  'The processor's worker could not be pinned to it: a thick COLOR_PINFAIL edge until the main window clears it.
Dim CPUScript() As Boolean    'The processor has a user script assigned: its bar gets the "S" tag.

Dim ViewCols As Long
Dim ViewRows As Long
Dim ViewTop As Long

Dim m_IsCapturing As Boolean
Dim m_IsHovering As Boolean
Dim m_HoverIndex As Long
Dim m_IsPressed As Boolean
Dim m_MouseIsDown As Boolean
Dim m_PressedIndex As Long
Dim m_ReleasedIndex As Long  'Bar under the cursor at the last MouseUp from modMouse.
Dim m_RightIndex As Long     'Bar under the cursor when the right button went down.
Dim m_MouseModule As Boolean 'modMouse handles the mouse (False in the IDE: the UserControl_Mouse* code below does).

Dim m_DisplayCPUName As String

Dim FixedWindowSize As POINTAPI
Dim LoadTextSize As Long

Dim gQuery As Long
Dim gCounters() As Long
Dim gHasData As Boolean
Dim gOpen As Boolean

Dim m_MemDC As Long         'Memory DC holding the whole view.
Dim m_MemBmp As Long
Dim m_OldBmp As Long
Dim m_OldFont As Long
Dim m_BufW As Long          'Size of the memory bitmap in pixels.
Dim m_BufH As Long
Dim m_Fonts(0 To 2) As Long
Dim m_BrushColor(0 To (MAX_BRUSHES - 1)) As Long
Dim m_Brush(0 To (MAX_BRUSHES - 1)) As Long
Dim m_BrushCount As Long
Dim m_Batch As Boolean      'True while Refresh draws everything; single bars are then not copied one by one.

Dim WithEvents UpdateTimer As CPUTimer
Attribute UpdateTimer.VB_VarHelpID = -1

Public Event Click(Index As Long)
Public Event RightClick(Index As Long)  'Right button pressed and released on the same bar.

Public Property Get AutoUpdate() As Boolean
  AutoUpdate = m_AutoUpdate
End Property
Public Property Get UpdateInterval() As Long
  UpdateInterval = m_UpdateInterval
End Property
Public Property Get AutoSizeView() As CPUView_Autosize
  AutoSizeView = m_AutoSize
End Property
Public Property Get CPUIsBusy(Index As Long) As Boolean
  If (Index < 1 Or Index > TotalCores) Then Exit Property
  CPUIsBusy = CPUBusy(Index)
End Property
Public Property Get CPUIsHibernating(Index As Long) As Boolean
  If (Index < 1 Or Index > TotalCores) Then Exit Property
  CPUIsHibernating = CPUHibernating(Index)
End Property
Public Property Get CPUIsPinFailed(Index As Long) As Boolean
  If (Index < 1 Or Index > TotalCores) Then Exit Property
  CPUIsPinFailed = CPUPinFailed(Index)
End Property
'The control's window (the popup menu needs it: a click on the view only closes the menu).
Public Property Get hWnd() As Long
  hWnd = UserControl.hWnd
End Property
Public Property Get CPUHasScript(Index As Long) As Boolean
  If (Index < 1 Or Index > TotalCores) Then Exit Property
  CPUHasScript = CPUScript(Index)
End Property
Public Property Let AutoUpdate(New_AutoUpdate As Boolean)
  If m_AutoUpdate = New_AutoUpdate Then Exit Property
  m_AutoUpdate = New_AutoUpdate
  UserControl.PropertyChanged PROPNAME_AUTOUPDATE
  ShiftAutoUpdate
End Property
Public Property Let UpdateInterval(New_UpdateInterval As Long)
  If (m_UpdateInterval = New_UpdateInterval Or New_UpdateInterval = 0) Then Exit Property
  m_UpdateInterval = New_UpdateInterval
  UserControl.PropertyChanged PROPNAME_UPDATEINTERVAL
  If Not UpdateTimer Is Nothing Then UpdateTimer.Interval = m_UpdateInterval
End Property
Public Property Let AutoSizeView(New_AutoSize As CPUView_Autosize)
  If m_AutoSize = New_AutoSize Then Exit Property
  m_AutoSize = New_AutoSize
  UserControl.PropertyChanged PROPNAME_AUTOSIZE
  DoAutoSize
End Property
Public Property Let CPUIsBusy(Index As Long, New_Busy As Boolean)
  If (Index < 1 Or Index > TotalCores) Then Exit Property
  If CPUBusy(Index) = New_Busy Then Exit Property
  CPUBusy(Index) = New_Busy
  DrawCPURect Index
End Property
Public Property Let CPUIsHibernating(Index As Long, New_Hibernating As Boolean)
  If (Index < 1 Or Index > TotalCores) Then Exit Property
  If CPUHibernating(Index) = New_Hibernating Then Exit Property
  CPUHibernating(Index) = New_Hibernating
  DrawCPURect Index
End Property
Public Property Let CPUIsPinFailed(Index As Long, New_PinFailed As Boolean)
  If (Index < 1 Or Index > TotalCores) Then Exit Property
  If CPUPinFailed(Index) = New_PinFailed Then Exit Property
  CPUPinFailed(Index) = New_PinFailed
  DrawCPURect Index
End Property

Public Property Let CPUHasScript(Index As Long, New_HasScript As Boolean)
  If (Index < 1 Or Index > TotalCores) Then Exit Property
  If CPUScript(Index) = New_HasScript Then Exit Property
  CPUScript(Index) = New_HasScript
  DrawCPURect Index
End Property

Public Sub Refresh(Optional FullRefresh As Boolean = False)
  If EnsureBuffer() = False Then Exit Sub
  m_Batch = True
  FillTw 0, 0, (UserControl.ScaleWidth - Screen.TwipsPerPixelX), (UserControl.ScaleHeight - Screen.TwipsPerPixelY), UserControl.BackColor
  DrawBorderAndTitle
  DrawCPUName
  DrawGroupFrames
  DrawCPURects True
  m_Batch = False
  PresentPx 0, 0, m_BufW, m_BufH
End Sub

'Package frames and core tiles behind the bars.
Private Sub DrawGroupFrames()
  Dim i As Long
  If HasGroupLayout = False Then Exit Sub
  For i = LBound(PackageRECTs) To UBound(PackageRECTs)
    With PackageRECTs(i)
      If .Right > .Left Then FrameTw .Left, .Top, .Right, .Bottom, COLOR_OUTLINE
    End With
  Next
  For i = LBound(CoreRECTs) To UBound(CoreRECTs)
    With CoreRECTs(i)
      If .Right > .Left Then FillTw .Left, .Top, .Right, .Bottom, COLOR_CONTROLS
    End With
  Next
End Sub

'--- GDI helpers. Coordinates in twips are inclusive (like VB's Line ... B/BF) and are converted to
'--- pixels here; the layout code keeps working in twips.

Private Function TwToPxX(Twips As Long) As Long
  TwToPxX = ((Twips + (Screen.TwipsPerPixelX \ 2)) \ Screen.TwipsPerPixelX)
End Function

Private Function TwToPxY(Twips As Long) As Long
  TwToPxY = ((Twips + (Screen.TwipsPerPixelY \ 2)) \ Screen.TwipsPerPixelY)
End Function

Private Sub GetPxRect(X1 As Long, Y1 As Long, X2 As Long, Y2 As Long, r As RECT)
  r.Left = TwToPxX(X1)
  r.Top = TwToPxY(Y1)
  r.Right = (TwToPxX(X2) + 1)
  r.Bottom = (TwToPxY(Y2) + 1)
End Sub

Private Sub FillTw(X1 As Long, Y1 As Long, X2 As Long, Y2 As Long, Color As Long)
  Dim r As RECT
  If m_MemDC = 0 Then Exit Sub
  GetPxRect X1, Y1, X2, Y2, r
  Call FillRect(m_MemDC, r, GetBrush(Color))
End Sub

Private Sub FrameTw(X1 As Long, Y1 As Long, X2 As Long, Y2 As Long, Color As Long)
  Dim r As RECT
  If m_MemDC = 0 Then Exit Sub
  GetPxRect X1, Y1, X2, Y2, r
  Call FrameRect(m_MemDC, r, GetBrush(Color))
End Sub

'Draws Text with its top-left corner at (X, Y) in twips. Returns the text height in twips.
Private Function TextTw(X As Long, Y As Long, Text As String, FontIndex As ViewFont, Color As Long) As Long
  Dim s As GDI_SIZE
  If m_MemDC = 0 Then Exit Function
  SelectViewFont FontIndex
  Call SetTextColor(m_MemDC, Color)
  Call TextOut(m_MemDC, TwToPxX(X), TwToPxY(Y), Text, Len(Text))
  Call GetTextExtentPoint32(m_MemDC, Text, Len(Text), s)
  TextTw = (s.cy * Screen.TwipsPerPixelY)
End Function

'Size of Text in twips.
Private Function TextSizeTw(Text As String, FontIndex As ViewFont) As POINTAPI
  Dim s As GDI_SIZE
  If m_MemDC = 0 Then Exit Function
  SelectViewFont FontIndex
  Call GetTextExtentPoint32(m_MemDC, Text, Len(Text), s)
  TextSizeTw.X = (s.cx * Screen.TwipsPerPixelX)
  TextSizeTw.Y = (s.cy * Screen.TwipsPerPixelY)
End Function

Private Sub SelectViewFont(FontIndex As ViewFont)
  Dim hOld As Long
  If m_Fonts(FontIndex) = 0 Then CreateViewFonts
  hOld = SelectObject(m_MemDC, m_Fonts(FontIndex))
  If m_OldFont = 0 Then m_OldFont = hOld
End Sub

Private Sub CreateViewFonts()
  Dim hScreen As Long, dpi As Long
  hScreen = GetDC(0)
  dpi = GetDeviceCaps(hScreen, LOGPIXELSY)
  Call ReleaseDC(0, hScreen)
  If dpi <= 0 Then dpi = 96
  If m_Fonts(vfTitle) = 0 Then m_Fonts(vfTitle) = CreateFont(-MulDiv(FONTSIZE_MAIN, dpi, 72), 0, 0, 0, FW_BOLD, 0, 0, 0, 0, 0, 0, 0, 0, FONT_MAIN)
  If m_Fonts(vfCPUName) = 0 Then m_Fonts(vfCPUName) = CreateFont(-MulDiv(FONTSIZE_SECONDARY, dpi, 72), 0, 0, 0, FW_BOLD, 0, 0, 0, 0, 0, 0, 0, 0, FONT_SECONDARY)
  If m_Fonts(vfLoad) = 0 Then m_Fonts(vfLoad) = CreateFont(-MulDiv(FONTSIZE_SECONDARY, dpi, 72), 0, 0, 0, FW_NORMAL, 0, 0, 0, 0, 0, 0, 0, 0, FONT_SECONDARY)
End Sub

'One solid brush per color, created on first use and kept until the control terminates.
Private Function GetBrush(Color As Long) As Long
  Dim i As Long
  For i = 0 To (m_BrushCount - 1)
    If m_BrushColor(i) = Color Then
      GetBrush = m_Brush(i)
      Exit Function
    End If
  Next
  If m_BrushCount >= MAX_BRUSHES Then 'Should not happen (the view uses about 20 colors); recycle the last slot.
    Call DeleteObject(m_Brush(MAX_BRUSHES - 1))
    m_BrushCount = (MAX_BRUSHES - 1)
  End If
  m_BrushColor(m_BrushCount) = Color
  m_Brush(m_BrushCount) = CreateSolidBrush(Color)
  GetBrush = m_Brush(m_BrushCount)
  m_BrushCount = (m_BrushCount + 1)
End Function

'Makes sure the memory bitmap matches the control's size. Returns False if there is nothing to draw on.
Private Function EnsureBuffer() As Boolean
  Dim w As Long, h As Long, hScreen As Long
  w = (UserControl.ScaleWidth \ Screen.TwipsPerPixelX)
  h = (UserControl.ScaleHeight \ Screen.TwipsPerPixelY)
  If (w < 1 Or h < 1) Then Exit Function
  If (m_MemDC <> 0 And w = m_BufW And h = m_BufH) Then
    EnsureBuffer = True
    Exit Function
  End If
  hScreen = GetDC(0)
  If m_MemDC = 0 Then
    m_MemDC = CreateCompatibleDC(hScreen)
    Call SetBkMode(m_MemDC, TRANSPARENT_BK)
  End If
  If m_MemBmp <> 0 Then
    Call SelectObject(m_MemDC, m_OldBmp)
    Call DeleteObject(m_MemBmp)
    m_MemBmp = 0
  End If
  m_MemBmp = CreateCompatibleBitmap(hScreen, w, h)
  Call ReleaseDC(0, hScreen)
  If (m_MemDC = 0 Or m_MemBmp = 0) Then Exit Function
  m_OldBmp = SelectObject(m_MemDC, m_MemBmp)
  m_BufW = w
  m_BufH = h
  EnsureBuffer = True
End Function

'Copies a part of the memory bitmap (in pixels) to the window.
Private Sub PresentPx(X As Long, Y As Long, w As Long, h As Long)
  Dim hWndDC As Long
  If (m_MemDC = 0 Or m_MemBmp = 0 Or m_Batch = True) Then Exit Sub
  hWndDC = GetDC(UserControl.hWnd)
  If hWndDC = 0 Then Exit Sub
  Call BitBlt(hWndDC, X, Y, w, h, m_MemDC, X, Y, SRCCOPY)
  Call ReleaseDC(UserControl.hWnd, hWndDC)
End Sub

Private Sub PresentTw(X1 As Long, Y1 As Long, X2 As Long, Y2 As Long)
  Dim r As RECT
  GetPxRect X1, Y1, X2, Y2, r
  PresentPx r.Left, r.Top, (r.Right - r.Left), (r.Bottom - r.Top)
End Sub

Private Sub FreeGDI()
  Dim i As Long
  If m_MemDC <> 0 Then
    If m_OldFont <> 0 Then Call SelectObject(m_MemDC, m_OldFont)
    If m_OldBmp <> 0 Then Call SelectObject(m_MemDC, m_OldBmp)
  End If
  If m_MemBmp <> 0 Then Call DeleteObject(m_MemBmp)
  If m_MemDC <> 0 Then Call DeleteDC(m_MemDC)
  m_MemBmp = 0: m_MemDC = 0: m_OldBmp = 0: m_OldFont = 0: m_BufW = 0: m_BufH = 0
  For i = 0 To 2
    If m_Fonts(i) <> 0 Then Call DeleteObject(m_Fonts(i))
    m_Fonts(i) = 0
  Next
  For i = 0 To (m_BrushCount - 1)
    Call DeleteObject(m_Brush(i))
  Next
  m_BrushCount = 0
End Sub

Public Sub UpdateView()
  Dim HadData As Boolean
  HadData = gHasData
  GetCPULoads
  If HadData = False Then Exit Sub 'The first read only starts the counters.
  AddHistorySample
  'Every graph moves one sample to the left, so all bars are redrawn and copied to the window at once.
  m_Batch = True
  DrawCPURects True
  m_Batch = False
  PresentBars
End Sub

Private Sub AddHistorySample()
  Dim i As Long
  If TotalCores < 1 Then Exit Sub
  For i = 0 To (TotalCores - 1)
    History((i * HISTORY_STORE) + HistHead) = CSng(CPULoad(i))
  Next
  HistHead = ((HistHead + 1) Mod HISTORY_STORE)
  If HistCount < HISTORY_STORE Then HistCount = (HistCount + 1)
End Sub

Private Sub ClearHistory()
  HistHead = 0
  HistCount = 0
End Sub

'Load of a logical processor (1-based) Age samples ago (0 = newest). Age must be below HistCount.
Private Function GetHistoryLoad(CPUIndex As Long, Age As Long) As Single
  GetHistoryLoad = History(((CPUIndex - 1) * HISTORY_STORE) + (((HistHead - 1) - Age + (HISTORY_STORE * 2)) Mod HISTORY_STORE))
End Function

'Copies the area covering all bars to the window.
Private Sub PresentBars()
  Dim i As Long, X1 As Long, Y1 As Long, X2 As Long, Y2 As Long
  If TotalCores < 1 Then Exit Sub
  With cpuRECTs(1)
    X1 = .Left: Y1 = .Top: X2 = .Right: Y2 = .Bottom
  End With
  For i = 2 To TotalCores
    With cpuRECTs(i)
      If .Left < X1 Then X1 = .Left
      If .Top < Y1 Then Y1 = .Top
      If .Right > X2 Then X2 = .Right
      If .Bottom > Y2 Then Y2 = .Bottom
    End With
  Next
  PresentTw X1, Y1, X2, Y2
End Sub

Private Sub DrawBorderAndTitle()
  DrawBorder
  DrawTitle
End Sub

Private Sub DrawBorder()
  Dim cY As Long
  With UserControl
    cY = (Screen.TwipsPerPixelY * 10)
    FrameTw 0, cY, (.ScaleWidth - Screen.TwipsPerPixelX), (.ScaleHeight - Screen.TwipsPerPixelY), COLOR_OUTLINE
    FrameTw Screen.TwipsPerPixelX, (cY + Screen.TwipsPerPixelY), (.ScaleWidth - (Screen.TwipsPerPixelX * 2)), (.ScaleHeight - (Screen.TwipsPerPixelY * 2)), COLOR_OUTLINE
  End With
End Sub

Private Sub DrawTitle()
  Dim h As Long
  h = TextTw((Screen.TwipsPerPixelX * 10), Screen.TwipsPerPixelY, CPUVIEW_TITLE, vfTitle, UserControl.ForeColor)
  ViewTop = (Screen.TwipsPerPixelY + h + Screen.TwipsPerPixelY)
End Sub

Private Sub DrawCPUName()
  Dim h As Long, X As Long
  X = ((UserControl.ScaleWidth - TextSizeTw(m_DisplayCPUName, vfCPUName).X) \ 2)
  h = TextTw(X, ViewTop, m_DisplayCPUName, vfCPUName, UserControl.ForeColor)
  ViewTop = (ViewTop + h + Screen.TwipsPerPixelY)
End Sub

Private Sub DrawCPURects(Optional FullRedraw As Boolean = False)
  Dim i As Long
  For i = 1 To TotalCores
    DrawCPURect i, FullRedraw
  Next
End Sub

Private Sub DrawCPURect(RectIndex As Long, Optional FullRedraw As Boolean = False)
  If (RectIndex <= 0 Or RectIndex > TotalCores) Then Exit Sub
  If m_MemDC = 0 Then Exit Sub
  'The bar is always redrawn completely from its background (VB's AutoRedraw kept the old pixels,
  'so FullRedraw only mattered there).
  With cpuRECTs(RectIndex)
    FillTw .Left, .Top, .Right, .Bottom, GetCPUBackColor(RectIndex)
    If HistCount > 0 Then DrawCPUGraph RectIndex
    If m_AutoUpdate = True Then DrawCPULoadText RectIndex
    If CPUScript(RectIndex) = True Then DrawScriptTag RectIndex
    FrameTw .Left, .Top, .Right, .Bottom, GetCPUBorderColor(RectIndex)
    If CPUPinFailed(RectIndex) = True Then DrawPinFailEdge RectIndex
    PresentTw .Left, .Top, .Right, .Bottom
  End With
End Sub

'A processor that could not be used: an edge PINFAIL_EDGE_PX pixels wide in COLOR_PINFAIL, inside the bar, over
'its normal edge. A bar too small for all of it gets as many pixels as fit.
Private Sub DrawPinFailEdge(CPUIndex As Long)
  Dim r As RECT, i As Long
  With cpuRECTs(CPUIndex)
    GetPxRect .Left, .Top, .Right, .Bottom, r
  End With
  For i = 1 To PINFAIL_EDGE_PX
    If ((r.Right - r.Left) < 3) Or ((r.Bottom - r.Top) < 3) Then Exit For
    Call FrameRect(m_MemDC, r, GetBrush(COLOR_PINFAIL))
    r.Left = (r.Left + 1)
    r.Top = (r.Top + 1)
    r.Right = (r.Right - 1)
    r.Bottom = (r.Bottom - 1)
  Next
End Sub

'Area graph of the load history inside the bar's frame: oldest sample left, newest right, one pixel
'column per sample. The newest sample gets its own 3-pixel column at the right in a brighter shade, one pixel apart.
Private Sub DrawCPUGraph(CPUIndex As Long)
  Dim r As RECT, gL As Long, gB As Long, gW As Long, gH As Long, nW As Long, hW As Long
  Dim n As Long, Age As Long, lvl As Single, colH As Long, colC As Long
  Dim runAge As Long, runW As Long, runH As Long, runC As Long
  Dim Shade As BarShade, NewShade As BarShade
  With cpuRECTs(CPUIndex)
    GetPxRect .Left, .Top, .Right, .Bottom, r
  End With
  gL = (r.Left + 1)
  gB = (r.Bottom - 1)
  gW = ((r.Right - 1) - gL)
  gH = (gB - (r.Top + 1))
  If (gW < 1 Or gH < 1) Then Exit Sub
  Shade = GetCPUShade(CPUIndex)
  If Shade = bsPressed Then
    NewShade = bsNormal
  Else
    NewShade = bsHover
  End If
  If gW >= GRAPH_MIN_PX Then
    nW = NEWEST_PX
    hW = (gW - (nW + 1))
  Else
    nW = gW
    hW = 0
  End If
  lvl = CSng(CPULoad(CPUIndex - 1))
  FillColumns ((gL + gW) - nW), nW, gB, GetLevelHeight(lvl, gH), GetLoadColor(lvl, NewShade)
  If hW < 1 Then Exit Sub
  'One pixel column per sample, no averaging: the sample before the newest is the rightmost history
  'column, older ones go left as far as the width (or the stored history) reaches.
  'Neighbouring columns of the same height and color are filled as one rectangle.
  n = (HistCount - 1)
  If n > hW Then n = hW
  For Age = 1 To n
    lvl = GetHistoryLoad(CPUIndex, Age)
    colH = GetLevelHeight(lvl, gH)
    colC = GetLoadColor(lvl, Shade)
    If (runW > 0 And colH = runH And colC = runC) Then
      runW = (runW + 1)
    Else
      If runW > 0 Then FillColumns (((gL + hW) - runAge) - (runW - 1)), runW, gB, runH, runC
      runAge = Age
      runW = 1
      runH = colH
      runC = colC
    End If
  Next
  If runW > 0 Then FillColumns (((gL + hW) - runAge) - (runW - 1)), runW, gB, runH, runC
End Sub

'Fills W pixel columns from X, H pixels high, standing on Bottom (exclusive).
Private Sub FillColumns(X As Long, W As Long, Bottom As Long, H As Long, Color As Long)
  Dim r As RECT
  If (W < 1 Or H < 1) Then Exit Sub
  r.Left = X
  r.Right = (X + W)
  r.Top = (Bottom - H)
  r.Bottom = Bottom
  Call FillRect(m_MemDC, r, GetBrush(Color))
End Sub

'Height in pixels of a load level in a graph Height pixels high.
Private Function GetLevelHeight(Load As Single, Height As Long) As Long
  Dim h As Long
  h = Int(((Height * Load) / 100) + 0.5)
  If h > Height Then h = Height
  If h < 0 Then h = 0
  GetLevelHeight = h
End Function

Private Sub DrawCPULoadText(CPUIndex As Long)
  Dim t As String, s As POINTAPI, X As Long, Y As Long, dx As Long, dy As Long, pX As Long, pY As Long
  If LoadTextSize = 0 Then Exit Sub
  t = CStr(Int(CPULoad(CPUIndex - 1)) & "%")
  s = TextSizeTw(t, vfLoad)
  With cpuRECTs(CPUIndex)
    X = (.Left + (((.Right - .Left) - s.X) \ 2))
    Y = (.Bottom - (s.Y + (Screen.TwipsPerPixelY * 2)))
  End With
  'A one-pixel black outline keeps the text readable on top of the graph (the font is still selected).
  pX = TwToPxX(X)
  pY = TwToPxY(Y)
  Call SetTextColor(m_MemDC, vbBlack)
  For dy = -1 To 1
    For dx = -1 To 1
      If (dx <> 0 Or dy <> 0) Then Call TextOut(m_MemDC, (pX + dx), (pY + dy), t, Len(t))
    Next
  Next
  Call SetTextColor(m_MemDC, COLOR_TEXT)
  Call TextOut(m_MemDC, pX, pY, t, Len(t))
End Sub

'A small blue tag with an "S" in the top right corner of a bar: this processor runs a user script.
'A bar too narrow for the letter gets a plain blue square.
Private Sub DrawScriptTag(CPUIndex As Long)
  Dim r As RECT, t As RECT, s As GDI_SIZE
  With cpuRECTs(CPUIndex)
    GetPxRect .Left, .Top, .Right, .Bottom, r
  End With
  SelectViewFont vfLoad
  Call GetTextExtentPoint32(m_MemDC, "S", 1, s)
  If ((r.Right - r.Left) >= (s.cx + 10)) And ((r.Bottom - r.Top) >= (s.cy + 6)) Then
    t.Right = (r.Right - 2)
    t.Left = (t.Right - (s.cx + 4))
    t.Top = (r.Top + 2)
    t.Bottom = (t.Top + s.cy)
    Call FillRect(m_MemDC, t, GetBrush(COLOR_SCRIPT_TAG))
    Call SetTextColor(m_MemDC, vbWhite)
    Call TextOut(m_MemDC, (t.Left + 2), t.Top, "S", 1)
  ElseIf ((r.Right - r.Left) >= 7) And ((r.Bottom - r.Top) >= 7) Then
    t.Right = (r.Right - 1)
    t.Left = (t.Right - 4)
    t.Top = (r.Top + 1)
    t.Bottom = (t.Top + 4)
    Call FillRect(m_MemDC, t, GetBrush(COLOR_SCRIPT_TAG))
  End If
End Sub

Private Function GetCPUBorderColor(CPUIndex As Long) As Long
  If CPUHibernating(CPUIndex) = True Then
    GetCPUBorderColor = COLOR_YELLOW
  ElseIf CPUBusy(CPUIndex) = True Then
    GetCPUBorderColor = COLOR_TEXT
  Else
    GetCPUBorderColor = COLOR_OUTLINE_LIGHT
  End If
End Function

Private Function GetCPUShade(CPUIndex As Long) As BarShade
  If (m_MouseIsDown = True And m_IsPressed = True And m_PressedIndex = CPUIndex) Then
    GetCPUShade = bsPressed
  ElseIf (m_IsHovering = True And m_HoverIndex = CPUIndex) Then
    GetCPUShade = bsHover
  Else
    GetCPUShade = bsNormal
  End If
End Function

Private Function GetLoadColor(Load As Single, Shade As BarShade) As Long
  Select Case Load
    Case Is >= 90
      If Shade = bsPressed Then
        GetLoadColor = COLOR_RED_PRESSED
      ElseIf Shade = bsHover Then
        GetLoadColor = COLOR_RED_HOVER
      Else
        GetLoadColor = COLOR_RED
      End If
    Case Is >= 70
      If Shade = bsPressed Then
        GetLoadColor = COLOR_YELLOW_PRESSED
      ElseIf Shade = bsHover Then
        GetLoadColor = COLOR_YELLOW_HOVER
      Else
        GetLoadColor = COLOR_YELLOW
      End If
    Case Else
      If Shade = bsPressed Then
        GetLoadColor = COLOR_GREEN_PRESSED
      ElseIf Shade = bsHover Then
        GetLoadColor = COLOR_GREEN_HOVER
      Else
        GetLoadColor = COLOR_GREEN
      End If
  End Select
End Function

Private Function GetCPUBackColor(CPUIndex As Long) As Long
  If (m_MouseIsDown = True And m_IsPressed = True And m_PressedIndex = CPUIndex) Then
    GetCPUBackColor = COLOR_BUTTON_PRESSED
  Else
    If (m_IsHovering = True And m_HoverIndex = CPUIndex) Then
      GetCPUBackColor = COLOR_BUTTON_HOVER
    Else
      GetCPUBackColor = COLOR_BACKGROUND
    End If
  End If
End Function

Private Sub SetControlFont(Optional MainFont As Boolean = False, Optional SecondaryFont As Boolean = False, Optional BoldFont As Boolean = False)
  With UserControl.Font
    If MainFont = True Then
      .Name = FONT_MAIN
      .Size = FONTSIZE_MAIN
    End If
    If SecondaryFont = True Then
      .Name = FONT_SECONDARY
      .Size = FONTSIZE_SECONDARY
    End If
    .Bold = BoldFont
  End With
End Sub

Private Sub GetCPULoads()
  Dim i As Long, v As PDH_FMT_COUNTERVALUE
  If gOpen = False Then
    ReDim gCounters(TotalCores - 1) As Long
    Call PdhOpenQuery(vbNullString, 0, gQuery)
    For i = 0 To (TotalCores - 1)
      Call PdhAddCounter(gQuery, GetCPUCounterPath(i + 1), 0, gCounters(i))
    Next
    gOpen = True
  End If
  Call PdhCollectQueryData(gQuery)
  If gHasData = False Then
    gHasData = True
  Else
    For i = LBound(gCounters) To UBound(gCounters)
      Call PdhGetFormattedCounterValue(gCounters(i), PDH_FMT_DOUBLE, 0, v)
      If v.CStatus = 0 Then CPULoad(i) = CSng(v.DoubleValue)
    Next
  End If
End Sub

Private Sub ClearCPULoads()
  Dim i As Long
  For i = LBound(CPULoad) To UBound(CPULoad)
    CPULoad(i) = 0
  Next
End Sub

'Lays out packages (stacked vertically), the core tiles of each package in a grid, and the bars of
'each core's logical processors side by side inside its tile.
Private Sub SetCPURECTs()
  Dim p As Long, nPkg As Long, aX As Long, aY As Long, aW As Long, aH As Long, pH As Long
  If TotalCores < 1 Or CPUInfo.PhysicalCores < 1 Then Exit Sub
  nPkg = CPUInfo.Packages
  If nPkg < 1 Then nPkg = 1
  ReDim PackageRECTs(1 To nPkg) As RECT
  ReDim CoreRECTs(1 To CPUInfo.PhysicalCores) As RECT
  HasGroupLayout = True
  aX = (Screen.TwipsPerPixelX * KERNEL_PIXEL_INDENT)
  aY = ViewTop
  aW = (UserControl.ScaleWidth - (aX * 2))
  aH = (UserControl.ScaleHeight - (aY + (Screen.TwipsPerPixelY * KERNEL_PIXEL_INDENT)))
  pH = ((aH - ((nPkg - 1) * (Screen.TwipsPerPixelY * CORE_PIXEL_GAP))) \ nPkg)
  For p = 1 To nPkg
    LayoutPackage p, aX, (aY + ((p - 1) * (pH + (Screen.TwipsPerPixelY * CORE_PIXEL_GAP)))), aW, pH
  Next
  SetCPUTextSize
End Sub

Private Sub LayoutPackage(Pkg As Long, X As Long, Y As Long, W As Long, H As Long)
  Dim cores() As Long, k As Long, c As Long, i As Long, b As Long, t As Long, n As Long
  Dim tpx As Long, tpy As Long, padX As Long, padY As Long, gapX As Long, gapY As Long
  Dim cpadX As Long, cpadY As Long, bgap As Long, nThreads As Long
  Dim innerX As Long, innerY As Long, innerW As Long, innerH As Long
  Dim cols As Long, rows As Long, cc As Long, rr As Long, cellW As Long, cellH As Long
  Dim barW As Long, barH As Long, bw As Long, bh As Long, score As Long, best As Long
  Dim gridW As Long, gridH As Long, offX As Long, startX As Long
  ReDim cores(1 To CPUInfo.PhysicalCores) As Long
  For c = 1 To CPUInfo.PhysicalCores
    If CPUInfo.CorePackage(c) = Pkg Then
      k = (k + 1)
      cores(k) = c
    End If
  Next
  If k = 0 Then Exit Sub
  tpx = Screen.TwipsPerPixelX: tpy = Screen.TwipsPerPixelY
  padX = (tpx * PACKAGE_PIXEL_PAD): padY = (tpy * PACKAGE_PIXEL_PAD)
  gapX = (tpx * CORE_PIXEL_GAP): gapY = (tpy * CORE_PIXEL_GAP)
  cpadX = (tpx * CORE_PIXEL_PAD): cpadY = (tpy * CORE_PIXEL_PAD)
  bgap = (tpx * BAR_PIXEL_GAP)
  nThreads = MaxThreadsPerCore
  If nThreads < 1 Then nThreads = 1
  innerX = (X + padX): innerY = (Y + padY)
  innerW = (W - (padX * 2)): innerH = (H - (padY * 2))

  If m_AutoSize = ViewAutoSize Then
    'Pick the column count that gives the largest bars, keeping a bar about twice as tall as wide.
    best = -1
    For cc = 1 To k
      rr = ((k + cc - 1) \ cc)
      cellW = ((innerW - ((cc - 1) * gapX)) \ cc)
      cellH = ((innerH - ((rr - 1) * gapY)) \ rr)
      bw = ((cellW - (cpadX * 2) - ((nThreads - 1) * bgap)) \ nThreads)
      bh = (cellH - (cpadY * 2))
      If (bw > 0 And bh > 0) Then
        score = bw
        If (bh \ 2) < score Then score = (bh \ 2)
        If score > best Then
          best = score
          cols = cc
          barW = bw
          barH = bh
        End If
      End If
    Next
    If best < 0 Then 'Too small to draw properly; keep the layout valid anyway.
      cols = k: barW = tpx: barH = tpy
    End If
  Else
    barW = (tpx * KERNEL_PIXEL_WIDTH)
    barH = (tpy * KERNEL_PIXEL_HEIGHT)
    cols = GetFixedColumns(k)
  End If

  cellW = ((nThreads * barW) + ((nThreads - 1) * bgap) + (cpadX * 2))
  cellH = (barH + (cpadY * 2))
  rows = ((k + cols - 1) \ cols)
  gridW = ((cols * cellW) + ((cols - 1) * gapX))
  gridH = ((rows * cellH) + ((rows - 1) * gapY))
  If m_AutoSize = ViewAutoSize Then offX = ((innerW - gridW) \ 2)
  If offX < 0 Then offX = 0

  For i = 1 To k
    c = cores(i)
    With CoreRECTs(c)
      .Left = (innerX + offX + (((i - 1) Mod cols) * (cellW + gapX)))
      .Top = (innerY + (((i - 1) \ cols) * (cellH + gapY)))
      .Right = (.Left + cellW)
      .Bottom = (.Top + cellH)
      n = CPUInfo.KernelsPerCore(c)
      startX = (.Left + cpadX + (((nThreads - n) * (barW + bgap)) \ 2)) 'Center cores with fewer threads.
      t = 0
      For b = 1 To TotalCores 'The worker slots of this core's logical processors.
        If CPUInfo.SlotCore(b) = c Then
          cpuRECTs(b).Left = (startX + (t * (barW + bgap)))
          cpuRECTs(b).Top = (.Top + cpadY)
          cpuRECTs(b).Right = (cpuRECTs(b).Left + barW)
          cpuRECTs(b).Bottom = (cpuRECTs(b).Top + barH)
          t = (t + 1)
        End If
      Next
    End With
  Next
  With PackageRECTs(Pkg)
    .Left = (innerX + offX - padX)
    .Top = Y
    .Right = (innerX + offX + gridW + padX)
    .Bottom = (innerY + gridH + padY)
  End With
End Sub

'Column count for the fixed-size modes: about twice as many columns as rows (the old layout rule).
Private Function GetFixedColumns(Count As Long) As Long
  Dim tCols As Long, tRows As Long, nCols As Long, nRows As Long
  nCols = Count
  nRows = 1
  Do
    tCols = (nCols / 2)
    tRows = (nRows * 2)
    If tRows > tCols Then Exit Do
    nCols = tCols
    nRows = tRows
  Loop
  If (nCols * nRows) < Count Then nCols = (nCols + 1)
  If nCols < 1 Then nCols = 1
  GetFixedColumns = nCols
End Function

Private Sub SetCPUTextSize()
  Dim sMin As Long, sMax As Long, sVal As Long
  Dim tW As Long, tH As Long, rW As Long, rH As Long
  LoadTextSize = 0
  With cpuRECTs(1)
    rW = ((.Right - .Left) - (Screen.TwipsPerPixelX * 4))
    rH = ((.Bottom - .Top) - (Screen.TwipsPerPixelY * 4))
  End With
  If (rW <= 60 Or rH <= 60) Then
    Exit Sub
  End If
  sMax = 120
  sMin = 1
  Do While sMin <= sMax
    sVal = (sMin + sMax) \ 2
    UserControl.Font.Size = sVal
    tW = UserControl.TextWidth("100%")
    tH = UserControl.TextHeight("100%")
    If (tW <= rW And tH <= rH) Then
      LoadTextSize = sVal
      sMin = (sVal + 1)
    Else
      sMax = (sVal - 1)
    End If
  Loop
End Sub

Private Sub InitCPUInfo()
  GetCPUInfo
  SetCPURECTs
End Sub

Private Sub GetCPUInfo()
  Dim cCap As CPU_Capabilities, i As Long
  FillCPUInfo
  ReDim cpuRECTs(1 To TotalCores) As RECT
  ReDim CPULoad(TotalCores - 1) As Double
  ReDim History(0 To ((TotalCores * HISTORY_STORE) - 1)) As Single
  ReDim CPUBusy(1 To TotalCores) As Boolean
  ReDim CPUHibernating(1 To TotalCores) As Boolean
  ReDim CPUPinFailed(1 To TotalCores) As Boolean
  ReDim CPUScript(1 To TotalCores) As Boolean
  MaxThreadsPerCore = 1
  For i = 1 To CPUInfo.PhysicalCores
    If CPUInfo.KernelsPerCore(i) > MaxThreadsPerCore Then MaxThreadsPerCore = CPUInfo.KernelsPerCore(i)
  Next
  cCap = GetCPUCapabilities()
  m_DisplayCPUName = CPUInfo.Name & " (" & GetCPUTechString(cCap) & ")"
End Sub

Private Function GetCPUTechString(TechCapabilities As CPU_Capabilities) As String
  Select Case TechCapabilities
    Case CPU_Capabilities.ccFMA
      GetCPUTechString = "FMA/YMM"
    Case CPU_Capabilities.ccAVX_YMM
      GetCPUTechString = "AVX/YMM"
    Case CPU_Capabilities.ccAVX
      GetCPUTechString = "AVX"
    Case CPU_Capabilities.ccSSE2
      GetCPUTechString = "SSE2"
    Case CPU_Capabilities.ccLegacy
      GetCPUTechString = "Legacy"
  End Select
End Function

Private Function GetCPURectsTotalSize() As POINTAPI
  Dim i As Long, w As Long, h As Long
  For i = 1 To TotalCores
    With cpuRECTs(i)
      If .Right > w Then w = .Right
      If .Bottom > h Then h = .Bottom
    End With
  Next
  If HasGroupLayout = True Then
    For i = LBound(PackageRECTs) To UBound(PackageRECTs)
      With PackageRECTs(i)
        If .Right > w Then w = .Right
        If .Bottom > h Then h = .Bottom
      End With
    Next
  End If
  With GetCPURectsTotalSize
    .X = w
    .Y = h
  End With
End Function

Private Sub SetFixedWindowSize()
  With GetCPURectsTotalSize
    FixedWindowSize.X = (.X + (Screen.TwipsPerPixelX * KERNEL_PIXEL_SPACING))
    FixedWindowSize.Y = (.Y + (Screen.TwipsPerPixelY * KERNEL_PIXEL_SPACING))
  End With
End Sub

Private Sub DoAutoSize()
  SetCPURECTs
  If m_AutoSize = FixedSize Then
    SetFixedWindowSize
    UserControl_Resize
  ElseIf m_AutoSize = ViewAutoSize Then
    Refresh True
  End If
End Sub

Private Sub ShiftAutoUpdate()
  gHasData = False
  ClearCPULoads
  ClearHistory
  If m_AutoUpdate = True Then
    StartUpdateTimer
  Else
    KillUpdateTimer
    DrawCPURects True
  End If
End Sub

Private Sub StartUpdateTimer()
  Set UpdateTimer = New CPUTimer
  UpdateTimer.Interval = m_UpdateInterval
  UpdateTimer.Enabled = True
End Sub

Private Sub KillUpdateTimer()
  If UpdateTimer Is Nothing Then Exit Sub
  UpdateTimer.Enabled = False
  Set UpdateTimer = Nothing
End Sub

Private Function GetCPUIndexFromMousePos() As Long
  Dim p As POINTAPI
  Call GetCursorPos(p)
  Call ScreenToClient(UserControl.hWnd, p)
  GetCPUIndexFromMousePos = GetCPUIndexAt(p.X, p.Y)
End Function

'Bar (1-based) at a point in client pixels, 0 if none.
Private Function GetCPUIndexAt(ByVal X As Long, ByVal Y As Long) As Long
  Dim i As Long, p As POINTAPI, r As Long
  p.X = (X * Screen.TwipsPerPixelX)
  p.Y = (Y * Screen.TwipsPerPixelY)
  For i = 1 To TotalCores
    With cpuRECTs(i)
      If (p.X >= .Left And p.X <= .Right) Then
        If (p.Y >= .Top And p.Y <= .Bottom) Then
          r = i
          Exit For
        End If
      End If
    End With
  Next
  GetCPUIndexAt = r
End Function

'--- Mouse through modMouse ---

Private Sub IMouseClient_MouseEnter()
End Sub

Private Sub IMouseClient_MouseExit()
  Dim t As Long
  m_IsHovering = False
  t = m_HoverIndex
  m_HoverIndex = 0
  DrawCPURect t
End Sub

Private Sub IMouseClient_MouseMove(ByVal X As Long, ByVal Y As Long)
  Dim hIndex As Long, t As Long
  hIndex = GetCPUIndexAt(X, Y)
  m_IsHovering = True
  If hIndex = m_HoverIndex Then Exit Sub
  t = m_HoverIndex
  m_HoverIndex = hIndex
  DrawCPURect t
  DrawCPURect m_HoverIndex
End Sub

Private Sub IMouseClient_MouseDown(ByVal MouseButton As MouseClientButton, ByVal X As Long, ByVal Y As Long)
  If MouseButton = mcbRight Then m_RightIndex = GetCPUIndexAt(X, Y)
  If (MouseButton <> mcbLeft Or m_MouseIsDown = True) Then Exit Sub
  m_MouseIsDown = True
  m_IsPressed = True
  m_PressedIndex = GetCPUIndexAt(X, Y)
  DrawCPURect m_PressedIndex
End Sub

Private Sub IMouseClient_MouseUp(ByVal MouseButton As MouseClientButton, ByVal X As Long, ByVal Y As Long)
  If MouseButton = mcbRight Then
    If (m_RightIndex > 0) And (GetCPUIndexAt(X, Y) = m_RightIndex) Then RaiseEvent RightClick(m_RightIndex)
    m_RightIndex = 0
    Exit Sub
  End If
  If (MouseButton <> mcbLeft Or m_MouseIsDown = False) Then Exit Sub
  m_MouseIsDown = False
  m_IsPressed = False
  m_ReleasedIndex = GetCPUIndexAt(X, Y)
  DrawCPURect m_PressedIndex
End Sub

Private Sub IMouseClient_Click()
  If (m_PressedIndex > 0 And m_ReleasedIndex = m_PressedIndex) Then RaiseEvent Click(m_PressedIndex)
End Sub

Private Sub RegisterMouse()
  If m_MouseModule = True Then Exit Sub
  If UserControl.Ambient.UserMode = False Then Exit Sub
  m_MouseModule = MouseRegister(UserControl.hWnd, Me)
End Sub

'--- Own mouse handling, used when modMouse is not available (IDE) ---

Private Sub StartHover(Optional DoNotRefresh As Boolean = False, Optional ForceRefresh As Boolean = False)
  Dim hIndex As Long, t As Long, r As Boolean
  hIndex = GetCPUIndexFromMousePos()
  If hIndex <> m_HoverIndex Then
    t = m_HoverIndex
    m_HoverIndex = hIndex
    If DoNotRefresh = False Then r = True
  End If
  If ForceRefresh = True Then r = True
  m_IsHovering = True
  If r = True Then
    DrawCPURect t, True
    DrawCPURect m_HoverIndex, True
  End If
  If m_IsCapturing = True Then Exit Sub
  Call SetCapture(UserControl.hWnd)
  m_IsCapturing = True
End Sub

Private Sub EndHover(Optional DoNotRefresh As Boolean = False, Optional ForceRefresh As Boolean = False)
  Dim r As Boolean
  If m_IsHovering = True Then
    m_IsHovering = False
    If DoNotRefresh = False Then r = True
  End If
  If (r = True Or ForceRefresh = True) Then DrawCPURect m_HoverIndex
  If (m_IsCapturing = False Or m_MouseIsDown = True) Then Exit Sub
  EndCapture
End Sub

Private Sub EndCapture()
  If m_IsCapturing = True Then
    Call ReleaseCapture
    m_IsCapturing = False
  End If
End Sub

Private Sub UpdateTimer_Timer()
  UpdateTimer.Enabled = False
  UpdateView
  If m_AutoUpdate = True Then UpdateTimer.Enabled = True
End Sub

Private Sub UserControl_Initialize()
  InitCPUInfo
  SetFixedWindowSize
  ShiftAutoUpdate
End Sub

Private Sub UserControl_InitProperties()
  m_AutoUpdate = False
  m_UpdateInterval = CPU_UPDATE_INTERVAL
  m_AutoSize = CPUView_Autosize.ViewAutoSize
End Sub

Private Sub UserControl_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
  If m_MouseModule = True Then Exit Sub
  If Button = vbLeftButton Then
    If IsCursorOnWindow(UserControl.hWnd) Then
      m_MouseIsDown = True
      m_IsPressed = True
      m_PressedIndex = GetCPUIndexFromMousePos()
      StartHover , True
    End If
  End If
End Sub

Private Sub UserControl_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
  If m_MouseModule = True Then Exit Sub
  StartHover
  If m_IsCapturing = False Then Exit Sub
  If IsCursorOnWindow(UserControl.hWnd, m_MouseIsDown) = False Then EndHover
End Sub

Private Sub UserControl_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
  Dim HadCapture As Boolean
  If m_MouseModule = True Then Exit Sub
  If Button = vbRightButton Then  'IDE fallback: no check that the button went down on the same bar.
    If GetCPUIndexFromMousePos() > 0 Then RaiseEvent RightClick(GetCPUIndexFromMousePos())
    Exit Sub
  End If
  If (Button = vbLeftButton And m_MouseIsDown = True) Then
    HadCapture = m_IsCapturing
    m_MouseIsDown = False
    m_IsPressed = False
    DrawCPURect m_PressedIndex, True
    EndHover True
    If GetCPUIndexFromMousePos = m_PressedIndex Then
      RaiseEvent Click(m_PressedIndex)
      If HadCapture = True Then StartHover True
    End If
  End If
End Sub

Private Sub UserControl_ReadProperties(PropBag As PropertyBag)
  m_AutoUpdate = PropBag.ReadProperty(PROPNAME_AUTOUPDATE, False)
  m_UpdateInterval = PropBag.ReadProperty(PROPNAME_UPDATEINTERVAL, CPU_UPDATE_INTERVAL)
  m_AutoSize = PropBag.ReadProperty(PROPNAME_AUTOSIZE, CPUView_Autosize.ViewAutoSize)
  DoAutoSize
  RegisterMouse
End Sub

Private Sub UserControl_Resize()
  If m_AutoSize = FixedSize Then
    If UserControl.ScaleWidth <> FixedWindowSize.X Then UserControl.Width = ((UserControl.Width - UserControl.ScaleWidth) + FixedWindowSize.X): Exit Sub
    If UserControl.ScaleHeight <> FixedWindowSize.Y Then UserControl.Height = ((UserControl.Height - UserControl.ScaleHeight) + FixedWindowSize.Y): Exit Sub
  ElseIf m_AutoSize = ViewAutoSize Then
    DoAutoSize
  End If
  Refresh True
End Sub

Private Sub UserControl_Paint()
  If (m_MemDC = 0 Or m_BufW <> (UserControl.ScaleWidth \ Screen.TwipsPerPixelX) Or m_BufH <> (UserControl.ScaleHeight \ Screen.TwipsPerPixelY)) Then
    Refresh True
  Else
    PresentPx 0, 0, m_BufW, m_BufH
  End If
End Sub

Private Sub UserControl_Terminate()
  KillUpdateTimer
  If m_MouseModule = True Then MouseUnregister UserControl.hWnd
  FreeGDI
  If gOpen = True Then
    Call PdhCloseQuery(gQuery)
    gOpen = False
  End If
End Sub

Private Sub UserControl_WriteProperties(PropBag As PropertyBag)
  PropBag.WriteProperty PROPNAME_AUTOUPDATE, m_AutoUpdate, False
  PropBag.WriteProperty PROPNAME_UPDATEINTERVAL, m_UpdateInterval, CPU_UPDATE_INTERVAL
  PropBag.WriteProperty PROPNAME_AUTOSIZE, m_AutoSize, CPUView_Autosize.ViewAutoSize
End Sub
