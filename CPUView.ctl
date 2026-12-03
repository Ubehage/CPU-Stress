VERSION 5.00
Begin VB.UserControl CPUView 
   AutoRedraw      =   -1  'True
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
    
Dim m_AutoUpdate As Boolean
Dim m_UpdateInterval As Long
Dim m_AutoSize As CPUView_Autosize

Dim cpuRECTs() As RECT      'Per logical processor (1-based): its bar.
Dim CoreRECTs() As RECT     'Per physical core: its tile.
Dim PackageRECTs() As RECT  'Per package: its frame.
Dim MaxThreadsPerCore As Long
Dim HasGroupLayout As Boolean 'CoreRECTs/PackageRECTs are allocated.
Dim CPULoad() As Double
Dim oldCPULoad() As Double
Dim CPUBusy() As Boolean
Dim CPUHibernating() As Boolean

Dim ViewCols As Long
Dim ViewRows As Long
Dim ViewTop As Long

Dim m_IsCapturing As Boolean
Dim m_IsHovering As Boolean
Dim m_HoverIndex As Long
Dim m_IsPressed As Boolean
Dim m_MouseIsDown As Boolean
Dim m_PressedIndex As Long

Dim m_DisplayCPUName As String

Dim FixedWindowSize As POINTAPI
Dim LoadTextSize As Long

Dim gQuery As Long
Dim gCounters() As Long
Dim gHasData As Boolean
Dim gOpen As Boolean

Dim WithEvents UpdateTimer As CPUTimer
Attribute UpdateTimer.VB_VarHelpID = -1

Public Event Click(Index As Long)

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

Public Sub Refresh(Optional FullRefresh As Boolean = False)
  UserControl.Cls
  DrawBorderAndTitle
  DrawCPUName
  DrawGroupFrames
  DrawCPURects True
End Sub

'Package frames and core tiles behind the bars.
Private Sub DrawGroupFrames()
  Dim i As Long
  If HasGroupLayout = False Then Exit Sub
  For i = LBound(PackageRECTs) To UBound(PackageRECTs)
    With PackageRECTs(i)
      If .Right > .Left Then UserControl.Line (.Left, .Top)-(.Right, .Bottom), COLOR_OUTLINE, B
    End With
  Next
  For i = LBound(CoreRECTs) To UBound(CoreRECTs)
    With CoreRECTs(i)
      If .Right > .Left Then UserControl.Line (.Left, .Top)-(.Right, .Bottom), COLOR_CONTROLS, BF
    End With
  Next
End Sub

Public Sub UpdateView()
  Dim i As Long
  GetCPULoads
  For i = 0 To (TotalCores - 1)
    If CPULoad(i) <> oldCPULoad(i) Then
      DrawCPURect (i + 1), True
      oldCPULoad(i) = CPULoad(i)
    End If
  Next
End Sub

Private Sub DrawBorderAndTitle()
  DrawBorder
  DrawTitle
End Sub

Private Sub DrawBorder()
  Dim cY As Long
  With UserControl
    cY = (Screen.TwipsPerPixelY * 10)
    UserControl.Line (0, cY)-((.ScaleWidth - Screen.TwipsPerPixelX), (.ScaleHeight - Screen.TwipsPerPixelY)), COLOR_OUTLINE, B
    UserControl.Line (Screen.TwipsPerPixelX, (cY + Screen.TwipsPerPixelY))-((.ScaleWidth - (Screen.TwipsPerPixelX * 2)), (.ScaleHeight - (Screen.TwipsPerPixelY * 2))), COLOR_OUTLINE, B
  End With
End Sub

Private Sub DrawTitle()
  SetControlFont True, , True
  With UserControl
    .CurrentX = (Screen.TwipsPerPixelX * 10)
    .CurrentY = Screen.TwipsPerPixelY
  End With
  UserControl.Print CPUVIEW_TITLE
  ViewTop = (UserControl.CurrentY + Screen.TwipsPerPixelY)
End Sub

Private Sub DrawCPUName()
  Dim X As Long
  SetControlFont , True, True
  With UserControl
    .CurrentX = ((UserControl.ScaleWidth - UserControl.TextWidth(m_DisplayCPUName)) \ 2)
    .CurrentY = ViewTop
  End With
  UserControl.Print m_DisplayCPUName
  ViewTop = (UserControl.CurrentY + Screen.TwipsPerPixelY)
End Sub

Private Sub DrawCPURects(Optional FullRedraw As Boolean = False)
  Dim i As Long
  For i = 1 To TotalCores
    DrawCPURect i, FullRedraw
  Next
End Sub

Private Sub DrawCPURect(RectIndex As Long, Optional FullRedraw As Boolean = False)
  If (RectIndex <= 0 Or RectIndex > TotalCores) Then Exit Sub
  With cpuRECTs(RectIndex)
    If FullRedraw = True Then UserControl.Line (.Left, .Top)-(.Right, .Bottom), GetCPUBackColor(RectIndex), BF
    If gHasData Then DrawCPUFlood RectIndex
    If m_AutoUpdate = True Then DrawCPULoadText RectIndex
    UserControl.Line (.Left, .Top)-(.Right, .Bottom), GetCPUBorderColor(RectIndex), B
  End With
End Sub

Private Sub DrawCPUFlood(CPUIndex As Long)
  Dim h As Long
  h = GetCPUFloodHeight(CPUIndex)
  If h < 1 Then Exit Sub
  With cpuRECTs(CPUIndex)
    UserControl.Line (.Left, (.Bottom - h))-(.Right, .Bottom), GetCPUFloodColor(CPUIndex), BF
  End With
End Sub

Private Sub DrawCPULoadText(CPUIndex As Long)
  Dim t As String
  If LoadTextSize = 0 Then Exit Sub
  t = CStr(Int(CPULoad(CPUIndex - 1)) & "%")
  SetControlFont , True
  UserControl.ForeColor = COLOR_TEXT
  With cpuRECTs(CPUIndex)
    UserControl.CurrentX = (.Left + (((.Right - .Left) - UserControl.TextWidth(t)) \ 2))
    UserControl.CurrentY = (.Bottom - (UserControl.TextHeight(t) + (Screen.TwipsPerPixelY * 2)))
  End With
  UserControl.Print t
End Sub

Private Function GetCPUFloodHeight(CPUIndex As Long) As Long
  Dim h As Long, r As Long
  With cpuRECTs(CPUIndex)
    h = (.Bottom - .Top)
  End With
  r = ((h / 100) * CPULoad(CPUIndex - 1))
  If r > h Then r = h
  GetCPUFloodHeight = r
End Function

Private Function GetCPUBorderColor(CPUIndex As Long) As Long
  If CPUHibernating(CPUIndex) = True Then
    GetCPUBorderColor = COLOR_YELLOW
  ElseIf CPUBusy(CPUIndex) = True Then
    GetCPUBorderColor = COLOR_TEXT
  Else
    GetCPUBorderColor = COLOR_OUTLINE_LIGHT
  End If
End Function

Private Function GetCPUFloodColor(CPUIndex As Long) As Long
  Dim cNorm As Boolean, cHov As Boolean, cClick As Boolean
  If (m_MouseIsDown = True And m_IsPressed = True And m_PressedIndex = CPUIndex) Then
    cClick = True
  Else
    If (m_IsHovering = True And m_HoverIndex = CPUIndex) Then
      cHov = True
    Else
      cNorm = True
    End If
  End If
  Select Case CPULoad(CPUIndex - 1)
    Case Is >= 90
      If cClick = True Then
        GetCPUFloodColor = COLOR_RED_PRESSED
      ElseIf cHov = True Then
        GetCPUFloodColor = COLOR_RED_HOVER
      Else
        GetCPUFloodColor = COLOR_RED
      End If
    Case Is >= 70
      If cClick = True Then
        GetCPUFloodColor = COLOR_YELLOW_PRESSED
      ElseIf cHov = True Then
        GetCPUFloodColor = COLOR_YELLOW_HOVER
      Else
        GetCPUFloodColor = COLOR_YELLOW
      End If
    Case Else
      If cClick = True Then
        GetCPUFloodColor = COLOR_GREEN_PRESSED
      ElseIf cHov = True Then
        GetCPUFloodColor = COLOR_GREEN_HOVER
      Else
        GetCPUFloodColor = COLOR_GREEN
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
      Call PdhAddCounter(gQuery, "\Processor(" & CStr(i) & ")\% Processor Time", 0, gCounters(i))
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
      For b = 0 To 31
        If (CPUInfo.CoreMask(c) And GetMaskBit(b)) <> 0 Then
          If (b + 1) <= TotalCores Then
            cpuRECTs(b + 1).Left = (startX + (t * (barW + bgap)))
            cpuRECTs(b + 1).Top = (.Top + cpadY)
            cpuRECTs(b + 1).Right = (cpuRECTs(b + 1).Left + barW)
            cpuRECTs(b + 1).Bottom = (cpuRECTs(b + 1).Top + barH)
          End If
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
  ReDim oldCPULoad(TotalCores - 1) As Double
  ReDim CPUBusy(1 To TotalCores) As Boolean
  ReDim CPUHibernating(1 To TotalCores) As Boolean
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
  Dim i As Long, p As POINTAPI, r As Long
  Call GetCursorPos(p)
  Call ScreenToClient(UserControl.hWnd, p)
  p.X = (p.X * Screen.TwipsPerPixelX)
  p.Y = (p.Y * Screen.TwipsPerPixelY)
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
  GetCPUIndexFromMousePos = r
End Function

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
  StartHover
  If m_IsCapturing = False Then Exit Sub
  If IsCursorOnWindow(UserControl.hWnd, m_MouseIsDown) = False Then EndHover
End Sub

Private Sub UserControl_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
  Dim HadCapture As Boolean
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

Private Sub UserControl_Terminate()
  KillUpdateTimer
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
