VERSION 5.00
Begin VB.Form frmMain 
   BackColor       =   &H00202020&
   BorderStyle     =   5  'Sizable ToolWindow
   Caption         =   "Form1"
   ClientHeight    =   5865
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   9510
   Icon            =   "frmMain.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5865
   ScaleWidth      =   9510
   StartUpPosition =   3  'Windows Default
   Begin CPU_Stress.StatusBar Status1 
      Align           =   2  'Align Bottom
      Height          =   315
      Left            =   0
      TabIndex        =   9
      Top             =   5550
      Width           =   9510
      _ExtentX        =   16775
      _ExtentY        =   556
   End
   Begin CPU_Stress.Button cmdScript
      Height          =   390
      Left            =   8070
      TabIndex        =   10
      Top             =   2580
      Width           =   1185
      _ExtentX        =   2090
      _ExtentY        =   688
      Caption         =   "Script..."
      FontName        =   "Consolas"
      FontSize        =   9
      FontBold        =   -1  'True
   End
   Begin VB.Label lblRuns
      BackStyle       =   0  'Transparent
      Caption         =   "Runs: built-in"
      BeginProperty Font
         Name            =   "Consolas"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00E0E0E0&
      Height          =   210
      Left            =   4680
      TabIndex        =   11
      Top             =   2670
      Width           =   3300
   End
   Begin CPU_Stress.Button cmdStartAll
      Height          =   795
      Left            =   4935
      TabIndex        =   7
      Top             =   2835
      Width           =   2700
      _ExtentX        =   4763
      _ExtentY        =   1402
      Caption         =   "Engage All Cores"
      BackColor       =   4539862
      HoverColor      =   6513642
      PressedColor    =   3223992
      ForeColor       =   15395579
      DisabledBackColor=   6776730
      DisabledTextColor=   10592542
      ButtonStyle     =   1
      FontName        =   "Consolas"
      FontSize        =   11.25
      FontBold        =   -1  'True
   End
   Begin CPU_Stress.Frame frmOptions 
      Height          =   2205
      Left            =   4605
      TabIndex        =   1
      Top             =   345
      Width           =   4650
      _ExtentX        =   8202
      _ExtentY        =   3889
      Caption         =   "Options"
      Begin CPU_Stress.Button cmdInterval 
         Height          =   315
         Left            =   2925
         TabIndex        =   6
         Top             =   1575
         Width           =   615
         _ExtentX        =   1085
         _ExtentY        =   556
         Caption         =   "Apply"
         FontName        =   "Consolas"
      End
      Begin VB.TextBox txtInterval 
         Appearance      =   0  'Flat
         BackColor       =   &H00202020&
         BeginProperty Font 
            Name            =   "Consolas"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E0E0E0&
         Height          =   315
         Left            =   2040
         TabIndex        =   5
         Text            =   "0"
         Top             =   1530
         Width           =   540
      End
      Begin CPU_Stress.CheckBox chkLiveUpdate 
         Height          =   300
         Left            =   420
         TabIndex        =   3
         Top             =   1050
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   529
         Caption         =   "Active Monitoring"
      End
      Begin CPU_Stress.CheckBox chkOnTop 
         Height          =   300
         Left            =   375
         TabIndex        =   2
         Top             =   555
         Width           =   3255
         _ExtentX        =   5741
         _ExtentY        =   529
         Caption         =   "Keep this window on top "
      End
      Begin VB.Label lblInterval 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Update interval:"
         BeginProperty Font 
            Name            =   "Consolas"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E0E0E0&
         Height          =   210
         Left            =   315
         TabIndex        =   4
         Top             =   1545
         Width           =   1680
      End
   End
   Begin CPU_Stress.CPUView CPUView1 
      Height          =   4740
      Left            =   315
      TabIndex        =   0
      Top             =   195
      Width           =   4200
      _ExtentX        =   7408
      _ExtentY        =   8361
   End
   Begin CPU_Stress.Button cmdStopAll 
      Height          =   795
      Left            =   5130
      TabIndex        =   8
      Top             =   4185
      Width           =   2700
      _ExtentX        =   4763
      _ExtentY        =   1402
      Caption         =   "Stop all stressers"
      BackColor       =   5023791
      HoverColor      =   6339651
      PressedColor    =   4033061
      ForeColor       =   15463654
      DisabledBackColor=   6455130
      DisabledTextColor=   13355947
      ButtonStyle     =   2
      FontName        =   "Consolas"
      FontSize        =   11.25
      FontBold        =   -1  'True
   End
End
Attribute VB_Name = "frmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const STATUS_TEXT As String = "%p% active processes."
Private Const MAX_UPDATE_INTERVAL As Long = 60000
Private Const PINFAIL_SHOW_MS As Long = 2000  'How long a processor that could not be used stays marked (magenta edge, status bar).

'Item numbers of the right-click menu of the CPU view (frmMenu).
Private Const MENU_BUILTIN As Long = 1
Private Const MENU_OPEN As Long = 2
Private Const MENU_SCRIPT_FIRST As Long = 100   'Menu id of library entry n is MENU_SCRIPT_FIRST + n.


Dim o_OnTop As Boolean
Dim o_LiveUpdate As Boolean
Dim o_UpdateInterval As Long

Dim LastGoodTextVal As Long

Dim IsHibernated As Boolean

Dim RunsWhat As String  'Name of the user script the processors run, "" = the built-in stress code.
Dim StatusBase As String  'The status bar text without the script's name.
Dim PinFailList As String  'Processors whose worker could not be pinned to them ("2, 8"), shown in the status bar.
Dim PinFailCount As Long
Dim WithEvents PinFailTimer As CPUTimer  'Clears the marks PINFAIL_SHOW_MS after the last processor that could not be used.
Attribute PinFailTimer.VB_VarHelpID = -1

Dim WithEvents StatusTimer As CPUTimer
Attribute StatusTimer.VB_VarHelpID = -1

'The right-click menu is shown from a timer, a moment after the click: the CPU view reports the click
'from inside the mouse module's window procedure, and opening a window that takes the focus and the
'mouse capture does not belong there.
Dim WithEvents MenuTimer As CPUTimer
Attribute MenuTimer.VB_VarHelpID = -1
Dim MenuSlot As Long
Dim WithEvents PopMenu As frmMenu  'The menu window; its Chosen event arrives in PopMenu_Chosen.
Attribute PopMenu.VB_VarHelpID = -1

Friend Sub SetForm()
  SetInitialValues
  Me.Caption = GetApplicationName
  Me.Show
  SetStatusTimer
End Sub

Friend Sub HibernationTrigger(IsHibernating As Boolean)
  Static AutoRefreshView As Boolean
  If IsHibernating = True Then
    AutoRefreshView = CPUView1.AutoUpdate
    CPUView1.AutoUpdate = False
    HibernateAllStressers
  Else
    CPUView1.AutoUpdate = AutoRefreshView
    ResumeAllStressers
  End If
  IsHibernated = IsHibernating
End Sub

'Shows what the processors run after a script assignment changed (called by the script editor and the
'right-click menu): the "S" tags in the CPU view, the text next to the Script button and the status bar.
Friend Sub RefreshScriptState()
  Dim i As Long
  For i = 1 To TotalCores
    CPUView1.CPUHasScript(i) = (GetSharedScriptAssignment(i) <> 0)
  Next
  RunsWhat = ScriptSummary()
  ShowRunsText
End Sub

'The right-click menu of a processor's bar: which stress code this processor runs. The menu window
'(frmMenu) answers through PopMenu_Chosen.
Private Sub ShowScriptMenu(ByVal Slot As Long)
  Dim i As Long, n As Long, current As Long
  If (Slot < 1) Or (Slot > TotalCores) Then Exit Sub
  If PopMenu Is Nothing Then Set PopMenu = frmMenu
  current = GetSharedScriptAssignment(Slot)
  PopMenu.MenuClear
  PopMenu.MenuAdd "Built-in", MENU_BUILTIN, (current = 0)
  For i = 1 To SHAREDSCRIPT_ENTRIES
    If ScriptIsLoaded(i) = True Then
      If n = 0 Then PopMenu.MenuAddSeparator
      n = (n + 1)
      PopMenu.MenuAdd ScriptTitleOf(i), (MENU_SCRIPT_FIRST + i), (current = i)
    End If
  Next
  PopMenu.MenuAddSeparator
  PopMenu.MenuAdd "Open script...", MENU_OPEN
  'A click outside the menu goes on to what is under it (the close button, the other buttons), but not
  'to the CPU view: there it would start or stop a processor.
  PopMenu.KeepClickFrom = CPUView1.hWnd
  PopMenu.MenuShow Me
End Sub

'The user chose an item of the right-click menu for processor MenuSlot.
Private Sub PopMenu_Chosen(ByVal Id As Long)
  Dim i As Long, fileName As String, errText As String, errLine As Long
  Select Case Id
    Case MENU_BUILTIN
      ScriptAssign MenuSlot, 0
    Case MENU_OPEN
      fileName = ScriptAskFileName(Me.hWnd, False, "")
      If fileName = "" Then Exit Sub
      i = ScriptLoadFile(fileName, errText, errLine)
      If i = 0 Then
        If errLine > 0 Then errText = "Line " & errLine & ": " & errText
        MsgBox ScriptFileTitle(fileName) & vbCrLf & vbCrLf & errText, vbOKOnly Or vbExclamation, "Script - " & GetApplicationName
        Exit Sub
      End If
      ScriptAssign MenuSlot, i
    Case Is > MENU_SCRIPT_FIRST
      ScriptAssign MenuSlot, (Id - MENU_SCRIPT_FIRST)
    Case Else
      Exit Sub
  End Select
  RefreshScriptState
End Sub

'Text shortened to RoomTwips with "..." at the end. The label and the status bar both use Consolas 9,
'where every character has the same width.
Private Function FitText(Text As String, ByVal RoomTwips As Long) As String
  Dim maxChars As Long, charWidth As Long
  FitText = Text
  Me.FontName = lblRuns.FontName
  Me.FontSize = lblRuns.FontSize
  Me.FontBold = lblRuns.FontBold
  charWidth = Me.TextWidth("0")
  If charWidth <= 0 Then Exit Function
  maxChars = (RoomTwips \ charWidth)
  If (maxChars >= 4) And (Len(Text) > maxChars) Then FitText = Left$(Text, (maxChars - 3)) & "..."
End Function

'Writes "Runs: ..." next to the Script button, shortened to the room there is. That room does not grow
'with the window, so the status bar shows the script's name too (ShowStatusText).
Private Sub ShowRunsText()
  Dim s As String
  If RunsWhat = "" Then s = "Runs: built-in" Else s = "Runs: " & RunsWhat
  lblRuns.ToolTipText = s
  s = FitText(s, lblRuns.Width)
  If lblRuns.Caption <> s Then lblRuns.Caption = s
  ShowStatusText
End Sub

'The status bar: the number of active processes and, while a script is in use, its name. The bar is as
'wide as the window, so more of a long name shows when the window is made wider.
Private Sub ShowStatusText()
  Dim s As String
  If PinFailCount = 1 Then
    s = "Processor " & PinFailList & " could not be used: its worker could not be pinned to it."
  ElseIf PinFailCount > 1 Then
    s = "Processors " & PinFailList & " could not be used: their workers could not be pinned to them."
  Else
    s = StatusBase
    If (RunsWhat <> "") And (s <> "") Then s = s & " Script: " & RunsWhat
  End If
  Status1.Text = FitText(s, (Status1.Width - (Screen.TwipsPerPixelX * 10)))
End Sub

Private Sub MoveObjects()
  On Error GoTo MoveError 'We don't check for invalid values or if the window is too small.
                          'We just ignore any errors and move on.
  CPUView1.Move 30, 30
  chkOnTop.Move 90, (Screen.TwipsPerPixelX * 27)
  chkLiveUpdate.Move chkOnTop.Left, ((chkOnTop.Top + chkOnTop.Height) + (Screen.TwipsPerPixelX * 7))
  txtInterval.Top = ((chkLiveUpdate.Top + chkLiveUpdate.Height) + (Screen.TwipsPerPixelY * 7))
  lblInterval.Move chkLiveUpdate.Left, (txtInterval.Top + ((txtInterval.Height - lblInterval.Height) \ 2))
  txtInterval.Left = ((lblInterval.Left + lblInterval.Width) + (Screen.TwipsPerPixelX * 3))
  cmdInterval.Move ((txtInterval.Left + txtInterval.Width) + (Screen.TwipsPerPixelX * 5)), txtInterval.Top
  frmOptions.Width = (chkOnTop.Width + (chkOnTop.Left * 2))
  frmOptions.Move (Me.ScaleWidth - (frmOptions.Width + CPUView1.Left)), CPUView1.Top, frmOptions.Width, ((cmdInterval.Top + cmdInterval.Height) + chkOnTop.Left)
  CPUView1.Width = (frmOptions.Left - (CPUView1.Left * 2))
  CPUView1.Height = (Status1.Top - (CPUView1.Top + Screen.TwipsPerPixelY))
  Dim t As Long, v As Long
  t = ((frmOptions.Top + frmOptions.Height) + (Screen.TwipsPerPixelY * 5))
  v = ((Status1.Top - t) - (cmdStartAll.Height * 2))
  v = (v \ 3)
  cmdStartAll.Top = (t + v)
  cmdStopAll.Top = ((cmdStartAll.Top + cmdStartAll.Height) + v)
  cmdStartAll.Left = (frmOptions.Left + ((frmOptions.Width - cmdStartAll.Width) \ 2))
  cmdStopAll.Left = cmdStartAll.Left
  'The script row sits in the gap between the options and "Engage All Cores". Only when the gap is
  'too small for it, the two big buttons move down.
  Dim rowTop As Long
  rowTop = t
  If v > cmdScript.Height Then rowTop = (t + ((v - cmdScript.Height) \ 2))
  cmdScript.Move ((frmOptions.Left + frmOptions.Width) - cmdScript.Width), rowTop
  lblRuns.Move (frmOptions.Left + (Screen.TwipsPerPixelX * 6)), (rowTop + ((cmdScript.Height - lblRuns.Height) \ 2)), _
               ((cmdScript.Left - (Screen.TwipsPerPixelX * 6)) - (frmOptions.Left + (Screen.TwipsPerPixelX * 6)))
  If cmdStartAll.Top < ((rowTop + cmdScript.Height) + (Screen.TwipsPerPixelY * 4)) Then
    cmdStartAll.Top = ((rowTop + cmdScript.Height) + (Screen.TwipsPerPixelY * 4))
    If cmdStopAll.Top < ((cmdStartAll.Top + cmdStartAll.Height) + (Screen.TwipsPerPixelY * 4)) Then
      cmdStopAll.Top = ((cmdStartAll.Top + cmdStartAll.Height) + (Screen.TwipsPerPixelY * 4))
    End If
  End If
  ShowRunsText
  On Error GoTo 0 'Don't forget to reset the error handler.
  Exit Sub
MoveError:
  Resume Next
End Sub

Private Sub SetInitialValues()
  LoadUISettings
  chkOnTop.Value = IIf(o_OnTop, vbChecked, vbUnchecked)
  chkLiveUpdate.Value = IIf(o_LiveUpdate, vbChecked, vbUnchecked)
  CPUView1.UpdateInterval = o_UpdateInterval
  txtInterval.Text = CStr(CPUView1.UpdateInterval)
  Status1.Text = ""
End Sub

Private Sub LoadUISettings()
  Dim tRect As RECT
  o_OnTop = GetSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_ONTOP, True)
  o_LiveUpdate = GetSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_LIVEUPDATE, True)
  o_UpdateInterval = GetSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_UPDATEINTERVAL, 1000)
  With tRect
    .Left = GetSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_LEFT, Me.Left)
    .Top = GetSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_TOP, Me.Top)
    .Right = GetSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_WIDTH, Me.Width)
    .Bottom = GetSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_HEIGHT, Me.Height)
    Me.Move .Left, .Top, .Right, .Bottom
  End With
End Sub

Private Sub SaveUISettings()
  SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_ONTOP, (chkOnTop.Value = vbChecked)
  SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_LIVEUPDATE, (chkLiveUpdate.Value = vbChecked)
  SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_UPDATEINTERVAL, CPUView1.UpdateInterval
  SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_LEFT, Me.Left
  SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_TOP, Me.Top
  SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_WIDTH, Me.Width
  SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_HEIGHT, Me.Height
End Sub

Private Function GetIntervalTextValue() As Long
  'Returns 0 for anything that is not a whole number from 1 to MAX_UPDATE_INTERVAL.
  Dim t As String
  t = Trim$(txtInterval.Text)
  If (Len(t) = 0 Or Len(t) > Len(CStr(MAX_UPDATE_INTERVAL))) Then Exit Function
  If IsDigitsOnly(t) = False Then Exit Function
  If CLng(t) <= MAX_UPDATE_INTERVAL Then GetIntervalTextValue = CLng(t)
End Function

Private Function IsDigitsOnly(Text As String) As Boolean
  Dim i As Long
  If Len(Text) = 0 Then Exit Function
  For i = 1 To Len(Text)
    If (Mid$(Text, i, 1) < "0" Or Mid$(Text, i, 1) > "9") Then Exit Function
  Next
  IsDigitsOnly = True
End Function

Private Sub CheckIntervalText()
  Dim v As Long, e As Boolean
  v = GetIntervalTextValue()
  If v > 0 Then e = Not (v = CPUView1.UpdateInterval) Else e = False
  If (e = True And CPUView1.AutoUpdate = True) Then cmdInterval.Enabled = True Else cmdInterval.Enabled = False
  txtInterval.Enabled = CPUView1.AutoUpdate
End Sub

Private Sub SetStatusTimer()
  KillStatusTimer
  Set StatusTimer = New CPUTimer
  StatusTimer.Interval = 500
  StatusTimer.Enabled = True
End Sub

Private Sub KillStatusTimer()
  If StatusTimer Is Nothing Then Exit Sub
  StatusTimer.Enabled = False
  Set StatusTimer = Nothing
End Sub

Private Sub CheckActiveProcesses()
  Dim i As Long, p As Long
  Call ReadFromSharedMemory(True)
  For i = 1 To TotalCores
    With SharedMemory.Instances(i)
      Select Case .mProcessID
        Case 0, -1
          CPUView1.CPUIsBusy(i) = False
          CPUView1.CPUIsHibernating(i) = False
        Case Else
          If IsProcessAlive(.mProcessID) = False Then
            If .mStatus = MEMSTATUS_PINFAILED Then ShowPinFailed i
            ClearSharedMemoryIndex i
            CPUView1.CPUIsBusy(i) = False
            CPUView1.CPUIsHibernating(i) = False
          Else
            If .mStatus = MEMSTATUS_RUNNING Then
              p = (p + 1)
              CPUView1.CPUIsBusy(i) = True
              CPUView1.CPUIsHibernating(i) = False
            ElseIf .mStatus = MEMSTATUS_HIBERNATING Then
              If IsHibernated = True Then
                p = (p + 1)
                CPUView1.CPUIsHibernating(i) = True
              Else
                Call WriteSharedField(i, SHAREDFIELD_COMMAND, MEMMSG_RESUME)
              End If
            Else
              CPUView1.CPUIsBusy(i) = False
              CPUView1.CPUIsHibernating(i) = False
            End If
          End If
      End Select
    End With
  Next
  StatusBase = Replace$(STATUS_TEXT, "%p%", CStr(p))
  ShowStatusText
  cmdStopAll.Enabled = Not (p = 0)
  cmdStartAll.Enabled = (p < TotalCores)
End Sub

'A worker ended because it could not be pinned to its processor (frmStress): the processor gets a magenta edge
'and the status bar says which one, until PINFAIL_SHOW_MS after the last such processor.
Private Sub ShowPinFailed(Slot As Long)
  If CPUView1.CPUIsPinFailed(Slot) = False Then
    If PinFailCount = 0 Then PinFailList = CStr(Slot) Else PinFailList = PinFailList & ", " & CStr(Slot)
    PinFailCount = (PinFailCount + 1)
    CPUView1.CPUIsPinFailed(Slot) = True
  End If
  If PinFailTimer Is Nothing Then Set PinFailTimer = New CPUTimer
  PinFailTimer.Interval = PINFAIL_SHOW_MS
  PinFailTimer.Enabled = True
End Sub

Private Sub PinFailTimer_Timer()
  Dim i As Long
  PinFailTimer.Enabled = False
  For i = 1 To TotalCores
    CPUView1.CPUIsPinFailed(i) = False
  Next
  PinFailList = ""
  PinFailCount = 0
  ShowStatusText
End Sub

Private Sub StartAllStressers()
  Dim i As Long
  Call ReadFromSharedMemory(True)
  For i = 1 To TotalCores
    With SharedMemory.Instances(i)
      If .mProcessID = -1 Then
        'reserved
      ElseIf .mProcessID = 0 Then
        LaunchNewStresser i
      Else
        If IsProcessAlive(.mProcessID) = True Then
          Select Case .mStatus
            Case MEMSTATUS_IDLE
              Call WriteSharedField(i, SHAREDFIELD_COMMAND, MEMMSG_RUNSTRESS)
            Case MEMSTATUS_HIBERNATING
              Call WriteSharedField(i, SHAREDFIELD_COMMAND, MEMMSG_RESUME)
          End Select
        Else
          ClearSharedMemoryIndex i
          LaunchNewStresser i
        End If
      End If
    End With
  Next
End Sub

Private Sub CloseAllStressers(Optional StopOnly As Boolean = False)
  If StopOnly Then
    DispatchCommandToWorkers MEMMSG_STOPSTRESS, MEMSTATUS_RUNNING
    DispatchCommandToWorkers MEMMSG_STOPSTRESS, MEMSTATUS_HIBERNATING
  Else
    DispatchCommandToWorkers MEMMSG_EXIT
  End If
End Sub

Private Sub HibernateAllStressers()
  DispatchCommandToWorkers MEMMSG_HIBERNATE, MEMSTATUS_RUNNING
End Sub

Private Sub ResumeAllStressers()
  DispatchCommandToWorkers MEMMSG_RESUME, MEMSTATUS_HIBERNATING
End Sub

Private Sub DispatchCommandToWorkers(NewCommand As Long, Optional CheckStatus As Long = &H0)
  Dim i As Long, SetMsg As Boolean
  Call ReadFromSharedMemory(True)
  For i = 1 To TotalCores
    SetMsg = False
    With SharedMemory.Instances(i)
      If .mProcessID <> 0 Then
        If CheckStatus = &H0 Then SetMsg = True Else If .mStatus = CheckStatus Then SetMsg = True
      End If
      If SetMsg = True Then Call WriteSharedField(i, SHAREDFIELD_COMMAND, NewCommand)
    End With
  Next
End Sub

Private Sub chkLiveUpdate_Click()
  CPUView1.AutoUpdate = (chkLiveUpdate.Value = vbChecked)
  CheckIntervalText
End Sub

'The script editor must be on top whenever this window is, or this window would cover it.
Friend Function IsOnTop() As Boolean
  IsOnTop = (chkOnTop.Value = vbChecked)
End Function

Private Sub chkOnTop_Click()
  WindowOnTop Me.hWnd, (chkOnTop.Value = vbChecked)
  If ScriptEditorLoaded = True Then WindowOnTop frmScript.hWnd, (chkOnTop.Value = vbChecked)
End Sub

Private Sub cmdInterval_Click()
  Dim v As Long
  v = GetIntervalTextValue()
  If v > 0 Then CPUView1.UpdateInterval = v
  CheckIntervalText
End Sub

Private Sub cmdScript_Click()
  frmScript.ShowEditor
End Sub

Private Sub cmdStartAll_Click()
  cmdStartAll.Enabled = False
  cmdStopAll.Enabled = False
  StartAllStressers
End Sub

Private Sub cmdStopAll_Click()
  CloseAllStressers True
End Sub

Private Sub CPUView1_Click(Index As Long)
  Call ReadFromSharedMemory(False, Index)
  With SharedMemory.Instances(Index)
    If .mProcessID = 0 Then
      LaunchNewStresser Index
    Else
      If .mProcessID <> -1 Then
        If IsProcessAlive(.mProcessID) = False Then
          ClearSharedMemoryIndex Index
          LaunchNewStresser Index
        Else
          If .mStatus = MEMSTATUS_RUNNING Then
            Call WriteSharedField(Index, SHAREDFIELD_COMMAND, MEMMSG_STOPSTRESS)
          ElseIf .mStatus = MEMSTATUS_IDLE Then
            Call WriteSharedField(Index, SHAREDFIELD_COMMAND, MEMMSG_RUNSTRESS)
          End If
        End If
      End If
    End If
  End With
End Sub

Private Sub Form_Resize()
  MoveObjects
End Sub

Private Sub CPUView1_RightClick(Index As Long)
  MenuSlot = Index
  If MenuTimer Is Nothing Then Set MenuTimer = New CPUTimer
  MenuTimer.Interval = 10
  MenuTimer.Enabled = True
End Sub

Private Sub MenuTimer_Timer()
  MenuTimer.Enabled = False
  ShowScriptMenu MenuSlot
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
  'The script editor may hold unsaved changes. Only the user's own closing can be called off.
  If (ScriptEditorLoaded = True) And (UnloadMode = vbFormControlMenu) Then
    If frmScript.ConfirmDiscard() = False Then Cancel = True
  End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
  If ScriptEditorLoaded = True Then Unload frmScript
  Set PopMenu = Nothing
  If MenuFormLoaded = True Then Unload frmMenu
  If Not MenuTimer Is Nothing Then
    MenuTimer.Enabled = False
    Set MenuTimer = Nothing
  End If
  KillStatusTimer
  If Not PinFailTimer Is Nothing Then
    PinFailTimer.Enabled = False
    Set PinFailTimer = Nothing
  End If
  CloseAllStressers
  ClearSharedMemoryIndex SharedMemOffset
  SaveUISettings
  UnloadAll
End Sub

Private Sub StatusTimer_Timer()
  StatusTimer.Enabled = False
  If ExitNow Then Unload Me: Exit Sub
  CheckActiveProcesses
  Call DoEvents2(Me.hWnd)
  StatusTimer.Enabled = True
End Sub

Private Sub txtInterval_Change()
  With txtInterval
    If .Text = "" Then
      'Empty is allowed while typing. (Assigning "" to the Long LastGoodTextVal raised error 13.)
    ElseIf IsDigitsOnly(.Text) = False Or Len(.Text) > Len(CStr(MAX_UPDATE_INTERVAL)) Then
      ChangedByCode = True
      txtInterval.Text = LastGoodTextVal
      ChangedByCode = False
    Else
      LastGoodTextVal = CLng(.Text)
    End If
  End With
  CheckIntervalText
End Sub

Private Sub txtInterval_GotFocus()
  With txtInterval
    .SelStart = 0
    .SelLength = Len(.Text)
  End With
End Sub

Private Sub txtInterval_KeyDown(KeyCode As Integer, Shift As Integer)
  Select Case KeyCode
    Case vbKeyUp, vbKeyDown, vbKeyLeft, vbKeyRight, vbKeyHome, vbKeyEnd, vbKeyDelete, vbKeyBack
      'do nothing...
    Case Else
      KeyCode = 0
  End Select
End Sub

Private Sub txtInterval_KeyPress(KeyAscii As Integer)
  If KeyAscii = vbKeyBack Then Exit Sub 'vbKeyDelete is a key code; as KeyAscii, 46 is "."
  If (KeyAscii < 48 Or KeyAscii > 57) Then KeyAscii = 0
End Sub
