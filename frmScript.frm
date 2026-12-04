VERSION 5.00
Begin VB.Form frmScript
   BackColor       =   &H00202020&
   BorderStyle     =   5  'Sizable ToolWindow
   Caption         =   "Script"
   ClientHeight    =   7200
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   9600
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7200
   ScaleWidth      =   9600
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin CPU_Stress.Button cmdBuiltIn
      Height          =   390
      Left            =   7680
      TabIndex        =   9
      Top             =   6690
      Width           =   1800
      _ExtentX        =   3175
      _ExtentY        =   688
      Caption         =   "Use built-in"
      FontName        =   "Consolas"
      FontSize        =   9
      FontBold        =   -1  'True
   End
   Begin CPU_Stress.Button cmdUse
      Height          =   390
      Left            =   5340
      TabIndex        =   8
      Top             =   6690
      Width           =   2250
      _ExtentX        =   3969
      _ExtentY        =   688
      Caption         =   "Use this script"
      BackColor       =   5023791
      HoverColor      =   6339651
      PressedColor    =   4033061
      ForeColor       =   15463654
      DisabledBackColor=   6455130
      DisabledTextColor=   13355947
      ButtonStyle     =   2
      FontName        =   "Consolas"
      FontSize        =   9
      FontBold        =   -1  'True
   End
   Begin CPU_Stress.Button cmdCheck
      Height          =   390
      Left            =   4200
      TabIndex        =   7
      Top             =   6690
      Width           =   1050
      _ExtentX        =   1852
      _ExtentY        =   688
      Caption         =   "Check"
      FontName        =   "Consolas"
      FontSize        =   9
      FontBold        =   -1  'True
   End
   Begin VB.TextBox txtCode
      Appearance      =   0  'Flat
      BackColor       =   &H00202020&
      BeginProperty Font
         Name            =   "Consolas"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00E0E0E0&
      Height          =   5400
      Left            =   120
      MultiLine       =   -1  'True
      ScrollBars      =   3  'Both
      TabIndex        =   0
      Top             =   630
      Width           =   9360
   End
   Begin VB.TextBox txtMs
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
      Left            =   8880
      MaxLength       =   4
      TabIndex        =   6
      Text            =   "150"
      Top             =   165
      Width           =   600
   End
   Begin CPU_Stress.Button cmdSaveAs
      Height          =   390
      Left            =   3210
      TabIndex        =   4
      Top             =   120
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   688
      Caption         =   "Save as..."
      FontName        =   "Consolas"
      FontSize        =   9
      FontBold        =   -1  'True
   End
   Begin CPU_Stress.Button cmdSave
      Height          =   390
      Left            =   2220
      TabIndex        =   3
      Top             =   120
      Width           =   900
      _ExtentX        =   1588
      _ExtentY        =   688
      Caption         =   "Save"
      FontName        =   "Consolas"
      FontSize        =   9
      FontBold        =   -1  'True
   End
   Begin CPU_Stress.Button cmdOpen
      Height          =   390
      Left            =   1110
      TabIndex        =   2
      Top             =   120
      Width           =   1020
      _ExtentX        =   1799
      _ExtentY        =   688
      Caption         =   "Open..."
      FontName        =   "Consolas"
      FontSize        =   9
      FontBold        =   -1  'True
   End
   Begin CPU_Stress.Button cmdNew
      Height          =   390
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   900
      _ExtentX        =   1588
      _ExtentY        =   688
      Caption         =   "New"
      FontName        =   "Consolas"
      FontSize        =   9
      FontBold        =   -1  'True
   End
   Begin VB.Label lblStatus
      BackStyle       =   0  'Transparent
      Caption         =   ""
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
      Height          =   450
      Left            =   120
      TabIndex        =   10
      Top             =   6120
      Width           =   9360
   End
   Begin VB.Label lblMs
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Milliseconds per run:"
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
      Left            =   6540
      TabIndex        =   5
      Top             =   210
      Width           =   2205
   End
End
Attribute VB_Name = "frmScript"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'The script editor: a plain text box for a user script (script-language.md), open/save as .ucs, and the
'buttons that put the script in use on all processors or go back to the built-in stress code.
'The window is hidden, not unloaded, when the user closes it, so the text stays. The main window
'unloads it when the program ends (and asks about unsaved changes first: ConfirmDiscard).

Private Const COLOR_STATUS_ERROR As Long = &H8080FF
Private Const COLOR_STATUS_OK As Long = &H80D080

Dim m_FileName As String    'Full path, "" = not saved yet.
Dim m_Dirty As Boolean      'The text has unsaved changes.
Dim m_ByCode As Boolean     'The code is changing a text box: ignore its Change event.
Dim m_HasText As Boolean    'The first script has been set up.

'Shows the editor (called by the main window).
Friend Sub ShowEditor()
  If m_HasText = False Then
    SetScriptText NewScriptText(), ""
    m_HasText = True
    If HasSharedScriptArea() = False Then
      ShowStatus "Scripts cannot be used right now: another program created the shared memory in an old size. Close all CPU-Stress windows and start again.", True
      cmdUse.Enabled = False
    Else
      ShowStatus "Write a script, then press 'Use this script'. 'Check' only looks for errors.", False
    End If
  End If
  Me.Show vbModeless, frmMain
  WindowOnTop Me.hWnd, frmMain.IsOnTop()  'A main window that is "always on top" would cover the editor.
  On Error Resume Next
  txtCode.SetFocus
  On Error GoTo 0
End Sub

'True when the text may be thrown away (it is saved, or the user said so).
Friend Function ConfirmDiscard() As Boolean
  If m_Dirty = False Then
    ConfirmDiscard = True
    Exit Function
  End If
  Select Case MsgBox("The script has unsaved changes." & vbCrLf & "Save them?", vbYesNoCancel Or vbQuestion, "Script - " & GetApplicationName)
    Case vbYes
      ConfirmDiscard = SaveScript(False)
    Case vbNo
      ConfirmDiscard = True
  End Select
End Function

Private Function NewScriptText() As String
  NewScriptText = "; CPU-Stress script. Only registers and numbers, no jumps (see the Readme)." & vbCrLf & _
                  "ms " & ASM_DEFAULT_MS & vbCrLf & vbCrLf & _
                  "init:" & vbCrLf & _
                  "  mov eax, 0x3FC00000        ; 1.5 as a 32-bit float" & vbCrLf & _
                  "  movd xmm0, eax" & vbCrLf & _
                  "  pshufd xmm0, xmm0, 0" & vbCrLf & _
                  "  movaps xmm1, xmm0" & vbCrLf & vbCrLf & _
                  "loop:" & vbCrLf & _
                  "  mulps xmm2, xmm0" & vbCrLf & _
                  "  addps xmm3, xmm1" & vbCrLf
End Function

Private Sub SetScriptText(Text As String, FileName As String)
  m_ByCode = True
  txtCode.Text = Text
  m_ByCode = False
  m_FileName = FileName
  m_Dirty = False
  SyncMsFromText
  UpdateCaption
End Sub

Private Function ScriptTitle() As String
  Dim p As Long
  If m_FileName = "" Then
    ScriptTitle = "unsaved script"
  Else
    p = InStrRev(m_FileName, "\")
    ScriptTitle = Mid$(m_FileName, (p + 1))
  End If
End Function

Private Sub UpdateCaption()
  Me.Caption = "Script - " & ScriptTitle() & IIf(m_Dirty, " *", "")
End Sub

Private Sub ShowStatus(Text As String, IsError As Boolean, Optional IsGood As Boolean = False)
  If IsError = True Then
    lblStatus.ForeColor = COLOR_STATUS_ERROR
  ElseIf IsGood = True Then
    lblStatus.ForeColor = COLOR_STATUS_OK
  Else
    lblStatus.ForeColor = COLOR_TEXT
  End If
  lblStatus.Caption = Text
End Sub

'--- Files ---

Private Function WriteTextFile(FileName As String, Text As String) As Boolean
  Dim f As Integer
  On Error GoTo Failed
  f = FreeFile
  Open FileName For Output As #f
  Close #f
  Open FileName For Binary Access Write As #f
  Put #f, , Text
  Close #f
  WriteTextFile = True
  Exit Function
Failed:
  On Error Resume Next
  Close #f
End Function

Private Sub NewScript()
  If ConfirmDiscard() = False Then Exit Sub
  SetScriptText NewScriptText(), ""
  ShowStatus "New script.", False
End Sub

Private Sub OpenScript()
  Dim n As String, t As String
  If ConfirmDiscard() = False Then Exit Sub
  n = ScriptAskFileName(Me.hWnd, False, m_FileName)
  If n = "" Then Exit Sub
  If ScriptReadFile(n, t) = False Then
    ShowStatus "Could not read " & n, True
    Exit Sub
  End If
  SetScriptText t, n
  ShowStatus "Opened " & n, False
End Sub

'Saves to the script's file, or asks for a name (AskName, or when it has none). False = not saved.
Private Function SaveScript(AskName As Boolean) As Boolean
  Dim n As String
  n = m_FileName
  If (AskName = True) Or (n = "") Then
    n = ScriptAskFileName(Me.hWnd, True, m_FileName)
    If n = "" Then Exit Function
  End If
  If WriteTextFile(n, txtCode.Text) = False Then
    ShowStatus "Could not write " & n, True
    Exit Function
  End If
  m_FileName = n
  m_Dirty = False
  UpdateCaption
  ShowStatus "Saved " & n, False
  SaveScript = True
End Function

'--- The ms box and the "ms N" line of the script ---

'Finds the first "ms" line. LineStart is its 1-based position in Text, LineLen its length without the
'line end, Value the number on it (0 = not a valid number).
Private Function FindMsLine(Text As String, LineStart As Long, LineLen As Long, Value As Long) As Boolean
  Dim p As Long, q As Long, t As String, c As Long, v As String
  p = 1
  Do While p <= Len(Text)
    q = InStr(p, Text, vbCrLf)
    If q = 0 Then q = (Len(Text) + 1)
    t = Replace$(Mid$(Text, p, (q - p)), vbTab, " ")
    c = InStr(t, ";")
    If c <> 0 Then t = Left$(t, (c - 1))
    t = LCase$(Trim$(t))
    If (t = "ms") Or (Left$(t, 3) = "ms ") Then
      LineStart = p
      LineLen = (q - p)
      v = Trim$(Mid$(t, 3))
      Value = 0
      If (Len(v) >= 1) And (Len(v) <= 4) Then
        If IsDigits(v) = True Then Value = CLng(v)
      End If
      FindMsLine = True
      Exit Function
    End If
    p = (q + 2)
  Loop
End Function

Private Function IsDigits(Text As String) As Boolean
  Dim i As Long
  If Len(Text) = 0 Then Exit Function
  For i = 1 To Len(Text)
    If (Mid$(Text, i, 1) < "0") Or (Mid$(Text, i, 1) > "9") Then Exit Function
  Next
  IsDigits = True
End Function

'Shows the script's ms value in the box (the default when the script has no ms line).
Private Sub SyncMsFromText()
  Dim p As Long, n As Long, v As Long, t As String
  t = txtCode.Text
  If FindMsLine(t, p, n, v) = False Then v = ASM_DEFAULT_MS
  If v = 0 Then Exit Sub  'Not a number yet: leave the box alone while the user types.
  If txtMs.Text = CStr(v) Then Exit Sub
  m_ByCode = True
  txtMs.Text = CStr(v)
  m_ByCode = False
End Sub

'Writes the value of the box into the script: changes its ms line, or adds one at the top.
Private Sub SyncMsToText(ByVal NewValue As Long)
  Dim t As String, p As Long, n As Long, v As Long, oldLine As String, c As Long, tail As String
  t = txtCode.Text
  If FindMsLine(t, p, n, v) = True Then
    If v = NewValue Then Exit Sub
    oldLine = Mid$(t, p, n)
    c = InStr(oldLine, ";")
    If c <> 0 Then tail = "  " & Mid$(oldLine, c)
    t = Left$(t, (p - 1)) & "ms " & NewValue & tail & Mid$(t, (p + n))
  Else
    If NewValue = ASM_DEFAULT_MS Then Exit Sub
    t = "ms " & NewValue & vbCrLf & t
  End If
  m_ByCode = True
  txtCode.Text = t
  m_ByCode = False
  m_Dirty = True
  UpdateCaption
End Sub

'--- Assembling and using the script ---

'Selects line LineNo (1-based) in the text box.
Private Sub SelectLine(ByVal LineNo As Long)
  Dim t As String, p As Long, q As Long, i As Long
  t = txtCode.Text
  p = 1
  For i = 2 To LineNo
    q = InStr(p, t, vbCrLf)
    If q = 0 Then Exit For
    p = (q + 2)
  Next
  q = InStr(p, t, vbCrLf)
  If q = 0 Then q = (Len(t) + 1)
  txtCode.SelStart = (p - 1)
  txtCode.SelLength = (q - p)
  On Error Resume Next
  txtCode.SetFocus
  On Error GoTo 0
End Sub

'Assembles the script and checks it against this CPU. With PutInUse it is then published and assigned
'to all processors.
Private Sub CheckScript(PutInUse As Boolean)
  Dim res As ASM_RESULT, kernel() As Byte, size As Long, missing As Long, i As Long, info As String
  Dim errText As String, errLine As Long
  If AsmAssemble(txtCode.Text, res) = False Then
    If res.ErrorLine > 0 Then
      ShowStatus "Line " & res.ErrorLine & ": " & res.ErrorText, True
      SelectLine res.ErrorLine
    Else
      ShowStatus res.ErrorText, True
    End If
    Exit Sub
  End If
  missing = (res.Features And (Not GetCPUScriptFeatures()))
  If missing <> 0 Then
    ShowStatus "This CPU cannot run the script. It lacks: " & AsmFeatureNames(missing) & ".", True
    Exit Sub
  End If
  size = AsmBuildKernel(res, kernel)
  info = (res.InitSize + res.LoopSize) & " bytes of code, " & res.TargetMs & " ms per run"
  If res.Features <> 0 Then info = info & ", uses " & AsmFeatureNames(res.Features)
  If PutInUse = False Then
    ShowStatus "No errors: " & info & ".", False, True
    Exit Sub
  End If
  'The script goes into the list of loaded scripts (modScripts) under its file name, so the right-click
  'menu of the CPU view offers it too, and every processor is switched to it.
  i = ScriptPublish(m_FileName, txtCode.Text, errText, errLine, info)
  If i = 0 Then
    ShowStatus errText, True
    Exit Sub
  End If
  ScriptAssignAll i
  frmMain.RefreshScriptState
  ShowStatus "In use on all processors: " & info & ".", False, True
End Sub

Private Sub UseBuiltIn()
  ScriptAssignAll 0
  frmMain.RefreshScriptState
  ShowStatus "All processors use the built-in stress code again.", False
End Sub

'--- Events ---

Private Sub cmdNew_Click()
  NewScript
End Sub

Private Sub cmdOpen_Click()
  OpenScript
End Sub

Private Sub cmdSave_Click()
  Call SaveScript(False)
End Sub

Private Sub cmdSaveAs_Click()
  Call SaveScript(True)
End Sub

Private Sub cmdCheck_Click()
  CheckScript False
End Sub

Private Sub cmdUse_Click()
  CheckScript True
End Sub

Private Sub cmdBuiltIn_Click()
  UseBuiltIn
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
  If Shift = vbCtrlMask Then
    Select Case KeyCode
      Case vbKeyS
        KeyCode = 0
        Call SaveScript(False)
      Case vbKeyO
        KeyCode = 0
        OpenScript
      Case vbKeyN
        KeyCode = 0
        NewScript
    End Select
  ElseIf (Shift = 0) And (KeyCode = vbKeyF5) Then
    KeyCode = 0
    If cmdUse.Enabled = True Then CheckScript True
  End If
End Sub

Private Sub Form_Load()
  ScriptEditorLoaded = True
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
  'The close button only hides the window: the text stays and a script in use keeps running.
  If UnloadMode = vbFormControlMenu Then
    Cancel = True
    Me.Hide
  End If
End Sub

Private Sub Form_Resize()
  Dim px As Long, w As Long, h As Long, y As Long
  On Error GoTo MoveError 'As in frmMain: ignore errors when the window is too small.
  If Me.WindowState = vbMinimized Then Exit Sub
  px = Screen.TwipsPerPixelX
  w = Me.ScaleWidth
  h = Me.ScaleHeight
  cmdNew.Move (px * 8), (px * 8)
  cmdOpen.Move ((cmdNew.Left + cmdNew.Width) + (px * 6)), cmdNew.Top
  cmdSave.Move ((cmdOpen.Left + cmdOpen.Width) + (px * 6)), cmdNew.Top
  cmdSaveAs.Move ((cmdSave.Left + cmdSave.Width) + (px * 6)), cmdNew.Top
  txtMs.Move (w - (txtMs.Width + (px * 8))), (cmdNew.Top + ((cmdNew.Height - txtMs.Height) \ 2))
  lblMs.Move (txtMs.Left - (lblMs.Width + (px * 6))), (txtMs.Top + ((txtMs.Height - lblMs.Height) \ 2))
  y = (h - (cmdUse.Height + (px * 8)))
  cmdBuiltIn.Move (w - (cmdBuiltIn.Width + (px * 8))), y
  cmdUse.Move (cmdBuiltIn.Left - (cmdUse.Width + (px * 6))), y
  cmdCheck.Move (cmdUse.Left - (cmdCheck.Width + (px * 6))), y
  lblStatus.Move (px * 8), (y - (lblStatus.Height + (px * 6))), (w - (px * 16))
  y = ((cmdNew.Top + cmdNew.Height) + (px * 8))
  txtCode.Move (px * 8), y, (w - (px * 16)), (lblStatus.Top - (y + (px * 6)))
  On Error GoTo 0
  Exit Sub
MoveError:
  Resume Next
End Sub

Private Sub Form_Unload(Cancel As Integer)
  ScriptEditorLoaded = False
End Sub

Private Sub txtCode_Change()
  If m_ByCode = True Then Exit Sub
  If m_Dirty = False Then
    m_Dirty = True
    UpdateCaption
  End If
  SyncMsFromText
End Sub

Private Sub txtMs_Change()
  Dim t As String, v As Long
  If m_ByCode = True Then Exit Sub
  t = txtMs.Text
  If IsDigits(t) = False Then Exit Sub
  v = CLng(t)
  If (v < ASM_MIN_MS) Or (v > ASM_MAX_MS) Then Exit Sub
  SyncMsToText v
End Sub

Private Sub txtMs_GotFocus()
  txtMs.SelStart = 0
  txtMs.SelLength = Len(txtMs.Text)
End Sub

Private Sub txtMs_KeyPress(KeyAscii As Integer)
  If KeyAscii = vbKeyBack Then Exit Sub
  If (KeyAscii < 48) Or (KeyAscii > 57) Then KeyAscii = 0
End Sub
