Attribute VB_Name = "modScripts"
Option Explicit

'The main window's list of loaded user scripts. Each loaded script sits in one entry of the script
'library in the shared memory (modSharedMemory); a logical processor (slot) runs the entry it has been
'assigned, or the built-in stress code. The script editor and the right-click menu of the CPU view
'both work through this module.

Global Const SCRIPT_EXTENSION As String = "ucs"

Private Const OFN_OVERWRITEPROMPT As Long = &H2&
Private Const OFN_HIDEREADONLY As Long = &H4&
Private Const OFN_PATHMUSTEXIST As Long = &H800&
Private Const OFN_FILEMUSTEXIST As Long = &H1000&
Private Const OFN_EXPLORER As Long = &H80000

Private Type OPENFILENAME
  lStructSize As Long
  hwndOwner As Long
  hInstance As Long
  lpstrFilter As String
  lpstrCustomFilter As String
  nMaxCustFilter As Long
  nFilterIndex As Long
  lpstrFile As String
  nMaxFile As Long
  lpstrFileTitle As String
  nMaxFileTitle As Long
  lpstrInitialDir As String
  lpstrTitle As String
  flags As Long
  nFileOffset As Integer
  nFileExtension As Integer
  lpstrDefExt As String
  lCustData As Long
  lpfnHook As Long
  lpTemplateName As String
End Type

Private Declare Function GetOpenFileName Lib "comdlg32.dll" Alias "GetOpenFileNameA" (pOpenfilename As OPENFILENAME) As Long
Private Declare Function GetSaveFileName Lib "comdlg32.dll" Alias "GetSaveFileNameA" (pOpenfilename As OPENFILENAME) As Long

Private Type SCRIPT_ITEM
  Used As Boolean
  Key As String     'Lower-case full path of the script's file; "" = the editor's script that has no file yet.
  Title As String   'What the user sees: the file name without its folder.
End Type

Dim Items(1 To 16) As SCRIPT_ITEM   '1 To SHAREDSCRIPT_ENTRIES

'--- Files ---

'Shows the Windows open or save dialog for a script file. Returns the chosen path, "" = cancelled.
Public Function ScriptAskFileName(ByVal hWndOwner As Long, ForSave As Boolean, InitialName As String) As String
  Dim ofn As OPENFILENAME, r As Long, p As Long
  With ofn
    .lStructSize = Len(ofn)
    .hwndOwner = hWndOwner
    .lpstrFilter = "CPU-Stress scripts (*." & SCRIPT_EXTENSION & ")" & vbNullChar & "*." & SCRIPT_EXTENSION & vbNullChar & _
                   "All files (*.*)" & vbNullChar & "*.*" & vbNullChar & vbNullChar
    .nFilterIndex = 1
    .lpstrFile = InitialName & String$(1024, vbNullChar)
    .nMaxFile = 1024
    .lpstrDefExt = SCRIPT_EXTENSION
    If ForSave = True Then
      .lpstrTitle = "Save script"
      .flags = (OFN_EXPLORER Or OFN_HIDEREADONLY Or OFN_PATHMUSTEXIST Or OFN_OVERWRITEPROMPT)
    Else
      .lpstrTitle = "Open script"
      .flags = (OFN_EXPLORER Or OFN_HIDEREADONLY Or OFN_PATHMUSTEXIST Or OFN_FILEMUSTEXIST)
    End If
  End With
  If ForSave = True Then r = GetSaveFileName(ofn) Else r = GetOpenFileName(ofn)
  If r = 0 Then Exit Function
  p = InStr(ofn.lpstrFile, vbNullChar)
  If p > 1 Then ScriptAskFileName = Left$(ofn.lpstrFile, (p - 1))
End Function

'Reads a script file. Line ends become CR+LF (a text box needs them; the assembler takes any).
Public Function ScriptReadFile(FileName As String, Text As String) As Boolean
  Dim f As Integer
  On Error GoTo Failed
  f = FreeFile
  Open FileName For Binary Access Read As #f
  Text = Space$(LOF(f))
  Get #f, , Text
  Close #f
  Text = Replace$(Replace$(Text, vbCrLf, vbLf), vbCr, vbLf)
  Text = Replace$(Text, vbLf, vbCrLf)
  ScriptReadFile = True
  Exit Function
Failed:
  On Error Resume Next
  Close #f
End Function

'The file name without its folder.
Public Function ScriptFileTitle(FileName As String) As String
  ScriptFileTitle = Mid$(FileName, (InStrRev(FileName, "\") + 1))
End Function

'--- The list ---

Public Function ScriptIsLoaded(ByVal Entry As Long) As Boolean
  If (Entry < 1) Or (Entry > SHAREDSCRIPT_ENTRIES) Then Exit Function
  ScriptIsLoaded = Items(Entry).Used
End Function

Public Function ScriptTitleOf(ByVal Entry As Long) As String
  If (Entry < 1) Or (Entry > SHAREDSCRIPT_ENTRIES) Then Exit Function
  ScriptTitleOf = Items(Entry).Title
End Function

'True when a logical processor has the entry assigned.
Private Function EntryIsAssigned(ByVal Entry As Long) As Boolean
  Dim i As Long
  For i = 1 To TotalCores
    If GetSharedScriptAssignment(i) = Entry Then
      EntryIsAssigned = True
      Exit Function
    End If
  Next
End Function

'The entry for a script: the one it already has, else a free one, else one no processor runs. 0 = none.
Private Function FindEntryFor(Key As String) As Long
  Dim i As Long
  For i = 1 To SHAREDSCRIPT_ENTRIES
    If (Items(i).Used = True) And (Items(i).Key = Key) Then
      FindEntryFor = i
      Exit Function
    End If
  Next
  For i = 1 To SHAREDSCRIPT_ENTRIES
    If Items(i).Used = False Then
      FindEntryFor = i
      Exit Function
    End If
  Next
  For i = 1 To SHAREDSCRIPT_ENTRIES
    If EntryIsAssigned(i) = False Then
      FindEntryFor = i
      Exit Function
    End If
  Next
End Function

'Assembles Source, checks it against this CPU and publishes it to the workers. FileName "" = the
'editor's script without a file. Returns its library entry (1 to SHAREDSCRIPT_ENTRIES); 0 = failed,
'then ErrorText says why and ErrorLine is the line of the script (0 = not tied to a line).
'Info receives a short description ("23 bytes of code, 150 ms per run, uses SSE, SSE2").
Public Function ScriptPublish(FileName As String, Source As String, ErrorText As String, ErrorLine As Long, Optional Info As String) As Long
  Dim res As ASM_RESULT, kernel() As Byte, size As Long, missing As Long, e As Long, k As String
  ErrorText = ""
  ErrorLine = 0
  If HasSharedScriptArea() = False Then
    ErrorText = "Scripts cannot be used right now: another program created the shared memory in an old size. Close all CPU-Stress windows and start again."
    Exit Function
  End If
  If AsmAssemble(Source, res) = False Then
    ErrorText = res.ErrorText
    ErrorLine = res.ErrorLine
    Exit Function
  End If
  missing = (res.Features And (Not GetCPUScriptFeatures()))
  If missing <> 0 Then
    ErrorText = "This CPU cannot run the script. It lacks: " & AsmFeatureNames(missing) & "."
    Exit Function
  End If
  size = AsmBuildKernel(res, kernel)
  k = LCase$(FileName)
  e = FindEntryFor(k)
  If e = 0 Then
    ErrorText = "All " & SHAREDSCRIPT_ENTRIES & " places for scripts are in use by processors. Switch a processor back to 'Built-in' first."
    Exit Function
  End If
  If WriteSharedScript(e, kernel, size, res.Features, res.TargetMs) = 0 Then
    ErrorText = "The script could not be passed to the stressers."
    Exit Function
  End If
  Items(e).Used = True
  Items(e).Key = k
  If FileName = "" Then Items(e).Title = "unsaved script" Else Items(e).Title = ScriptFileTitle(FileName)
  Info = (res.InitSize + res.LoopSize) & " bytes of code, " & res.TargetMs & " ms per run"
  If res.Features <> 0 Then Info = Info & ", uses " & AsmFeatureNames(res.Features)
  ScriptPublish = e
End Function

'Reads a script file and publishes it (see ScriptPublish).
Public Function ScriptLoadFile(FileName As String, ErrorText As String, ErrorLine As Long) As Long
  Dim t As String
  If ScriptReadFile(FileName, t) = False Then
    ErrorText = "Could not read " & FileName
    ErrorLine = 0
    Exit Function
  End If
  ScriptLoadFile = ScriptPublish(FileName, t, ErrorText, ErrorLine)
End Function

'--- Assignments ---

'One logical processor runs library entry Entry (0 = the built-in stress code).
Public Sub ScriptAssign(ByVal Slot As Long, ByVal Entry As Long)
  If (Slot < 1) Or (Slot > TotalCores) Then Exit Sub
  SetSharedScriptAssignment Slot, Entry
End Sub

Public Sub ScriptAssignAll(ByVal Entry As Long)
  Dim i As Long
  For i = 1 To TotalCores
    SetSharedScriptAssignment i, Entry
  Next
End Sub

'What the processors run, for display: "" = all the built-in stress code, a script's title when all
'run that script, otherwise "mixed".
Public Function ScriptSummary() As String
  Dim i As Long, first As Long, a As Long
  If TotalCores < 1 Then Exit Function
  first = GetSharedScriptAssignment(1)
  For i = 2 To TotalCores
    a = GetSharedScriptAssignment(i)
    If a <> first Then
      ScriptSummary = "mixed"
      Exit Function
    End If
  Next
  If first <> 0 Then ScriptSummary = ScriptTitleOf(first)
End Function
