Attribute VB_Name = "modSharedMemory"
Option Explicit

Global Const MEMMSG_RUNSTRESS As Long = &H5
Global Const MEMMSG_STOPSTRESS As Long = &H7
Global Const MEMMSG_EXIT As Long = &H11
Global Const MEMMSG_HIBERNATE As Long = &HB5
Global Const MEMMSG_RESUME As Long = &HC9

Global Const MEMSTATUS_IDLE As Long = &HA0
Global Const MEMSTATUS_RUNNING As Long = &HA2
Global Const MEMSTATUS_EXITING As Long = &HA4
Global Const MEMSTATUS_HIBERNATING As Long = &HA7
Global Const MEMSTATUS_PINFAILED As Long = &HA9  'Left in the slot by a worker that could not be pinned to its processor and ended.

Private Const PAGE_READWRITE As Long = &H4&
Private Const FILE_MAP_ALL_ACCESS As Long = &HF001F

Global Const SHAREDMEM_NAME As String = "Local\UbeCPUStress"

Private Const SHAREDMEM_INSTANCES As Long = 512
Private Const SHAREDMEM_DATASIZE As Long = 16
Private Const SHAREDMEM_SIZE As Long = SHAREDMEM_INSTANCES * SHAREDMEM_DATASIZE

'The script area follows the slots in the same mapping. It carries the kernels of user scripts from the
'main window to the workers (a kernel is built by modAsm.AsmBuildKernel). Offsets from the area's start:
'  +0      Assignments, one Long per slot, written by the main window: the library entry the worker of
'          that slot runs (1 to SHAREDSCRIPT_ENTRIES), or 0 = the built-in kernel.
'  +4096   Reports, two Longs per slot, written by the worker of that slot: the library entry and the
'          change number of the script it runs, or 0, 0 while it runs the built-in kernel.
'  +8192   The library: SHAREDSCRIPT_ENTRIES entries of SHAREDSCRIPT_ENTRY_SIZE bytes, each:
'            +0   change number: 0 = empty, SHAREDSCRIPT_BUSY = the main window is writing it, anything
'                 else = the script published last. The main window writes it last.
'            +4   size of the kernel in bytes (1 to SHAREDSCRIPT_MAX_CODE)
'            +8   CPU features the kernel needs (ASMF_* bits of modAsm)
'            +12  duration of one kernel call in milliseconds
'            +16  the kernel
Global Const SHAREDSCRIPT_ENTRIES As Long = 16
Global Const SHAREDSCRIPT_MAX_CODE As Long = 4080
Global Const SHAREDSCRIPT_BUSY As Long = -1
Private Const SHAREDSCRIPT_ENTRY_SIZE As Long = 4096
Private Const SHAREDSCRIPT_OFFSET As Long = SHAREDMEM_SIZE
Private Const SHAREDSCRIPT_REPORTS As Long = 4096
Private Const SHAREDSCRIPT_LIBRARY As Long = 8192
Private Const SHAREDSCRIPT_SIZE As Long = SHAREDSCRIPT_LIBRARY + (SHAREDSCRIPT_ENTRIES * SHAREDSCRIPT_ENTRY_SIZE)
Private Const SHAREDMEM_TOTAL_SIZE As Long = SHAREDMEM_SIZE + SHAREDSCRIPT_SIZE

Private Type MEMORY_BASIC_INFORMATION
  BaseAddress As Long
  AllocationBase As Long
  AllocationProtect As Long
  RegionSize As Long
  State As Long
  Protect As Long
  lType As Long
End Type

Public Type SHAREDMEM_DATA
  mProcessID As Long
  mAssignedCore As Long
  mCommand As Long
  mStatus As Long
End Type

Public Type SHAREDMEMORY_LAYOUT
  Instances(0 To (SHAREDMEM_INSTANCES - 1)) As SHAREDMEM_DATA
End Type

Private Declare Function CreateFileMapping Lib "kernel32" Alias "CreateFileMappingA" (ByVal hFile As Long, ByVal lpFileMappingAttributes As Long, ByVal flProtect As Long, ByVal dwMaximumSizeHigh As Long, ByVal dwMaximumSizeLow As Long, ByVal lpName As String) As Long
Private Declare Function OpenFileMapping Lib "kernel32" Alias "OpenFileMappingA" (ByVal dwDesiredAccess As Long, ByVal bInheritHandle As Long, ByVal lpName As String) As Long
Private Declare Function MapViewOfFile Lib "kernel32" (ByVal hFileMappingObject As Long, ByVal dwDesiredAccess As Long, ByVal dwFileOffsetHigh As Long, ByVal dwFileOffsetLow As Long, ByVal dwNumberOfBytesToMap As Long) As Long
Private Declare Function UnmapViewOfFile Lib "kernel32" (ByVal lpBaseAddress As Long) As Long
Private Declare Function InterlockedCompareExchange Lib "kernel32" (ByVal Destination As Long, ByVal Exchange As Long, ByVal Comperand As Long) As Long
Private Declare Function VirtualQuery Lib "kernel32" (ByVal lpAddress As Long, lpBuffer As MEMORY_BASIC_INFORMATION, ByVal dwLength As Long) As Long

'Byte offsets of the fields in SHAREDMEM_DATA. Aligned 4-byte reads and writes are atomic on x86,
'so single fields can be written without disturbing the fields another process owns.
'Ownership: the main window writes mCommand (and the whole slot while launching a worker);
'a worker writes mStatus and mProcessID, and clears mCommand only with TakeSharedCommand.
Global Const SHAREDFIELD_PROCESSID As Long = 0
Global Const SHAREDFIELD_ASSIGNEDCORE As Long = 4
Global Const SHAREDFIELD_COMMAND As Long = 8
Global Const SHAREDFIELD_STATUS As Long = 12
    
Dim SharedMemHandle As Long
Dim SharedMemBase As Long
Dim SharedScriptBase As Long  'Address of the script area; 0 = not available.

Global SharedMemOffset As Long
Global SharedMemory As SHAREDMEMORY_LAYOUT

Global ActiveClients As Long

Public Function OpenSharedMemory() As Boolean
  Dim e As Boolean, mbi As MEMORY_BASIC_INFORMATION
  SharedMemHandle = CreateFileMapping(INVALID_HANDLE_VALUE, 0, PAGE_READWRITE, 0, SHAREDMEM_TOTAL_SIZE, SHAREDMEM_NAME)
  If SharedMemHandle = 0 Then Exit Function
  If Err.LastDllError() = ERROR_ALREADY_EXISTS Then e = True
  SharedMemBase = MapViewOfFile(SharedMemHandle, FILE_MAP_ALL_ACCESS, 0, 0, 0)
  If SharedMemBase = 0 Then
    Call CloseSharedMemory
    Exit Function
  End If
  'A mapping that already existed keeps its size. If something created it with only the slots (an older
  'version or tool), there is no script area and the workers stay on the built-in kernel.
  SharedScriptBase = 0
  If VirtualQuery(SharedMemBase, mbi, LenB(mbi)) <> 0 Then
    If mbi.RegionSize >= SHAREDMEM_TOTAL_SIZE Then SharedScriptBase = (SharedMemBase + SHAREDSCRIPT_OFFSET)
  End If
  If e = False Then
    ClearSharedMemory
  Else
    Call ReadFromSharedMemory(True)
  End If
  OpenSharedMemory = True
End Function

Public Function CloseSharedMemory() As Boolean
  Dim r As Boolean
  If SharedMemBase <> 0 Then
    Call UnmapViewOfFile(SharedMemBase)
    SharedMemBase = 0
    SharedScriptBase = 0
    r = True
  End If
  If SharedMemHandle <> 0 Then
    Call CloseHandle(SharedMemHandle)
    SharedMemHandle = 0
    r = True
  End If
  CloseSharedMemory = r
End Function

Public Function WriteToSharedMemory(Optional WriteAllData As Boolean = False, Optional bOffset As Long = -1) As Boolean
  If SharedMemBase = 0 Then Exit Function
  If WriteAllData = True Then
    CopyMemoryByVal SharedMemBase, SharedMemory, LenB(SharedMemory)
  Else
    Dim mAddr As Long, mOff As Long
    mOff = IIf(bOffset = -1, SharedMemOffset, bOffset)
    If (mOff < LBound(SharedMemory.Instances) Or mOff > UBound(SharedMemory.Instances)) Then Exit Function
    mAddr = (SharedMemBase + (mOff * SHAREDMEM_DATASIZE))
    CopyMemoryByVal mAddr, SharedMemory.Instances(mOff), LenB(SharedMemory.Instances(mOff))
  End If
  WriteToSharedMemory = True
End Function

Public Function ReadFromSharedMemory(Optional ReadAllData As Boolean = False, Optional bOffset As Long = -1) As Boolean
  If SharedMemBase = 0 Then Exit Function
  If ReadAllData = True Then
    CopyMemory SharedMemory, ByVal SharedMemBase, LenB(SharedMemory)
  Else
    Dim mAddr As Long, mOff As Long
    mOff = IIf(bOffset = -1, SharedMemOffset, bOffset)
    If (mOff < LBound(SharedMemory.Instances) Or mOff > UBound(SharedMemory.Instances)) Then Exit Function
    mAddr = (SharedMemBase + (mOff * SHAREDMEM_DATASIZE))
    CopyMemory SharedMemory.Instances(mOff), ByVal mAddr, LenB(SharedMemory.Instances(mOff))
  End If
  ReadFromSharedMemory = True
End Function

Private Function GetSharedFieldAddress(Slot As Long, FieldOffset As Long) As Long
  If SharedMemBase = 0 Then Exit Function
  If (Slot < LBound(SharedMemory.Instances) Or Slot > UBound(SharedMemory.Instances)) Then Exit Function
  If (FieldOffset < 0 Or FieldOffset > (SHAREDMEM_DATASIZE - 4) Or (FieldOffset Mod 4) <> 0) Then Exit Function
  GetSharedFieldAddress = (SharedMemBase + (Slot * SHAREDMEM_DATASIZE) + FieldOffset)
End Function

Private Sub SetLocalField(Slot As Long, FieldOffset As Long, Value As Long)
  With SharedMemory.Instances(Slot)
    Select Case FieldOffset
      Case SHAREDFIELD_PROCESSID: .mProcessID = Value
      Case SHAREDFIELD_ASSIGNEDCORE: .mAssignedCore = Value
      Case SHAREDFIELD_COMMAND: .mCommand = Value
      Case SHAREDFIELD_STATUS: .mStatus = Value
    End Select
  End With
End Sub

'Writes one field of a slot to shared memory (and to the local copy).
Public Function WriteSharedField(Slot As Long, FieldOffset As Long, Value As Long) As Boolean
  Dim mAddr As Long
  mAddr = GetSharedFieldAddress(Slot, FieldOffset)
  If mAddr = 0 Then Exit Function
  CopyMemoryByVal mAddr, Value, 4
  SetLocalField Slot, FieldOffset, Value
  WriteSharedField = True
End Function

'Reads a slot's command and clears it, but only if it is still the same command.
'Returns the command taken, or 0 when there was none (or it changed meanwhile; it is then taken next time).
Public Function TakeSharedCommand(Slot As Long) As Long
  Dim mAddr As Long, c As Long
  mAddr = GetSharedFieldAddress(Slot, SHAREDFIELD_COMMAND)
  If mAddr = 0 Then Exit Function
  CopyMemory c, ByVal mAddr, 4
  If c = 0 Then Exit Function
  If InterlockedCompareExchange(mAddr, 0, c) = c Then
    SetLocalField Slot, SHAREDFIELD_COMMAND, 0
    TakeSharedCommand = c
  End If
End Function

Public Sub ClearSharedMemoryIndex(mOffset As Long)
  'Slot 0 is the main window, slots 1..TotalCores are the workers.
  If (mOffset < 0 Or mOffset > TotalCores Or mOffset > UBound(SharedMemory.Instances)) Then Exit Sub
  With SharedMemory.Instances(mOffset)
    .mAssignedCore = 0
    .mCommand = 0
    .mProcessID = 0
    .mStatus = 0
  End With
  Call WriteToSharedMemory(False, mOffset)
End Sub

Private Sub ClearSharedMemory()
  ZeroMemory SharedMemory, LenB(SharedMemory)
  Call WriteToSharedMemory(True)
End Sub

'--- Script area ---

Private Function ReadScriptLong(ByVal Offset As Long) As Long
  Dim v As Long
  CopyMemory v, ByVal (SharedScriptBase + Offset), 4
  ReadScriptLong = v
End Function

Private Sub WriteScriptLong(ByVal Offset As Long, ByVal Value As Long)
  CopyMemoryByVal (SharedScriptBase + Offset), Value, 4
End Sub

'Offset of a library entry in the script area, or -1 when Entry is not 1..SHAREDSCRIPT_ENTRIES.
Private Function ScriptEntryOffset(ByVal Entry As Long) As Long
  If (Entry < 1) Or (Entry > SHAREDSCRIPT_ENTRIES) Then
    ScriptEntryOffset = -1
  Else
    ScriptEntryOffset = (SHAREDSCRIPT_LIBRARY + ((Entry - 1) * SHAREDSCRIPT_ENTRY_SIZE))
  End If
End Function

'True when the mapping has a script area (it has not when something created it in the old size).
Public Function HasSharedScriptArea() As Boolean
  HasSharedScriptArea = (SharedScriptBase <> 0)
End Function

'Main window: publishes the kernel of a user script as library entry Entry. Workers assigned to that
'entry take it over before their next stress call. Returns the entry's new change number, 0 = failed.
Public Function WriteSharedScript(ByVal Entry As Long, Code() As Byte, ByVal Size As Long, ByVal Features As Long, ByVal TargetMs As Long) As Long
  Dim n As Long, e As Long
  If SharedScriptBase = 0 Then Exit Function
  e = ScriptEntryOffset(Entry)
  If e < 0 Then Exit Function
  If (Size < 1) Or (Size > SHAREDSCRIPT_MAX_CODE) Then Exit Function
  If (UBound(Code) + 1) < Size Then Exit Function
  n = ReadScriptLong(e)
  If n = &H7FFFFFFF Then n = 0
  n = (n + 1)
  If (n = 0) Or (n = SHAREDSCRIPT_BUSY) Then n = 1
  WriteScriptLong e, SHAREDSCRIPT_BUSY
  WriteScriptLong (e + 4), Size
  WriteScriptLong (e + 8), Features
  WriteScriptLong (e + 12), TargetMs
  CopyMemoryByVal (SharedScriptBase + e + 16), Code(0), Size
  WriteScriptLong e, n
  WriteSharedScript = n
End Function

'Main window: empties a library entry. Workers assigned to it go back to the built-in kernel.
Public Sub ClearSharedScript(ByVal Entry As Long)
  Dim e As Long
  If SharedScriptBase = 0 Then Exit Sub
  e = ScriptEntryOffset(Entry)
  If e < 0 Then Exit Sub
  WriteScriptLong e, 0
End Sub

'Main window: no slot has a script assigned and the library is empty.
Public Sub ClearAllSharedScripts()
  Dim i As Long
  If SharedScriptBase = 0 Then Exit Sub
  For i = 0 To (SHAREDMEM_INSTANCES - 1)
    WriteScriptLong (i * 4), 0
  Next
  For i = 1 To SHAREDSCRIPT_ENTRIES
    WriteScriptLong ScriptEntryOffset(i), 0
  Next
End Sub

'Main window: the worker of a slot runs library entry Entry (0 = the built-in kernel).
Public Sub SetSharedScriptAssignment(ByVal Slot As Long, ByVal Entry As Long)
  If SharedScriptBase = 0 Then Exit Sub
  If (Slot < 0) Or (Slot >= SHAREDMEM_INSTANCES) Then Exit Sub
  If (Entry < 0) Or (Entry > SHAREDSCRIPT_ENTRIES) Then Exit Sub
  WriteScriptLong (Slot * 4), Entry
End Sub

Public Function GetSharedScriptAssignment(ByVal Slot As Long) As Long
  If SharedScriptBase = 0 Then Exit Function
  If (Slot < 0) Or (Slot >= SHAREDMEM_INSTANCES) Then Exit Function
  GetSharedScriptAssignment = ReadScriptLong((Slot * 4))
End Function

'Worker: what its slot should run right now: the assigned library entry (0 = built-in; an invalid
'number counts as 0) and that entry's change number (0 = empty, SHAREDSCRIPT_BUSY = being written).
Public Sub ReadSharedScriptState(ByVal Slot As Long, Entry As Long, Change As Long)
  Dim e As Long
  Entry = 0
  Change = 0
  If SharedScriptBase = 0 Then Exit Sub
  If (Slot < 0) Or (Slot >= SHAREDMEM_INSTANCES) Then Exit Sub
  Entry = ReadScriptLong((Slot * 4))
  e = ScriptEntryOffset(Entry)
  If e < 0 Then
    Entry = 0
    Exit Sub
  End If
  Change = ReadScriptLong(e)
End Sub

'Worker: copies a library entry. False = the main window is writing it right now (try again later).
'Size = 0 on return means: no usable script there, run the built-in kernel.
Public Function ReadSharedScript(ByVal Entry As Long, Change As Long, Code() As Byte, Size As Long, Features As Long, TargetMs As Long) As Boolean
  Dim c As Long, n As Long, e As Long
  Size = 0
  Change = 0
  e = ScriptEntryOffset(Entry)
  If (SharedScriptBase = 0) Or (e < 0) Then
    ReadSharedScript = True
    Exit Function
  End If
  c = ReadScriptLong(e)
  If c = SHAREDSCRIPT_BUSY Then Exit Function
  If c <> 0 Then
    n = ReadScriptLong((e + 4))
    If (n >= 1) And (n <= SHAREDSCRIPT_MAX_CODE) Then
      ReDim Code(0 To (n - 1)) As Byte
      CopyMemory Code(0), ByVal (SharedScriptBase + e + 16), n
      Features = ReadScriptLong((e + 8))
      TargetMs = ReadScriptLong((e + 12))
      If ReadScriptLong(e) <> c Then Exit Function  'Changed while it was copied.
      Size = n
    End If
  End If
  Change = c
  ReadSharedScript = True
End Function

'Worker: reports which script the worker of a slot runs (library entry and change number; 0, 0 = the
'built-in kernel).
Public Sub WriteSharedScriptReport(ByVal Slot As Long, ByVal Entry As Long, ByVal Change As Long)
  If SharedScriptBase = 0 Then Exit Sub
  If (Slot < 0) Or (Slot >= SHAREDMEM_INSTANCES) Then Exit Sub
  WriteScriptLong (SHAREDSCRIPT_REPORTS + (Slot * 8)), Entry
  WriteScriptLong (SHAREDSCRIPT_REPORTS + (Slot * 8) + 4), Change
End Sub

'Main window: what the worker of a slot reported.
Public Sub ReadSharedScriptReport(ByVal Slot As Long, Entry As Long, Change As Long)
  Entry = 0
  Change = 0
  If SharedScriptBase = 0 Then Exit Sub
  If (Slot < 0) Or (Slot >= SHAREDMEM_INSTANCES) Then Exit Sub
  Entry = ReadScriptLong((SHAREDSCRIPT_REPORTS + (Slot * 8)))
  Change = ReadScriptLong((SHAREDSCRIPT_REPORTS + (Slot * 8) + 4))
End Sub
