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

Private Const PAGE_READWRITE As Long = &H4&
Private Const FILE_MAP_ALL_ACCESS As Long = &HF001F

Global Const SHAREDMEM_NAME As String = "Local\UbeCPUStress"

Private Const SHAREDMEM_INSTANCES As Long = 512
Private Const SHAREDMEM_DATASIZE As Long = 16
Private Const SHAREDMEM_SIZE As Long = SHAREDMEM_INSTANCES * SHAREDMEM_DATASIZE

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

Global SharedMemOffset As Long
Global SharedMemory As SHAREDMEMORY_LAYOUT

Global ActiveClients As Long

Public Function OpenSharedMemory() As Boolean
  Dim e As Boolean
  SharedMemHandle = CreateFileMapping(INVALID_HANDLE_VALUE, 0, PAGE_READWRITE, 0, SHAREDMEM_SIZE, SHAREDMEM_NAME)
  If SharedMemHandle = 0 Then Exit Function
  If Err.LastDllError() = ERROR_ALREADY_EXISTS Then e = True
  SharedMemBase = MapViewOfFile(SharedMemHandle, FILE_MAP_ALL_ACCESS, 0, 0, 0)
  If SharedMemBase = 0 Then
    Call CloseSharedMemory
    Exit Function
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
