Attribute VB_Name = "modCPU"
Option Explicit

Private Const PAGE_EXECUTE_READWRITE As Long = &H40

Public Enum CPU_Capabilities
  ccAVX = &H1
  ccAVX_YMM = &H2
  ccSSE2 = &H3
  ccLegacy = &H4
  ccFMA = &H5   'AVX on YMM registers plus FMA3.
End Enum

Private Type CPUID_Result
  dwEAX As Long
  dwEBX As Long
  dwECX As Long
  dwEDX As Long
End Type

Public Type CPU_Info
  Name As String
  PhysicalCores As Long
  KernelsPerCore() As Long  'Per physical core (1-based): number of logical processors.
  CorePackage() As Long     'Per physical core: the package (physical CPU) it belongs to, 1-based.
  Packages As Long          'Number of packages (physical CPUs).
  SlotCore() As Long        'Per worker slot (1 To TotalCores): the physical core of its logical processor.
  SlotGroup() As Long       'Per worker slot: the processor group of its logical processor.
  SlotNumber() As Long      'Per worker slot: the number of its logical processor within the group.
  SlotCpuSet() As Long      'Per worker slot: the CPU set ID of its logical processor (0 = not known).
  SlotNode() As Long        'Per worker slot, from CPU sets only: the NUMA node of its logical processor.
  SlotNodeIndex() As Long   'Per worker slot, from CPU sets only: its zero-based index within that NUMA node.
  Groups As Long            'Processor groups in use; more than 1 = workers are pinned by group affinity.
End Type

Private Type SYSTEM_LOGICAL_PROCESSOR_INFORMATION
  ProcessorMask As Long
  Relationship As Long ' 0 = Core, 1 = NUMA, 2 = Cache, 3 = Package
  Reserved(1) As Currency
End Type

Private Type GROUP_AFFINITY
  Mask As Long
  Group As Integer
  Reserved(2) As Integer
End Type

Private Declare Function SetProcessAffinityMask Lib "kernel32" (ByVal hProcess As Long, ByVal dwProcessAffinityMask As Long) As Long
Private Declare Function GetProcessAffinityMask Lib "kernel32" (ByVal hProcess As Long, ByRef lpProcessAffinityMask As Long, ByRef lpSystemAffinityMask As Long) As Long

Private Declare Function GetLogicalProcessorInformation Lib "kernel32" (ByRef Buffer As Any, ByRef ReturnLength As Long) As Long

'Windows 7 and later (GetLogicalProcessorInformationEx, the group functions) and Windows 10 and later (CPU sets):
'called only after HasKernelExport has found them.
Private Declare Function GetLogicalProcessorInformationEx Lib "kernel32" (ByVal RelationshipType As Long, ByRef Buffer As Any, ByRef ReturnedLength As Long) As Long
Private Declare Function GetActiveProcessorGroupCount Lib "kernel32" () As Integer
Private Declare Function SetThreadGroupAffinity Lib "kernel32" (ByVal hThread As Long, ByRef GroupAffinity As GROUP_AFFINITY, ByRef PreviousGroupAffinity As GROUP_AFFINITY) As Long
Private Declare Function GetThreadGroupAffinity Lib "kernel32" (ByVal hThread As Long, ByRef GroupAffinity As GROUP_AFFINITY) As Long
Private Declare Function GetSystemCpuSetInformation Lib "kernel32" (ByRef Information As Any, ByVal BufferLength As Long, ByRef ReturnedLength As Long, ByVal Process As Long, ByVal Flags As Long) As Long
Private Declare Function SetProcessDefaultCpuSets Lib "kernel32" (ByVal Process As Long, ByRef CpuSetIds As Long, ByVal CpuSetIdCount As Long) As Long

Private Declare Function GetCurrentThread Lib "kernel32" () As Long
Private Declare Function GetModuleHandle Lib "kernel32" Alias "GetModuleHandleA" (ByVal lpModuleName As String) As Long
Private Declare Function GetProcAddress Lib "kernel32" (ByVal hModule As Long, ByVal lpProcName As String) As Long

Global CPUInfo As CPU_Info
Global TotalCores As Long

'The processors of the calling thread's group as GetLogicalProcessorInformation describes them: slot n is
'processor n - 1. In a 32-bit process Windows folds processors 32-63 onto mask bits 0-31 (WORKPLAN T10.1), so a
'core whose mask repeats bits of an earlier core is one of those and is left out here; Folded tells.
Public Function GetCPUCoreCount(Optional Folded As Boolean) As CPU_Info
  Dim i As Long
  Dim bBuffer() As Byte, cbBuffer As Long, nEntries As Long, structSize As Long, info As SYSTEM_LOGICAL_PROCESSOR_INFORMATION
  Dim bOffset As Long
  Dim r As CPU_Info, pkgMask() As Long, nPkg As Long, c As Long, p As Long
  Dim coreMask() As Long, usedMask As Long, nSlots As Long, b As Long
  Folded = False
  structSize = LenB(info)
  Call GetLogicalProcessorInformation(ByVal 0&, cbBuffer)
  If cbBuffer = 0 Then Exit Function
  ReDim bBuffer(cbBuffer - 1) As Byte
  If GetLogicalProcessorInformation(bBuffer(0), cbBuffer) = 0 Then Exit Function
  nEntries = (cbBuffer \ structSize)
  If nEntries < 1 Then Exit Function
  ReDim r.KernelsPerCore(1 To nEntries) As Long
  ReDim coreMask(1 To nEntries) As Long
  ReDim r.CorePackage(1 To nEntries) As Long
  ReDim pkgMask(1 To nEntries) As Long
  For i = 0 To (nEntries - 1)
    bOffset = (i * structSize)
    CopyMemory info, bBuffer(bOffset), structSize
    Select Case info.Relationship
      Case 0 'RelationProcessorCore
        If (info.ProcessorMask And usedMask) <> 0 Then
          Folded = True
        Else
          usedMask = (usedMask Or info.ProcessorMask)
          r.PhysicalCores = (r.PhysicalCores + 1)
          r.KernelsPerCore(r.PhysicalCores) = CountKernelBits(info.ProcessorMask)
          coreMask(r.PhysicalCores) = info.ProcessorMask
          nSlots = (nSlots + r.KernelsPerCore(r.PhysicalCores))
        End If
      Case 3 'RelationProcessorPackage
        nPkg = (nPkg + 1)
        pkgMask(nPkg) = info.ProcessorMask
    End Select
  Next
  For c = 1 To r.PhysicalCores
    r.CorePackage(c) = 1
    For p = 1 To nPkg
      If (pkgMask(p) And coreMask(c)) <> 0 Then
        r.CorePackage(c) = p
        Exit For
      End If
    Next
  Next
  If nPkg < 1 Then nPkg = 1
  r.Packages = nPkg
  r.Groups = 1
  If nSlots > 0 Then
    ReDim r.SlotCore(1 To nSlots) As Long
    ReDim r.SlotGroup(1 To nSlots) As Long
    ReDim r.SlotNumber(1 To nSlots) As Long
    ReDim r.SlotCpuSet(1 To nSlots) As Long
    For b = 1 To nSlots
      r.SlotNumber(b) = (b - 1)
    Next
    For c = 1 To r.PhysicalCores
      For b = 0 To 31
        If (coreMask(c) And GetMaskBit(b)) <> 0 Then
          If (b + 1) <= nSlots Then r.SlotCore(b + 1) = c
        End If
      Next
    Next
  End If
  GetCPUCoreCount = r
End Function

'Windows 10 and later: every logical processor from GetSystemCpuSetInformation, which names processors by group
'and number instead of by mask bit. Used when the masks above cannot describe the machine: more than 32 logical
'processors in a group, or more than one group. A 32-bit process can pin itself to processors 32-63 of its own
'group only through CPU sets (measured, WORKPLAN T10.1), and never to those of another group (Microsoft's
'documentation), so with more than one group only processors 0-31 of each group get a slot. Slots follow the
'order of the CPU sets. (Windows 10 with "bcdedit /set groupsize 2" showed a 32-bit process one group of all
'processors, numbered through; more than one group here is for machines where that is not so: untested.)
Private Function GetCPUSetInfo(r As CPU_Info) As Boolean
  Dim bBuffer() As Byte, cbBuffer As Long, o As Long, nSize As Long, nType As Long, nAll As Long, nSlots As Long
  Dim aGroup() As Long, aNumber() As Long, aCore() As Long, aId() As Long, aNode() As Long, aFlags() As Long
  Dim hasGroup(0 To 255) As Boolean, nGroups As Long, i As Long, s As Long, c As Long, j As Long
  Dim coreGroup() As Long, coreIndex() As Long, slotNode() As Long, aNodeNumber() As Long
  If HasKernelExport("GetSystemCpuSetInformation") = False Then Exit Function
  Call GetSystemCpuSetInformation(ByVal 0&, 0, cbBuffer, GetCurrentProcess(), 0)
  If cbBuffer < 20 Then Exit Function
  ReDim bBuffer(cbBuffer - 1) As Byte
  If GetSystemCpuSetInformation(bBuffer(0), cbBuffer, cbBuffer, GetCurrentProcess(), 0) = 0 Then Exit Function
  ReDim aGroup(1 To cbBuffer) As Long
  ReDim aNumber(1 To cbBuffer) As Long
  ReDim aCore(1 To cbBuffer) As Long
  ReDim aId(1 To cbBuffer) As Long
  ReDim aNode(1 To cbBuffer) As Long
  ReDim aFlags(1 To cbBuffer) As Long
  'SYSTEM_CPU_SET_INFORMATION: Size 0, Type 4 (0 = CPU set), Id 8, Group 12 (WORD), LogicalProcessorIndex 14,
  'CoreIndex 15, NumaNodeIndex 17, flags 19 (bytes).
  Do While (o + 20) <= cbBuffer
    CopyMemory nSize, bBuffer(o), 4
    If nSize < 20 Then Exit Do
    CopyMemory nType, bBuffer(o + 4), 4
    If nType = 0 Then
      nAll = (nAll + 1)
      CopyMemory aId(nAll), bBuffer(o + 8), 4
      CopyMemory aGroup(nAll), bBuffer(o + 12), 2
      aNumber(nAll) = bBuffer(o + 14)
      aCore(nAll) = bBuffer(o + 15)
      aNode(nAll) = bBuffer(o + 17)
      aFlags(nAll) = bBuffer(o + 19)
      If aGroup(nAll) <= 255 Then
        If hasGroup(aGroup(nAll)) = False Then nGroups = (nGroups + 1)
        hasGroup(aGroup(nAll)) = True
      End If
    End If
    o = (o + nSize)
  Loop
  If nAll < 1 Then Exit Function
  'Which processors get a slot. CPU sets that Windows has given to another process alone ignore our request.
  For i = 1 To nAll
    If CanPinCPUSet(aNumber(i), aFlags(i), nGroups) = True Then nSlots = (nSlots + 1)
  Next
  If nSlots < 1 Then Exit Function
  Call GetCPUSetNodeNumbers(nAll, aGroup, aNumber, aNode, aNodeNumber)
  r.Groups = nGroups
  r.PhysicalCores = 0
  ReDim r.SlotCore(1 To nSlots) As Long
  ReDim r.SlotGroup(1 To nSlots) As Long
  ReDim r.SlotNumber(1 To nSlots) As Long
  ReDim r.SlotCpuSet(1 To nSlots) As Long
  ReDim slotNode(1 To nSlots) As Long
  ReDim r.SlotNode(1 To nSlots) As Long
  ReDim r.SlotNodeIndex(1 To nSlots) As Long
  ReDim r.KernelsPerCore(1 To nSlots) As Long
  ReDim r.CorePackage(1 To nSlots) As Long
  ReDim coreGroup(1 To nSlots) As Long
  ReDim coreIndex(1 To nSlots) As Long
  For i = 1 To nAll
    If CanPinCPUSet(aNumber(i), aFlags(i), nGroups) = True Then
      s = (s + 1)
      r.SlotGroup(s) = aGroup(i)
      r.SlotNumber(s) = aNumber(i)
      r.SlotCpuSet(s) = aId(i)
      slotNode(s) = aNode(i)
      r.SlotNode(s) = aNodeNumber(i)
      'The index within the node counts every processor of the node before this one, by group and number.
      For j = 1 To nAll
        If aNodeNumber(j) = aNodeNumber(i) Then
          If (aGroup(j) < aGroup(i) Or (aGroup(j) = aGroup(i) And aNumber(j) < aNumber(i))) Then r.SlotNodeIndex(s) = (r.SlotNodeIndex(s) + 1)
        End If
      Next
      For c = 1 To r.PhysicalCores
        If (coreGroup(c) = aGroup(i) And coreIndex(c) = aCore(i)) Then Exit For
      Next
      If c > r.PhysicalCores Then
        r.PhysicalCores = c
        coreGroup(c) = aGroup(i)
        coreIndex(c) = aCore(i)
      End If
      r.SlotCore(s) = c
      r.KernelsPerCore(c) = (r.KernelsPerCore(c) + 1)
    End If
  Next
  Call SetCPUSetPackages(r, slotNode)
  GetCPUSetInfo = True
End Function

Private Function CanPinCPUSet(Number As Long, Flags As Long, Groups As Long) As Boolean
  If Number <= 31 Then
    CanPinCPUSet = True             'The affinity mask reaches it.
  ElseIf Groups = 1 Then
    'Allocated (2) without AllocatedToTargetProcess (4): reserved for another process.
    CanPinCPUSet = ((Flags And &H6&) <> &H2&)
  End If
End Function

'The NUMA node number of every CPU set, for the "Processor Information" counters. A CPU set's NumaNodeIndex only
'tells which processors of a group share a node (Microsoft's documentation; it read 4 for node 1, WORKPLAN T11.1),
'so the numbers come from GetLogicalProcessorInformationEx (RelationNumaNode): the node whose mask holds every
'processor of a NumaNodeIndex. Its masks are folded in a 32-bit process, so in a group of more than 32 processors
'several nodes can hold them all; then the lowest node number not taken yet wins, going through the NumaNodeIndexes
'in the order of their first CPU set. No node found: 0.
Private Sub GetCPUSetNodeNumbers(nAll As Long, aGroup() As Long, aNumber() As Long, aNode() As Long, aNodeNumber() As Long)
  Dim bBuffer() As Byte, cbBuffer As Long, o As Long, nSize As Long, nGroups As Integer, g As Long, gr As Integer
  Dim nmNode() As Long, nmGroup() As Long, nmMask() As Long, nmUsed() As Boolean, nNM As Long
  Dim i As Long, j As Long, k As Long, pick As Long, fits As Boolean
  ReDim aNodeNumber(1 To nAll) As Long
  If HasKernelExport("GetLogicalProcessorInformationEx") = False Then Exit Sub
  Call GetLogicalProcessorInformationEx(1, ByVal 0&, cbBuffer)
  If cbBuffer < 1 Then Exit Sub
  ReDim bBuffer(cbBuffer - 1) As Byte
  If GetLogicalProcessorInformationEx(1, bBuffer(0), cbBuffer) = 0 Then Exit Sub
  ReDim nmNode(1 To cbBuffer) As Long
  ReDim nmGroup(1 To cbBuffer) As Long
  ReDim nmMask(1 To cbBuffer) As Long
  ReDim nmUsed(1 To cbBuffer) As Boolean
  'NUMA_NODE_RELATIONSHIP (32-bit): Size 4, NodeNumber 8, GroupCount 30 (0 = one, before Windows 11), GroupMask()
  '32, 12 bytes each (Mask, Group).
  Do While (o + 44) <= cbBuffer
    CopyMemory nSize, bBuffer(o + 4), 4
    If nSize < 44 Then Exit Do
    CopyMemory nGroups, bBuffer(o + 30), 2
    If nGroups < 1 Then nGroups = 1
    For g = 0 To (nGroups - 1)
      If (o + 32 + (g * 12) + 12) > cbBuffer Then Exit For
      nNM = (nNM + 1)
      CopyMemory nmNode(nNM), bBuffer(o + 8), 4
      CopyMemory nmMask(nNM), bBuffer(o + 32 + (g * 12)), 4
      CopyMemory gr, bBuffer(o + 36 + (g * 12)), 2
      nmGroup(nNM) = gr
    Next
    o = (o + nSize)
  Loop
  'The first CPU set of each group and NumaNodeIndex picks the node; the others of it take the same.
  For i = 1 To nAll
    For j = 1 To (i - 1)
      If (aGroup(j) = aGroup(i) And aNode(j) = aNode(i)) Then Exit For
    Next
    If j < i Then
      aNodeNumber(i) = aNodeNumber(j)
    Else
      pick = 0
      For k = 1 To nNM
        If (nmUsed(k) = False And nmGroup(k) = aGroup(i)) Then
          fits = True
          For j = i To nAll
            If (aGroup(j) = aGroup(i) And aNode(j) = aNode(i)) Then
              If (nmMask(k) And GetMaskBit(aNumber(j) And 31)) = 0 Then fits = False
            End If
          Next
          If fits = True Then
            If pick = 0 Then
              pick = k
            ElseIf nmNode(k) < nmNode(pick) Then
              pick = k
            End If
          End If
        End If
      Next
      If pick <> 0 Then
        nmUsed(pick) = True
        aNodeNumber(i) = nmNode(pick)
      End If
    End If
  Next
End Sub

'The package of every core, from GetLogicalProcessorInformationEx (RelationProcessorPackage). Its masks are
'folded like the others, so in a group of more than 32 processors a processor can match two packages; then the
'package that has a processor of the same NUMA node matching only it wins, else the first. Packages without a
'slot are left out.
Private Sub SetCPUSetPackages(r As CPU_Info, SlotNode() As Long)
  Dim bBuffer() As Byte, cbBuffer As Long, o As Long, nSize As Long, nGroups As Integer, g As Long
  Dim pmPackage() As Long, pmGroup() As Long, pmMask() As Long, nPM As Long, nPkg As Long
  Dim slotPkg() As Long, sure() As Boolean, s As Long, t As Long, k As Long, p As Long, pick As Long, n As Long
  Dim used() As Boolean, newIndex() As Long, c As Long, gr As Integer
  ReDim slotPkg(1 To TotalSlots(r)) As Long
  ReDim sure(1 To TotalSlots(r)) As Boolean
  If HasKernelExport("GetLogicalProcessorInformationEx") = True Then
    Call GetLogicalProcessorInformationEx(3, ByVal 0&, cbBuffer)
    If cbBuffer > 0 Then
      ReDim bBuffer(cbBuffer - 1) As Byte
      If GetLogicalProcessorInformationEx(3, bBuffer(0), cbBuffer) = 0 Then cbBuffer = 0
    End If
    If cbBuffer > 0 Then
      ReDim pmPackage(1 To cbBuffer) As Long
      ReDim pmGroup(1 To cbBuffer) As Long
      ReDim pmMask(1 To cbBuffer) As Long
      'PROCESSOR_RELATIONSHIP (32-bit): Size 4, GroupCount 30, GroupMask() 32, 12 bytes each (Mask, Group).
      Do While (o + 32) <= cbBuffer
        CopyMemory nSize, bBuffer(o + 4), 4
        If nSize < 32 Then Exit Do
        nPkg = (nPkg + 1)
        CopyMemory nGroups, bBuffer(o + 30), 2
        For g = 0 To (nGroups - 1)
          If (o + 32 + (g * 12) + 12) > cbBuffer Then Exit For
          nPM = (nPM + 1)
          pmPackage(nPM) = nPkg
          CopyMemory pmMask(nPM), bBuffer(o + 32 + (g * 12)), 4
          CopyMemory gr, bBuffer(o + 36 + (g * 12)), 2
          pmGroup(nPM) = gr
        Next
        o = (o + nSize)
      Loop
    End If
  End If
  For s = 1 To TotalSlots(r)
    n = 0
    For k = 1 To nPM
      If pmGroup(k) = r.SlotGroup(s) Then
        If (pmMask(k) And GetMaskBit(r.SlotNumber(s) And 31)) <> 0 Then
          If n = 0 Then
            slotPkg(s) = pmPackage(k)
            n = 1
          ElseIf pmPackage(k) <> slotPkg(s) Then
            n = 2
          End If
        End If
      End If
    Next
    If slotPkg(s) = 0 Then slotPkg(s) = 1
    sure(s) = (n <= 1)
  Next
  For s = 1 To TotalSlots(r)
    If sure(s) = False Then
      pick = 0
      For k = 1 To nPM
        If pmGroup(k) = r.SlotGroup(s) Then
          If (pmMask(k) And GetMaskBit(r.SlotNumber(s) And 31)) <> 0 Then
            For t = 1 To TotalSlots(r)
              If (sure(t) = True And slotPkg(t) = pmPackage(k) And SlotNode(t) = SlotNode(s)) Then
                pick = pmPackage(k)
                Exit For
              End If
            Next
          End If
        End If
        If pick <> 0 Then Exit For
      Next
      If pick <> 0 Then slotPkg(s) = pick
    End If
  Next
  'Number the packages that have slots 1, 2, ... in their order.
  If nPkg < 1 Then nPkg = 1
  ReDim used(1 To nPkg) As Boolean
  ReDim newIndex(1 To nPkg) As Long
  For s = 1 To TotalSlots(r)
    If slotPkg(s) <= nPkg Then used(slotPkg(s)) = True
  Next
  n = 0
  For p = 1 To nPkg
    If used(p) = True Then
      n = (n + 1)
      newIndex(p) = n
    End If
  Next
  For c = 1 To r.PhysicalCores
    r.CorePackage(c) = 1
    For s = 1 To TotalSlots(r)
      If r.SlotCore(s) = c Then
        If slotPkg(s) <= nPkg Then r.CorePackage(c) = newIndex(slotPkg(s))
        Exit For
      End If
    Next
  Next
  If n < 1 Then n = 1
  r.Packages = n
End Sub

Private Function TotalSlots(r As CPU_Info) As Long
  Dim c As Long
  For c = 1 To r.PhysicalCores
    TotalSlots = (TotalSlots + r.KernelsPerCore(c))
  Next
End Function

Private Function HasKernelExport(FunctionName As String) As Boolean
  HasKernelExport = (GetProcAddress(GetModuleHandle("kernel32"), FunctionName) <> 0)
End Function

Public Function CountAllCores(cInfo As CPU_Info) As Long
  Dim i As Long, r As Long
  For i = 1 To cInfo.PhysicalCores
    r = (r + cInfo.KernelsPerCore(i))
  Next
  CountAllCores = r
End Function

Private Function CountKernelBits(ByVal kMask As Long) As Long
  Dim i As Long, bMask As Long, r As Long
  bMask = 1
  Do
    If (kMask And bMask) <> 0 Then r = (r + 1)
    If i = 30 Then Exit Do
    bMask = (bMask * 2)
    i = (i + 1)
  Loop
  If (kMask And &H80000000) <> 0 Then r = (r + 1)
  CountKernelBits = r
End Function

'Value of bit n (0-31) in a Long mask.
Public Function GetMaskBit(BitIndex As Long) As Long
  If BitIndex = 31 Then
    GetMaskBit = &H80000000
  ElseIf (BitIndex >= 0 And BitIndex < 31) Then
    GetMaskBit = (2 ^ BitIndex)
  End If
End Function

Public Function GetCPUName() As String
  Dim hKey As Long, res As Long, sPath As String, sValue As String, nSize As Long
  sPath = "HARDWARE\DESCRIPTION\System\CentralProcessor\0"
  res = RegOpenKeyEx(HKEY_LOCAL_MACHINE, sPath, 0, KEY_READ, hKey)
  If res = 0 Then
    Call RegQueryValueEx(hKey, "ProcessorNameString", 0, 0, ByVal 0&, nSize)
    If nSize > 0 Then
      sValue = String$(nSize, Chr$(0))
      Call RegQueryValueEx(hKey, "ProcessorNameString", 0, 0, ByVal sValue, nSize)
      GetCPUName = Trim$(Left$(sValue, (InStr(sValue, Chr$(0)) - 1)))
    Else
      GetCPUName = "Unknown Processor"
    End If
    Call RegCloseKey(hKey)
  Else
    GetCPUName = "Unknown Processor"
  End If
End Function

'Pins this process to the logical processor of a worker slot (1 To TotalCores). Returns False when it could not
'be pinned: the worker must then not run at all. Each way is checked afterwards, because inside a job object
'that limits the affinity Windows reports success and keeps the job's processors (measured, WORKPLAN T10.1).
Public Function LockProcessToCPU(Slot As Long) As Boolean
  Dim ga As GROUP_AFFINITY, gaOld As GROUP_AFFINITY, n As Long, pMask As Long, sMask As Long
  If (Slot < 1 Or Slot > TotalCores) Then Exit Function
  n = CPUInfo.SlotNumber(Slot)
  If CPUInfo.Groups > 1 Then
    'Only processors 0-31 of each group have slots here (GetCPUSetInfo).
    ga.Mask = GetMaskBit(n)
    ga.Group = CPUInfo.SlotGroup(Slot)
    If SetThreadGroupAffinity(GetCurrentThread(), ga, gaOld) <> 0 Then
      If GetThreadGroupAffinity(GetCurrentThread(), gaOld) <> 0 Then
        LockProcessToCPU = (gaOld.Group = ga.Group And gaOld.Mask = ga.Mask)
      End If
    End If
  ElseIf n <= 31 Then
    If SetProcessAffinityMask(GetCurrentProcess(), GetMaskBit(n)) <> 0 Then
      If GetProcessAffinityMask(GetCurrentProcess(), pMask, sMask) <> 0 Then LockProcessToCPU = (pMask = GetMaskBit(n))
    End If
  ElseIf CPUInfo.SlotCpuSet(Slot) <> 0 Then
    'A 32-bit process cannot name processors 32-63 in an affinity mask; a CPU set reaches them, but only while
    'no affinity mask holds the process back (Windows then ignores the CPU set).
    If GetProcessAffinityMask(GetCurrentProcess(), pMask, sMask) <> 0 Then
      If pMask = sMask Then LockProcessToCPU = (SetProcessDefaultCpuSets(GetCurrentProcess(), CPUInfo.SlotCpuSet(Slot), 1) <> 0)
    End If
  End If
End Function

'The performance counter of a worker slot's logical processor. A 32-bit process has "\Processor(n)" only for
'n < 32; "\Processor Information(node,index)" has them all (measured, WORKPLAN T10.1). Its instances are named by
'NUMA node and the index within that node, not by group and number (Windows' description of the counter set;
'measured, WORKPLAN T11.1). Slots that need it come from GetCPUSetInfo, which finds both.
Public Function GetCPUCounterPath(Slot As Long) As String
  If (CPUInfo.Groups > 1 Or CPUInfo.SlotNumber(Slot) > 31) Then
    GetCPUCounterPath = "\Processor Information(" & CStr(CPUInfo.SlotNode(Slot)) & "," & CStr(CPUInfo.SlotNodeIndex(Slot)) & ")\% Processor Time"
  Else
    GetCPUCounterPath = "\Processor(" & CStr(CPUInfo.SlotNumber(Slot)) & ")\% Processor Time"
  End If
End Function

Public Sub FillCPUInfo()
  Dim isFolded As Boolean
  CPUInfo = GetCPUCoreCount(isFolded)
  If (isFolded = True Or GetProcessorGroupCount() > 1) Then
    'More processors than the 32-bit masks can describe. Without CPU sets (before Windows 10) only the
    'processors 0-31 that GetCPUCoreCount kept get slots.
    Call GetCPUSetInfo(CPUInfo)
  End If
  CPUInfo.Name = GetCPUName()
  TotalCores = CountAllCores(CPUInfo)
End Sub

Private Function GetProcessorGroupCount() As Long
  If HasKernelExport("GetActiveProcessorGroupCount") = True Then GetProcessorGroupCount = GetActiveProcessorGroupCount()
End Function

Public Function GetCPUCapabilities() As CPU_Capabilities
  Dim cpuCode() As Byte
  Dim CPUResult As CPUID_Result
  cpuCode = SplitAssemblyBytes("55 89 E5 53 57 8B 45 08 8B 7D 0C 31 C9 0F A2 89 07 89 5F 04 89 4F 08 89 57 0C 5F 5B 5D C2 10 00")
  AllowAssemblyExecution cpuCode()
  Call CallWindowProc(VarPtr(cpuCode(0)), 1, VarPtr(CPUResult), 0, 0)
  If (CPUResult.dwECX And &H10000000) Then
    'XGETBV raises #UD unless the OS has enabled XSAVE (OSXSAVE, ECX bit 27), so check that first.
    If (CPUResult.dwECX And &H8000000) = 0 Then
      GetCPUCapabilities = ccAVX
    ElseIf IsYMMEnabled() = True Then
      If (CPUResult.dwECX And &H1000&) <> 0 Then GetCPUCapabilities = ccFMA Else GetCPUCapabilities = ccAVX_YMM 'FMA3: ECX bit 12
    Else
      GetCPUCapabilities = ccAVX
    End If
  ElseIf (CPUResult.dwEDX And &H4000000) Then
    GetCPUCapabilities = ccSSE2
  Else
    GetCPUCapabilities = ccLegacy
  End If
End Function

'What this CPU and Windows can run, as the ASMF_* bits of modAsm: a user script may run only if all
'its ASM_RESULT.Features bits are set here. AVX, AVX2 and FMA also need Windows to save the YMM state.
Public Function GetCPUScriptFeatures() As Long
  Dim cpuCode() As Byte, r As CPUID_Result
  Dim f As Long, maxLeaf As Long, maxExt As Long, avxOK As Boolean
  'The CPUID helper of GetCPUCapabilities: leaf in hWnd, result block in msg, ECX (subleaf) = 0.
  cpuCode = SplitAssemblyBytes("55 89 E5 53 57 8B 45 08 8B 7D 0C 31 C9 0F A2 89 07 89 5F 04 89 4F 08 89 57 0C 5F 5B 5D C2 10 00")
  AllowAssemblyExecution cpuCode()
  Call CallWindowProc(VarPtr(cpuCode(0)), 0, VarPtr(r), 0, 0)
  maxLeaf = r.dwEAX
  Call CallWindowProc(VarPtr(cpuCode(0)), 1, VarPtr(r), 0, 0)
  If (r.dwEDX And &H1&) <> 0 Then f = (f Or ASMF_X87)             'EDX bit 0
  If (r.dwEDX And &H8000&) <> 0 Then f = (f Or ASMF_CMOV)         'bit 15
  If (r.dwEDX And &H2000000) <> 0 Then f = (f Or ASMF_SSE)        'bit 25
  If (r.dwEDX And &H4000000) <> 0 Then f = (f Or ASMF_SSE2)       'bit 26
  If (r.dwECX And &H1&) <> 0 Then f = (f Or ASMF_SSE3)            'ECX bit 0
  If (r.dwECX And &H2&) <> 0 Then f = (f Or ASMF_PCLMUL)          'bit 1
  If (r.dwECX And &H200&) <> 0 Then f = (f Or ASMF_SSSE3)         'bit 9
  If (r.dwECX And &H80000) <> 0 Then f = (f Or ASMF_SSE41)        'bit 19
  If (r.dwECX And &H100000) <> 0 Then f = (f Or ASMF_SSE42)       'bit 20
  If (r.dwECX And &H800000) <> 0 Then f = (f Or ASMF_POPCNT)      'bit 23
  If (r.dwECX And &H2000000) <> 0 Then f = (f Or ASMF_AES)        'bit 25
  If (r.dwECX And &H40000000) <> 0 Then f = (f Or ASMF_RDRAND)    'bit 30
  'AVX (bit 28) counts only with OSXSAVE (bit 27) and the YMM state enabled in XCR0.
  If (r.dwECX And &H18000000) = &H18000000 Then avxOK = IsYMMEnabled()
  If avxOK = True Then
    f = (f Or ASMF_AVX)
    If (r.dwECX And &H1000&) <> 0 Then f = (f Or ASMF_FMA)        'bit 12
  End If
  If maxLeaf >= 7 Then
    Call CallWindowProc(VarPtr(cpuCode(0)), 7, VarPtr(r), 0, 0)
    If (r.dwEBX And &H8&) <> 0 Then f = (f Or ASMF_BMI1)          'EBX bit 3
    If (r.dwEBX And &H100&) <> 0 Then f = (f Or ASMF_BMI2)        'bit 8
    If (r.dwEBX And &H40000) <> 0 Then f = (f Or ASMF_RDSEED)     'bit 18
    If (r.dwEBX And &H80000) <> 0 Then f = (f Or ASMF_ADX)        'bit 19
    If avxOK = True Then
      If (r.dwEBX And &H20&) <> 0 Then f = (f Or ASMF_AVX2)       'bit 5
    End If
  End If
  'Extended leaves: both numbers have the top bit set, so the signed comparison is right.
  Call CallWindowProc(VarPtr(cpuCode(0)), &H80000000, VarPtr(r), 0, 0)
  maxExt = r.dwEAX
  If (maxExt And &H80000000) <> 0 Then
    If maxExt >= &H80000001 Then
      Call CallWindowProc(VarPtr(cpuCode(0)), &H80000001, VarPtr(r), 0, 0)
      If (r.dwECX And &H20&) <> 0 Then f = (f Or ASMF_LZCNT)      'ECX bit 5
    End If
  End If
  GetCPUScriptFeatures = f
End Function

Public Function IsYMMEnabled() As Boolean
  Dim cpuCode() As Byte
  Dim CPUResult As CPUID_Result
  cpuCode = SplitAssemblyBytes("55 89 E5 53 57 8B 7D 0C 31 C9 0F 01 D0 89 07 89 57 04 5F 5B 5D C2 10 00")
  AllowAssemblyExecution cpuCode()
  Call CallWindowProc(VarPtr(cpuCode(0)), 1, VarPtr(CPUResult), 0, 0)
  IsYMMEnabled = (CPUResult.dwEAX And &H6) = &H6
End Function

Public Sub AllowAssemblyExecution(AssemblyArray() As Byte)
  Dim unused As Long
  Call VirtualProtect(AssemblyArray(0), UBound(AssemblyArray) + 1, PAGE_EXECUTE_READWRITE, unused)
End Sub

Public Function SplitAssemblyBytes(AssemblyBytes As String) As Byte()
  Dim aBytes() As String, b() As Byte, i As Long
  aBytes = Split(AssemblyBytes, " ")
  If UBound(aBytes) = 0 Then Exit Function
  ReDim b(0 To UBound(aBytes)) As Byte
  For i = 0 To UBound(aBytes)
    b(i) = CByte("&H" & aBytes(i))
  Next
  SplitAssemblyBytes = b
End Function
