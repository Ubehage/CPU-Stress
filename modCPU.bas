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
  CoreMask() As Long        'Per physical core: affinity mask of its logical processors (bit n = processor n).
  CorePackage() As Long     'Per physical core: the package (physical CPU) it belongs to, 1-based.
  Packages As Long          'Number of packages (physical CPUs).
End Type

Private Type SYSTEM_LOGICAL_PROCESSOR_INFORMATION
  ProcessorMask As Long
  Relationship As Long ' 0 = Core, 1 = NUMA, 2 = Cache, 3 = Package
  Reserved(1) As Currency
End Type

Private Declare Function SetProcessAffinityMask Lib "kernel32" (ByVal hProcess As Long, ByVal dwProcessAffinityMask As Long) As Long

Private Declare Function GetLogicalProcessorInformation Lib "kernel32" (ByRef Buffer As Any, ByRef ReturnLength As Long) As Long

Global CPUInfo As CPU_Info
Global TotalCores As Long

Public Function GetCPUCoreCount() As CPU_Info
  Dim i As Long
  Dim bBuffer() As Byte, cbBuffer As Long, nEntries As Long, structSize As Long, info As SYSTEM_LOGICAL_PROCESSOR_INFORMATION
  Dim bOffset As Long
  Dim r As CPU_Info, pkgMask() As Long, nPkg As Long, c As Long, p As Long
  structSize = LenB(info)
  Call GetLogicalProcessorInformation(ByVal 0&, cbBuffer)
  If cbBuffer = 0 Then Exit Function
  ReDim bBuffer(cbBuffer - 1) As Byte
  If GetLogicalProcessorInformation(bBuffer(0), cbBuffer) = 0 Then Exit Function
  nEntries = (cbBuffer \ structSize)
  If nEntries < 1 Then Exit Function
  ReDim r.KernelsPerCore(1 To nEntries) As Long
  ReDim r.CoreMask(1 To nEntries) As Long
  ReDim r.CorePackage(1 To nEntries) As Long
  ReDim pkgMask(1 To nEntries) As Long
  For i = 0 To (nEntries - 1)
    bOffset = (i * structSize)
    CopyMemory info, bBuffer(bOffset), structSize
    Select Case info.Relationship
      Case 0 'RelationProcessorCore
        r.PhysicalCores = (r.PhysicalCores + 1)
        r.KernelsPerCore(r.PhysicalCores) = CountKernelBits(info.ProcessorMask)
        r.CoreMask(r.PhysicalCores) = info.ProcessorMask
      Case 3 'RelationProcessorPackage
        nPkg = (nPkg + 1)
        pkgMask(nPkg) = info.ProcessorMask
    End Select
  Next
  For c = 1 To r.PhysicalCores
    r.CorePackage(c) = 1
    For p = 1 To nPkg
      If (pkgMask(p) And r.CoreMask(c)) <> 0 Then
        r.CorePackage(c) = p
        Exit For
      End If
    Next
  Next
  If nPkg < 1 Then nPkg = 1
  r.Packages = nPkg
  GetCPUCoreCount = r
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

Public Sub LockProcessToCPU(CPUIndex As Long)
  If (CPUIndex < 0 Or CPUIndex > (TotalCores - 1)) Then Exit Sub
  Dim hProc As Long, cMask As Long
  hProc = GetCurrentProcess()
  If CPUIndex <= 30 Then
    cMask = 2 ^ CPUIndex
  ElseIf CPUIndex = 31 Then
    cMask = &H80000000
  Else
    'Sorry, VB6 cannot go any higher
  End If
  Call SetProcessAffinityMask(hProc, cMask)
End Sub

Public Sub FillCPUInfo()
  CPUInfo = GetCPUCoreCount()
  CPUInfo.Name = GetCPUName()
  TotalCores = CountAllCores(CPUInfo)
End Sub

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
