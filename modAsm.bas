Attribute VB_Name = "modAsm"
Option Explicit

'Mini-assembler for CPU-Stress user scripts (.ucs files). The language is described in
'script-language.md. Two rules decide what it accepts:
'  - No memory access: operands are registers and numbers only.
'  - Execution only continues to the next instruction: no jumps, calls or interrupts.
'So every instruction is encoded with a register-only ModRM byte (mod = 11): no SIB, no displacement.
'
'The module is self-contained (no other module of the project is needed). Its output is compared
'against NASM, instruction by instruction, by tools/asmtest/asm-test.ps1 (CLAUDE.md rule 3).
'
'Public:
'  AsmAssemble(Source, Result)      a whole script: init and loop section, ms setting, features needed
'  AsmBuildKernel(Result, Code)     the callable kernel around an assembled script
'  AsmEncodeLine(...)               one instruction (used by the test tool)
'  AsmRowCount/AsmRowName/AsmRowSignature   the instruction table (test tool, instruction lists)
'  AsmFeatureNames(Features)        "SSE2, AVX" for messages

'CPU features an instruction needs (ASM_RESULT.Features is the sum for the whole script).
Public Const ASMF_X87 As Long = &H1&
Public Const ASMF_CMOV As Long = &H2&
Public Const ASMF_SSE As Long = &H4&
Public Const ASMF_SSE2 As Long = &H8&
Public Const ASMF_SSE3 As Long = &H10&
Public Const ASMF_SSSE3 As Long = &H20&
Public Const ASMF_SSE41 As Long = &H40&
Public Const ASMF_SSE42 As Long = &H80&
Public Const ASMF_POPCNT As Long = &H100&
Public Const ASMF_LZCNT As Long = &H200&
Public Const ASMF_BMI1 As Long = &H400&
Public Const ASMF_BMI2 As Long = &H800&
Public Const ASMF_ADX As Long = &H1000&
Public Const ASMF_AES As Long = &H2000&
Public Const ASMF_PCLMUL As Long = &H4000&
Public Const ASMF_RDRAND As Long = &H8000&
Public Const ASMF_RDSEED As Long = &H10000
Public Const ASMF_AVX As Long = &H20000
Public Const ASMF_AVX2 As Long = &H40000
Public Const ASMF_FMA As Long = &H80000

Public Const ASM_DEFAULT_MS As Long = 150   'Same as the built-in kernels (STRESS_CALL_MS).
Public Const ASM_MIN_MS As Long = 1
Public Const ASM_MAX_MS As Long = 2000      'A worker cannot react to Stop during a call.
Public Const ASM_MAX_CODE As Long = 3072    'Most bytes a script may assemble to (init + loop).

Public Type ASM_RESULT
  Success As Boolean
  ErrorLine As Long       '1-based line of the script; 0 = the error is not tied to a line.
  ErrorText As String
  InitCode() As Byte      'Valid bytes: 0 To InitSize - 1 (the arrays may be longer).
  InitSize As Long
  LoopCode() As Byte
  LoopSize As Long
  Features As Long        'ASMF_* bits the CPU must have.
  UsesYMM As Boolean      'The wrapper must end with vzeroupper.
  TargetMs As Long        'Duration of one uninterrupted call ("ms" line), default ASM_DEFAULT_MS.
End Type

'How an instruction is encoded. The comment gives the operands (see RowSignature).
Private Enum ASM_FORMS
  amfBytes = 1    'No operands. Op = the bytes (first byte lowest), Ext = their count.
  amfAlu          'r,r / r,imm32. Op = group number (add = 0 ... cmp = 7).
  amfTest
  amfMov
  amfXchg
  amfIncDec       'r. Op = opcode base (+ register).
  amfRExt         'r. Pfx/Map/Op with /Ext.
  amfBswap
  amfImul         'r,r / r,r,imm / r,imm
  amfShift        'r,imm8 / r,cl. Op = group number.
  amfShiftD       'r,r,imm8 / r,r,cl. Op = opcode of the imm8 form.
  amfBt           'r,r / r,imm8. Op = opcode of the r,r form, Ext = /digit of the imm8 form.
  amfRRreg        'r,r. First operand in ModRM.reg.
  amfRRrm         'r,r. First operand in ModRM.rm.
  amfVGrvm        'VEX, general registers: reg, vvvv, rm.
  amfVGrmv        'reg, rm, vvvv.
  amfVGvm         'vvvv, rm with /Ext.
  amfVGrmi        'reg, rm, imm8.
  amfFpuSt        'st(i). Op = first byte, Ext = second byte (+ i).
  amfFpuArith     'st(i),st0 / st0,st(i). Op = group number.
  amfFpuArithP    'st(i) / st(i),st0. Op = group number.
  amfFpu0St       'st0,st(i). Op = first byte, Ext = second byte (+ i).
  amfVV           'Vector, vector (VEX with Arity 3: vector, vector, vector).
  amfVVI          'The same plus imm8.
  amfVR           'Vector, r32 (VEX with Arity 3: vector, vector, r32).
  amfVRI
  amfRV           'r32, vector. r32 in ModRM.reg.
  amfRVI
  amfRVs          'r32, vector. Vector in ModRM.reg.
  amfRVsI
  amfVShI         'Vector, imm8 with /Ext (VEX: vector, vector, imm8).
  amfV4           'VEX: vector x 4, the fourth in the high half of an imm8.
  amfVIns128      'ymm, ymm, xmm, imm8
  amfVExt128      'xmm, ymm, imm8
End Enum

Private Enum ASM_OPERAND_KINDS
  aokR32 = 1
  aokCL
  aokXMM
  aokYMM
  aokST
  aokImm
End Enum

Private Type ASM_ROW
  Name As String
  Fm As Long        'ASM_FORMS
  Pfx As Long       '0, &H66, &HF3 or &HF2
  Map As Long       '0 = one-byte opcode, 1 = 0F, 2 = 0F 38, 3 = 0F 3A
  Op As Long
  Ext As Long
  Feat As Long      'ASMF_* needed (for a VEX row: by the xmm form)
  Vex As Long       '1 = VEX encoded
  Arity As Long     'VEX vector rows: 2 or 3 register operands
  YKind As Long     'VEX vector rows: 0 = xmm only, 1 = xmm or ymm, 2 = ymm only
  YFeat As Long     'ASMF_* needed by the ymm form
  SizeRule As Long  'With ymm: 0 = all operands ymm, 1 = the last vector stays xmm, 2 = the first stays xmm
  W As Long         'VEX.W
  NextSame As Long  'Next row with the same name (0 = none)
End Type

Private Type ASM_OPERAND
  Kind As Long      'ASM_OPERAND_KINDS
  Reg As Long
  Num As Double     'aokImm: the value as written
End Type

Dim m_Rows() As ASM_ROW
Dim m_RowCount As Long
Dim m_Index As Collection   'Instruction name -> first row
Dim m_Ready As Boolean

Dim m_Buf(0 To 15) As Byte  'The instruction being encoded
Dim m_Len As Long
Dim m_Err As String

'--- Public ---

'Assembles a whole script. Returns True on success; otherwise Result.ErrorLine/ErrorText say why.
Public Function AsmAssemble(Source As String, Result As ASM_RESULT) As Boolean
  Dim scriptLines() As String, i As Long, t As String, inLoop As Boolean, hasMs As Boolean
  Dim initCode() As Byte, initSize As Long, loopCode() As Byte, loopSize As Long
  Dim feat As Long, usesYMM As Boolean, v As Double, ms As Long
  InitTable
  ReDim initCode(0 To 255) As Byte
  ReDim loopCode(0 To 255) As Byte
  With Result
    .Success = False
    .ErrorLine = 0
    .ErrorText = ""
    .InitSize = 0
    .LoopSize = 0
    .Features = 0
    .UsesYMM = False
    .TargetMs = ASM_DEFAULT_MS
  End With
  ms = ASM_DEFAULT_MS
  inLoop = True
  scriptLines = Split(Replace$(Source, vbCr, ""), vbLf)
  For i = 0 To UBound(scriptLines)
    t = CleanLine(scriptLines(i))
    m_Err = ""
    If t = "" Then
      'Empty line or comment.
    ElseIf t = "init:" Then
      inLoop = False
    ElseIf t = "loop:" Then
      inLoop = True
    ElseIf (t = "ms") Or (Left$(t, 3) = "ms ") Then
      If hasMs = True Then
        m_Err = "ms is set twice."
      ElseIf ParseNumber(Trim$(Mid$(t, 3)), v) = False Then
        m_Err = "ms needs a whole number from " & ASM_MIN_MS & " to " & ASM_MAX_MS & ", for example: ms 150"
      ElseIf (v < ASM_MIN_MS) Or (v > ASM_MAX_MS) Then
        m_Err = "ms must be from " & ASM_MIN_MS & " to " & ASM_MAX_MS & "."
      Else
        ms = CLng(v)
        hasMs = True
      End If
    Else
      If EncodeInstruction(t, feat, usesYMM) = True Then
        If ((initSize + loopSize + m_Len) > ASM_MAX_CODE) Then
          m_Err = "The script is too long: it assembles to more than " & ASM_MAX_CODE & " bytes."
        ElseIf inLoop = True Then
          AppendCode loopCode, loopSize
        Else
          AppendCode initCode, initSize
        End If
      End If
    End If
    If m_Err <> "" Then
      Result.ErrorLine = (i + 1)
      Result.ErrorText = m_Err
      Exit Function
    End If
  Next
  If loopSize = 0 Then
    Result.ErrorText = "The script has no instructions in its loop section."
    Exit Function
  End If
  With Result
    .InitCode = initCode
    .InitSize = initSize
    .LoopCode = loopCode
    .LoopSize = loopSize
    .Features = feat
    .UsesYMM = usesYMM
    .TargetMs = ms
    .Success = True
  End With
  AsmAssemble = True
End Function

'Builds the complete kernel around an assembled script: machine code that is called through
'CallWindowProc(addr, hWnd, msg, wParam, lParam) like the built-in kernels (CLAUDE.md rule 4), with
'wParam = number of loop iterations (0 = return at once). lParam is not used.
'Returns the size; Code(0 To size - 1) receives the bytes. 0 = Result holds no successful script.
'
'    push ebp / push ebx / push esi / push edi
'    mov ebp, [esp+28]          ; wParam: ebp counts the loop, scripts cannot name it
'    test ebp, ebp
'    jz near done
'    <init section>
'  top:
'    <loop section>
'    dec ebp
'    jnz near top
'  done:
'    fnclex, ffree st0..st7     ; only if the script uses x87: flags cleared, stack empty
'    vzeroupper                 ; only if the script uses ymm registers
'    pop edi / pop esi / pop ebx / pop ebp
'    ret 16
'
'tools/asmtest/asm-test.ps1 compares these bytes with NASM's for the same text.
Public Function AsmBuildKernel(Result As ASM_RESULT, Code() As Byte) As Long
  Dim total As Long, p As Long, i As Long, usesX87 As Boolean
  If Result.Success = False Then Exit Function
  usesX87 = ((Result.Features And ASMF_X87) <> 0)
  total = (16 + Result.InitSize + Result.LoopSize + 7 + 7)
  If usesX87 = True Then total = (total + 18)
  If Result.UsesYMM = True Then total = (total + 3)
  ReDim Code(0 To (total - 1)) As Byte
  KPut Code, p, &H55&   'push ebp
  KPut Code, p, &H53&   'push ebx
  KPut Code, p, &H56&   'push esi
  KPut Code, p, &H57&   'push edi
  KPut Code, p, &H8B&   'mov ebp, [esp+28]
  KPut Code, p, &H6C&
  KPut Code, p, &H24&
  KPut Code, p, &H1C&
  KPut Code, p, &H85&   'test ebp, ebp
  KPut Code, p, &HED&
  KPut Code, p, &HF&    'jz near done
  KPut Code, p, &H84&
  KPutD Code, p, (Result.InitSize + Result.LoopSize + 7)
  For i = 0 To (Result.InitSize - 1)
    KPut Code, p, Result.InitCode(i)
  Next
  For i = 0 To (Result.LoopSize - 1)
    KPut Code, p, Result.LoopCode(i)
  Next
  KPut Code, p, &H4D&   'dec ebp
  KPut Code, p, &HF&    'jnz near top
  KPut Code, p, &H85&
  KPutD Code, p, -(Result.LoopSize + 7)
  If usesX87 = True Then
    KPut Code, p, &HDB& 'fnclex
    KPut Code, p, &HE2&
    For i = 0 To 7      'ffree st(i)
      KPut Code, p, &HDD&
      KPut Code, p, (&HC0& + i)
    Next
  End If
  If Result.UsesYMM = True Then
    KPut Code, p, &HC5& 'vzeroupper
    KPut Code, p, &HF8&
    KPut Code, p, &H77&
  End If
  KPut Code, p, &H5F&   'pop edi
  KPut Code, p, &H5E&   'pop esi
  KPut Code, p, &H5B&   'pop ebx
  KPut Code, p, &H5D&   'pop ebp
  KPut Code, p, &HC2&   'ret 16
  KPut Code, p, &H10&
  KPut Code, p, 0
  AsmBuildKernel = p
End Function

Private Sub KPut(Code() As Byte, P As Long, ByVal B As Long)
  If P > UBound(Code) Then Exit Sub
  Code(P) = CByte(B And &HFF&)
  P = (P + 1)
End Sub

Private Sub KPutD(Code() As Byte, P As Long, ByVal V As Long)
  KPut Code, P, V
  KPut Code, P, ((V And &HFF00&) \ &H100&)
  KPut Code, P, ((V And &HFF0000) \ &H10000)
  KPut Code, P, (((V And &HFF000000) \ &H1000000) And &HFF&)
End Sub

'Assembles one instruction. Bytes(0 To Count - 1) receive the machine code.
Public Function AsmEncodeLine(Text As String, Bytes() As Byte, Count As Long, Features As Long, ErrorText As String) As Boolean
  Dim t As String, i As Long, usesYMM As Boolean
  InitTable
  Count = 0
  Features = 0
  ErrorText = ""
  m_Err = ""
  t = CleanLine(Text)
  If t = "" Then
    ErrorText = "No instruction."
    Exit Function
  End If
  If EncodeInstruction(t, Features, usesYMM) = False Then
    ErrorText = m_Err
    Exit Function
  End If
  ReDim Bytes(0 To 15) As Byte
  For i = 0 To (m_Len - 1)
    Bytes(i) = m_Buf(i)
  Next
  Count = m_Len
  AsmEncodeLine = True
End Function

Public Function AsmRowCount() As Long
  InitTable
  AsmRowCount = m_RowCount
End Function

Public Function AsmRowName(Index As Long) As String
  InitTable
  If (Index < 1) Or (Index > m_RowCount) Then Exit Function
  AsmRowName = m_Rows(Index).Name
End Function

'The operand combinations a row accepts, separated by "|"; operands separated by ",":
'r = eax/ecx/edx/ebx/esi/edi, c = cl, x = xmm0-7, y = ymm0-7, s = st0-7, 0 = st0,
'i = number 0..255, I = 32-bit number. An empty string means: no operands.
Public Function AsmRowSignature(Index As Long) As String
  InitTable
  If (Index < 1) Or (Index > m_RowCount) Then Exit Function
  AsmRowSignature = RowSignature(m_Rows(Index))
End Function

'ASMF_* bits the row needs. WithYMM: for the form that uses ymm registers.
Public Function AsmRowFeatures(Index As Long, WithYMM As Boolean) As Long
  InitTable
  If (Index < 1) Or (Index > m_RowCount) Then Exit Function
  If (WithYMM = True) And (m_Rows(Index).Vex <> 0) Then
    AsmRowFeatures = m_Rows(Index).YFeat
  Else
    AsmRowFeatures = m_Rows(Index).Feat
  End If
End Function

Public Function AsmFeatureNames(Features As Long) As String
  Dim s As String
  If (Features And ASMF_X87) <> 0 Then s = s & ", x87"
  If (Features And ASMF_CMOV) <> 0 Then s = s & ", CMOV"
  If (Features And ASMF_SSE) <> 0 Then s = s & ", SSE"
  If (Features And ASMF_SSE2) <> 0 Then s = s & ", SSE2"
  If (Features And ASMF_SSE3) <> 0 Then s = s & ", SSE3"
  If (Features And ASMF_SSSE3) <> 0 Then s = s & ", SSSE3"
  If (Features And ASMF_SSE41) <> 0 Then s = s & ", SSE4.1"
  If (Features And ASMF_SSE42) <> 0 Then s = s & ", SSE4.2"
  If (Features And ASMF_POPCNT) <> 0 Then s = s & ", POPCNT"
  If (Features And ASMF_LZCNT) <> 0 Then s = s & ", LZCNT"
  If (Features And ASMF_BMI1) <> 0 Then s = s & ", BMI1"
  If (Features And ASMF_BMI2) <> 0 Then s = s & ", BMI2"
  If (Features And ASMF_ADX) <> 0 Then s = s & ", ADX"
  If (Features And ASMF_AES) <> 0 Then s = s & ", AES"
  If (Features And ASMF_PCLMUL) <> 0 Then s = s & ", PCLMULQDQ"
  If (Features And ASMF_RDRAND) <> 0 Then s = s & ", RDRAND"
  If (Features And ASMF_RDSEED) <> 0 Then s = s & ", RDSEED"
  If (Features And ASMF_AVX) <> 0 Then s = s & ", AVX"
  If (Features And ASMF_AVX2) <> 0 Then s = s & ", AVX2"
  If (Features And ASMF_FMA) <> 0 Then s = s & ", FMA"
  AsmFeatureNames = Mid$(s, 3)
End Function

'--- Parsing ---

'Removes the comment, turns tabs into spaces, trims and lower-cases.
Private Function CleanLine(Text As String) As String
  Dim p As Long, s As String
  s = Replace$(Text, vbTab, " ")
  p = InStr(s, ";")
  If p <> 0 Then s = Left$(s, (p - 1))
  CleanLine = LCase$(Trim$(s))
End Function

'Decimal or 0x hexadecimal, with an optional sign. Value is a whole number.
Private Function ParseNumber(Text As String, Value As Double) As Boolean
  Dim s As String, neg As Boolean, isHex As Boolean, i As Long, c As Long, v As Double
  s = Text
  If Left$(s, 1) = "-" Then
    neg = True
    s = Mid$(s, 2)
  ElseIf Left$(s, 1) = "+" Then
    s = Mid$(s, 2)
  End If
  If Left$(s, 2) = "0x" Then
    isHex = True
    s = Mid$(s, 3)
  End If
  If (s = "") Or (Len(s) > 12) Then Exit Function
  For i = 1 To Len(s)
    c = Asc(Mid$(s, i, 1))
    If isHex = True Then
      Select Case c
        Case 48 To 57
          v = ((v * 16) + (c - 48))
        Case 97 To 102
          v = ((v * 16) + (c - 87))
        Case Else
          Exit Function
      End Select
    Else
      If (c < 48) Or (c > 57) Then Exit Function
      v = ((v * 10) + (c - 48))
    End If
  Next
  If neg = True Then v = -v
  Value = v
  ParseNumber = True
End Function

Private Function ParseOperand(T As String, O As ASM_OPERAND) As Boolean
  Dim d As Long, v As Double
  O.Kind = 0
  O.Reg = 0
  O.Num = 0
  If T = "" Then
    m_Err = "An operand is missing."
    Exit Function
  End If
  If InStr(T, "[") <> 0 Then
    m_Err = "Memory operands are not allowed. Use only registers and numbers."
    Exit Function
  End If
  Select Case T
    Case "eax": O.Kind = aokR32: O.Reg = 0
    Case "ecx": O.Kind = aokR32: O.Reg = 1
    Case "edx": O.Kind = aokR32: O.Reg = 2
    Case "ebx": O.Kind = aokR32: O.Reg = 3
    Case "esi": O.Kind = aokR32: O.Reg = 6
    Case "edi": O.Kind = aokR32: O.Reg = 7
    Case "cl": O.Kind = aokCL: O.Reg = 1
    Case "esp", "ebp"
      m_Err = "esp and ebp are reserved for the program and cannot be used."
      Exit Function
    Case "al", "ah", "bl", "bh", "ch", "dl", "dh", "ax", "bx", "cx", "dx", "si", "di", "sp", "bp"
      m_Err = "Only the 32-bit registers eax, ecx, edx, ebx, esi and edi can be used (and cl as a shift count)."
      Exit Function
  End Select
  If O.Kind <> 0 Then
    ParseOperand = True
    Exit Function
  End If
  If Len(T) = 4 Then
    If (Left$(T, 3) = "xmm") Or (Left$(T, 3) = "ymm") Then
      d = (Asc(Mid$(T, 4, 1)) - 48)
      If (d >= 0) And (d <= 7) Then
        If Left$(T, 1) = "x" Then O.Kind = aokXMM Else O.Kind = aokYMM
        O.Reg = d
        ParseOperand = True
        Exit Function
      End If
    End If
  End If
  If Len(T) = 3 Then
    If Left$(T, 2) = "st" Then
      d = (Asc(Mid$(T, 3, 1)) - 48)
      If (d >= 0) And (d <= 7) Then
        O.Kind = aokST
        O.Reg = d
        ParseOperand = True
        Exit Function
      End If
    End If
  End If
  If (Left$(T, 3) = "xmm") Or (Left$(T, 3) = "ymm") Or (Left$(T, 3) = "zmm") Then
    m_Err = "'" & T & "' cannot be used: a 32-bit program has xmm0-xmm7 and ymm0-ymm7."
    Exit Function
  End If
  If ParseNumber(T, v) = True Then
    O.Kind = aokImm
    O.Num = v
    ParseOperand = True
    Exit Function
  End If
  m_Err = "Cannot understand '" & T & "'. Operands are registers (eax, xmm0, ymm0, st0, ...) or numbers (10, -1, 0x1F)."
End Function

'Text: one cleaned line holding an instruction. On success the machine code is in m_Buf/m_Len.
Private Function EncodeInstruction(Text As String, Feat As Long, UsesYMM As Boolean) As Boolean
  Dim p As Long, iName As String, rest As String, parts() As String
  Dim ops(1 To 4) As ASM_OPERAND, n As Long, i As Long, row As Long, altNo As Long, hasY As Boolean
  m_Len = 0
  p = InStr(Text, " ")
  If p = 0 Then
    iName = Text
  Else
    iName = Left$(Text, (p - 1))
    rest = Trim$(Mid$(Text, (p + 1)))
  End If
  row = FindFirst(iName)
  If row = 0 Then
    m_Err = UnknownText(iName)
    Exit Function
  End If
  If rest <> "" Then
    parts = Split(rest, ",")
    If UBound(parts) > 3 Then
      m_Err = "Too many operands."
      Exit Function
    End If
    For i = 0 To UBound(parts)
      If ParseOperand(Trim$(parts(i)), ops((i + 1))) = False Then Exit Function
      If ops((i + 1)).Kind = aokYMM Then hasY = True
    Next
    n = (UBound(parts) + 1)
  End If
  Do While row <> 0
    altNo = MatchRow(m_Rows(row), ops, n)
    If altNo <> 0 Then Exit Do
    row = m_Rows(row).NextSame
  Loop
  If row = 0 Then
    m_Err = "These operands do not fit '" & iName & "'. It takes: " & UsageText(iName) & "."
    Exit Function
  End If
  If EncodeRow(m_Rows(row), altNo, ops, n) = False Then Exit Function
  If (hasY = True) And (m_Rows(row).Vex <> 0) Then
    Feat = (Feat Or m_Rows(row).YFeat)
  Else
    Feat = (Feat Or m_Rows(row).Feat)
  End If
  If hasY = True Then UsesYMM = True
  EncodeInstruction = True
End Function

'Why an instruction name is not in the table.
Private Function UnknownText(iName As String) As String
  Select Case iName
    Case "jmp", "call", "ret", "retn", "retf", "loop", "loope", "loopne", "loopz", "loopnz", "jecxz", "jcxz", _
         "int", "int3", "into", "iret", "iretd", "syscall", "sysenter", "ud2"
      UnknownText = "'" & iName & "' is not allowed: a script may only continue to the next instruction (no jumps, calls or interrupts)."
    Case "push", "pop", "pushad", "popad", "pusha", "popa", "pushfd", "popfd", "pushf", "popf", "enter", "leave", _
         "lea", "movsb", "movsw", "stosb", "stosw", "stosd", "lodsb", "lodsw", "lodsd", "cmpsb", "cmpsw", _
         "scasb", "scasw", "scasd", "xlat", "xlatb", "maskmovdqu", "rep", "lock"
      UnknownText = "'" & iName & "' is not allowed: it reads or writes memory, and scripts use only registers and numbers."
    Case "movzx", "movsx", "seto", "setno", "setb", "setc", "setnb", "setnc", "setae", "sete", "setz", "setne", "setnz", _
         "setbe", "seta", "sets", "setns", "setp", "setnp", "setl", "setge", "setle", "setg"
      UnknownText = "'" & iName & "' is not available: it needs an 8-bit or 16-bit register, and scripts have only the 32-bit ones."
    Case "div", "idiv"
      UnknownText = "'" & iName & "' is not allowed: it stops the program when the divisor is zero or the result does not fit. Use divps, divss or fdiv instead."
    Case "hlt", "cli", "sti", "in", "out", "rdmsr", "wrmsr", "lgdt", "lidt", "invd", "wbinvd", "rdpmc", "xsetbv"
      UnknownText = "'" & iName & "' is not allowed: only the operating system may run it."
    Case "std", "cld"
      UnknownText = "'" & iName & "' is not allowed: the program around the script needs the direction flag left alone."
    Case "finit", "fninit", "fldcw", "fnstcw", "fstcw", "emms", "ldmxcsr", "stmxcsr"
      UnknownText = "'" & iName & "' is not allowed: the program around the script needs the floating-point settings left alone."
    Case Else
      If (Left$(iName, 1) = "j") And (Len(iName) <= 4) And (Len(iName) >= 2) Then
        UnknownText = "'" & iName & "' is not allowed: a script may only continue to the next instruction (no jumps, calls or interrupts)."
      Else
        UnknownText = "Unknown instruction '" & iName & "'."
      End If
  End Select
End Function

'--- The instruction table ---

Private Function FindFirst(iName As String) As Long
  On Error Resume Next
  FindFirst = m_Index(iName)
  On Error GoTo 0
End Function

Private Function AddRow(iName As String, ByVal Fm As Long, ByVal Pfx As Long, ByVal Map As Long, ByVal Op As Long, ByVal Ext As Long, ByVal Feat As Long) As Long
  Dim i As Long, first As Long
  m_RowCount = (m_RowCount + 1)
  If m_RowCount > UBound(m_Rows) Then ReDim Preserve m_Rows(1 To (UBound(m_Rows) * 2)) As ASM_ROW
  first = FindFirst(iName)
  m_Rows(m_RowCount).Name = iName
  m_Rows(m_RowCount).Fm = Fm
  m_Rows(m_RowCount).Pfx = Pfx
  m_Rows(m_RowCount).Map = Map
  m_Rows(m_RowCount).Op = Op
  m_Rows(m_RowCount).Ext = Ext
  m_Rows(m_RowCount).Feat = Feat
  If first = 0 Then
    m_Index.Add m_RowCount, iName
  Else
    i = first
    Do While m_Rows(i).NextSame <> 0
      i = m_Rows(i).NextSame
    Loop
    m_Rows(i).NextSame = m_RowCount
  End If
  AddRow = m_RowCount
End Function

'Reads "name:HEX" (1 to 3 bytes). Returns the name; Op/Ext as the form wants them.
Private Function SplitEntry(Entry As String, ByVal Fm As Long, Op As Long, Ext As Long) As String
  Dim p As Long, h As String, n As Long, b(0 To 2) As Long, i As Long
  p = InStr(Entry, ":")
  SplitEntry = Left$(Entry, (p - 1))
  h = Mid$(Entry, (p + 1))
  n = (Len(h) \ 2)
  For i = 0 To (n - 1)
    b(i) = CLng("&H" & Mid$(h, ((i * 2) + 1), 2))
  Next
  If Fm = amfBytes Then
    Op = (b(0) + (b(1) * 256) + (b(2) * 65536))
    Ext = n
  Else
    Op = b(0)
    Ext = b(1)
  End If
End Function

'Adds rows with a legacy (non-VEX) encoding.
Private Sub AddList(Names As String, ByVal Fm As Long, ByVal Pfx As Long, ByVal Map As Long, ByVal Feat As Long)
  Dim parts() As String, i As Long, op As Long, ext As Long, iName As String
  parts = Split(Names, " ")
  For i = 0 To UBound(parts)
    iName = SplitEntry(parts(i), Fm, op, ext)
    Call AddRow(iName, Fm, Pfx, Map, op, ext, Feat)
  Next
End Sub

Private Function AddVexRow(iName As String, ByVal Fm As Long, ByVal Pfx As Long, ByVal Map As Long, ByVal Op As Long, ByVal Ext As Long, _
                           ByVal W As Long, ByVal Feat As Long, ByVal YFeat As Long, ByVal Arity As Long, ByVal YKind As Long, ByVal SizeRule As Long) As Long
  Dim r As Long
  r = AddRow(iName, Fm, Pfx, Map, Op, Ext, Feat)
  m_Rows(r).Vex = 1
  m_Rows(r).W = W
  m_Rows(r).YFeat = YFeat
  m_Rows(r).Arity = Arity
  m_Rows(r).YKind = YKind
  m_Rows(r).SizeRule = SizeRule
  AddVexRow = r
End Function

'Adds SSE rows and, when Arity is 2 or 3, their VEX twins ("v" + name) with that many register operands.
'Ymm: 0 = the VEX twin has no ymm form, 1 = ymm form needs AVX, 2 = ymm form needs AVX2.
Private Sub AddVec(Names As String, ByVal Fm As Long, ByVal Pfx As Long, ByVal Map As Long, ByVal Feat As Long, _
                   ByVal Arity As Long, ByVal Ymm As Long, Optional ByVal SizeRule As Long = 0)
  Dim parts() As String, i As Long, op As Long, ext As Long, iName As String, vFeat As Long, yFeat As Long, yKind As Long
  parts = Split(Names, " ")
  vFeat = (ASMF_AVX Or (Feat And (ASMF_AES Or ASMF_PCLMUL)))
  If Ymm = 2 Then yFeat = ASMF_AVX2 Else yFeat = ASMF_AVX
  If Ymm <> 0 Then yKind = 1
  For i = 0 To UBound(parts)
    iName = SplitEntry(parts(i), Fm, op, ext)
    Call AddRow(iName, Fm, Pfx, Map, op, ext, Feat)
    If Arity <> 0 Then Call AddVexRow("v" & iName, Fm, Pfx, Map, op, ext, 0, vFeat, yFeat, Arity, yKind, SizeRule)
  Next
End Sub

'Adds rows that exist only with a VEX encoding. YKind: 0 = xmm only, 1 = xmm or ymm, 2 = ymm only.
Private Sub AddVex(Names As String, ByVal Fm As Long, ByVal Pfx As Long, ByVal Map As Long, ByVal W As Long, _
                   ByVal Feat As Long, ByVal YFeat As Long, ByVal Arity As Long, ByVal YKind As Long, Optional ByVal SizeRule As Long = 0)
  Dim parts() As String, i As Long, op As Long, ext As Long, iName As String
  parts = Split(Names, " ")
  For i = 0 To UBound(parts)
    iName = SplitEntry(parts(i), Fm, op, ext)
    Call AddVexRow(iName, Fm, Pfx, Map, op, ext, W, Feat, YFeat, Arity, YKind, SizeRule)
  Next
End Sub

Private Sub InitTable()
  If m_Ready = True Then Exit Sub
  Set m_Index = New Collection
  ReDim m_Rows(1 To 512) As ASM_ROW
  m_RowCount = 0
  AddIntegerRows
  AddX87Rows
  AddSSERows
  AddSSE2Rows
  AddSSE3To42Rows
  AddAVXRows
  AddFMARows
  m_Ready = True
End Sub

Private Sub AddIntegerRows()
  Dim r As Long
  AddList "nop:90 cdq:99 cwde:98 clc:F8 stc:F9 cmc:F5 lahf:9F sahf:9E rdtsc:0F31 cpuid:0FA2 pause:F390", amfBytes, 0, 0, 0
  AddList "add:00 or:01 adc:02 sbb:03 and:04 sub:05 xor:06 cmp:07", amfAlu, 0, 0, 0
  AddList "test:00", amfTest, 0, 0, 0
  AddList "mov:00", amfMov, 0, 0, 0
  AddList "xchg:00", amfXchg, 0, 0, 0
  AddList "inc:40 dec:48", amfIncDec, 0, 0, 0
  AddList "not:F702 neg:F703 mul:F704 imul:F705", amfRExt, 0, 0, 0
  AddList "imul:00", amfImul, 0, 0, 0
  AddList "bswap:00", amfBswap, 0, 0, 0
  AddList "rol:00 ror:01 rcl:02 rcr:03 shl:04 sal:04 shr:05 sar:07", amfShift, 0, 0, 0
  AddList "shld:A4 shrd:AC", amfShiftD, 0, 0, 0
  AddList "bt:A304 bts:AB05 btr:B306 btc:BB07", amfBt, 0, 0, 0
  AddList "bsf:BC bsr:BD", amfRRreg, 0, 1, 0
  AddList "xadd:C1 cmpxchg:B1", amfRRrm, 0, 1, 0
  AddList "cmovo:40 cmovno:41 cmovb:42 cmovc:42 cmovnae:42 cmovnb:43 cmovnc:43 cmovae:43 cmove:44 cmovz:44", amfRRreg, 0, 1, ASMF_CMOV
  AddList "cmovne:45 cmovnz:45 cmovbe:46 cmovna:46 cmova:47 cmovnbe:47 cmovs:48 cmovns:49 cmovp:4A cmovpe:4A", amfRRreg, 0, 1, ASMF_CMOV
  AddList "cmovnp:4B cmovpo:4B cmovl:4C cmovnge:4C cmovge:4D cmovnl:4D cmovle:4E cmovng:4E cmovg:4F cmovnle:4F", amfRRreg, 0, 1, ASMF_CMOV
  AddList "popcnt:B8", amfRRreg, &HF3, 1, ASMF_POPCNT
  AddList "lzcnt:BD", amfRRreg, &HF3, 1, ASMF_LZCNT
  AddList "tzcnt:BC", amfRRreg, &HF3, 1, ASMF_BMI1
  AddList "crc32:F1", amfRRreg, &HF2, 2, ASMF_SSE42
  AddList "adcx:F6", amfRRreg, &H66, 2, ASMF_ADX
  AddList "adox:F6", amfRRreg, &HF3, 2, ASMF_ADX
  AddList "rdrand:C706", amfRExt, 0, 1, ASMF_RDRAND
  AddList "rdseed:C707", amfRExt, 0, 1, ASMF_RDSEED
  'BMI1 and BMI2 (VEX encoded, general registers).
  Call AddVexRow("andn", amfVGrvm, 0, 2, &HF2, 0, 0, ASMF_BMI1, 0, 0, 0, 0)
  Call AddVexRow("bextr", amfVGrmv, 0, 2, &HF7, 0, 0, ASMF_BMI1, 0, 0, 0, 0)
  Call AddVexRow("blsr", amfVGvm, 0, 2, &HF3, 1, 0, ASMF_BMI1, 0, 0, 0, 0)
  Call AddVexRow("blsmsk", amfVGvm, 0, 2, &HF3, 2, 0, ASMF_BMI1, 0, 0, 0, 0)
  Call AddVexRow("blsi", amfVGvm, 0, 2, &HF3, 3, 0, ASMF_BMI1, 0, 0, 0, 0)
  Call AddVexRow("bzhi", amfVGrmv, 0, 2, &HF5, 0, 0, ASMF_BMI2, 0, 0, 0, 0)
  Call AddVexRow("pdep", amfVGrvm, &HF2, 2, &HF5, 0, 0, ASMF_BMI2, 0, 0, 0, 0)
  Call AddVexRow("pext", amfVGrvm, &HF3, 2, &HF5, 0, 0, ASMF_BMI2, 0, 0, 0, 0)
  Call AddVexRow("mulx", amfVGrvm, &HF2, 2, &HF6, 0, 0, ASMF_BMI2, 0, 0, 0, 0)
  Call AddVexRow("sarx", amfVGrmv, &HF3, 2, &HF7, 0, 0, ASMF_BMI2, 0, 0, 0, 0)
  Call AddVexRow("shlx", amfVGrmv, &H66, 2, &HF7, 0, 0, ASMF_BMI2, 0, 0, 0, 0)
  Call AddVexRow("shrx", amfVGrmv, &HF2, 2, &HF7, 0, 0, ASMF_BMI2, 0, 0, 0, 0)
  Call AddVexRow("rorx", amfVGrmi, &HF2, 3, &HF0, 0, 0, ASMF_BMI2, 0, 0, 0, 0)
End Sub

Private Sub AddX87Rows()
  AddList "fld1:D9E8 fldl2t:D9E9 fldl2e:D9EA fldpi:D9EB fldlg2:D9EC fldln2:D9ED fldz:D9EE fchs:D9E0 fabs:D9E1 ftst:D9E4 fxam:D9E5", amfBytes, 0, 0, ASMF_X87
  AddList "f2xm1:D9F0 fyl2x:D9F1 fptan:D9F2 fpatan:D9F3 fxtract:D9F4 fprem1:D9F5 fdecstp:D9F6 fincstp:D9F7 fprem:D9F8", amfBytes, 0, 0, ASMF_X87
  AddList "fyl2xp1:D9F9 fsqrt:D9FA fsincos:D9FB frndint:D9FC fscale:D9FD fsin:D9FE fcos:D9FF fnop:D9D0 fcompp:DED9 fucompp:DAE9", amfBytes, 0, 0, ASMF_X87
  AddList "fld:D9C0 fxch:D9C8 ffree:DDC0 fst:DDD0 fstp:DDD8 fucom:DDE0 fucomp:DDE8 fcom:D8D0 fcomp:D8D8", amfFpuSt, 0, 0, ASMF_X87
  AddList "fadd:00 fmul:01 fsub:04 fsubr:05 fdiv:06 fdivr:07", amfFpuArith, 0, 0, ASMF_X87
  AddList "faddp:00 fmulp:01 fsubp:04 fsubrp:05 fdivp:06 fdivrp:07", amfFpuArithP, 0, 0, ASMF_X87
  AddList "fcomi:DBF0 fucomi:DBE8 fcomip:DFF0 fucomip:DFE8", amfFpu0St, 0, 0, (ASMF_X87 Or ASMF_CMOV)
  AddList "fcmovb:DAC0 fcmove:DAC8 fcmovbe:DAD0 fcmovu:DAD8 fcmovnb:DBC0 fcmovne:DBC8 fcmovnbe:DBD0 fcmovnu:DBD8", amfFpu0St, 0, 0, (ASMF_X87 Or ASMF_CMOV)
End Sub

Private Sub AddSSERows()
  AddList "sfence:0FAEF8", amfBytes, 0, 0, ASMF_SSE
  AddVec "addps:58 mulps:59 subps:5C minps:5D divps:5E maxps:5F andps:54 andnps:55 orps:56 xorps:57 unpcklps:14 unpckhps:15", amfVV, 0, 1, ASMF_SSE, 3, 1
  AddVec "movaps:28 movups:10 sqrtps:51 rsqrtps:52 rcpps:53", amfVV, 0, 1, ASMF_SSE, 2, 1
  AddVec "comiss:2F ucomiss:2E", amfVV, 0, 1, ASMF_SSE, 2, 0
  AddVec "movhlps:12 movlhps:16", amfVV, 0, 1, ASMF_SSE, 3, 0
  AddVec "cmpps:C2 shufps:C6", amfVVI, 0, 1, ASMF_SSE, 3, 1
  AddVec "movss:10 addss:58 mulss:59 subss:5C minss:5D divss:5E maxss:5F sqrtss:51 rsqrtss:52 rcpss:53", amfVV, &HF3, 1, ASMF_SSE, 3, 0
  AddVec "cmpss:C2", amfVVI, &HF3, 1, ASMF_SSE, 3, 0
  AddVec "cvtsi2ss:2A", amfVR, &HF3, 1, ASMF_SSE, 3, 0
  AddVec "cvtss2si:2D cvttss2si:2C", amfRV, &HF3, 1, ASMF_SSE, 2, 0
  AddVec "movmskps:50", amfRV, 0, 1, ASMF_SSE, 2, 1
End Sub

Private Sub AddSSE2Rows()
  AddList "lfence:0FAEE8 mfence:0FAEF0", amfBytes, 0, 0, ASMF_SSE2
  'Double precision.
  AddVec "addpd:58 mulpd:59 subpd:5C minpd:5D divpd:5E maxpd:5F andpd:54 andnpd:55 orpd:56 xorpd:57 unpcklpd:14 unpckhpd:15", amfVV, &H66, 1, ASMF_SSE2, 3, 1
  AddVec "movapd:28 movupd:10 sqrtpd:51", amfVV, &H66, 1, ASMF_SSE2, 2, 1
  AddVec "comisd:2F ucomisd:2E", amfVV, &H66, 1, ASMF_SSE2, 2, 0
  AddVec "cmppd:C2 shufpd:C6", amfVVI, &H66, 1, ASMF_SSE2, 3, 1
  AddVec "movsd:10 addsd:58 mulsd:59 subsd:5C minsd:5D divsd:5E maxsd:5F sqrtsd:51", amfVV, &HF2, 1, ASMF_SSE2, 3, 0
  AddVec "cmpsd:C2", amfVVI, &HF2, 1, ASMF_SSE2, 3, 0
  'Conversions.
  AddVec "cvtps2pd:5A", amfVV, 0, 1, ASMF_SSE2, 2, 1, 1
  AddVec "cvtpd2ps:5A", amfVV, &H66, 1, ASMF_SSE2, 2, 1, 2
  AddVec "cvtss2sd:5A", amfVV, &HF3, 1, ASMF_SSE2, 3, 0
  AddVec "cvtsd2ss:5A", amfVV, &HF2, 1, ASMF_SSE2, 3, 0
  AddVec "cvtdq2ps:5B", amfVV, 0, 1, ASMF_SSE2, 2, 1
  AddVec "cvtps2dq:5B", amfVV, &H66, 1, ASMF_SSE2, 2, 1
  AddVec "cvttps2dq:5B", amfVV, &HF3, 1, ASMF_SSE2, 2, 1
  AddVec "cvtdq2pd:E6", amfVV, &HF3, 1, ASMF_SSE2, 2, 1, 1
  AddVec "cvtpd2dq:E6", amfVV, &HF2, 1, ASMF_SSE2, 2, 1, 2
  AddVec "cvttpd2dq:E6", amfVV, &H66, 1, ASMF_SSE2, 2, 1, 2
  AddVec "cvtsi2sd:2A", amfVR, &HF2, 1, ASMF_SSE2, 3, 0
  AddVec "cvtsd2si:2D cvttsd2si:2C", amfRV, &HF2, 1, ASMF_SSE2, 2, 0
  AddVec "movmskpd:50", amfRV, &H66, 1, ASMF_SSE2, 2, 1
  'Integer vectors.
  AddVec "punpcklbw:60 punpcklwd:61 punpckldq:62 packsswb:63 pcmpgtb:64 pcmpgtw:65 pcmpgtd:66 packuswb:67 punpckhbw:68 punpckhwd:69", amfVV, &H66, 1, ASMF_SSE2, 3, 2
  AddVec "punpckhdq:6A packssdw:6B punpcklqdq:6C punpckhqdq:6D pcmpeqb:74 pcmpeqw:75 pcmpeqd:76 paddq:D4 pmullw:D5 psubusb:D8", amfVV, &H66, 1, ASMF_SSE2, 3, 2
  AddVec "psubusw:D9 pminub:DA pand:DB paddusb:DC paddusw:DD pmaxub:DE pandn:DF pavgb:E0 pavgw:E3 pmulhuw:E4 pmulhw:E5", amfVV, &H66, 1, ASMF_SSE2, 3, 2
  AddVec "psubsb:E8 psubsw:E9 pminsw:EA por:EB paddsb:EC paddsw:ED pmaxsw:EE pxor:EF pmuludq:F4 pmaddwd:F5 psadbw:F6", amfVV, &H66, 1, ASMF_SSE2, 3, 2
  AddVec "psubb:F8 psubw:F9 psubd:FA psubq:FB paddb:FC paddw:FD paddd:FE", amfVV, &H66, 1, ASMF_SSE2, 3, 2
  AddVec "psrlw:D1 psrld:D2 psrlq:D3 psraw:E1 psrad:E2 psllw:F1 pslld:F2 psllq:F3", amfVV, &H66, 1, ASMF_SSE2, 3, 2, 1
  AddVec "psrlw:7102 psraw:7104 psllw:7106 psrld:7202 psrad:7204 pslld:7206 psrlq:7302 psrldq:7303 psllq:7306 pslldq:7307", amfVShI, &H66, 1, ASMF_SSE2, 3, 2
  AddVec "movdqa:6F", amfVV, &H66, 1, ASMF_SSE2, 2, 1
  AddVec "movdqu:6F", amfVV, &HF3, 1, ASMF_SSE2, 2, 1
  AddVec "movq:7E", amfVV, &HF3, 1, ASMF_SSE2, 2, 0
  AddVec "movd:6E", amfVR, &H66, 1, ASMF_SSE2, 2, 0
  AddVec "movd:7E", amfRVs, &H66, 1, ASMF_SSE2, 2, 0
  AddVec "pshufd:70", amfVVI, &H66, 1, ASMF_SSE2, 2, 2
  AddVec "pshufhw:70", amfVVI, &HF3, 1, ASMF_SSE2, 2, 2
  AddVec "pshuflw:70", amfVVI, &HF2, 1, ASMF_SSE2, 2, 2
  AddVec "pmovmskb:D7", amfRV, &H66, 1, ASMF_SSE2, 2, 2
  AddVec "pinsrw:C4", amfVRI, &H66, 1, ASMF_SSE2, 3, 0
  AddVec "pextrw:C5", amfRVI, &H66, 1, ASMF_SSE2, 2, 0
End Sub

Private Sub AddSSE3To42Rows()
  'SSE3.
  AddVec "addsubps:D0 haddps:7C hsubps:7D", amfVV, &HF2, 1, ASMF_SSE3, 3, 1
  AddVec "addsubpd:D0 haddpd:7C hsubpd:7D", amfVV, &H66, 1, ASMF_SSE3, 3, 1
  AddVec "movshdup:16 movsldup:12", amfVV, &HF3, 1, ASMF_SSE3, 2, 1
  AddVec "movddup:12", amfVV, &HF2, 1, ASMF_SSE3, 2, 1
  'SSSE3.
  AddVec "pshufb:00 phaddw:01 phaddd:02 phaddsw:03 pmaddubsw:04 phsubw:05 phsubd:06 phsubsw:07 psignb:08 psignw:09 psignd:0A pmulhrsw:0B", amfVV, &H66, 2, ASMF_SSSE3, 3, 2
  AddVec "pabsb:1C pabsw:1D pabsd:1E", amfVV, &H66, 2, ASMF_SSSE3, 2, 2
  AddVec "palignr:0F", amfVVI, &H66, 3, ASMF_SSSE3, 3, 2
  'SSE4.1.
  AddVec "pblendvb:10 blendvps:14 blendvpd:15", amfVV, &H66, 2, ASMF_SSE41, 0, 0
  AddVec "ptest:17", amfVV, &H66, 2, ASMF_SSE41, 2, 1
  AddVec "pmovsxbw:20 pmovsxbd:21 pmovsxbq:22 pmovsxwd:23 pmovsxwq:24 pmovsxdq:25", amfVV, &H66, 2, ASMF_SSE41, 2, 2, 1
  AddVec "pmovzxbw:30 pmovzxbd:31 pmovzxbq:32 pmovzxwd:33 pmovzxwq:34 pmovzxdq:35", amfVV, &H66, 2, ASMF_SSE41, 2, 2, 1
  AddVec "pmuldq:28 pcmpeqq:29 packusdw:2B pminsb:38 pminsd:39 pminuw:3A pminud:3B pmaxsb:3C pmaxsd:3D pmaxuw:3E pmaxud:3F pmulld:40", amfVV, &H66, 2, ASMF_SSE41, 3, 2
  AddVec "phminposuw:41", amfVV, &H66, 2, ASMF_SSE41, 2, 0
  AddVec "roundps:08 roundpd:09", amfVVI, &H66, 3, ASMF_SSE41, 2, 1
  AddVec "roundss:0A roundsd:0B dppd:41 insertps:21", amfVVI, &H66, 3, ASMF_SSE41, 3, 0
  AddVec "blendps:0C blendpd:0D dpps:40", amfVVI, &H66, 3, ASMF_SSE41, 3, 1
  AddVec "pblendw:0E mpsadbw:42", amfVVI, &H66, 3, ASMF_SSE41, 3, 2
  AddVec "pextrb:14 pextrd:16 extractps:17", amfRVsI, &H66, 3, ASMF_SSE41, 2, 0
  AddVec "pinsrb:20 pinsrd:22", amfVRI, &H66, 3, ASMF_SSE41, 3, 0
  'SSE4.2.
  AddVec "pcmpgtq:37", amfVV, &H66, 2, ASMF_SSE42, 3, 2
  AddVec "pcmpestrm:60 pcmpestri:61 pcmpistrm:62 pcmpistri:63", amfVVI, &H66, 3, ASMF_SSE42, 2, 0
  'AES and carry-less multiplication.
  AddVec "aesenc:DC aesenclast:DD aesdec:DE aesdeclast:DF", amfVV, &H66, 2, ASMF_AES, 3, 0
  AddVec "aesimc:DB", amfVV, &H66, 2, ASMF_AES, 2, 0
  AddVec "aeskeygenassist:DF", amfVVI, &H66, 3, ASMF_AES, 2, 0
  AddVec "pclmulqdq:44", amfVVI, &H66, 3, ASMF_PCLMUL, 3, 0
End Sub

'Instructions that exist only with VEX. The VEX twins of the SSE instructions come from AddVec.
Private Sub AddAVXRows()
  AddList "vzeroupper:C5F877 vzeroall:C5FC77", amfBytes, 0, 0, ASMF_AVX
  AddVex "vblendvps:4A vblendvpd:4B", amfV4, &H66, 3, 0, ASMF_AVX, ASMF_AVX, 3, 1
  AddVex "vpblendvb:4C", amfV4, &H66, 3, 0, ASMF_AVX, ASMF_AVX2, 3, 1
  AddVex "vinsertf128:18", amfVIns128, &H66, 3, 0, ASMF_AVX, ASMF_AVX, 3, 2
  AddVex "vinserti128:38", amfVIns128, &H66, 3, 0, ASMF_AVX2, ASMF_AVX2, 3, 2
  AddVex "vextractf128:19", amfVExt128, &H66, 3, 0, ASMF_AVX, ASMF_AVX, 2, 2
  AddVex "vextracti128:39", amfVExt128, &H66, 3, 0, ASMF_AVX2, ASMF_AVX2, 2, 2
  AddVex "vperm2f128:06", amfVVI, &H66, 3, 0, ASMF_AVX, ASMF_AVX, 3, 2
  AddVex "vperm2i128:46", amfVVI, &H66, 3, 0, ASMF_AVX2, ASMF_AVX2, 3, 2
  AddVex "vpermilps:0C vpermilpd:0D", amfVV, &H66, 2, 0, ASMF_AVX, ASMF_AVX, 3, 1
  AddVex "vpermilps:04 vpermilpd:05", amfVVI, &H66, 3, 0, ASMF_AVX, ASMF_AVX, 2, 1
  AddVex "vtestps:0E vtestpd:0F", amfVV, &H66, 2, 0, ASMF_AVX, ASMF_AVX, 2, 1
  'AVX2. The register forms of the broadcasts need AVX2 (AVX only has them with a memory operand).
  AddVex "vbroadcastss:18 vpbroadcastb:78 vpbroadcastw:79 vpbroadcastd:58 vpbroadcastq:59", amfVV, &H66, 2, 0, ASMF_AVX2, ASMF_AVX2, 2, 1, 1
  AddVex "vbroadcastsd:19", amfVV, &H66, 2, 0, ASMF_AVX2, ASMF_AVX2, 2, 2, 1
  AddVex "vpermd:36 vpermps:16", amfVV, &H66, 2, 0, ASMF_AVX2, ASMF_AVX2, 3, 2
  AddVex "vpermq:00 vpermpd:01", amfVVI, &H66, 3, 1, ASMF_AVX2, ASMF_AVX2, 2, 2
  AddVex "vpsllvd:47 vpsrlvd:45 vpsravd:46", amfVV, &H66, 2, 0, ASMF_AVX2, ASMF_AVX2, 3, 1
  AddVex "vpsllvq:47 vpsrlvq:45", amfVV, &H66, 2, 1, ASMF_AVX2, ASMF_AVX2, 3, 1
  AddVex "vpblendd:02", amfVVI, &H66, 3, 0, ASMF_AVX2, ASMF_AVX2, 3, 1
End Sub

'FMA3: vf[n]m{add,sub}{132,213,231}{ps,pd,ss,sd} and vfmaddsub/vfmsubadd{132,213,231}{ps,pd}.
Private Sub AddFMARows()
  Dim o As Long, k As Long, opBase As Long, ordTxt As String, n As String, f As Long
  f = (ASMF_AVX Or ASMF_FMA)
  For o = 0 To 2
    opBase = (&H90& + (o * 16))
    ordTxt = Choose((o + 1), "132", "213", "231")
    For k = 6 To 15
      Select Case k
        Case 6: n = "vfmaddsub"
        Case 7: n = "vfmsubadd"
        Case 8, 9: n = "vfmadd"
        Case 10, 11: n = "vfmsub"
        Case 12, 13: n = "vfnmadd"
        Case Else: n = "vfnmsub"
      End Select
      If (k <= 8) Or ((k And 1) = 0) Then
        Call AddVexRow(n & ordTxt & "ps", amfVV, &H66, 2, (opBase + k), 0, 0, f, f, 3, 1, 0)
        Call AddVexRow(n & ordTxt & "pd", amfVV, &H66, 2, (opBase + k), 0, 1, f, f, 3, 1, 0)
      Else
        Call AddVexRow(n & ordTxt & "ss", amfVV, &H66, 2, (opBase + k), 0, 0, f, f, 3, 0, 0)
        Call AddVexRow(n & ordTxt & "sd", amfVV, &H66, 2, (opBase + k), 0, 1, f, f, 3, 0, 0)
      End If
    Next
  Next
End Sub

'--- Operand patterns ---

'D = destination vector, S = first source vector (VEX.vvvv), M = vector in ModRM.rm.
Private Function ExpandVector(Pattern As String, SizeChar As String, ByVal SizeRule As Long) As String
  Dim i As Long, c As String, s As String
  For i = 1 To Len(Pattern)
    c = Mid$(Pattern, i, 1)
    Select Case c
      Case "D"
        If SizeRule = 2 Then s = s & "x" Else s = s & SizeChar
      Case "S"
        s = s & SizeChar
      Case "M"
        If SizeRule = 1 Then s = s & "x" Else s = s & SizeChar
      Case Else
        s = s & c
    End Select
  Next
  ExpandVector = s
End Function

Private Function RowSignature(r As ASM_ROW) As String
  Dim p As String, three As Boolean
  three = ((r.Vex <> 0) And (r.Arity = 3))
  Select Case r.Fm
    Case amfBytes: RowSignature = "": Exit Function
    Case amfAlu, amfTest, amfMov: RowSignature = "r,r|r,I": Exit Function
    Case amfXchg, amfRRreg, amfRRrm, amfVGvm: RowSignature = "r,r": Exit Function
    Case amfIncDec, amfRExt, amfBswap: RowSignature = "r": Exit Function
    Case amfImul: RowSignature = "r,r|r,r,I|r,I": Exit Function
    Case amfShift: RowSignature = "r,i|r,c": Exit Function
    Case amfShiftD: RowSignature = "r,r,i|r,r,c": Exit Function
    Case amfBt: RowSignature = "r,r|r,i": Exit Function
    Case amfVGrvm, amfVGrmv: RowSignature = "r,r,r": Exit Function
    Case amfVGrmi: RowSignature = "r,r,i": Exit Function
    Case amfFpuSt: RowSignature = "s": Exit Function
    Case amfFpuArith: RowSignature = "s,0|0,s": Exit Function
    Case amfFpuArithP: RowSignature = "s|s,0": Exit Function
    Case amfFpu0St: RowSignature = "0,s": Exit Function
    Case amfVIns128: RowSignature = "y,y,x,i": Exit Function
    Case amfVExt128: RowSignature = "x,y,i": Exit Function
    Case amfVV: If three Then p = "D,S,M" Else p = "D,M"
    Case amfVVI: If three Then p = "D,S,M,i" Else p = "D,M,i"
    Case amfVR: If three Then p = "D,S,r" Else p = "D,r"
    Case amfVRI: If three Then p = "D,S,r,i" Else p = "D,r,i"
    Case amfRV, amfRVs: p = "r,M"
    Case amfRVI, amfRVsI: p = "r,M,i"
    Case amfVShI: If r.Vex <> 0 Then p = "S,M,i" Else p = "M,i"
    Case amfV4: p = "D,S,M,M"
  End Select
  If r.Vex = 0 Then
    RowSignature = ExpandVector(p, "x", 0)
  ElseIf r.YKind = 0 Then
    RowSignature = ExpandVector(p, "x", 0)
  ElseIf r.YKind = 2 Then
    RowSignature = ExpandVector(p, "y", r.SizeRule)
  Else
    RowSignature = ExpandVector(p, "x", 0) & "|" & ExpandVector(p, "y", r.SizeRule)
  End If
End Function

Private Function MatchAlt(A As String, ops() As ASM_OPERAND, ByVal n As Long) As Boolean
  Dim kinds() As String, i As Long, ok As Boolean
  kinds = Split(A, ",")
  If (UBound(kinds) + 1) <> n Then Exit Function
  For i = 1 To n
    Select Case kinds((i - 1))
      Case "r": ok = (ops(i).Kind = aokR32)
      Case "c": ok = (ops(i).Kind = aokCL)
      Case "x": ok = (ops(i).Kind = aokXMM)
      Case "y": ok = (ops(i).Kind = aokYMM)
      Case "s": ok = (ops(i).Kind = aokST)
      Case "0": ok = ((ops(i).Kind = aokST) And (ops(i).Reg = 0))
      Case "i", "I": ok = (ops(i).Kind = aokImm)
      Case Else: ok = False
    End Select
    If ok = False Then Exit Function
  Next
  MatchAlt = True
End Function

'Returns the number (1-based) of the first operand combination of the row that fits, or 0.
Private Function MatchRow(r As ASM_ROW, ops() As ASM_OPERAND, ByVal n As Long) As Long
  Dim sig As String, alts() As String, a As Long
  sig = RowSignature(r)
  If sig = "" Then
    If n = 0 Then MatchRow = 1
    Exit Function
  End If
  alts = Split(sig, "|")
  For a = 0 To UBound(alts)
    If MatchAlt(alts(a), ops, n) = True Then
      MatchRow = (a + 1)
      Exit Function
    End If
  Next
End Function

'"xmm, xmm or xmm, number" for error messages.
Private Function UsageText(iName As String) As String
  Dim row As Long, sig As String, alts() As String, a As Long, kinds() As String, i As Long, s As String, one As String
  row = FindFirst(iName)
  Do While row <> 0
    sig = RowSignature(m_Rows(row))
    If sig = "" Then
      s = s & " or no operands"
    Else
      alts = Split(sig, "|")
      For a = 0 To UBound(alts)
        kinds = Split(alts(a), ",")
        one = ""
        For i = 0 To UBound(kinds)
          Select Case kinds(i)
            Case "r": one = one & ", register"
            Case "c": one = one & ", cl"
            Case "x": one = one & ", xmm"
            Case "y": one = one & ", ymm"
            Case "s": one = one & ", st0-st7"
            Case "0": one = one & ", st0"
            Case Else: one = one & ", number"
          End Select
        Next
        s = s & " or " & Mid$(one, 3)
      Next
    End If
    row = m_Rows(row).NextSame
  Loop
  UsageText = Mid$(s, 5)
End Function

'--- Encoding ---

Private Sub PutB(ByVal B As Long)
  If m_Len > UBound(m_Buf) Then Exit Sub
  m_Buf(m_Len) = CByte(B And &HFF&)
  m_Len = (m_Len + 1)
End Sub

Private Sub PutD(ByVal V As Long)
  PutB V
  PutB ((V And &HFF00&) \ &H100&)
  PutB ((V And &HFF0000) \ &H10000)
  PutB (((V And &HFF000000) \ &H1000000) And &HFF&)
End Sub

Private Sub PutModRM(ByVal Reg As Long, ByVal Rm As Long)
  PutB (&HC0& Or (Reg * 8) Or Rm)
End Sub

Private Sub PutLegacy(ByVal Pfx As Long, ByVal Map As Long)
  If Pfx <> 0 Then PutB Pfx
  Select Case Map
    Case 1
      PutB &HF&
    Case 2
      PutB &HF&
      PutB &H38&
    Case 3
      PutB &HF&
      PutB &H3A&
  End Select
End Sub

'32-bit mode: the R, X and B bits are always 1 (inverted), so the two-byte form fits whenever
'the opcode map is 0F and W is 0. NASM makes the same choice.
Private Sub PutVex(ByVal Pfx As Long, ByVal Map As Long, ByVal W As Long, ByVal VV As Long, ByVal L As Long)
  Dim pp As Long, b As Long
  Select Case Pfx
    Case &H66: pp = 1
    Case &HF3: pp = 2
    Case &HF2: pp = 3
  End Select
  b = (((15 - VV) * 8) Or (L * 4) Or pp)
  If (Map = 1) And (W = 0) Then
    PutB &HC5&
    PutB (&H80& Or b)
  Else
    PutB &HC4&
    PutB (&HE0& Or Map)
    PutB ((W * 128) Or b)
  End If
End Sub

Private Function GetImm8(O As ASM_OPERAND, B As Long) As Boolean
  If (O.Num < 0) Or (O.Num > 255) Then
    m_Err = "The number must be from 0 to 255 here."
    Exit Function
  End If
  B = CLng(O.Num)
  GetImm8 = True
End Function

Private Function GetImm32(O As ASM_OPERAND, V As Long) As Boolean
  If (O.Num < -2147483648#) Or (O.Num > 4294967295#) Then
    m_Err = "The number must be from -2147483648 to 4294967295 (0xFFFFFFFF)."
    Exit Function
  End If
  If O.Num > 2147483647# Then V = CLng(O.Num - 4294967296#) Else V = CLng(O.Num)
  GetImm32 = True
End Function

'x87: the "to st(i)" encodings swap sub/subr and div/divr.
Private Function FpuSwap(ByVal n As Long) As Long
  If n >= 4 Then FpuSwap = (n Xor 1) Else FpuSwap = n
End Function

Private Sub AppendCode(Code() As Byte, Size As Long)
  Dim i As Long
  If (Size + m_Len) > (UBound(Code) + 1) Then ReDim Preserve Code(0 To (((UBound(Code) + 1) * 2) - 1)) As Byte
  For i = 0 To (m_Len - 1)
    Code((Size + i)) = m_Buf(i)
  Next
  Size = (Size + m_Len)
End Sub

'Encodes row r with operand combination AltNo into m_Buf. False = error (m_Err).
Private Function EncodeRow(r As ASM_ROW, ByVal AltNo As Long, ops() As ASM_OPERAND, ByVal n As Long) As Boolean
  Dim v As Long, b As Long, i As Long
  Dim reg As Long, rm As Long, vv As Long, immIdx As Long, immByte As Long, L As Long
  m_Len = 0
  Select Case r.Fm
    Case amfBytes
      v = r.Op
      For i = 1 To r.Ext
        PutB (v And &HFF&)
        v = (v \ 256)
      Next

    Case amfAlu
      If AltNo = 1 Then
        PutB ((r.Op * 8) + 1)
        PutModRM ops(2).Reg, ops(1).Reg
      Else
        If GetImm32(ops(2), v) = False Then Exit Function
        If (v >= -128) And (v <= 127) Then
          PutB &H83&
          PutModRM r.Op, ops(1).Reg
          PutB v
        ElseIf ops(1).Reg = 0 Then
          PutB ((r.Op * 8) + 5)
          PutD v
        Else
          PutB &H81&
          PutModRM r.Op, ops(1).Reg
          PutD v
        End If
      End If

    Case amfTest
      If AltNo = 1 Then
        PutB &H85&
        PutModRM ops(2).Reg, ops(1).Reg
      Else
        If GetImm32(ops(2), v) = False Then Exit Function
        If ops(1).Reg = 0 Then
          PutB &HA9&
        Else
          PutB &HF7&
          PutModRM 0, ops(1).Reg
        End If
        PutD v
      End If

    Case amfMov
      If AltNo = 1 Then
        PutB &H89&
        PutModRM ops(2).Reg, ops(1).Reg
      Else
        If GetImm32(ops(2), v) = False Then Exit Function
        PutB (&HB8& + ops(1).Reg)
        PutD v
      End If

    Case amfXchg
      If ops(1).Reg = 0 Then
        PutB (&H90& + ops(2).Reg)
      ElseIf ops(2).Reg = 0 Then
        PutB (&H90& + ops(1).Reg)
      Else
        PutB &H87&
        PutModRM ops(1).Reg, ops(2).Reg
      End If

    Case amfIncDec
      PutB (r.Op + ops(1).Reg)

    Case amfRExt
      PutLegacy r.Pfx, r.Map
      PutB r.Op
      PutModRM r.Ext, ops(1).Reg

    Case amfBswap
      PutB &HF&
      PutB (&HC8& + ops(1).Reg)

    Case amfImul
      If AltNo = 1 Then
        PutB &HF&
        PutB &HAF&
        PutModRM ops(1).Reg, ops(2).Reg
      Else
        If AltNo = 2 Then
          rm = ops(2).Reg
          If GetImm32(ops(3), v) = False Then Exit Function
        Else
          rm = ops(1).Reg
          If GetImm32(ops(2), v) = False Then Exit Function
        End If
        If (v >= -128) And (v <= 127) Then
          PutB &H6B&
          PutModRM ops(1).Reg, rm
          PutB v
        Else
          PutB &H69&
          PutModRM ops(1).Reg, rm
          PutD v
        End If
      End If

    Case amfShift
      If AltNo = 1 Then
        If GetImm8(ops(2), b) = False Then Exit Function
        If b = 1 Then
          PutB &HD1&
          PutModRM r.Op, ops(1).Reg
        Else
          PutB &HC1&
          PutModRM r.Op, ops(1).Reg
          PutB b
        End If
      Else
        PutB &HD3&
        PutModRM r.Op, ops(1).Reg
      End If

    Case amfShiftD
      PutB &HF&
      If AltNo = 1 Then
        If GetImm8(ops(3), b) = False Then Exit Function
        PutB r.Op
        PutModRM ops(2).Reg, ops(1).Reg
        PutB b
      Else
        PutB (r.Op + 1)
        PutModRM ops(2).Reg, ops(1).Reg
      End If

    Case amfBt
      PutB &HF&
      If AltNo = 1 Then
        PutB r.Op
        PutModRM ops(2).Reg, ops(1).Reg
      Else
        If GetImm8(ops(2), b) = False Then Exit Function
        PutB &HBA&
        PutModRM r.Ext, ops(1).Reg
        PutB b
      End If

    Case amfRRreg
      PutLegacy r.Pfx, r.Map
      PutB r.Op
      PutModRM ops(1).Reg, ops(2).Reg

    Case amfRRrm
      PutLegacy r.Pfx, r.Map
      PutB r.Op
      PutModRM ops(2).Reg, ops(1).Reg

    Case amfVGrvm
      PutVex r.Pfx, r.Map, r.W, ops(2).Reg, 0
      PutB r.Op
      PutModRM ops(1).Reg, ops(3).Reg

    Case amfVGrmv
      PutVex r.Pfx, r.Map, r.W, ops(3).Reg, 0
      PutB r.Op
      PutModRM ops(1).Reg, ops(2).Reg

    Case amfVGvm
      PutVex r.Pfx, r.Map, r.W, ops(1).Reg, 0
      PutB r.Op
      PutModRM r.Ext, ops(2).Reg

    Case amfVGrmi
      If GetImm8(ops(3), b) = False Then Exit Function
      PutVex r.Pfx, r.Map, r.W, 0, 0
      PutB r.Op
      PutModRM ops(1).Reg, ops(2).Reg
      PutB b

    Case amfFpuSt
      PutB r.Op
      PutB (r.Ext + ops(1).Reg)

    Case amfFpuArith
      If AltNo = 1 Then
        PutB &HDC&
        PutB (&HC0& + (FpuSwap(r.Op) * 8) + ops(1).Reg)
      Else
        PutB &HD8&
        PutB (&HC0& + (r.Op * 8) + ops(2).Reg)
      End If

    Case amfFpuArithP
      PutB &HDE&
      PutB (&HC0& + (FpuSwap(r.Op) * 8) + ops(1).Reg)

    Case amfFpu0St
      PutB r.Op
      PutB (r.Ext + ops(2).Reg)

    Case Else   'Vector forms.
      immByte = -1
      Select Case r.Fm
        Case amfVV, amfVVI, amfVR, amfVRI
          reg = ops(1).Reg
          If (r.Vex <> 0) And (r.Arity = 3) Then
            vv = ops(2).Reg
            rm = ops(3).Reg
            immIdx = 4
          Else
            rm = ops(2).Reg
            immIdx = 3
          End If
          If (r.Fm = amfVV) Or (r.Fm = amfVR) Then immIdx = 0
        Case amfRV
          reg = ops(1).Reg
          rm = ops(2).Reg
        Case amfRVI
          reg = ops(1).Reg
          rm = ops(2).Reg
          immIdx = 3
        Case amfRVs
          reg = ops(2).Reg
          rm = ops(1).Reg
        Case amfRVsI
          reg = ops(2).Reg
          rm = ops(1).Reg
          immIdx = 3
        Case amfVShI
          reg = r.Ext
          If r.Vex <> 0 Then
            vv = ops(1).Reg
            rm = ops(2).Reg
            immIdx = 3
          Else
            rm = ops(1).Reg
            immIdx = 2
          End If
        Case amfV4
          reg = ops(1).Reg
          vv = ops(2).Reg
          rm = ops(3).Reg
          immByte = (ops(4).Reg * 16)
        Case amfVIns128
          reg = ops(1).Reg
          vv = ops(2).Reg
          rm = ops(3).Reg
          immIdx = 4
        Case amfVExt128
          reg = ops(2).Reg
          rm = ops(1).Reg
          immIdx = 3
        Case Else
          m_Err = "Internal error: unknown instruction form."
          Exit Function
      End Select
      If immIdx <> 0 Then
        If GetImm8(ops(immIdx), immByte) = False Then Exit Function
      End If
      For i = 1 To n
        If ops(i).Kind = aokYMM Then L = 1
      Next
      If r.Vex <> 0 Then
        PutVex r.Pfx, r.Map, r.W, vv, L
      Else
        PutLegacy r.Pfx, r.Map
      End If
      PutB r.Op
      PutModRM reg, rm
      If immByte >= 0 Then PutB immByte
  End Select
  EncodeRow = True
End Function
