Attribute VB_Name = "modDisasm"
Option Explicit

Private m_GprNames(0 To 31) As String
Private m_Cp0Names(0 To 31) As String
Private m_NamesReady As Boolean

Private Sub InitDisasmNames()
    Dim g As Variant, c As Variant, i As Long
    If m_NamesReady Then Exit Sub

    g = Array("$zero", "$at", "$v0", "$v1", "$a0", "$a1", "$a2", "$a3", _
              "$t0", "$t1", "$t2", "$t3", "$t4", "$t5", "$t6", "$t7", _
              "$s0", "$s1", "$s2", "$s3", "$s4", "$s5", "$s6", "$s7", _
              "$t8", "$t9", "$k0", "$k1", "$gp", "$sp", "$fp", "$ra")
    For i = 0 To 31: m_GprNames(i) = CStr(g(i)): Next i

    c = Array("Index", "Random", "EntryLo0", "EntryLo1", "Context", "PageMask", "Wired", "CP0_7", _
              "BadVAddr", "Count", "EntryHi", "Compare", "Status", "Cause", "EPC", "PRId", _
              "Config", "LLAddr", "WatchLo", "WatchHi", "XContext", "CP0_21", "CP0_22", "CP0_23", _
              "CP0_24", "CP0_25", "ParityErr", "CacheErr", "TagLo", "TagHi", "ErrorEPC", "CP0_31")
    For i = 0 To 31: m_Cp0Names(i) = CStr(c(i)): Next i

    m_NamesReady = True
End Sub

Public Function GetGPRName(ByVal idx As Long) As String
    InitDisasmNames
    GetGPRName = m_GprNames(idx And 31&)
End Function

Public Function GetCP0Name(ByVal idx As Long) As String
    InitDisasmNames
    GetCP0Name = m_Cp0Names(idx And 31&)
End Function

Public Function Hex8(ByVal v As Long) As String
    Hex8 = right$("0" & Hex$(v And &HFF&), 2)
End Function

Public Function Hex16(ByVal v As Long) As String
    Hex16 = right$("000" & Hex$(v And &HFFFF&), 4)
End Function

Public Function HexRaw32(ByVal v As Long) As String
    HexRaw32 = right$("00000000" & Hex$(v), 8)
End Function

' --- 오버플로우/에러 없는 32비트 16진수 파서 ("0x80246000", "80246000", "&H80246000") ---
Public Function Debug_ParseHex32(ByVal text As String, ByRef outVal As Long) As Boolean
    Dim s As String, i As Long, ch As String, d As Long, acc As Long
    s = UCase$(Trim$(text))
    If left$(s, 2) = "0X" Or left$(s, 2) = "&H" Then s = Mid$(s, 3)
    If Len(s) = 0 Or Len(s) > 8 Then Exit Function

    acc = 0&
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch >= "0" And ch <= "9" Then
            d = Asc(ch) - 48&
        ElseIf ch >= "A" And ch <= "F" Then
            d = Asc(ch) - 55&
        Else
            Exit Function
        End If
        acc = SHL32(acc, 4&) Or d
    Next i

    outVal = acc
    Debug_ParseHex32 = True
End Function

' --- MMIO 부작용 없는 디버거 전용 메모리 읽기 ---
Public Function Debug_PeekU8(ByVal vaddr As Long, ByRef valid As Boolean) As Byte
    Dim phys As Long, romOff As Long
    valid = True
    phys = VirtToPhys(vaddr)

    If phys >= 0 And phys < RDRAM_ALLOC_SIZE Then
        Debug_PeekU8 = g_RDRAM(phys)
    ElseIf phys >= &H10000000 And phys < &H1FC00000 Then
        romOff = phys - &H10000000
        If romOff >= 0 And romOff < g_RomInfo.RomSize Then
            Debug_PeekU8 = g_ROM(romOff)
        Else
            valid = False
        End If
    ElseIf phys >= &H8000000 And phys < &H8008000 Then
        Debug_PeekU8 = g_SRAM(phys And &H7FFF&)
    ElseIf phys >= &H4000000 And phys < &H4001000 Then
        Debug_PeekU8 = g_SP_DMEM(phys And &HFFF&)
    ElseIf phys >= &H4001000 And phys < &H4002000 Then
        Debug_PeekU8 = g_SP_IMEM(phys And &HFFF&)
    ElseIf phys >= &H1FC007C0 And phys < &H1FC00800 Then
        Debug_PeekU8 = g_PIF_RAM(phys - &H1FC007C0)
    ElseIf phys >= &H1FC00000 And phys < &H1FC007C0 Then
        Debug_PeekU8 = g_PIF_ROM(phys - &H1FC00000)
    Else
        valid = False
    End If
End Function

Public Function Debug_Peek32(ByVal vaddr As Long, ByRef valid As Boolean) As Long
    Dim aligned As Long
    Dim b0 As Long, b1 As Long, b2 As Long, b3 As Long
    Dim v0 As Boolean, v1 As Boolean, v2 As Boolean, v3 As Boolean

    aligned = vaddr And &HFFFFFFFC
    b0 = Debug_PeekU8(aligned, v0)
    b1 = Debug_PeekU8(AddU32(aligned, 1&), v1)
    b2 = Debug_PeekU8(AddU32(aligned, 2&), v2)
    b3 = Debug_PeekU8(AddU32(aligned, 3&), v3)
    valid = v0 And v1 And v2 And v3
    If Not valid Then Exit Function

    If (b0 And &H80&) <> 0 Then
        Debug_Peek32 = (((b0 And &H7F&) * &H1000000) Or &H80000000) Or (b1 * &H10000) Or (b2 * &H100&) Or b3
    Else
        Debug_Peek32 = (b0 * &H1000000) Or (b1 * &H10000) Or (b2 * &H100&) Or b3
    End If
End Function

' --- 안전한 FPU Single / Double 문자열 변환 (NaN/Inf 크래시 방지) ---
Public Function Debug_FormatSingle(ByVal reg As Long) As String
    Dim bits As Long
    bits = g_FPR_Lo(reg)
    If (bits And &H7F800000) = &H7F800000 Then
        If (bits And &H7FFFFF) <> 0 Then
            Debug_FormatSingle = "NaN"
        ElseIf bits < 0 Then
            Debug_FormatSingle = "-Inf"
        Else
            Debug_FormatSingle = "+Inf"
        End If
    Else
        Debug_FormatSingle = format$(FPU_ReadS(reg), "0.####")
    End If
End Function

Public Function Debug_FormatDouble(ByVal reg As Long) As String
    Dim hi As Long, lo As Long
    FPU_ReadL reg, hi, lo
    If (hi And &H7FF00000) = &H7FF00000 Then
        If ((hi And &HFFFFF) <> 0) Or (lo <> 0) Then
            Debug_FormatDouble = "NaN"
        ElseIf hi < 0 Then
            Debug_FormatDouble = "-Inf"
        Else
            Debug_FormatDouble = "+Inf"
        End If
    Else
        Debug_FormatDouble = format$(FPU_ReadD(reg), "0.####")
    End If
End Function

Private Function FmtSImm(ByVal sImm As Long) As String
    If sImm < 0 Then
        FmtSImm = "-0x" & Hex$(-sImm)
    Else
        FmtSImm = "0x" & Hex$(sImm)
    End If
End Function

Private Function FmtBranchTarget(ByVal pc As Long, ByVal sImm As Long) As String
    FmtBranchTarget = Hex32(AddU32(AddU32(pc, 4&), sImm * 4&))
End Function

' =============================================================================
' VR4300 MIPS III 단일 명령어 역어셈블러
' =============================================================================
Public Function DisasmMIPS(ByVal pc As Long, ByVal inst As Long) As String
    Dim op As Long, rs As Long, rt As Long, rd As Long, sa As Long, fn As Long
    Dim imm16 As Long, sImm As Long, jTarget As Long
    Dim rSName As String, rTName As String, rDName As String

    InitDisasmNames
    If inst = 0& Then
        DisasmMIPS = "NOP"
        Exit Function
    End If

    If inst < 0 Then
        op = ((inst And &H7FFFFFFF) \ &H4000000) Or &H20&
    Else
        op = inst \ &H4000000
    End If
    rs = (inst And &H3E00000) \ &H200000
    rt = (inst And &H1F0000) \ &H10000
    rd = (inst And &HF800&) \ &H800&
    sa = (inst And &H7C0&) \ &H40&
    fn = inst And &H3F&
    imm16 = inst And &HFFFF&
    If imm16 >= 32768 Then sImm = imm16 - 65536 Else sImm = imm16

    rSName = m_GprNames(rs)
    rTName = m_GprNames(rt)
    rDName = m_GprNames(rd)

    Select Case op
        Case 0:  DisasmMIPS = DisasmSpecial(rs, rt, rd, sa, fn)
        Case 1:  DisasmMIPS = DisasmRegImm(pc, rs, rt, sImm)
        Case 2
            jTarget = (AddU32(pc, 4&) And &HF0000000) Or ((inst And &H3FFFFFF) * 4&)
            DisasmMIPS = "J       " & Hex32(jTarget)
        Case 3
            jTarget = (AddU32(pc, 4&) And &HF0000000) Or ((inst And &H3FFFFFF) * 4&)
            DisasmMIPS = "JAL     " & Hex32(jTarget)
        Case 4:  DisasmMIPS = "BEQ     " & rSName & ", " & rTName & ", " & FmtBranchTarget(pc, sImm)
        Case 5:  DisasmMIPS = "BNE     " & rSName & ", " & rTName & ", " & FmtBranchTarget(pc, sImm)
        Case 6:  DisasmMIPS = "BLEZ    " & rSName & ", " & FmtBranchTarget(pc, sImm)
        Case 7:  DisasmMIPS = "BGTZ    " & rSName & ", " & FmtBranchTarget(pc, sImm)
        Case 8:  DisasmMIPS = "ADDI    " & rTName & ", " & rSName & ", " & FmtSImm(sImm)
        Case 9:  DisasmMIPS = "ADDIU   " & rTName & ", " & rSName & ", " & FmtSImm(sImm)
        Case 10: DisasmMIPS = "SLTI    " & rTName & ", " & rSName & ", " & FmtSImm(sImm)
        Case 11: DisasmMIPS = "SLTIU   " & rTName & ", " & rSName & ", " & FmtSImm(sImm)
        Case 12: DisasmMIPS = "ANDI    " & rTName & ", " & rSName & ", 0x" & Hex16(imm16)
        Case 13: DisasmMIPS = "ORI     " & rTName & ", " & rSName & ", 0x" & Hex16(imm16)
        Case 14: DisasmMIPS = "XORI    " & rTName & ", " & rSName & ", 0x" & Hex16(imm16)
        Case 15: DisasmMIPS = "LUI     " & rTName & ", 0x" & Hex16(imm16)
        Case 16: DisasmMIPS = DisasmCOP0(rs, rt, rd, fn)
        Case 17: DisasmMIPS = DisasmCOP1(pc, rs, rt, rd, sa, fn, sImm)
        Case 20: DisasmMIPS = "BEQL    " & rSName & ", " & rTName & ", " & FmtBranchTarget(pc, sImm)
        Case 21: DisasmMIPS = "BNEL    " & rSName & ", " & rTName & ", " & FmtBranchTarget(pc, sImm)
        Case 22: DisasmMIPS = "BLEZL   " & rSName & ", " & FmtBranchTarget(pc, sImm)
        Case 23: DisasmMIPS = "BGTZL   " & rSName & ", " & FmtBranchTarget(pc, sImm)
        Case 24: DisasmMIPS = "DADDI   " & rTName & ", " & rSName & ", " & FmtSImm(sImm)
        Case 25: DisasmMIPS = "DADDIU  " & rTName & ", " & rSName & ", " & FmtSImm(sImm)
        Case 26: DisasmMIPS = "LDL     " & rTName & ", " & FmtSImm(sImm) & "(" & rSName & ")"
        Case 27: DisasmMIPS = "LDR     " & rTName & ", " & FmtSImm(sImm) & "(" & rSName & ")"
        Case 32: DisasmMIPS = "LB      " & rTName & ", " & FmtSImm(sImm) & "(" & rSName & ")"
        Case 33: DisasmMIPS = "LH      " & rTName & ", " & FmtSImm(sImm) & "(" & rSName & ")"
        Case 34: DisasmMIPS = "LWL     " & rTName & ", " & FmtSImm(sImm) & "(" & rSName & ")"
        Case 35: DisasmMIPS = "LW      " & rTName & ", " & FmtSImm(sImm) & "(" & rSName & ")"
        Case 36: DisasmMIPS = "LBU     " & rTName & ", " & FmtSImm(sImm) & "(" & rSName & ")"
        Case 37: DisasmMIPS = "LHU     " & rTName & ", " & FmtSImm(sImm) & "(" & rSName & ")"
        Case 38: DisasmMIPS = "LWR     " & rTName & ", " & FmtSImm(sImm) & "(" & rSName & ")"
        Case 39: DisasmMIPS = "LWU     " & rTName & ", " & FmtSImm(sImm) & "(" & rSName & ")"
        Case 40: DisasmMIPS = "SB      " & rTName & ", " & FmtSImm(sImm) & "(" & rSName & ")"
        Case 41: DisasmMIPS = "SH      " & rTName & ", " & FmtSImm(sImm) & "(" & rSName & ")"
        Case 42: DisasmMIPS = "SWL     " & rTName & ", " & FmtSImm(sImm) & "(" & rSName & ")"
        Case 43: DisasmMIPS = "SW      " & rTName & ", " & FmtSImm(sImm) & "(" & rSName & ")"
        Case 44: DisasmMIPS = "SDL     " & rTName & ", " & FmtSImm(sImm) & "(" & rSName & ")"
        Case 45: DisasmMIPS = "SDR     " & rTName & ", " & FmtSImm(sImm) & "(" & rSName & ")"
        Case 46: DisasmMIPS = "SWR     " & rTName & ", " & FmtSImm(sImm) & "(" & rSName & ")"
        Case 47: DisasmMIPS = "CACHE   0x" & Hex8(rt) & ", " & FmtSImm(sImm) & "(" & rSName & ")"
        Case 48: DisasmMIPS = "LL      " & rTName & ", " & FmtSImm(sImm) & "(" & rSName & ")"
        Case 49: DisasmMIPS = "LWC1    $f" & CStr(rt) & ", " & FmtSImm(sImm) & "(" & rSName & ")"
        Case 52: DisasmMIPS = "LLD     " & rTName & ", " & FmtSImm(sImm) & "(" & rSName & ")"
        Case 53: DisasmMIPS = "LDC1    $f" & CStr(rt) & ", " & FmtSImm(sImm) & "(" & rSName & ")"
        Case 55: DisasmMIPS = "LD      " & rTName & ", " & FmtSImm(sImm) & "(" & rSName & ")"
        Case 56: DisasmMIPS = "SC      " & rTName & ", " & FmtSImm(sImm) & "(" & rSName & ")"
        Case 57: DisasmMIPS = "SWC1    $f" & CStr(rt) & ", " & FmtSImm(sImm) & "(" & rSName & ")"
        Case 60: DisasmMIPS = "SCD     " & rTName & ", " & FmtSImm(sImm) & "(" & rSName & ")"
        Case 61: DisasmMIPS = "SDC1    $f" & CStr(rt) & ", " & FmtSImm(sImm) & "(" & rSName & ")"
        Case 63: DisasmMIPS = "SD      " & rTName & ", " & FmtSImm(sImm) & "(" & rSName & ")"
        Case Else: DisasmMIPS = "???     op=" & CStr(op) & " (" & Hex32(inst) & ")"
    End Select
End Function

Private Function DisasmSpecial(ByVal rs As Long, ByVal rt As Long, ByVal rd As Long, _
                               ByVal sa As Long, ByVal fn As Long) As String
    Dim s As String, t As String, d As String
    s = m_GprNames(rs): t = m_GprNames(rt): d = m_GprNames(rd)

    Select Case fn
        Case 0:  DisasmSpecial = "SLL     " & d & ", " & t & ", " & CStr(sa)
        Case 2:  DisasmSpecial = "SRL     " & d & ", " & t & ", " & CStr(sa)
        Case 3:  DisasmSpecial = "SRA     " & d & ", " & t & ", " & CStr(sa)
        Case 4:  DisasmSpecial = "SLLV    " & d & ", " & t & ", " & s
        Case 6:  DisasmSpecial = "SRLV    " & d & ", " & t & ", " & s
        Case 7:  DisasmSpecial = "SRAV    " & d & ", " & t & ", " & s
        Case 8:  DisasmSpecial = "JR      " & s
        Case 9:  DisasmSpecial = "JALR    " & d & ", " & s
        Case 12: DisasmSpecial = "SYSCALL"
        Case 13: DisasmSpecial = "BREAK"
        Case 15: DisasmSpecial = "SYNC"
        Case 16: DisasmSpecial = "MFHI    " & d
        Case 17: DisasmSpecial = "MTHI    " & s
        Case 18: DisasmSpecial = "MFLO    " & d
        Case 19: DisasmSpecial = "MTLO    " & s
        Case 20: DisasmSpecial = "DSLLV   " & d & ", " & t & ", " & s
        Case 22: DisasmSpecial = "DSRLV   " & d & ", " & t & ", " & s
        Case 23: DisasmSpecial = "DSRAV   " & d & ", " & t & ", " & s
        Case 24: DisasmSpecial = "MULT    " & s & ", " & t
        Case 25: DisasmSpecial = "MULTU   " & s & ", " & t
        Case 26: DisasmSpecial = "DIV     " & s & ", " & t
        Case 27: DisasmSpecial = "DIVU    " & s & ", " & t
        Case 28: DisasmSpecial = "DMULT   " & s & ", " & t
        Case 29: DisasmSpecial = "DMULTU  " & s & ", " & t
        Case 30: DisasmSpecial = "DDIV    " & s & ", " & t
        Case 31: DisasmSpecial = "DDIVU   " & s & ", " & t
        Case 32: DisasmSpecial = "ADD     " & d & ", " & s & ", " & t
        Case 33: DisasmSpecial = "ADDU    " & d & ", " & s & ", " & t
        Case 34: DisasmSpecial = "SUB     " & d & ", " & s & ", " & t
        Case 35: DisasmSpecial = "SUBU    " & d & ", " & s & ", " & t
        Case 36: DisasmSpecial = "AND     " & d & ", " & s & ", " & t
        Case 37: DisasmSpecial = "OR      " & d & ", " & s & ", " & t
        Case 38: DisasmSpecial = "XOR     " & d & ", " & s & ", " & t
        Case 39: DisasmSpecial = "NOR     " & d & ", " & s & ", " & t
        Case 42: DisasmSpecial = "SLT     " & d & ", " & s & ", " & t
        Case 43: DisasmSpecial = "SLTU    " & d & ", " & s & ", " & t
        Case 44: DisasmSpecial = "DADD    " & d & ", " & s & ", " & t
        Case 45: DisasmSpecial = "DADDU   " & d & ", " & s & ", " & t
        Case 46: DisasmSpecial = "DSUB    " & d & ", " & s & ", " & t
        Case 47: DisasmSpecial = "DSUBU   " & d & ", " & s & ", " & t
        Case 56: DisasmSpecial = "DSLL    " & d & ", " & t & ", " & CStr(sa)
        Case 58: DisasmSpecial = "DSRL    " & d & ", " & t & ", " & CStr(sa)
        Case 59: DisasmSpecial = "DSRA    " & d & ", " & t & ", " & CStr(sa)
        Case 60: DisasmSpecial = "DSLL32  " & d & ", " & t & ", " & CStr(sa)
        Case 62: DisasmSpecial = "DSRL32  " & d & ", " & t & ", " & CStr(sa)
        Case 63: DisasmSpecial = "DSRA32  " & d & ", " & t & ", " & CStr(sa)
        Case Else: DisasmSpecial = "SPEC?   fn=" & CStr(fn)
    End Select
End Function

Private Function DisasmRegImm(ByVal pc As Long, ByVal rs As Long, ByVal rt As Long, ByVal sImm As Long) As String
    Dim s As String, tgt As String
    s = m_GprNames(rs)
    tgt = FmtBranchTarget(pc, sImm)
    Select Case rt
        Case 0:  DisasmRegImm = "BLTZ    " & s & ", " & tgt
        Case 1:  DisasmRegImm = "BGEZ    " & s & ", " & tgt
        Case 2:  DisasmRegImm = "BLTZL   " & s & ", " & tgt
        Case 3:  DisasmRegImm = "BGEZL   " & s & ", " & tgt
        Case 16: DisasmRegImm = "BLTZAL  " & s & ", " & tgt
        Case 17: DisasmRegImm = "BGEZAL  " & s & ", " & tgt
        Case 18: DisasmRegImm = "BLTZALL " & s & ", " & tgt
        Case 19: DisasmRegImm = "BGEZALL " & s & ", " & tgt
        Case Else: DisasmRegImm = "REGIMM? rt=" & CStr(rt)
    End Select
End Function

Private Function DisasmCOP0(ByVal rs As Long, ByVal rt As Long, ByVal rd As Long, ByVal fn As Long) As String
    Select Case rs
        Case 0: DisasmCOP0 = "MFC0    " & m_GprNames(rt) & ", " & m_Cp0Names(rd)
        Case 1: DisasmCOP0 = "DMFC0   " & m_GprNames(rt) & ", " & m_Cp0Names(rd)
        Case 4: DisasmCOP0 = "MTC0    " & m_GprNames(rt) & ", " & m_Cp0Names(rd)
        Case 5: DisasmCOP0 = "DMTC0   " & m_GprNames(rt) & ", " & m_Cp0Names(rd)
        Case 16
            Select Case fn
                Case 1:  DisasmCOP0 = "TLBR"
                Case 2:  DisasmCOP0 = "TLBWI"
                Case 6:  DisasmCOP0 = "TLBWR"
                Case 8:  DisasmCOP0 = "TLBP"
                Case 24: DisasmCOP0 = "ERET"
                Case Else: DisasmCOP0 = "COP0?   fn=" & CStr(fn)
            End Select
        Case Else: DisasmCOP0 = "COP0?   rs=" & CStr(rs)
    End Select
End Function

Private Function DisasmCOP1(ByVal pc As Long, ByVal fmt As Long, ByVal ft As Long, _
                            ByVal fs As Long, ByVal fd As Long, ByVal fn As Long, ByVal sImm As Long) As String
    Dim sfx As String, fDName As String, fSName As String, fTName As String
    fDName = "$f" & CStr(fd): fSName = "$f" & CStr(fs): fTName = "$f" & CStr(ft)

    Select Case fmt
        Case 0: DisasmCOP1 = "MFC1    " & m_GprNames(ft) & ", " & fSName
        Case 1: DisasmCOP1 = "DMFC1   " & m_GprNames(ft) & ", " & fSName
        Case 2: DisasmCOP1 = "CFC1    " & m_GprNames(ft) & ", FCR" & CStr(fs)
        Case 4: DisasmCOP1 = "MTC1    " & m_GprNames(ft) & ", " & fSName
        Case 5: DisasmCOP1 = "DMTC1   " & m_GprNames(ft) & ", " & fSName
        Case 6: DisasmCOP1 = "CTC1    " & m_GprNames(ft) & ", FCR" & CStr(fs)
        Case 8
            Select Case (ft And 3&)
                Case 0: DisasmCOP1 = "BC1F    " & FmtBranchTarget(pc, sImm)
                Case 1: DisasmCOP1 = "BC1T    " & FmtBranchTarget(pc, sImm)
                Case 2: DisasmCOP1 = "BC1FL   " & FmtBranchTarget(pc, sImm)
                Case 3: DisasmCOP1 = "BC1TL   " & FmtBranchTarget(pc, sImm)
            End Select
        Case 16, 17, 20, 21
            Select Case fmt
                Case 16: sfx = ".S"
                Case 17: sfx = ".D"
                Case 20: sfx = ".W"
                Case 21: sfx = ".L"
            End Select
            Select Case fn
                Case 0:  DisasmCOP1 = "ADD" & sfx & "   " & fDName & ", " & fSName & ", " & fTName
                Case 1:  DisasmCOP1 = "SUB" & sfx & "   " & fDName & ", " & fSName & ", " & fTName
                Case 2:  DisasmCOP1 = "MUL" & sfx & "   " & fDName & ", " & fSName & ", " & fTName
                Case 3:  DisasmCOP1 = "DIV" & sfx & "   " & fDName & ", " & fSName & ", " & fTName
                Case 4:  DisasmCOP1 = "SQRT" & sfx & "  " & fDName & ", " & fSName
                Case 5:  DisasmCOP1 = "ABS" & sfx & "   " & fDName & ", " & fSName
                Case 6:  DisasmCOP1 = "MOV" & sfx & "   " & fDName & ", " & fSName
                Case 7:  DisasmCOP1 = "NEG" & sfx & "   " & fDName & ", " & fSName
                Case 8:  DisasmCOP1 = "ROUND.L" & sfx & " " & fDName & ", " & fSName
                Case 9:  DisasmCOP1 = "TRUNC.L" & sfx & " " & fDName & ", " & fSName
                Case 10: DisasmCOP1 = "CEIL.L" & sfx & "  " & fDName & ", " & fSName
                Case 11: DisasmCOP1 = "FLOOR.L" & sfx & " " & fDName & ", " & fSName
                Case 12: DisasmCOP1 = "ROUND.W" & sfx & " " & fDName & ", " & fSName
                Case 13: DisasmCOP1 = "TRUNC.W" & sfx & " " & fDName & ", " & fSName
                Case 14: DisasmCOP1 = "CEIL.W" & sfx & "  " & fDName & ", " & fSName
                Case 15: DisasmCOP1 = "FLOOR.W" & sfx & " " & fDName & ", " & fSName
                Case 32: DisasmCOP1 = "CVT.S" & sfx & " " & fDName & ", " & fSName
                Case 33: DisasmCOP1 = "CVT.D" & sfx & " " & fDName & ", " & fSName
                Case 36: DisasmCOP1 = "CVT.W" & sfx & " " & fDName & ", " & fSName
                Case 37: DisasmCOP1 = "CVT.L" & sfx & " " & fDName & ", " & fSName
                Case 48 To 63
                    DisasmCOP1 = "C." & Hex8(fn And &HF&) & sfx & " " & fSName & ", " & fTName
                Case Else
                    DisasmCOP1 = "FPU" & sfx & "? fn=" & CStr(fn)
            End Select
        Case Else
            DisasmCOP1 = "COP1?   fmt=" & CStr(fmt)
    End Select
End Function

