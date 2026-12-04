Attribute VB_Name = "modCPU"
Option Explicit

' --- VR4300 레지스터 파일 ---
Public g_GPR_Hi(0 To 31) As Long
Public g_GPR_Lo(0 To 31) As Long
Public g_HI_Hi As Long, g_HI_Lo As Long
Public g_LO_Hi As Long, g_LO_Lo As Long
Public g_CP0(0 To 31) As Long

Public g_PC As Long
Public g_NextPC As Long
Public g_NextDelaySlot As Boolean
Public g_LLBit As Long

' --- TLB 32엔트리 (libultra osUnmapTLBAll / TLB 명령 대응) ---
Public Type TLBEntry
    PageMask As Long
    EntryHi As Long
    EntryLo0 As Long
    EntryLo1 As Long
End Type
Public g_TLB(0 To 31) As TLBEntry

' --- 디버깅/통계 카운터 ---
Public g_TotalInsts As Double
Public g_ExceptionCount As Long
Public g_UnknownOpCount As Long

' --- CPU 초기화 (2단계 HLE 부트 레지스터 복사) ---
Public Sub CPU_Reset()
    Dim i As Long
    For i = 0 To 31
        g_GPR_Hi(i) = g_BootGPR_Hi(i)
        g_GPR_Lo(i) = g_BootGPR_Lo(i)
        g_CP0(i) = g_BootCP0(i)
        g_TLB(i).PageMask = 0
        g_TLB(i).EntryHi = 0
        g_TLB(i).EntryLo0 = 0
        g_TLB(i).EntryLo1 = 0
    Next i
    g_GPR_Hi(0) = 0: g_GPR_Lo(0) = 0
    g_HI_Hi = 0: g_HI_Lo = 0
    g_LO_Hi = 0: g_LO_Lo = 0

    g_PC = g_BootPC
    g_NextPC = AddU32(g_PC, 4&)
    g_NextDelaySlot = False
    g_LLBit = 0

    g_TotalInsts = 0#
    g_ExceptionCount = 0
    g_UnknownOpCount = 0

    FPU_Reset
End Sub

' --- 레지스터 쓰기 헬퍼 ($zero 쓰기 무시 + 32비트 자동 부호 확장) ---
Public Sub CPU_SetGPR32(ByVal reg As Long, ByVal val As Long)
    If reg = 0 Then Exit Sub
    g_GPR_Lo(reg) = val
    If val < 0 Then g_GPR_Hi(reg) = -1& Else g_GPR_Hi(reg) = 0&
End Sub

Public Sub CPU_SetGPR64(ByVal reg As Long, ByVal hi As Long, ByVal lo As Long)
    If reg = 0 Then Exit Sub
    g_GPR_Hi(reg) = hi
    g_GPR_Lo(reg) = lo
End Sub

' --- 공통 분기 헬퍼 (Normal / Likely) ---
Public Sub CPU_DoBranch(ByVal taken As Boolean, ByVal isLikely As Boolean, ByVal target As Long)
    If taken Then
        g_NextPC = target
        g_NextDelaySlot = True
    ElseIf isLikely Then
        ' Branch Likely 미분기 시 지연 슬롯 명령어 무효화(Nullify)
        g_PC = g_NextPC
        g_NextPC = AddU32(g_PC, 4&)
        g_NextDelaySlot = False
    Else
        g_NextDelaySlot = True
    End If
End Sub

' --- 예외 발생 (COP0 Status/Cause/EPC 갱신 및 예외 벡터 점프) ---
Public Sub CPU_RaiseException(ByVal excCode As Long, ByVal curPC As Long, _
                              ByVal inDelaySlot As Boolean, Optional ByVal copErr As Long = 0&)
    Dim vec As Long

    ' EXL 비트가 0일 때만 EPC 및 BD 갱신
    If (g_CP0(12) And &H2&) = 0 Then
        If inDelaySlot Then
            g_CP0(14) = SubU32(curPC, 4&)
            g_CP0(13) = g_CP0(13) Or &H80000000
        Else
            g_CP0(14) = curPC
            g_CP0(13) = g_CP0(13) And &H7FFFFFFF
        End If
    End If

    ' ExcCode(비트 2..6) 및 CE(비트 28..29) 기록
    g_CP0(13) = (g_CP0(13) And &HCF00FF83) Or SHL32(excCode And &H1F&, 2) Or SHL32(copErr And 3&, 28)
    ' Status.EXL = 1
    g_CP0(12) = g_CP0(12) Or &H2&

    ' BEV 비트(비트 22) 확인 후 예외 벡터 결정
    If (g_CP0(12) And &H400000) <> 0 Then
        vec = &HBFC00380
    Else
        vec = &H80000180
    End If

    g_PC = vec
    g_NextPC = AddU32(vec, 4&)
    g_NextDelaySlot = False
    g_ExceptionCount = g_ExceptionCount + 1
End Sub

' --- 인터럽트 상태 확인 (MI -> IP2, Count/Compare -> IP7) ---
Public Sub CPU_CheckInterrupts()
    ' MI 인터럽트 상태를 Cause.IP2 (비트 10)에 반영
    If MI_HasPendingInterrupt() Then
        g_CP0(13) = g_CP0(13) Or &H400&
    Else
        g_CP0(13) = g_CP0(13) And (Not &H400&)
    End If

    ' 지연 슬롯 내부에서는 1명령어 뒤로 안전하게 보류
    If g_NextDelaySlot Then Exit Sub

    ' IE=1(비트0), EXL=0(비트1), ERL=0(비트2) 확인
    If (g_CP0(12) And &H7&) <> 1& Then Exit Sub

    ' (Status.IM & Cause.IP) != 0 이면 인터럽트 예외(ExcCode = 0) 발생
    If (g_CP0(12) And g_CP0(13) And &HFF00&) <> 0 Then
        CPU_RaiseException 0&, g_PC, False
    End If
End Sub

' --- 1 명령어 실행 ---
Public Sub CPU_Step()
    Dim curPC As Long
    Dim curDelay As Boolean
    Dim inst As Long
    Dim phys As Long, b0 As Long, b1 As Long, b2 As Long, b3 As Long
    Dim op As Long, rs As Long, rt As Long, rd As Long, sa As Long, fn As Long
    Dim imm16 As Long, sImm As Long, addr As Long, target As Long
    Dim rHi As Long, rLo As Long, tmp As Long
    Dim cond As Boolean

    Dim oldCount As Long
    Dim cDiff As Double

    ' 1. 고속 인터럽트 체크 (Cause.IP2는 MI_UpdatePending이 상시 최신 유지)
    If (g_CP0(12) And &H7&) = 1& Then
        If Not g_NextDelaySlot Then
            If (g_CP0(12) And g_CP0(13) And &HFF00&) <> 0 Then
                CPU_RaiseException 0&, g_PC, False
            End If
        End If
    End If

    ' 2. 인라인 KSEG0 RDRAM 명령어 인출 (함수 호출 3회 제거)
    curPC = g_PC
    
    'Static gdDumped As Boolean
    'If curPC = &H8019B9E8 And Not gdDumped Then
     '   gdDumped = True
    '    DumpGoddardExit
    'End If
    
    curDelay = g_NextDelaySlot
    If curPC < 0 Then
        phys = curPC And &H1FFFFFFF
        If phys < RDRAM_ALLOC_SIZE - 3 Then
            b0 = g_RDRAM(phys)
            b1 = g_RDRAM(phys + 1)
            b2 = g_RDRAM(phys + 2)
            b3 = g_RDRAM(phys + 3)
            If (b0 And &H80&) <> 0 Then
                inst = (((b0 And &H7F&) * &H1000000) Or &H80000000) Or (b1 * &H10000) Or (b2 * &H100&) Or b3
            Else
                inst = (b0 * &H1000000) Or (b1 * &H10000) Or (b2 * &H100&) Or b3
            End If
        Else
            inst = MemRead32(curPC)
        End If
    Else
        inst = MemRead32(curPC)
    End If

    ' 3. 인라인 PC 증가 및 COP0 Count 속도 보정 (+6/명령어, Compare 건너뜀 방지)
    g_PC = g_NextPC
    If g_NextPC < &H7FFFFFFC Then
        g_NextPC = g_NextPC + 4&
    Else
        g_NextPC = AddU32(g_NextPC, 4&)
    End If
    g_NextDelaySlot = False

    oldCount = g_CP0(9)
    If oldCount < &H7FFFFFF9 Then
        g_CP0(9) = oldCount + 6&
    Else
        g_CP0(9) = AddU32(oldCount, 6&)
    End If

    ' Compare와 상위 28비트가 일치할 때만 정밀 랩어라운드 비교 (성능 저하 0%)
    If ((g_CP0(11) Xor oldCount) And &HFFFFFFF0) = 0 Or _
       ((g_CP0(11) Xor g_CP0(9)) And &HFFFFFFF0) = 0 Then
        cDiff = U32ToDbl(g_CP0(11)) - U32ToDbl(oldCount)
        If cDiff < 0# Then cDiff = cDiff + TWO_POW_32
        If cDiff > 0# And cDiff <= 6# Then
            g_CP0(13) = g_CP0(13) Or &H8000&
        End If
    End If
    
    ' NOP 빠른 탈출
    If inst = 0& Then Exit Sub

    ' 4. 인라인 Opcode / RS / RT 추출 (SRL32 호출 3회 제거)
    If inst < 0 Then
        op = ((inst And &H7FFFFFFF) \ &H4000000) Or &H20&
    Else
        op = inst \ &H4000000
    End If
    rs = (inst And &H3E00000) \ &H200000
    rt = (inst And &H1F0000) \ &H10000
    imm16 = inst And &HFFFF&

    ' (이후 Select Case op 블록은 기존과 동일)
    Select Case op
        Case 0 ' SPECIAL
            rd = SRL32(inst, 11) And &H1F&
            sa = SRL32(inst, 6) And &H1F&
            fn = inst And &H3F&
            ExecSpecial rs, rt, rd, sa, fn, curPC, curDelay

        Case 1 ' REGIMM
            ExecRegImm rs, rt, imm16

        Case 2 ' J
            target = (g_PC And &HF0000000) Or SHL32(inst And &H3FFFFFF, 2)
            CPU_DoBranch True, False, target

        Case 3 ' JAL
            target = (g_PC And &HF0000000) Or SHL32(inst And &H3FFFFFF, 2)
            CPU_SetGPR32 31&, AddU32(g_PC, 4&)
            CPU_DoBranch True, False, target

        Case 4 ' BEQ
            cond = (g_GPR_Lo(rs) = g_GPR_Lo(rt) And g_GPR_Hi(rs) = g_GPR_Hi(rt))
            CPU_DoBranch cond, False, AddU32(g_PC, SHL32(SignExt16(imm16), 2))

        Case 5 ' BNE
            cond = (g_GPR_Lo(rs) <> g_GPR_Lo(rt) Or g_GPR_Hi(rs) <> g_GPR_Hi(rt))
            CPU_DoBranch cond, False, AddU32(g_PC, SHL32(SignExt16(imm16), 2))

        Case 6 ' BLEZ
            cond = (g_GPR_Hi(rs) < 0) Or (g_GPR_Hi(rs) = 0 And g_GPR_Lo(rs) = 0)
            CPU_DoBranch cond, False, AddU32(g_PC, SHL32(SignExt16(imm16), 2))

        Case 7 ' BGTZ
            cond = (g_GPR_Hi(rs) >= 0) And (g_GPR_Hi(rs) <> 0 Or g_GPR_Lo(rs) <> 0)
            CPU_DoBranch cond, False, AddU32(g_PC, SHL32(SignExt16(imm16), 2))

        Case 8, 9 ' ADDI, ADDIU
            CPU_SetGPR32 rt, AddU32(g_GPR_Lo(rs), SignExt16(imm16))

        Case 10 ' SLTI
            sImm = SignExt16(imm16)
            rHi = IIf(sImm < 0, -1&, 0&)
            CPU_SetGPR32 rt, IIf(CmpS64LT(g_GPR_Hi(rs), g_GPR_Lo(rs), rHi, sImm), 1&, 0&)

        Case 11 ' SLTIU
            sImm = SignExt16(imm16)
            rHi = IIf(sImm < 0, -1&, 0&)
            CPU_SetGPR32 rt, IIf(CmpU64LT(g_GPR_Hi(rs), g_GPR_Lo(rs), rHi, sImm), 1&, 0&)

        Case 12 ' ANDI
            CPU_SetGPR64 rt, 0&, (g_GPR_Lo(rs) And imm16)

        Case 13 ' ORI
            CPU_SetGPR64 rt, g_GPR_Hi(rs), (g_GPR_Lo(rs) Or imm16)

        Case 14 ' XORI
            CPU_SetGPR64 rt, g_GPR_Hi(rs), (g_GPR_Lo(rs) Xor imm16)

        Case 15 ' LUI
            CPU_SetGPR32 rt, SHL32(imm16, 16)

        Case 16 ' COP0
            ExecCOP0 inst, rs, rt

        Case 17 ' COP1 (FPU)
            If (g_CP0(12) And &H20000000) = 0 Then
                CPU_RaiseException 11&, curPC, curDelay, 1&
            Else
                COP1_Execute inst
            End If

        Case 20 ' BEQL
            cond = (g_GPR_Lo(rs) = g_GPR_Lo(rt) And g_GPR_Hi(rs) = g_GPR_Hi(rt))
            CPU_DoBranch cond, True, AddU32(g_PC, SHL32(SignExt16(imm16), 2))

        Case 21 ' BNEL
            cond = (g_GPR_Lo(rs) <> g_GPR_Lo(rt) Or g_GPR_Hi(rs) <> g_GPR_Hi(rt))
            CPU_DoBranch cond, True, AddU32(g_PC, SHL32(SignExt16(imm16), 2))

        Case 22 ' BLEZL
            cond = (g_GPR_Hi(rs) < 0) Or (g_GPR_Hi(rs) = 0 And g_GPR_Lo(rs) = 0)
            CPU_DoBranch cond, True, AddU32(g_PC, SHL32(SignExt16(imm16), 2))

        Case 23 ' BGTZL
            cond = (g_GPR_Hi(rs) >= 0) And (g_GPR_Hi(rs) <> 0 Or g_GPR_Lo(rs) <> 0)
            CPU_DoBranch cond, True, AddU32(g_PC, SHL32(SignExt16(imm16), 2))

        Case 24, 25 ' DADDI, DADDIU
            sImm = SignExt16(imm16)
            Add64 g_GPR_Hi(rs), g_GPR_Lo(rs), IIf(sImm < 0, -1&, 0&), sImm, rHi, rLo
            CPU_SetGPR64 rt, rHi, rLo

        Case 26 ' LDL
            ExecLDL rt, AddU32(g_GPR_Lo(rs), SignExt16(imm16))

        Case 27 ' LDR
            ExecLDR rt, AddU32(g_GPR_Lo(rs), SignExt16(imm16))

        Case 32 ' LB
            addr = AddU32(g_GPR_Lo(rs), SignExt16(imm16))
            CPU_SetGPR32 rt, SignExt8(MemReadU8(addr))

        Case 33 ' LH
            addr = AddU32(g_GPR_Lo(rs), SignExt16(imm16))
            CPU_SetGPR32 rt, SignExt16(MemReadU16(addr))

        Case 34 ' LWL (Big-Endian)
            ExecLWL rt, AddU32(g_GPR_Lo(rs), SignExt16(imm16))

        Case 35 ' LW
            addr = AddU32(g_GPR_Lo(rs), SignExt16(imm16))
            CPU_SetGPR32 rt, MemRead32(addr)

        Case 36 ' LBU
            addr = AddU32(g_GPR_Lo(rs), SignExt16(imm16))
            CPU_SetGPR64 rt, 0&, MemReadU8(addr)

        Case 37 ' LHU
            addr = AddU32(g_GPR_Lo(rs), SignExt16(imm16))
            CPU_SetGPR64 rt, 0&, MemReadU16(addr)

        Case 38 ' LWR (Big-Endian)
            ExecLWR rt, AddU32(g_GPR_Lo(rs), SignExt16(imm16))

        Case 39 ' LWU
            addr = AddU32(g_GPR_Lo(rs), SignExt16(imm16))
            CPU_SetGPR64 rt, 0&, MemRead32(addr)

        Case 40 ' SB
            MemWrite8 AddU32(g_GPR_Lo(rs), SignExt16(imm16)), g_GPR_Lo(rt)

        Case 41 ' SH
            MemWrite16 AddU32(g_GPR_Lo(rs), SignExt16(imm16)), g_GPR_Lo(rt)

        Case 42 ' SWL (Big-Endian)
            ExecSWL rt, AddU32(g_GPR_Lo(rs), SignExt16(imm16))

        Case 43 ' SW
            MemWrite32 AddU32(g_GPR_Lo(rs), SignExt16(imm16)), g_GPR_Lo(rt)

        Case 44 ' SDL
            ExecSDL rt, AddU32(g_GPR_Lo(rs), SignExt16(imm16))

        Case 45 ' SDR
            ExecSDR rt, AddU32(g_GPR_Lo(rs), SignExt16(imm16))

        Case 46 ' SWR (Big-Endian)
            ExecSWR rt, AddU32(g_GPR_Lo(rs), SignExt16(imm16))

        Case 47 ' CACHE (인터프리터에서는 캐시 코히어런시 자동 유지 -> NOP)

        Case 48 ' LL
            addr = AddU32(g_GPR_Lo(rs), SignExt16(imm16))
            CPU_SetGPR32 rt, MemRead32(addr)
            g_CP0(17) = SRL32(VirtToPhys(addr), 4)
            g_LLBit = 1

        Case 49 ' LWC1
            If (g_CP0(12) And &H20000000) = 0 Then
                CPU_RaiseException 11&, curPC, curDelay, 1&
            Else
                FPU_LWC1 rt, AddU32(g_GPR_Lo(rs), SignExt16(imm16))
            End If

        Case 52 ' LLD
            addr = AddU32(g_GPR_Lo(rs), SignExt16(imm16))
            MemRead64 addr, rHi, rLo
            CPU_SetGPR64 rt, rHi, rLo
            g_CP0(17) = SRL32(VirtToPhys(addr), 4)
            g_LLBit = 1

        Case 53 ' LDC1
            If (g_CP0(12) And &H20000000) = 0 Then
                CPU_RaiseException 11&, curPC, curDelay, 1&
            Else
                FPU_LDC1 rt, AddU32(g_GPR_Lo(rs), SignExt16(imm16))
            End If

        Case 55 ' LD
            addr = AddU32(g_GPR_Lo(rs), SignExt16(imm16))
            MemRead64 addr, rHi, rLo
            CPU_SetGPR64 rt, rHi, rLo

        Case 56 ' SC
            addr = AddU32(g_GPR_Lo(rs), SignExt16(imm16))
            If g_LLBit = 1 Then
                MemWrite32 addr, g_GPR_Lo(rt)
                CPU_SetGPR32 rt, 1&
            Else
                CPU_SetGPR32 rt, 0&
            End If
            g_LLBit = 0

        Case 57 ' SWC1
            If (g_CP0(12) And &H20000000) = 0 Then
                CPU_RaiseException 11&, curPC, curDelay, 1&
            Else
                FPU_SWC1 rt, AddU32(g_GPR_Lo(rs), SignExt16(imm16))
            End If

        Case 60 ' SCD
            addr = AddU32(g_GPR_Lo(rs), SignExt16(imm16))
            If g_LLBit = 1 Then
                MemWrite64 addr, g_GPR_Hi(rt), g_GPR_Lo(rt)
                CPU_SetGPR32 rt, 1&
            Else
                CPU_SetGPR32 rt, 0&
            End If
            g_LLBit = 0

        Case 61 ' SDC1
            If (g_CP0(12) And &H20000000) = 0 Then
                CPU_RaiseException 11&, curPC, curDelay, 1&
            Else
                FPU_SDC1 rt, AddU32(g_GPR_Lo(rs), SignExt16(imm16))
            End If

        Case 63 ' SD
            addr = AddU32(g_GPR_Lo(rs), SignExt16(imm16))
            MemWrite64 addr, g_GPR_Hi(rt), g_GPR_Lo(rt)

        Case Else
            g_UnknownOpCount = g_UnknownOpCount + 1
            If g_UnknownOpCount <= 10 Then
                Debug.Print "Unknown Op at " & Hex32(curPC) & " : " & Hex32(inst)
            End If
    End Select
End Sub

' --- SPECIAL (opcode = 0) ---
Private Sub ExecSpecial(ByVal rs As Long, ByVal rt As Long, ByVal rd As Long, _
                        ByVal sa As Long, ByVal fn As Long, _
                        ByVal curPC As Long, ByVal curDelay As Boolean)
    Dim rHi As Long, rLo As Long, qHi As Long, qLo As Long
    Dim a As Long, b As Long, target As Long
    Dim da As Double, db As Double, dq As Double, dr As Double

    Select Case fn
        Case 0 ' SLL
            CPU_SetGPR32 rd, SHL32(g_GPR_Lo(rt), sa)
        Case 2 ' SRL
            CPU_SetGPR32 rd, SRL32(g_GPR_Lo(rt), sa)
        Case 3 ' SRA
            CPU_SetGPR32 rd, SRA32(g_GPR_Lo(rt), sa)
        Case 4 ' SLLV
            CPU_SetGPR32 rd, SHL32(g_GPR_Lo(rt), g_GPR_Lo(rs) And 31&)
        Case 6 ' SRLV
            CPU_SetGPR32 rd, SRL32(g_GPR_Lo(rt), g_GPR_Lo(rs) And 31&)
        Case 7 ' SRAV
            CPU_SetGPR32 rd, SRA32(g_GPR_Lo(rt), g_GPR_Lo(rs) And 31&)

        Case 8 ' JR
            CPU_DoBranch True, False, g_GPR_Lo(rs)
        Case 9 ' JALR
            target = g_GPR_Lo(rs)
            CPU_SetGPR32 rd, AddU32(g_PC, 4&)
            CPU_DoBranch True, False, target

        Case 12 ' SYSCALL
            CPU_RaiseException 8&, curPC, curDelay
        Case 13 ' BREAK
            CPU_RaiseException 9&, curPC, curDelay
        Case 15 ' SYNC (NOP)

        Case 16 ' MFHI
            CPU_SetGPR64 rd, g_HI_Hi, g_HI_Lo
        Case 17 ' MTHI
            g_HI_Hi = g_GPR_Hi(rs): g_HI_Lo = g_GPR_Lo(rs)
        Case 18 ' MFLO
            CPU_SetGPR64 rd, g_LO_Hi, g_LO_Lo
        Case 19 ' MTLO
            g_LO_Hi = g_GPR_Hi(rs): g_LO_Lo = g_GPR_Lo(rs)

        Case 20 ' DSLLV
            SHL64 g_GPR_Hi(rt), g_GPR_Lo(rt), g_GPR_Lo(rs) And 63&, rHi, rLo
            CPU_SetGPR64 rd, rHi, rLo
        Case 22 ' DSRLV
            SRL64 g_GPR_Hi(rt), g_GPR_Lo(rt), g_GPR_Lo(rs) And 63&, rHi, rLo
            CPU_SetGPR64 rd, rHi, rLo
        Case 23 ' DSRAV
            SRA64 g_GPR_Hi(rt), g_GPR_Lo(rt), g_GPR_Lo(rs) And 63&, rHi, rLo
            CPU_SetGPR64 rd, rHi, rLo

        Case 24 ' MULT
            MulS32to64 g_GPR_Lo(rs), g_GPR_Lo(rt), rHi, rLo
            g_LO_Lo = rLo: g_LO_Hi = IIf(rLo < 0, -1&, 0&)
            g_HI_Lo = rHi: g_HI_Hi = IIf(rHi < 0, -1&, 0&)

        Case 25 ' MULTU
            MulU32to64 g_GPR_Lo(rs), g_GPR_Lo(rt), rHi, rLo
            g_LO_Lo = rLo: g_LO_Hi = IIf(rLo < 0, -1&, 0&)
            g_HI_Lo = rHi: g_HI_Hi = IIf(rHi < 0, -1&, 0&)

        Case 26 ' DIV
            a = g_GPR_Lo(rs): b = g_GPR_Lo(rt)
            If b <> 0 Then
                If a = &H80000000 And b = -1& Then
                    g_LO_Lo = &H80000000: g_LO_Hi = -1&
                    g_HI_Lo = 0&: g_HI_Hi = 0&
                Else
                    qLo = a \ b
                    rLo = a - (qLo * b)
                    g_LO_Lo = qLo: g_LO_Hi = IIf(qLo < 0, -1&, 0&)
                    g_HI_Lo = rLo: g_HI_Hi = IIf(rLo < 0, -1&, 0&)
                End If
            End If

        Case 27 ' DIVU
            a = g_GPR_Lo(rs): b = g_GPR_Lo(rt)
            If b <> 0 Then
                da = U32ToDbl(a): db = U32ToDbl(b)
                dq = Int(da / db)
                dr = da - dq * db
                qLo = DblToU32(dq)
                rLo = DblToU32(dr)
                g_LO_Lo = qLo: g_LO_Hi = IIf(qLo < 0, -1&, 0&)
                g_HI_Lo = rLo: g_HI_Hi = IIf(rLo < 0, -1&, 0&)
            End If

        Case 28 ' DMULT
            MulS64to128 g_GPR_Hi(rs), g_GPR_Lo(rs), g_GPR_Hi(rt), g_GPR_Lo(rt), g_HI_Hi, g_HI_Lo, g_LO_Hi, g_LO_Lo

        Case 29 ' DMULTU
            MulU64to128 g_GPR_Hi(rs), g_GPR_Lo(rs), g_GPR_Hi(rt), g_GPR_Lo(rt), g_HI_Hi, g_HI_Lo, g_LO_Hi, g_LO_Lo

        Case 30 ' DDIV
            DivS64 g_GPR_Hi(rs), g_GPR_Lo(rs), g_GPR_Hi(rt), g_GPR_Lo(rt), g_LO_Hi, g_LO_Lo, g_HI_Hi, g_HI_Lo

        Case 31 ' DDIVU
            DivU64 g_GPR_Hi(rs), g_GPR_Lo(rs), g_GPR_Hi(rt), g_GPR_Lo(rt), g_LO_Hi, g_LO_Lo, g_HI_Hi, g_HI_Lo

        Case 32, 33 ' ADD, ADDU
            CPU_SetGPR32 rd, AddU32(g_GPR_Lo(rs), g_GPR_Lo(rt))
        Case 34, 35 ' SUB, SUBU
            CPU_SetGPR32 rd, SubU32(g_GPR_Lo(rs), g_GPR_Lo(rt))
        Case 36 ' AND
            CPU_SetGPR64 rd, (g_GPR_Hi(rs) And g_GPR_Hi(rt)), (g_GPR_Lo(rs) And g_GPR_Lo(rt))
        Case 37 ' OR
            CPU_SetGPR64 rd, (g_GPR_Hi(rs) Or g_GPR_Hi(rt)), (g_GPR_Lo(rs) Or g_GPR_Lo(rt))
        Case 38 ' XOR
            CPU_SetGPR64 rd, (g_GPR_Hi(rs) Xor g_GPR_Hi(rt)), (g_GPR_Lo(rs) Xor g_GPR_Lo(rt))
        Case 39 ' NOR
            CPU_SetGPR64 rd, Not (g_GPR_Hi(rs) Or g_GPR_Hi(rt)), Not (g_GPR_Lo(rs) Or g_GPR_Lo(rt))
        Case 42 ' SLT
            CPU_SetGPR32 rd, IIf(CmpS64LT(g_GPR_Hi(rs), g_GPR_Lo(rs), g_GPR_Hi(rt), g_GPR_Lo(rt)), 1&, 0&)
        Case 43 ' SLTU
            CPU_SetGPR32 rd, IIf(CmpU64LT(g_GPR_Hi(rs), g_GPR_Lo(rs), g_GPR_Hi(rt), g_GPR_Lo(rt)), 1&, 0&)

        Case 44, 45 ' DADD, DADDU
            Add64 g_GPR_Hi(rs), g_GPR_Lo(rs), g_GPR_Hi(rt), g_GPR_Lo(rt), rHi, rLo
            CPU_SetGPR64 rd, rHi, rLo
        Case 46, 47 ' DSUB, DSUBU
            Sub64 g_GPR_Hi(rs), g_GPR_Lo(rs), g_GPR_Hi(rt), g_GPR_Lo(rt), rHi, rLo
            CPU_SetGPR64 rd, rHi, rLo

        Case 56 ' DSLL
            SHL64 g_GPR_Hi(rt), g_GPR_Lo(rt), sa, rHi, rLo
            CPU_SetGPR64 rd, rHi, rLo
        Case 58 ' DSRL
            SRL64 g_GPR_Hi(rt), g_GPR_Lo(rt), sa, rHi, rLo
            CPU_SetGPR64 rd, rHi, rLo
        Case 59 ' DSRA
            SRA64 g_GPR_Hi(rt), g_GPR_Lo(rt), sa, rHi, rLo
            CPU_SetGPR64 rd, rHi, rLo
        Case 60 ' DSLL32
            SHL64 g_GPR_Hi(rt), g_GPR_Lo(rt), sa + 32&, rHi, rLo
            CPU_SetGPR64 rd, rHi, rLo
        Case 62 ' DSRL32
            SRL64 g_GPR_Hi(rt), g_GPR_Lo(rt), sa + 32&, rHi, rLo
            CPU_SetGPR64 rd, rHi, rLo
        Case 63 ' DSRA32
            SRA64 g_GPR_Hi(rt), g_GPR_Lo(rt), sa + 32&, rHi, rLo
            CPU_SetGPR64 rd, rHi, rLo
    End Select
End Sub

' --- REGIMM (opcode = 1) ---
Private Sub ExecRegImm(ByVal rs As Long, ByVal rt As Long, ByVal imm16 As Long)
    Dim target As Long
    Dim isNeg As Boolean
    target = AddU32(g_PC, SHL32(SignExt16(imm16), 2))
    isNeg = (g_GPR_Hi(rs) < 0)

    Select Case rt
        Case 0: CPU_DoBranch isNeg, False, target         ' BLTZ
        Case 1: CPU_DoBranch Not isNeg, False, target     ' BGEZ
        Case 2: CPU_DoBranch isNeg, True, target          ' BLTZL
        Case 3: CPU_DoBranch Not isNeg, True, target      ' BGEZL
        Case 16 ' BLTZAL
            CPU_SetGPR32 31&, AddU32(g_PC, 4&)
            CPU_DoBranch isNeg, False, target
        Case 17 ' BGEZAL
            CPU_SetGPR32 31&, AddU32(g_PC, 4&)
            CPU_DoBranch Not isNeg, False, target
        Case 18 ' BLTZALL
            CPU_SetGPR32 31&, AddU32(g_PC, 4&)
            CPU_DoBranch isNeg, True, target
        Case 19 ' BGEZALL
            CPU_SetGPR32 31&, AddU32(g_PC, 4&)
            CPU_DoBranch Not isNeg, True, target
    End Select
End Sub

' --- COP0 (opcode = 16) ---
Private Sub ExecCOP0(ByVal inst As Long, ByVal rs As Long, ByVal rt As Long)
    Dim rd As Long, fn As Long, idx As Long
    rd = SRL32(inst, 11) And &H1F&
    fn = inst And &H3F&

    Select Case rs
        Case 0 ' MFC0
            If rd = 1 Then ' Random
                g_CP0(1) = g_CP0(1) - 1
                If g_CP0(1) < (g_CP0(6) And 31&) Then g_CP0(1) = 31&
            End If
            CPU_SetGPR32 rt, g_CP0(rd)

        Case 1 ' DMFC0
            CPU_SetGPR32 rt, g_CP0(rd)

        Case 4, 5 ' MTC0, DMTC0
            Select Case rd
                Case 1, 15 ' Random, PRId (읽기 전용)
                Case 11 ' Compare (쓰기 시 IP7 클리어)
                    g_CP0(11) = g_GPR_Lo(rt)
                    g_CP0(13) = g_CP0(13) And (Not &H8000&)
                Case 13 ' Cause (소프트웨어 인터럽트 IP0/IP1 비트만 쓰기 가능)
                    g_CP0(13) = (g_CP0(13) And (Not &H300&)) Or (g_GPR_Lo(rt) And &H300&)
                Case Else
                    g_CP0(rd) = g_GPR_Lo(rt)
            End Select

        Case 16 ' CO (TLB / ERET)
            Select Case fn
                Case 1 ' TLBR
                    idx = g_CP0(0) And 31&
                    g_CP0(5) = g_TLB(idx).PageMask
                    g_CP0(10) = g_TLB(idx).EntryHi
                    g_CP0(2) = g_TLB(idx).EntryLo0
                    g_CP0(3) = g_TLB(idx).EntryLo1
                Case 2 ' TLBWI
                    idx = g_CP0(0) And 31&
                    g_TLB(idx).PageMask = g_CP0(5)
                    g_TLB(idx).EntryHi = g_CP0(10)
                    g_TLB(idx).EntryLo0 = g_CP0(2)
                    g_TLB(idx).EntryLo1 = g_CP0(3)
                Case 6 ' TLBWR
                    idx = g_CP0(1) And 31&
                    g_TLB(idx).PageMask = g_CP0(5)
                    g_TLB(idx).EntryHi = g_CP0(10)
                    g_TLB(idx).EntryLo0 = g_CP0(2)
                    g_TLB(idx).EntryLo1 = g_CP0(3)
                Case 8 ' TLBP (libultra osVirtualToPhysical 필수)
                    Dim tIdx As Long, pMask As Long, vMask As Long
                    Dim tGlob As Boolean, cAsid As Long
                    g_CP0(0) = &H80000000 ' Not found 기본값
                    cAsid = g_CP0(10) And &HFF&
                    For tIdx = 0 To 31
                        pMask = (g_TLB(tIdx).PageMask And &H1FFE000) Or &H1FFF&
                        vMask = Not pMask
                        If (g_CP0(10) And vMask) = (g_TLB(tIdx).EntryHi And vMask) Then
                            tGlob = ((g_TLB(tIdx).EntryLo0 And 1&) <> 0) And ((g_TLB(tIdx).EntryLo1 And 1&) <> 0)
                            If tGlob Or ((g_TLB(tIdx).EntryHi And &HFF&) = cAsid) Then
                                g_CP0(0) = tIdx
                                Exit For
                            End If
                        End If
                    Next tIdx
                Case 24 ' ERET
                    If (g_CP0(12) And &H4&) <> 0 Then
                        g_PC = g_CP0(30) ' ErrorEPC
                        g_CP0(12) = g_CP0(12) And (Not &H4&)
                    Else
                        g_PC = g_CP0(14) ' EPC
                        g_CP0(12) = g_CP0(12) And (Not &H2&)
                    End If
                    g_NextPC = AddU32(g_PC, 4&)
                    g_NextDelaySlot = False
                    g_LLBit = 0
            End Select
    End Select
End Sub

' --- 비정렬 32비트 로드/스토어 (Big-Endian: SM64 MIO0 / bcopy 필수) ---
Private Sub ExecLWL(ByVal rt As Long, ByVal addr As Long)
    Dim w As Long, cur As Long, res As Long
    w = MemRead32(addr And &HFFFFFFFC)
    cur = g_GPR_Lo(rt)
    Select Case (addr And 3&)
        Case 0: res = w
        Case 1: res = SHL32(w, 8) Or (cur And &HFF&)
        Case 2: res = SHL32(w, 16) Or (cur And &HFFFF&)
        Case 3: res = SHL32(w, 24) Or (cur And &HFFFFFF)
    End Select
    CPU_SetGPR32 rt, res
End Sub

Private Sub ExecLWR(ByVal rt As Long, ByVal addr As Long)
    Dim w As Long, cur As Long, res As Long
    w = MemRead32(addr And &HFFFFFFFC)
    cur = g_GPR_Lo(rt)
    Select Case (addr And 3&)
        Case 0: res = (cur And &HFFFFFF00) Or SRL32(w, 24)
        Case 1: res = (cur And &HFFFF0000) Or SRL32(w, 16)
        Case 2: res = (cur And &HFF000000) Or SRL32(w, 8)
        Case 3: res = w
    End Select
    CPU_SetGPR32 rt, res
End Sub

Private Sub ExecSWL(ByVal rt As Long, ByVal addr As Long)
    Dim aligned As Long, w As Long, v As Long, res As Long
    aligned = addr And &HFFFFFFFC
    w = MemRead32(aligned)
    v = g_GPR_Lo(rt)
    Select Case (addr And 3&)
        Case 0: res = v
        Case 1: res = (w And &HFF000000) Or SRL32(v, 8)
        Case 2: res = (w And &HFFFF0000) Or SRL32(v, 16)
        Case 3: res = (w And &HFFFFFF00) Or SRL32(v, 24)
    End Select
    MemWrite32 aligned, res
End Sub

Private Sub ExecSWR(ByVal rt As Long, ByVal addr As Long)
    Dim aligned As Long, w As Long, v As Long, res As Long
    aligned = addr And &HFFFFFFFC
    w = MemRead32(aligned)
    v = g_GPR_Lo(rt)
    Select Case (addr And 3&)
        Case 0: res = SHL32(v, 24) Or (w And &HFFFFFF)
        Case 1: res = SHL32(v, 16) Or (w And &HFFFF&)
        Case 2: res = SHL32(v, 8) Or (w And &HFF&)
        Case 3: res = v
    End Select
    MemWrite32 aligned, res
End Sub

' --- 비정렬 64비트 로드/스토어 (Big-Endian) ---
Private Sub ExecLDL(ByVal rt As Long, ByVal addr As Long)
    Dim off As Long, i As Long, b(0 To 7) As Byte
    Dim hi As Long, lo As Long
    hi = g_GPR_Hi(rt): lo = g_GPR_Lo(rt)
    WriteBE32Arr b, 0, hi: WriteBE32Arr b, 4, lo
    off = addr And 7&
    For i = 0 To 7 - off
        b(i) = MemReadU8(AddU32(addr, i))
    Next i
    CPU_SetGPR64 rt, ReadBE32Arr(b, 0), ReadBE32Arr(b, 4)
End Sub

Private Sub ExecLDR(ByVal rt As Long, ByVal addr As Long)
    Dim off As Long, i As Long, baseA As Long, b(0 To 7) As Byte
    Dim hi As Long, lo As Long
    hi = g_GPR_Hi(rt): lo = g_GPR_Lo(rt)
    WriteBE32Arr b, 0, hi: WriteBE32Arr b, 4, lo
    off = addr And 7&
    baseA = addr And &HFFFFFFF8
    For i = 0 To off
        b(7 - off + i) = MemReadU8(AddU32(baseA, i))
    Next i
    CPU_SetGPR64 rt, ReadBE32Arr(b, 0), ReadBE32Arr(b, 4)
End Sub

Private Sub ExecSDL(ByVal rt As Long, ByVal addr As Long)
    Dim off As Long, i As Long, b(0 To 7) As Byte
    WriteBE32Arr b, 0, g_GPR_Hi(rt): WriteBE32Arr b, 4, g_GPR_Lo(rt)
    off = addr And 7&
    For i = 0 To 7 - off
        MemWrite8 AddU32(addr, i), b(i)
    Next i
End Sub

Private Sub ExecSDR(ByVal rt As Long, ByVal addr As Long)
    Dim off As Long, i As Long, baseA As Long, b(0 To 7) As Byte
    WriteBE32Arr b, 0, g_GPR_Hi(rt): WriteBE32Arr b, 4, g_GPR_Lo(rt)
    off = addr And 7&
    baseA = addr And &HFFFFFFF8
    For i = 0 To off
        MemWrite8 AddU32(baseA, i), b(7 - off + i)
    Next i
End Sub

Private Sub DumpGoddardExit()
    Dim ff As Integer
    Dim i As Long, addr As Long, w As Long
    Dim lineStr As String

    ff = FreeFile
    Open App.Path & "\goddard_err.txt" For Output As #ff
    Print #ff, "PC=" & Hex32(g_PC) & " RA=" & Hex32(g_GPR_Lo(31)) & " SP=" & Hex32(g_GPR_Lo(29))
    Print #ff, "Status=" & Hex32(g_CP0(12)) & " Exc=" & g_ExceptionCount

    Print #ff, "--- GPR (0..31) ---"
    For i = 0 To 31 Step 4
        Print #ff, "R" & right$("0" & CStr(i), 2) & "=" & Hex32(g_GPR_Lo(i)) & _
                   " R" & right$("0" & CStr(i + 1), 2) & "=" & Hex32(g_GPR_Lo(i + 1)) & _
                   " R" & right$("0" & CStr(i + 2), 2) & "=" & Hex32(g_GPR_Lo(i + 2)) & _
                   " R" & right$("0" & CStr(i + 3), 2) & "=" & Hex32(g_GPR_Lo(i + 3))
    Next i

    Print #ff, "--- Code before 0x80183A20 ---"
    For addr = &H801839D0 To &H80183A24 Step 4
        Print #ff, Hex32(addr) & ": " & Hex32(MemRead32(addr))
    Next addr

    Print #ff, "--- DynList RDRAM (0x801A70B0 .. 0x801A71AC) ---"
    For addr = &H801A70B0 To &H801A71A0 Step 16
        lineStr = Hex32(addr) & ":"
        For i = 0 To 12 Step 4
            lineStr = lineStr & " " & Hex32(MemRead32(addr + i))
        Next i
        Print #ff, lineStr
    Next addr

    Print #ff, "--- Bytes at 0x801B8C54 & 0x801B8D44 ---"
    For addr = &H801B8C54 To &H801B8C64 Step 4
        Print #ff, Hex32(addr) & ": " & Hex32(MemRead32(addr))
    Next addr
    For addr = &H801B8D44 To &H801B8D54 Step 4
        Print #ff, Hex32(addr) & ": " & Hex32(MemRead32(addr))
    Next addr

    Close #ff
End Sub
