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

' --- TLB 32엔트리 (libultra osUnmapTLBAll / osMapTLB / TLBP 대응) ---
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

' --- CPU 초기화 (HLE 부트 레지스터 복사) ---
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
    g_TLB_HasEntries = False

    g_TotalInsts = 0#
    g_ExceptionCount = 0
    g_UnknownOpCount = 0

    FPU_Reset
End Sub

Private Sub UpdateTLBActiveFlag()
    Dim i As Long
    For i = 0 To 31
        If ((g_TLB(i).EntryLo0 And 2&) <> 0) Or ((g_TLB(i).EntryLo1 And 2&) <> 0) Then
            g_TLB_HasEntries = True
            Exit Sub
        End If
    Next i
    g_TLB_HasEntries = False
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
        g_PC = g_NextPC
#If NATIVE_FAST Then
        g_NextPC = g_PC + 4&
#Else
        g_NextPC = AddU32(g_PC, 4&)
#End If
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

' --- 인터럽트 상태 확인 (외부 테스트 호환용) ---
Public Sub CPU_CheckInterrupts()
    If MI_HasPendingInterrupt() Then
        g_CP0(13) = g_CP0(13) Or &H400&
    Else
        g_CP0(13) = g_CP0(13) And (Not &H400&)
    End If

    If g_NextDelaySlot Then Exit Sub
    If (g_CP0(12) And &H7&) <> 1& Then Exit Sub

    If (g_CP0(12) And g_CP0(13) And &HFF00&) <> 0 Then
        CPU_RaiseException 0&, g_PC, False
    End If
End Sub

' --- 단일 명령어 실행 호환 래퍼 ---
Public Sub CPU_Step()
    CPU_RunSlice 1&
End Sub

' =============================================================================
' 고속 슬라이스 실행 루프 (고빈도 메모리/시프트/분기 인라인 + 정밀 유휴 스킵)
' =============================================================================
Public Sub CPU_RunSlice(ByVal instCount As Long)
    Dim k As Long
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
    Dim remInsts As Long, skipInsts As Long

    For k = 1 To instCount
        ' 0. 32명령어마다 유휴 스레드(BEQ $zero,$zero,-1 + NOP) 감지 시 고속 스킵
        If (k And 31&) = 1& Then
            If Not g_NextDelaySlot Then
                If (g_CP0(12) And g_CP0(13) And &HFF00&) = 0 Then
                    If (g_PC And &HC0000000) = &H80000000 Then
                        phys = g_PC And &H1FFFFFFF
                        If phys < RDRAM_ALLOC_SIZE - 7 Then
                            If g_RDRAM(phys) = &H10 And g_RDRAM(phys + 1) = &H0 And _
                               g_RDRAM(phys + 2) = &HFF And g_RDRAM(phys + 3) = &HFF And _
                               g_RDRAM(phys + 4) = 0 And g_RDRAM(phys + 5) = 0 And _
                               g_RDRAM(phys + 6) = 0 And g_RDRAM(phys + 7) = 0 Then
                                remInsts = instCount - k + 1
                                cDiff = U32ToDbl(g_CP0(11)) - U32ToDbl(g_CP0(9))
                                If cDiff <= 0# Then cDiff = cDiff + TWO_POW_32
                                If (CDbl(remInsts) * 2#) < cDiff Then
                                    g_CP0(9) = AddU32(g_CP0(9), remInsts * 2&)
                                    Exit Sub
                                ElseIf cDiff > 4# Then
                                    skipInsts = CLng(Int((cDiff - 2#) / 2#))
                                    If skipInsts > 0 And skipInsts < remInsts Then
                                        g_CP0(9) = AddU32(g_CP0(9), skipInsts * 2&)
                                        k = k + skipInsts - 1
                                    End If
                                End If
                            End If
                        End If
                    End If
                End If
            End If
        End If

        ' 1. 고속 인터럽트 체크
        If (g_CP0(12) And &H7&) = 1& Then
            If Not g_NextDelaySlot Then
                If (g_CP0(12) And g_CP0(13) And &HFF00&) <> 0 Then
                    CPU_RaiseException 0&, g_PC, False
                End If
            End If
        End If

        ' 2. 인라인 KSEG0/KSEG1 명령어 인출
        curPC = g_PC
        curDelay = g_NextDelaySlot
        If (curPC And &HC0000000) = &H80000000 Then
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

        ' 3. PC 및 COP0 Count 증가 (+2/명령어 -> 390,000*2 = 780,000틱/프레임 = 실기 46.875MHz 일치)
        g_PC = g_NextPC
#If NATIVE_FAST Then
        g_NextPC = g_NextPC + 4&
#Else
        If g_NextPC < &H7FFFFFFC Then
            g_NextPC = g_NextPC + 4&
        Else
            g_NextPC = AddU32(g_NextPC, 4&)
        End If
#End If
        g_NextDelaySlot = False

        oldCount = g_CP0(9)
#If NATIVE_FAST Then
        g_CP0(9) = oldCount + 2&
#Else
        If oldCount < &H7FFFFFFD Then
            g_CP0(9) = oldCount + 2&
        Else
            g_CP0(9) = AddU32(oldCount, 2&)
        End If
#End If

        ' Compare 상위 30비트 일치 시에만 정밀 랩어라운드 비교
        If ((g_CP0(11) Xor oldCount) And &HFFFFFFFC) = 0 Or _
           ((g_CP0(11) Xor g_CP0(9)) And &HFFFFFFFC) = 0 Then
            cDiff = U32ToDbl(g_CP0(11)) - U32ToDbl(oldCount)
            If cDiff < 0# Then cDiff = cDiff + TWO_POW_32
            If cDiff > 0# And cDiff <= 2# Then
                g_CP0(13) = g_CP0(13) Or &H8000&
            End If
        End If

        ' 4. NOP 빠른 스킵 후 인라인 디코딩
        If inst <> 0& Then
            If inst < 0 Then
                op = ((inst And &H7FFFFFFF) \ &H4000000) Or &H20&
            Else
                op = inst \ &H4000000
            End If
            rs = (inst And &H3E00000) \ &H200000
            rt = (inst And &H1F0000) \ &H10000
            imm16 = inst And &HFFFF&
            If imm16 >= 32768 Then sImm = imm16 - 65536 Else sImm = imm16

            Select Case op
                Case 0 ' SPECIAL
                    rd = (inst And &HF800&) \ &H800&
                    sa = (inst And &H7C0&) \ &H40&
                    fn = inst And &H3F&

                    Select Case fn
                        Case 33, 32 ' ADDU, ADD
                            If rd <> 0 Then
#If NATIVE_FAST Then
                                tmp = g_GPR_Lo(rs) + g_GPR_Lo(rt)
#Else
                                tmp = AddU32(g_GPR_Lo(rs), g_GPR_Lo(rt))
#End If
                                g_GPR_Lo(rd) = tmp
                                If tmp < 0 Then g_GPR_Hi(rd) = -1& Else g_GPR_Hi(rd) = 0&
                            End If

                        Case 37 ' OR
                            If rd <> 0 Then
                                g_GPR_Hi(rd) = g_GPR_Hi(rs) Or g_GPR_Hi(rt)
                                g_GPR_Lo(rd) = g_GPR_Lo(rs) Or g_GPR_Lo(rt)
                            End If

                        Case 0 ' SLL (완전 인라인)
                            If rd <> 0 Then
                                tmp = g_GPR_Lo(rt)
                                If sa = 0 Then
                                ElseIf sa = 31 Then
                                    If (tmp And 1&) <> 0 Then tmp = &H80000000 Else tmp = 0&
                                Else
                                    rLo = (tmp And g_MaskLow(31 - sa)) * g_Pow2(sa)
                                    If (tmp And g_Pow2(31 - sa)) <> 0 Then tmp = rLo Or &H80000000 Else tmp = rLo
                                End If
                                g_GPR_Lo(rd) = tmp
                                If tmp < 0 Then g_GPR_Hi(rd) = -1& Else g_GPR_Hi(rd) = 0&
                            End If

                        Case 8 ' JR
                            g_NextPC = g_GPR_Lo(rs)
                            g_NextDelaySlot = True

                        Case 9 ' JALR (인라인)
                            target = g_GPR_Lo(rs)
                            If rd <> 0 Then
#If NATIVE_FAST Then
                                tmp = g_PC + 4&
#Else
                                tmp = AddU32(g_PC, 4&)
#End If
                                g_GPR_Lo(rd) = tmp
                                If tmp < 0 Then g_GPR_Hi(rd) = -1& Else g_GPR_Hi(rd) = 0&
                            End If
                            g_NextPC = target
                            g_NextDelaySlot = True

                        Case 35, 34 ' SUBU, SUB
                            If rd <> 0 Then
#If NATIVE_FAST Then
                                tmp = g_GPR_Lo(rs) - g_GPR_Lo(rt)
#Else
                                tmp = SubU32(g_GPR_Lo(rs), g_GPR_Lo(rt))
#End If
                                g_GPR_Lo(rd) = tmp
                                If tmp < 0 Then g_GPR_Hi(rd) = -1& Else g_GPR_Hi(rd) = 0&
                            End If

                        Case 36 ' AND
                            If rd <> 0 Then
                                g_GPR_Hi(rd) = g_GPR_Hi(rs) And g_GPR_Hi(rt)
                                g_GPR_Lo(rd) = g_GPR_Lo(rs) And g_GPR_Lo(rt)
                            End If

                        Case 38 ' XOR
                            If rd <> 0 Then
                                g_GPR_Hi(rd) = g_GPR_Hi(rs) Xor g_GPR_Hi(rt)
                                g_GPR_Lo(rd) = g_GPR_Lo(rs) Xor g_GPR_Lo(rt)
                            End If

                        Case 2 ' SRL (완전 인라인)
                            If rd <> 0 Then
                                tmp = g_GPR_Lo(rt)
                                If sa = 0 Then
                                ElseIf sa = 31 Then
                                    If tmp < 0 Then tmp = 1& Else tmp = 0&
                                ElseIf tmp < 0 Then
                                    tmp = ((tmp And &H7FFFFFFF) \ g_Pow2(sa)) Or g_Pow2(31 - sa)
                                Else
                                    tmp = tmp \ g_Pow2(sa)
                                End If
                                g_GPR_Lo(rd) = tmp
                                If tmp < 0 Then g_GPR_Hi(rd) = -1& Else g_GPR_Hi(rd) = 0&
                            End If

                        Case 3 ' SRA (완전 인라인)
                            If rd <> 0 Then
                                tmp = g_GPR_Lo(rt)
                                If sa = 0 Then
                                ElseIf tmp >= 0 Then
                                    If sa = 31 Then tmp = 0& Else tmp = tmp \ g_Pow2(sa)
                                Else
                                    If sa = 31 Then
                                        tmp = -1&
                                    Else
                                        tmp = ((tmp And &H7FFFFFFF) \ g_Pow2(sa)) Or (Not g_MaskLow(31 - sa))
                                    End If
                                End If
                                g_GPR_Lo(rd) = tmp
                                If tmp < 0 Then g_GPR_Hi(rd) = -1& Else g_GPR_Hi(rd) = 0&
                            End If

                        Case 16 ' MFHI
                            If rd <> 0 Then
                                g_GPR_Hi(rd) = g_HI_Hi
                                g_GPR_Lo(rd) = g_HI_Lo
                            End If

                        Case 18 ' MFLO
                            If rd <> 0 Then
                                g_GPR_Hi(rd) = g_LO_Hi
                                g_GPR_Lo(rd) = g_LO_Lo
                            End If

                        Case 42 ' SLT
                            If rd <> 0 Then
                                If g_GPR_Hi(rs) <> g_GPR_Hi(rt) Then
                                    cond = (g_GPR_Hi(rs) < g_GPR_Hi(rt))
                                Else
                                    cond = ((g_GPR_Lo(rs) Xor &H80000000) < (g_GPR_Lo(rt) Xor &H80000000))
                                End If
                                If cond Then g_GPR_Lo(rd) = 1& Else g_GPR_Lo(rd) = 0&
                                g_GPR_Hi(rd) = 0&
                            End If

                        Case 43 ' SLTU
                            If rd <> 0 Then
                                If g_GPR_Hi(rs) <> g_GPR_Hi(rt) Then
                                    cond = ((g_GPR_Hi(rs) Xor &H80000000) < (g_GPR_Hi(rt) Xor &H80000000))
                                Else
                                    cond = ((g_GPR_Lo(rs) Xor &H80000000) < (g_GPR_Lo(rt) Xor &H80000000))
                                End If
                                If cond Then g_GPR_Lo(rd) = 1& Else g_GPR_Lo(rd) = 0&
                                g_GPR_Hi(rd) = 0&
                            End If

                        Case Else
                            ExecSpecial rs, rt, rd, sa, fn, curPC, curDelay
                    End Select

                Case 1 ' REGIMM
                    ExecRegImm rs, rt, sImm

                Case 2 ' J
                    g_NextPC = (g_PC And &HF0000000) Or ((inst And &H3FFFFFF) * 4&)
                    g_NextDelaySlot = True

                Case 3 ' JAL
                    target = (g_PC And &HF0000000) Or ((inst And &H3FFFFFF) * 4&)
#If NATIVE_FAST Then
                    tmp = g_PC + 4&
#Else
                    tmp = AddU32(g_PC, 4&)
#End If
                    g_GPR_Lo(31) = tmp
                    If tmp < 0 Then g_GPR_Hi(31) = -1& Else g_GPR_Hi(31) = 0&
                    g_NextPC = target
                    g_NextDelaySlot = True

                Case 4 ' BEQ
                    If g_GPR_Lo(rs) = g_GPR_Lo(rt) And g_GPR_Hi(rs) = g_GPR_Hi(rt) Then
#If NATIVE_FAST Then
                        g_NextPC = g_PC + (sImm * 4&)
#Else
                        g_NextPC = AddU32(g_PC, sImm * 4&)
#End If
                    End If
                    g_NextDelaySlot = True

                Case 5 ' BNE
                    If g_GPR_Lo(rs) <> g_GPR_Lo(rt) Or g_GPR_Hi(rs) <> g_GPR_Hi(rt) Then
#If NATIVE_FAST Then
                        g_NextPC = g_PC + (sImm * 4&)
#Else
                        g_NextPC = AddU32(g_PC, sImm * 4&)
#End If
                    End If
                    g_NextDelaySlot = True

                Case 6 ' BLEZ
                    If (g_GPR_Hi(rs) < 0) Or (g_GPR_Hi(rs) = 0 And g_GPR_Lo(rs) = 0) Then
#If NATIVE_FAST Then
                        g_NextPC = g_PC + (sImm * 4&)
#Else
                        g_NextPC = AddU32(g_PC, sImm * 4&)
#End If
                    End If
                    g_NextDelaySlot = True

                Case 7 ' BGTZ
                    If (g_GPR_Hi(rs) >= 0) And (g_GPR_Hi(rs) <> 0 Or g_GPR_Lo(rs) <> 0) Then
#If NATIVE_FAST Then
                        g_NextPC = g_PC + (sImm * 4&)
#Else
                        g_NextPC = AddU32(g_PC, sImm * 4&)
#End If
                    End If
                    g_NextDelaySlot = True

                Case 8, 9 ' ADDI, ADDIU
                    If rt <> 0 Then
#If NATIVE_FAST Then
                        tmp = g_GPR_Lo(rs) + sImm
#Else
                        tmp = AddU32(g_GPR_Lo(rs), sImm)
#End If
                        g_GPR_Lo(rt) = tmp
                        If tmp < 0 Then g_GPR_Hi(rt) = -1& Else g_GPR_Hi(rt) = 0&
                    End If

                Case 10 ' SLTI
                    If rt <> 0 Then
                        If sImm < 0 Then rHi = -1& Else rHi = 0&
                        If g_GPR_Hi(rs) <> rHi Then
                            cond = (g_GPR_Hi(rs) < rHi)
                        Else
                            cond = ((g_GPR_Lo(rs) Xor &H80000000) < (sImm Xor &H80000000))
                        End If
                        If cond Then g_GPR_Lo(rt) = 1& Else g_GPR_Lo(rt) = 0&
                        g_GPR_Hi(rt) = 0&
                    End If

                Case 11 ' SLTIU
                    If rt <> 0 Then
                        If sImm < 0 Then rHi = -1& Else rHi = 0&
                        If g_GPR_Hi(rs) <> rHi Then
                            cond = ((g_GPR_Hi(rs) Xor &H80000000) < (rHi Xor &H80000000))
                        Else
                            cond = ((g_GPR_Lo(rs) Xor &H80000000) < (sImm Xor &H80000000))
                        End If
                        If cond Then g_GPR_Lo(rt) = 1& Else g_GPR_Lo(rt) = 0&
                        g_GPR_Hi(rt) = 0&
                    End If

                Case 12 ' ANDI
                    If rt <> 0 Then
                        g_GPR_Hi(rt) = 0&
                        g_GPR_Lo(rt) = g_GPR_Lo(rs) And imm16
                    End If

                Case 13 ' ORI
                    If rt <> 0 Then
                        g_GPR_Hi(rt) = g_GPR_Hi(rs)
                        g_GPR_Lo(rt) = g_GPR_Lo(rs) Or imm16
                    End If

                Case 14 ' XORI
                    If rt <> 0 Then
                        g_GPR_Hi(rt) = g_GPR_Hi(rs)
                        g_GPR_Lo(rt) = g_GPR_Lo(rs) Xor imm16
                    End If

                Case 15 ' LUI
                    If rt <> 0 Then
                        If (imm16 And &H8000&) <> 0 Then
                            tmp = ((imm16 And &H7FFF&) * &H10000) Or &H80000000
                            g_GPR_Hi(rt) = -1&
                        Else
                            tmp = imm16 * &H10000
                            g_GPR_Hi(rt) = 0&
                        End If
                        g_GPR_Lo(rt) = tmp
                    End If

                Case 16 ' COP0
                    ExecCOP0 inst, rs, rt

                Case 17 ' COP1 (FPU)
                    If (g_CP0(12) And &H20000000) = 0 Then
                        CPU_RaiseException 11&, curPC, curDelay, 1&
                    Else
                        COP1_Execute inst
                    End If

                Case 20 ' BEQL (인라인)
                    If g_GPR_Lo(rs) = g_GPR_Lo(rt) And g_GPR_Hi(rs) = g_GPR_Hi(rt) Then
#If NATIVE_FAST Then
                        g_NextPC = g_PC + (sImm * 4&)
#Else
                        g_NextPC = AddU32(g_PC, sImm * 4&)
#End If
                        g_NextDelaySlot = True
                    Else
                        g_PC = g_NextPC
#If NATIVE_FAST Then
                        g_NextPC = g_PC + 4&
#Else
                        g_NextPC = AddU32(g_PC, 4&)
#End If
                        g_NextDelaySlot = False
                    End If

                Case 21 ' BNEL (인라인)
                    If g_GPR_Lo(rs) <> g_GPR_Lo(rt) Or g_GPR_Hi(rs) <> g_GPR_Hi(rt) Then
#If NATIVE_FAST Then
                        g_NextPC = g_PC + (sImm * 4&)
#Else
                        g_NextPC = AddU32(g_PC, sImm * 4&)
#End If
                        g_NextDelaySlot = True
                    Else
                        g_PC = g_NextPC
#If NATIVE_FAST Then
                        g_NextPC = g_PC + 4&
#Else
                        g_NextPC = AddU32(g_PC, 4&)
#End If
                        g_NextDelaySlot = False
                    End If

                Case 22 ' BLEZL
                    cond = (g_GPR_Hi(rs) < 0) Or (g_GPR_Hi(rs) = 0 And g_GPR_Lo(rs) = 0)
                    CPU_DoBranch cond, True, AddU32(g_PC, sImm * 4&)

                Case 23 ' BGTZL
                    cond = (g_GPR_Hi(rs) >= 0) And (g_GPR_Hi(rs) <> 0 Or g_GPR_Lo(rs) <> 0)
                    CPU_DoBranch cond, True, AddU32(g_PC, sImm * 4&)

                Case 24, 25 ' DADDI, DADDIU
                    If sImm < 0 Then tmp = -1& Else tmp = 0&
                    Add64 g_GPR_Hi(rs), g_GPR_Lo(rs), tmp, sImm, rHi, rLo
                    CPU_SetGPR64 rt, rHi, rLo

                Case 26 ' LDL
                    ExecLDL rt, AddU32(g_GPR_Lo(rs), sImm)

                Case 27 ' LDR
                    ExecLDR rt, AddU32(g_GPR_Lo(rs), sImm)

                Case 32 ' LB (RDRAM 인라인)
#If NATIVE_FAST Then
                    addr = g_GPR_Lo(rs) + sImm
#Else
                    addr = AddU32(g_GPR_Lo(rs), sImm)
#End If
                    If (addr And &HC0000000) = &H80000000 Then
                        phys = addr And &H1FFFFFFF
                        If phys < RDRAM_ALLOC_SIZE Then tmp = g_RDRAM(phys) Else tmp = MemReadU8(addr)
                    Else
                        tmp = MemReadU8(addr)
                    End If
                    If rt <> 0 Then
                        If (tmp And &H80&) <> 0 Then
                            g_GPR_Lo(rt) = tmp Or &HFFFFFF00
                            g_GPR_Hi(rt) = -1&
                        Else
                            g_GPR_Lo(rt) = tmp
                            g_GPR_Hi(rt) = 0&
                        End If
                    End If

                Case 33 ' LH (RDRAM 인라인)
#If NATIVE_FAST Then
                    addr = g_GPR_Lo(rs) + sImm
#Else
                    addr = AddU32(g_GPR_Lo(rs), sImm)
#End If
                    If (addr And &HC0000000) = &H80000000 Then
                        phys = addr And &H1FFFFFFE
                        If phys < RDRAM_ALLOC_SIZE - 1 Then
                            tmp = (CLng(g_RDRAM(phys)) * 256&) Or CLng(g_RDRAM(phys + 1))
                        Else
                            tmp = MemReadU16(addr)
                        End If
                    Else
                        tmp = MemReadU16(addr)
                    End If
                    If rt <> 0 Then
                        If (tmp And &H8000&) <> 0 Then
                            g_GPR_Lo(rt) = tmp Or &HFFFF0000
                            g_GPR_Hi(rt) = -1&
                        Else
                            g_GPR_Lo(rt) = tmp
                            g_GPR_Hi(rt) = 0&
                        End If
                    End If

                Case 34 ' LWL
                    ExecLWL rt, AddU32(g_GPR_Lo(rs), sImm)

                Case 35 ' LW (RDRAM 인라인)
#If NATIVE_FAST Then
                    addr = g_GPR_Lo(rs) + sImm
#Else
                    addr = AddU32(g_GPR_Lo(rs), sImm)
#End If
                    If (addr And &HC0000000) = &H80000000 Then
                        phys = addr And &H1FFFFFFC
                        If phys < RDRAM_ALLOC_SIZE - 3 Then
                            b0 = g_RDRAM(phys)
                            b1 = g_RDRAM(phys + 1)
                            b2 = g_RDRAM(phys + 2)
                            b3 = g_RDRAM(phys + 3)
                            If (b0 And &H80&) <> 0 Then
                                tmp = (((b0 And &H7F&) * &H1000000) Or &H80000000) Or (b1 * &H10000) Or (b2 * &H100&) Or b3
                            Else
                                tmp = (b0 * &H1000000) Or (b1 * &H10000) Or (b2 * &H100&) Or b3
                            End If
                        Else
                            tmp = MemRead32(addr)
                        End If
                    Else
                        tmp = MemRead32(addr)
                    End If
                    If rt <> 0 Then
                        g_GPR_Lo(rt) = tmp
                        If tmp < 0 Then g_GPR_Hi(rt) = -1& Else g_GPR_Hi(rt) = 0&
                    End If

                Case 36 ' LBU (RDRAM 인라인 - Yaz0 압축해제 가속)
#If NATIVE_FAST Then
                    addr = g_GPR_Lo(rs) + sImm
#Else
                    addr = AddU32(g_GPR_Lo(rs), sImm)
#End If
                    If (addr And &HC0000000) = &H80000000 Then
                        phys = addr And &H1FFFFFFF
                        If phys < RDRAM_ALLOC_SIZE Then tmp = g_RDRAM(phys) Else tmp = MemReadU8(addr)
                    Else
                        tmp = MemReadU8(addr)
                    End If
                    If rt <> 0 Then
                        g_GPR_Hi(rt) = 0&
                        g_GPR_Lo(rt) = tmp
                    End If

                Case 37 ' LHU (RDRAM 인라인)
#If NATIVE_FAST Then
                    addr = g_GPR_Lo(rs) + sImm
#Else
                    addr = AddU32(g_GPR_Lo(rs), sImm)
#End If
                    If (addr And &HC0000000) = &H80000000 Then
                        phys = addr And &H1FFFFFFE
                        If phys < RDRAM_ALLOC_SIZE - 1 Then
                            tmp = (CLng(g_RDRAM(phys)) * 256&) Or CLng(g_RDRAM(phys + 1))
                        Else
                            tmp = MemReadU16(addr)
                        End If
                    Else
                        tmp = MemReadU16(addr)
                    End If
                    If rt <> 0 Then
                        g_GPR_Hi(rt) = 0&
                        g_GPR_Lo(rt) = tmp
                    End If

                Case 38 ' LWR
                    ExecLWR rt, AddU32(g_GPR_Lo(rs), sImm)

                Case 39 ' LWU
#If NATIVE_FAST Then
                    addr = g_GPR_Lo(rs) + sImm
#Else
                    addr = AddU32(g_GPR_Lo(rs), sImm)
#End If
                    If rt <> 0 Then
                        g_GPR_Hi(rt) = 0&
                        g_GPR_Lo(rt) = MemRead32(addr)
                    End If

                Case 40 ' SB (RDRAM 인라인 - Yaz0 압축해제 가속)
#If NATIVE_FAST Then
                    addr = g_GPR_Lo(rs) + sImm
#Else
                    addr = AddU32(g_GPR_Lo(rs), sImm)
#End If
                    If (addr And &HC0000000) = &H80000000 Then
                        phys = addr And &H1FFFFFFF
                        If phys < RDRAM_ALLOC_SIZE Then
                            g_RDRAM(phys) = g_GPR_Lo(rt) And &HFF&
                        Else
                            MemWrite8 addr, g_GPR_Lo(rt)
                        End If
                    Else
                        MemWrite8 addr, g_GPR_Lo(rt)
                    End If

                Case 41 ' SH (RDRAM 인라인)
#If NATIVE_FAST Then
                    addr = g_GPR_Lo(rs) + sImm
#Else
                    addr = AddU32(g_GPR_Lo(rs), sImm)
#End If
                    tmp = g_GPR_Lo(rt)
                    If (addr And &HC0000000) = &H80000000 Then
                        phys = addr And &H1FFFFFFE
                        If phys < RDRAM_ALLOC_SIZE - 1 Then
                            g_RDRAM(phys) = (tmp And &HFF00&) \ 256&
                            g_RDRAM(phys + 1) = tmp And &HFF&
                        Else
                            MemWrite16 addr, tmp
                        End If
                    Else
                        MemWrite16 addr, tmp
                    End If

                Case 42 ' SWL
                    ExecSWL rt, AddU32(g_GPR_Lo(rs), sImm)

                Case 43 ' SW (RDRAM 인라인)
#If NATIVE_FAST Then
                    addr = g_GPR_Lo(rs) + sImm
#Else
                    addr = AddU32(g_GPR_Lo(rs), sImm)
#End If
                    tmp = g_GPR_Lo(rt)
                    If (addr And &HC0000000) = &H80000000 Then
                        phys = addr And &H1FFFFFFC
                        If phys < RDRAM_ALLOC_SIZE - 3 Then
                            If tmp < 0 Then
                                g_RDRAM(phys) = ((tmp And &H7F000000) \ &H1000000) Or &H80&
                            Else
                                g_RDRAM(phys) = (tmp And &H7F000000) \ &H1000000
                            End If
                            g_RDRAM(phys + 1) = (tmp And &HFF0000) \ &H10000
                            g_RDRAM(phys + 2) = (tmp And &HFF00&) \ &H100&
                            g_RDRAM(phys + 3) = tmp And &HFF&
                        Else
                            MemWrite32 addr, tmp
                        End If
                    Else
                        MemWrite32 addr, tmp
                    End If

                Case 44 ' SDL
                    ExecSDL rt, AddU32(g_GPR_Lo(rs), sImm)

                Case 45 ' SDR
                    ExecSDR rt, AddU32(g_GPR_Lo(rs), sImm)

                Case 46 ' SWR
                    ExecSWR rt, AddU32(g_GPR_Lo(rs), sImm)

                Case 47 ' CACHE (NOP)

                Case 48 ' LL
                    addr = AddU32(g_GPR_Lo(rs), sImm)
                    CPU_SetGPR32 rt, MemRead32(addr)
                    g_CP0(17) = SRL32(VirtToPhys(addr), 4)
                    g_LLBit = 1

                Case 49 ' LWC1 (RDRAM 인라인)
                    If (g_CP0(12) And &H20000000) = 0 Then
                        CPU_RaiseException 11&, curPC, curDelay, 1&
                    Else
#If NATIVE_FAST Then
                        addr = g_GPR_Lo(rs) + sImm
#Else
                        addr = AddU32(g_GPR_Lo(rs), sImm)
#End If
                        If (addr And &HC0000000) = &H80000000 Then
                            phys = addr And &H1FFFFFFC
                            If phys < RDRAM_ALLOC_SIZE - 3 Then
                                b0 = g_RDRAM(phys)
                                b1 = g_RDRAM(phys + 1)
                                b2 = g_RDRAM(phys + 2)
                                b3 = g_RDRAM(phys + 3)
                                If (b0 And &H80&) <> 0 Then
                                    g_FPR_Lo(rt) = (((b0 And &H7F&) * &H1000000) Or &H80000000) Or (b1 * &H10000) Or (b2 * &H100&) Or b3
                                Else
                                    g_FPR_Lo(rt) = (b0 * &H1000000) Or (b1 * &H10000) Or (b2 * &H100&) Or b3
                                End If
                            Else
                                g_FPR_Lo(rt) = MemRead32(addr)
                            End If
                        Else
                            g_FPR_Lo(rt) = MemRead32(addr)
                        End If
                    End If

                Case 52 ' LLD
                    addr = AddU32(g_GPR_Lo(rs), sImm)
                    MemRead64 addr, rHi, rLo
                    CPU_SetGPR64 rt, rHi, rLo
                    g_CP0(17) = SRL32(VirtToPhys(addr), 4)
                    g_LLBit = 1

                Case 53 ' LDC1
                    If (g_CP0(12) And &H20000000) = 0 Then
                        CPU_RaiseException 11&, curPC, curDelay, 1&
                    Else
                        FPU_LDC1 rt, AddU32(g_GPR_Lo(rs), sImm)
                    End If

                Case 55 ' LD
                    addr = AddU32(g_GPR_Lo(rs), sImm)
                    MemRead64 addr, rHi, rLo
                    CPU_SetGPR64 rt, rHi, rLo

                Case 56 ' SC
                    addr = AddU32(g_GPR_Lo(rs), sImm)
                    If g_LLBit = 1 Then
                        MemWrite32 addr, g_GPR_Lo(rt)
                        CPU_SetGPR32 rt, 1&
                    Else
                        CPU_SetGPR32 rt, 0&
                    End If
                    g_LLBit = 0

                Case 57 ' SWC1 (RDRAM 인라인)
                    If (g_CP0(12) And &H20000000) = 0 Then
                        CPU_RaiseException 11&, curPC, curDelay, 1&
                    Else
#If NATIVE_FAST Then
                        addr = g_GPR_Lo(rs) + sImm
#Else
                        addr = AddU32(g_GPR_Lo(rs), sImm)
#End If
                        tmp = g_FPR_Lo(rt)
                        If (addr And &HC0000000) = &H80000000 Then
                            phys = addr And &H1FFFFFFC
                            If phys < RDRAM_ALLOC_SIZE - 3 Then
                                If tmp < 0 Then
                                    g_RDRAM(phys) = ((tmp And &H7F000000) \ &H1000000) Or &H80&
                                Else
                                    g_RDRAM(phys) = (tmp And &H7F000000) \ &H1000000
                                End If
                                g_RDRAM(phys + 1) = (tmp And &HFF0000) \ &H10000
                                g_RDRAM(phys + 2) = (tmp And &HFF00&) \ &H100&
                                g_RDRAM(phys + 3) = tmp And &HFF&
                            Else
                                MemWrite32 addr, tmp
                            End If
                        Else
                            MemWrite32 addr, tmp
                        End If
                    End If

                Case 60 ' SCD
                    addr = AddU32(g_GPR_Lo(rs), sImm)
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
                        FPU_SDC1 rt, AddU32(g_GPR_Lo(rs), sImm)
                    End If

                Case 63 ' SD
                    addr = AddU32(g_GPR_Lo(rs), sImm)
                    MemWrite64 addr, g_GPR_Hi(rt), g_GPR_Lo(rt)

                Case Else
                    g_UnknownOpCount = g_UnknownOpCount + 1
                    If g_UnknownOpCount <= 10 Then
                        Debug.Print "Unknown Op at " & Hex32(curPC) & " : " & Hex32(inst)
                    End If
            End Select
        End If
    Next k
End Sub

' --- SPECIAL 나머지 명령어 ---
Private Sub ExecSpecial(ByVal rs As Long, ByVal rt As Long, ByVal rd As Long, _
                        ByVal sa As Long, ByVal fn As Long, _
                        ByVal curPC As Long, ByVal curDelay As Boolean)
    Dim rHi As Long, rLo As Long, qLo As Long
    Dim a As Long, b As Long
    Dim da As Double, db As Double, dq As Double, dr As Double

    Select Case fn
        Case 4 ' SLLV
            CPU_SetGPR32 rd, SHL32(g_GPR_Lo(rt), g_GPR_Lo(rs) And 31&)
        Case 6 ' SRLV
            CPU_SetGPR32 rd, SRL32(g_GPR_Lo(rt), g_GPR_Lo(rs) And 31&)
        Case 7 ' SRAV
            CPU_SetGPR32 rd, SRA32(g_GPR_Lo(rt), g_GPR_Lo(rs) And 31&)

        Case 12 ' SYSCALL
            CPU_RaiseException 8&, curPC, curDelay
        Case 13 ' BREAK
            CPU_RaiseException 9&, curPC, curDelay
        Case 15 ' SYNC (NOP)

        Case 17 ' MTHI
            g_HI_Hi = g_GPR_Hi(rs): g_HI_Lo = g_GPR_Lo(rs)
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
            g_LO_Lo = rLo: If rLo < 0 Then g_LO_Hi = -1& Else g_LO_Hi = 0&
            g_HI_Lo = rHi: If rHi < 0 Then g_HI_Hi = -1& Else g_HI_Hi = 0&

        Case 25 ' MULTU
            MulU32to64 g_GPR_Lo(rs), g_GPR_Lo(rt), rHi, rLo
            g_LO_Lo = rLo: If rLo < 0 Then g_LO_Hi = -1& Else g_LO_Hi = 0&
            g_HI_Lo = rHi: If rHi < 0 Then g_HI_Hi = -1& Else g_HI_Hi = 0&

        Case 26 ' DIV
            a = g_GPR_Lo(rs): b = g_GPR_Lo(rt)
            If b <> 0 Then
                If a = &H80000000 And b = -1& Then
                    g_LO_Lo = &H80000000: g_LO_Hi = -1&
                    g_HI_Lo = 0&: g_HI_Hi = 0&
                Else
                    qLo = a \ b
                    rLo = a - (qLo * b)
                    g_LO_Lo = qLo: If qLo < 0 Then g_LO_Hi = -1& Else g_LO_Hi = 0&
                    g_HI_Lo = rLo: If rLo < 0 Then g_HI_Hi = -1& Else g_HI_Hi = 0&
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
                g_LO_Lo = qLo: If qLo < 0 Then g_LO_Hi = -1& Else g_LO_Hi = 0&
                g_HI_Lo = rLo: If rLo < 0 Then g_HI_Hi = -1& Else g_HI_Hi = 0&
            End If

        Case 28 ' DMULT
            MulS64to128 g_GPR_Hi(rs), g_GPR_Lo(rs), g_GPR_Hi(rt), g_GPR_Lo(rt), g_HI_Hi, g_HI_Lo, g_LO_Hi, g_LO_Lo

        Case 29 ' DMULTU
            MulU64to128 g_GPR_Hi(rs), g_GPR_Lo(rs), g_GPR_Hi(rt), g_GPR_Lo(rt), g_HI_Hi, g_HI_Lo, g_LO_Hi, g_LO_Lo

        Case 30 ' DDIV
            DivS64 g_GPR_Hi(rs), g_GPR_Lo(rs), g_GPR_Hi(rt), g_GPR_Lo(rt), g_LO_Hi, g_LO_Lo, g_HI_Hi, g_HI_Lo

        Case 31 ' DDIVU
            DivU64 g_GPR_Hi(rs), g_GPR_Lo(rs), g_GPR_Hi(rt), g_GPR_Lo(rt), g_LO_Hi, g_LO_Lo, g_HI_Hi, g_HI_Lo

        Case 39 ' NOR
            CPU_SetGPR64 rd, Not (g_GPR_Hi(rs) Or g_GPR_Hi(rt)), Not (g_GPR_Lo(rs) Or g_GPR_Lo(rt))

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
Private Sub ExecRegImm(ByVal rs As Long, ByVal rt As Long, ByVal sImm As Long)
    Dim target As Long
    Dim isNeg As Boolean
    target = AddU32(g_PC, sImm * 4&)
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
    Dim tIdx As Long, pMask As Long, vMask As Long
    Dim tGlob As Boolean, cAsid As Long

    rd = (inst And &HF800&) \ &H800&
    fn = inst And &H3F&

    Select Case rs
        Case 0, 1 ' MFC0, DMFC0
            If rd = 1 Then ' Random
                g_CP0(1) = g_CP0(1) - 1
                If g_CP0(1) < (g_CP0(6) And 31&) Then g_CP0(1) = 31&
            End If
            CPU_SetGPR32 rt, g_CP0(rd)

        Case 4, 5 ' MTC0, DMTC0
            Select Case rd
                Case 1, 15 ' Random, PRId (읽기 전용)
                Case 6 ' Wired (쓰기 시 Random을 31로 리셋)
                    g_CP0(6) = g_GPR_Lo(rt) And 31&
                    g_CP0(1) = 31&
                Case 11 ' Compare (쓰기 시 IP7 클리어)
                    g_CP0(11) = g_GPR_Lo(rt)
                    g_CP0(13) = g_CP0(13) And (Not &H8000&)
                Case 13 ' Cause (IP0/IP1만 쓰기 가능)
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
                    UpdateTLBActiveFlag
                Case 6 ' TLBWR
                    idx = g_CP0(1) And 31&
                    g_TLB(idx).PageMask = g_CP0(5)
                    g_TLB(idx).EntryHi = g_CP0(10)
                    g_TLB(idx).EntryLo0 = g_CP0(2)
                    g_TLB(idx).EntryLo1 = g_CP0(3)
                    UpdateTLBActiveFlag
                Case 8 ' TLBP
                    g_CP0(0) = &H80000000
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
                        g_PC = g_CP0(30)
                        g_CP0(12) = g_CP0(12) And (Not &H4&)
                    Else
                        g_PC = g_CP0(14)
                        g_CP0(12) = g_CP0(12) And (Not &H2&)
                    End If
                    g_NextPC = AddU32(g_PC, 4&)
                    g_NextDelaySlot = False
                    g_LLBit = 0
            End Select
    End Select
End Sub

' --- 비정렬 32비트 로드/스토어 (Big-Endian) ---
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
    WriteBE32Arr b, 0, g_GPR_Hi(rt): WriteBE32Arr b, 4, g_GPR_Lo(rt)
    off = addr And 7&
    For i = 0 To 7 - off
        b(i) = MemReadU8(AddU32(addr, i))
    Next i
    CPU_SetGPR64 rt, ReadBE32Arr(b, 0), ReadBE32Arr(b, 4)
End Sub

Private Sub ExecLDR(ByVal rt As Long, ByVal addr As Long)
    Dim off As Long, i As Long, baseA As Long, b(0 To 7) As Byte
    WriteBE32Arr b, 0, g_GPR_Hi(rt): WriteBE32Arr b, 4, g_GPR_Lo(rt)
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

