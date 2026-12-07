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
Public g_CpuCountStep As Long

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

' --- 디버거 브레이크포인트 및 미구현 Opcode 링 로그 ---
Public g_BP_Enabled As Boolean
Public g_BP_Addr As Long
Public g_BP_Hit As Boolean
Public g_BP_SkipFirst As Boolean
Public g_BreakOnUnk As Boolean
Public g_UnkLogPC(0 To 31) As Long
Public g_UnkLogInst(0 To 31) As Long
Public g_UnkLogCount As Long

Public g_CpuCountStepOverride As Long ' 0=자동, 1~4=강제
Public g_IntrCount As Long
Public g_NonIntrExcCount As Long
Public g_ExcLogCount As Long
Public g_ExcLogCode(0 To 15) As Long
Public g_ExcLogPC(0 To 15) As Long
Public g_ExcLogBadVAddr(0 To 15) As Long
Public g_ExcLogStatus(0 To 15) As Long
Public g_UnkLogHits(0 To 31) As Long

Public Sub CPU_ApplyCountStep()
    If g_CpuCountStepOverride >= 1& And g_CpuCountStepOverride <= 4& Then
        g_CpuCountStep = g_CpuCountStepOverride
    ElseIf left$(g_RomInfo.GameID, 3) = "NWR" Then
        g_CpuCountStep = 3&
    Else
        g_CpuCountStep = 2&
    End If
End Sub

Public Sub CPU_ClearDiagLogs()
    g_UnkLogCount = 0
    Erase g_UnkLogPC
    Erase g_UnkLogInst
    Erase g_UnkLogHits
    g_ExcLogCount = 0
    g_NonIntrExcCount = 0
    Erase g_ExcLogCode
    Erase g_ExcLogPC
    Erase g_ExcLogBadVAddr
    Erase g_ExcLogStatus
End Sub

Public Sub CPU_LogUnknownOp(ByVal curPC As Long, ByVal inst As Long)
    Dim i As Long
    g_UnknownOpCount = g_UnknownOpCount + 1
    For i = 0 To g_UnkLogCount - 1
        If g_UnkLogPC(i) = curPC And g_UnkLogInst(i) = inst Then
            g_UnkLogHits(i) = g_UnkLogHits(i) + 1
            Exit Sub
        End If
    Next i
    If g_UnkLogCount < 32 Then
        g_UnkLogPC(g_UnkLogCount) = curPC
        g_UnkLogInst(g_UnkLogCount) = inst
        g_UnkLogHits(g_UnkLogCount) = 1
        g_UnkLogCount = g_UnkLogCount + 1
    End If
    If g_UnknownOpCount <= 10 Then
        Debug.Print "Unknown Op at " & Hex32(curPC) & " : " & Hex32(inst)
    End If
End Sub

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
    g_LastTLB = 0&

    ' 웨이브레이스 64(NWR) = +3, 그 외 표준 = +2
    If left$(g_RomInfo.GameID, 3) = "NWR" Then
        g_CpuCountStep = 3&
    Else
        g_CpuCountStep = 2&
    End If

    g_TotalInsts = 0#
    g_ExceptionCount = 0
    g_UnknownOpCount = 0

    g_BP_Hit = False
    g_BP_SkipFirst = False
    g_UnkLogCount = 0
    Erase g_UnkLogPC
    Erase g_UnkLogInst

    FPU_Reset
    
    g_CpuCountStepOverride = 0&
    CPU_ApplyCountStep
    g_IntrCount = 0
    CPU_ClearDiagLogs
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

    If (g_CP0(12) And &H2&) = 0 Then
        If inDelaySlot Then
            g_CP0(14) = SubU32(curPC, 4&)
            g_CP0(13) = g_CP0(13) Or &H80000000
        Else
            g_CP0(14) = curPC
            g_CP0(13) = g_CP0(13) And &H7FFFFFFF
        End If
    End If

    g_CP0(13) = (g_CP0(13) And &HCF00FF83) Or SHL32(excCode And &H1F&, 2) Or SHL32(copErr And 3&, 28)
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
    
    Dim eIdx As Long
    If excCode = 0& Then
        g_IntrCount = g_IntrCount + 1
    Else
        g_NonIntrExcCount = g_NonIntrExcCount + 1
        eIdx = g_ExcLogCount And 15&
        g_ExcLogCode(eIdx) = excCode
        g_ExcLogPC(eIdx) = curPC
        g_ExcLogBadVAddr(eIdx) = g_CP0(8)
        g_ExcLogStatus(eIdx) = g_CP0(12)
        g_ExcLogCount = g_ExcLogCount + 1
    End If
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
''''
' =============================================================================
' 슬라이스 실행 디스패처 (일반 60fps 고속 경로 vs. 브레이크포인트 디버그 경로 분리)
' =============================================================================
Public Sub CPU_RunSlice(ByVal instCount As Long)
    If instCount <= 0& Then Exit Sub
    If g_BP_Enabled Or g_BreakOnUnk Then
        CPU_RunSlice_Debug instCount
    Else
        CPU_RunSlice_Fast instCount
    End If
End Sub

' --- 브레이크포인트 / 미구현 정지 활성 시에만 호출되는 디버그 래퍼 ---
Private Sub CPU_RunSlice_Debug(ByVal instCount As Long)
    Dim k As Long
    Dim prevUnk As Long

    For k = 1 To instCount
        If g_BP_Enabled Then
            If g_PC = g_BP_Addr Then
                If g_BP_SkipFirst Then
                    g_BP_SkipFirst = False
                Else
                    g_BP_Hit = True
                    Exit Sub
                End If
            Else
                g_BP_SkipFirst = False
            End If
        End If

        prevUnk = g_UnknownOpCount
        CPU_RunSlice_Fast 1&

        If g_BreakOnUnk And (g_UnknownOpCount <> prevUnk) Then
            g_BP_Hit = True
            Exit Sub
        End If
    Next k
End Sub

' =============================================================================
' 고속 슬라이스 실행 루프 (BP 검사 제거 + b0..b3 직접 디코딩 + Count/Compare 캐시)
' =============================================================================
Private Sub CPU_RunSlice_Fast(ByVal instCount As Long)
    Dim k As Long
    Dim stepCnt As Long
    Dim curPC As Long
    Dim curDelay As Boolean
    Dim inst As Long
    Dim phys As Long, b0 As Long, b1 As Long, b2 As Long, b3 As Long
    Dim op As Long, rs As Long, rt As Long, rd As Long, sa As Long, fn As Long
    Dim imm16 As Long, sImm As Long, addr As Long, target As Long
    Dim rHi As Long, rLo As Long, tmp As Long
    Dim cond As Boolean
    Dim curCount As Long, cmpVal As Long, oldCount As Long
    Dim cDiff As Double
    Dim remInsts As Long, skipInsts As Long

    stepCnt = g_CpuCountStep
    If stepCnt <= 0& Then stepCnt = 2&

    ' COP0 Count / Compare 지역 변수 캐시
    curCount = g_CP0(9)
    cmpVal = g_CP0(11)

    For k = 1 To instCount
        ' 0. 32명령어마다 유휴 스레드(BEQ $0,$0,-1 / J self + NOP) 감지 시 고속 스킵
        '    (k And 31&) = 0& -> instCount = 1 스텝 실행 시 개입하지 않음
        If (k And 31&) = 0& Then
            If Not g_NextDelaySlot Then
                If (g_CP0(12) And g_CP0(13) And &HFF00&) = 0 Then
                    If (g_PC And &HC0000000) = &H80000000 Then
                        phys = g_PC And &H1FFFFFFF
                        If phys < RDRAM_ALLOC_SIZE - 7 Then
                            If g_RDRAM(phys + 4) = 0 And g_RDRAM(phys + 5) = 0 And _
                               g_RDRAM(phys + 6) = 0 And g_RDRAM(phys + 7) = 0 Then
                                b0 = g_RDRAM(phys): b1 = g_RDRAM(phys + 1)
                                b2 = g_RDRAM(phys + 2): b3 = g_RDRAM(phys + 3)

                                cond = (b0 = &H10& And b1 = 0& And b2 = &HFF& And b3 = &HFF&)
                                If Not cond Then
                                    If (b0 And &HFC&) = &H8& Then
                                        target = (g_PC And &HF0000000) Or ((b0 And 3&) * &H4000000) Or _
                                                 (b1 * &H40000) Or (b2 * &H400&) Or (b3 * 4&)
                                        cond = (target = g_PC)
                                    End If
                                End If

                                If cond Then
                                    remInsts = instCount - k + 1
                                    cDiff = U32ToDbl(cmpVal) - U32ToDbl(curCount)
                                    If cDiff <= 0# Then cDiff = cDiff + TWO_POW_32
                                    If (CDbl(remInsts) * CDbl(stepCnt)) < cDiff Then
                                        curCount = AddU32(curCount, remInsts * stepCnt)
                                        g_CP0(9) = curCount
                                        g_TotalInsts = g_TotalInsts + CDbl(instCount)
                                        Exit Sub
                                    ElseIf cDiff > CDbl(stepCnt * 2&) Then
                                        skipInsts = CLng(Int((cDiff - CDbl(stepCnt)) / CDbl(stepCnt)))
                                        If skipInsts > 1 And skipInsts < remInsts Then
                                            curCount = AddU32(curCount, (skipInsts - 1&) * stepCnt)
                                            k = k + skipInsts - 1&
                                        End If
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

        ' 2. 인라인 KSEG0/KSEG1 명령어 바이트(b0..b3) 직접 인출
        curPC = g_PC
        curDelay = g_NextDelaySlot
        If (curPC And &HC0000000) = &H80000000 Then
            phys = curPC And &H1FFFFFFF
            If phys < RDRAM_ALLOC_SIZE - 3 Then
                b0 = g_RDRAM(phys)
                b1 = g_RDRAM(phys + 1)
                b2 = g_RDRAM(phys + 2)
                b3 = g_RDRAM(phys + 3)
            Else
                inst = MemRead32(curPC)
                If inst < 0 Then
                    b0 = ((inst And &H7F000000) \ &H1000000) Or &H80&
                Else
                    b0 = (inst And &H7F000000) \ &H1000000
                End If
                b1 = (inst And &HFF0000) \ &H10000
                b2 = (inst And &HFF00&) \ &H100&
                b3 = inst And &HFF&
            End If
        Else
            inst = MemRead32(curPC)
            If inst < 0 Then
                b0 = ((inst And &H7F000000) \ &H1000000) Or &H80&
            Else
                b0 = (inst And &H7F000000) \ &H1000000
            End If
            b1 = (inst And &HFF0000) \ &H10000
            b2 = (inst And &HFF00&) \ &H100&
            b3 = inst And &HFF&
        End If

        ' 3. PC 및 캐시된 COP0 Count 증가 (NWR=+3, 표준=+2)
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

        oldCount = curCount
#If NATIVE_FAST Then
        curCount = oldCount + stepCnt
        tmp = cmpVal - oldCount
        If (tmp And &HFFFFFFF8) = 0& Then
            If tmp >= 1& And tmp <= stepCnt Then
                g_CP0(13) = g_CP0(13) Or &H8000&
            End If
        End If
#Else
        If oldCount < (&H7FFFFFFF - stepCnt) Then
            curCount = oldCount + stepCnt
        Else
            curCount = AddU32(oldCount, stepCnt)
        End If
        If ((cmpVal Xor oldCount) And &HFFFFFFF8) = 0 Or _
           ((cmpVal Xor curCount) And &HFFFFFFF8) = 0 Then
            cDiff = U32ToDbl(cmpVal) - U32ToDbl(oldCount)
            If cDiff < 0# Then cDiff = cDiff + TWO_POW_32
            If cDiff >= 1# And cDiff <= CDbl(stepCnt) Then
                g_CP0(13) = g_CP0(13) Or &H8000&
            End If
        End If
#End If

        ' 4. NOP 빠른 스킵 후 b0..b3 직접 디코딩
        If (b0 Or b1 Or b2 Or b3) <> 0& Then
            op = b0 \ 4&
            rs = ((b0 And 3&) * 8&) Or (b1 \ 32&)
            rt = b1 And 31&
            imm16 = (b2 * 256&) Or b3
            If imm16 >= 32768 Then sImm = imm16 - 65536 Else sImm = imm16

            Select Case op
                Case 0 ' SPECIAL
                    rd = b2 \ 8&
                    sa = ((b2 And 7&) * 4&) Or (b3 \ 64&)
                    fn = b3 And 63&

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

                        Case 0 ' SLL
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

                        Case 9 ' JALR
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

                        Case 2 ' SRL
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

                        Case 3 ' SRA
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
                    g_NextPC = (g_PC And &HF0000000) Or ((b0 And 3&) * &H4000000) Or _
                               (b1 * &H40000) Or (b2 * &H400&) Or (b3 * 4&)
                    g_NextDelaySlot = True

                Case 3 ' JAL
                    target = (g_PC And &HF0000000) Or ((b0 And 3&) * &H4000000) Or _
                             (b1 * &H40000) Or (b2 * &H400&) Or (b3 * 4&)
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

                Case 16 ' COP0 (Count/Compare 캐시 양방향 동기화)
                    inst = (b0 * &H1000000) Or (b1 * &H10000) Or (b2 * &H100&) Or b3
                    g_CP0(9) = curCount
                    ExecCOP0 inst, rs, rt
                    curCount = g_CP0(9)
                    cmpVal = g_CP0(11)

                Case 17 ' COP1 (FPU)
                    If (g_CP0(12) And &H20000000) = 0 Then
                        CPU_RaiseException 11&, curPC, curDelay, 1&
                    Else
                        inst = (b0 * &H1000000) Or (b1 * &H10000) Or (b2 * &H100&) Or b3
                        COP1_Execute inst
                    End If

                Case 20 ' BEQL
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

                Case 21 ' BNEL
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

                Case 32 ' LB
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

                Case 33 ' LH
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

                Case 35 ' LW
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

                Case 36 ' LBU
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

                Case 37 ' LHU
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

                Case 39 ' LWU (KSEG0/1 인라인 추가)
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
                        g_GPR_Hi(rt) = 0&
                        g_GPR_Lo(rt) = tmp
                    End If

                Case 40 ' SB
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

                Case 41 ' SH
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

                Case 43 ' SW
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

                Case 49 ' LWC1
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
#If NATIVE_FAST Then
                        FPU_LDC1 rt, g_GPR_Lo(rs) + sImm
#Else
                        FPU_LDC1 rt, AddU32(g_GPR_Lo(rs), sImm)
#End If
                    End If

                Case 55 ' LD
#If NATIVE_FAST Then
                    addr = g_GPR_Lo(rs) + sImm
#Else
                    addr = AddU32(g_GPR_Lo(rs), sImm)
#End If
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

                Case 57 ' SWC1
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
#If NATIVE_FAST Then
                        FPU_SDC1 rt, g_GPR_Lo(rs) + sImm
#Else
                        FPU_SDC1 rt, AddU32(g_GPR_Lo(rs), sImm)
#End If
                    End If

                Case 63 ' SD
#If NATIVE_FAST Then
                    addr = g_GPR_Lo(rs) + sImm
#Else
                    addr = AddU32(g_GPR_Lo(rs), sImm)
#End If
                    MemWrite64 addr, g_GPR_Hi(rt), g_GPR_Lo(rt)

                Case Else
                    If (b0 And &H80&) <> 0 Then
                        inst = (((b0 And &H7F&) * &H1000000) Or &H80000000) Or (b1 * &H10000) Or (b2 * &H100&) Or b3
                    Else
                        inst = (b0 * &H1000000) Or (b1 * &H10000) Or (b2 * &H100&) Or b3
                    End If
                    CPU_LogUnknownOp curPC, inst
            End Select
        End If
    Next k

    ' 슬라이스 종료 시 캐시된 Count 기록
    g_CP0(9) = curCount
    g_TotalInsts = g_TotalInsts + CDbl(instCount)
End Sub

'''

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
        Case 0: CPU_DoBranch isNeg, False, target
        Case 1: CPU_DoBranch Not isNeg, False, target
        Case 2: CPU_DoBranch isNeg, True, target
        Case 3: CPU_DoBranch Not isNeg, True, target
        Case 16
            CPU_SetGPR32 31&, AddU32(g_PC, 4&)
            CPU_DoBranch isNeg, False, target
        Case 17
            CPU_SetGPR32 31&, AddU32(g_PC, 4&)
            CPU_DoBranch Not isNeg, False, target
        Case 18
            CPU_SetGPR32 31&, AddU32(g_PC, 4&)
            CPU_DoBranch isNeg, True, target
        Case 19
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
                Case 6
                    g_CP0(6) = g_GPR_Lo(rt) And 31&
                    g_CP0(1) = 31&
                Case 11
                    g_CP0(11) = g_GPR_Lo(rt)
                    g_CP0(13) = g_CP0(13) And (Not &H8000&)
                Case 13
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

