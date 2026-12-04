Attribute VB_Name = "modMemory"
Option Explicit

' --- RDRAM 크기 (내부 배열 8MB 확보, OS 보고 크기 기본 4MB - SM64 표준) ---
Public Const RDRAM_ALLOC_SIZE As Long = &H800000
Public Const RDRAM_REPORTED_SIZE As Long = &H400000

' --- 물리 메모리 버퍼 ---
Public g_RDRAM() As Byte          ' 0x00000000 - 0x007FFFFF (8MB)
Public g_SP_DMEM(0 To &HFFF&) As Byte   ' 0x04000000 - 0x04000FFF (4KB)
Public g_SP_IMEM(0 To &HFFF&) As Byte   ' 0x04001000 - 0x04001FFF (4KB)
Public g_PIF_ROM(0 To &H7BF&) As Byte   ' 0x1FC00000 - 0x1FC007BF (1984B)
Public g_PIF_RAM(0 To &H3F&) As Byte    ' 0x1FC007C0 - 0x1FC007FF (64B)

' --- MI (MIPS Interface) 인터럽트 플래그 ---
Public Const MI_INTR_SP As Long = &H1&
Public Const MI_INTR_SI As Long = &H2&
Public Const MI_INTR_AI As Long = &H4&
Public Const MI_INTR_VI As Long = &H8&
Public Const MI_INTR_PI As Long = &H10&
Public Const MI_INTR_DP As Long = &H20&

Public g_MI_Mode As Long
Public g_MI_Version As Long
Public g_MI_Intr As Long
Public g_MI_IntrMask As Long

' --- SP (RSP Interface) ---
Public g_SP_MemAddr As Long
Public g_SP_DramAddr As Long
Public g_SP_RdLen As Long
Public g_SP_WrLen As Long
Public g_SP_Status As Long
Public g_SP_Semaphore As Long
Public g_SP_PC As Long

' --- DPC (RDP Command Interface) ---
Public g_DPC_Start As Long
Public g_DPC_End As Long
Public g_DPC_Current As Long
Public g_DPC_Status As Long
Public g_DPC_Clock As Long
Public g_DPC_BufBusy As Long
Public g_DPC_PipeBusy As Long
Public g_DPC_TMEM As Long

' --- VI (Video Interface) ---
Public g_VI_Status As Long
Public g_VI_Origin As Long
Public g_VI_Width As Long
Public g_VI_Intr As Long
Public g_VI_Current As Long
Public g_VI_Burst As Long
Public g_VI_VSync As Long
Public g_VI_HSync As Long
Public g_VI_Leap As Long
Public g_VI_HStart As Long
Public g_VI_VStart As Long
Public g_VI_VBurst As Long
Public g_VI_XScale As Long
Public g_VI_YScale As Long

' --- AI (Audio Interface) ---
Public g_AI_DramAddr As Long
Public g_AI_Len As Long
Public g_AI_Control As Long
Public g_AI_Status As Long
Public g_AI_DacRate As Long
Public g_AI_BitRate As Long

' --- PI (Peripheral Interface) ---
Public g_PI_DramAddr As Long
Public g_PI_CartAddr As Long
Public g_PI_RdLen As Long
Public g_PI_WrLen As Long
Public g_PI_Status As Long
Public g_PI_BsdDom1Lat As Long
Public g_PI_BsdDom1Pwd As Long
Public g_PI_BsdDom1Pgs As Long
Public g_PI_BsdDom1Rls As Long

' --- RI (RDRAM Interface) & SI (Serial Interface) ---
Public g_RI_Regs(0 To 7) As Long
Public g_SI_DramAddr As Long
Public g_SI_Status As Long

Public g_MI_Pending As Boolean
Public g_SP_StartCount As Long

' --- 메모리 및 MMIO 초기화 ---
Public Sub Mem_Reset()
    Dim i As Long

    ReDim g_RDRAM(0 To RDRAM_ALLOC_SIZE - 1)
    Erase g_SP_DMEM
    Erase g_SP_IMEM
    Erase g_PIF_ROM
    Erase g_PIF_RAM

    g_MI_Mode = 0
    g_MI_Version = &H2020102
    g_MI_Intr = 0
    g_MI_IntrMask = 0

    g_SP_MemAddr = 0
    g_SP_DramAddr = 0
    g_SP_RdLen = 0
    g_SP_WrLen = 0
    g_SP_Status = &H1&      ' SP_STATUS_HALT = 1 (초기 정지 상태)
    g_SP_Semaphore = 0
    g_SP_PC = 0

    g_DPC_Start = 0: g_DPC_End = 0: g_DPC_Current = 0
    g_DPC_Status = 0: g_DPC_Clock = 0: g_DPC_BufBusy = 0
    g_DPC_PipeBusy = 0: g_DPC_TMEM = 0

    g_VI_Status = 0: g_VI_Origin = 0: g_VI_Width = 0
    g_VI_Intr = &H3FF&: g_VI_Current = 0
    g_VI_Burst = 0: g_VI_VSync = 0: g_VI_HSync = 0
    g_VI_Leap = 0: g_VI_HStart = 0: g_VI_VStart = 0
    g_VI_VBurst = 0: g_VI_XScale = 0: g_VI_YScale = 0

    g_AI_DramAddr = 0: g_AI_Len = 0: g_AI_Control = 0
    g_AI_Status = 0: g_AI_DacRate = 0: g_AI_BitRate = 0

    g_PI_DramAddr = 0: g_PI_CartAddr = 0
    g_PI_RdLen = 0: g_PI_WrLen = 0: g_PI_Status = 0

    For i = 0 To 7
        g_RI_Regs(i) = 0
    Next i
    g_RI_Regs(0) = &HE&     ' RI_MODE
    g_RI_Regs(1) = &H40&    ' RI_CONFIG
    g_RI_Regs(3) = &H14&    ' RI_SELECT (RDRAM 초기화 완료 상태)

    g_SI_DramAddr = 0
    g_SI_Status = 0
    g_MI_Pending = False
    g_SP_StartCount = 0
End Sub

' --- 가상 주소 -> 물리 주소 변환 ---
Public Function VirtToPhys(ByVal vaddr As Long) As Long
    Dim i As Long
    Dim pairMask As Long, vpnMask As Long, offsetMask As Long, oddBit As Long
    Dim entryLo As Long, isGlobal As Boolean, curAsid As Long

    ' 빠른 경로: KSEG0 (0x80000000-0x9FFFFFFF) / KSEG1 (0xA0000000-0xBFFFFFFF)
    If (vaddr And &HC0000000) = &H80000000 Then
        VirtToPhys = vaddr And &H1FFFFFFF
        Exit Function
    End If
   
   '＇＇＇＇＇＇＇추가
    Static lastTlb As Long
    Dim checkOrder As Long

    curAsid = g_CP0(10) And &HFF&
    For checkOrder = 0 To 31
        If checkOrder = 0 Then
            i = lastTlb
        ElseIf checkOrder <= lastTlb Then
            i = checkOrder - 1
        Else
            i = checkOrder
        End If

        pairMask = (g_TLB(i).PageMask And &H1FFE000) Or &H1FFF&
        vpnMask = Not pairMask
        If (vaddr And vpnMask) = (g_TLB(i).EntryHi And vpnMask) Then
            isGlobal = ((g_TLB(i).EntryLo0 And 1&) <> 0) And ((g_TLB(i).EntryLo1 And 1&) <> 0)
            If isGlobal Or ((g_TLB(i).EntryHi And &HFF&) = curAsid) Then
                offsetMask = pairMask \ 2&
                oddBit = offsetMask + 1&
                If (vaddr And oddBit) <> 0 Then
                    entryLo = g_TLB(i).EntryLo1
                Else
                    entryLo = g_TLB(i).EntryLo0
                End If
                If (entryLo And 2&) <> 0 Then
                    lastTlb = i
                    VirtToPhys = (SHL32(entryLo And &H3FFFFFC0, 6) And (Not offsetMask)) Or (vaddr And offsetMask)
                    Exit Function
                End If
            End If
        End If
    Next checkOrder
    '＇＇＇＇＇＇＇＇＇＇＇
    ' KUSEG / KSEG2: VR4300 TLB 32엔트리 조회
    curAsid = g_CP0(10) And &HFF&
    For i = 0 To 31
        pairMask = (g_TLB(i).PageMask And &H1FFE000) Or &H1FFF&
        vpnMask = Not pairMask
        If (vaddr And vpnMask) = (g_TLB(i).EntryHi And vpnMask) Then
            isGlobal = ((g_TLB(i).EntryLo0 And 1&) <> 0) And ((g_TLB(i).EntryLo1 And 1&) <> 0)
            If isGlobal Or ((g_TLB(i).EntryHi And &HFF&) = curAsid) Then
                offsetMask = pairMask \ 2&
                oddBit = offsetMask + 1&
                If (vaddr And oddBit) <> 0 Then
                    entryLo = g_TLB(i).EntryLo1
                Else
                    entryLo = g_TLB(i).EntryLo0
                End If
                If (entryLo And 2&) <> 0 Then ' Valid 비트(V=1) 확인
                    VirtToPhys = (SHL32(entryLo And &H3FFFFFC0, 6) And (Not offsetMask)) Or (vaddr And offsetMask)
                    Exit Function
                End If
            End If
        End If
    Next i

    VirtToPhys = vaddr And &H1FFFFFFF
End Function

' --- 인터럽트 제어 (3단계에서 CPU COP0 Cause IP2와 연동) ---
Public Sub MI_UpdatePending()
    g_MI_Pending = ((g_MI_Intr And g_MI_IntrMask) <> 0)
    If g_MI_Pending Then
        g_CP0(13) = g_CP0(13) Or &H400&
    Else
        g_CP0(13) = g_CP0(13) And (Not &H400&)
    End If
End Sub

Public Sub MI_SetInterrupt(ByVal mask As Long)
    g_MI_Intr = g_MI_Intr Or mask
    MI_UpdatePending
End Sub

Public Sub MI_ClearInterrupt(ByVal mask As Long)
    g_MI_Intr = g_MI_Intr And (Not mask)
    MI_UpdatePending
End Sub

Public Function MI_HasPendingInterrupt() As Boolean
    MI_HasPendingInterrupt = g_MI_Pending
End Function
' --- Big-Endian 배열 유틸리티 (오버플로우 안전) ---
Public Function ReadBE16Arr(ByRef buf() As Byte, ByVal offset As Long) As Long
    ReadBE16Arr = (CLng(buf(offset)) * &H100&) Or CLng(buf(offset + 1))
End Function

Public Function ReadBE32Arr(ByRef buf() As Byte, ByVal offset As Long) As Long
    Dim b0 As Long, b1 As Long, b2 As Long, b3 As Long
    b0 = buf(offset)
    b1 = buf(offset + 1)
    b2 = buf(offset + 2)
    b3 = buf(offset + 3)
    If (b0 And &H80&) <> 0 Then
        ReadBE32Arr = (((b0 And &H7F&) * &H1000000) Or &H80000000) Or (b1 * &H10000) Or (b2 * &H100&) Or b3
    Else
        ReadBE32Arr = (b0 * &H1000000) Or (b1 * &H10000) Or (b2 * &H100&) Or b3
    End If
End Function

Public Sub WriteBE16Arr(ByRef buf() As Byte, ByVal offset As Long, ByVal val As Long)
    buf(offset) = (val And &HFF00&) \ &H100&
    buf(offset + 1) = val And &HFF&
End Sub

Public Sub WriteBE32Arr(ByRef buf() As Byte, ByVal offset As Long, ByVal val As Long)
    If val < 0 Then
        buf(offset) = ((val And &H7F000000) \ &H1000000) Or &H80&
    Else
        buf(offset) = (val And &H7F000000) \ &H1000000
    End If
    buf(offset + 1) = (val And &HFF0000) \ &H10000
    buf(offset + 2) = (val And &HFF00&) \ &H100&
    buf(offset + 3) = val And &HFF&
End Sub

' =============================================================================
' 통합 메모리 읽기 API (8 / 16 / 32 / 64비트)
' =============================================================================
Public Function MemReadU8(ByVal vaddr As Long) As Long
    Dim phys As Long
    Dim romOff As Long
    phys = VirtToPhys(vaddr)

    ' 빠른 경로: RDRAM
    If phys >= 0 And phys < RDRAM_ALLOC_SIZE Then
        MemReadU8 = g_RDRAM(phys)
        Exit Function
    End If

    If phys >= &H10000000 And phys < &H1FC00000 Then
        romOff = phys - &H10000000
        If romOff < g_RomInfo.RomSize Then MemReadU8 = g_ROM(romOff)
    ElseIf phys >= &H4000000 And phys < &H4001000 Then
        MemReadU8 = g_SP_DMEM(phys And &HFFF&)
    ElseIf phys >= &H4001000 And phys < &H4002000 Then
        MemReadU8 = g_SP_IMEM(phys And &HFFF&)
    ElseIf phys >= &H1FC007C0 And phys < &H1FC00800 Then
        MemReadU8 = g_PIF_RAM(phys - &H1FC007C0)
    ElseIf phys >= &H1FC00000 And phys < &H1FC007C0 Then
        MemReadU8 = g_PIF_ROM(phys - &H1FC00000)
    Else
        ' MMIO 영역 바이트 읽기는 32비트 읽기에서 해당 바이트 추출
        Dim w As Long, shiftByte As Long
        w = MemRead32(vaddr And &HFFFFFFFC)
        shiftByte = 3 - (phys And 3&)
        Select Case shiftByte
            Case 3: MemReadU8 = IIf(w < 0, ((w And &H7F000000) \ &H1000000) Or &H80&, (w And &H7F000000) \ &H1000000)
            Case 2: MemReadU8 = (w And &HFF0000) \ &H10000
            Case 1: MemReadU8 = (w And &HFF00&) \ &H100&
            Case 0: MemReadU8 = w And &HFF&
        End Select
    End If
End Function

Public Function MemReadU16(ByVal vaddr As Long) As Long
    Dim phys As Long
    Dim romOff As Long
    phys = VirtToPhys(vaddr) And &HFFFFFFFE

    If phys >= 0 And phys < RDRAM_ALLOC_SIZE - 1 Then
        MemReadU16 = ReadBE16Arr(g_RDRAM, phys)
        Exit Function
    End If

    If phys >= &H10000000 And phys < &H1FC00000 Then
        romOff = phys - &H10000000
        If romOff + 1 < g_RomInfo.RomSize Then MemReadU16 = ReadBE16Arr(g_ROM, romOff)
    ElseIf phys >= &H4000000 And phys < &H4001000 Then
        MemReadU16 = ReadBE16Arr(g_SP_DMEM, phys And &HFFF&)
    ElseIf phys >= &H4001000 And phys < &H4002000 Then
        MemReadU16 = ReadBE16Arr(g_SP_IMEM, phys And &HFFF&)
    ElseIf phys >= &H1FC007C0 And phys < &H1FC00800 Then
        MemReadU16 = ReadBE16Arr(g_PIF_RAM, phys - &H1FC007C0)
    Else
        MemReadU16 = (MemReadU8(vaddr) * &H100&) Or MemReadU8(vaddr + 1)
    End If
End Function

Public Function MemRead32(ByVal vaddr As Long) As Long
    Dim phys As Long
    Dim romOff As Long
    phys = VirtToPhys(vaddr) And &HFFFFFFFC

    ' 1. RDRAM (가장 빈번한 경로)
    If phys >= 0 And phys < RDRAM_ALLOC_SIZE - 3 Then
        MemRead32 = ReadBE32Arr(g_RDRAM, phys)
        Exit Function
    End If

    ' 2. Cartridge ROM (0x10000000 - 0x1FBFFFFF)
    If phys >= &H10000000 And phys < &H1FC00000 Then
        romOff = phys - &H10000000
        If romOff + 3 < g_RomInfo.RomSize Then
            MemRead32 = ReadBE32Arr(g_ROM, romOff)
        End If
        Exit Function
    End If

    ' 3. SP DMEM / IMEM
    If phys >= &H4000000 And phys < &H4001000 Then
        MemRead32 = ReadBE32Arr(g_SP_DMEM, phys And &HFFF&)
        Exit Function
    ElseIf phys >= &H4001000 And phys < &H4002000 Then
        MemRead32 = ReadBE32Arr(g_SP_IMEM, phys And &HFFF&)
        Exit Function
    End If

    ' 4. PIF RAM / PIF ROM
    If phys >= &H1FC007C0 And phys < &H1FC00800 Then
        MemRead32 = ReadBE32Arr(g_PIF_RAM, phys - &H1FC007C0)
        Exit Function
    ElseIf phys >= &H1FC00000 And phys < &H1FC007C0 Then
        MemRead32 = ReadBE32Arr(g_PIF_ROM, phys - &H1FC00000)
        Exit Function
    End If

    ' 5. MMIO 레지스터 맵 (0x04040000 ~ 0x048FFFFF)
    Select Case (phys And &HFFF00000)
        Case &H4000000  ' SP 레지스터
            MemRead32 = SP_Read32(phys)
        Case &H4100000  ' DPC 레지스터
            MemRead32 = DPC_Read32(phys)
        Case &H4300000  ' MI 레지스터
            MemRead32 = MI_Read32(phys)
        Case &H4400000  ' VI 레지스터
            MemRead32 = VI_Read32(phys)
        Case &H4500000  ' AI 레지스터
            MemRead32 = AI_Read32(phys)
        Case &H4600000  ' PI 레지스터
            MemRead32 = PI_Read32(phys)
        Case &H4700000  ' RI 레지스터
            MemRead32 = RI_Read32(phys)
        Case &H4800000  ' SI 레지스터
            MemRead32 = SI_Read32(phys)
        Case Else
            MemRead32 = 0
    End Select
End Function

Public Sub MemRead64(ByVal vaddr As Long, ByRef outHi As Long, ByRef outLo As Long)
    ' Big-Endian: 상위 32비트가 낮은 주소, 하위 32비트가 +4 주소
    Dim aligned As Long
    aligned = vaddr And &HFFFFFFF8
    outHi = MemRead32(aligned)
    outLo = MemRead32(aligned + 4&)
End Sub

' =============================================================================
' 통합 메모리 쓰기 API (8 / 16 / 32 / 64비트)
' =============================================================================
Public Sub MemWrite8(ByVal vaddr As Long, ByVal val As Long)
    Dim phys As Long
    phys = VirtToPhys(vaddr)

    If phys >= 0 And phys < RDRAM_ALLOC_SIZE Then
        g_RDRAM(phys) = val And &HFF&
    ElseIf phys >= &H4000000 And phys < &H4001000 Then
        g_SP_DMEM(phys And &HFFF&) = val And &HFF&
    ElseIf phys >= &H4001000 And phys < &H4002000 Then
        g_SP_IMEM(phys And &HFFF&) = val And &HFF&
    ElseIf phys >= &H1FC007C0 And phys < &H1FC00800 Then
        g_PIF_RAM(phys - &H1FC007C0) = val And &HFF&
    End If
End Sub

Public Sub MemWrite16(ByVal vaddr As Long, ByVal val As Long)
    Dim phys As Long
    phys = VirtToPhys(vaddr) And &HFFFFFFFE

    If phys >= 0 And phys < RDRAM_ALLOC_SIZE - 1 Then
        WriteBE16Arr g_RDRAM, phys, val
    ElseIf phys >= &H4000000 And phys < &H4001000 Then
        WriteBE16Arr g_SP_DMEM, phys And &HFFF&, val
    ElseIf phys >= &H4001000 And phys < &H4002000 Then
        WriteBE16Arr g_SP_IMEM, phys And &HFFF&, val
    ElseIf phys >= &H1FC007C0 And phys < &H1FC00800 Then
        WriteBE16Arr g_PIF_RAM, phys - &H1FC007C0, val
    End If
End Sub

Public Sub MemWrite32(ByVal vaddr As Long, ByVal val As Long)
    Dim phys As Long
    phys = VirtToPhys(vaddr) And &HFFFFFFFC

    ' 1. RDRAM
    If phys >= 0 And phys < RDRAM_ALLOC_SIZE - 3 Then
        WriteBE32Arr g_RDRAM, phys, val
        Exit Sub
    End If

    ' 2. SP DMEM / IMEM
    If phys >= &H4000000 And phys < &H4001000 Then
        WriteBE32Arr g_SP_DMEM, phys And &HFFF&, val
        Exit Sub
    ElseIf phys >= &H4001000 And phys < &H4002000 Then
        WriteBE32Arr g_SP_IMEM, phys And &HFFF&, val
        Exit Sub
    End If

    ' 3. PIF RAM
    If phys >= &H1FC007C0 And phys < &H1FC00800 Then
        WriteBE32Arr g_PIF_RAM, phys - &H1FC007C0, val
        Exit Sub
    End If

    ' 4. MMIO 레지스터 맵
    Select Case (phys And &HFFF00000)
        Case &H4000000: SP_Write32 phys, val
        Case &H4100000: DPC_Write32 phys, val
        Case &H4300000: MI_Write32 phys, val
        Case &H4400000: VI_Write32 phys, val
        Case &H4500000: AI_Write32 phys, val
        Case &H4600000: PI_Write32 phys, val
        Case &H4700000: RI_Write32 phys, val
        Case &H4800000: SI_Write32 phys, val
    End Select
End Sub

Public Sub MemWrite64(ByVal vaddr As Long, ByVal inHi As Long, ByVal inLo As Long)
    Dim aligned As Long
    aligned = vaddr And &HFFFFFFF8
    MemWrite32 aligned, inHi
    MemWrite32 aligned + 4&, inLo
End Sub

' =============================================================================
' 개별 MMIO 레지스터 핸들러
' =============================================================================

' --- MI (MIPS Interface: 0x04300000) ---
Private Function MI_Read32(ByVal phys As Long) As Long
    Select Case (phys And &HFF&)
        Case &H0&: MI_Read32 = g_MI_Mode
        Case &H4&: MI_Read32 = g_MI_Version
        Case &H8&: MI_Read32 = g_MI_Intr
        Case &HC&: MI_Read32 = g_MI_IntrMask
    End Select
End Function

Private Sub MI_Write32(ByVal phys As Long, ByVal val As Long)
    Select Case (phys And &HFF&)
        Case &H0& ' MI_MODE
            g_MI_Mode = (g_MI_Mode And (Not &H7F&)) Or (val And &H7F&)
            If (val And &H80&) <> 0 Then g_MI_Mode = g_MI_Mode And (Not &H80&)
            If (val And &H100&) <> 0 Then g_MI_Mode = g_MI_Mode Or &H80&
            If (val And &H200&) <> 0 Then g_MI_Mode = g_MI_Mode And (Not &H100&)
            If (val And &H400&) <> 0 Then g_MI_Mode = g_MI_Mode Or &H100&
            If (val And &H800&) <> 0 Then MI_ClearInterrupt MI_INTR_DP
            If (val And &H1000&) <> 0 Then g_MI_Mode = g_MI_Mode And (Not &H200&)
            If (val And &H2000&) <> 0 Then g_MI_Mode = g_MI_Mode Or &H200&

        Case &HC& ' MI_INTR_MASK (비트 쌍으로 Clear/Set 제어)
            If (val And &H1&) <> 0 Then g_MI_IntrMask = g_MI_IntrMask And (Not MI_INTR_SP)
            If (val And &H2&) <> 0 Then g_MI_IntrMask = g_MI_IntrMask Or MI_INTR_SP
            If (val And &H4&) <> 0 Then g_MI_IntrMask = g_MI_IntrMask And (Not MI_INTR_SI)
            If (val And &H8&) <> 0 Then g_MI_IntrMask = g_MI_IntrMask Or MI_INTR_SI
            If (val And &H10&) <> 0 Then g_MI_IntrMask = g_MI_IntrMask And (Not MI_INTR_AI)
            If (val And &H20&) <> 0 Then g_MI_IntrMask = g_MI_IntrMask Or MI_INTR_AI
            If (val And &H40&) <> 0 Then g_MI_IntrMask = g_MI_IntrMask And (Not MI_INTR_VI)
            If (val And &H80&) <> 0 Then g_MI_IntrMask = g_MI_IntrMask Or MI_INTR_VI
            If (val And &H100&) <> 0 Then g_MI_IntrMask = g_MI_IntrMask And (Not MI_INTR_PI)
            If (val And &H200&) <> 0 Then g_MI_IntrMask = g_MI_IntrMask Or MI_INTR_PI
            If (val And &H400&) <> 0 Then g_MI_IntrMask = g_MI_IntrMask And (Not MI_INTR_DP)
            If (val And &H800&) <> 0 Then g_MI_IntrMask = g_MI_IntrMask Or MI_INTR_DP
            MI_UpdatePending
    End Select
    
    g_MI_Pending = ((g_MI_Intr And g_MI_IntrMask) <> 0)
End Sub

' --- SP (RSP Interface: 0x04040000 / 0x04080000) ---
Private Function SP_Read32(ByVal phys As Long) As Long
    If phys = &H4080000 Then
        SP_Read32 = g_SP_PC And &HFFF&
        Exit Function
    End If

    Select Case (phys And &HFF&)
        Case &H0&: SP_Read32 = g_SP_MemAddr
        Case &H4&: SP_Read32 = g_SP_DramAddr
        Case &H8&: SP_Read32 = g_SP_RdLen
        Case &HC&: SP_Read32 = g_SP_WrLen
        Case &H10&: SP_Read32 = g_SP_Status
        Case &H14&: SP_Read32 = 0 ' SP_DMA_FULL
        Case &H18&: SP_Read32 = 0 ' SP_DMA_BUSY
        Case &H1C& ' SP_SEMAPHORE (읽으면 자동으로 1로 잠금)
            SP_Read32 = g_SP_Semaphore
            g_SP_Semaphore = 1
    End Select
End Function

Private Sub SP_Write32(ByVal phys As Long, ByVal val As Long)
    If phys = &H4080000 Then
        g_SP_PC = val And &HFFF&
        Exit Sub
    End If

    Select Case (phys And &HFF&)
        Case &H0&: g_SP_MemAddr = val And &H1FFF&
        Case &H4&: g_SP_DramAddr = val And &HFFFFFF
        Case &H8& ' SP_RD_LEN (RDRAM -> DMEM/IMEM DMA)
            g_SP_RdLen = val
            ExecuteSPDMA True, val
        Case &HC& ' SP_WR_LEN (DMEM/IMEM -> RDRAM DMA)
            g_SP_WrLen = val
            ExecuteSPDMA False, val
        Case &H10& ' SP_STATUS
            If (val And &H1&) <> 0 Then g_SP_Status = g_SP_Status And (Not &H1&)     ' Clear Halt
            If (val And &H2&) <> 0 Then g_SP_Status = g_SP_Status Or &H1&            ' Set Halt
            If (val And &H4&) <> 0 Then g_SP_Status = g_SP_Status And (Not &H2&)     ' Clear Broke
            If (val And &H8&) <> 0 Then MI_ClearInterrupt MI_INTR_SP                 ' Clear Intr
            If (val And &H10&) <> 0 Then MI_SetInterrupt MI_INTR_SP                  ' Set Intr
            If (val And &H20&) <> 0 Then g_SP_Status = g_SP_Status And (Not &H20&)   ' Clear SStep
            If (val And &H40&) <> 0 Then g_SP_Status = g_SP_Status Or &H20&          ' Set SStep
            If (val And &H80&) <> 0 Then g_SP_Status = g_SP_Status And (Not &H40&)   ' Clear IntrOnBreak
            If (val And &H100&) <> 0 Then g_SP_Status = g_SP_Status Or &H40&         ' Set IntrOnBreak
            ' Signal 0~7 (비트 9~24)
            If (val And &H200&) <> 0 Then g_SP_Status = g_SP_Status And (Not &H80&)
            If (val And &H400&) <> 0 Then g_SP_Status = g_SP_Status Or &H80&
            If (val And &H800&) <> 0 Then g_SP_Status = g_SP_Status And (Not &H100&)
            If (val And &H1000&) <> 0 Then g_SP_Status = g_SP_Status Or &H100&
            If (val And &H2000&) <> 0 Then g_SP_Status = g_SP_Status And (Not &H200&)
            If (val And &H4000&) <> 0 Then g_SP_Status = g_SP_Status Or &H200&
            If (val And &H8000&) <> 0 Then g_SP_Status = g_SP_Status And (Not &H400&)
            If (val And &H10000) <> 0 Then g_SP_Status = g_SP_Status Or &H400&
            If (val And &H20000) <> 0 Then g_SP_Status = g_SP_Status And (Not &H800&)
            If (val And &H40000) <> 0 Then g_SP_Status = g_SP_Status Or &H800&
            If (val And &H80000) <> 0 Then g_SP_Status = g_SP_Status And (Not &H1000&)
            If (val And &H100000) <> 0 Then g_SP_Status = g_SP_Status Or &H1000&
            If (val And &H200000) <> 0 Then g_SP_Status = g_SP_Status And (Not &H2000&)
            If (val And &H400000) <> 0 Then g_SP_Status = g_SP_Status Or &H2000&
            If (val And &H800000) <> 0 Then g_SP_Status = g_SP_Status And (Not &H4000&)
            If (val And &H1000000) <> 0 Then g_SP_Status = g_SP_Status Or &H4000&

            ' 모든 플래그 반영 후 HALT가 해제된 상태일 때만 RSP HLE 실행
            If (val And &H1&) <> 0 And (g_SP_Status And &H1&) = 0 Then
                g_SP_StartCount = g_SP_StartCount + 1
                RSP_ExecuteTask
            End If
        Case &H1C& ' SP_SEMAPHORE
            g_SP_Semaphore = 0
    End Select
End Sub

Private Sub ExecuteSPDMA(ByVal dramToSp As Boolean, ByVal regVal As Long)
    Dim rowLen As Long, rowCount As Long, skip As Long
    Dim isImem As Boolean
    Dim spOff As Long, dramOff As Long
    Dim r As Long, i As Long

    rowLen = ((regVal And &HFFF&) Or 7&) + 1
    rowCount = ((regVal And &HFF000) \ &H1000&) + 1
    If regVal < 0 Then
        skip = ((regVal And &H7FF00000) \ &H100000) Or &H800&
    Else
        skip = (regVal And &H7FF00000) \ &H100000
    End If

    isImem = ((g_SP_MemAddr And &H1000&) <> 0)
    spOff = g_SP_MemAddr And &HFF8&
    dramOff = g_SP_DramAddr And &H7FFFF8

    For r = 0 To rowCount - 1
        For i = 0 To rowLen - 1
            If dramOff + i < RDRAM_ALLOC_SIZE Then
                If dramToSp Then
                    If isImem Then
                        g_SP_IMEM((spOff + i) And &HFFF&) = g_RDRAM(dramOff + i)
                    Else
                        g_SP_DMEM((spOff + i) And &HFFF&) = g_RDRAM(dramOff + i)
                    End If
                Else
                    If isImem Then
                        g_RDRAM(dramOff + i) = g_SP_IMEM((spOff + i) And &HFFF&)
                    Else
                        g_RDRAM(dramOff + i) = g_SP_DMEM((spOff + i) And &HFFF&)
                    End If
                End If
            End If
        Next i
        spOff = (spOff + rowLen) And &HFFF&
        dramOff = (dramOff + rowLen + skip) And &H7FFFF8
    Next r

    g_SP_MemAddr = spOff Or IIf(isImem, &H1000&, 0&)
    g_SP_DramAddr = dramOff
    g_SP_RdLen = &HFF8&
    g_SP_WrLen = &HFF8&
End Sub

' --- DPC (RDP Command Interface: 0x04100000) ---
Private Function DPC_Read32(ByVal phys As Long) As Long
    Select Case (phys And &HFF&)
        Case &H0&: DPC_Read32 = g_DPC_Start
        Case &H4&: DPC_Read32 = g_DPC_End
        Case &H8&: DPC_Read32 = g_DPC_Current
        Case &HC&: DPC_Read32 = g_DPC_Status
        Case &H10&: DPC_Read32 = g_DPC_Clock
        Case &H14&: DPC_Read32 = g_DPC_BufBusy
        Case &H18&: DPC_Read32 = g_DPC_PipeBusy
        Case &H1C&: DPC_Read32 = g_DPC_TMEM
    End Select
End Function

Private Sub DPC_Write32(ByVal phys As Long, ByVal val As Long)
    Select Case (phys And &HFF&)
        Case &H0&
            g_DPC_Start = val And &HFFFFFF
            g_DPC_Current = g_DPC_Start
        Case &H4&
            g_DPC_End = val And &HFFFFFF
            g_DPC_Current = g_DPC_End
            MI_SetInterrupt MI_INTR_DP
        Case &HC& ' DPC_STATUS
            If (val And &H1&) <> 0 Then g_DPC_Status = g_DPC_Status And (Not &H1&)
            If (val And &H2&) <> 0 Then g_DPC_Status = g_DPC_Status Or &H1&
            If (val And &H4&) <> 0 Then g_DPC_Status = g_DPC_Status And (Not &H2&)
            If (val And &H8&) <> 0 Then g_DPC_Status = g_DPC_Status Or &H2&
            If (val And &H10&) <> 0 Then g_DPC_Status = g_DPC_Status And (Not &H4&)
            If (val And &H20&) <> 0 Then g_DPC_Status = g_DPC_Status Or &H4&
    End Select
End Sub

' --- VI (Video Interface: 0x04400000) ---
Private Function VI_Read32(ByVal phys As Long) As Long
    Select Case (phys And &HFF&)
        Case &H0&: VI_Read32 = g_VI_Status
        Case &H4&: VI_Read32 = g_VI_Origin
        Case &H8&: VI_Read32 = g_VI_Width
        Case &HC&: VI_Read32 = g_VI_Intr
        Case &H10&: VI_Read32 = g_VI_Current
        Case &H14&: VI_Read32 = g_VI_Burst
        Case &H18&: VI_Read32 = g_VI_VSync
        Case &H1C&: VI_Read32 = g_VI_HSync
        Case &H20&: VI_Read32 = g_VI_Leap
        Case &H24&: VI_Read32 = g_VI_HStart
        Case &H28&: VI_Read32 = g_VI_VStart
        Case &H2C&: VI_Read32 = g_VI_VBurst
        Case &H30&: VI_Read32 = g_VI_XScale
        Case &H34&: VI_Read32 = g_VI_YScale
    End Select
End Function

Private Sub VI_Write32(ByVal phys As Long, ByVal val As Long)
    Select Case (phys And &HFF&)
        Case &H0&: g_VI_Status = val
        Case &H4&: g_VI_Origin = val And &HFFFFFF
        Case &H8&: g_VI_Width = val And &HFFF&
        Case &HC&: g_VI_Intr = val And &H3FF&
        Case &H10& ' VI_CURRENT 쓰기는 VI 인터럽트 클리어
            MI_ClearInterrupt MI_INTR_VI
        Case &H14&: g_VI_Burst = val
        Case &H18&: g_VI_VSync = val
        Case &H1C&: g_VI_HSync = val
        Case &H20&: g_VI_Leap = val
        Case &H24&: g_VI_HStart = val
        Case &H28&: g_VI_VStart = val
        Case &H2C&: g_VI_VBurst = val
        Case &H30&: g_VI_XScale = val
        Case &H34&: g_VI_YScale = val
    End Select
End Sub

' --- AI (Audio Interface: 0x04500000 -> SDL2 QueueAudio 연동 준비) ---




Private Function AI_Read32(ByVal phys As Long) As Long
    Dim qBytes As Long
    Select Case (phys And &HFF&)
        Case &H4& ' AI_LEN: 목표 큐(약 8~12KB)를 기준으로 SM64의 샘플 수 자동 조절 유도
            qBytes = SDL2_GetQueuedAudioBytes()
            If qBytes > 12288& Then
                AI_Read32 = g_AI_Len And &H3FFF8
            ElseIf qBytes < 6144& Then
                AI_Read32 = 0&
            Else
                AI_Read32 = (g_AI_Len \ 2&) And &H3FFF8
            End If
        Case &HC&: AI_Read32 = g_AI_Status
    End Select
End Function

Private Sub AI_Write32(ByVal phys As Long, ByVal val As Long)
    Dim calcRate As Long
    Select Case (phys And &HFF&)
        Case &H0&: g_AI_DramAddr = val And &H7FFFF8
        Case &H4& ' AI_LEN 쓰기 시 오디오 DMA 트리거
            g_AI_Len = val And &H3FFF8
            If g_AI_Len > 0 And (g_AI_Control And 1&) <> 0 Then
                AI_PushBufferToSDL2 g_AI_DramAddr, g_AI_Len
                MI_SetInterrupt MI_INTR_AI
            End If
        Case &H8&: g_AI_Control = val And 1&
        Case &HC&: MI_ClearInterrupt MI_INTR_AI
        Case &H10& ' AI_DACRATE -> 실제 샘플레이트 자동 동기화 (NTSC = 48681812Hz)
            g_AI_DacRate = val And &H3FFF&
            If g_AI_DacRate > 0 Then
                calcRate = CLng(48681812# / CDbl(g_AI_DacRate + 1&))
                SDL2_ReopenAudio calcRate
            End If
        Case &H14&: g_AI_BitRate = val And &HF&
    End Select
End Sub
' RDRAM의 Big-Endian 16-bit 스테레오 PCM을 Little-Endian으로 변환해 SDL2로 전달



Private Sub AI_PushBufferToSDL2(ByVal dramAddr As Long, ByVal byteLen As Long)
    Static pcm() As Integer
    Static pcmCap As Long
    Dim numSamples As Long
    Dim i As Long, u16 As Long, off As Long
    Dim queued As Long

    If g_AudioMuted Or g_AudioDev <= 0 Then Exit Sub

    ' 정상 재생 중 파형 강제 절단(Clear) 방지: 큐가 충분히 쌓였으면 추가분만 스킵
    queued = SDL2_GetQueuedAudioBytes()
    If queued > 65536 Then
        SDL2_ClearQueuedAudio
    ElseIf queued > 32768 Then
        Exit Sub
    End If

    numSamples = byteLen \ 2
    If numSamples <= 0 Then Exit Sub
    If dramAddr + byteLen > RDRAM_ALLOC_SIZE Then Exit Sub

    If numSamples > pcmCap Then
        pcmCap = numSamples
        ReDim pcm(0 To pcmCap - 1)
    End If

    For i = 0 To numSamples - 1
        off = dramAddr + (i * 2)
        u16 = (CLng(g_RDRAM(off)) * 256&) Or CLng(g_RDRAM(off + 1))
        If u16 >= 32768 Then
            pcm(i) = CInt(u16 - 65536)
        Else
            pcm(i) = CInt(u16)
        End If
    Next i

    SDL2_QueueAudioPCM pcm, byteLen
End Sub
' --- PI (Peripheral Interface: 0x04600000 - 카트리지 ROM DMA) ---
Private Function PI_Read32(ByVal phys As Long) As Long
    Select Case (phys And &HFF&)
        Case &H0&: PI_Read32 = g_PI_DramAddr
        Case &H4&: PI_Read32 = g_PI_CartAddr
        Case &H8&: PI_Read32 = g_PI_RdLen
        Case &HC&: PI_Read32 = g_PI_WrLen
        Case &H10&: PI_Read32 = g_PI_Status
        Case &H14&: PI_Read32 = g_PI_BsdDom1Lat
        Case &H18&: PI_Read32 = g_PI_BsdDom1Pwd
        Case &H1C&: PI_Read32 = g_PI_BsdDom1Pgs
        Case &H20&: PI_Read32 = g_PI_BsdDom1Rls
    End Select
End Function

Private Sub PI_Write32(ByVal phys As Long, ByVal val As Long)
    Dim dmaLen As Long, dramAddr As Long, cartAddr As Long, romOff As Long, i As Long

    Select Case (phys And &HFF&)
        Case &H0&: g_PI_DramAddr = val And &H7FFFFE
        Case &H4&: g_PI_CartAddr = val And &HFFFFFFFE
        Case &H8& ' PI_RD_LEN (RDRAM -> Cart DMA)
            g_PI_RdLen = val And &HFFFFFF
            MI_SetInterrupt MI_INTR_PI
        Case &HC& ' PI_WR_LEN (Cart ROM -> RDRAM DMA: SM64 세그먼트 로딩의 핵심!)
            g_PI_WrLen = val And &HFFFFFF
            dmaLen = g_PI_WrLen + 1
            dramAddr = g_PI_DramAddr And &H7FFFFE
            cartAddr = g_PI_CartAddr And &H1FFFFFFE

            If cartAddr >= &H10000000 Then
                romOff = cartAddr - &H10000000
                For i = 0 To dmaLen - 1
                    If dramAddr + i < RDRAM_ALLOC_SIZE Then
                        If romOff + i < g_RomInfo.RomSize Then
                            g_RDRAM(dramAddr + i) = g_ROM(romOff + i)
                        Else
                            g_RDRAM(dramAddr + i) = 0
                        End If
                    End If
                Next i
            End If

            g_PI_DramAddr = (dramAddr + dmaLen) And &H7FFFFE
            g_PI_CartAddr = cartAddr + dmaLen
            MI_SetInterrupt MI_INTR_PI

        Case &H10& ' PI_STATUS
            If (val And &H2&) <> 0 Then MI_ClearInterrupt MI_INTR_PI
        Case &H14&: g_PI_BsdDom1Lat = val And &HFF&
        Case &H18&: g_PI_BsdDom1Pwd = val And &HFF&
        Case &H1C&: g_PI_BsdDom1Pgs = val And &HF&
        Case &H20&: g_PI_BsdDom1Rls = val And &H3&
    End Select
End Sub

' --- RI (RDRAM Interface: 0x04700000) ---
Private Function RI_Read32(ByVal phys As Long) As Long
    Dim idx As Long
    idx = (phys And &H1F&) \ 4
    If idx >= 0 And idx <= 7 Then RI_Read32 = g_RI_Regs(idx)
End Function

Private Sub RI_Write32(ByVal phys As Long, ByVal val As Long)
    Dim idx As Long
    idx = (phys And &H1F&) \ 4
    If idx >= 0 And idx <= 7 Then g_RI_Regs(idx) = val
End Sub

' --- SI (Serial Interface: 0x04800000 - PIF RAM 64B DMA) ---
Private Function SI_Read32(ByVal phys As Long) As Long
    Select Case (phys And &HFF&)
        Case &H0&: SI_Read32 = g_SI_DramAddr
        Case &H18&
            SI_Read32 = g_SI_Status Or IIf((g_MI_Intr And MI_INTR_SI) <> 0, &H1000&, 0&)
    End Select
End Function

Private Sub SI_Write32(ByVal phys As Long, ByVal val As Long)
    Dim i As Long, dramAddr As Long

    Select Case (phys And &HFF&)
        Case &H0&: g_SI_DramAddr = val And &H7FFFFC

        Case &H4& ' SI_PIF_ADDR_RD64B (PIF RAM -> RDRAM 64바이트)
            PIF_OnRead64B
            dramAddr = g_SI_DramAddr And &H7FFFFC
            For i = 0 To 63
                If dramAddr + i < RDRAM_ALLOC_SIZE Then
                    g_RDRAM(dramAddr + i) = g_PIF_RAM(i)
                End If
            Next i
            MI_SetInterrupt MI_INTR_SI

        Case &H10& ' SI_PIF_ADDR_WR64B (RDRAM -> PIF RAM 64바이트)
            dramAddr = g_SI_DramAddr And &H7FFFFC
            For i = 0 To 63
                If dramAddr + i < RDRAM_ALLOC_SIZE Then
                    g_PIF_RAM(i) = g_RDRAM(dramAddr + i)
                End If
            Next i
            PIF_OnWrite64B
            MI_SetInterrupt MI_INTR_SI

        Case &H18& ' SI_STATUS 쓰기는 SI 인터럽트 클리어
            MI_ClearInterrupt MI_INTR_SI
    End Select
End Sub
