Attribute VB_Name = "modMemory"
Option Explicit

Private Declare Sub CopyMemory Lib "kernel32.dll" Alias "RtlMoveMemory" ( _
    ByRef Destination As Any, ByRef Source As Any, ByVal Length As Long)

' --- RDRAM 크기 (내부 8MB 확보, OS 보고 기본 4MB / 확장팩 게임 8MB) ---
Public Const RDRAM_ALLOC_SIZE As Long = &H800000
Public Const RDRAM_REPORTED_SIZE As Long = &H400000
Public g_ReportedRamSize As Long

' --- 물리 메모리 버퍼 ---
Public g_RDRAM() As Byte                ' 0x00000000 - 0x007FFFFF (8MB)
Public g_SP_DMEM(0 To &HFFF&) As Byte   ' 0x04000000 - 0x04000FFF (4KB)
Public g_SP_IMEM(0 To &HFFF&) As Byte   ' 0x04001000 - 0x04001FFF (4KB)
Public g_SRAM(0 To &H7FFF&) As Byte     ' 0x08000000 - 0x08007FFF (32KB SRAM - 젤다 OoT)
Public g_PIF_ROM(0 To &H7BF&) As Byte   ' 0x1FC00000 - 0x1FC007BF (1984B)
Public g_PIF_RAM(0 To &H3F&) As Byte    ' 0x1FC007C0 - 0x1FC007FF (64B)

Public g_SRAM_Path As String
Public g_SRAM_Dirty As Boolean
Public g_TLB_HasEntries As Boolean
Public g_LastTLB As Long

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

' --- AI (Audio Interface + 2단 하드웨어 FIFO) ---
Public g_AI_DramAddr As Long
Public g_AI_Len As Long
Public g_AI_Control As Long
Public g_AI_Status As Long
Public g_AI_DacRate As Long
Public g_AI_BitRate As Long
Public g_AI_FifoAddr(0 To 1) As Long
Public g_AI_FifoLen(0 To 1) As Long
Public g_AI_FifoCount As Long
Public g_AI_ByteAccum As Double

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

' --- RI & SI ---
Public g_RI_Regs(0 To 7) As Long
Public g_SI_DramAddr As Long
Public g_SI_Status As Long

Public g_MI_Pending As Boolean
Public g_SP_StartCount As Long

Public g_UnmappedMmioCount As Long
Public g_LastUnmappedMmioAddr As Long
Public g_LastUnmappedMmioWrite As Boolean

' --- SRAM 로드/저장 (젤다 OoT 세이브용) ---
Public Sub SRAM_Reset()
    Erase g_SRAM
    g_SRAM_Dirty = False
End Sub

Public Sub SRAM_Load(ByVal filePath As String)
    Dim ff As Integer
    g_SRAM_Path = filePath
    If Dir$(filePath) = "" Then Exit Sub

    ff = FreeFile
    Open filePath For Binary Access Read As #ff
    If LOF(ff) >= 32768 Then
        Get #ff, 1, g_SRAM
    End If
    Close #ff
End Sub

Public Sub SRAM_Save()
    Dim ff As Integer
    If Not g_SRAM_Dirty Or Len(g_SRAM_Path) = 0 Then Exit Sub

    On Error GoTo SaveErr
    ff = FreeFile
    Open g_SRAM_Path For Binary Access Write As #ff
    Put #ff, 1, g_SRAM
    Close #ff
    g_SRAM_Dirty = False
    Exit Sub
SaveErr:
    On Error Resume Next
    If ff <> 0 Then Close #ff
End Sub
' --- 메모리 및 MMIO 초기화 ---
Public Sub Mem_Reset()
    Dim i As Long

    ReDim g_RDRAM(0 To RDRAM_ALLOC_SIZE - 1)
    Erase g_SP_DMEM
    Erase g_SP_IMEM
    Erase g_PIF_ROM
    Erase g_PIF_RAM

    g_ReportedRamSize = RDRAM_REPORTED_SIZE
    g_TLB_HasEntries = False
    g_LastTLB = 0&

    g_MI_Mode = 0
    g_MI_Version = &H2020102
    g_MI_Intr = 0
    g_MI_IntrMask = 0

    g_SP_MemAddr = 0: g_SP_DramAddr = 0
    g_SP_RdLen = 0: g_SP_WrLen = 0
    g_SP_Status = &H1&
    g_SP_Semaphore = 0: g_SP_PC = 0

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
    g_AI_FifoAddr(0) = 0&: g_AI_FifoAddr(1) = 0&
    g_AI_FifoLen(0) = 0&:  g_AI_FifoLen(1) = 0&
    g_AI_FifoCount = 0&
    g_AI_ByteAccum = 0#

    g_PI_DramAddr = 0: g_PI_CartAddr = 0
    g_PI_RdLen = 0: g_PI_WrLen = 0: g_PI_Status = 0

    For i = 0 To 7: g_RI_Regs(i) = 0: Next i
    g_RI_Regs(0) = &HE&
    g_RI_Regs(1) = &H40&
    g_RI_Regs(3) = &H14&

    g_SI_DramAddr = 0
    g_SI_Status = 0
    g_MI_Pending = False
    g_SP_StartCount = 0
    
    g_UnmappedMmioCount = 0&
    g_LastUnmappedMmioAddr = 0&
    g_LastUnmappedMmioWrite = False
End Sub

' --- 가상 주소 -> 물리 주소 변환 (KSEG0/1 빠른 경로 + 최근 TLB 슬롯 캐시) ---
Public Function VirtToPhys(ByVal vaddr As Long) As Long
    Dim checkOrder As Long, i As Long, lastTlb As Long
    Dim pairMask As Long, vpnMask As Long, offsetMask As Long, oddBit As Long
    Dim entryLo As Long, isGlobal As Boolean, curAsid As Long

    If (vaddr And &HC0000000) = &H80000000 Then
        VirtToPhys = vaddr And &H1FFFFFFF
        Exit Function
    End If

    If g_TLB_HasEntries Then
        curAsid = g_CP0(10) And &HFF&
        lastTlb = g_LastTLB And 31&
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
                        g_LastTLB = i
                        VirtToPhys = (SHL32(entryLo And &H3FFFFFC0, 6) And (Not offsetMask)) Or (vaddr And offsetMask)
                        Exit Function
                    End If
                End If
            End If
        Next checkOrder
    End If

    VirtToPhys = vaddr And &H1FFFFFFF
End Function

' --- 인터럽트 제어 ---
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

' --- Big-Endian 배열 유틸리티 ---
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
    Dim phys As Long, romOff As Long
    phys = VirtToPhys(vaddr)

    If phys >= 0 And phys < RDRAM_ALLOC_SIZE Then
        MemReadU8 = g_RDRAM(phys)
        Exit Function
    End If

    If phys >= &H10000000 And phys < &H1FC00000 Then
        romOff = phys - &H10000000
        If romOff < g_RomInfo.RomSize Then MemReadU8 = g_ROM(romOff)
    ElseIf phys >= &H8000000 And phys < &H8008000 Then
        MemReadU8 = g_SRAM(phys And &H7FFF&)
    ElseIf phys >= &H4000000 And phys < &H4001000 Then
        MemReadU8 = g_SP_DMEM(phys And &HFFF&)
    ElseIf phys >= &H4001000 And phys < &H4002000 Then
        MemReadU8 = g_SP_IMEM(phys And &HFFF&)
    ElseIf phys >= &H1FC007C0 And phys < &H1FC00800 Then
        MemReadU8 = g_PIF_RAM(phys - &H1FC007C0)
    ElseIf phys >= &H1FC00000 And phys < &H1FC007C0 Then
        MemReadU8 = g_PIF_ROM(phys - &H1FC00000)
    Else
        Dim w As Long, shiftByte As Long
        w = MemRead32(vaddr And &HFFFFFFFC)
        shiftByte = 3 - (phys And 3&)
        Select Case shiftByte
            Case 3
                If w < 0 Then MemReadU8 = ((w And &H7F000000) \ &H1000000) Or &H80& Else MemReadU8 = (w And &H7F000000) \ &H1000000
            Case 2: MemReadU8 = (w And &HFF0000) \ &H10000
            Case 1: MemReadU8 = (w And &HFF00&) \ &H100&
            Case 0: MemReadU8 = w And &HFF&
        End Select
    End If
End Function

Public Function MemReadU16(ByVal vaddr As Long) As Long
    Dim phys As Long, romOff As Long
    phys = VirtToPhys(vaddr) And &HFFFFFFFE

    If phys >= 0 And phys < RDRAM_ALLOC_SIZE - 1 Then
        MemReadU16 = ReadBE16Arr(g_RDRAM, phys)
        Exit Function
    End If

    If phys >= &H10000000 And phys < &H1FC00000 Then
        romOff = phys - &H10000000
        If romOff + 1 < g_RomInfo.RomSize Then MemReadU16 = ReadBE16Arr(g_ROM, romOff)
    ElseIf phys >= &H8000000 And phys < &H8008000 Then
        MemReadU16 = ReadBE16Arr(g_SRAM, phys And &H7FFE&)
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
    Dim phys As Long, romOff As Long
    phys = VirtToPhys(vaddr) And &HFFFFFFFC

    If phys >= 0 And phys < RDRAM_ALLOC_SIZE - 3 Then
        MemRead32 = ReadBE32Arr(g_RDRAM, phys)
        Exit Function
    End If

    If phys >= &H10000000 And phys < &H1FC00000 Then
        romOff = phys - &H10000000
        If romOff + 3 < g_RomInfo.RomSize Then
            MemRead32 = ReadBE32Arr(g_ROM, romOff)
        End If
        Exit Function
    End If

    If phys >= &H8000000 And phys < &H8008000 Then
        MemRead32 = ReadBE32Arr(g_SRAM, phys And &H7FFC&)
        Exit Function
    End If

    If phys >= &H4000000 And phys < &H4001000 Then
        MemRead32 = ReadBE32Arr(g_SP_DMEM, phys And &HFFF&)
        Exit Function
    ElseIf phys >= &H4001000 And phys < &H4002000 Then
        MemRead32 = ReadBE32Arr(g_SP_IMEM, phys And &HFFF&)
        Exit Function
    End If

    If phys >= &H1FC007C0 And phys < &H1FC00800 Then
        MemRead32 = ReadBE32Arr(g_PIF_RAM, phys - &H1FC007C0)
        Exit Function
    ElseIf phys >= &H1FC00000 And phys < &H1FC007C0 Then
        MemRead32 = ReadBE32Arr(g_PIF_ROM, phys - &H1FC00000)
        Exit Function
    End If

    Select Case (phys And &HFFF00000)
        Case &H4000000: MemRead32 = SP_Read32(phys)
        Case &H4100000: MemRead32 = DPC_Read32(phys)
        Case &H4300000: MemRead32 = MI_Read32(phys)
        Case &H4400000: MemRead32 = VI_Read32(phys)
        Case &H4500000: MemRead32 = AI_Read32(phys)
        Case &H4600000: MemRead32 = PI_Read32(phys)
        Case &H4700000: MemRead32 = RI_Read32(phys)
        Case &H4800000: MemRead32 = SI_Read32(phys)
        'Case Else:      MemRead32 = 0
        ' MemRead32 내부 Case Else 교체:
        Case Else
            g_UnmappedMmioCount = g_UnmappedMmioCount + 1&
            g_LastUnmappedMmioAddr = phys
            g_LastUnmappedMmioWrite = False
            MemRead32 = 0
    End Select
End Function

Public Sub MemRead64(ByVal vaddr As Long, ByRef outHi As Long, ByRef outLo As Long)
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
    ElseIf phys >= &H8000000 And phys < &H8008000 Then
        g_SRAM(phys And &H7FFF&) = val And &HFF&
        g_SRAM_Dirty = True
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
    ElseIf phys >= &H8000000 And phys < &H8008000 Then
        WriteBE16Arr g_SRAM, phys And &H7FFE&, val
        g_SRAM_Dirty = True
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

    If phys >= 0 And phys < RDRAM_ALLOC_SIZE - 3 Then
        WriteBE32Arr g_RDRAM, phys, val
        Exit Sub
    End If

    If phys >= &H8000000 And phys < &H8008000 Then
        WriteBE32Arr g_SRAM, phys And &H7FFC&, val
        g_SRAM_Dirty = True
        Exit Sub
    End If

    If phys >= &H4000000 And phys < &H4001000 Then
        WriteBE32Arr g_SP_DMEM, phys And &HFFF&, val
        Exit Sub
    ElseIf phys >= &H4001000 And phys < &H4002000 Then
        WriteBE32Arr g_SP_IMEM, phys And &HFFF&, val
        Exit Sub
    End If

    If phys >= &H1FC007C0 And phys < &H1FC00800 Then
        WriteBE32Arr g_PIF_RAM, phys - &H1FC007C0, val
        Exit Sub
    End If

    Select Case (phys And &HFFF00000)
        Case &H4000000: SP_Write32 phys, val
        Case &H4100000: DPC_Write32 phys, val
        Case &H4300000: MI_Write32 phys, val
        Case &H4400000: VI_Write32 phys, val
        Case &H4500000: AI_Write32 phys, val
        Case &H4600000: PI_Write32 phys, val
        Case &H4700000: RI_Write32 phys, val
        Case &H4800000: SI_Write32 phys, val
        ' MemWrite32 내부 Select Case 끝에 추가:
        Case Else
            g_UnmappedMmioCount = g_UnmappedMmioCount + 1&
            g_LastUnmappedMmioAddr = phys
            g_LastUnmappedMmioWrite = True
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
        Case &H0&
            g_MI_Mode = (g_MI_Mode And (Not &H7F&)) Or (val And &H7F&)
            If (val And &H80&) <> 0 Then g_MI_Mode = g_MI_Mode And (Not &H80&)
            If (val And &H100&) <> 0 Then g_MI_Mode = g_MI_Mode Or &H80&
            If (val And &H200&) <> 0 Then g_MI_Mode = g_MI_Mode And (Not &H100&)
            If (val And &H400&) <> 0 Then g_MI_Mode = g_MI_Mode Or &H100&
            If (val And &H800&) <> 0 Then MI_ClearInterrupt MI_INTR_DP
            If (val And &H1000&) <> 0 Then g_MI_Mode = g_MI_Mode And (Not &H200&)
            If (val And &H2000&) <> 0 Then g_MI_Mode = g_MI_Mode Or &H200&

        Case &HC&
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
End Sub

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
        Case &H14&: SP_Read32 = 0
        Case &H18&: SP_Read32 = 0
        Case &H1C&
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
        Case &H8&
            g_SP_RdLen = val
            ExecuteSPDMA True, val
        Case &HC&
            g_SP_WrLen = val
            ExecuteSPDMA False, val
        Case &H10&
            If (val And &H1&) <> 0 Then g_SP_Status = g_SP_Status And (Not &H1&)
            If (val And &H2&) <> 0 Then g_SP_Status = g_SP_Status Or &H1&
            If (val And &H4&) <> 0 Then g_SP_Status = g_SP_Status And (Not &H2&)
            If (val And &H8&) <> 0 Then MI_ClearInterrupt MI_INTR_SP
            If (val And &H10&) <> 0 Then MI_SetInterrupt MI_INTR_SP
            If (val And &H20&) <> 0 Then g_SP_Status = g_SP_Status And (Not &H20&)
            If (val And &H40&) <> 0 Then g_SP_Status = g_SP_Status Or &H20&
            If (val And &H80&) <> 0 Then g_SP_Status = g_SP_Status And (Not &H40&)
            If (val And &H100&) <> 0 Then g_SP_Status = g_SP_Status Or &H40&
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

            If (val And &H1&) <> 0 And (g_SP_Status And &H1&) = 0 Then
                g_SP_StartCount = g_SP_StartCount + 1
                RSP_ExecuteTask
            End If
        Case &H1C&
            g_SP_Semaphore = 0
    End Select
End Sub

Private Sub ExecuteSPDMA(ByVal dramToSp As Boolean, ByVal regVal As Long)
    Dim rowLen As Long, rowCount As Long, skip As Long
    Dim isImem As Boolean
    Dim spOff As Long, dramOff As Long
    Dim r As Long, i As Long, cLen As Long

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
        If dramOff + rowLen <= RDRAM_ALLOC_SIZE And spOff + rowLen <= 4096& Then
            If dramToSp Then
                If isImem Then
                    CopyMemory g_SP_IMEM(spOff), g_RDRAM(dramOff), rowLen
                Else
                    CopyMemory g_SP_DMEM(spOff), g_RDRAM(dramOff), rowLen
                End If
            Else
                If isImem Then
                    CopyMemory g_RDRAM(dramOff), g_SP_IMEM(spOff), rowLen
                Else
                    CopyMemory g_RDRAM(dramOff), g_SP_DMEM(spOff), rowLen
                End If
            End If
        Else
            cLen = rowLen
            If dramOff + cLen > RDRAM_ALLOC_SIZE Then cLen = RDRAM_ALLOC_SIZE - dramOff
            For i = 0 To cLen - 1
                If dramToSp Then
                    If isImem Then g_SP_IMEM((spOff + i) And &HFFF&) = g_RDRAM(dramOff + i) _
                    Else g_SP_DMEM((spOff + i) And &HFFF&) = g_RDRAM(dramOff + i)
                Else
                    If isImem Then g_RDRAM(dramOff + i) = g_SP_IMEM((spOff + i) And &HFFF&) _
                    Else g_RDRAM(dramOff + i) = g_SP_DMEM((spOff + i) And &HFFF&)
                End If
            Next i
        End If
        spOff = (spOff + rowLen) And &HFFF&
        dramOff = (dramOff + rowLen + skip) And &H7FFFF8
    Next r

    If isImem Then g_SP_MemAddr = spOff Or &H1000& Else g_SP_MemAddr = spOff
    g_SP_DramAddr = dramOff
    g_SP_RdLen = &HFF8&
    g_SP_WrLen = &HFF8&
End Sub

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
        Case &HC&
            If (val And &H1&) <> 0 Then g_DPC_Status = g_DPC_Status And (Not &H1&)
            If (val And &H2&) <> 0 Then g_DPC_Status = g_DPC_Status Or &H1&
            If (val And &H4&) <> 0 Then g_DPC_Status = g_DPC_Status And (Not &H2&)
            If (val And &H8&) <> 0 Then g_DPC_Status = g_DPC_Status Or &H2&
            If (val And &H10&) <> 0 Then g_DPC_Status = g_DPC_Status And (Not &H4&)
            If (val And &H20&) <> 0 Then g_DPC_Status = g_DPC_Status Or &H4&
    End Select
End Sub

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
        Case &H10&: MI_ClearInterrupt MI_INTR_VI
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

' --- AI (2단 하드웨어 FIFO + SDL2 DRC ±0.8% 동적 리샘플링) ---
Private Function AI_Read32(ByVal phys As Long) As Long
    Select Case (phys And &HFF&)
        Case &H4& ' AI_LEN
            If g_AI_FifoCount > 0 Then
                AI_Read32 = g_AI_FifoLen(0) And &H3FFF8
            Else
                AI_Read32 = 0&
            End If
        Case &HC& ' AI_STATUS
            If g_AI_FifoCount >= 2 Then
                AI_Read32 = &HC0000001 ' FULL | BUSY
            ElseIf g_AI_FifoCount = 1 Then
                AI_Read32 = &H40000000 ' BUSY
            Else
                AI_Read32 = 0&
            End If
    End Select
End Function

Private Sub AI_Write32(ByVal phys As Long, ByVal val As Long)
    Dim calcRate As Long, dmaLen As Long, idx As Long
    Select Case (phys And &HFF&)
        Case &H0&: g_AI_DramAddr = val And &H7FFFF8
        Case &H4&
            dmaLen = val And &H3FFF8
            g_AI_Len = dmaLen
            If dmaLen = 0& Then Exit Sub
            If g_AI_FifoCount < 2 Then
                idx = g_AI_FifoCount
                g_AI_FifoCount = g_AI_FifoCount + 1
                g_AI_FifoAddr(idx) = g_AI_DramAddr
                g_AI_FifoLen(idx) = dmaLen
                If (g_AI_Control And 1&) <> 0 Then
                    AI_PushBufferToSDL2 g_AI_DramAddr, dmaLen
                End If
                If idx = 0 Then MI_SetInterrupt MI_INTR_AI
            End If
        Case &H8&: g_AI_Control = val And 1&
        Case &HC&: MI_ClearInterrupt MI_INTR_AI
        Case &H10&
            g_AI_DacRate = val And &H3FFF&
            If g_AI_DacRate > 0 Then
                calcRate = CLng(48681812# / CDbl(g_AI_DacRate + 1&))
                SDL2_ReopenAudio calcRate
            End If
        Case &H14&: g_AI_BitRate = val And &HF&
    End Select
End Sub

Public Sub AI_StepSlice(ByVal slicesPerFrame As Long)
    Dim hz As Double, fps As Double, consume As Long

    If g_AI_FifoCount <= 0 Or slicesPerFrame <= 0 Then Exit Sub

    If g_AI_DacRate > 0 Then
        hz = 48681812# / CDbl(g_AI_DacRate + 1&)
    ElseIf g_AudioSampleRate > 0 Then
        hz = CDbl(g_AudioSampleRate)
    Else
        hz = 32000#
    End If

    If g_VI_VSync > 600& Then fps = 50# Else fps = 60#
    g_AI_ByteAccum = g_AI_ByteAccum + (hz * 4#) / (fps * CDbl(slicesPerFrame))

    consume = CLng(Int(g_AI_ByteAccum)) And &HFFFFFFF8
    If consume <= 0& Then Exit Sub
    g_AI_ByteAccum = g_AI_ByteAccum - CDbl(consume)

    Do While consume > 0& And g_AI_FifoCount > 0
        If consume < g_AI_FifoLen(0) Then
            g_AI_FifoLen(0) = g_AI_FifoLen(0) - consume
            consume = 0&
        Else
            consume = consume - g_AI_FifoLen(0)
            If g_AI_FifoCount = 2 Then
                g_AI_FifoAddr(0) = g_AI_FifoAddr(1)
                g_AI_FifoLen(0) = g_AI_FifoLen(1)
                g_AI_FifoCount = 1
                MI_SetInterrupt MI_INTR_AI
            Else
                g_AI_FifoLen(0) = 0&
                g_AI_FifoCount = 0
                g_AI_ByteAccum = 0#
            End If
        End If
    Loop
End Sub

Private Sub AI_PushBufferToSDL2(ByVal dramAddr As Long, ByVal byteLen As Long)
    Static pcm() As Integer
    Static pcmCap As Long
    Static drc() As Integer
    Static drcCap As Long

    Dim numSamples As Long, numFrames As Long
    Dim i As Long, bHi As Long, bLo As Long, off As Long
    Dim queued As Long, bps As Long, targetQ As Long, maxQ As Long
    Dim errVal As Double, ratio As Double
    Dim outFrames As Long, outSamples As Long
    Dim stepPos As Double, pos As Double, frac As Double, invFrac As Double
    Dim f As Long, i0 As Long, i1 As Long, vL As Long, vR As Long

    If g_AudioMuted Or g_AudioDev <= 0 Then Exit Sub

    numSamples = byteLen \ 2&
    numFrames = byteLen \ 4&
    If numFrames <= 0& Or dramAddr < 0& Or dramAddr + byteLen > RDRAM_ALLOC_SIZE Then Exit Sub

    If numSamples > pcmCap Then
        pcmCap = numSamples
        ReDim pcm(0 To pcmCap - 1&)
    End If

    off = dramAddr
    For i = 0 To numSamples - 1&
        bHi = g_RDRAM(off)
        bLo = g_RDRAM(off + 1&)
        If (bHi And &H80&) <> 0 Then
            pcm(i) = CInt((((bHi And &H7F&) * 256&) Or bLo) - 32768)
        Else
            pcm(i) = CInt((bHi * 256&) Or bLo)
        End If
        off = off + 2&
    Next i

    queued = SDL2_GetQueuedAudioBytes()

    ' 목표 버퍼: 약 85ms, 최대 260ms 초과(F1 고속 등)만 드롭
    If g_AudioSampleRate > 0 Then bps = g_AudioSampleRate * 4& Else bps = 32000& * 4&
    targetQ = (bps * 85&) \ 1000&
    maxQ = (bps * 260&) \ 1000&

    If queued > maxQ * 2& Then
        SDL2_ClearQueuedAudio
        SDL2_QueueAudioPCM pcm, byteLen
    ElseIf queued > maxQ Then
        Exit Sub
    Else
        ' Dynamic Rate Control (±0.8% 이내 미세 리샘플링)
        If targetQ < 1& Then targetQ = 1&
        errVal = (CDbl(queued) - CDbl(targetQ)) / CDbl(targetQ)
        If errVal > 1# Then errVal = 1#
        If errVal < -1# Then errVal = -1#
        ratio = 1# - errVal * 0.008

        outFrames = CLng(Int(CDbl(numFrames) * ratio + 0.5))
        If outFrames < 1& Then outFrames = 1&

        If outFrames = numFrames Then
            SDL2_QueueAudioPCM pcm, byteLen
        Else
            outSamples = outFrames * 2&
            If outSamples > drcCap Then
                drcCap = outSamples
                ReDim drc(0 To drcCap - 1&)
            End If

            If outFrames > 1& Then
                stepPos = CDbl(numFrames - 1&) / CDbl(outFrames - 1&)
            Else
                stepPos = 0#
            End If

            For f = 0 To outFrames - 1&
                pos = CDbl(f) * stepPos
                i0 = CLng(Int(pos))
                If i0 + 1& < numFrames Then i1 = i0 + 1& Else i1 = i0
                frac = pos - CDbl(i0)
                invFrac = 1# - frac
                vL = CLng(CDbl(pcm(i0 * 2&)) * invFrac + CDbl(pcm(i1 * 2&)) * frac)
                vR = CLng(CDbl(pcm(i0 * 2& + 1&)) * invFrac + CDbl(pcm(i1 * 2& + 1&)) * frac)
                If vL > 32767& Then vL = 32767& Else If vL < -32768 Then vL = -32768
                If vR > 32767& Then vR = 32767& Else If vR < -32768 Then vR = -32768
                drc(f * 2&) = CInt(vL)
                drc(f * 2& + 1&) = CInt(vR)
            Next f
            SDL2_QueueAudioPCM drc, outFrames * 4&
        End If
    End If
End Sub

' --- PI (카트리지 ROM + 32KB SRAM CopyMemory 고속 DMA) ---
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
    Dim dmaLen As Long, dramAddr As Long, cartAddr As Long
    Dim romOff As Long, sramOff As Long, cLen As Long, i As Long

    Select Case (phys And &HFF&)
        Case &H0&: g_PI_DramAddr = val And &H7FFFFE
        Case &H4&: g_PI_CartAddr = val And &HFFFFFFFE

        Case &H8& ' PI_RD_LEN (RDRAM -> Cart: 32KB SRAM 쓰기)
            g_PI_RdLen = val And &HFFFFFF
            dmaLen = g_PI_RdLen + 1
            dramAddr = g_PI_DramAddr And &H7FFFFE
            cartAddr = g_PI_CartAddr And &H1FFFFFFE

            If cartAddr >= &H8000000 And cartAddr < &H10000000 Then
                sramOff = (cartAddr - &H8000000) And &H7FFF&
                cLen = dmaLen
                If dramAddr + cLen > RDRAM_ALLOC_SIZE Then cLen = RDRAM_ALLOC_SIZE - dramAddr
                If sramOff + cLen <= 32768 And cLen > 0 Then
                    CopyMemory g_SRAM(sramOff), g_RDRAM(dramAddr), cLen
                Else
                    For i = 0 To cLen - 1
                        g_SRAM((sramOff + i) And &H7FFF&) = g_RDRAM(dramAddr + i)
                    Next i
                End If
                g_SRAM_Dirty = True
            End If

            g_PI_DramAddr = (dramAddr + dmaLen) And &H7FFFFE
            g_PI_CartAddr = cartAddr + dmaLen
            MI_SetInterrupt MI_INTR_PI

        Case &HC& ' PI_WR_LEN (Cart -> RDRAM: ROM 및 32KB SRAM 고속 읽기)
            g_PI_WrLen = val And &HFFFFFF
            dmaLen = g_PI_WrLen + 1
            dramAddr = g_PI_DramAddr And &H7FFFFE
            cartAddr = g_PI_CartAddr And &H1FFFFFFE

            If cartAddr >= &H10000000 Then
                romOff = cartAddr - &H10000000
                cLen = dmaLen
                If dramAddr + cLen > RDRAM_ALLOC_SIZE Then cLen = RDRAM_ALLOC_SIZE - dramAddr
                If cLen > 0 And romOff >= 0 Then
                    If romOff + cLen <= g_RomInfo.RomSize Then
                        CopyMemory g_RDRAM(dramAddr), g_ROM(romOff), cLen
                    Else
                        Dim avail As Long
                        avail = g_RomInfo.RomSize - romOff
                        If avail > 0 Then CopyMemory g_RDRAM(dramAddr), g_ROM(romOff), avail
                        For i = IIf(avail > 0, avail, 0) To cLen - 1
                            g_RDRAM(dramAddr + i) = 0
                        Next i
                    End If
                End If
            ElseIf cartAddr >= &H8000000 And cartAddr < &H10000000 Then
                sramOff = (cartAddr - &H8000000) And &H7FFF&
                cLen = dmaLen
                If dramAddr + cLen > RDRAM_ALLOC_SIZE Then cLen = RDRAM_ALLOC_SIZE - dramAddr
                If sramOff + cLen <= 32768 And cLen > 0 Then
                    CopyMemory g_RDRAM(dramAddr), g_SRAM(sramOff), cLen
                Else
                    For i = 0 To cLen - 1
                        g_RDRAM(dramAddr + i) = g_SRAM((sramOff + i) And &H7FFF&)
                    Next i
                End If
            End If

            g_PI_DramAddr = (dramAddr + dmaLen) And &H7FFFFE
            g_PI_CartAddr = cartAddr + dmaLen
            MI_SetInterrupt MI_INTR_PI

        Case &H10&
            If (val And &H2&) <> 0 Then MI_ClearInterrupt MI_INTR_PI
        Case &H14&: g_PI_BsdDom1Lat = val And &HFF&
        Case &H18&: g_PI_BsdDom1Pwd = val And &HFF&
        Case &H1C&: g_PI_BsdDom1Pgs = val And &HF&
        Case &H20&: g_PI_BsdDom1Rls = val And &H3&
    End Select
End Sub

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

Private Function SI_Read32(ByVal phys As Long) As Long
    Select Case (phys And &HFF&)
        Case &H0&: SI_Read32 = g_SI_DramAddr
        Case &H18&
            If (g_MI_Intr And MI_INTR_SI) <> 0 Then
                SI_Read32 = g_SI_Status Or &H1000&
            Else
                SI_Read32 = g_SI_Status
            End If
    End Select
End Function

Private Sub SI_Write32(ByVal phys As Long, ByVal val As Long)
    Dim dramAddr As Long

    Select Case (phys And &HFF&)
        Case &H0&: g_SI_DramAddr = val And &H7FFFFC

        Case &H4& ' SI_PIF_ADDR_RD64B
            PIF_OnRead64B
            dramAddr = g_SI_DramAddr And &H7FFFFC
            If dramAddr + 64 <= RDRAM_ALLOC_SIZE Then
                CopyMemory g_RDRAM(dramAddr), g_PIF_RAM(0), 64&
            End If
            MI_SetInterrupt MI_INTR_SI

        Case &H10& ' SI_PIF_ADDR_WR64B
            dramAddr = g_SI_DramAddr And &H7FFFFC
            If dramAddr + 64 <= RDRAM_ALLOC_SIZE Then
                CopyMemory g_PIF_RAM(0), g_RDRAM(dramAddr), 64&
            End If
            PIF_OnWrite64B
            MI_SetInterrupt MI_INTR_SI

        Case &H18&
            MI_ClearInterrupt MI_INTR_SI
    End Select
End Sub

