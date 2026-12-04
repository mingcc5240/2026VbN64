Attribute VB_Name = "modBoot"
Option Explicit

' 3단계 CPU 모듈(modCPU)이 초기화 시 그대로 복사할 부트 직후 레지스터 상태
Public g_BootPC As Long
Public g_BootGPR_Hi(0 To 31) As Long
Public g_BootGPR_Lo(0 To 31) As Long
Public g_BootCP0(0 To 31) As Long

Public Function BootN64_HLE() As Boolean
    Dim i As Long
    Dim tvType As Long
    Dim cicSeed As Long
    Dim entryPhys As Long
    Dim copyLen As Long

    If g_RomInfo.RomSize < &H1004& Then Exit Function

    ' 1. 메모리 및 MMIO 초기화
    Mem_Reset

    ' 2. ROM 헤더의 PI 도메인 1 타이밍 반영 (0x80371240 기준)
    g_PI_BsdDom1Lat = g_ROM(3)
    g_PI_BsdDom1Pwd = g_ROM(2)
    g_PI_BsdDom1Pgs = g_ROM(1) And &HF&
    g_PI_BsdDom1Rls = g_ROM(0) And &H3&

    ' 3. IPL3 코드(ROM 0x0000 ~ 0x0FFF)를 SP DMEM으로 복사
    For i = 0 To &HFFF&
        g_SP_DMEM(i) = g_ROM(i)
    Next i

    ' 4. TV 규격 판별 (NTSC = 1, PAL = 0)
    Select Case g_RomInfo.CountryCode
        Case "P", "D", "F", "I", "S", "U", "X", "Y"
            tvType = 0 ' PAL
        Case Else
            tvType = 1 ' NTSC (SM64 US="E", JP="J")
    End Select

    ' 5. CIC-6102 기준 EntryPoint 및 시드 설정
    cicSeed = &H3F& ' CIC-6102 / 7101
    g_BootPC = g_RomInfo.EntryPoint
    If g_RomInfo.CicType = 6103 Then
        g_BootPC = g_BootPC - &H100000
    ElseIf g_RomInfo.CicType = 6106 Then
        g_BootPC = g_BootPC - &H200000
    End If

    ' 6. IPL3 핵심 동작: ROM 0x1000부터 최대 1MB(0x100000)를 RDRAM EntryPoint로 복사
    entryPhys = VirtToPhys(g_BootPC)
    copyLen = &H100000
    If &H1000& + copyLen > g_RomInfo.RomSize Then
        copyLen = g_RomInfo.RomSize - &H1000&
    End If
    If entryPhys + copyLen > RDRAM_ALLOC_SIZE Then
        copyLen = RDRAM_ALLOC_SIZE - entryPhys
    End If

    For i = 0 To copyLen - 1
        g_RDRAM(entryPhys + i) = g_ROM(&H1000& + i)
    Next i

    ' 7. 저주소 RDRAM N64 OS 부트 파라미터 기록 (0x80000300 ~ 0x80000318)
    MemWrite32 &H80000300, tvType               ' osTvType
    MemWrite32 &H80000304, 0&                   ' osRomType (0 = Cartridge)
    MemWrite32 &H80000308, &HB0000000           ' osRomBase
    MemWrite32 &H8000030C, 0&                   ' osResetType (0 = Cold)
    MemWrite32 &H80000310, cicSeed              ' osCicId
    MemWrite32 &H80000314, 0&                   ' osVersion
    MemWrite32 &H80000318, RDRAM_REPORTED_SIZE  ' osMemSize (4MB = 0x00400000)

    ' 8. PIF RAM 부트 완료 바이트 세팅 (0x1FC007E4 = 0x00043F3F)
    g_PIF_RAM(&H24) = &H0
    g_PIF_RAM(&H25) = &H4
    g_PIF_RAM(&H26) = cicSeed And &HFF&
    g_PIF_RAM(&H27) = cicSeed And &HFF&

    ' 9. IPL3 종료 시점의 VR4300 GPR / COP0 초기값 (CIC-6102)
    Erase g_BootGPR_Hi
    Erase g_BootGPR_Lo
    Erase g_BootCP0

    SetBootGPR 11, &HFFFFFFFF, &HA4000040  ' $t3 = DMEM IPL3 시작 주소
    SetBootGPR 20, &H0&, tvType            ' $s4 = TV Type (1=NTSC)
    SetBootGPR 22, &H0&, cicSeed           ' $s6 = CIC Seed (0x3F)
    SetBootGPR 29, &HFFFFFFFF, &HA4001FF0  ' $sp = 초기 스택 포인터
    SetBootGPR 31, &HFFFFFFFF, &HA4001550  ' $ra

    g_BootCP0(1) = 31&              ' Random
    g_BootCP0(9) = &H5000&          ' Count
    g_BootCP0(12) = &H34000000      ' Status (CU1 | CU0 | FR)
    g_BootCP0(15) = &HB00&          ' PRId (VR4300)
    g_BootCP0(16) = &H6E463         ' Config

    BootN64_HLE = True
End Function

Private Sub SetBootGPR(ByVal regIdx As Long, ByVal hiVal As Long, ByVal loVal As Long)
    g_BootGPR_Hi(regIdx) = hiVal
    g_BootGPR_Lo(regIdx) = loVal
End Sub

' 2단계 메모리 버스 · DMA · 부트 자가 검증 루틴
Public Sub RunStage2SelfTest()
    Dim i As Long
    Dim inst As Long
    Dim okMemSize As Boolean
    Dim okPiDma As Boolean
    Dim okMiMask As Boolean

    Debug.Print "=== [2단계] 메모리 버스 & CIC-6102 HLE 부트 검증 ==="
    Debug.Print "Boot PC: " & Hex32(g_BootPC) & " (Phys: " & Hex32(VirtToPhys(g_BootPC)) & ")"

    ' 1) EntryPoint에 로드된 첫 4개 MIPS 명령어 덤프 (SM64 US: 3C088034 등 확인)
    Debug.Print "EntryPoint 첫 4개 명령어:"
    For i = 0 To 3
        inst = MemRead32(g_BootPC + (i * 4))
        Debug.Print "  " & Hex32(g_BootPC + (i * 4)) & " : " & Hex32(inst)
    Next i

    ' 2) osMemSize 읽기 검증
    okMemSize = (MemRead32(&H80000318) = RDRAM_REPORTED_SIZE)
    Debug.Print "osMemSize(0x80000318): " & Hex32(MemRead32(&H80000318)) & " -> " & IIf(okMemSize, "PASS", "FAIL")

    ' 3) PI DMA 테스트 (ROM 0x10000000 16바이트 -> RDRAM 0x80010000 복사)
    MemWrite32 &HA4600000, &H10000      ' PI_DRAM_ADDR
    MemWrite32 &HA4600004, &H10000000   ' PI_CART_ADDR
    MemWrite32 &HA460000C, 15&          ' PI_WR_LEN = 16 bytes (val + 1)
    okPiDma = (MemRead32(&H80010000) = &H80371240) And ((g_MI_Intr And MI_INTR_PI) <> 0)
    Debug.Print "PI DMA 헤더 복사 & MI_INTR_PI 발생: " & Hex32(MemRead32(&H80010000)) & " -> " & IIf(okPiDma, "PASS", "FAIL")

    ' 4) MI_INTR_MASK Set/Clear 및 PI_STATUS 인터럽트 클리어 검증
    MemWrite32 &HA430000C, &H200&       ' Set PI Mask (bit 9)
    okMiMask = MI_HasPendingInterrupt()
    MemWrite32 &HA4600010, &H2&         ' Clear PI Intr
    okMiMask = okMiMask And (Not MI_HasPendingInterrupt())
    MemWrite32 &HA430000C, &H100&       ' Clear PI Mask (bit 8)
    Debug.Print "MI_INTR_MASK & 인터럽트 클리어: " & IIf(okMiMask, "PASS", "FAIL")
End Sub
