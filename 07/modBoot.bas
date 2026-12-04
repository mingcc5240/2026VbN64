Attribute VB_Name = "modBoot"
Option Explicit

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
    If g_RomInfo.NeedsExpansionPak Then
        g_ReportedRamSize = RDRAM_ALLOC_SIZE ' 8MB
    Else
        g_ReportedRamSize = RDRAM_REPORTED_SIZE ' 4MB (SM64 / OoT 표준)
    End If

    ' 2. ROM 헤더의 PI 도메인 1 타이밍 반영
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
            tvType = 1 ' NTSC
    End Select

    ' 5. CIC 종류별 EntryPoint 및 시드 설정 (6102=0x3F, 6105=0x91 등)
    cicSeed = g_RomInfo.cicSeed
    If cicSeed = 0 Then cicSeed = &H3F&

    g_BootPC = g_RomInfo.EntryPoint
    If g_RomInfo.CicType = 6103 Then
        g_BootPC = SubU32(g_BootPC, &H100000)
    ElseIf g_RomInfo.CicType = 6106 Then
        g_BootPC = SubU32(g_BootPC, &H200000)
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
    MemWrite32 &H80000300, tvType              ' osTvType
    MemWrite32 &H80000304, 0&                  ' osRomType (0 = Cartridge)
    MemWrite32 &H80000308, &HB0000000          ' osRomBase
    MemWrite32 &H8000030C, 0&                  ' osResetType (0 = Cold)
    MemWrite32 &H80000310, cicSeed             ' osCicId
    MemWrite32 &H80000314, 0&                  ' osVersion
    MemWrite32 &H80000318, g_ReportedRamSize   ' osMemSize (4MB or 8MB)

    ' CIC-6105 전용 IMEM 상수 및 부트 시그니처 (일부 체크 루틴 호환)
    If g_RomInfo.CicType = 6105 Then
        WriteBE32Arr g_SP_IMEM, &H0&, &H3C0DBFC0
        WriteBE32Arr g_SP_IMEM, &H4&, &H8DA807FC
        WriteBE32Arr g_SP_IMEM, &H8&, &H25AD07C0
        WriteBE32Arr g_SP_IMEM, &HC&, &H31080080
        WriteBE32Arr g_SP_IMEM, &H10&, &H5500FFFC
        WriteBE32Arr g_SP_IMEM, &H14&, &H3C0DBFC0
        WriteBE32Arr g_SP_IMEM, &H18&, &H8DA80024
        WriteBE32Arr g_SP_IMEM, &H1C&, &H3C0BB000
    End If

    ' 8. PIF RAM 부트 완료 바이트 세팅 (0x1FC007E4)
    g_PIF_RAM(&H24) = &H0
    g_PIF_RAM(&H25) = &H4
    g_PIF_RAM(&H26) = cicSeed And &HFF&
    g_PIF_RAM(&H27) = cicSeed And &HFF&

    ' 9. IPL3 종료 시점의 VR4300 GPR / COP0 초기값
    Erase g_BootGPR_Hi
    Erase g_BootGPR_Lo
    Erase g_BootCP0

    SetBootGPR 11, &HFFFFFFFF, &HA4000040  ' $t3 = DMEM IPL3 시작 주소
    SetBootGPR 20, &H0&, tvType            ' $s4 = TV Type (1=NTSC)
    SetBootGPR 22, &H0&, cicSeed           ' $s6 = CIC Seed (6102:0x3F / 6105:0x91)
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
