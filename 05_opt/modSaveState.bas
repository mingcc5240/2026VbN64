Attribute VB_Name = "modSaveState"
Option Explicit

Private Const SS_MAGIC As Long = &H34364E53 ' "SN64"
Private Const SS_VERSION As Long = 2&       ' VB6 바이너리 직렬화 포맷 v2

Private Type SaveStateHeader
    Magic As Long
    Version As Long
    CRC1 As Long
    CRC2 As Long
    RamSize As Long
End Type

Public Function SaveState_BuildPath(ByVal romPath As String, ByVal slot As Long) As String
    Dim dotPos As Long, slashPos As Long, basePath As String
    dotPos = InStrRev(romPath, ".")
    slashPos = InStrRev(romPath, "\")
    If dotPos > slashPos Then
        basePath = left$(romPath, dotPos - 1)
    Else
        basePath = romPath
    End If
    SaveState_BuildPath = basePath & ".st" & CStr((slot And &H7FFFFFFF) Mod 10&)
End Function

Public Function SaveState_Save(ByVal romPath As String, ByVal slot As Long, Optional ByRef outErr As String = "") As Boolean
    Dim path As String
    Dim ff As Integer
    Dim hdr As SaveStateHeader

    If (Not g_RomLoaded) Or Len(romPath) = 0 Then
        outErr = "로드된 ROM이 없습니다."
        Exit Function
    End If

    path = SaveState_BuildPath(romPath, slot)

    On Error GoTo SaveErr
    If Dir$(path) <> "" Then Kill path

    hdr.Magic = SS_MAGIC
    hdr.Version = SS_VERSION
    hdr.CRC1 = g_RomInfo.CRC1
    hdr.CRC2 = g_RomInfo.CRC2
    hdr.RamSize = RDRAM_ALLOC_SIZE

    ff = FreeFile
    Open path For Binary Access Write As #ff

    ' 1. 헤더
    Put #ff, , hdr

    ' 2. 물리 메모리 (RDRAM 8MB / SP DMEM·IMEM / SRAM / PIF / EEPROM)
    Put #ff, , g_RDRAM
    Put #ff, , g_SP_DMEM
    Put #ff, , g_SP_IMEM
    Put #ff, , g_SRAM
    Put #ff, , g_PIF_ROM
    Put #ff, , g_PIF_RAM
    Put #ff, , g_EEPROM

    ' 3. VR4300 CPU / COP0 / TLB
    Put #ff, , g_GPR_Hi
    Put #ff, , g_GPR_Lo
    Put #ff, , g_HI_Hi
    Put #ff, , g_HI_Lo
    Put #ff, , g_LO_Hi
    Put #ff, , g_LO_Lo
    Put #ff, , g_CP0
    Put #ff, , g_PC
    Put #ff, , g_NextPC
    Put #ff, , g_NextDelaySlot
    Put #ff, , g_LLBit
    Put #ff, , g_CpuCountStep
    Put #ff, , g_TLB
    Put #ff, , g_TLB_HasEntries
    Put #ff, , g_LastTLB
    Put #ff, , g_TotalInsts
    Put #ff, , g_ExceptionCount
    Put #ff, , g_UnknownOpCount

    ' 4. COP1 (FPU)
    Put #ff, , g_FPR_Hi
    Put #ff, , g_FPR_Lo
    Put #ff, , g_FCR0
    Put #ff, , g_FCR31

    ' 5. MMIO 레지스터 및 AI 2단 FIFO
    Put #ff, , g_ReportedRamSize
    Put #ff, , g_SRAM_Dirty
    Put #ff, , g_EEPROM_Dirty
    Put #ff, , g_PIF_PacketCount

    Put #ff, , g_MI_Mode
    Put #ff, , g_MI_Version
    Put #ff, , g_MI_Intr
    Put #ff, , g_MI_IntrMask
    Put #ff, , g_MI_Pending

    Put #ff, , g_SP_MemAddr
    Put #ff, , g_SP_DramAddr
    Put #ff, , g_SP_RdLen
    Put #ff, , g_SP_WrLen
    Put #ff, , g_SP_Status
    Put #ff, , g_SP_Semaphore
    Put #ff, , g_SP_PC
    Put #ff, , g_SP_StartCount

    Put #ff, , g_DPC_Start
    Put #ff, , g_DPC_End
    Put #ff, , g_DPC_Current
    Put #ff, , g_DPC_Status
    Put #ff, , g_DPC_Clock
    Put #ff, , g_DPC_BufBusy
    Put #ff, , g_DPC_PipeBusy
    Put #ff, , g_DPC_TMEM

    Put #ff, , g_VI_Status
    Put #ff, , g_VI_Origin
    Put #ff, , g_VI_Width
    Put #ff, , g_VI_Intr
    Put #ff, , g_VI_Current
    Put #ff, , g_VI_Burst
    Put #ff, , g_VI_VSync
    Put #ff, , g_VI_HSync
    Put #ff, , g_VI_Leap
    Put #ff, , g_VI_HStart
    Put #ff, , g_VI_VStart
    Put #ff, , g_VI_VBurst
    Put #ff, , g_VI_XScale
    Put #ff, , g_VI_YScale
    Put #ff, , g_VI_FrameCount
    Put #ff, , g_InstsPerFrame

    Put #ff, , g_AI_DramAddr
    Put #ff, , g_AI_Len
    Put #ff, , g_AI_Control
    Put #ff, , g_AI_Status
    Put #ff, , g_AI_DacRate
    Put #ff, , g_AI_BitRate
    Put #ff, , g_AI_FifoAddr
    Put #ff, , g_AI_FifoLen
    Put #ff, , g_AI_FifoCount
    Put #ff, , g_AI_ByteAccum

    Put #ff, , g_PI_DramAddr
    Put #ff, , g_PI_CartAddr
    Put #ff, , g_PI_RdLen
    Put #ff, , g_PI_WrLen
    Put #ff, , g_PI_Status
    Put #ff, , g_PI_BsdDom1Lat
    Put #ff, , g_PI_BsdDom1Pwd
    Put #ff, , g_PI_BsdDom1Pgs
    Put #ff, , g_PI_BsdDom1Rls

    Put #ff, , g_RI_Regs
    Put #ff, , g_SI_DramAddr
    Put #ff, , g_SI_Status

    ' 6. RSP 상태
    Put #ff, , g_LastTask
    Put #ff, , g_RSP_GfxCount
    Put #ff, , g_RSP_AudCount
    Put #ff, , g_RSP_OtherCount
    Put #ff, , g_GfxUcode
    Put #ff, , g_AudABI
    Put #ff, , g_F3D_TriCount

    ' 7. Audio HLE / F3D RDP 내부 상태
    AudioHLE_SaveState ff
    F3D_SaveState ff

    Close #ff
    SaveState_Save = True
    Exit Function

SaveErr:
    outErr = Err.Description
    On Error Resume Next
    If ff <> 0 Then Close #ff
    SaveState_Save = False
End Function

Public Function SaveState_Load(ByVal romPath As String, ByVal slot As Long, Optional ByRef outErr As String = "") As Boolean
    Dim path As String
    Dim ff As Integer
    Dim hdr As SaveStateHeader
    Dim okAud As Boolean, okF3D As Boolean
    Dim calcRate As Long

    If (Not g_RomLoaded) Or Len(romPath) = 0 Then
        outErr = "로드된 ROM이 없습니다."
        Exit Function
    End If

    path = SaveState_BuildPath(romPath, slot)
    If Dir$(path) = "" Then
        outErr = "슬롯 " & CStr(slot Mod 10&) & " 비어 있음"
        Exit Function
    End If

    On Error GoTo LoadErr
    ff = FreeFile
    Open path For Binary Access Read As #ff

    If LOF(ff) < RDRAM_ALLOC_SIZE Then
        Close #ff
        outErr = "손상된 스테이트 파일"
        Exit Function
    End If

    ' 1. 헤더 및 ROM CRC 검증
    Get #ff, , hdr
    If hdr.Magic <> SS_MAGIC Or hdr.Version <> SS_VERSION Or hdr.RamSize <> RDRAM_ALLOC_SIZE Then
        Close #ff
        outErr = "호환되지 않는 스테이트 버전"
        Exit Function
    End If
    If hdr.CRC1 <> g_RomInfo.CRC1 Or hdr.CRC2 <> g_RomInfo.CRC2 Then
        Close #ff
        outErr = "ROM CRC 불일치"
        Exit Function
    End If

    ' 2. 물리 메모리 복원 (호스트 경로·ROM 버퍼·윈도우 설정은 그대로 보존)
    Get #ff, , g_RDRAM
    Get #ff, , g_SP_DMEM
    Get #ff, , g_SP_IMEM
    Get #ff, , g_SRAM
    Get #ff, , g_PIF_ROM
    Get #ff, , g_PIF_RAM
    Get #ff, , g_EEPROM

    ' 3. VR4300 CPU / COP0 / TLB
    Get #ff, , g_GPR_Hi
    Get #ff, , g_GPR_Lo
    Get #ff, , g_HI_Hi
    Get #ff, , g_HI_Lo
    Get #ff, , g_LO_Hi
    Get #ff, , g_LO_Lo
    Get #ff, , g_CP0
    Get #ff, , g_PC
    Get #ff, , g_NextPC
    Get #ff, , g_NextDelaySlot
    Get #ff, , g_LLBit
    Get #ff, , g_CpuCountStep
    Get #ff, , g_TLB
    Get #ff, , g_TLB_HasEntries
    Get #ff, , g_LastTLB
    Get #ff, , g_TotalInsts
    Get #ff, , g_ExceptionCount
    Get #ff, , g_UnknownOpCount

    ' 4. COP1 (FPU)
    Get #ff, , g_FPR_Hi
    Get #ff, , g_FPR_Lo
    Get #ff, , g_FCR0
    Get #ff, , g_FCR31

    ' 5. MMIO 레지스터 및 AI 2단 FIFO
    Get #ff, , g_ReportedRamSize
    Get #ff, , g_SRAM_Dirty
    Get #ff, , g_EEPROM_Dirty
    Get #ff, , g_PIF_PacketCount

    Get #ff, , g_MI_Mode
    Get #ff, , g_MI_Version
    Get #ff, , g_MI_Intr
    Get #ff, , g_MI_IntrMask
    Get #ff, , g_MI_Pending

    Get #ff, , g_SP_MemAddr
    Get #ff, , g_SP_DramAddr
    Get #ff, , g_SP_RdLen
    Get #ff, , g_SP_WrLen
    Get #ff, , g_SP_Status
    Get #ff, , g_SP_Semaphore
    Get #ff, , g_SP_PC
    Get #ff, , g_SP_StartCount

    Get #ff, , g_DPC_Start
    Get #ff, , g_DPC_End
    Get #ff, , g_DPC_Current
    Get #ff, , g_DPC_Status
    Get #ff, , g_DPC_Clock
    Get #ff, , g_DPC_BufBusy
    Get #ff, , g_DPC_PipeBusy
    Get #ff, , g_DPC_TMEM

    Get #ff, , g_VI_Status
    Get #ff, , g_VI_Origin
    Get #ff, , g_VI_Width
    Get #ff, , g_VI_Intr
    Get #ff, , g_VI_Current
    Get #ff, , g_VI_Burst
    Get #ff, , g_VI_VSync
    Get #ff, , g_VI_HSync
    Get #ff, , g_VI_Leap
    Get #ff, , g_VI_HStart
    Get #ff, , g_VI_VStart
    Get #ff, , g_VI_VBurst
    Get #ff, , g_VI_XScale
    Get #ff, , g_VI_YScale
    Get #ff, , g_VI_FrameCount
    Get #ff, , g_InstsPerFrame

    Get #ff, , g_AI_DramAddr
    Get #ff, , g_AI_Len
    Get #ff, , g_AI_Control
    Get #ff, , g_AI_Status
    Get #ff, , g_AI_DacRate
    Get #ff, , g_AI_BitRate
    Get #ff, , g_AI_FifoAddr
    Get #ff, , g_AI_FifoLen
    Get #ff, , g_AI_FifoCount
    Get #ff, , g_AI_ByteAccum

    Get #ff, , g_PI_DramAddr
    Get #ff, , g_PI_CartAddr
    Get #ff, , g_PI_RdLen
    Get #ff, , g_PI_WrLen
    Get #ff, , g_PI_Status
    Get #ff, , g_PI_BsdDom1Lat
    Get #ff, , g_PI_BsdDom1Pwd
    Get #ff, , g_PI_BsdDom1Pgs
    Get #ff, , g_PI_BsdDom1Rls

    Get #ff, , g_RI_Regs
    Get #ff, , g_SI_DramAddr
    Get #ff, , g_SI_Status

    ' 6. RSP 상태
    Get #ff, , g_LastTask
    Get #ff, , g_RSP_GfxCount
    Get #ff, , g_RSP_AudCount
    Get #ff, , g_RSP_OtherCount
    Get #ff, , g_GfxUcode
    Get #ff, , g_AudABI
    Get #ff, , g_F3D_TriCount

    ' 7. Audio HLE / F3D RDP 내부 상태
    okAud = AudioHLE_LoadState(ff)
    okF3D = F3D_LoadState(ff)
    Close #ff

    g_DumpNextDL = False
    g_BP_Hit = False
    RSP_OnStateLoaded
    Input_ClearKeys
    SDL2_ClearQueuedAudio

    If g_AI_DacRate > 0 Then
        calcRate = CLng(48681812# / CDbl(g_AI_DacRate + 1&))
        SDL2_ReopenAudio calcRate
    End If
    g_ResetFramePacing = True

    SaveState_Load = (okAud And okF3D)
    If Not SaveState_Load Then outErr = "오디오/그래픽 상태 복원 실패"
    Exit Function

LoadErr:
    outErr = Err.Description
    On Error Resume Next
    If ff <> 0 Then Close #ff
    SaveState_Load = False
End Function
