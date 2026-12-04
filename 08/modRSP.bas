Attribute VB_Name = "modRSP"
Option Explicit

Public Const M_GFXTASK As Long = 1&
Public Const M_AUDTASK As Long = 2&
Public Const M_VIDTASK As Long = 3&
Public Const M_JPGTASK As Long = 4&

' --- 그래픽 마이크로코드 종류 ---
Public Const UCODE_F3D As Long = 0&      ' Fast3D / GBI0 (슈퍼마리오 64)
Public Const UCODE_F3DEX As Long = 1&    ' F3DEX / GBI1
Public Const UCODE_F3DEX2 As Long = 2&   ' F3DEX2 / F3DZEX / GBI2 (젤다의 전설 OoT)

' --- 오디오 HLE ABI 종류 ---
Public Const AUD_ABI_1 As Long = 1&      ' ABI1 (슈퍼마리오 64)
Public Const AUD_ABI_2 As Long = 2&      ' ABI2 / Nead (젤다의 전설 OoT)

Public Type N64OSTask
    TaskType As Long        ' 0xFC0
    flags As Long           ' 0xFC4
    UcodeBoot As Long       ' 0xFC8
    UcodeBootSize As Long   ' 0xFCC
    Ucode As Long           ' 0xFD0
    UcodeSize As Long       ' 0xFD4
    UcodeData As Long       ' 0xFD8
    ucodeDataSize As Long   ' 0xFDC
    DramStack As Long       ' 0xFE0
    DramStackSize As Long   ' 0xFE4
    OutputBuff As Long      ' 0xFE8
    OutputBuffSize As Long  ' 0xFEC
    dataPtr As Long         ' 0xFF0
    dataSize As Long        ' 0xFF4
    YieldDataPtr As Long    ' 0xFF8
    YieldDataSize As Long   ' 0xFFC
End Type

Public g_LastTask As N64OSTask
Public g_RSP_GfxCount As Long
Public g_RSP_AudCount As Long
Public g_RSP_OtherCount As Long

Public g_GfxUcode As Long
Public g_AudABI As Long

Private m_LastGfxUcodeData As Long
Private m_LastAudUcodeData As Long

Public Sub RSP_Reset()
    Dim idPrefix As String
    g_RSP_GfxCount = 0
    g_RSP_AudCount = 0
    g_RSP_OtherCount = 0
    m_LastGfxUcodeData = -1&
    m_LastAudUcodeData = -1&

    ' 게임 ID 기반 초기 기본값 설정 (실제 첫 OSTask에서 문자열로 재검증)
    idPrefix = left$(g_RomInfo.GameID, 3)
    If idPrefix = "CZL" Or idPrefix = "NZL" Or idPrefix = "NZS" Then
        g_GfxUcode = UCODE_F3DEX2
        g_AudABI = AUD_ABI_2
    Else
        g_GfxUcode = UCODE_F3D
        g_AudABI = AUD_ABI_1
    End If
End Sub

' --- OSTask.UcodeData 내 ASCII 시그니처로 그래픽 ucode 자동 판별 ---
Private Sub DetectGfxUcode(ByVal ucodeDataAddr As Long, ByVal ucodeDataSize As Long)
    Dim phys As Long, scanLen As Long, i As Long
    Dim s As String, b As Byte
    Dim idPrefix As String

    If ucodeDataAddr = m_LastGfxUcodeData Then Exit Sub
    m_LastGfxUcodeData = ucodeDataAddr

    phys = VirtToPhys(ucodeDataAddr)
    scanLen = ucodeDataSize
    If scanLen <= 0 Or scanLen > 2048& Then scanLen = 2048&
    If phys < 0 Or phys + scanLen > RDRAM_ALLOC_SIZE Then Exit Sub

    ' 출력 가능 ASCII 구간만 빠르게 추출
    s = Space$(scanLen)
    For i = 0 To scanLen - 1
        b = g_RDRAM(phys + i)
        If b >= 32 And b <= 126 Then
            Mid$(s, i + 1, 1) = Chr$(b)
        End If
    Next i

    If InStr(1, s, "F3DZEX", vbBinaryCompare) > 0 Or _
       InStr(1, s, "F3DEX2", vbBinaryCompare) > 0 Or _
       InStr(1, s, "F3DLX2", vbBinaryCompare) > 0 Or _
       InStr(1, s, "L3DEX2", vbBinaryCompare) > 0 Or _
       InStr(1, s, "S2DEX2", vbBinaryCompare) > 0 Then
        g_GfxUcode = UCODE_F3DEX2
    ElseIf InStr(1, s, "F3DEX", vbBinaryCompare) > 0 Or _
           InStr(1, s, "F3DLX", vbBinaryCompare) > 0 Or _
           InStr(1, s, "L3DEX", vbBinaryCompare) > 0 Then
        g_GfxUcode = UCODE_F3DEX
    ElseIf InStr(1, s, "RSP SW Version", vbBinaryCompare) > 0 Then
        g_GfxUcode = UCODE_F3D
    Else
        idPrefix = left$(g_RomInfo.GameID, 3)
        If idPrefix = "CZL" Or idPrefix = "NZL" Or idPrefix = "NZS" Then
            g_GfxUcode = UCODE_F3DEX2
        Else
            g_GfxUcode = UCODE_F3D
        End If
    End If

    Debug.Print "[RSP] Detected GFX Ucode=" & g_GfxUcode & " (0=F3D, 1=F3DEX, 2=F3DEX2) | UcodeData=" & Hex32(ucodeDataAddr)
End Sub

' --- 오디오 마이크로코드 ABI 자동 판별 ---
Private Sub DetectAudABI(ByVal ucodeDataAddr As Long)
    Dim idPrefix As String
    If ucodeDataAddr = m_LastAudUcodeData Then Exit Sub
    m_LastAudUcodeData = ucodeDataAddr

    idPrefix = left$(g_RomInfo.GameID, 3)
    If idPrefix = "CZL" Or idPrefix = "NZL" Or idPrefix = "NZS" Then
        g_AudABI = AUD_ABI_2
    ElseIf g_GfxUcode = UCODE_F3DEX2 Then
        g_AudABI = AUD_ABI_2
    Else
        g_AudABI = AUD_ABI_1
    End If
End Sub

' --- SP_STATUS에서 HALT 비트가 해제될 때 호출 ---
Public Sub RSP_ExecuteTask()
    g_LastTask.TaskType = ReadBE32Arr(g_SP_DMEM, &HFC0&)
    g_LastTask.flags = ReadBE32Arr(g_SP_DMEM, &HFC4&)
    g_LastTask.UcodeBoot = ReadBE32Arr(g_SP_DMEM, &HFC8&)
    g_LastTask.UcodeBootSize = ReadBE32Arr(g_SP_DMEM, &HFCC&)
    g_LastTask.Ucode = ReadBE32Arr(g_SP_DMEM, &HFD0&)
    g_LastTask.UcodeSize = ReadBE32Arr(g_SP_DMEM, &HFD4&)
    g_LastTask.UcodeData = ReadBE32Arr(g_SP_DMEM, &HFD8&)
    g_LastTask.ucodeDataSize = ReadBE32Arr(g_SP_DMEM, &HFDC&)
    g_LastTask.DramStack = ReadBE32Arr(g_SP_DMEM, &HFE0&)
    g_LastTask.DramStackSize = ReadBE32Arr(g_SP_DMEM, &HFE4&)
    g_LastTask.OutputBuff = ReadBE32Arr(g_SP_DMEM, &HFE8&)
    g_LastTask.OutputBuffSize = ReadBE32Arr(g_SP_DMEM, &HFEC&)
    g_LastTask.dataPtr = ReadBE32Arr(g_SP_DMEM, &HFF0&)
    g_LastTask.dataSize = ReadBE32Arr(g_SP_DMEM, &HFF4&)
    g_LastTask.YieldDataPtr = ReadBE32Arr(g_SP_DMEM, &HFF8&)
    g_LastTask.YieldDataSize = ReadBE32Arr(g_SP_DMEM, &HFFC&)

    Select Case g_LastTask.TaskType
        Case M_GFXTASK
            g_RSP_GfxCount = g_RSP_GfxCount + 1
            DetectGfxUcode g_LastTask.UcodeData, g_LastTask.ucodeDataSize
            F3D_ProcessDisplayList g_LastTask.dataPtr

            g_SP_Status = (g_SP_Status And (Not &H180&)) Or &H203&
            If (g_SP_Status And &H40&) <> 0 Then MI_SetInterrupt MI_INTR_SP
            MI_SetInterrupt MI_INTR_DP

            If g_RSP_GfxCount <= 3 Then
                Debug.Print "[GFX #" & g_RSP_GfxCount & "] Ucode=" & g_GfxUcode & _
                            " DL=" & Hex32(g_LastTask.dataPtr) & _
                            " Tri=" & g_F3D_TriCount & " VI_Org=" & Hex32(g_VI_Origin)
            End If

        Case M_AUDTASK
            g_RSP_AudCount = g_RSP_AudCount + 1
            DetectAudABI g_LastTask.UcodeData
            AudioHLE_ProcessList g_LastTask.dataPtr, g_LastTask.dataSize

            g_SP_Status = (g_SP_Status And (Not &H180&)) Or &H203&
            If (g_SP_Status And &H40&) <> 0 Then MI_SetInterrupt MI_INTR_SP

        Case M_JPGTASK
            ' 젤다 OoT 프리렌더 배경 JPEG 태스크 완료 신호 반환 (실행 정지 방지)
            g_RSP_OtherCount = g_RSP_OtherCount + 1
            g_SP_Status = (g_SP_Status And (Not &H180&)) Or &H203&
            If (g_SP_Status And &H40&) <> 0 Then MI_SetInterrupt MI_INTR_SP

        Case Else
            g_RSP_OtherCount = g_RSP_OtherCount + 1
            If g_RSP_OtherCount <= 5 Then
                Debug.Print "[RSP OTHER #" & g_RSP_OtherCount & "] Type=" & Hex32(g_LastTask.TaskType) & _
                            " DataPtr=" & Hex32(g_LastTask.dataPtr)
            End If
            g_SP_Status = (g_SP_Status And (Not &H180&)) Or &H203&
            If (g_SP_Status And &H40&) <> 0 Then MI_SetInterrupt MI_INTR_SP
            MI_SetInterrupt MI_INTR_DP
    End Select
End Sub

