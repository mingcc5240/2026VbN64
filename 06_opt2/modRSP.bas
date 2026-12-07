Attribute VB_Name = "modRSP"
Option Explicit

Public Const M_GFXTASK As Long = 1&
Public Const M_AUDTASK As Long = 2&
Public Const M_VIDTASK As Long = 3&
Public Const M_JPGTASK As Long = 4&

' --- 그래픽 마이크로코드 종류 ---
Public Const UCODE_F3D As Long = 0&      ' Fast3D / GBI0 (슈퍼마리오 64)
Public Const UCODE_F3DEX As Long = 1&    ' F3DEX / GBI1 (마리오 카트 64 등)
Public Const UCODE_F3DEX2 As Long = 2&   ' F3DEX2 / F3DZEX / GBI2 (젤다 OoT / 릿지레이서 64)
Public Const UCODE_F3DWRUS As Long = 3&  ' Wave Race 64 (US/Shindou)

' --- 오디오 HLE ABI 종류 ---
Public Const AUD_ABI_1 As Long = 1&      ' ABI1 (슈퍼마리오 64 / 웨이브레이스 64 / 릿지레이서 64)
Public Const AUD_ABI_2 As Long = 2&      ' ABI2 / Nead (젤다 OoT / 마리오 카트 64 등)

Public Type N64OSTask
    TaskType As Long        ' 0xFC0
    flags As Long           ' 0xFC4
    UcodeBoot As Long       ' 0xFC8
    UcodeBootSize As Long   ' 0xFCC
    ucode As Long           ' 0xFD0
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

' --- M_JPGTASK (njpgdsp / 젤다 OoT 프리렌더 배경) LUT ---
Private m_JpegReady As Boolean
Private m_ZZToNat(0 To 63) As Long
Private m_IDCT(0 To 7, 0 To 7) As Single
Private m_AANInv(0 To 7) As Single

' --- 디버거(frmDebug) 연동 JPEG 상태 ---
Public g_JpegDiv As Single
Public g_JpegUseAAN As Boolean
Public g_JpegLastMb As Long
Public g_JpegLastMode As Long
Public g_JpegLastBuf As Long
Public g_JpegQtY(0 To 7) As Long
Public g_JpegSub0(0 To 7) As Long
Public g_GfxUcodeOverride As Long   ' -1=자동, 0~3=강제
Public g_AudABIOverride As Long     ' -1=자동, 1~2=강제
Public g_GfxUcodeBanner As String

Public g_RspUnkCount As Long
Public g_RspUnkType(0 To 15) As Long
Public g_RspUnkUcode(0 To 15) As Long
Public g_RspUnkUcodeData(0 To 15) As Long
Public g_RspUnkDataPtr(0 To 15) As Long
Public g_RspUnkHits(0 To 15) As Long

Public Function RSP_GetUcodeName(ByVal ucode As Long) As String
    Select Case ucode
        Case UCODE_F3D:     RSP_GetUcodeName = "F3D (GBI0)"
        Case UCODE_F3DEX:   RSP_GetUcodeName = "F3DEX (GBI1)"
        Case UCODE_F3DEX2:  RSP_GetUcodeName = "F3DEX2 (GBI2)"
        Case UCODE_F3DWRUS: RSP_GetUcodeName = "F3DWRUS"
        Case Else:          RSP_GetUcodeName = "Unknown(" & CStr(ucode) & ")"
    End Select
End Function

Public Function RSP_GetAudABIName(ByVal abi As Long) As String
    Select Case abi
        Case AUD_ABI_1: RSP_GetAudABIName = "ABI1"
        Case AUD_ABI_2: RSP_GetAudABIName = "ABI2 (Nead)"
        Case Else:      RSP_GetAudABIName = "Unknown(" & CStr(abi) & ")"
    End Select
End Function

Public Sub RSP_ClearDiagLogs()
    g_RspUnkCount = 0
    Erase g_RspUnkType
    Erase g_RspUnkUcode
    Erase g_RspUnkUcodeData
    Erase g_RspUnkDataPtr
    Erase g_RspUnkHits
End Sub

Private Sub RSP_LogUnknownTask()
    Dim i As Long
    For i = 0 To g_RspUnkCount - 1
        If g_RspUnkType(i) = g_LastTask.TaskType And g_RspUnkUcode(i) = g_LastTask.ucode Then
            g_RspUnkHits(i) = g_RspUnkHits(i) + 1
            Exit Sub
        End If
    Next i
    If g_RspUnkCount < 16 Then
        g_RspUnkType(g_RspUnkCount) = g_LastTask.TaskType
        g_RspUnkUcode(g_RspUnkCount) = g_LastTask.ucode
        g_RspUnkUcodeData(g_RspUnkCount) = g_LastTask.UcodeData
        g_RspUnkDataPtr(g_RspUnkCount) = g_LastTask.dataPtr
        g_RspUnkHits(g_RspUnkCount) = 1
        g_RspUnkCount = g_RspUnkCount + 1
    End If
End Sub

Private Sub InitJpegTables()
    Const PI As Double = 3.14159265358979
    Dim zz As Variant
    Dim i As Long, x As Long, u As Long
    Dim cu As Double

    If m_JpegReady Then Exit Sub

    zz = Array( _
         0, 1, 8, 16, 9, 2, 3, 10, _
        17, 24, 32, 25, 18, 11, 4, 5, _
        12, 19, 26, 33, 40, 48, 41, 34, _
        27, 20, 13, 6, 7, 14, 21, 28, _
        35, 42, 49, 56, 57, 50, 43, 36, _
        29, 22, 15, 23, 30, 37, 44, 51, _
        58, 59, 52, 45, 38, 31, 39, 46, _
        53, 60, 61, 54, 47, 55, 62, 63)
    For i = 0 To 63
        m_ZZToNat(i) = CLng(zz(i))
    Next i

    For x = 0 To 7
        For u = 0 To 7
            If u = 0 Then cu = 0.707106781186548 Else cu = 1#
            m_IDCT(x, u) = CSng(0.5 * cu * Cos((CDbl(2 * x + 1) * CDbl(u) * PI) / 16#))
        Next u
    Next x

    m_AANInv(0) = 1!
    For u = 1 To 7
        m_AANInv(u) = CSng(1# / (1.4142135623731 * Cos(CDbl(u) * PI / 16#)))
    Next u

    If g_JpegDiv <= 0! Then g_JpegDiv = 1!
    g_JpegUseAAN = False
    m_JpegReady = True
End Sub

Public Sub RSP_Reset()
    Dim idPrefix As String
    InitJpegTables
    g_RSP_GfxCount = 0
    g_RSP_AudCount = 0
    g_RSP_OtherCount = 0
    m_LastGfxUcodeData = -1&
    m_LastAudUcodeData = -1&

    g_GfxUcodeOverride = -1&
    g_AudABIOverride = -1&
    g_GfxUcodeBanner = "(미감지)"
    RSP_ClearDiagLogs
    
    idPrefix = left$(g_RomInfo.GameID, 3)
    If idPrefix = "CZL" Or idPrefix = "NZL" Or idPrefix = "NZS" Then
        g_GfxUcode = UCODE_F3DEX2
        g_AudABI = AUD_ABI_2
    Else
        g_GfxUcode = UCODE_F3D
        g_AudABI = AUD_ABI_1
    End If
End Sub

Public Sub RSP_OnStateLoaded()
    m_LastGfxUcodeData = -1&
    m_LastAudUcodeData = -1&
End Sub


'''
Private Sub DetectGfxUcode(ByVal ucodeDataAddr As Long, ByVal ucodeDataSize As Long)
    Dim phys As Long, scanLen As Long, i As Long
    Dim s As String, b As Byte, pPos As Long
    Dim idPrefix As String

    If g_GfxUcodeOverride >= 0& And g_GfxUcodeOverride <= 3& Then
        g_GfxUcode = g_GfxUcodeOverride
        If ucodeDataAddr = m_LastGfxUcodeData Then Exit Sub
    Else
        If ucodeDataAddr = m_LastGfxUcodeData Then Exit Sub
    End If
    m_LastGfxUcodeData = ucodeDataAddr

    phys = VirtToPhys(ucodeDataAddr)
    scanLen = ucodeDataSize
    If scanLen <= 0 Or scanLen > 2048& Then scanLen = 2048&
    If phys < 0 Or phys + scanLen > RDRAM_ALLOC_SIZE Then Exit Sub

    s = Space$(scanLen)
    For i = 0 To scanLen - 1
        b = g_RDRAM(phys + i)
        If b >= 32 And b <= 126 Then Mid$(s, i + 1, 1) = Chr$(b)
    Next i

    ' 실제 마이크로코드 ASCII 배너 문자열 추출 (새 게임 판별용)
    pPos = InStr(1, s, "RSP ", vbBinaryCompare)
    If pPos > 0 Then
        g_GfxUcodeBanner = Trim$(Mid$(s, pPos, 72))
    Else
        g_GfxUcodeBanner = "(배너 없음 @ " & Hex32(ucodeDataAddr) & ")"
    End If

    If g_GfxUcodeOverride >= 0& And g_GfxUcodeOverride <= 3& Then
        g_GfxUcode = g_GfxUcodeOverride
        Exit Sub
    End If

    idPrefix = left$(g_RomInfo.GameID, 3)
    If InStr(1, s, "F3DZEX", vbBinaryCompare) > 0 Or _
       InStr(1, s, "F3DEX2", vbBinaryCompare) > 0 Or _
       InStr(1, s, "F3DLX2", vbBinaryCompare) > 0 Or _
       InStr(1, s, "L3DEX2", vbBinaryCompare) > 0 Or _
       InStr(1, s, "S2DEX2", vbBinaryCompare) > 0 Or _
       InStr(1, s, "fifo 2.", vbBinaryCompare) > 0 Or _
       InStr(1, s, "xbus 2.", vbBinaryCompare) > 0 Then
        g_GfxUcode = UCODE_F3DEX2
    ElseIf InStr(1, s, "F3DEX", vbBinaryCompare) > 0 Or _
           InStr(1, s, "F3DLX", vbBinaryCompare) > 0 Or _
           InStr(1, s, "L3DEX", vbBinaryCompare) > 0 Then
        g_GfxUcode = UCODE_F3DEX
    ElseIf InStr(1, s, "RSP SW Version", vbBinaryCompare) > 0 Then
        If idPrefix = "NWR" Or idPrefix = "NSW" Then
            g_GfxUcode = UCODE_F3DWRUS
        Else
            g_GfxUcode = UCODE_F3D
        End If
    Else
        If idPrefix = "CZL" Or idPrefix = "NZL" Or idPrefix = "NZS" Or idPrefix = "NRZ" Then
            g_GfxUcode = UCODE_F3DEX2
        Else
            g_GfxUcode = UCODE_F3D
        End If
    End If
End Sub
''


'''
Private Sub DetectAudABI(ByVal ucodeDataAddr As Long, ByVal dataPtr As Long, ByVal dataSize As Long)
    Dim idPrefix As String
    Dim pc As Long, n As Long, i As Long
    Dim w0 As Long, cmd As Long
    Dim hasNead As Boolean

    If g_AudABIOverride = AUD_ABI_1 Or g_AudABIOverride = AUD_ABI_2 Then
        g_AudABI = g_AudABIOverride
        Exit Sub
    End If

    If ucodeDataAddr = m_LastAudUcodeData Then Exit Sub

    idPrefix = left$(g_RomInfo.GameID, 3)
    If idPrefix = "CZL" Or idPrefix = "NZL" Or idPrefix = "NZS" Or _
       idPrefix = "NKT" Or idPrefix = "NFX" Or idPrefix = "NYS" Or _
       idPrefix = "CFZ" Or idPrefix = "N10" Then
        g_AudABI = AUD_ABI_2
        m_LastAudUcodeData = ucodeDataAddr
        Exit Sub
    End If

    pc = VirtToPhys(dataPtr)
    n = dataSize \ 8&
    If n <= 0& Then Exit Sub ' 빈 초기화 리스트에서는 캐시 고착 금지
    If n > 256& Then n = 256&
    hasNead = False

    For i = 0 To n - 1
        If pc < 0 Or pc + 7 >= RDRAM_ALLOC_SIZE Then Exit For
        w0 = ReadBE32Arr(g_RDRAM, pc)
        pc = pc + 8&
        If w0 < 0 Then
            cmd = ((w0 And &H7FFFFFFF) \ &H1000000) Or &H80&
        Else
            cmd = w0 \ &H1000000
        End If
        If cmd >= &H11& And cmd <= &H17& Then
            hasNead = True
            Exit For
        End If
    Next i

    If hasNead Then
        g_AudABI = AUD_ABI_2
        m_LastAudUcodeData = ucodeDataAddr
    Else
        g_AudABI = AUD_ABI_1
        If n >= 16& Then m_LastAudUcodeData = ucodeDataAddr
    End If
End Sub
'''
' =============================================================================
' M_JPGTASK HLE 디코더 (젤다 OoT njpgdsp / Mode 0=4:2:2, Mode 2=4:2:0)
' =============================================================================
Private Sub DecodeJpegSubBlock(ByVal dramOff As Long, ByRef qTbl() As Long, ByRef outPix() As Single)
    Dim nat(0 To 63) As Single
    Dim tmp(0 To 63) As Single
    Dim i As Long, y As Long, x As Long, u As Long, v As Long
    Dim u16 As Long, s16 As Long, natIdx As Long
    Dim acc As Single, rowOff As Long, invDiv As Single

    If g_JpegDiv > 0.001! Then invDiv = 1! / g_JpegDiv Else invDiv = 1!

    For i = 0 To 63
        u16 = (CLng(g_RDRAM(dramOff + i * 2)) * 256&) Or CLng(g_RDRAM(dramOff + i * 2 + 1))
        If u16 >= 32768 Then s16 = u16 - 65536 Else s16 = u16
        natIdx = m_ZZToNat(i)
        If g_JpegUseAAN Then
            nat(natIdx) = CSng(s16) * CSng(qTbl(i)) * invDiv * m_AANInv(natIdx \ 8&) * m_AANInv(natIdx And 7&)
        Else
            nat(natIdx) = CSng(s16) * CSng(qTbl(i)) * invDiv
        End If
    Next i

    ' 1D IDCT (행)
    For y = 0 To 7
        rowOff = y * 8
        For x = 0 To 7
            acc = 0!
            For u = 0 To 7
                acc = acc + nat(rowOff + u) * m_IDCT(x, u)
            Next u
            tmp(rowOff + x) = acc
        Next x
    Next y

    ' 1D IDCT (열)
    For x = 0 To 7
        For y = 0 To 7
            acc = 0!
            For v = 0 To 7
                acc = acc + tmp(v * 8 + x) * m_IDCT(y, v)
            Next v
            outPix(y * 8 + x) = acc
        Next y
    Next x
End Sub

Private Sub WriteRGBA5551Pixel(ByVal dstOff As Long, ByVal yVal As Single, ByVal cbVal As Single, ByVal crVal As Single)
    Dim r As Single, g As Single, b As Single
    Dim r5 As Long, g5 As Long, b5 As Long, p16 As Long

    yVal = yVal + 128!
    r = yVal + 1.402! * crVal
    g = yVal - 0.344136! * cbVal - 0.714136! * crVal
    b = yVal + 1.772! * cbVal

    If r < 0! Then r = 0! Else If r > 255! Then r = 255!
    If g < 0! Then g = 0! Else If g > 255! Then g = 255!
    If b < 0! Then b = 0! Else If b > 255! Then b = 255!

    r5 = CLng(r) \ 8&
    g5 = CLng(g) \ 8&
    b5 = CLng(b) \ 8&
    p16 = (r5 * 2048&) Or (g5 * 64&) Or (b5 * 2&) Or 1&

    g_RDRAM(dstOff) = (p16 \ 256&) And &HFF&
    g_RDRAM(dstOff + 1) = p16 And &HFF&
End Sub

Private Sub ExecuteJpegTask(ByVal taskDataPtr As Long)
    Dim tdPhys As Long
    Dim bufPhys As Long, mbCount As Long, mode As Long
    Dim qtYPhys As Long, qtUPhys As Long, qtVPhys As Long
    Dim qtY(0 To 63) As Long, qtU(0 To 63) As Long, qtV(0 To 63) As Long
    Dim y0(0 To 63) As Single, y1(0 To 63) As Single, y2(0 To 63) As Single, y3(0 To 63) As Single
    Dim cb(0 To 63) As Single, cr(0 To 63) As Single
    Dim i As Long, mb As Long, py As Long, px As Long, uvIdx As Long
    Dim inOff As Long, outOff As Long, inStride As Long
    Dim yPix As Single, u16 As Long

    InitJpegTables
    tdPhys = VirtToPhys(taskDataPtr)
    If tdPhys < 0 Or tdPhys + 23 >= RDRAM_ALLOC_SIZE Then Exit Sub

    bufPhys = VirtToPhys(ReadBE32Arr(g_RDRAM, tdPhys))
    mbCount = ReadBE32Arr(g_RDRAM, tdPhys + 4)
    mode = ReadBE32Arr(g_RDRAM, tdPhys + 8)
    qtYPhys = VirtToPhys(ReadBE32Arr(g_RDRAM, tdPhys + 12))
    qtUPhys = VirtToPhys(ReadBE32Arr(g_RDRAM, tdPhys + 16))
    qtVPhys = VirtToPhys(ReadBE32Arr(g_RDRAM, tdPhys + 20))

    g_JpegLastBuf = bufPhys
    g_JpegLastMb = mbCount
    g_JpegLastMode = mode

    If mbCount <= 0 Or mbCount > 1024 Then Exit Sub
    If qtYPhys < 0 Or qtYPhys + 127 >= RDRAM_ALLOC_SIZE Then Exit Sub
    If qtUPhys < 0 Or qtUPhys + 127 >= RDRAM_ALLOC_SIZE Then Exit Sub
    If qtVPhys < 0 Or qtVPhys + 127 >= RDRAM_ALLOC_SIZE Then Exit Sub

    For i = 0 To 63
        qtY(i) = ReadBE16Arr(g_RDRAM, qtYPhys + i * 2)
        qtU(i) = ReadBE16Arr(g_RDRAM, qtUPhys + i * 2)
        qtV(i) = ReadBE16Arr(g_RDRAM, qtVPhys + i * 2)
        If i < 8 Then g_JpegQtY(i) = qtY(i)
    Next i

    If bufPhys >= 0 And bufPhys + 15 < RDRAM_ALLOC_SIZE Then
        For i = 0 To 7
            u16 = (CLng(g_RDRAM(bufPhys + i * 2)) * 256&) Or CLng(g_RDRAM(bufPhys + i * 2 + 1))
            If u16 >= 32768 Then g_JpegSub0(i) = u16 - 65536 Else g_JpegSub0(i) = u16
        Next i
    End If

    If mode = 0& Then
        inStride = 512&
        If bufPhys < 0 Or bufPhys + mbCount * inStride > RDRAM_ALLOC_SIZE Then Exit Sub

        For mb = 0 To mbCount - 1
            inOff = bufPhys + mb * inStride
            outOff = inOff

            DecodeJpegSubBlock inOff, qtY, y0
            DecodeJpegSubBlock inOff + 128&, qtY, y1
            DecodeJpegSubBlock inOff + 256&, qtU, cb
            DecodeJpegSubBlock inOff + 384&, qtV, cr

            For py = 0 To 7
                For px = 0 To 15
                    uvIdx = py * 8& + (px \ 2&)
                    If px < 8 Then yPix = y0(py * 8& + px) Else yPix = y1(py * 8& + (px - 8&))
                    WriteRGBA5551Pixel outOff + (py * 16& + px) * 2&, yPix, cb(uvIdx), cr(uvIdx)
                Next px
            Next py
        Next mb
    Else
        inStride = 768&
        If bufPhys < 0 Or bufPhys + mbCount * inStride > RDRAM_ALLOC_SIZE Then Exit Sub

        For mb = 0 To mbCount - 1
            inOff = bufPhys + mb * inStride
            outOff = inOff

            DecodeJpegSubBlock inOff, qtY, y0
            DecodeJpegSubBlock inOff + 128&, qtY, y1
            DecodeJpegSubBlock inOff + 256&, qtY, y2
            DecodeJpegSubBlock inOff + 384&, qtY, y3
            DecodeJpegSubBlock inOff + 512&, qtU, cb
            DecodeJpegSubBlock inOff + 640&, qtV, cr

            For py = 0 To 15
                For px = 0 To 15
                    uvIdx = (py \ 2&) * 8& + (px \ 2&)
                    If py < 8 Then
                        If px < 8 Then yPix = y0(py * 8& + px) Else yPix = y1(py * 8& + (px - 8&))
                    Else
                        If px < 8 Then yPix = y2((py - 8&) * 8& + px) Else yPix = y3((py - 8&) * 8& + (px - 8&))
                    End If
                    WriteRGBA5551Pixel outOff + (py * 16& + px) * 2&, yPix, cb(uvIdx), cr(uvIdx)
                Next px
            Next py
        Next mb
    End If
End Sub

' --- SP_STATUS에서 HALT 비트가 해제될 때 호출 ---
Public Sub RSP_ExecuteTask()
    g_LastTask.TaskType = ReadBE32Arr(g_SP_DMEM, &HFC0&)
    g_LastTask.flags = ReadBE32Arr(g_SP_DMEM, &HFC4&)
    g_LastTask.UcodeBoot = ReadBE32Arr(g_SP_DMEM, &HFC8&)
    g_LastTask.UcodeBootSize = ReadBE32Arr(g_SP_DMEM, &HFCC&)
    g_LastTask.ucode = ReadBE32Arr(g_SP_DMEM, &HFD0&)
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

        Case M_AUDTASK
            g_RSP_AudCount = g_RSP_AudCount + 1
            DetectAudABI g_LastTask.UcodeData, g_LastTask.dataPtr, g_LastTask.dataSize
            AudioHLE_ProcessList g_LastTask.dataPtr, g_LastTask.dataSize

            g_SP_Status = (g_SP_Status And (Not &H180&)) Or &H203&
            If (g_SP_Status And &H40&) <> 0 Then MI_SetInterrupt MI_INTR_SP

        Case M_JPGTASK
            g_RSP_OtherCount = g_RSP_OtherCount + 1
            ExecuteJpegTask g_LastTask.dataPtr

            g_SP_Status = (g_SP_Status And (Not &H180&)) Or &H203&
            If (g_SP_Status And &H40&) <> 0 Then MI_SetInterrupt MI_INTR_SP

        Case Else
            RSP_LogUnknownTask
            g_RSP_OtherCount = g_RSP_OtherCount + 1
            g_SP_Status = (g_SP_Status And (Not &H180&)) Or &H203&
            If (g_SP_Status And &H40&) <> 0 Then MI_SetInterrupt MI_INTR_SP
            MI_SetInterrupt MI_INTR_DP
    End Select
End Sub

