Attribute VB_Name = "modAudio"
Option Explicit

Private Declare Sub CopyMemory Lib "kernel32.dll" Alias "RtlMoveMemory" ( _
    ByRef Destination As Any, ByRef Source As Any, ByVal Length As Long)

' --- 공통 / ABI1 플래그 ---
Private Const A_INIT As Long = &H1&
Private Const A_LOOP As Long = &H2&
Private Const A_LEFT As Long = &H2&
Private Const A_VOL As Long = &H4&
Private Const A_ADPCM_2BIT As Long = &H4&
Private Const A_AUX As Long = &H8&

' --- DMEM 오디오 스크래치패드 (8KB) & 세그먼트/코드북 ---
Private m_AudBuf(0 To &H1FFF&) As Byte
Private m_AudSeg(0 To 15) As Long
Private m_ADPCMTable(0 To 255) As Long

' --- 공용 선할당 스크래치 버퍼 (매 명령어 ReDim 제거) ---
Private m_MoveTmp(0 To &H1FFF&) As Byte
Private m_AdpcmIn(0 To 4095) As Byte
Private m_ResampIn(0 To 4095) As Long
Private m_IntL(0 To 2047) As Long
Private m_IntR(0 To 2047) As Long

' --- 64위상 x 4탭 큐빅 리샘플링 LUT (S1.15, 합=32768) ---
Private m_ResampleLUT(0 To 255) As Long
Private m_LutReady As Boolean

' --- 공통 버퍼 레지스터 ---
Private m_InBuf As Long
Private m_OutBuf As Long
Private m_Count As Long
Private m_AuxA As Long
Private m_AuxC As Long
Private m_AuxE As Long
Private m_LoopVal As Long

' --- ABI1 (SM64) 엔벨로프 볼륨 상태 ---
Private m_Vol(0 To 1) As Long
Private m_Target(0 To 1) As Long
Private m_Rate(0 To 1) As Long
Private m_Dry As Long
Private m_Wet As Long
Private m_VolDirtyMask As Long ' Bit0=L target/rate, Bit1=R target/rate, Bit2=Dry/Wet

' --- ABI2 / Nead (젤다 OoT) 전용 상태 ---
Private m_NeadVolL As Long
Private m_NeadVolR As Long
Private m_NeadVolWet As Long
Private m_NeadRampL As Long
Private m_NeadRampR As Long
Private m_NeadRampWet As Long
Private m_FilterCount As Long
Private m_FilterLUT(0 To 7) As Long
Private m_FilterReady As Boolean

' =============================================================================
' 초기화 및 4탭 리샘플링 테이블 생성
' =============================================================================
Private Sub InitResampleLUT()
    Dim p As Long, t As Double, t2 As Double, t3 As Double
    Dim c0 As Long, c1 As Long, c2 As Long, c3 As Long
    If m_LutReady Then Exit Sub

    For p = 0 To 63
        t = CDbl(p) / 64#
        t2 = t * t
        t3 = t2 * t
        c0 = CLng((-0.5 * t + t2 - 0.5 * t3) * 32768#)
        c1 = CLng((1# - 2.5 * t2 + 1.5 * t3) * 32768#)
        c2 = CLng((0.5 * t + 2# * t2 - 1.5 * t3) * 32768#)
        c3 = 32768 - c0 - c1 - c2
        m_ResampleLUT(p * 4) = c0
        m_ResampleLUT(p * 4 + 1) = c1
        m_ResampleLUT(p * 4 + 2) = c2
        m_ResampleLUT(p * 4 + 3) = c3
    Next p
    m_LutReady = True
End Sub

Public Sub AudioHLE_Reset()
    InitResampleLUT
    Erase m_AudBuf
    Erase m_AudSeg
    Erase m_ADPCMTable
    Erase m_FilterLUT

    m_InBuf = 0: m_OutBuf = 0: m_Count = 0
    m_AuxA = 0: m_AuxC = 0: m_AuxE = 0
    m_LoopVal = 0

    m_Vol(0) = 0: m_Vol(1) = 0
    m_Target(0) = 0: m_Target(1) = 0
    m_Rate(0) = 0: m_Rate(1) = 0
    m_Dry = &H7FFF&: m_Wet = 0
    m_VolDirtyMask = 0

    m_NeadVolL = 0: m_NeadVolR = 0: m_NeadVolWet = 0
    m_NeadRampL = 0: m_NeadRampR = 0: m_NeadRampWet = 0
    m_FilterCount = 0
    m_FilterReady = False
End Sub

' --- 주소 변환 ---
Private Function AudSegToPhys(ByVal segAddr As Long) As Long
    Dim seg As Long
    If segAddr < 0 Then
        AudSegToPhys = segAddr And &H7FFFFF
    Else
        seg = (segAddr \ &H1000000) And &HF&
        AudSegToPhys = (m_AudSeg(seg) + (segAddr And &HFFFFFF)) And &H7FFFFF
    End If
End Function

Private Function NeadAddrToPhys(ByVal addr As Long) As Long
    NeadAddrToPhys = VirtToPhys(addr) And &H7FFFFF
End Function

' --- 헬퍼: RDRAM 16비트 부호 읽기/쓰기 ---
Private Function ReadDramS16(ByVal phys As Long) As Long
    Dim u As Long
    If phys < 0 Or phys + 1 >= RDRAM_ALLOC_SIZE Then Exit Function
    u = (CLng(g_RDRAM(phys)) * 256&) Or CLng(g_RDRAM(phys + 1))
    If u >= 32768 Then ReadDramS16 = u - 65536 Else ReadDramS16 = u
End Function

Private Sub WriteDramS16(ByVal phys As Long, ByVal val As Long)
    If phys < 0 Or phys + 1 >= RDRAM_ALLOC_SIZE Then Exit Sub
    g_RDRAM(phys) = (val And &HFF00&) \ 256&
    g_RDRAM(phys + 1) = val And &HFF&
End Sub

Private Function ClampLong(ByVal d As Double) As Long
    If d > 2147483647# Then
        ClampLong = &H7FFFFFFF
    ElseIf d < -2147483648# Then
        ClampLong = &H80000000
    Else
        ClampLong = CLng(d)
    End If
End Function

' =============================================================================
' 오디오 커맨드 리스트 메인 디스패처 (ABI1 / ABI2 자동 분기)
' =============================================================================
Public Sub AudioHLE_ProcessList(ByVal dataPtr As Long, ByVal dataSize As Long)
    Dim pc As Long, numCmds As Long, i As Long
    Dim w0 As Long, w1 As Long, cmd As Long

    pc = VirtToPhys(dataPtr)
    numCmds = dataSize \ 8
    If numCmds <= 0 Or numCmds > 16384 Then Exit Sub

    If g_AudABI = AUD_ABI_2 Then
        ' --- ABI2 / Nead (젤다의 전설: 시간의 오카리나) ---
        For i = 0 To numCmds - 1
            If pc < 0 Or pc + 7 >= RDRAM_ALLOC_SIZE Then Exit For
            w0 = ReadBE32Arr(g_RDRAM, pc)
            w1 = ReadBE32Arr(g_RDRAM, pc + 4)
            pc = pc + 8

            If w0 < 0 Then
                cmd = ((w0 And &H7FFFFFFF) \ &H1000000) Or &H80&
            Else
                cmd = w0 \ &H1000000
            End If

            Select Case cmd
                Case &H0&:  ' A_SPNOOP
                Case &H1&:  Cmd_ADPCM w0, w1, True
                Case &H2&:  Cmd_ClearBuff w0, w1
                Case &H4&:  Cmd_AddMixer_ABI2 w0, w1
                Case &H5&:  Cmd_Resample w0, w1, True
                Case &H6&:  Cmd_ResampleZOH_ABI2 w0, w1
                Case &H7&:  Cmd_Filter_ABI2 w0, w1
                Case &H8&:  Cmd_SetBuff_ABI2 w0, w1
                Case &H9&:  Cmd_Duplicate_ABI2 w0, w1
                Case &HA&:  Cmd_DmemMove w0, w1
                Case &HB&:  Cmd_LoadADPCM w0, w1, True
                Case &HC&:  Cmd_Mixer_ABI2 w0, w1
                Case &HD&:  Cmd_Interleave_ABI2 w0, w1
                Case &HE&:  Cmd_HiLoGain_ABI2 w0, w1
                Case &HF&:  m_LoopVal = NeadAddrToPhys(w1)
                Case &H11&: Cmd_Interl_ABI2 w0, w1
                Case &H12&: Cmd_EnvSetup1_ABI2 w0, w1
                Case &H13&: Cmd_EnvMixer_ABI2 w0, w1
                Case &H14&: Cmd_LoadBuff_ABI2 w0, w1
                Case &H15&: Cmd_SaveBuff_ABI2 w0, w1
                Case &H16&: Cmd_EnvSetup2_ABI2 w1
                Case &H17&: Cmd_S8Dec_ABI2 w0, w1
            End Select
        Next i
    Else
        ' --- ABI1 (슈퍼마리오 64) ---
        For i = 0 To numCmds - 1
            If pc < 0 Or pc + 7 >= RDRAM_ALLOC_SIZE Then Exit For
            w0 = ReadBE32Arr(g_RDRAM, pc)
            w1 = ReadBE32Arr(g_RDRAM, pc + 4)
            pc = pc + 8

            If w0 < 0 Then
                cmd = ((w0 And &H7FFFFFFF) \ &H1000000) Or &H80&
            Else
                cmd = w0 \ &H1000000
            End If

            Select Case cmd
                Case &H0&: ' A_SPNOOP
                Case &H1&: Cmd_ADPCM w0, w1, False
                Case &H2&: Cmd_ClearBuff w0, w1
                Case &H3&: Cmd_EnvMixer_ABI1 w0, w1
                Case &H4&: Cmd_LoadBuff_ABI1 w1
                Case &H5&: Cmd_Resample w0, w1, False
                Case &H6&: Cmd_SaveBuff_ABI1 w1
                Case &H7&: Cmd_Segment w1
                Case &H8&: Cmd_SetBuff_ABI1 w0, w1
                Case &H9&: Cmd_SetVol_ABI1 w0, w1
                Case &HA&: Cmd_DmemMove w0, w1
                Case &HB&: Cmd_LoadADPCM w0, w1, False
                Case &HC&: Cmd_Mixer_ABI1 w0, w1
                Case &HD&: Cmd_Interleave_ABI1 w1
                Case &HE&: Cmd_Polef_ABI1 w0, w1
                Case &HF&: m_LoopVal = AudSegToPhys(w1)
            End Select
        Next i
    End If
End Sub

' =============================================================================
' 공통 버퍼 / 메모리 전송 커맨드 (CopyMemory 고속화)
' =============================================================================
Private Sub Cmd_Segment(ByVal w1 As Long)
    m_AudSeg(SRL32(w1, 24) And &HF&) = w1 And &HFFFFFF
End Sub

Private Sub Cmd_SetBuff_ABI1(ByVal w0 As Long, ByVal w1 As Long)
    Dim flags As Long
    flags = (w0 And &HFF0000) \ &H10000
    If (flags And A_AUX) <> 0 Then
        m_AuxA = w0 And &HFFFF&
        m_AuxC = SRL32(w1, 16) And &HFFFF&
        m_AuxE = w1 And &HFFFF&
    Else
        m_InBuf = w0 And &HFFFF&
        m_OutBuf = SRL32(w1, 16) And &HFFFF&
        m_Count = w1 And &HFFFF&
    End If
End Sub

Private Sub Cmd_SetBuff_ABI2(ByVal w0 As Long, ByVal w1 As Long)
    m_InBuf = w0 And &HFFFF&
    m_OutBuf = SRL32(w1, 16) And &HFFFF&
    m_Count = w1 And &HFFFF&
End Sub

Private Sub Cmd_ClearBuff(ByVal w0 As Long, ByVal w1 As Long)
    Dim dmem As Long, cnt As Long, i As Long
    dmem = w0 And &H1FFF&
    cnt = w1 And &HFFFF&
    If cnt <= 0 Then Exit Sub
    If cnt > 8192& Then cnt = 8192&

    For i = 0 To cnt - 1
        m_AudBuf((dmem + i) And &H1FFF&) = 0
    Next i
End Sub

Private Sub LoadDmemFromDram(ByVal dmem As Long, ByVal src As Long, ByVal cnt As Long)
    Dim i As Long, cLen As Long
    If cnt <= 0 Then Exit Sub
    If cnt > 8192& Then cnt = 8192&
    dmem = dmem And &H1FFF&

    If dmem + cnt <= 8192& And src >= 0 And src + cnt <= RDRAM_ALLOC_SIZE Then
        CopyMemory m_AudBuf(dmem), g_RDRAM(src), cnt
    Else
        cLen = cnt
        For i = 0 To cLen - 1
            If src + i >= 0 And src + i < RDRAM_ALLOC_SIZE Then
                m_AudBuf((dmem + i) And &H1FFF&) = g_RDRAM(src + i)
            Else
                m_AudBuf((dmem + i) And &H1FFF&) = 0
            End If
        Next i
    End If
End Sub

Private Sub SaveDmemToDram(ByVal dmem As Long, ByVal dst As Long, ByVal cnt As Long)
    Dim i As Long
    If cnt <= 0 Then Exit Sub
    If cnt > 8192& Then cnt = 8192&
    dmem = dmem And &H1FFF&

    If dmem + cnt <= 8192& And dst >= 0 And dst + cnt <= RDRAM_ALLOC_SIZE Then
        CopyMemory g_RDRAM(dst), m_AudBuf(dmem), cnt
    Else
        For i = 0 To cnt - 1
            If dst + i >= 0 And dst + i < RDRAM_ALLOC_SIZE Then
                g_RDRAM(dst + i) = m_AudBuf((dmem + i) And &H1FFF&)
            End If
        Next i
    End If
End Sub

Private Sub Cmd_LoadBuff_ABI1(ByVal w1 As Long)
    LoadDmemFromDram m_InBuf, AudSegToPhys(w1), m_Count
End Sub

Private Sub Cmd_SaveBuff_ABI1(ByVal w1 As Long)
    SaveDmemToDram m_OutBuf, AudSegToPhys(w1), m_Count
End Sub

Private Sub Cmd_LoadBuff_ABI2(ByVal w0 As Long, ByVal w1 As Long)
    Dim cnt As Long, dmem As Long
    cnt = (w0 And &HFFF000) \ &H1000&
    dmem = w0 And &HFFF&
    LoadDmemFromDram dmem, NeadAddrToPhys(w1), cnt
End Sub

Private Sub Cmd_SaveBuff_ABI2(ByVal w0 As Long, ByVal w1 As Long)
    Dim cnt As Long, dmem As Long
    cnt = (w0 And &HFFF000) \ &H1000&
    dmem = w0 And &HFFF&
    SaveDmemToDram dmem, NeadAddrToPhys(w1), cnt
End Sub

Private Sub Cmd_DmemMove(ByVal w0 As Long, ByVal w1 As Long)
    Dim src As Long, dst As Long, cnt As Long, i As Long
    src = w0 And &H1FFF&
    dst = SRL32(w1, 16) And &H1FFF&
    cnt = w1 And &HFFFF&
    If cnt <= 0 Then Exit Sub
    If cnt > 8192& Then cnt = 8192&

    If src + cnt <= 8192& And dst + cnt <= 8192& Then
        CopyMemory m_MoveTmp(0), m_AudBuf(src), cnt
        CopyMemory m_AudBuf(dst), m_MoveTmp(0), cnt
    Else
        For i = 0 To cnt - 1
            m_MoveTmp(i) = m_AudBuf((src + i) And &H1FFF&)
        Next i
        For i = 0 To cnt - 1
            m_AudBuf((dst + i) And &H1FFF&) = m_MoveTmp(i)
        Next i
    End If
End Sub

Private Sub Cmd_LoadADPCM(ByVal w0 As Long, ByVal w1 As Long, ByVal isABI2 As Boolean)
    Dim numEntries As Long, src As Long, i As Long
    numEntries = (w0 And &HFFFF&) \ 2
    If numEntries > 256 Then numEntries = 256
    If isABI2 Then src = NeadAddrToPhys(w1) Else src = AudSegToPhys(w1)

    For i = 0 To numEntries - 1
        m_ADPCMTable(i) = ReadDramS16(src + i * 2)
    Next i
End Sub

' =============================================================================
' 공통 고품질 VADPCM (4비트 + ABI2 2비트) & 4탭 큐빅 리샘플러
' =============================================================================
Private Sub Cmd_ADPCM(ByVal w0 As Long, ByVal w1 As Long, ByVal isABI2 As Boolean)
    Dim flags As Long, stateAddr As Long
    Dim numBlocks As Long, blk As Long, blkBytes As Long, totalInBytes As Long
    Dim outSamp(0 To 15) As Long
    Dim inSamp(0 To 15) As Long
    Dim i As Long, j As Long, subIdx As Long, k As Long
    Dim inPos As Long, outPtr As Long
    Dim code As Long, shift As Long, scale1 As Long, predIdx As Long, bookBase As Long
    Dim b As Long, hiN As Long, loN As Long, v2 As Long
    Dim l1 As Long, l2 As Long, val As Long
    Dim acc As Double
    Dim is2Bit As Boolean

    If m_Count <= 0 Then Exit Sub
    flags = (w0 And &HFF0000) \ &H10000
    If isABI2 Then stateAddr = NeadAddrToPhys(w1) Else stateAddr = AudSegToPhys(w1)

    is2Bit = isABI2 And ((flags And A_ADPCM_2BIT) <> 0)
    numBlocks = (m_Count + 31&) \ 32&
    If numBlocks <= 0 Then Exit Sub
    If is2Bit Then blkBytes = 5& Else blkBytes = 9&
    totalInBytes = numBlocks * blkBytes
    If totalInBytes > 4096& Then Exit Sub

    ' inBuf/outBuf 중첩 방지 선복사
    For i = 0 To totalInBytes - 1
        m_AdpcmIn(i) = m_AudBuf((m_InBuf + i) And &H1FFF&)
    Next i

    If (flags And A_INIT) <> 0 Then
        For i = 0 To 15: outSamp(i) = 0: Next i
    ElseIf (flags And A_LOOP) <> 0 Then
        For i = 0 To 15: outSamp(i) = ReadDramS16(m_LoopVal + i * 2): Next i
    Else
        For i = 0 To 15: outSamp(i) = ReadDramS16(stateAddr + i * 2): Next i
    End If

    inPos = 0
    outPtr = m_OutBuf And &H1FFE&

    For blk = 0 To numBlocks - 1
        code = m_AdpcmIn(inPos)
        inPos = inPos + 1

        shift = (code \ 16&) And &HF&
        If shift > 12 Then shift = 12
        scale1 = g_Pow2(shift)
        predIdx = code And &HF&
        bookBase = (predIdx * 16&) And &HF0&

        If is2Bit Then
            ' 2비트 VADPCM (4바이트 -> 16잔차)
            For k = 0 To 3
                b = m_AdpcmIn(inPos)
                inPos = inPos + 1
                v2 = (b \ 64&) And 3&: If v2 >= 2 Then v2 = v2 - 4
                inSamp(k * 4) = v2 * 4& * scale1
                v2 = (b \ 16&) And 3&: If v2 >= 2 Then v2 = v2 - 4
                inSamp(k * 4 + 1) = v2 * 4& * scale1
                v2 = (b \ 4&) And 3&: If v2 >= 2 Then v2 = v2 - 4
                inSamp(k * 4 + 2) = v2 * 4& * scale1
                v2 = b And 3&: If v2 >= 2 Then v2 = v2 - 4
                inSamp(k * 4 + 3) = v2 * 4& * scale1
            Next k
        Else
            ' 표준 4비트 VADPCM (8바이트 -> 16잔차)
            For k = 0 To 7
                b = m_AdpcmIn(inPos)
                inPos = inPos + 1
                hiN = (b \ 16&) And &HF&: If hiN >= 8 Then hiN = hiN - 16
                loN = b And &HF&: If loN >= 8 Then loN = loN - 16
                inSamp(k * 2) = hiN * scale1
                inSamp(k * 2 + 1) = loN * scale1
            Next k
        End If

        For subIdx = 0 To 1
            If subIdx = 0 Then
                l1 = outSamp(14): l2 = outSamp(15)
            Else
                l1 = outSamp(6): l2 = outSamp(7)
            End If

            For i = 0 To 7
                acc = CDbl(l1) * CDbl(m_ADPCMTable(bookBase + i)) + _
                      CDbl(l2) * CDbl(m_ADPCMTable(bookBase + 8 + i)) + _
                      CDbl(inSamp(subIdx * 8 + i)) * 2048#

                For j = 0 To i - 1
                    acc = acc + CDbl(inSamp(subIdx * 8 + j)) * CDbl(m_ADPCMTable(bookBase + 8 + (i - 1 - j)))
                Next j

                acc = Int(acc / 2048#)
                If acc > 32767# Then
                    val = 32767&
                ElseIf acc < -32768# Then
                    val = -32768
                Else
                    val = CLng(acc)
                End If
                outSamp(subIdx * 8 + i) = val
            Next i
        Next subIdx

        ' 인라인 Big-Endian 16비트 기록
        For i = 0 To 15
            val = outSamp(i)
            m_AudBuf(outPtr) = (val And &HFF00&) \ 256&
            m_AudBuf(outPtr + 1) = val And &HFF&
            outPtr = (outPtr + 2) And &H1FFE&
        Next i
    Next blk

    For i = 0 To 15
        WriteDramS16 stateAddr + i * 2, outSamp(i)
    Next i
End Sub

' --- 4탭 큐빅 폴리페이즈 리샘플러 (ABI1 & ABI2 공용) ---
Private Sub Cmd_Resample(ByVal w0 As Long, ByVal w1 As Long, ByVal isABI2 As Boolean)
    Dim flags As Long, pitch As Long, stateAddr As Long
    Dim numOut As Long, maxSrc As Long
    Dim accum As Double, pitchDbl As Double
    Dim i As Long, idx As Long, finalIdx As Long, outPtr As Long, off As Long
    Dim u16 As Long, phase As Long, lutOff As Long, acc As Long
    Dim fracVal As Long

    numOut = m_Count \ 2
    If numOut <= 0 Then Exit Sub

    flags = (w0 And &HFF0000) \ &H10000
    pitch = (w0 And &HFFFF&) * 2&
    If isABI2 Then stateAddr = NeadAddrToPhys(w1) Else stateAddr = AudSegToPhys(w1)

    If (flags And A_INIT) <> 0 Then
        accum = 0#
    Else
        accum = CDbl(ReadBE16Arr(g_RDRAM, stateAddr + 8))
    End If

    pitchDbl = CDbl(pitch)
    maxSrc = CLng(Int((accum + CDbl(numOut) * pitchDbl) / 65536#)) + 8
    If maxSrc < 8 Then maxSrc = 8
    If maxSrc > 4090 Then maxSrc = 4090

    ' 이전 4샘플 + 입력 샘플 선복사 (inBuf/outBuf 중첩 안전)
    If (flags And A_INIT) <> 0 Then
        m_ResampIn(0) = 0: m_ResampIn(1) = 0: m_ResampIn(2) = 0: m_ResampIn(3) = 0
    Else
        For i = 0 To 3
            m_ResampIn(i) = ReadDramS16(stateAddr + i * 2)
        Next i
    End If

    off = m_InBuf And &H1FFE&
    For i = 0 To maxSrc - 1
        u16 = (CLng(m_AudBuf(off)) * 256&) Or CLng(m_AudBuf(off + 1))
        If u16 >= 32768 Then m_ResampIn(4 + i) = u16 - 65536 Else m_ResampIn(4 + i) = u16
        off = (off + 2) And &H1FFE&
    Next i

    ' 4탭 폴리페이즈 보간 (순수 Long 정수 연산)
    outPtr = m_OutBuf And &H1FFE&
    For i = 0 To numOut - 1
        idx = CLng(Int(accum / 65536#))
        fracVal = CLng(accum - CDbl(idx) * 65536#)
        phase = (fracVal \ 1024&) And 63&
        lutOff = phase * 4&

        acc = m_ResampIn(idx) * m_ResampleLUT(lutOff) + _
              m_ResampIn(idx + 1) * m_ResampleLUT(lutOff + 1) + _
              m_ResampIn(idx + 2) * m_ResampleLUT(lutOff + 2) + _
              m_ResampIn(idx + 3) * m_ResampleLUT(lutOff + 3)
        acc = acc \ 32768
        If acc > 32767& Then
            acc = 32767&
        ElseIf acc < -32768 Then
            acc = -32768
        End If

        m_AudBuf(outPtr) = (acc And &HFF00&) \ 256&
        m_AudBuf(outPtr + 1) = acc And &HFF&
        outPtr = (outPtr + 2) And &H1FFE&
        accum = accum + pitchDbl
    Next i

    finalIdx = CLng(Int(accum / 65536#))
    If finalIdx < 0 Then finalIdx = 0
    If finalIdx > maxSrc Then finalIdx = maxSrc

    For i = 0 To 3
        WriteDramS16 stateAddr + i * 2, m_ResampIn(finalIdx + i)
    Next i
    WriteBE16Arr g_RDRAM, stateAddr + 8, CLng(accum - CDbl(finalIdx) * 65536#) And &HFFFF&
End Sub

' =============================================================================
' ABI1 전용 커맨드 (슈퍼마리오 64: 보이스 독립 상태 + 고속 인라인)
' =============================================================================
Private Sub Cmd_SetVol_ABI1(ByVal w0 As Long, ByVal w1 As Long)
    Dim flags As Long, lr As Long
    flags = (w0 And &HFF0000) \ &H10000

    If (flags And A_AUX) <> 0 Then
        m_Dry = SignExt16(w0 And &HFFFF&)
        m_Wet = SignExt16(w1 And &HFFFF&)
        m_VolDirtyMask = m_VolDirtyMask Or 4&
    Else
        If (flags And A_LEFT) <> 0 Then lr = 0& Else lr = 1&
        If (flags And A_VOL) <> 0 Then
            m_Vol(lr) = SignExt16(w0 And &HFFFF&)
        Else
            m_Target(lr) = SignExt16(w0 And &HFFFF&)
            m_Rate(lr) = w1
            If lr = 0& Then m_VolDirtyMask = m_VolDirtyMask Or 1& Else m_VolDirtyMask = m_VolDirtyMask Or 2&
        End If
    End If
End Sub

Private Sub Cmd_EnvMixer_ABI1(ByVal w0 As Long, ByVal w1 As Long)
    Dim flags As Long, stateAddr As Long
    Dim useAux As Boolean
    Dim numSamp As Long, i As Long
    Dim curVolL As Double, curVolR As Double
    Dim tgtL As Double, tgtR As Double
    Dim rateL As Long, rateR As Long
    Dim facL As Double, facR As Double
    Dim dryInt As Long, wetInt As Long
    Dim dryDbl As Double, wetDbl As Double
    Dim inS As Double, vL As Double, vR As Double
    Dim inOff As Long, dlOff As Long, drOff As Long, wlOff As Long, wrOff As Long
    Dim u16 As Long, curS As Long, outS As Long

    numSamp = m_Count \ 2
    If numSamp <= 0 Then Exit Sub

    flags = (w0 And &HFF0000) \ &H10000
    useAux = ((flags And A_AUX) <> 0)
    stateAddr = AudSegToPhys(w1)

    If (flags And A_INIT) <> 0 Then
        curVolL = CDbl(m_Vol(0))
        curVolR = CDbl(m_Vol(1))
        tgtL = CDbl(m_Target(0))
        tgtR = CDbl(m_Target(1))
        rateL = m_Rate(0)
        rateR = m_Rate(1)
        dryInt = m_Dry
        wetInt = m_Wet
    Else
        ' 보이스별 저장 상태에서 복원 후, 직전 A_SETVOL로 갱신된 항목만 선택 덮어쓰기
        curVolL = CDbl(ReadBE32Arr(g_RDRAM, stateAddr)) / 65536#
        curVolR = CDbl(ReadBE32Arr(g_RDRAM, stateAddr + 4)) / 65536#

        If (m_VolDirtyMask And 1&) <> 0 Then
            tgtL = CDbl(m_Target(0)): rateL = m_Rate(0)
        Else
            tgtL = CDbl(ReadBE32Arr(g_RDRAM, stateAddr + 8))
            rateL = ReadBE32Arr(g_RDRAM, stateAddr + 16)
        End If

        If (m_VolDirtyMask And 2&) <> 0 Then
            tgtR = CDbl(m_Target(1)): rateR = m_Rate(1)
        Else
            tgtR = CDbl(ReadBE32Arr(g_RDRAM, stateAddr + 12))
            rateR = ReadBE32Arr(g_RDRAM, stateAddr + 20)
        End If

        If (m_VolDirtyMask And 4&) <> 0 Then
            dryInt = m_Dry: wetInt = m_Wet
        Else
            dryInt = ReadBE32Arr(g_RDRAM, stateAddr + 24)
            wetInt = ReadBE32Arr(g_RDRAM, stateAddr + 28)
        End If
    End If

    m_VolDirtyMask = 0&
    dryDbl = CDbl(dryInt) / 32768#
    wetDbl = CDbl(wetInt) / 32768#
    facL = U32ToDbl(rateL) / 65536#
    facR = U32ToDbl(rateR) / 65536#

    inOff = m_InBuf And &H1FFE&
    dlOff = m_OutBuf And &H1FFE&
    drOff = m_AuxA And &H1FFE&
    wlOff = m_AuxC And &H1FFE&
    wrOff = m_AuxE And &H1FFE&

    For i = 0 To numSamp - 1
        u16 = (CLng(m_AudBuf(inOff)) * 256&) Or CLng(m_AudBuf(inOff + 1))
        If u16 >= 32768 Then inS = CDbl(u16 - 65536) Else inS = CDbl(u16)

        vL = (inS * curVolL) / 32768#
        vR = (inS * curVolR) / 32768#

        ' Dry Left
        u16 = (CLng(m_AudBuf(dlOff)) * 256&) Or CLng(m_AudBuf(dlOff + 1))
        If u16 >= 32768 Then curS = u16 - 65536 Else curS = u16
        outS = curS + CLng(vL * dryDbl)
        If outS > 32767& Then outS = 32767& Else If outS < -32768 Then outS = -32768
        m_AudBuf(dlOff) = (outS And &HFF00&) \ 256&: m_AudBuf(dlOff + 1) = outS And &HFF&

        ' Dry Right
        u16 = (CLng(m_AudBuf(drOff)) * 256&) Or CLng(m_AudBuf(drOff + 1))
        If u16 >= 32768 Then curS = u16 - 65536 Else curS = u16
        outS = curS + CLng(vR * dryDbl)
        If outS > 32767& Then outS = 32767& Else If outS < -32768 Then outS = -32768
        m_AudBuf(drOff) = (outS And &HFF00&) \ 256&: m_AudBuf(drOff + 1) = outS And &HFF&

        If useAux Then
            ' Wet Left
            u16 = (CLng(m_AudBuf(wlOff)) * 256&) Or CLng(m_AudBuf(wlOff + 1))
            If u16 >= 32768 Then curS = u16 - 65536 Else curS = u16
            outS = curS + CLng(vL * wetDbl)
            If outS > 32767& Then outS = 32767& Else If outS < -32768 Then outS = -32768
            m_AudBuf(wlOff) = (outS And &HFF00&) \ 256&: m_AudBuf(wlOff + 1) = outS And &HFF&

            ' Wet Right
            u16 = (CLng(m_AudBuf(wrOff)) * 256&) Or CLng(m_AudBuf(wrOff + 1))
            If u16 >= 32768 Then curS = u16 - 65536 Else curS = u16
            outS = curS + CLng(vR * wetDbl)
            If outS > 32767& Then outS = 32767& Else If outS < -32768 Then outS = -32768
            m_AudBuf(wrOff) = (outS And &HFF00&) \ 256&: m_AudBuf(wrOff + 1) = outS And &HFF&
            wlOff = (wlOff + 2) And &H1FFE&
            wrOff = (wrOff + 2) And &H1FFE&
        End If

        inOff = (inOff + 2) And &H1FFE&
        dlOff = (dlOff + 2) And &H1FFE&
        drOff = (drOff + 2) And &H1FFE&

        If (i And 7&) = 7& Then
            curVolL = StepExpVol(curVolL, tgtL, facL)
            curVolR = StepExpVol(curVolR, tgtR, facR)
        End If
    Next i

    If stateAddr >= 0 And stateAddr + 31 < RDRAM_ALLOC_SIZE Then
        WriteBE32Arr g_RDRAM, stateAddr, ClampLong(curVolL * 65536#)
        WriteBE32Arr g_RDRAM, stateAddr + 4, ClampLong(curVolR * 65536#)
        WriteBE32Arr g_RDRAM, stateAddr + 8, CLng(tgtL)
        WriteBE32Arr g_RDRAM, stateAddr + 12, CLng(tgtR)
        WriteBE32Arr g_RDRAM, stateAddr + 16, rateL
        WriteBE32Arr g_RDRAM, stateAddr + 20, rateR
        WriteBE32Arr g_RDRAM, stateAddr + 24, dryInt
        WriteBE32Arr g_RDRAM, stateAddr + 28, wetInt
    End If
End Sub

Private Function StepExpVol(ByVal curV As Double, ByVal tgtV As Double, ByVal factor As Double) As Double
    If factor <= 0# Then
        StepExpVol = tgtV
        Exit Function
    End If
    If factor > 1# Then
        If curV < 1# And tgtV > 0# Then curV = 1#
        curV = curV * factor
        If curV > tgtV Then curV = tgtV
    ElseIf factor < 1# Then
        curV = curV * factor
        If curV < tgtV Then curV = tgtV
    End If
    If curV > 32767# Then curV = 32767#
    If curV < -32768# Then curV = -32768#
    StepExpVol = curV
End Function

Private Sub MixBuffersCore(ByVal inOff As Long, ByVal outOff As Long, ByVal numSamp As Long, ByVal gainInt As Long)
    Dim i As Long, u16 As Long, sIn As Long, sOut As Long, acc As Long
    inOff = inOff And &H1FFE&
    outOff = outOff And &H1FFE&

    For i = 0 To numSamp - 1
        u16 = (CLng(m_AudBuf(inOff)) * 256&) Or CLng(m_AudBuf(inOff + 1))
        If u16 >= 32768 Then sIn = u16 - 65536 Else sIn = u16
        u16 = (CLng(m_AudBuf(outOff)) * 256&) Or CLng(m_AudBuf(outOff + 1))
        If u16 >= 32768 Then sOut = u16 - 65536 Else sOut = u16

        acc = sOut + ((sIn * gainInt) \ 32768)
        If acc > 32767& Then acc = 32767& Else If acc < -32768 Then acc = -32768

        m_AudBuf(outOff) = (acc And &HFF00&) \ 256&
        m_AudBuf(outOff + 1) = acc And &HFF&
        inOff = (inOff + 2) And &H1FFE&
        outOff = (outOff + 2) And &H1FFE&
    Next i
End Sub

Private Sub Cmd_Mixer_ABI1(ByVal w0 As Long, ByVal w1 As Long)
    Dim numSamp As Long
    numSamp = m_Count \ 2
    If numSamp <= 0 Then Exit Sub
    MixBuffersCore SRL32(w1, 16) And &HFFFF&, w1 And &HFFFF&, numSamp, SignExt16(w0 And &HFFFF&)
End Sub

Private Sub InterleaveCore(ByVal outOff As Long, ByVal leftOff As Long, ByVal rightOff As Long, ByVal numFrames As Long)
    Dim i As Long, u16 As Long, lOff As Long, rOff As Long, oPtr As Long, val As Long
    If numFrames <= 0 Then Exit Sub
    If numFrames > 2048& Then numFrames = 2048&

    lOff = leftOff And &H1FFE&
    rOff = rightOff And &H1FFE&
    For i = 0 To numFrames - 1
        u16 = (CLng(m_AudBuf(lOff)) * 256&) Or CLng(m_AudBuf(lOff + 1))
        If u16 >= 32768 Then m_IntL(i) = u16 - 65536 Else m_IntL(i) = u16
        u16 = (CLng(m_AudBuf(rOff)) * 256&) Or CLng(m_AudBuf(rOff + 1))
        If u16 >= 32768 Then m_IntR(i) = u16 - 65536 Else m_IntR(i) = u16
        lOff = (lOff + 2) And &H1FFE&
        rOff = (rOff + 2) And &H1FFE&
    Next i

    oPtr = outOff And &H1FFE&
    For i = 0 To numFrames - 1
        val = m_IntL(i)
        m_AudBuf(oPtr) = (val And &HFF00&) \ 256&
        m_AudBuf(oPtr + 1) = val And &HFF&
        val = m_IntR(i)
        m_AudBuf((oPtr + 2) And &H1FFE&) = (val And &HFF00&) \ 256&
        m_AudBuf((oPtr + 3) And &H1FFF&) = val And &HFF&
        oPtr = (oPtr + 4) And &H1FFE&
    Next i
End Sub

Private Sub Cmd_Interleave_ABI1(ByVal w1 As Long)
    InterleaveCore m_OutBuf, SRL32(w1, 16) And &HFFFF&, w1 And &HFFFF&, m_Count \ 2
End Sub

Private Sub Cmd_Polef_ABI1(ByVal w0 As Long, ByVal w1 As Long)
    Dim flags As Long, gain As Double, invGain As Double, stateAddr As Long
    Dim numSamp As Long, i As Long, prev As Double, cur As Double
    Dim inOff As Long, outOff As Long, u16 As Long, outS As Long

    numSamp = m_Count \ 2
    If numSamp <= 0 Then Exit Sub

    flags = (w0 And &HFF0000) \ &H10000
    gain = CDbl(SignExt16(w0 And &HFFFF&)) / 32768#
    invGain = 1# - Abs(gain)
    stateAddr = AudSegToPhys(w1)

    If (flags And A_INIT) <> 0 Then prev = 0# Else prev = CDbl(ReadDramS16(stateAddr + 14))

    inOff = m_InBuf And &H1FFE&
    outOff = m_OutBuf And &H1FFE&
    For i = 0 To numSamp - 1
        u16 = (CLng(m_AudBuf(inOff)) * 256&) Or CLng(m_AudBuf(inOff + 1))
        If u16 >= 32768 Then cur = CDbl(u16 - 65536) Else cur = CDbl(u16)
        prev = cur * invGain + prev * gain
        If prev > 32767# Then
            outS = 32767&: prev = 32767#
        ElseIf prev < -32768# Then
            outS = -32768: prev = -32768#
        Else
            outS = CLng(prev)
        End If
        m_AudBuf(outOff) = (outS And &HFF00&) \ 256&
        m_AudBuf(outOff + 1) = outS And &HFF&
        inOff = (inOff + 2) And &H1FFE&
        outOff = (outOff + 2) And &H1FFE&
    Next i
    WriteDramS16 stateAddr + 14, CLng(prev)
End Sub

' =============================================================================
' ABI2 / Nead 전용 커맨드 (젤다의 전설: 시간의 오카리나)
' =============================================================================

' --- 0x04: A_ADDMIXER ---
Private Sub Cmd_AddMixer_ABI2(ByVal w0 As Long, ByVal w1 As Long)
    Dim numSamp As Long, inOff As Long, outOff As Long
    Dim i As Long, u16 As Long, sIn As Long, sOut As Long, acc As Long

    numSamp = ((w0 And &HFF0000) \ &H1000&) \ 2&
    If numSamp <= 0 Then Exit Sub

    inOff = SRL32(w1, 16) And &H1FFE&
    outOff = w1 And &H1FFE&

    For i = 0 To numSamp - 1
        u16 = (CLng(m_AudBuf(inOff)) * 256&) Or CLng(m_AudBuf(inOff + 1))
        If u16 >= 32768 Then sIn = u16 - 65536 Else sIn = u16
        u16 = (CLng(m_AudBuf(outOff)) * 256&) Or CLng(m_AudBuf(outOff + 1))
        If u16 >= 32768 Then sOut = u16 - 65536 Else sOut = u16

        acc = sOut + sIn
        If acc > 32767& Then acc = 32767& Else If acc < -32768 Then acc = -32768
        m_AudBuf(outOff) = (acc And &HFF00&) \ 256&
        m_AudBuf(outOff + 1) = acc And &HFF&

        inOff = (inOff + 2) And &H1FFE&
        outOff = (outOff + 2) And &H1FFE&
    Next i
End Sub

' --- 0x06: A_RESAMPLE_ZOH (Zero-Order Hold 리샘플러) ---
Private Sub Cmd_ResampleZOH_ABI2(ByVal w0 As Long, ByVal w1 As Long)
    Dim pitch As Long, pitchAccu As Long, numOut As Long
    Dim accum As Double, pitchDbl As Double
    Dim i As Long, idx As Long, maxSrc As Long, off As Long, outPtr As Long, u16 As Long, val As Long

    numOut = m_Count \ 2
    If numOut <= 0 Then Exit Sub

    pitch = (w0 And &HFFFF&) * 2&
    pitchAccu = SRL32(w1, 16) And &HFFFF&
    accum = CDbl(pitchAccu)
    pitchDbl = CDbl(pitch)

    maxSrc = CLng(Int((accum + CDbl(numOut) * pitchDbl) / 65536#)) + 4
    If maxSrc < 4 Then maxSrc = 4
    If maxSrc > 4090 Then maxSrc = 4090

    off = m_InBuf And &H1FFE&
    For i = 0 To maxSrc - 1
        u16 = (CLng(m_AudBuf(off)) * 256&) Or CLng(m_AudBuf(off + 1))
        If u16 >= 32768 Then m_ResampIn(i) = u16 - 65536 Else m_ResampIn(i) = u16
        off = (off + 2) And &H1FFE&
    Next i

    outPtr = m_OutBuf And &H1FFE&
    For i = 0 To numOut - 1
        idx = CLng(Int(accum / 65536#))
        If idx < 0 Then idx = 0
        If idx >= maxSrc Then idx = maxSrc - 1
        val = m_ResampIn(idx)
        m_AudBuf(outPtr) = (val And &HFF00&) \ 256&
        m_AudBuf(outPtr + 1) = val And &HFF&
        outPtr = (outPtr + 2) And &H1FFE&
        accum = accum + pitchDbl
    Next i
End Sub

' --- 0x07: A_FILTER (8탭 FIR 로우패스 필터) ---
Private Sub Cmd_Filter_ABI2(ByVal w0 As Long, ByVal w1 As Long)
    Dim flags As Long, addr As Long, dmem As Long
    Dim i As Long, k As Long, numSamp As Long, off As Long, u16 As Long, acc As Long
    Dim nonZero As Boolean

    flags = (w0 And &HFF0000) \ &H10000
    addr = NeadAddrToPhys(w1)

    If flags = 2& Then
        m_FilterCount = w0 And &HFFFF&
        nonZero = False
        For i = 0 To 7
            m_FilterLUT(i) = ReadDramS16(addr + i * 2)
            If m_FilterLUT(i) <> 0 Then nonZero = True
        Next i
        m_FilterReady = nonZero
        Exit Sub
    End If

    If Not m_FilterReady Then Exit Sub
    numSamp = m_FilterCount \ 2
    If numSamp <= 0 Then Exit Sub
    If numSamp > 4080 Then numSamp = 4080
    dmem = w0 And &H1FFE&

    If (flags And A_INIT) <> 0 Then
        For i = 0 To 7: m_ResampIn(i) = 0: Next i
    Else
        For i = 0 To 7: m_ResampIn(i) = ReadDramS16(addr + i * 2): Next i
    End If

    off = dmem
    For i = 0 To numSamp - 1
        u16 = (CLng(m_AudBuf(off)) * 256&) Or CLng(m_AudBuf(off + 1))
        If u16 >= 32768 Then m_ResampIn(8 + i) = u16 - 65536 Else m_ResampIn(8 + i) = u16
        off = (off + 2) And &H1FFE&
    Next i

    'off = dmem
    'For i = 0 To numSamp - 1
    '    acc = 0&
    '    For k = 0 To 7
    '        acc = acc + m_ResampIn(8 + i - k) * m_FilterLUT(k)
    '    Next k
    '    acc = acc \ 32768
    '    If acc > 32767& Then acc = 32767& Else If acc < -32768 Then acc = -32768
    '    m_AudBuf(off) = (acc And &HFF00&) \ 256&
    '    m_AudBuf(off + 1) = acc And &HFF&
    '    off = (off + 2) And &H1FFE&
    'Next i

     Dim accD As Double
    off = dmem
    For i = 0 To numSamp - 1
        accD = 0#
        For k = 0 To 7
            accD = accD + CDbl(m_ResampIn(8 + i - k)) * CDbl(m_FilterLUT(k))
        Next k
        accD = Int(accD / 32768#)
        If accD > 32767# Then
            acc = 32767&
        ElseIf accD < -32768# Then
            acc = -32768
        Else
            acc = CLng(accD)
        End If
        m_AudBuf(off) = (acc And &HFF00&) \ 256&
        m_AudBuf(off + 1) = acc And &HFF&
        off = (off + 2) And &H1FFE&
    Next i
    

    For i = 0 To 7
        WriteDramS16 addr + i * 2, m_ResampIn(numSamp + i)
    Next i
End Sub

' --- 0x09: A_DUPLICATE ---
Private Sub Cmd_Duplicate_ABI2(ByVal w0 As Long, ByVal w1 As Long)
    Dim repCount As Long, src As Long, dst As Long, blkSize As Long
    Dim r As Long, i As Long

    repCount = (w0 And &HFF0000) \ &H10000
    src = w0 And &H1FFF&
    dst = SRL32(w1, 16) And &H1FFF&
    blkSize = w1 And &HFFFF&
    If repCount <= 0 Or blkSize <= 0 Or blkSize > 8192& Then Exit Sub

    For i = 0 To blkSize - 1
        m_MoveTmp(i) = m_AudBuf((src + i) And &H1FFF&)
    Next i

    For r = 0 To repCount - 1
        For i = 0 To blkSize - 1
            m_AudBuf((dst + i) And &H1FFF&) = m_MoveTmp(i)
        Next i
        dst = (dst + blkSize) And &H1FFF&
    Next r
End Sub

' --- 0x0C: A_MIXER (ABI2: w0 상위 바이트에 count/16 내장) ---
Private Sub Cmd_Mixer_ABI2(ByVal w0 As Long, ByVal w1 As Long)
    Dim byteCnt As Long
    byteCnt = (w0 And &HFF0000) \ &H1000&
    If byteCnt <= 0 Then byteCnt = m_Count
    If byteCnt <= 0 Then Exit Sub
    MixBuffersCore SRL32(w1, 16) And &HFFFF&, w1 And &HFFFF&, byteCnt \ 2&, SignExt16(w0 And &HFFFF&)
End Sub

' --- 0x0D: A_INTERLEAVE (ABI2: w0에 count/16 및 outOff 내장) ---
Private Sub Cmd_Interleave_ABI2(ByVal w0 As Long, ByVal w1 As Long)
    Dim byteCnt As Long, outOff As Long
    byteCnt = (w0 And &HFF0000) \ &H1000&
    If byteCnt <= 0 Then byteCnt = m_Count
    outOff = w0 And &HFFFF&
    InterleaveCore outOff, SRL32(w1, 16) And &HFFFF&, w1 And &HFFFF&, byteCnt \ 2&
End Sub

' --- 0x0E: A_HILOGAIN ---
Private Sub Cmd_HiLoGain_ABI2(ByVal w0 As Long, ByVal w1 As Long)
    Dim gain As Long, numSamp As Long, dmem As Long
    Dim i As Long, u16 As Long, s As Long, acc As Long

    gain = (w0 And &HFF0000) \ &H10000
    If gain >= 128& Then gain = gain - 256&
    numSamp = (w0 And &HFFFF&) \ 2&
    dmem = SRL32(w1, 16) And &H1FFE&
    If numSamp <= 0 Then Exit Sub

    For i = 0 To numSamp - 1
        u16 = (CLng(m_AudBuf(dmem)) * 256&) Or CLng(m_AudBuf(dmem + 1))
        If u16 >= 32768 Then s = u16 - 65536 Else s = u16
        acc = (s * gain) \ 16&
        If acc > 32767& Then acc = 32767& Else If acc < -32768 Then acc = -32768
        m_AudBuf(dmem) = (acc And &HFF00&) \ 256&
        m_AudBuf(dmem + 1) = acc And &HFF&
        dmem = (dmem + 2) And &H1FFE&
    Next i
End Sub

' --- 0x11: A_INTERL (짝수 샘플 추출 다운샘플) ---
Private Sub Cmd_Interl_ABI2(ByVal w0 As Long, ByVal w1 As Long)
    Dim numSamp As Long, inOff As Long, outOff As Long, i As Long
    numSamp = (w0 And &HFFFF&) \ 2&
    If numSamp <= 0 Or numSamp > 2048& Then Exit Sub
    inOff = SRL32(w1, 16) And &H1FFE&
    outOff = w1 And &H1FFE&

    For i = 0 To numSamp - 1
        m_IntL(i) = (CLng(m_AudBuf(inOff)) * 256&) Or CLng(m_AudBuf(inOff + 1))
        inOff = (inOff + 4) And &H1FFE&
    Next i
    For i = 0 To numSamp - 1
        m_AudBuf(outOff) = (m_IntL(i) And &HFF00&) \ 256&
        m_AudBuf(outOff + 1) = m_IntL(i) And &HFF&
        outOff = (outOff + 2) And &H1FFE&
    Next i
End Sub

' --- 0x12: A_ENVSETUP1 ---
Private Sub Cmd_EnvSetup1_ABI2(ByVal w0 As Long, ByVal w1 As Long)
    Dim wetInit As Long
    wetInit = (w0 And &HFF0000) \ &H10000
    m_NeadVolWet = wetInit * 256&
    m_NeadRampWet = SignExt16(w0 And &HFFFF&)
    m_NeadRampL = SignExt16(SRL32(w1, 16) And &HFFFF&)
    m_NeadRampR = SignExt16(w1 And &HFFFF&)
End Sub

' --- 0x16: A_ENVSETUP2 ---
Private Sub Cmd_EnvSetup2_ABI2(ByVal w1 As Long)
    m_NeadVolL = SignExt16(SRL32(w1, 16) And &HFFFF&)
    m_NeadVolR = SignExt16(w1 And &HFFFF&)
End Sub

' --- 0x13: A_ENVMIXER (ABI2 / Nead 선형 램핑 + 4채널 믹서) ---
Private Sub Cmd_EnvMixer_ABI2(ByVal w0 As Long, ByVal w1 As Long)
    Dim inOff As Long, nSamples As Long, flags As Long
    Dim dlOff As Long, drOff As Long, wlOff As Long, wrOff As Long
    Dim swapRev As Boolean, negL As Boolean, negR As Boolean, hasWet As Boolean
    Dim vL As Long, vR As Long, vW As Long
    Dim rL As Long, rR As Long, rW As Long
    Dim i As Long, u16 As Long, sIn As Long
    Dim sL As Long, sR As Long, curS As Long, outS As Long, tmpS As Long

    inOff = ((w0 And &HFF0000) \ &H1000&) And &H1FFE&
    nSamples = ((w0 And &HFF00&) \ &H100&)
    nSamples = (nSamples + 15&) And &HFFF0&
    If nSamples <= 0 Then Exit Sub

    flags = w0 And &HFF&
    swapRev = ((flags And &H10&) <> 0)
    negL = ((flags And &H8&) <> 0)
    negR = ((flags And &H4&) <> 0)

    dlOff = (SRL32(w1, 24) * 16&) And &H1FFE&
    drOff = (((w1 And &HFF0000) \ &H10000) * 16&) And &H1FFE&
    wlOff = (((w1 And &HFF00&) \ &H100&) * 16&) And &H1FFE&
    wrOff = ((w1 And &HFF&) * 16&) And &H1FFE&

    vL = m_NeadVolL: vR = m_NeadVolR: vW = m_NeadVolWet
    rL = m_NeadRampL: rR = m_NeadRampR: rW = m_NeadRampWet
    hasWet = (vW <> 0 Or rW <> 0)

    For i = 0 To nSamples - 1
        u16 = (CLng(m_AudBuf(inOff)) * 256&) Or CLng(m_AudBuf(inOff + 1))
        If u16 >= 32768 Then sIn = u16 - 65536 Else sIn = u16

        sL = (sIn * vL) \ 32768
        sR = (sIn * vR) \ 32768
        If negL Then sL = -sL
        If negR Then sR = -sR

        ' Dry Left
        u16 = (CLng(m_AudBuf(dlOff)) * 256&) Or CLng(m_AudBuf(dlOff + 1))
        If u16 >= 32768 Then curS = u16 - 65536 Else curS = u16
        outS = curS + sL
        If outS > 32767& Then outS = 32767& Else If outS < -32768 Then outS = -32768
        m_AudBuf(dlOff) = (outS And &HFF00&) \ 256&: m_AudBuf(dlOff + 1) = outS And &HFF&

        ' Dry Right
        u16 = (CLng(m_AudBuf(drOff)) * 256&) Or CLng(m_AudBuf(drOff + 1))
        If u16 >= 32768 Then curS = u16 - 65536 Else curS = u16
        outS = curS + sR
        If outS > 32767& Then outS = 32767& Else If outS < -32768 Then outS = -32768
        m_AudBuf(drOff) = (outS And &HFF00&) \ 256&: m_AudBuf(drOff + 1) = outS And &HFF&

        If hasWet Then
            If swapRev Then
                tmpS = sL: sL = sR: sR = tmpS
            End If

            ' Wet Left
            u16 = (CLng(m_AudBuf(wlOff)) * 256&) Or CLng(m_AudBuf(wlOff + 1))
            If u16 >= 32768 Then curS = u16 - 65536 Else curS = u16
            outS = curS + ((sL * vW) \ 32768)
            If outS > 32767& Then outS = 32767& Else If outS < -32768 Then outS = -32768
            m_AudBuf(wlOff) = (outS And &HFF00&) \ 256&: m_AudBuf(wlOff + 1) = outS And &HFF&

            ' Wet Right
            u16 = (CLng(m_AudBuf(wrOff)) * 256&) Or CLng(m_AudBuf(wrOff + 1))
            If u16 >= 32768 Then curS = u16 - 65536 Else curS = u16
            outS = curS + ((sR * vW) \ 32768)
            If outS > 32767& Then outS = 32767& Else If outS < -32768 Then outS = -32768
            m_AudBuf(wrOff) = (outS And &HFF00&) \ 256&: m_AudBuf(wrOff + 1) = outS And &HFF&

            wlOff = (wlOff + 2) And &H1FFE&
            wrOff = (wrOff + 2) And &H1FFE&
        End If

        inOff = (inOff + 2) And &H1FFE&
        dlOff = (dlOff + 2) And &H1FFE&
        drOff = (drOff + 2) And &H1FFE&

        ' 8샘플 블록마다 선형 램프 누적
        If (i And 7&) = 7& Then
            vL = vL + rL: If vL > 32767& Then vL = 32767& Else If vL < 0& Then vL = 0&
            vR = vR + rR: If vR > 32767& Then vR = 32767& Else If vR < 0& Then vR = 0&
            vW = vW + rW: If vW > 32767& Then vW = 32767& Else If vW < 0& Then vW = 0&
        End If
    Next i

    m_NeadVolL = vL
    m_NeadVolR = vR
    m_NeadVolWet = vW
End Sub

' --- 0x17: A_S8DEC (8비트 PCM -> 16비트 PCM 확장) ---
Private Sub Cmd_S8Dec_ABI2(ByVal w0 As Long, ByVal w1 As Long)
    Dim numSamp As Long, i As Long, inPtr As Long, outPtr As Long, b As Long, val As Long
    numSamp = m_Count \ 2&
    If numSamp <= 0 Or numSamp > 4096& Then Exit Sub

    inPtr = m_InBuf And &H1FFF&
    For i = 0 To numSamp - 1
        m_MoveTmp(i) = m_AudBuf((inPtr + i) And &H1FFF&)
    Next i

    outPtr = m_OutBuf And &H1FFE&
    For i = 0 To numSamp - 1
        b = m_MoveTmp(i)
        If b >= 128& Then val = (b - 256&) * 256& Else val = b * 256&
        m_AudBuf(outPtr) = (val And &HFF00&) \ 256&
        m_AudBuf(outPtr + 1) = val And &HFF&
        outPtr = (outPtr + 2) And &H1FFE&
    Next i
End Sub

