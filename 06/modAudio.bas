Attribute VB_Name = "modAudio"
Option Explicit

' --- ABI1 플래그 ---
Private Const A_INIT As Long = &H1&
Private Const A_LOOP As Long = &H2&
Private Const A_LEFT As Long = &H2&
Private Const A_VOL As Long = &H4&
Private Const A_AUX As Long = &H8&

' --- 오디오 HLE 내부 상태 (DMEM 스크래치패드 8KB 확보) ---
Private m_AudBuf(0 To &H1FFF&) As Byte
Private m_AudSeg(0 To 15) As Long
Private m_ADPCMTable(0 To 255) As Long ' 최대 16개 프리딕터 x 16 계수

Private m_InBuf As Long
Private m_OutBuf As Long
Private m_Count As Long
Private m_AuxA As Long   ' Dry Right
Private m_AuxC As Long   ' Wet Left (Reverb)
Private m_AuxE As Long   ' Wet Right (Reverb)
Private m_LoopVal As Long

' 엔벨로프 볼륨 상태 (0=Left, 1=Right)
Private m_Vol(0 To 1) As Long
Private m_Target(0 To 1) As Long
Private m_Rate(0 To 1) As Long
Private m_Dry As Long
Private m_Wet As Long

Public Sub AudioHLE_Reset()
    Erase m_AudBuf
    Erase m_AudSeg
    Erase m_ADPCMTable
    m_InBuf = 0: m_OutBuf = 0: m_Count = 0
    m_AuxA = 0: m_AuxC = 0: m_AuxE = 0
    m_LoopVal = 0
    m_Vol(0) = 0: m_Vol(1) = 0
    m_Target(0) = 0: m_Target(1) = 0
    m_Rate(0) = 0: m_Rate(1) = 0
    m_Dry = &H7FFF&: m_Wet = 0
End Sub

' --- 세그먼트 주소 -> 물리 RDRAM 주소 ---
Private Function AudSegToPhys(ByVal segAddr As Long) As Long
    Dim seg As Long
    seg = SRL32(segAddr, 24) And &HF&
    AudSegToPhys = (m_AudSeg(seg) + (segAddr And &HFFFFFF)) And &H7FFFFF
End Function

' --- 16비트 부호 포화 클램프 ---
Private Function ClampS16(ByVal v As Double) As Long
    If v > 32767# Then
        ClampS16 = 32767&
    ElseIf v < -32768# Then
        ClampS16 = -32768
    Else
        ClampS16 = CLng(v)
    End If
End Function

Private Function ReadAudS16(ByVal offset As Long) As Long
    Dim u As Long
    offset = offset And &H1FFE&
    u = (CLng(m_AudBuf(offset)) * 256&) Or CLng(m_AudBuf(offset + 1))
    If u >= 32768 Then ReadAudS16 = u - 65536 Else ReadAudS16 = u
End Function

Private Sub WriteAudS16(ByVal offset As Long, ByVal val As Long)
    offset = offset And &H1FFE&
    m_AudBuf(offset) = (val And &HFF00&) \ 256&
    m_AudBuf(offset + 1) = val And &HFF&
End Sub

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

' =============================================================================
' ABI1 오디오 커맨드 리스트 실행 (OSTask M_AUDTASK)
' =============================================================================
Public Sub AudioHLE_ProcessList(ByVal dataPtr As Long, ByVal dataSize As Long)
    Dim pc As Long
    Dim numCmds As Long
    Dim i As Long
    Dim w0 As Long, w1 As Long, cmd As Long

    pc = VirtToPhys(dataPtr)
    numCmds = dataSize \ 8
    If numCmds <= 0 Or numCmds > 8192 Then Exit Sub
    
    '''''''''''''''
    ' AudioHLE_ProcessList 내부: For i = 0 To numCmds - 1 루프 바로 위에 추가
  '  Static audDumped As Boolean
  '  Dim doDump As Boolean, ffAud As Integer
   ' Dim checkI As Long, hasAdpcm As Boolean

   ' If (Not audDumped) And g_RSP_AudCount >= 20 Then
    '    For checkI = 0 To numCmds - 1
     '       If SRL32(ReadBE32Arr(g_RDRAM, pc + checkI * 8), 24) = &H1& Then
    '            hasAdpcm = True
    '            Exit For
    '        End If
    '    Next checkI
     '   If hasAdpcm Then
     '       audDumped = True
     '       doDump = True
     '       ffAud = FreeFile
     '       Open App.Path & "\aud_dump.txt" For Output As #ffAud
     '       Print #ffAud, "AudCount=" & g_RSP_AudCount & " NumCmds=" & numCmds & " DacRate=" & g_AI_DacRate & " Rate=" & g_AudioSampleRate
     '   End If
    'End If
    ''''''''''''''''''''
    For i = 0 To numCmds - 1
        If pc < 0 Or pc + 7 >= RDRAM_ALLOC_SIZE Then Exit For
        w0 = ReadBE32Arr(g_RDRAM, pc)
        w1 = ReadBE32Arr(g_RDRAM, pc + 4)
        pc = pc + 8

        cmd = SRL32(w0, 24)
        
        
        ' Select Case cmd 바로 위
      '  If doDump And i < 50 Then
      '      Print #ffAud, right$("00" & CStr(i), 2) & " cmd=0x" & right$("0" & Hex$(cmd), 2) & _
      ＇                    " w0=" & Hex32(w0) & " w1=" & Hex32(w1)
      '  End If
        
        Select Case cmd
            Case &H0& ' A_SPNOOP
            Case &H1&: Cmd_ADPCM w0, w1
            Case &H2&: Cmd_ClearBuff w0, w1
            Case &H3&: Cmd_EnvMixer w0, w1
            Case &H4&: Cmd_LoadBuff w1
            Case &H5&: Cmd_Resample w0, w1
            Case &H6&: Cmd_SaveBuff w1
            Case &H7&: Cmd_Segment w1
            Case &H8&: Cmd_SetBuff w0, w1
            Case &H9&: Cmd_SetVol w0, w1
            Case &HA&: Cmd_DmemMove w0, w1
            Case &HB&: Cmd_LoadADPCM w0, w1
            Case &HC&: Cmd_Mixer w0, w1
            Case &HD&: Cmd_Interleave w1
            Case &HE&: Cmd_Polef w0, w1
            Case &HF&: m_LoopVal = AudSegToPhys(w1) ' A_SETLOOP
        End Select
    Next i
    
    ' Next i 바로 아래
   ' If doDump Then
   '     Dim sIdx As Long, pcmLine As String
   '     Print #ffAud, "--- Final SaveBuf Samples (first 32) ---"
   '     pcmLine = ""
   '     For sIdx = 0 To 31
    '        pcmLine = pcmLine & CStr(ReadAudS16(m_OutBuf + sIdx * 2)) & " "
   '         If (sIdx And 7&) = 7& Then
   '             Print #ffAud, pcmLine
   '             pcmLine = ""
   '         End If
   '     Next sIdx
    '    Close #ffAud
  '  End If
End Sub

' --- 0x07: A_SEGMENT ---
Private Sub Cmd_Segment(ByVal w1 As Long)
    Dim seg As Long
    seg = SRL32(w1, 24) And &HF&
    m_AudSeg(seg) = w1 And &HFFFFFF
End Sub

' --- 0x08: A_SETBUFF ---
Private Sub Cmd_SetBuff(ByVal w0 As Long, ByVal w1 As Long)
    Dim flags As Long
    flags = SRL32(w0, 16) And &HFF&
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

' --- 0x09: A_SETVOL ---
Private Sub Cmd_SetVol(ByVal w0 As Long, ByVal w1 As Long)
    Dim flags As Long, lr As Long
    flags = SRL32(w0, 16) And &HFF&

    If (flags And A_AUX) <> 0 Then
        m_Dry = SignExt16(w0 And &HFFFF&)
        m_Wet = SignExt16(w1 And &HFFFF&)
    Else
        lr = IIf((flags And A_LEFT) <> 0, 0&, 1&)
        If (flags And A_VOL) <> 0 Then
            m_Vol(lr) = SignExt16(w0 And &HFFFF&)
        Else
            m_Target(lr) = SignExt16(w0 And &HFFFF&)
            m_Rate(lr) = w1
        End If
    End If
End Sub

' --- 0x02: A_CLEARBUFF ---
Private Sub Cmd_ClearBuff(ByVal w0 As Long, ByVal w1 As Long)
    Dim dmem As Long, cnt As Long, i As Long
    dmem = w0 And &HFFFF&
    cnt = w1 And &HFFFF&
    If cnt <= 0 Then Exit Sub
    For i = 0 To cnt - 1
        m_AudBuf((dmem + i) And &H1FFF&) = 0
    Next i
End Sub

' --- 0x04: A_LOADBUFF ---
Private Sub Cmd_LoadBuff(ByVal w1 As Long)
    Dim src As Long, i As Long
    If m_Count <= 0 Then Exit Sub
    src = AudSegToPhys(w1)
    For i = 0 To m_Count - 1
        If src + i < RDRAM_ALLOC_SIZE Then
            m_AudBuf((m_InBuf + i) And &H1FFF&) = g_RDRAM(src + i)
        Else
            m_AudBuf((m_InBuf + i) And &H1FFF&) = 0
        End If
    Next i
End Sub

' --- 0x06: A_SAVEBUFF ---
Private Sub Cmd_SaveBuff(ByVal w1 As Long)
    Dim dst As Long, i As Long
    If m_Count <= 0 Then Exit Sub
    dst = AudSegToPhys(w1)
    For i = 0 To m_Count - 1
        If dst + i < RDRAM_ALLOC_SIZE Then
            g_RDRAM(dst + i) = m_AudBuf((m_OutBuf + i) And &H1FFF&)
        End If
    Next i
End Sub

' --- 0x0A: A_DMEMMOVE (중첩 영역 안전) ---
Private Sub Cmd_DmemMove(ByVal w0 As Long, ByVal w1 As Long)
    Dim src As Long, dst As Long, cnt As Long, i As Long
    Dim tmp() As Byte
    src = w0 And &HFFFF&
    dst = SRL32(w1, 16) And &HFFFF&
    cnt = w1 And &HFFFF&
    If cnt <= 0 Then Exit Sub

    ReDim tmp(0 To cnt - 1)
    For i = 0 To cnt - 1
        tmp(i) = m_AudBuf((src + i) And &H1FFF&)
    Next i
    For i = 0 To cnt - 1
        m_AudBuf((dst + i) And &H1FFF&) = tmp(i)
    Next i
End Sub

' --- 0x0B: A_LOADADPCM ---
Private Sub Cmd_LoadADPCM(ByVal w0 As Long, ByVal w1 As Long)
    Dim numEntries As Long, src As Long, i As Long
    numEntries = (w0 And &HFFFF&) \ 2
    If numEntries > 256 Then numEntries = 256
    src = AudSegToPhys(w1)
    For i = 0 To numEntries - 1
        m_ADPCMTable(i) = ReadDramS16(src + i * 2)
    Next i
End Sub

' --- 0x01: A_ADPCM (N64 4-bit VADPCM 2차 예측 디코더) ---
Private Sub Cmd_ADPCM(ByVal w0 As Long, ByVal w1 As Long)
    Dim flags As Long, stateAddr As Long
    Dim numBlocks As Long, blk As Long
    Dim inBytes() As Byte
    Dim outSamp(0 To 15) As Long
    Dim inSamp(0 To 15) As Long
    Dim i As Long, j As Long, subIdx As Long, k As Long
    Dim inPos As Long, outPtr As Long
    Dim code As Long, shift As Long, scale1 As Long, predIdx As Long, bookBase As Long
    Dim b As Long, hiN As Long, loN As Long
    Dim l1 As Long, l2 As Long
    Dim acc As Double

    If m_Count <= 0 Then Exit Sub
    flags = SRL32(w0, 16) And &HFF&
    stateAddr = AudSegToPhys(w1)

    numBlocks = (m_Count + 31&) \ 32&
    If numBlocks <= 0 Then Exit Sub

    ' inBuf/outBuf 중첩 방지를 위해 압축 입력(블록당 9바이트) 선복사
    ReDim inBytes(0 To numBlocks * 9 - 1)
    For i = 0 To numBlocks * 9 - 1
        inBytes(i) = m_AudBuf((m_InBuf + i) And &H1FFF&)
    Next i

    ' 초기 16샘플 상태 로드
    If (flags And A_INIT) <> 0 Then
        For i = 0 To 15: outSamp(i) = 0: Next i
    ElseIf (flags And A_LOOP) <> 0 Then
        For i = 0 To 15: outSamp(i) = ReadDramS16(m_LoopVal + i * 2): Next i
    Else
        For i = 0 To 15: outSamp(i) = ReadDramS16(stateAddr + i * 2): Next i
    End If

    inPos = 0
    outPtr = m_OutBuf

    For blk = 0 To numBlocks - 1
        code = inBytes(inPos)
        inPos = inPos + 1

        shift = (code \ 16&) And &HF&
        If shift > 12 Then shift = 12
        scale1 = g_Pow2(shift)
        predIdx = code And &HF&
        bookBase = (predIdx * 16&) And &HF0&

        ' 8바이트 -> 16개 부호 있는 4비트 잔차 추출
        For k = 0 To 7
            b = inBytes(inPos)
            inPos = inPos + 1
            hiN = (b \ 16&) And &HF&
            If hiN >= 8 Then hiN = hiN - 16
            loN = b And &HF&
            If loN >= 8 Then loN = loN - 16
            inSamp(k * 2) = hiN * scale1
            inSamp(k * 2 + 1) = loN * scale1
        Next k

        ' 8샘플 서브블록 2회 디코딩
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

                outSamp(subIdx * 8 + i) = ClampS16(Int(acc / 2048#))
            Next i
        Next subIdx

        For i = 0 To 15
            WriteAudS16 outPtr, outSamp(i)
            outPtr = (outPtr + 2) And &H1FFF&
        Next i
    Next blk

    ' 최종 16샘플 상태를 RDRAM에 저장
    For i = 0 To 15
        WriteDramS16 stateAddr + i * 2, outSamp(i)
    Next i
End Sub

' --- 0x05: A_RESAMPLE (U1.16 피치 리샘플러 + 선형 보간) ---
Private Sub Cmd_Resample(ByVal w0 As Long, ByVal w1 As Long)
    Dim flags As Long, pitch As Long, stateAddr As Long
    Dim numOut As Long, maxSrc As Long
    Dim inSamp() As Long
    Dim accum As Double, pitchDbl As Double
    Dim i As Long, idx As Long, finalIdx As Long, outPtr As Long
    Dim frac As Double, s0 As Double, s1 As Double, outVal As Long
    Dim fracSave As Long

    numOut = m_Count \ 2
    If numOut <= 0 Then Exit Sub

    flags = SRL32(w0, 16) And &HFF&
    pitch = (w0 And &HFFFF&) * 2&
    stateAddr = AudSegToPhys(w1)

    If (flags And A_INIT) <> 0 Then
        accum = 0#
    Else
        accum = CDbl(ReadBE16Arr(g_RDRAM, stateAddr + 8))
    End If

    pitchDbl = CDbl(pitch)
    maxSrc = CLng(Int((accum + CDbl(numOut) * pitchDbl) / 65536#)) + 8
    If maxSrc < 8 Then maxSrc = 8

    ' inBuf/outBuf 중첩 방지: 이전 4샘플 + 입력 샘플을 로컬 배열로 선복사
    ReDim inSamp(0 To maxSrc + 3)
    If (flags And A_INIT) <> 0 Then
        inSamp(0) = 0: inSamp(1) = 0: inSamp(2) = 0: inSamp(3) = 0
    Else
        For i = 0 To 3
            inSamp(i) = ReadDramS16(stateAddr + i * 2)
        Next i
    End If

    For i = 0 To maxSrc - 1
        inSamp(4 + i) = ReadAudS16(m_InBuf + i * 2)
    Next i

    outPtr = m_OutBuf
    For i = 0 To numOut - 1
        idx = CLng(Int(accum / 65536#))
        frac = (accum - CDbl(idx) * 65536#) / 65536#
        s0 = CDbl(inSamp(idx + 1))
        s1 = CDbl(inSamp(idx + 2))
        outVal = ClampS16(s0 + (s1 - s0) * frac)
        WriteAudS16 outPtr, outVal
        outPtr = (outPtr + 2) And &H1FFF&
        accum = accum + pitchDbl
    Next i

    ' 다음 프레임을 위해 마지막 4샘플 및 위상 소수부 저장
    finalIdx = CLng(Int(accum / 65536#))
    If finalIdx < 0 Then finalIdx = 0
    If finalIdx > maxSrc Then finalIdx = maxSrc

    For i = 0 To 3
        WriteDramS16 stateAddr + i * 2, inSamp(finalIdx + i)
    Next i
    fracSave = CLng(accum - CDbl(finalIdx) * 65536#) And &HFFFF&
    WriteBE16Arr g_RDRAM, stateAddr + 8, fracSave
End Sub

' --- 0x03: A_ENVMIXER (지수 볼륨 램핑 + Dry/Wet 리버브 믹싱) ---
Private Sub Cmd_EnvMixer(ByVal w0 As Long, ByVal w1 As Long)
    Dim flags As Long, stateAddr As Long
    Dim useAux As Boolean
    Dim numSamp As Long, i As Long
    Dim curVolL As Double, curVolR As Double
    Dim tgtL As Double, tgtR As Double
    Dim rateL As Long, rateR As Long
    Dim facL As Double, facR As Double
    Dim dryDbl As Double, wetDbl As Double
    Dim inS As Double, vL As Double, vR As Double
    Dim off As Long

    numSamp = m_Count \ 2
    If numSamp <= 0 Then Exit Sub

    flags = SRL32(w0, 16) And &HFF&
    useAux = ((flags And A_AUX) <> 0)
    stateAddr = AudSegToPhys(w1)

    'If (flags And A_INIT) <> 0 Then
    '    curVolL = CDbl(m_Vol(0))
    '   curVolR = CDbl(m_Vol(1))
    '    tgtL = CDbl(m_Target(0))
    '    tgtR = CDbl(m_Target(1))
    '    rateL = m_Rate(0)
    '    rateR = m_Rate(1)
    '    dryDbl = CDbl(m_Dry) / 32768#
    '    wetDbl = CDbl(m_Wet) / 32768#
    'Else
    '    curVolL = CDbl(ReadBE32Arr(g_RDRAM, stateAddr)) / 65536#
    '    curVolR = CDbl(ReadBE32Arr(g_RDRAM, stateAddr + 4)) / 65536#
    '    tgtL = CDbl(ReadBE32Arr(g_RDRAM, stateAddr + 8))
    '    tgtR = CDbl(ReadBE32Arr(g_RDRAM, stateAddr + 12))
    '    rateL = ReadBE32Arr(g_RDRAM, stateAddr + 16)
    '    rateR = ReadBE32Arr(g_RDRAM, stateAddr + 20)
    '    dryDbl = CDbl(ReadBE32Arr(g_RDRAM, stateAddr + 24)) / 32768#
    '    wetDbl = CDbl(ReadBE32Arr(g_RDRAM, stateAddr + 28)) / 32768#
    'End If
    
    
    ''''''''''''
    If (flags And A_INIT) <> 0 Then
        curVolL = CDbl(m_Vol(0))
        curVolR = CDbl(m_Vol(1))
    Else
        curVolL = CDbl(ReadBE32Arr(g_RDRAM, stateAddr)) / 65536#
        curVolR = CDbl(ReadBE32Arr(g_RDRAM, stateAddr + 4)) / 65536#
    End If

    ' A_INIT 여부와 무관하게 목표 볼륨·램프·Dry/Wet은 최신 A_SETVOL 값 사용
    tgtL = CDbl(m_Target(0))
    tgtR = CDbl(m_Target(1))
    rateL = m_Rate(0)
    rateR = m_Rate(1)
    dryDbl = CDbl(m_Dry) / 32768#
    wetDbl = CDbl(m_Wet) / 32768#
    
    ''''''''''''''''''
    facL = U32ToDbl(rateL) / 65536#
    facR = U32ToDbl(rateR) / 65536#

    For i = 0 To numSamp - 1
        off = i * 2
        inS = CDbl(ReadAudS16(m_InBuf + off))
        vL = (inS * curVolL) / 32768#
        vR = (inS * curVolR) / 32768#

        WriteAudS16 m_OutBuf + off, ClampS16(CDbl(ReadAudS16(m_OutBuf + off)) + vL * dryDbl)
        WriteAudS16 m_AuxA + off, ClampS16(CDbl(ReadAudS16(m_AuxA + off)) + vR * dryDbl)

        If useAux Then
            WriteAudS16 m_AuxC + off, ClampS16(CDbl(ReadAudS16(m_AuxC + off)) + vL * wetDbl)
            WriteAudS16 m_AuxE + off, ClampS16(CDbl(ReadAudS16(m_AuxE + off)) + vR * wetDbl)
        End If

        ' RSP 8샘플 벡터 단위 지수 램핑
        If (i And 7&) = 7& Then
            curVolL = StepExpVol(curVolL, tgtL, facL)
            curVolR = StepExpVol(curVolR, tgtR, facR)
        End If
    Next i

    ' 상태 저장 (32바이트 -> 80바이트 버퍼 내 안전 저장)
    'If stateAddr >= 0 And stateAddr + 31 < RDRAM_ALLOC_SIZE Then
    '    WriteBE32Arr g_RDRAM, stateAddr, ClampLong(curVolL * 65536#)
    '    WriteBE32Arr g_RDRAM, stateAddr + 4, ClampLong(curVolR * 65536#)
    '    WriteBE32Arr g_RDRAM, stateAddr + 8, CLng(tgtL)
    '    WriteBE32Arr g_RDRAM, stateAddr + 12, CLng(tgtR)
    '    WriteBE32Arr g_RDRAM, stateAddr + 16, rateL
    '    WriteBE32Arr g_RDRAM, stateAddr + 20, rateR
    '    WriteBE32Arr g_RDRAM, stateAddr + 24, CLng(dryDbl * 32768#)
    '    WriteBE32Arr g_RDRAM, stateAddr + 28, CLng(wetDbl * 32768#)
    'End If
    
    If stateAddr >= 0 And stateAddr + 7 < RDRAM_ALLOC_SIZE Then
        WriteBE32Arr g_RDRAM, stateAddr, ClampLong(curVolL * 65536#)
        WriteBE32Arr g_RDRAM, stateAddr + 4, ClampLong(curVolR * 65536#)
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

Private Function ClampLong(ByVal d As Double) As Long
    If d > 2147483647# Then
        ClampLong = &H7FFFFFFF
    ElseIf d < -2147483648# Then
        ClampLong = &H80000000
    Else
        ClampLong = CLng(d)
    End If
End Function

' --- 0x0C: A_MIXER ---
Private Sub Cmd_Mixer(ByVal w0 As Long, ByVal w1 As Long)
    Dim gainDbl As Double
    Dim inOff As Long, outOff As Long, numSamp As Long, i As Long
    Dim acc As Double

    numSamp = m_Count \ 2
    If numSamp <= 0 Then Exit Sub

    gainDbl = CDbl(SignExt16(w0 And &HFFFF&)) / 32768#
    inOff = SRL32(w1, 16) And &HFFFF&
    outOff = w1 And &HFFFF&

    For i = 0 To numSamp - 1
        acc = CDbl(ReadAudS16(outOff + i * 2)) + CDbl(ReadAudS16(inOff + i * 2)) * gainDbl
        WriteAudS16 outOff + i * 2, ClampS16(acc)
    Next i
End Sub

' --- 0x0D: A_INTERLEAVE (L/R 모노 버퍼 -> 스테레오 인터리빙) ---
Private Sub Cmd_Interleave(ByVal w1 As Long)
    Dim leftOff As Long, rightOff As Long
    Dim numFrames As Long, i As Long
    Dim lBuf() As Long, rBuf() As Long
    Dim outPtr As Long

    ' ABI1: m_Count는 최종 스테레오 출력 총 바이트 수 (샘플 프레임 수 = m_Count \ 4)
    numFrames = m_Count \ 2
    If numFrames <= 0 Then Exit Sub

    leftOff = SRL32(w1, 16) And &HFFFF&
    rightOff = w1 And &HFFFF&

    ReDim lBuf(0 To numFrames - 1)
    ReDim rBuf(0 To numFrames - 1)
    For i = 0 To numFrames - 1
        lBuf(i) = ReadAudS16(leftOff + i * 2)
        rBuf(i) = ReadAudS16(rightOff + i * 2)
    Next i

    outPtr = m_OutBuf
    For i = 0 To numFrames - 1
        WriteAudS16 outPtr, lBuf(i)
        WriteAudS16 outPtr + 2, rBuf(i)
        outPtr = (outPtr + 4) And &H1FFF&
    Next i
End Sub

' --- 0x0E: A_POLEF (1차 IIR 로우패스 필터) ---
Private Sub Cmd_Polef(ByVal w0 As Long, ByVal w1 As Long)
    Dim flags As Long, gain As Double, stateAddr As Long
    Dim numSamp As Long, i As Long, prev As Double, cur As Double

    numSamp = m_Count \ 2
    If numSamp <= 0 Then Exit Sub

    flags = SRL32(w0, 16) And &HFF&
    gain = CDbl(SignExt16(w0 And &HFFFF&)) / 32768#
    stateAddr = AudSegToPhys(w1)

    If (flags And A_INIT) <> 0 Then
        prev = 0#
    Else
        prev = CDbl(ReadDramS16(stateAddr + 14))
    End If

    For i = 0 To numSamp - 1
        cur = CDbl(ReadAudS16(m_InBuf + i * 2))
        prev = cur + prev * gain
        WriteAudS16 m_OutBuf + i * 2, ClampS16(prev)
    Next i
    WriteDramS16 stateAddr + 14, ClampS16(prev)
End Sub

