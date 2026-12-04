Attribute VB_Name = "modFPU"
Option Explicit

Public g_FPR_Hi(0 To 31) As Long
Public g_FPR_Lo(0 To 31) As Long
Public g_FCR0 As Long    ' Implementation / Revision (VR4300 = 0x00000B00)
Public g_FCR31 As Long   ' Control / Status (Bit 23 = Condition Bit)

Public Sub FPU_Reset()
    Erase g_FPR_Hi
    Erase g_FPR_Lo
    g_FCR0 = &HB00&
    g_FCR31 = 0&
End Sub

Private Function IsFRMode() As Boolean
    IsFRMode = ((g_CP0(12) And &H4000000) <> 0)
End Function

' --- FR=0 / FR=1 대응 FPR 접근자 ---
Public Function FPU_ReadS(ByVal reg As Long) As Single
    FPU_ReadS = LongToSingle(g_FPR_Lo(reg))
End Function

Public Sub FPU_WriteS(ByVal reg As Long, ByVal v As Single)
    g_FPR_Lo(reg) = SingleToLong(v)
End Sub

Public Function FPU_ReadD(ByVal reg As Long) As Double
    If IsFRMode() Then
        FPU_ReadD = HiLoToDouble(g_FPR_Hi(reg), g_FPR_Lo(reg))
    Else
        reg = reg And &H1E&
        FPU_ReadD = HiLoToDouble(g_FPR_Lo(reg Or 1&), g_FPR_Lo(reg))
    End If
End Function

Public Sub FPU_WriteD(ByVal reg As Long, ByVal v As Double)
    Dim hi As Long, lo As Long
    DoubleToHiLo v, hi, lo
    If IsFRMode() Then
        g_FPR_Hi(reg) = hi
        g_FPR_Lo(reg) = lo
    Else
        reg = reg And &H1E&
        g_FPR_Lo(reg) = lo
        g_FPR_Lo(reg Or 1&) = hi
    End If
End Sub

Public Function FPU_ReadW(ByVal reg As Long) As Long
    FPU_ReadW = g_FPR_Lo(reg)
End Function

Public Sub FPU_WriteW(ByVal reg As Long, ByVal v As Long)
    g_FPR_Lo(reg) = v
End Sub

Public Sub FPU_ReadL(ByVal reg As Long, ByRef hi As Long, ByRef lo As Long)
    If IsFRMode() Then
        hi = g_FPR_Hi(reg): lo = g_FPR_Lo(reg)
    Else
        reg = reg And &H1E&
        lo = g_FPR_Lo(reg): hi = g_FPR_Lo(reg Or 1&)
    End If
End Sub

Public Sub FPU_WriteL(ByVal reg As Long, ByVal hi As Long, ByVal lo As Long)
    If IsFRMode() Then
        g_FPR_Hi(reg) = hi: g_FPR_Lo(reg) = lo
    Else
        reg = reg And &H1E&
        g_FPR_Lo(reg) = lo: g_FPR_Lo(reg Or 1&) = hi
    End If
End Sub

' --- 메모리 로드/스토어 (LWC1 / SWC1 / LDC1 / SDC1) ---
Public Sub FPU_LWC1(ByVal ft As Long, ByVal addr As Long)
    g_FPR_Lo(ft) = MemRead32(addr)
End Sub

Public Sub FPU_SWC1(ByVal ft As Long, ByVal addr As Long)
    MemWrite32 addr, g_FPR_Lo(ft)
End Sub

Public Sub FPU_LDC1(ByVal ft As Long, ByVal addr As Long)
    Dim hi As Long, lo As Long
    MemRead64 addr, hi, lo
    FPU_WriteL ft, hi, lo
End Sub

Public Sub FPU_SDC1(ByVal ft As Long, ByVal addr As Long)
    Dim hi As Long, lo As Long
    FPU_ReadL ft, hi, lo
    MemWrite64 addr, hi, lo
End Sub

' --- 라운딩 헬퍼 (FCR31 RM 모드 / 명시적 명령) ---
Private Function RoundByMode(ByVal d As Double, ByVal mode As Long) As Double
    Select Case mode
        Case 0: RoundByMode = Round(d)          ' RN (Round to nearest even)
        Case 1: RoundByMode = Fix(d)            ' RZ (Truncate toward zero)
        Case 2: RoundByMode = -Int(-d)          ' RP (+Inf Ceiling)
        Case 3: RoundByMode = Int(d)            ' RM (-Inf Floor)
    End Select
End Function

Private Function ClampInt32(ByVal d As Double) As Long
    If d >= 2147483647# Then
        ClampInt32 = &H7FFFFFFF
    ElseIf d <= -2147483648# Then
        ClampInt32 = &H80000000
    Else
        ClampInt32 = CLng(d)
    End If
End Function

Private Sub FPU_Compare(ByVal a As Double, ByVal b As Double, ByVal cond As Long)
    Dim isEq As Boolean, isLt As Boolean, res As Boolean
    isEq = (a = b)
    isLt = (a < b)
    res = False
    If (cond And 2&) <> 0 And isEq Then res = True
    If (cond And 4&) <> 0 And isLt Then res = True

    If res Then
        g_FCR31 = g_FCR31 Or &H800000
    Else
        g_FCR31 = g_FCR31 And (Not &H800000)
    End If
End Sub

' --- COP1 메인 디코더 (opcode = 0x11) ---
Public Sub COP1_Execute(ByVal inst As Long)
    Dim fmt As Long, ft As Long, fs As Long, fd As Long, fn As Long
    Dim sA As Single, sB As Single
    Dim dA As Double, dB As Double
    Dim hi As Long, lo As Long
    Dim condTrue As Boolean, tf As Boolean, isLikely As Boolean
    Dim target As Long

    ' 부동소수점 예외(NaN/Inf/0나눗셈)로 VB6 런타임이 중단되지 않도록 보호
    On Error Resume Next

    fmt = SRL32(inst, 21) And &H1F&
    ft = SRL32(inst, 16) And &H1F&
    fs = SRL32(inst, 11) And &H1F&
    fd = SRL32(inst, 6) And &H1F&
    fn = inst And &H3F&

    Select Case fmt
        Case 0 ' MFC1
            CPU_SetGPR32 ft, g_FPR_Lo(fs)
        Case 1 ' DMFC1
            FPU_ReadL fs, hi, lo
            CPU_SetGPR64 ft, hi, lo
        Case 2 ' CFC1
            If fs = 0 Then
                CPU_SetGPR32 ft, g_FCR0
            ElseIf fs = 31 Then
                CPU_SetGPR32 ft, g_FCR31
            End If
        Case 4 ' MTC1
            g_FPR_Lo(fs) = g_GPR_Lo(ft)
        Case 5 ' DMTC1
            FPU_WriteL fs, g_GPR_Hi(ft), g_GPR_Lo(ft)
        Case 6 ' CTC1
            If fs = 31 Then g_FCR31 = g_GPR_Lo(ft) And &H183FFFF

        Case 8 ' BC1 (BC1F / BC1T / BC1FL / BC1TL)
            tf = ((ft And 1&) <> 0)
            isLikely = ((ft And 2&) <> 0)
            condTrue = (((g_FCR31 And &H800000) <> 0) = tf)
            target = AddU32(g_PC, SHL32(SignExt16(inst And &HFFFF&), 2))
            CPU_DoBranch condTrue, isLikely, target

        Case 16 ' Single (S)
            sA = FPU_ReadS(fs)
            sB = FPU_ReadS(ft)
            Select Case fn
                Case 0: FPU_WriteS fd, sA + sB                    ' ADD.S
                Case 1: FPU_WriteS fd, sA - sB                    ' SUB.S
                Case 2: FPU_WriteS fd, sA * sB                    ' MUL.S
                Case 3: If sB <> 0! Then FPU_WriteS fd, sA / sB   ' DIV.S
                Case 4: If sA >= 0! Then FPU_WriteS fd, CSng(Sqr(CDbl(sA))) ' SQRT.S
                Case 5: FPU_WriteS fd, Abs(sA)                    ' ABS.S
                Case 6: g_FPR_Lo(fd) = g_FPR_Lo(fs)               ' MOV.S
                Case 7: g_FPR_Lo(fd) = g_FPR_Lo(fs) Xor &H80000000 ' NEG.S
                Case 8:  DblToS64 RoundByMode(CDbl(sA), 0), hi, lo: FPU_WriteL fd, hi, lo ' ROUND.L.S
                Case 9:  DblToS64 RoundByMode(CDbl(sA), 1), hi, lo: FPU_WriteL fd, hi, lo ' TRUNC.L.S
                Case 10: DblToS64 RoundByMode(CDbl(sA), 2), hi, lo: FPU_WriteL fd, hi, lo ' CEIL.L.S
                Case 11: DblToS64 RoundByMode(CDbl(sA), 3), hi, lo: FPU_WriteL fd, hi, lo ' FLOOR.L.S
                Case 12: FPU_WriteW fd, ClampInt32(RoundByMode(CDbl(sA), 0)) ' ROUND.W.S
                Case 13: FPU_WriteW fd, ClampInt32(RoundByMode(CDbl(sA), 1)) ' TRUNC.W.S
                Case 14: FPU_WriteW fd, ClampInt32(RoundByMode(CDbl(sA), 2)) ' CEIL.W.S
                Case 15: FPU_WriteW fd, ClampInt32(RoundByMode(CDbl(sA), 3)) ' FLOOR.W.S
                Case 33: FPU_WriteD fd, CDbl(sA)                  ' CVT.D.S
                Case 36: FPU_WriteW fd, ClampInt32(RoundByMode(CDbl(sA), g_FCR31 And 3&)) ' CVT.W.S
                Case 37: DblToS64 RoundByMode(CDbl(sA), g_FCR31 And 3&), hi, lo: FPU_WriteL fd, hi, lo ' CVT.L.S
                Case 48 To 63: FPU_Compare CDbl(sA), CDbl(sB), fn And &HF&
            End Select

        Case 17 ' Double (D)
            dA = FPU_ReadD(fs)
            dB = FPU_ReadD(ft)
            Select Case fn
                Case 0: FPU_WriteD fd, dA + dB                    ' ADD.D
                Case 1: FPU_WriteD fd, dA - dB                    ' SUB.D
                Case 2: FPU_WriteD fd, dA * dB                    ' MUL.D
                Case 3: If dB <> 0# Then FPU_WriteD fd, dA / dB   ' DIV.D
                Case 4: If dA >= 0# Then FPU_WriteD fd, Sqr(dA)   ' SQRT.D
                Case 5: FPU_WriteD fd, Abs(dA)                    ' ABS.D
                Case 6: FPU_ReadL fs, hi, lo: FPU_WriteL fd, hi, lo ' MOV.D
                Case 7: FPU_ReadL fs, hi, lo: FPU_WriteL fd, hi Xor &H80000000, lo ' NEG.D
                Case 8:  DblToS64 RoundByMode(dA, 0), hi, lo: FPU_WriteL fd, hi, lo ' ROUND.L.D
                Case 9:  DblToS64 RoundByMode(dA, 1), hi, lo: FPU_WriteL fd, hi, lo ' TRUNC.L.D
                Case 10: DblToS64 RoundByMode(dA, 2), hi, lo: FPU_WriteL fd, hi, lo ' CEIL.L.D
                Case 11: DblToS64 RoundByMode(dA, 3), hi, lo: FPU_WriteL fd, hi, lo ' FLOOR.L.D
                Case 12: FPU_WriteW fd, ClampInt32(RoundByMode(dA, 0)) ' ROUND.W.D
                Case 13: FPU_WriteW fd, ClampInt32(RoundByMode(dA, 1)) ' TRUNC.W.D
                Case 14: FPU_WriteW fd, ClampInt32(RoundByMode(dA, 2)) ' CEIL.W.D
                Case 15: FPU_WriteW fd, ClampInt32(RoundByMode(dA, 3)) ' FLOOR.W.D
                Case 32: FPU_WriteS fd, CSng(dA)                  ' CVT.S.D
                Case 36: FPU_WriteW fd, ClampInt32(RoundByMode(dA, g_FCR31 And 3&)) ' CVT.W.D
                Case 37: DblToS64 RoundByMode(dA, g_FCR31 And 3&), hi, lo: FPU_WriteL fd, hi, lo ' CVT.L.D
                Case 48 To 63: FPU_Compare dA, dB, fn And &HF&
            End Select

        Case 20 ' Word (W)
            Select Case fn
                Case 32: FPU_WriteS fd, CSng(FPU_ReadW(fs))       ' CVT.S.W
                Case 33: FPU_WriteD fd, CDbl(FPU_ReadW(fs))       ' CVT.D.W
            End Select

        Case 21 ' Long (L)
            FPU_ReadL fs, hi, lo
            Select Case fn
                Case 32: FPU_WriteS fd, CSng(S64ToDbl(hi, lo))    ' CVT.S.L
                Case 33: FPU_WriteD fd, S64ToDbl(hi, lo)          ' CVT.D.L
            End Select
    End Select
End Sub
