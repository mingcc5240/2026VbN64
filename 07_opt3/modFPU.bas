Attribute VB_Name = "modFPU"
Option Explicit

Private Type TLong32
    v As Long
End Type

Private Type TSingle32
    v As Single
End Type

Private Type TLong64
    lo As Long
    hi As Long
End Type

Private Type TDouble64
    v As Double
End Type

Public g_FPR_Hi(0 To 31) As Long
Public g_FPR_Lo(0 To 31) As Long
Public g_FCR0 As Long    ' VR4300 = 0x00000B00
Public g_FCR31 As Long   ' Bit 23 = Condition Bit

Public Sub FPU_Reset()
    Erase g_FPR_Hi
    Erase g_FPR_Lo
    g_FCR0 = &HB00&
    g_FCR31 = 0&
End Sub

' --- FR=0 / FR=1 대응 FPR 접근자 ---
Public Function FPU_ReadS(ByVal reg As Long) As Single
    Dim uL As TLong32, uS As TSingle32
    uL.v = g_FPR_Lo(reg)
    LSet uS = uL
    FPU_ReadS = uS.v
End Function

Public Sub FPU_WriteS(ByVal reg As Long, ByVal v As Single)
    Dim uL As TLong32, uS As TSingle32
    uS.v = v
    LSet uL = uS
    g_FPR_Lo(reg) = uL.v
End Sub

Public Function FPU_ReadD(ByVal reg As Long) As Double
    Dim u64 As TLong64, uD As TDouble64
    If (g_CP0(12) And &H4000000) <> 0 Then
        u64.hi = g_FPR_Hi(reg)
        u64.lo = g_FPR_Lo(reg)
    Else
        reg = reg And &H1E&
        u64.lo = g_FPR_Lo(reg)
        u64.hi = g_FPR_Lo(reg Or 1&)
    End If
    LSet uD = u64
    FPU_ReadD = uD.v
End Function

Public Sub FPU_WriteD(ByVal reg As Long, ByVal v As Double)
    Dim u64 As TLong64, uD As TDouble64
    uD.v = v
    LSet u64 = uD
    If (g_CP0(12) And &H4000000) <> 0 Then
        g_FPR_Hi(reg) = u64.hi
        g_FPR_Lo(reg) = u64.lo
    Else
        reg = reg And &H1E&
        g_FPR_Lo(reg) = u64.lo
        g_FPR_Lo(reg Or 1&) = u64.hi
    End If
End Sub

Public Function FPU_ReadW(ByVal reg As Long) As Long
    FPU_ReadW = g_FPR_Lo(reg)
End Function

Public Sub FPU_WriteW(ByVal reg As Long, ByVal v As Long)
    g_FPR_Lo(reg) = v
End Sub

Public Sub FPU_ReadL(ByVal reg As Long, ByRef hi As Long, ByRef lo As Long)
    If (g_CP0(12) And &H4000000) <> 0 Then
        hi = g_FPR_Hi(reg): lo = g_FPR_Lo(reg)
    Else
        reg = reg And &H1E&
        lo = g_FPR_Lo(reg): hi = g_FPR_Lo(reg Or 1&)
    End If
End Sub

Public Sub FPU_WriteL(ByVal reg As Long, ByVal hi As Long, ByVal lo As Long)
    If (g_CP0(12) And &H4000000) <> 0 Then
        g_FPR_Hi(reg) = hi: g_FPR_Lo(reg) = lo
    Else
        reg = reg And &H1E&
        g_FPR_Lo(reg) = lo: g_FPR_Lo(reg Or 1&) = hi
    End If
End Sub

' --- 메모리 로드/스토어 ---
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

' --- 오버플로 안전 Double -> Single 비트 기록 ---
Private Sub WriteSafeSingleBits(ByVal fd As Long, ByVal d As Double)
    Dim uL As TLong32, uS As TSingle32
    If d > 3.4028234E+38 Then
        g_FPR_Lo(fd) = &H7F800000 ' +Inf
    ElseIf d < -3.4028234E+38 Then
        g_FPR_Lo(fd) = &HFF800000 ' -Inf
    ElseIf d = 0# Then
        g_FPR_Lo(fd) = 0&
    ElseIf Abs(d) < 1.1754944E-38 Then
        If d < 0# Then g_FPR_Lo(fd) = &H80000000 Else g_FPR_Lo(fd) = 0&
    Else
        uS.v = CSng(d)
        LSet uL = uS
        g_FPR_Lo(fd) = uL.v
    End If
End Sub

' --- 오버플로 안전 실수 -> 32비트 정수 (클램프 선적용) ---
Private Function SafeFloatToInt32(ByVal d As Double, ByVal mode As Long) As Long
    If d >= 2147483647# Then
        SafeFloatToInt32 = &H7FFFFFFF
        Exit Function
    ElseIf d <= -2147483648# Then
        SafeFloatToInt32 = &H80000000
        Exit Function
    End If

    Select Case mode
        Case 0: d = Round(d)
        Case 1: d = Fix(d)
        Case 2: d = -Int(-d)
        Case 3: d = Int(d)
    End Select

    If d >= 2147483647# Then
        SafeFloatToInt32 = &H7FFFFFFF
    ElseIf d <= -2147483648# Then
        SafeFloatToInt32 = &H80000000
    Else
        SafeFloatToInt32 = CLng(d)
    End If
End Function

' --- 오버플로 안전 실수 -> 64비트 정수 (2^52 이상은 이미 정수이므로 Round 생략) ---
Private Sub SafeFloatToInt64(ByVal d As Double, ByVal mode As Long, ByRef hi As Long, ByRef lo As Long)
    If d >= 9.22337203685477E+18 Then
        hi = &H7FFFFFFF: lo = &HFFFFFFFF
        Exit Sub
    ElseIf d <= -9.22337203685477E+18 Then
        hi = &H80000000: lo = 0&
        Exit Sub
    End If

    If Abs(d) < 4.5035996273705E+15 Then
        Select Case mode
            Case 0: d = Round(d)
            Case 1: d = Fix(d)
            Case 2: d = -Int(-d)
            Case 3: d = Int(d)
        End Select
    End If

    DblToS64 d, hi, lo
End Sub

' --- Single 특수값(NaN / ±Inf) 비트 연산 처리 ---
Private Sub HandleSpecialSingleOp(ByVal fn As Long, ByVal fd As Long, ByVal bA As Long, ByVal bb As Long)
    Dim nanA As Boolean, nanB As Boolean
    Dim infA As Boolean, infB As Boolean
    Dim zeroA As Boolean, zeroB As Boolean
    Dim sgnRes As Long

    nanA = ((bA And &H7F800000) = &H7F800000) And ((bA And &H7FFFFF) <> 0)
    nanB = ((bb And &H7F800000) = &H7F800000) And ((bb And &H7FFFFF) <> 0)
    If nanA Or nanB Then
        g_FPR_Lo(fd) = &H7FC00000 ' QNaN
        Exit Sub
    End If

    infA = ((bA And &H7FFFFFFF) = &H7F800000)
    infB = ((bb And &H7FFFFFFF) = &H7F800000)
    zeroA = ((bA And &H7FFFFFFF) = 0&)
    zeroB = ((bb And &H7FFFFFFF) = 0&)
    sgnRes = (bA Xor bb) And &H80000000

    Select Case fn
        Case 0 ' ADD.S
            If infA And infB Then
                If (bA Xor bb) < 0 Then g_FPR_Lo(fd) = &H7FC00000 Else g_FPR_Lo(fd) = bA
            ElseIf infA Then
                g_FPR_Lo(fd) = bA
            Else
                g_FPR_Lo(fd) = bb
            End If
        Case 1 ' SUB.S
            If infA And infB Then
                If (bA Xor bb) >= 0 Then g_FPR_Lo(fd) = &H7FC00000 Else g_FPR_Lo(fd) = bA
            ElseIf infA Then
                g_FPR_Lo(fd) = bA
            Else
                g_FPR_Lo(fd) = bb Xor &H80000000
            End If
        Case 2 ' MUL.S
            If (infA And zeroB) Or (infB And zeroA) Then
                g_FPR_Lo(fd) = &H7FC00000
            Else
                g_FPR_Lo(fd) = &H7F800000 Or sgnRes
            End If
        Case 3 ' DIV.S
            If infA And infB Then
                g_FPR_Lo(fd) = &H7FC00000
            ElseIf infA Then
                g_FPR_Lo(fd) = &H7F800000 Or sgnRes
            Else ' finite / Inf = ±0
                g_FPR_Lo(fd) = sgnRes
            End If
    End Select
End Sub

' --- Double 전용 디코더 (예외 보호 격리) ---
Private Sub ExecFpuDouble(ByVal fs As Long, ByVal ft As Long, ByVal fd As Long, ByVal fn As Long)
    Dim u64A As TLong64, uDA As TDouble64
    Dim u64B As TLong64, uDB As TDouble64
    Dim da As Double, db As Double
    Dim hi As Long, lo As Long
    Dim spA As Boolean, spB As Boolean, isNaN As Boolean, res As Boolean

    On Error Resume Next

    FPU_ReadL fs, u64A.hi, u64A.lo
    spA = ((u64A.hi And &H7FF00000) = &H7FF00000)

    Select Case fn
        Case 5 ' ABS.D
            FPU_WriteL fd, u64A.hi And &H7FFFFFFF, u64A.lo
            Exit Sub
        Case 6 ' MOV.D
            FPU_WriteL fd, u64A.hi, u64A.lo
            Exit Sub
        Case 7 ' NEG.D
            FPU_WriteL fd, u64A.hi Xor &H80000000, u64A.lo
            Exit Sub
    End Select

    If fn <= 3 Or fn >= 48 Then
        FPU_ReadL ft, u64B.hi, u64B.lo
        spB = ((u64B.hi And &H7FF00000) = &H7FF00000)
    End If

    If fn >= 48 And fn <= 63 Then
        isNaN = (spA And (((u64A.hi And &HFFFFF) <> 0) Or (u64A.lo <> 0))) Or _
                (spB And (((u64B.hi And &HFFFFF) <> 0) Or (u64B.lo <> 0)))
        If isNaN Then
            res = ((fn And 1&) <> 0)
        Else
            LSet uDA = u64A: da = uDA.v
            LSet uDB = u64B: db = uDB.v
            res = False
            If (fn And 2&) <> 0 And (da = db) Then res = True
            If (fn And 4&) <> 0 And (da < db) Then res = True
        End If
        If res Then g_FCR31 = g_FCR31 Or &H800000 Else g_FCR31 = g_FCR31 And (Not &H800000)
        Exit Sub
    End If

    If spA Then
        Select Case fn
            Case 8 To 11, 37 ' -> Int64
                If ((u64A.hi And &HFFFFF) = 0 And u64A.lo = 0 And u64A.hi < 0) Then
                    FPU_WriteL fd, &H80000000, 0&
                Else
                    FPU_WriteL fd, &H7FFFFFFF, &HFFFFFFFF
                End If
                Exit Sub
            Case 12 To 15, 36 ' -> Int32
                If ((u64A.hi And &HFFFFF) = 0 And u64A.lo = 0 And u64A.hi < 0) Then
                    g_FPR_Lo(fd) = &H80000000
                Else
                    g_FPR_Lo(fd) = &H7FFFFFFF
                End If
                Exit Sub
            Case 32 ' CVT.S.D
                If ((u64A.hi And &HFFFFF) <> 0) Or (u64A.lo <> 0) Then
                    g_FPR_Lo(fd) = &H7FC00000
                ElseIf u64A.hi < 0 Then
                    g_FPR_Lo(fd) = &HFF800000
                Else
                    g_FPR_Lo(fd) = &H7F800000
                End If
                Exit Sub
        End Select
    End If

    LSet uDA = u64A: da = uDA.v
    If fn <= 3 Then
        If spA Or spB Then
            FPU_WriteL fd, &H7FF80000, 0&
            Exit Sub
        End If
        LSet uDB = u64B: db = uDB.v
    End If

    Err.Clear
    Select Case fn
        Case 0: FPU_WriteD fd, da + db
        Case 1: FPU_WriteD fd, da - db
        Case 2: FPU_WriteD fd, da * db
        Case 3
            If db <> 0# Then
                FPU_WriteD fd, da / db
            ElseIf da = 0# Then
                FPU_WriteL fd, &H7FF80000, 0&
            ElseIf ((u64A.hi Xor u64B.hi) < 0) Then
                FPU_WriteL fd, &HFFF00000, 0&
            Else
                FPU_WriteL fd, &H7FF00000, 0&
            End If
        Case 4
            If da >= 0# Then FPU_WriteD fd, Sqr(da) Else FPU_WriteL fd, &H7FF80000, 0&
        Case 8:  SafeFloatToInt64 da, 0, hi, lo: FPU_WriteL fd, hi, lo
        Case 9:  SafeFloatToInt64 da, 1, hi, lo: FPU_WriteL fd, hi, lo
        Case 10: SafeFloatToInt64 da, 2, hi, lo: FPU_WriteL fd, hi, lo
        Case 11: SafeFloatToInt64 da, 3, hi, lo: FPU_WriteL fd, hi, lo
        Case 12: g_FPR_Lo(fd) = SafeFloatToInt32(da, 0)
        Case 13: g_FPR_Lo(fd) = SafeFloatToInt32(da, 1)
        Case 14: g_FPR_Lo(fd) = SafeFloatToInt32(da, 2)
        Case 15: g_FPR_Lo(fd) = SafeFloatToInt32(da, 3)
        Case 32: WriteSafeSingleBits fd, da
        Case 36: g_FPR_Lo(fd) = SafeFloatToInt32(da, g_FCR31 And 3&)
        Case 37: SafeFloatToInt64 da, g_FCR31 And 3&, hi, lo: FPU_WriteL fd, hi, lo
    End Select

    If Err.Number <> 0 Then
        Err.Clear
        If fn = 32 Then g_FPR_Lo(fd) = &H7FC00000 Else FPU_WriteL fd, &H7FF80000, 0&
    End If
End Sub

' --- COP1 메인 디코더 (opcode = 0x11) ---
Public Sub COP1_Execute(ByVal inst As Long)
    Dim fmt As Long, ft As Long, fs As Long, fd As Long, fn As Long
    Dim uL1 As TLong32, uS1 As TSingle32
    Dim uL2 As TLong32, uS2 As TSingle32
    Dim da As Double, db As Double
    Dim hi As Long, lo As Long
    Dim bA As Long, bb As Long, spA As Boolean, spB As Boolean
    Dim isNaN As Boolean, isEq As Boolean, isLt As Boolean, res As Boolean
    Dim condTrue As Boolean, tf As Boolean, isLikely As Boolean
    Dim target As Long, imm16 As Long, sImm As Long

    fmt = (inst And &H3E00000) \ &H200000
    ft = (inst And &H1F0000) \ &H10000
    fs = (inst And &HF800&) \ &H800&
    fd = (inst And &H7C0&) \ &H40&
    fn = inst And &H3F&

    Select Case fmt
        Case 16 ' Single (S) - 핫 패스 (제로 예외, 비트 기반 특수값 방어)
            bA = g_FPR_Lo(fs)
            Select Case fn
                Case 0, 1, 2, 3 ' ADD.S / SUB.S / MUL.S / DIV.S
                    bb = g_FPR_Lo(ft)
                    spA = ((bA And &H7F800000) = &H7F800000)
                    spB = ((bb And &H7F800000) = &H7F800000)
                    If spA Or spB Then
                        HandleSpecialSingleOp fn, fd, bA, bb
                    Else
                        uL1.v = bA: LSet uS1 = uL1: da = CDbl(uS1.v)
                        uL2.v = bb: LSet uS2 = uL2: db = CDbl(uS2.v)
                        Select Case fn
                            Case 0: WriteSafeSingleBits fd, da + db
                            Case 1: WriteSafeSingleBits fd, da - db
                            Case 2: WriteSafeSingleBits fd, da * db
                           Case 3
                                If db <> 0# Then
                                    WriteSafeSingleBits fd, da / db
                                ElseIf da = 0# Then
                                    g_FPR_Lo(fd) = &H7FC00000
                                ElseIf ((bA Xor bb) < 0) Then
                                    g_FPR_Lo(fd) = &HFF800000
                                Else
                                    g_FPR_Lo(fd) = &H7F800000
                                End If
                        End Select
                       ''''''''
'                        uL1.v = bA: LSet uS1 = uL1
'                        uL2.v = bb: LSet uS2 = uL2
'#If NATIVE_FAST Then
'                        Select Case fn
'                            Case 0: uS1.v = uS1.v + uS2.v: LSet uL1 = uS1: g_FPR_Lo(fd) = uL1.v
'                            Case 1: uS1.v = uS1.v - uS2.v: LSet uL1 = uS1: g_FPR_Lo(fd) = uL1.v
'                            Case 2: uS1.v = uS1.v * uS2.v: LSet uL1 = uS1: g_FPR_Lo(fd) = uL1.v
'                            Case 3
'                                If (bb And &H7FFFFFFF) <> 0& Then
'                                    uS1.v = uS1.v / uS2.v: LSet uL1 = uS1: g_FPR_Lo(fd) = uL1.v
'                                ElseIf (bA And &H7FFFFFFF) = 0& Then
'                                    g_FPR_Lo(fd) = &H7FC00000
'                                ElseIf ((bA Xor bb) < 0) Then
'                                    g_FPR_Lo(fd) = &HFF800000
'                                Else
'                                    g_FPR_Lo(fd) = &H7F800000
''                                End If
'                        End Select
'#Else
'                        da = CDbl(uS1.v): db = CDbl(uS2.v)
'                        Select Case fn
'                            Case 0: WriteSafeSingleBits fd, da + db
'                            Case 1: WriteSafeSingleBits fd, da - db
'                            Case 2: WriteSafeSingleBits fd, da * db
'                            Case 3
'                                If db <> 0# Then
'                                    WriteSafeSingleBits fd, da / db
'                                ElseIf da = 0# Then
'                                    g_FPR_Lo(fd) = &H7FC00000
'                                ElseIf ((bA Xor bb) < 0) Then
'                                    g_FPR_Lo(fd) = &HFF800000
'                                Else
'                                    g_FPR_Lo(fd) = &H7F800000
'                                End If
'                        End Select
'#End If
                       
                       
                       '''''''
                    End If

                Case 5 ' ABS.S
                    g_FPR_Lo(fd) = bA And &H7FFFFFFF
                Case 6 ' MOV.S
                    g_FPR_Lo(fd) = bA
                Case 7 ' NEG.S
                    g_FPR_Lo(fd) = bA Xor &H80000000

                Case 4 ' SQRT.S
                    If (bA And &H7F800000) = &H7F800000 Then
                        If (bA And &H7FFFFF) <> 0 Or bA < 0 Then g_FPR_Lo(fd) = &H7FC00000 Else g_FPR_Lo(fd) = &H7F800000
                    ElseIf (bA And &H7FFFFFFF) = 0& Then
                        g_FPR_Lo(fd) = bA
                    ElseIf bA < 0 Then
                        g_FPR_Lo(fd) = &H7FC00000
                    Else
                        uL1.v = bA: LSet uS1 = uL1
                        WriteSafeSingleBits fd, Sqr(CDbl(uS1.v))
                    End If

                Case 12, 13, 14, 15, 36 ' ROUND/TRUNC/CEIL/FLOOR/CVT.W.S
                    If (bA And &H7F800000) = &H7F800000 Then
                        If (bA And &H7FFFFF) = 0 And bA < 0 Then g_FPR_Lo(fd) = &H80000000 Else g_FPR_Lo(fd) = &H7FFFFFFF
                    Else
                        uL1.v = bA: LSet uS1 = uL1
                        If fn = 36 Then
                            g_FPR_Lo(fd) = SafeFloatToInt32(CDbl(uS1.v), g_FCR31 And 3&)
                        Else
                            g_FPR_Lo(fd) = SafeFloatToInt32(CDbl(uS1.v), fn - 12&)
                        End If
                    End If

                Case 8, 9, 10, 11, 37 ' ROUND/TRUNC/CEIL/FLOOR/CVT.L.S
                    If (bA And &H7F800000) = &H7F800000 Then
                        If (bA And &H7FFFFF) = 0 And bA < 0 Then
                            FPU_WriteL fd, &H80000000, 0&
                        Else
                            FPU_WriteL fd, &H7FFFFFFF, &HFFFFFFFF
                        End If
                    Else
                        uL1.v = bA: LSet uS1 = uL1
                        If fn = 37 Then
                            SafeFloatToInt64 CDbl(uS1.v), g_FCR31 And 3&, hi, lo
                        Else
                            SafeFloatToInt64 CDbl(uS1.v), fn - 8&, hi, lo
                        End If
                        FPU_WriteL fd, hi, lo
                    End If

                Case 33 ' CVT.D.S
                    If (bA And &H7F800000) = &H7F800000 Then
                        If (bA And &H7FFFFF) <> 0 Then
                            FPU_WriteL fd, &H7FF80000, 0&
                        ElseIf bA < 0 Then
                            FPU_WriteL fd, &HFFF00000, 0&
                        Else
                            FPU_WriteL fd, &H7FF00000, 0&
                        End If
                    Else
                        uL1.v = bA: LSet uS1 = uL1
                        FPU_WriteD fd, CDbl(uS1.v)
                    End If

                Case 48 To 63 ' C.cond.S (순수 정수 비트 IEEE-754 비교 -> FPU 예외 0%)
                    bb = g_FPR_Lo(ft)
                    isNaN = (((bA And &H7F800000) = &H7F800000) And ((bA And &H7FFFFF) <> 0)) Or _
                            (((bb And &H7F800000) = &H7F800000) And ((bb And &H7FFFFF) <> 0))
                    If isNaN Then
                        res = ((fn And 1&) <> 0)
                    Else
                        If (bA And &H7FFFFFFF) = 0& Then bA = 0&
                        If (bb And &H7FFFFFFF) = 0& Then bb = 0&
                        isEq = (bA = bb)
                        If isEq Then
                            isLt = False
                        ElseIf bA < 0 And bb >= 0 Then
                            isLt = True
                        ElseIf bA >= 0 And bb < 0 Then
                            isLt = False
                        ElseIf bA >= 0 Then
                            isLt = (bA < bb)
                        Else
                            isLt = ((bA And &H7FFFFFFF) > (bb And &H7FFFFFFF))
                        End If
                        res = False
                        If (fn And 2&) <> 0 And isEq Then res = True
                        If (fn And 4&) <> 0 And isLt Then res = True
                    End If
                    If res Then g_FCR31 = g_FCR31 Or &H800000 Else g_FCR31 = g_FCR31 And (Not &H800000)
            End Select

        Case 8 ' BC1
            tf = ((ft And 1&) <> 0)
            isLikely = ((ft And 2&) <> 0)
            condTrue = (((g_FCR31 And &H800000) <> 0) = tf)
            imm16 = inst And &HFFFF&
            If imm16 >= 32768 Then sImm = imm16 - 65536 Else sImm = imm16
#If NATIVE_FAST Then
            target = g_PC + (sImm * 4&)
#Else
            target = AddU32(g_PC, sImm * 4&)
#End If
            CPU_DoBranch condTrue, isLikely, target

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

        Case 17 ' Double (D)
            ExecFpuDouble fs, ft, fd, fn

        Case 20 ' Word (W)
            Select Case fn
                Case 32 ' CVT.S.W
                    uS1.v = CSng(g_FPR_Lo(fs)): LSet uL1 = uS1: g_FPR_Lo(fd) = uL1.v
                Case 33 ' CVT.D.W
                    FPU_WriteD fd, CDbl(g_FPR_Lo(fs))
            End Select

        Case 21 ' Long (L)
            FPU_ReadL fs, hi, lo
            Select Case fn
                Case 32: WriteSafeSingleBits fd, S64ToDbl(hi, lo)
                Case 33: FPU_WriteD fd, S64ToDbl(hi, lo)
            End Select
    End Select
End Sub

