Attribute VB_Name = "modMath64"
Option Explicit

Private Declare Sub CopyMemory Lib "kernel32.dll" Alias "RtlMoveMemory" ( _
    ByRef Destination As Any, ByRef Source As Any, ByVal Length As Long)

' x86 Little-Endian Double(64bit) <-> (Lo, Hi) 변환용 구조체
Private Type U64Pair
    lo As Long
    hi As Long
End Type

Public g_Pow2(0 To 30) As Long
Public g_MaskLow(0 To 31) As Long

Public Const TWO_POW_32 As Double = 4294967296#
Public Const TWO_POW_31 As Double = 2147483648#

Public Sub Math64_Init()
    Dim i As Long
    g_Pow2(0) = 1&
    g_MaskLow(0) = 0&
    For i = 1 To 30
        g_Pow2(i) = g_Pow2(i - 1) * 2&
        g_MaskLow(i) = g_Pow2(i) - 1&
    Next i
    g_MaskLow(31) = &H7FFFFFFF
End Sub

' --- 32비트 부호 확장 ---
Public Function SignExt8(ByVal v As Long) As Long
    v = v And &HFF&
    If (v And &H80&) <> 0 Then SignExt8 = v Or &HFFFFFF00 Else SignExt8 = v
End Function

Public Function SignExt16(ByVal v As Long) As Long
    v = v And &HFFFF&
    If (v And &H8000&) <> 0 Then SignExt16 = v Or &HFFFF0000 Else SignExt16 = v
End Function

' --- 32비트 Unsigned <-> Double (Double 53비트 가수부로 100% 정확) ---
Public Function U32ToDbl(ByVal v As Long) As Double
    If v < 0 Then
        U32ToDbl = CDbl(v) + TWO_POW_32
    Else
        U32ToDbl = CDbl(v)
    End If
End Function

Public Function DblToU32(ByVal d As Double) As Long
    d = d - Int(d / TWO_POW_32) * TWO_POW_32
    If d >= TWO_POW_31 Then
        DblToU32 = CLng(d - TWO_POW_32)
    Else
        DblToU32 = CLng(d)
    End If
End Function

' --- 32비트 오버플로우 안전 시프트 ---
Public Function SHL32(ByVal v As Long, ByVal s As Long) As Long
    Dim low As Long
    s = s And 31&
    If s = 0 Then
        SHL32 = v
    ElseIf s = 31 Then
        If (v And 1&) <> 0 Then SHL32 = &H80000000 Else SHL32 = 0&
    Else
        low = (v And g_MaskLow(31 - s)) * g_Pow2(s)
        If (v And g_Pow2(31 - s)) <> 0 Then
            SHL32 = low Or &H80000000
        Else
            SHL32 = low
        End If
    End If
End Function

Public Function SRL32(ByVal v As Long, ByVal s As Long) As Long
    s = s And 31&
    If s = 0 Then
        SRL32 = v
    ElseIf s = 31 Then
        If v < 0 Then SRL32 = 1& Else SRL32 = 0&
    ElseIf v < 0 Then
        SRL32 = ((v And &H7FFFFFFF) \ g_Pow2(s)) Or g_Pow2(31 - s)
    Else
        SRL32 = v \ g_Pow2(s)
    End If
End Function

Public Function SRA32(ByVal v As Long, ByVal s As Long) As Long
    s = s And 31&
    If s = 0 Then
        SRA32 = v
    ElseIf v >= 0 Then
        If s = 31 Then SRA32 = 0& Else SRA32 = v \ g_Pow2(s)
    Else
        If s = 31 Then
            SRA32 = -1&
        Else
            SRA32 = ((v And &H7FFFFFFF) \ g_Pow2(s)) Or (Not g_MaskLow(31 - s))
        End If
    End If
End Function

' --- 32비트 래핑 가감산 (네이티브 EXE 빌드 시 조건부 컴파일 NATIVE_FAST = 1) ---
Public Function AddU32(ByVal a As Long, ByVal b As Long) As Long
#If NATIVE_FAST Then
    AddU32 = a + b
#Else
    Dim d As Double
    d = U32ToDbl(a) + U32ToDbl(b)
    If d >= TWO_POW_32 Then d = d - TWO_POW_32
    If d >= TWO_POW_31 Then AddU32 = CLng(d - TWO_POW_32) Else AddU32 = CLng(d)
#End If
End Function

Public Function SubU32(ByVal a As Long, ByVal b As Long) As Long
#If NATIVE_FAST Then
    SubU32 = a - b
#Else
    Dim d As Double
    d = U32ToDbl(a) - U32ToDbl(b)
    If d < 0# Then d = d + TWO_POW_32
    If d >= TWO_POW_31 Then SubU32 = CLng(d - TWO_POW_32) Else SubU32 = CLng(d)
#End If
End Function

Public Function CmpU32LT(ByVal a As Long, ByVal b As Long) As Boolean
    CmpU32LT = ((a Xor &H80000000) < (b Xor &H80000000))
End Function

' --- 64비트 가감산 및 비교 (Hi/Lo 쌍) ---
Public Sub Add64(ByVal aHi As Long, ByVal aLo As Long, ByVal bHi As Long, ByVal bLo As Long, _
                 ByRef rHi As Long, ByRef rLo As Long)
    Dim dLo As Double, carry As Long
    dLo = U32ToDbl(aLo) + U32ToDbl(bLo)
    If dLo >= TWO_POW_32 Then
        dLo = dLo - TWO_POW_32
        carry = 1&
    End If
    If dLo >= TWO_POW_31 Then rLo = CLng(dLo - TWO_POW_32) Else rLo = CLng(dLo)
    rHi = AddU32(AddU32(aHi, bHi), carry)
End Sub

Public Sub Sub64(ByVal aHi As Long, ByVal aLo As Long, ByVal bHi As Long, ByVal bLo As Long, _
                 ByRef rHi As Long, ByRef rLo As Long)
    Dim dLo As Double, borrow As Long
    dLo = U32ToDbl(aLo) - U32ToDbl(bLo)
    If dLo < 0# Then
        dLo = dLo + TWO_POW_32
        borrow = 1&
    End If
    If dLo >= TWO_POW_31 Then rLo = CLng(dLo - TWO_POW_32) Else rLo = CLng(dLo)
    rHi = SubU32(SubU32(aHi, bHi), borrow)
End Sub

Public Sub Neg64(ByVal aHi As Long, ByVal aLo As Long, ByRef rHi As Long, ByRef rLo As Long)
    Sub64 0&, 0&, aHi, aLo, rHi, rLo
End Sub

Public Function CmpS64LT(ByVal aHi As Long, ByVal aLo As Long, ByVal bHi As Long, ByVal bLo As Long) As Boolean
    If aHi <> bHi Then
        CmpS64LT = (aHi < bHi)
    Else
        CmpS64LT = ((aLo Xor &H80000000) < (bLo Xor &H80000000))
    End If
End Function

Public Function CmpU64LT(ByVal aHi As Long, ByVal aLo As Long, ByVal bHi As Long, ByVal bLo As Long) As Boolean
    If aHi <> bHi Then
        CmpU64LT = ((aHi Xor &H80000000) < (bHi Xor &H80000000))
    Else
        CmpU64LT = ((aLo Xor &H80000000) < (bLo Xor &H80000000))
    End If
End Function

' --- 64비트 시프트 (0 ~ 63비트) ---
Public Sub SHL64(ByVal aHi As Long, ByVal aLo As Long, ByVal s As Long, ByRef rHi As Long, ByRef rLo As Long)
    s = s And 63&
    If s = 0 Then
        rHi = aHi: rLo = aLo
    ElseIf s < 32 Then
        rHi = SHL32(aHi, s) Or SRL32(aLo, 32 - s)
        rLo = SHL32(aLo, s)
    Else
        rHi = SHL32(aLo, s - 32)
        rLo = 0&
    End If
End Sub

Public Sub SRL64(ByVal aHi As Long, ByVal aLo As Long, ByVal s As Long, ByRef rHi As Long, ByRef rLo As Long)
    s = s And 63&
    If s = 0 Then
        rHi = aHi: rLo = aLo
    ElseIf s < 32 Then
        rLo = SRL32(aLo, s) Or SHL32(aHi, 32 - s)
        rHi = SRL32(aHi, s)
    Else
        rLo = SRL32(aHi, s - 32)
        rHi = 0&
    End If
End Sub

Public Sub SRA64(ByVal aHi As Long, ByVal aLo As Long, ByVal s As Long, ByRef rHi As Long, ByRef rLo As Long)
    s = s And 63&
    If s = 0 Then
        rHi = aHi: rLo = aLo
    ElseIf s < 32 Then
        rLo = SRL32(aLo, s) Or SHL32(aHi, 32 - s)
        rHi = SRA32(aHi, s)
    Else
        rLo = SRA32(aHi, s - 32)
        If aHi < 0 Then rHi = -1& Else rHi = 0&
    End If
End Sub

' --- 32x32 -> 64비트 곱셈 (16비트 분할로 100% 비트 정확) ---
Public Sub MulU32to64(ByVal a As Long, ByVal b As Long, ByRef outHi As Long, ByRef outLo As Long)
    Dim aLo As Double, aHi As Double, bLo As Double, bHi As Double
    Dim p0 As Double, p1 As Double, p2 As Double
    Dim lowSum As Double, carry As Double, hiSum As Double

    aLo = CDbl(a And &HFFFF&)
    aHi = CDbl(SRL32(a, 16))
    bLo = CDbl(b And &HFFFF&)
    bHi = CDbl(SRL32(b, 16))

    p0 = aLo * bLo
    p1 = aLo * bHi + aHi * bLo
    p2 = aHi * bHi

    lowSum = p0 + (p1 - Int(p1 / 65536#) * 65536#) * 65536#
    carry = Int(lowSum / TWO_POW_32)
    lowSum = lowSum - carry * TWO_POW_32
    hiSum = p2 + Int(p1 / 65536#) + carry

    outLo = DblToU32(lowSum)
    outHi = DblToU32(hiSum)
End Sub

Public Sub MulS32to64(ByVal a As Long, ByVal b As Long, ByRef outHi As Long, ByRef outLo As Long)
    Dim neg As Boolean
    Dim ua As Long, ub As Long
    neg = ((a < 0) Xor (b < 0))
    If a < 0 Then ua = SubU32(0&, a) Else ua = a
    If b < 0 Then ub = SubU32(0&, b) Else ub = b
    MulU32to64 ua, ub, outHi, outLo
    If neg Then Neg64 outHi, outLo, outHi, outLo
End Sub

' --- 64x64 -> 128비트 곱셈 (DMULTU / DMULT 용) ---
Public Sub MulU64to128(ByVal aHi As Long, ByVal aLo As Long, ByVal bHi As Long, ByVal bLo As Long, _
                       ByRef resHi_Hi As Long, ByRef resHi_Lo As Long, _
                       ByRef resLo_Hi As Long, ByRef resLo_Lo As Long)
    Dim p0Hi As Long, p0Lo As Long
    Dim p1Hi As Long, p1Lo As Long
    Dim p2Hi As Long, p2Lo As Long
    Dim p3Hi As Long, p3Lo As Long
    Dim midHi As Long, midLo As Long
    Dim carry1 As Long

    MulU32to64 aLo, bLo, p0Hi, p0Lo
    MulU32to64 aLo, bHi, p1Hi, p1Lo
    MulU32to64 aHi, bLo, p2Hi, p2Lo
    MulU32to64 aHi, bHi, p3Hi, p3Lo

    resLo_Lo = p0Lo

    ' 중간 64비트 누적: p0Hi + p1Lo + p2Lo
    Add64 0&, p0Hi, 0&, p1Lo, midHi, midLo
    Add64 midHi, midLo, 0&, p2Lo, midHi, midLo
    resLo_Hi = midLo
    carry1 = midHi

    ' 상위 64비트 누적: p3 + p1Hi + p2Hi + carry1
    Add64 p3Hi, p3Lo, 0&, p1Hi, resHi_Hi, resHi_Lo
    Add64 resHi_Hi, resHi_Lo, 0&, p2Hi, resHi_Hi, resHi_Lo
    Add64 resHi_Hi, resHi_Lo, 0&, carry1, resHi_Hi, resHi_Lo
End Sub

Public Sub MulS64to128(ByVal aHi As Long, ByVal aLo As Long, ByVal bHi As Long, ByVal bLo As Long, _
                       ByRef resHi_Hi As Long, ByRef resHi_Lo As Long, _
                       ByRef resLo_Hi As Long, ByRef resLo_Lo As Long)
    Dim neg As Boolean
    Dim uaHi As Long, uaLo As Long, ubHi As Long, ubLo As Long
    Dim nLoHi As Long, nLoLo As Long

    neg = ((aHi < 0) Xor (bHi < 0))
    If aHi < 0 Then Neg64 aHi, aLo, uaHi, uaLo Else uaHi = aHi: uaLo = aLo
    If bHi < 0 Then Neg64 bHi, bLo, ubHi, ubLo Else ubHi = bHi: ubLo = bLo

    MulU64to128 uaHi, uaLo, ubHi, ubLo, resHi_Hi, resHi_Lo, resLo_Hi, resLo_Lo
    If neg Then
        ' 128비트 2의 보수 부정
        resHi_Hi = Not resHi_Hi
        resHi_Lo = Not resHi_Lo
        resLo_Hi = Not resLo_Hi
        resLo_Lo = Not resLo_Lo
        Add64 resLo_Hi, resLo_Lo, 0&, 1&, nLoHi, nLoLo
        If nLoHi = 0 And nLoLo = 0 And (resLo_Hi <> 0 Or resLo_Lo <> 0) Then
            Add64 resHi_Hi, resHi_Lo, 0&, 1&, resHi_Hi, resHi_Lo
        End If
        resLo_Hi = nLoHi: resLo_Lo = nLoLo
    End If
End Sub

' --- 64비트 이진 나눗셈 (비트 단위 100% 정확) ---
Public Sub DivU64(ByVal nHi As Long, ByVal nLo As Long, ByVal dHi As Long, ByVal dLo As Long, _
                  ByRef qHi As Long, ByRef qLo As Long, ByRef rHi As Long, ByRef rLo As Long)
    Dim i As Long
    Dim bitIn As Long

    qHi = 0: qLo = 0: rHi = 0: rLo = 0
    If dHi = 0 And dLo = 0 Then Exit Sub

    For i = 63 To 0 Step -1
        SHL64 rHi, rLo, 1&, rHi, rLo
        If i >= 32 Then
            bitIn = SRL32(nHi, i - 32) And 1&
        Else
            bitIn = SRL32(nLo, i) And 1&
        End If
        rLo = rLo Or bitIn

        If Not CmpU64LT(rHi, rLo, dHi, dLo) Then
            Sub64 rHi, rLo, dHi, dLo, rHi, rLo
            If i >= 32 Then
                qHi = qHi Or SHL32(1&, i - 32)
            Else
                qLo = qLo Or SHL32(1&, i)
            End If
        End If
    Next i
End Sub

Public Sub DivS64(ByVal nHi As Long, ByVal nLo As Long, ByVal dHi As Long, ByVal dLo As Long, _
                  ByRef qHi As Long, ByRef qLo As Long, ByRef rHi As Long, ByRef rLo As Long)
    Dim unHi As Long, unLo As Long, udHi As Long, udLo As Long
    Dim negQ As Boolean, negR As Boolean

    If dHi = 0 And dLo = 0 Then Exit Sub
    If nHi = &H80000000 And nLo = 0 And dHi = -1& And dLo = -1& Then
        qHi = &H80000000: qLo = 0: rHi = 0: rLo = 0
        Exit Sub
    End If

    negR = (nHi < 0)
    negQ = ((nHi < 0) Xor (dHi < 0))
    If nHi < 0 Then Neg64 nHi, nLo, unHi, unLo Else unHi = nHi: unLo = nLo
    If dHi < 0 Then Neg64 dHi, dLo, udHi, udLo Else udHi = dHi: udLo = dLo

    DivU64 unHi, unLo, udHi, udLo, qHi, qLo, rHi, rLo
    If negQ Then Neg64 qHi, qLo, qHi, qLo
    If negR Then Neg64 rHi, rLo, rHi, rLo
End Sub

' --- IEEE-754 Single / Double <-> raw 비트 변환 ---
Public Function LongToSingle(ByVal bits As Long) As Single
    CopyMemory LongToSingle, bits, 4
End Function

Public Function SingleToLong(ByVal s As Single) As Long
    CopyMemory SingleToLong, s, 4
End Function

Public Function HiLoToDouble(ByVal hi As Long, ByVal lo As Long) As Double
    Dim p As U64Pair
    p.lo = lo
    p.hi = hi
    CopyMemory HiLoToDouble, p, 8
End Function

Public Sub DoubleToHiLo(ByVal d As Double, ByRef outHi As Long, ByRef outLo As Long)
    Dim p As U64Pair
    CopyMemory p, d, 8
    outLo = p.lo
    outHi = p.hi
End Sub

' --- 64비트 정수 <-> Double (FPU CVT.L / CVT.D.L 용) ---
Public Function S64ToDbl(ByVal hi As Long, ByVal lo As Long) As Double
    S64ToDbl = CDbl(hi) * TWO_POW_32 + U32ToDbl(lo)
End Function

Public Sub DblToS64(ByVal d As Double, ByRef outHi As Long, ByRef outLo As Long)
    Dim neg As Boolean
    Dim hiD As Double, loD As Double
    If d < 0# Then
        neg = True
        d = -d
    End If
    hiD = Int(d / TWO_POW_32)
    loD = d - hiD * TWO_POW_32
    outHi = DblToU32(hiD)
    outLo = DblToU32(loD)
    If neg Then Neg64 outHi, outLo, outHi, outLo
End Sub

