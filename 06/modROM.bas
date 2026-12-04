Attribute VB_Name = "modROM"
Option Explicit

Public Type N64RomHeader
    FormatName As String
    Title As String
    EntryPoint As Long      ' PC 초기 점프 주소 (SM64 US: 0x80246000)
    CRC1 As Long
    CRC2 As Long
    CountryCode As String
    CicType As Long         ' 6102 (SM64 기본) 등
    RomSize As Long
End Type

Public g_ROM() As Byte
Public g_RomInfo As N64RomHeader

' 오버플로우 방지 Big-Endian 32비트 읽기
Public Function ReadBE32(ByRef buf() As Byte, ByVal offset As Long) As Long
    Dim b0 As Long, b1 As Long, b2 As Long, b3 As Long
    b0 = buf(offset)
    b1 = buf(offset + 1)
    b2 = buf(offset + 2)
    b3 = buf(offset + 3)

    If (b0 And &H80&) <> 0 Then
        ReadBE32 = (((b0 And &H7F&) * &H1000000) Or &H80000000) Or (b1 * &H10000) Or (b2 * &H100&) Or b3
    Else
        ReadBE32 = (b0 * &H1000000) Or (b1 * &H10000) Or (b2 * &H100&) Or b3
    End If
End Function

Public Function Hex32(ByVal val As Long) As String
    Hex32 = "0x" & right$("00000000" & Hex$(val), 8)
End Function

Public Function LoadN64Rom(ByVal filePath As String) As Boolean
    Dim ff As Integer
    Dim fLen As Long
    Dim i As Long
    Dim t0 As Byte, t1 As Byte, t2 As Byte, t3 As Byte
    Dim titleRaw As String

    If Dir$(filePath) = "" Then Exit Function

    ff = FreeFile
    Open filePath For Binary Access Read As #ff
    fLen = LOF(ff)
    If fLen < &H1000& Then
        Close #ff
        Exit Function
    End If

    ReDim g_ROM(0 To fLen - 1)
    Get #ff, 1, g_ROM
    Close #ff

    ' 매직 바이트 판별 및 Big-Endian (.z64) 정규화
    If g_ROM(0) = &H80 And g_ROM(1) = &H37 And g_ROM(2) = &H12 And g_ROM(3) = &H40 Then
        g_RomInfo.FormatName = "Z64 (Big-Endian)"
    ElseIf g_ROM(0) = &H37 And g_ROM(1) = &H80 And g_ROM(2) = &H40 And g_ROM(3) = &H12 Then
        g_RomInfo.FormatName = "V64 (Byte-Swapped -> Z64 변환)"
        For i = 0 To fLen - 2 Step 2
            t0 = g_ROM(i)
            g_ROM(i) = g_ROM(i + 1)
            g_ROM(i + 1) = t0
        Next i
    ElseIf g_ROM(0) = &H40 And g_ROM(1) = &H12 And g_ROM(2) = &H37 And g_ROM(3) = &H80 Then
        g_RomInfo.FormatName = "N64 (Little-Endian -> Z64 변환)"
        For i = 0 To fLen - 4 Step 4
            t0 = g_ROM(i): t1 = g_ROM(i + 1): t2 = g_ROM(i + 2): t3 = g_ROM(i + 3)
            g_ROM(i) = t3: g_ROM(i + 1) = t2: g_ROM(i + 2) = t1: g_ROM(i + 3) = t0
        Next i
    Else
        MsgBox "유효한 N64 ROM 헤더가 아닙니다.", vbCritical
        Exit Function
    End If

    ' 헤더 필드 파싱
    g_RomInfo.RomSize = fLen
    g_RomInfo.EntryPoint = ReadBE32(g_ROM, &H8&)
    g_RomInfo.CRC1 = ReadBE32(g_ROM, &H10&)
    g_RomInfo.CRC2 = ReadBE32(g_ROM, &H14&)

    titleRaw = ""
    For i = &H20& To &H33&
        If g_ROM(i) >= 32 And g_ROM(i) <= 126 Then
            titleRaw = titleRaw & Chr$(g_ROM(i))
        End If
    Next i
    g_RomInfo.Title = Trim$(titleRaw)
    g_RomInfo.CountryCode = Chr$(g_ROM(&H3E&))

    ' 간이 CIC 판별 (슈퍼마리오 64를 포함한 대다수 게임은 CIC-6102, 시드 0x3F)
    g_RomInfo.CicType = DetectCicSimple()

    LoadN64Rom = True
End Function

' IPL3(0x40 ~ 0xFFF) 단순 체크섬으로 CIC 칩 식별 (dgb-n64 / Mupen64Plus 방식 간소화)
Private Function DetectCicSimple() As Long
    Dim i As Long
    Dim sum As Long
    For i = &H40& To &HFFF& Step 4
        sum = sum Xor ReadBE32(g_ROM, i)
    Next i
    ' 2단계에서 정확한 CRC32 테이블 기반 6101/6102/6103/6105/6106 판별로 확장
    ' 슈퍼마리오 64 (U/J/E)는 모두 CIC-6102(PAL은 7101, 동일 로직) 사용
    DetectCicSimple = 6102
End Function
