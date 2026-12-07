Attribute VB_Name = "modROM"
Option Explicit

Public Type N64RomHeader
    FormatName As String
    Title As String
    GameID As String        ' 4바이트 코드 (SM64 US: NSME, OoT US: CZLE)
    EntryPoint As Long      ' PC 초기 점프 주소
    CRC1 As Long
    CRC2 As Long
    CountryCode As String
    CicType As Long         ' 6101 / 6102 / 6103 / 6105 / 6106
    cicSeed As Long         ' 0x3F / 0x78 / 0x91 / 0x85
    RomSize As Long
    UseSRAM As Boolean      ' True = 32KB SRAM (젤다 OoT 등)
    NeedsExpansionPak As Boolean
    ' N64RomHeader 내부 추가:
    UseEEPROM16K As Boolean ' True = 16Kbit EEPROM (릿지레이서 64, 동키콩 64 등)
    CicCrc32 As Long
End Type

Public g_ROM() As Byte
Public g_RomInfo As N64RomHeader

Private m_CRC32Table(0 To 255) As Long
Private m_CRC32Ready As Boolean

Private Sub InitCRC32Table()
    Dim i As Long, j As Long, c As Long
    If m_CRC32Ready Then Exit Sub

    For i = 0 To 255
        c = i
        For j = 0 To 7
            If (c And 1&) <> 0 Then
                If c < 0 Then
                    c = (((c And &H7FFFFFFF) \ 2&) Or &H40000000) Xor &HEDB88320
                Else
                    c = (c \ 2&) Xor &HEDB88320
                End If
            Else
                If c < 0 Then
                    c = ((c And &H7FFFFFFF) \ 2&) Or &H40000000
                Else
                    c = c \ 2&
                End If
            End If
        Next j
        m_CRC32Table(i) = c
    Next i
    m_CRC32Ready = True
End Sub

Private Function CalcCRC32(ByRef buf() As Byte, ByVal startOff As Long, ByVal Length As Long) As Long
    Dim crc As Long, i As Long, idx As Long
    InitCRC32Table
    crc = -1& ' 0xFFFFFFFF

    For i = startOff To startOff + Length - 1
        idx = (crc Xor CLng(buf(i))) And &HFF&
        If crc < 0 Then
            crc = (((crc And &H7FFFFFFF) \ &H100&) Or &H800000) Xor m_CRC32Table(idx)
        Else
            crc = (crc \ &H100&) Xor m_CRC32Table(idx)
        End If
    Next i

    CalcCRC32 = Not crc
End Function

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
    Dim idPrefix As String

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
        g_RomInfo.FormatName = "V64 (Byte-Swapped -> Z64)"
        For i = 0 To fLen - 2 Step 2
            t0 = g_ROM(i)
            g_ROM(i) = g_ROM(i + 1)
            g_ROM(i + 1) = t0
        Next i
    ElseIf g_ROM(0) = &H40 And g_ROM(1) = &H12 And g_ROM(2) = &H37 And g_ROM(3) = &H80 Then
        g_RomInfo.FormatName = "N64 (Little-Endian -> Z64)"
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
    g_RomInfo.GameID = Chr$(g_ROM(&H3B&)) & Chr$(g_ROM(&H3C&)) & Chr$(g_ROM(&H3D&)) & Chr$(g_ROM(&H3E&))
    g_RomInfo.CountryCode = Chr$(g_ROM(&H3E&))

    ' IPL3 CRC32 기반 CIC 자동 판별
    DetectCicChip

    ' 게임 ID 기반 세이브 타입(SRAM) 및 확장팩 판별
    idPrefix = left$(g_RomInfo.GameID, 3)
    g_RomInfo.UseSRAM = (idPrefix = "CZL" Or idPrefix = "NZL" Or idPrefix = "CFZ" Or idPrefix = "NAL" Or idPrefix = "NRE")
    g_RomInfo.NeedsExpansionPak = (idPrefix = "NZS" Or idPrefix = "NDO" Or idPrefix = "NPD")

    ' LoadN64Rom 내 g_RomInfo.UseSRAM 아래에 추가:
    ' NRZ = Ridge Racer 64, NDO = Donkey Kong 64, NPD = Perfect Dark, NYK = Yoshi's Story, NSI = Mario Party 2 등
    g_RomInfo.UseEEPROM16K = (idPrefix = "NRZ" Or idPrefix = "NDO" Or idPrefix = "NPD" Or _
                              idPrefix = "NYK" Or idPrefix = "NSI" Or idPrefix = "NMW" Or idPrefix = "NB7")
                              
    Debug.Print "[ROM] " & g_RomInfo.Title & " | ID=" & g_RomInfo.GameID & _
                " | CIC=" & g_RomInfo.CicType & " (Seed=0x" & Hex$(g_RomInfo.cicSeed) & ")" & _
                " | Size=" & (fLen \ 1048576) & "MB | SRAM=" & g_RomInfo.UseSRAM

    LoadN64Rom = True
End Function

' IPL3(0x40 ~ 0xFFF, 4032바이트) 표준 CRC32로 CIC 칩 정확 판별
Private Sub DetectCicChip()
    Dim crc As Long
    crc = CalcCRC32(g_ROM, &H40&, &HFC0&)
     
    g_RomInfo.CicCrc32 = crc
    
    Select Case crc
        Case &H6170A4A1 ' CIC-6101 (Star Fox 64)
            g_RomInfo.CicType = 6101
            g_RomInfo.cicSeed = &H3F&
        Case &H90BB6CB5 ' CIC-6102 / 7101 (SM64 등 표준)
            g_RomInfo.CicType = 6102
            g_RomInfo.cicSeed = &H3F&
        Case &HB050EE0  ' CIC-6103 / 7103 (Paper Mario, Banjo 등)
            g_RomInfo.CicType = 6103
            g_RomInfo.cicSeed = &H78&
        Case &H98BC2C86 ' CIC-6105 / 7105 (젤다의 전설 OoT / MM 등)
            g_RomInfo.CicType = 6105
            g_RomInfo.cicSeed = &H91&
        Case &HACC8580A ' CIC-6106 / 7106 (F-Zero X 등)
            g_RomInfo.CicType = 6106
            g_RomInfo.cicSeed = &H85&
        Case Else
            ' 미지정 IPL3일 경우 타이틀/ID 기반 보조 판별
            If left$(g_RomInfo.GameID, 3) = "CZL" Or left$(g_RomInfo.GameID, 3) = "NZS" Then
                g_RomInfo.CicType = 6105
                g_RomInfo.cicSeed = &H91&
            Else
                g_RomInfo.CicType = 6102
                g_RomInfo.cicSeed = &H3F&
            End If
    End Select
End Sub

