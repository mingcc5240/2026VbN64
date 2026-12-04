Attribute VB_Name = "modPIF"
Option Explicit

' --- SDL2 스캔코드 상수 (한/영 입력기와 무관하게 물리 키 인식) ---
Public Const SC_A As Long = 4
Public Const SC_C As Long = 6
Public Const SC_D As Long = 7
Public Const SC_E As Long = 8
Public Const SC_I As Long = 12
Public Const SC_J As Long = 13
Public Const SC_K As Long = 14
Public Const SC_L As Long = 15
Public Const SC_Q As Long = 20
Public Const SC_S As Long = 22
Public Const SC_W As Long = 26
Public Const SC_X As Long = 27
Public Const SC_Z As Long = 29
Public Const SC_RETURN As Long = 40
Public Const SC_ESCAPE As Long = 41
Public Const SC_RIGHT As Long = 79
Public Const SC_LEFT As Long = 80
Public Const SC_DOWN As Long = 81
Public Const SC_UP As Long = 82

' --- 4Kbit EEPROM (512바이트 = 64블록 x 8바이트, SM64 표준) ---
Public g_EEPROM(0 To 511) As Byte
Public g_EEPROM_Path As String
Public g_EEPROM_Dirty As Boolean
Public g_PIF_PacketCount As Long

' --- 키보드 상태 및 N64 1P 컨트롤러 상태 ---
Private m_KeyDown(0 To 255) As Boolean
Public g_PadBtnHi As Byte
Public g_PadBtnLo As Byte
Public g_PadStickX As Long
Public g_PadStickY As Long
Public Const SC_F1 As Long = 58
Public Const SC_F2 As Long = 59

Public Sub PIF_Reset()
    Dim i As Long
    For i = 0 To 511
        g_EEPROM(i) = &HFF ' 미초기화 EEPROM 기본값은 0xFF
    Next i
    Erase m_KeyDown
    g_PadBtnHi = 0
    g_PadBtnLo = 0
    g_PadStickX = 0
    g_PadStickY = 0
    g_EEPROM_Dirty = False
    g_PIF_PacketCount = 0
End Sub

Public Sub PIF_LoadEEPROM(ByVal filePath As String)
    Dim ff As Integer
    g_EEPROM_Path = filePath
    If Dir$(filePath) = "" Then Exit Sub

    ff = FreeFile
    Open filePath For Binary Access Read As #ff
    If LOF(ff) >= 512 Then
        Get #ff, 1, g_EEPROM
    End If
    Close #ff
End Sub

Public Sub PIF_SaveEEPROM()
    Dim ff As Integer
    If Not g_EEPROM_Dirty Or Len(g_EEPROM_Path) = 0 Then Exit Sub

    ff = FreeFile
    Open g_EEPROM_Path For Binary Access Write As #ff
    Put #ff, 1, g_EEPROM
    Close #ff
    g_EEPROM_Dirty = False
End Sub

' --- SDL2 키 이벤트를 N64 컨트롤러 상태로 갱신 ---
Public Sub Input_HandleKeyEvent(ByVal scancode As Long, ByVal isDown As Boolean)
    If scancode >= 0 And scancode <= 255 Then
        m_KeyDown(scancode) = isDown
        Input_UpdatePadState
    End If
End Sub

Private Sub Input_UpdatePadState()
    Dim bHi As Long, bLo As Long
    Dim sx As Long, sy As Long

    ' Byte 0: A(7), B(6), Z(5), Start(4), D-Up(3), D-Down(2), D-Left(1), D-Right(0)
    If m_KeyDown(SC_X) Then bHi = bHi Or &H80&      ' A (점프)
    If m_KeyDown(SC_C) Then bHi = bHi Or &H40&      ' B (펀치/다이브)
    If m_KeyDown(SC_Z) Then bHi = bHi Or &H20&      ' Z (앉기/엉덩이 찍기)
    If m_KeyDown(SC_RETURN) Then bHi = bHi Or &H10& ' Start

    ' Byte 1: 0(7), 0(6), L(5), R(4), C-Up(3), C-Down(2), C-Left(1), C-Right(0)
    If m_KeyDown(SC_Q) Then bLo = bLo Or &H20&      ' L
    If m_KeyDown(SC_E) Then bLo = bLo Or &H10&      ' R (카메라)
    If m_KeyDown(SC_W) Or m_KeyDown(SC_I) Then bLo = bLo Or &H8&   ' C-Up
    If m_KeyDown(SC_S) Or m_KeyDown(SC_K) Then bLo = bLo Or &H4&   ' C-Down
    If m_KeyDown(SC_A) Or m_KeyDown(SC_J) Then bLo = bLo Or &H2&   ' C-Left
    If m_KeyDown(SC_D) Or m_KeyDown(SC_L) Then bLo = bLo Or &H1&   ' C-Right

    ' 아날로그 스틱 (-80 ~ +80: N64 실기 최대 기울기 범위)
    If m_KeyDown(SC_RIGHT) Then sx = sx + 80&
    If m_KeyDown(SC_LEFT) Then sx = sx - 80&
    If m_KeyDown(SC_UP) Then sy = sy + 80&
    If m_KeyDown(SC_DOWN) Then sy = sy - 80&

    g_PadBtnHi = CByte(bHi)
    g_PadBtnLo = CByte(bLo)
    g_PadStickX = sx
    g_PadStickY = sy
End Sub

' --- SI_PIF_ADDR_WR64B (RDRAM -> PIF RAM) 직후 호출 ---
Public Sub PIF_OnWrite64B()
    Dim ctrl As Long
    ctrl = g_PIF_RAM(63)

    If (ctrl And &H8&) <> 0 Then
        ' 부트 종료 ACK
        g_PIF_RAM(63) = 0
        Exit Sub
    End If

    If (ctrl And &H1&) <> 0 Then
        PIF_ProcessJoybus True
        g_PIF_RAM(63) = 0
    End If
End Sub

' --- SI_PIF_ADDR_RD64B (PIF RAM -> RDRAM) 직전 호출 ---
Public Sub PIF_OnRead64B()
    ' 최신 컨트롤러 입력 및 읽기 응답 갱신 (EEPROM 쓰기는 중복 실행 방지)
    PIF_ProcessJoybus False
End Sub

' --- Joybus 64바이트 패킷 파서 (Mupen64Plus / dgb-n64 프로토콜 준수) ---
Private Sub PIF_ProcessJoybus(ByVal allowWrite As Boolean)
    Dim i As Long
    Dim channel As Long
    Dim tx As Long, rx As Long
    Dim txLen As Long, rxLen As Long
    Dim cmdOff As Long, rxOff As Long
    Dim cmd As Long, blk As Long, k As Long

    i = 0
    channel = 0
    g_PIF_PacketCount = g_PIF_PacketCount + 1

    Do While i < 63
        tx = g_PIF_RAM(i)

        If tx = &HFE& Then
            Exit Do ' 패킷 종료
        ElseIf tx = &HFF& Or tx = &HFD& Then
            i = i + 1 ' 패딩 / 리셋 마커
        ElseIf tx = 0& Then
            channel = channel + 1 ' 채널 스킵
            i = i + 1
        Else
            If i + 1 >= 63 Then Exit Do
            txLen = tx And &H3F&
            rx = g_PIF_RAM(i + 1)
            rxLen = rx And &H3F&

            cmdOff = i + 2
            rxOff = i + 2 + txLen
            If rxOff + rxLen > 63 Then Exit Do

            If txLen > 0 Then
                cmd = g_PIF_RAM(cmdOff)
                Select Case channel
                    Case 0 ' 1P 표준 컨트롤러
                        HandleController0 cmd, cmdOff, rxOff, txLen, rxLen, i + 1
                    Case 1, 2, 3 ' 2P~4P 미연결 (Bit 7 = No Response)
                        g_PIF_RAM(i + 1) = CByte(rx Or &H80&)
                    Case 4 ' 카트리지 4Kbit EEPROM
                        HandleEEPROM cmd, cmdOff, rxOff, txLen, rxLen, i + 1, allowWrite
                    Case Else
                        g_PIF_RAM(i + 1) = CByte(rx Or &H80&)
                End Select
            End If

            channel = channel + 1
            i = rxOff + rxLen
        End If
    Loop
End Sub

Private Sub HandleController0(ByVal cmd As Long, ByVal cmdOff As Long, ByVal rxOff As Long, _
                              ByVal txLen As Long, ByVal rxLen As Long, ByVal rxByteIdx As Long)
    Select Case cmd
        Case &H0&, &HFF& ' Status / Reset -> 표준 컨트롤러(0x0500), 팩 미장착(0x02)
            If rxLen >= 3 Then
                g_PIF_RAM(rxOff) = &H5
                g_PIF_RAM(rxOff + 1) = &H0
                g_PIF_RAM(rxOff + 2) = &H2
            End If

        Case &H1& ' Read Button & Analog Stick (4바이트)
            If rxLen >= 4 Then
                g_PIF_RAM(rxOff) = g_PadBtnHi
                g_PIF_RAM(rxOff + 1) = g_PadBtnLo
                g_PIF_RAM(rxOff + 2) = CByte(g_PadStickX And &HFF&)
                g_PIF_RAM(rxOff + 3) = CByte(g_PadStickY And &HFF&)
            End If

        Case Else ' 컨트롤러 팩 미지원
            g_PIF_RAM(rxByteIdx) = CByte(g_PIF_RAM(rxByteIdx) Or &H80&)
    End Select
End Sub

Private Sub HandleEEPROM(ByVal cmd As Long, ByVal cmdOff As Long, ByVal rxOff As Long, _
                         ByVal txLen As Long, ByVal rxLen As Long, ByVal rxByteIdx As Long, _
                         ByVal allowWrite As Boolean)
    Dim blk As Long, baseOff As Long, k As Long

    Select Case cmd
        Case &H0&, &HFF& ' EEPROM 상태 -> 4Kbit (0x00 0x80 0x00)
            If rxLen >= 3 Then
                g_PIF_RAM(rxOff) = &H0
                g_PIF_RAM(rxOff + 1) = &H80
                g_PIF_RAM(rxOff + 2) = &H0
            End If

        Case &H4& ' Read Block (8바이트)
            If txLen >= 2 And rxLen >= 8 Then
                blk = g_PIF_RAM(cmdOff + 1) And &H3F&
                baseOff = blk * 8
                For k = 0 To 7
                    g_PIF_RAM(rxOff + k) = g_EEPROM(baseOff + k)
                Next k
            End If

        Case &H5& ' Write Block (8바이트)
            If txLen >= 10 Then
                If allowWrite Then
                    blk = g_PIF_RAM(cmdOff + 1) And &H3F&
                    baseOff = blk * 8
                    For k = 0 To 7
                        g_EEPROM(baseOff + k) = g_PIF_RAM(cmdOff + 2 + k)
                    Next k
                    g_EEPROM_Dirty = True
                End If
                If rxLen >= 1 Then g_PIF_RAM(rxOff) = 0
            End If

        Case Else
            g_PIF_RAM(rxByteIdx) = CByte(g_PIF_RAM(rxByteIdx) Or &H80&)
    End Select
End Sub

