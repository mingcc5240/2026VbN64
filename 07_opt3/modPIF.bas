Attribute VB_Name = "modPIF"
Option Explicit

' --- SDL2 스캔코드 상수 (한/영 입력기와 무관하게 물리 키 인식) ---
Public Const SC_A As Long = 4
Public Const SC_C As Long = 6
Public Const SC_D As Long = 7
Public Const SC_E As Long = 8
Public Const SC_F As Long = 9
Public Const SC_G As Long = 10
Public Const SC_H As Long = 11
Public Const SC_I As Long = 12
Public Const SC_J As Long = 13
Public Const SC_K As Long = 14
Public Const SC_L As Long = 15
Public Const SC_Q As Long = 20
Public Const SC_S As Long = 22
Public Const SC_T As Long = 23
Public Const SC_W As Long = 26
Public Const SC_X As Long = 27
Public Const SC_Z As Long = 29
Public Const SC_RETURN As Long = 40
Public Const SC_ESCAPE As Long = 41
Public Const SC_F1 As Long = 58
Public Const SC_F2 As Long = 59
Public Const SC_RIGHT As Long = 79
Public Const SC_LEFT As Long = 80
Public Const SC_DOWN As Long = 81
Public Const SC_UP As Long = 82

' --- 4Kbit EEPROM (512바이트 = 64블록 x 8바이트, SM64 표준) ---
Public g_EEPROM(0 To 2047) As Byte
Public g_EEPROM_Path As String
Public g_EEPROM_Dirty As Boolean
Public g_PIF_PacketCount As Long

' --- 키보드 상태 및 N64 1P 컨트롤러 상태 ---
Private m_KeyDown(0 To 255) As Boolean
Public g_PadBtnHi As Byte
Public g_PadBtnLo As Byte
Public g_PadStickX As Long
Public g_PadStickY As Long
Public Const SC_F3 As Long = 60
Public Const SC_F4 As Long = 61

Public Sub PIF_Reset()
    Dim i As Long
    For i = 0 To 2047
        g_EEPROM(i) = &HFF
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
    Dim ff As Integer, needLen As Long
    g_EEPROM_Path = filePath
    If Dir$(filePath) = "" Then Exit Sub

    If g_RomInfo.UseEEPROM16K Then needLen = 2048 Else needLen = 512
    ff = FreeFile
    Open filePath For Binary Access Read As #ff
    If LOF(ff) >= needLen Then
        If needLen = 2048 Then
            Get #ff, 1, g_EEPROM
        Else
            Dim tmp512(0 To 511) As Byte, i As Long
            Get #ff, 1, tmp512
            For i = 0 To 511: g_EEPROM(i) = tmp512(i): Next i
        End If
    End If
    Close #ff
End Sub




''
Public Sub PIF_SaveEEPROM()
    Dim ff As Integer, i As Long
    Dim tmp512(0 To 511) As Byte
    If Not g_EEPROM_Dirty Or Len(g_EEPROM_Path) = 0 Then Exit Sub

    On Error GoTo SaveErr
    ff = FreeFile
    Open g_EEPROM_Path For Binary Access Write As #ff
    If g_RomInfo.UseEEPROM16K Then
        Put #ff, 1, g_EEPROM
    Else
        For i = 0 To 511: tmp512(i) = g_EEPROM(i): Next i
        Put #ff, 1, tmp512
    End If
    Close #ff
    g_EEPROM_Dirty = False
    Exit Sub
SaveErr:
    On Error Resume Next
    If ff <> 0 Then Close #ff
End Sub

''
Public Sub Input_HandleKeyEvent(ByVal scancode As Long, ByVal isDown As Boolean)
    If scancode >= 0 And scancode <= 255 Then
        m_KeyDown(scancode) = isDown
        Input_UpdatePadState
    End If
End Sub

Public Sub Input_ClearKeys()
    Erase m_KeyDown
    Input_UpdatePadState
End Sub

Public Sub Input_HandleVBKey(ByVal KeyCode As Long, ByVal isDown As Boolean)
    Dim sc As Long
    sc = -1
    Select Case KeyCode
        Case vbKeyX: sc = SC_X
        Case vbKeyC: sc = SC_C
        Case vbKeyZ: sc = SC_Z
        Case vbKeyReturn: sc = SC_RETURN
        Case vbKeyT: sc = SC_T
        Case vbKeyG: sc = SC_G
        Case vbKeyF: sc = SC_F
        Case vbKeyH: sc = SC_H
        Case vbKeyQ: sc = SC_Q
        Case vbKeyE: sc = SC_E
        Case vbKeyW: sc = SC_W
        Case vbKeyS: sc = SC_S
        Case vbKeyA: sc = SC_A
        Case vbKeyD: sc = SC_D
        Case vbKeyI: sc = SC_I
        Case vbKeyK: sc = SC_K
        Case vbKeyJ: sc = SC_J
        Case vbKeyL: sc = SC_L
        Case vbKeyRight: sc = SC_RIGHT
        Case vbKeyLeft: sc = SC_LEFT
        Case vbKeyUp: sc = SC_UP
        Case vbKeyDown: sc = SC_DOWN
    End Select
    If sc >= 0 Then Input_HandleKeyEvent sc, isDown
End Sub

Private Sub Input_UpdatePadState()
    Dim bHi As Long, bLo As Long
    Dim sx As Long, sy As Long

    ' Byte 0: A(7), B(6), Z(5), Start(4), D-Up(3), D-Down(2), D-Left(1), D-Right(0)
    If m_KeyDown(SC_X) Then bHi = bHi Or &H80&      ' A
    If m_KeyDown(SC_C) Then bHi = bHi Or &H40&      ' B
    If m_KeyDown(SC_Z) Then bHi = bHi Or &H20&      ' Z (Z-타겟팅 / 앉기)
    If m_KeyDown(SC_RETURN) Then bHi = bHi Or &H10& ' Start
    If m_KeyDown(SC_T) Then bHi = bHi Or &H8&       ' D-Up
    If m_KeyDown(SC_G) Then bHi = bHi Or &H4&       ' D-Down
    If m_KeyDown(SC_F) Then bHi = bHi Or &H2&       ' D-Left
    If m_KeyDown(SC_H) Then bHi = bHi Or &H1&       ' D-Right

    ' Byte 1: 0(7), 0(6), L(5), R(4), C-Up(3), C-Down(2), C-Left(1), C-Right(0)
    If m_KeyDown(SC_Q) Then bLo = bLo Or &H20&      ' L
    If m_KeyDown(SC_E) Then bLo = bLo Or &H10&      ' R (방패 / 카메라)
    If m_KeyDown(SC_W) Or m_KeyDown(SC_I) Then bLo = bLo Or &H8&   ' C-Up
    If m_KeyDown(SC_S) Or m_KeyDown(SC_K) Then bLo = bLo Or &H4&   ' C-Down
    If m_KeyDown(SC_A) Or m_KeyDown(SC_J) Then bLo = bLo Or &H2&   ' C-Left
    If m_KeyDown(SC_D) Or m_KeyDown(SC_L) Then bLo = bLo Or &H1&   ' C-Right

    ' 아날로그 스틱 (-80 ~ +80)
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

    ' CIC-6105 챌린지-응답 요청 (젤다 OoT 필수 보안 체크)
    If (ctrl And &H2&) <> 0 Then
        PIF_Challenge6105
        g_PIF_RAM(63) = 0
        Exit Sub
    End If

    If (ctrl And &H8&) <> 0 Then
        g_PIF_RAM(63) = 0
        Exit Sub
    End If

    If (ctrl And &H20&) <> 0 Then
        g_PIF_RAM(63) = g_PIF_RAM(63) Or &H80&
        Exit Sub
    End If

    If (ctrl And &H1&) <> 0 Then
        PIF_ProcessJoybus True
        g_PIF_RAM(63) = 0
    End If
End Sub

' --- SI_PIF_ADDR_RD64B (PIF RAM -> RDRAM) 직전 호출 ---
Public Sub PIF_OnRead64B()
    PIF_ProcessJoybus False
End Sub

' --- X-Scale CIC-NUS-6105 챌린지-응답 계산 (젤다 OoT / MM 필수) ---
Private Sub PIF_Challenge6105()
    Dim lut0(0 To 15) As Long
    Dim lut1(0 To 15) As Long
    Dim chl(0 To 29) As Long
    Dim rsp(0 To 29) As Long
    Dim i As Long, key As Long, useLut1 As Boolean
    Dim r As Long, sgn1 As Long, mag As Long, modV As Long

    lut0(0) = &H4&:  lut0(1) = &H7&:  lut0(2) = &HA&:  lut0(3) = &H7&
    lut0(4) = &HE&:  lut0(5) = &H5&:  lut0(6) = &HE&:  lut0(7) = &H1&
    lut0(8) = &HC&:  lut0(9) = &HF&:  lut0(10) = &H8&: lut0(11) = &HF&
    lut0(12) = &H6&: lut0(13) = &H3&: lut0(14) = &H6&: lut0(15) = &H9&

    lut1(0) = &H4&:  lut1(1) = &H1&:  lut1(2) = &HA&:  lut1(3) = &H7&
    lut1(4) = &HE&:  lut1(5) = &H5&:  lut1(6) = &HE&:  lut1(7) = &H1&
    lut1(8) = &HC&:  lut1(9) = &H9&:  lut1(10) = &H8&: lut1(11) = &H5&
    lut1(12) = &H6&: lut1(13) = &H3&: lut1(14) = &HC&: lut1(15) = &H9&

    ' PIF RAM 0x30..0x3E -> 30개 니블로 분해
    For i = 0 To 14
        chl(i * 2) = (CLng(g_PIF_RAM(&H30& + i)) \ 16&) And &HF&
        chl(i * 2 + 1) = CLng(g_PIF_RAM(&H30& + i)) And &HF&
    Next i

    key = &HB&
    useLut1 = False

    ' 28개 니블 응답 생성 (마지막 2니블 rsp(28..29) = 0)
    For i = 0 To 27
        r = (key + 5& * chl(i)) And &HF&
        rsp(i) = r
        If useLut1 Then key = lut1(r) Else key = lut0(r)

        sgn1 = (r \ 8&) And 1&
        If sgn1 = 1& Then mag = (Not r) And 7& Else mag = r And 7&
        If (mag Mod 3&) = 1& Then modV = sgn1 Else modV = 1& - sgn1

        If useLut1 Then
            If r = &H1& Or r = &H9& Then modV = 1&
            If r = &HB& Or r = &HE& Then modV = 0&
        End If
        useLut1 = (modV = 1&)
    Next i

    g_PIF_RAM(&H2E&) = 0
    g_PIF_RAM(&H2F&) = 0
    For i = 0 To 14
        g_PIF_RAM(&H30& + i) = CByte((rsp(i * 2) * 16&) Or rsp(i * 2 + 1))
    Next i
End Sub

' --- Joybus 64바이트 패킷 파서 ---
Private Sub PIF_ProcessJoybus(ByVal allowWrite As Boolean)
    Dim i As Long
    Dim channel As Long
    Dim tx As Long, rx As Long
    Dim txLen As Long, rxLen As Long
    Dim cmdOff As Long, rxOff As Long
    Dim cmd As Long

    i = 0
    channel = 0
    g_PIF_PacketCount = g_PIF_PacketCount + 1

    Do While i < 63
        tx = g_PIF_RAM(i)

        If tx = &HFE& Then
            Exit Do
        ElseIf tx = &HFF& Or tx = &HFD& Then
            i = i + 1
        ElseIf tx = 0& Then
            channel = channel + 1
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
                    Case 1, 2, 3 ' 2P~4P 미연결
                        g_PIF_RAM(i + 1) = CByte(rx Or &H80&)
                    Case 4 ' 카트리지 EEPROM (SRAM 게임에서는 미응답 처리)
                        If g_RomInfo.UseSRAM Then
                            g_PIF_RAM(i + 1) = CByte(rx Or &H80&)
                        Else
                            HandleEEPROM cmd, cmdOff, rxOff, txLen, rxLen, i + 1, allowWrite
                        End If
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

        Case Else ' 컨트롤러 팩 미장착
            g_PIF_RAM(rxByteIdx) = CByte(g_PIF_RAM(rxByteIdx) Or &H80&)
    End Select
End Sub

Private Sub HandleEEPROM(ByVal cmd As Long, ByVal cmdOff As Long, ByVal rxOff As Long, _
                         ByVal txLen As Long, ByVal rxLen As Long, ByVal rxByteIdx As Long, _
                         ByVal allowWrite As Boolean)
    Dim blk As Long, blkMask As Long, baseOff As Long, k As Long

    If g_RomInfo.UseEEPROM16K Then blkMask = &HFF& Else blkMask = &H3F&

    Select Case cmd
        Case &H0&, &HFF& ' 4Kbit(00 80 00) / 16Kbit(00 C0 00)
            If rxLen >= 3 Then
                g_PIF_RAM(rxOff) = &H0
                If g_RomInfo.UseEEPROM16K Then g_PIF_RAM(rxOff + 1) = &HC0 Else g_PIF_RAM(rxOff + 1) = &H80
                g_PIF_RAM(rxOff + 2) = &H0
            End If

        Case &H4& ' Read Block (8바이트)
            If txLen >= 2 And rxLen >= 8 Then
                blk = g_PIF_RAM(cmdOff + 1) And blkMask
                baseOff = blk * 8
                For k = 0 To 7
                    g_PIF_RAM(rxOff + k) = g_EEPROM(baseOff + k)
                Next k
            End If

        Case &H5& ' Write Block (8바이트)
            If txLen >= 10 Then
                If allowWrite Then
                    blk = g_PIF_RAM(cmdOff + 1) And blkMask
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
