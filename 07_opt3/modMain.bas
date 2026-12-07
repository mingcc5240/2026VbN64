Attribute VB_Name = "modMain"
Option Explicit

Private Declare Function QueryPerformanceCounter Lib "kernel32.dll" (ByRef lpPerformanceCount As Currency) As Long
Private Declare Function QueryPerformanceFrequency Lib "kernel32.dll" (ByRef lpFrequency As Currency) As Long
Private Declare Function GetTickCount Lib "kernel32.dll" () As Long

Public g_AppRunning As Boolean
Public g_RomLoaded As Boolean
Public g_EmuPaused As Boolean
Public g_Limit60FPS As Boolean
Public g_ResetFramePacing As Boolean
Public g_DebugOpen As Boolean
Public g_CurrentRomPath As String


Private m_StatusUntilTick As Long


Public g_SaveSlot As Long
Private m_StatusMsg As String
Private m_StatusStartTick As Long
Private m_StatusDurationMs As Long

' --- 32비트 GetTickCount 래핑 안전 경과 시간(ms) 계산 ---
Private Function ElapsedTicks(ByVal nowTick As Long, ByVal startTick As Long) As Long
#If NATIVE_FAST Then
    ElapsedTicks = nowTick - startTick
#Else
    ElapsedTicks = SubU32(nowTick, startTick)
#End If
End Function

Public Sub Emu_SetStatusMessage(ByVal msg As String, Optional ByVal durationMs As Long = 2000&)
    m_StatusMsg = msg
    m_StatusStartTick = GetTickCount()
    m_StatusDurationMs = durationMs
    If g_RomLoaded Then
        frmMain.Caption = "VB6-N64 | " & g_RomInfo.Title & " | [" & msg & "]"
    Else
        frmMain.Caption = "VB6-N64 | [" & msg & "]"
    End If
End Sub

'Public Sub Emu_SetStatusMessage(ByVal msg As String, Optional ByVal durationMs As Long = 2000&)
'    m_StatusMsg = msg
'    m_StatusUntilTick = SDL2_GetTicks() + durationMs
'    If g_RomLoaded Then
'        frmMain.Caption = "VB6-N64 | " & g_RomInfo.Title & " | [" & msg & "]"
'    Else
'        frmMain.Caption = "VB6-N64 | [" & msg & "]"
'    End If
'End Sub

Public Sub Emu_SaveStateSlot()
    Dim errMsg As String
    If Not g_RomLoaded Then Exit Sub
    If SaveState_Save(g_CurrentRomPath, g_SaveSlot, errMsg) Then
        Emu_SetStatusMessage "슬롯 " & CStr(g_SaveSlot) & " 저장 완료 (VI:" & g_VI_FrameCount & ")"
    Else
        Emu_SetStatusMessage "슬롯 " & CStr(g_SaveSlot) & " 저장 실패: " & errMsg
    End If
End Sub

Public Sub Emu_LoadStateSlot()
    Dim errMsg As String
    If Not g_RomLoaded Then Exit Sub
    If SaveState_Load(g_CurrentRomPath, g_SaveSlot, errMsg) Then
        Emu_SetStatusMessage "슬롯 " & CStr(g_SaveSlot) & " 로드 완료 (VI:" & g_VI_FrameCount & ")"
        If g_DebugOpen Then frmDebug.RefreshDebugView
    Else
        Emu_SetStatusMessage "슬롯 " & CStr(g_SaveSlot) & " 로드 실패: " & errMsg
    End If
End Sub

Public Sub Emu_CycleSaveSlot()
    g_SaveSlot = (g_SaveSlot + 1&) Mod 10&
    frmMain.UpdateSlotMenuChecks
    Emu_SetStatusMessage "활성 슬롯 -> " & CStr(g_SaveSlot), 1500
End Sub

Public Sub Emu_SelectSaveSlot(ByVal slot As Long)
    If slot < 0 Or slot > 9 Then Exit Sub
    g_SaveSlot = slot
    frmMain.UpdateSlotMenuChecks
    Emu_SetStatusMessage "활성 슬롯 -> " & CStr(g_SaveSlot), 1500
End Sub

Private Function ResolveInitialRomPath() As String
    Dim arg As String
    Dim candidates(0 To 7) As String
    Dim i As Long, f As String

    arg = Trim$(Command$)
    If left$(arg, 1) = """" And right$(arg, 1) = """" And Len(arg) > 2 Then
        arg = Mid$(arg, 2, Len(arg) - 2)
    End If
    If Len(arg) > 0 Then
        If Dir$(arg) <> "" Then
            ResolveInitialRomPath = arg
            Exit Function
        End If
    End If

    candidates(0) = App.path & "\sm64.z64"
    candidates(1) = App.path & "\sm64.n64"
    candidates(2) = App.path & "\oot.z64"
    candidates(3) = App.path & "\oot.n64"
    candidates(4) = App.path & "\waverace.z64"
    candidates(5) = App.path & "\rr64.z64"
    candidates(6) = App.path & "\zelda.z64"
    candidates(7) = App.path & "\sm64.v64"

    For i = 0 To 7
        If Dir$(candidates(i)) <> "" Then
            ResolveInitialRomPath = candidates(i)
            Exit Function
        End If
    Next i

    f = Dir$(App.path & "\*.z64")
    If Len(f) = 0 Then f = Dir$(App.path & "\*.n64")
    If Len(f) = 0 Then f = Dir$(App.path & "\*.v64")
    If Len(f) > 0 Then ResolveInitialRomPath = App.path & "\" & f
End Function

Private Function MakeSavePath(ByVal romPath As String, ByVal newExt As String) As String
    Dim dotPos As Long
    dotPos = InStrRev(romPath, ".")
    If dotPos > InStrRev(romPath, "\") Then
        MakeSavePath = left$(romPath, dotPos - 1) & newExt
    Else
        MakeSavePath = romPath & newExt
    End If
End Function

Public Sub Emu_SaveCurrentData()
    If Not g_RomLoaded Then Exit Sub
    If g_RomInfo.UseSRAM Then
        SRAM_Save
    Else
        PIF_SaveEEPROM
    End If
End Sub

Public Function Emu_LoadAndBootRom(ByVal romPath As String) As Boolean
    Emu_SaveCurrentData
    SDL2_ClearQueuedAudio

    If Not LoadN64Rom(romPath) Then Exit Function
    If Not BootN64_HLE() Then Exit Function

    CPU_Reset
    PIF_Reset
    SRAM_Reset
    If g_RomInfo.UseSRAM Then
        SRAM_Load MakeSavePath(romPath, ".sra")
    Else
        PIF_LoadEEPROM MakeSavePath(romPath, ".eep")
    End If

    RSP_Reset
    AudioHLE_Reset
    F3D_Reset
    VI_Reset

    glClearColor 0!, 0!, 0!, 1!
    glClear GL_COLOR_BUFFER_BIT Or GL_DEPTH_BUFFER_BIT
    WGL_SwapBuffers

    g_CurrentRomPath = romPath
    g_RomLoaded = True
    g_ResetFramePacing = True
    m_StatusMsg = ""
    frmMain.Caption = "VB6-N64 | " & g_RomInfo.Title & " (CIC-" & g_RomInfo.CicType & ")"
    Emu_LoadAndBootRom = True
End Function

Public Sub Main()
    Dim initRom As String
    Dim lastStatTick As Long, lastDbgTick As Long, lastEventTick As Long
    Dim nowTick As Long, statElapsed As Long
    Dim framesSinceStat As Long
    Dim fps As Single
    Dim ucodeTag As String

    Dim perfFreq As Currency, nextFramePerf As Currency, nowPerf As Currency
    Dim freqDbl As Double, targetFps As Double, remMs As Double, lateMs As Double
    Dim useQPC As Boolean
    Dim nextFrameTick As Double, nowTickDbl As Double, waitMs As Long

    Math64_Init

    ' 1. SDL2 오디오 전용 초기화
    If Not SDL2_LoadLibrary() Then
        MsgBox "32비트 SDL2.dll을 실행 폴더(" & App.path & ")에 배치해주세요.", vbCritical
        Exit Sub
    End If
    If Not SDL2_InitAudioOnly(32000) Then
        MsgBox "SDL2 오디오 초기화 실패", vbCritical
        SDL2_Shutdown
        Exit Sub
    End If

    ' 2. VB6 메인 폼 표시 및 WGL OpenGL 컨텍스트 생성
    Load frmMain
    frmMain.Show
    frmMain.SetClientResolution 640, 480, 0
    g_SaveSlot = 0&
    frmMain.UpdateSlotMenuChecks

    If Not WGL_CreateContext(frmMain.picScreen.hdc, frmMain.picScreen.ScaleWidth, frmMain.picScreen.ScaleHeight) Then
        MsgBox "WGL OpenGL 컨텍스트 생성 실패", vbCritical
        Unload frmMain
        SDL2_Shutdown
        Exit Sub
    End If

    F3D_Reset
    g_AudioMuted = False
    g_Limit60FPS = True
    g_EmuPaused = False
    g_RomLoaded = False

    ' 3. 초기 롬 자동 로드
    initRom = ResolveInitialRomPath()
    If Len(initRom) > 0 Then
        Emu_LoadAndBootRom initRom
    Else
        frmMain.Caption = "VB6-N64 | [파일 -> 롬 파일 열기] 또는 롬 파일을 드래그 앤 드롭하세요"
    End If

    useQPC = (QueryPerformanceFrequency(perfFreq) <> 0) And (CDbl(perfFreq) > 0#)
    If useQPC Then
        freqDbl = CDbl(perfFreq)
        QueryPerformanceCounter nextFramePerf
    End If

    lastStatTick = GetTickCount()
    lastDbgTick = lastStatTick
    lastEventTick = lastStatTick
    nextFrameTick = U32ToDbl(lastStatTick)
    g_AppRunning = True

    Do While g_AppRunning
        If g_ResetFramePacing Then
            If useQPC Then
                QueryPerformanceCounter nextFramePerf
            Else
                nextFrameTick = U32ToDbl(GetTickCount())
            End If
            g_ResetFramePacing = False
        End If

        If g_RomLoaded And (Not g_EmuPaused) Then
            VI_RunOneFrame

            If g_BP_Hit Then
                g_BP_Hit = False
                g_EmuPaused = True
                frmMain.mnuPause.Checked = True
                SDL2_ClearQueuedAudio
                If Not g_DebugOpen Then
                    g_DebugOpen = True
                    frmDebug.Show vbModeless
                    frmMain.mnuShowDebug.Checked = True
                End If
                frmDebug.OnBreakpointHit
            Else
                If (g_VI_FrameCount Mod 120&) = 0& Then
                    Emu_SaveCurrentData
                End If
            End If

            framesSinceStat = framesSinceStat + 1

            If g_FrameRendered Then
                WGL_SwapBuffers
                g_FrameRendered = False
            End If

            If g_Limit60FPS Then
                If useQPC Then
                    If g_VI_VSync > 600& Then targetFps = 50# Else targetFps = 59.94
                    nextFramePerf = nextFramePerf + CCur(freqDbl / targetFps)
                    QueryPerformanceCounter nowPerf
                    If nextFramePerf > nowPerf Then
                        remMs = (CDbl(nextFramePerf) - CDbl(nowPerf)) * 1000# / freqDbl
                        If remMs > 2# And remMs < 40# Then
                            SDL2_Delay CLng(Int(remMs - 1.5))
                        End If
                        Do
                            QueryPerformanceCounter nowPerf
                        Loop While nowPerf < nextFramePerf
                    Else
                        lateMs = (CDbl(nowPerf) - CDbl(nextFramePerf)) * 1000# / freqDbl
                        If lateMs > 50# Then nextFramePerf = nowPerf
                    End If
                Else
                    nextFrameTick = nextFrameTick + 16.68335
                    nowTickDbl = U32ToDbl(GetTickCount())
                    waitMs = CLng(nextFrameTick - nowTickDbl)
                    If waitMs > 1 And waitMs < 40 Then
                        SDL2_Delay waitMs
                    ElseIf waitMs < -50 Or waitMs > 1000 Then
                        nextFrameTick = nowTickDbl
                    End If
                End If
            End If
        Else
            SDL2_Delay 16
        End If

        nowTick = GetTickCount()

        ' 0.5초마다 타이틀 상태바 갱신 (상태 알림 유지 중에는 덮어쓰지 않음)
        statElapsed = ElapsedTicks(nowTick, lastStatTick)
        If statElapsed >= 500& Then
            fps = CSng(framesSinceStat) * 1000! / CSng(statElapsed)
            If g_RomLoaded Then
                If Len(m_StatusMsg) = 0 Or ElapsedTicks(nowTick, m_StatusStartTick) >= m_StatusDurationMs Then
                    m_StatusMsg = ""
                    Select Case g_GfxUcode
                        Case UCODE_F3DEX2:  ucodeTag = "EX2"
                        Case UCODE_F3DEX:   ucodeTag = "EX1"
                        Case UCODE_F3DWRUS: ucodeTag = "WRUS"
                        Case Else:          ucodeTag = "F3D"
                    End Select

                    frmMain.Caption = "VB6-N64 [" & ucodeTag & " " & g_WinWidth & "x" & g_WinHeight & " S:" & g_SaveSlot & "] | VI:" & _
                        format$(fps, "0.0") & " | GFX:" & g_RSP_GfxCount & _
                        " | AUD:" & g_RSP_AudCount & " | Tri:" & g_F3D_TriCount & _
                        " | AQ:" & (SDL2_GetQueuedAudioBytes() \ 1024&) & "KB" & _
                        " | PC:" & Hex32(g_PC)
                End If
            End If
            framesSinceStat = 0
            lastStatTick = nowTick
        End If

        ' 디버거 창은 200ms(5Hz) 간격으로만 갱신해 60fps 성능 보존
        If g_DebugOpen Then
            If ElapsedTicks(nowTick, lastDbgTick) >= 200& Then
                If frmDebug.chkAuto.Value = 1 Then frmDebug.RefreshDebugView
                lastDbgTick = nowTick
            End If
        End If

        ' 16ms(약 60Hz) 간격으로만 DoEvents 실행 (F1 무제한 모드 메시지 펌프 부하 절감)
        If ElapsedTicks(nowTick, lastEventTick) >= 16& Then
            DoEvents
            lastEventTick = nowTick
        End If
    Loop

    Emu_SaveCurrentData
    If g_DebugOpen Then Unload frmDebug
    WGL_DestroyContext
    Unload frmMain
    SDL2_Shutdown
End Sub

Public Sub Emu_TogglePause()
    g_EmuPaused = Not g_EmuPaused
    frmMain.mnuPause.Checked = g_EmuPaused
    If g_EmuPaused Then
        SDL2_ClearQueuedAudio
    Else
        If g_BP_Enabled And (g_PC = g_BP_Addr) Then g_BP_SkipFirst = True
        g_ResetFramePacing = True
    End If
End Sub

Public Sub Emu_StepInstructions(ByVal count As Long)
    If Not g_RomLoaded Then Exit Sub
    g_EmuPaused = True
    frmMain.mnuPause.Checked = True
    SDL2_ClearQueuedAudio
    g_BP_Hit = False
    If g_BP_Enabled And (g_PC = g_BP_Addr) Then g_BP_SkipFirst = True
    CPU_RunSlice count
    If g_FrameRendered Then
        WGL_SwapBuffers
        g_FrameRendered = False
    End If
End Sub

Public Sub Emu_StepOneFrame()
    If Not g_RomLoaded Then Exit Sub
    g_EmuPaused = True
    frmMain.mnuPause.Checked = True
    SDL2_ClearQueuedAudio
    g_BP_Hit = False
    If g_BP_Enabled And (g_PC = g_BP_Addr) Then g_BP_SkipFirst = True
    VI_RunOneFrame
    If g_FrameRendered Then
        WGL_SwapBuffers
        g_FrameRendered = False
    End If
End Sub


' =============================================================================
' 안전 경로 유틸리티 및 F3 종합 진단 리포트 / DL 덤프 엔진
' =============================================================================
Public Function Emu_JoinPath(ByVal dirPath As String, ByVal fileName As String) As String
    If Len(dirPath) = 0 Then
        Emu_JoinPath = fileName
    ElseIf right$(dirPath, 1) = "\" Then
        Emu_JoinPath = dirPath & fileName
    Else
        Emu_JoinPath = dirPath & "\" & fileName
    End If
End Function

Public Function Emu_SanitizeFileTag(ByVal rawTag As String) As String
    Dim i As Long, ch As String, res As String
    rawTag = Trim$(rawTag)
    For i = 1 To Len(rawTag)
        ch = Mid$(rawTag, i, 1)
        If (ch >= "0" And ch <= "9") Or (ch >= "A" And ch <= "Z") Or _
           (ch >= "a" And ch <= "z") Or ch = "_" Or ch = "-" Then
            res = res & ch
        End If
    Next i
    If Len(res) = 0 Then res = "NOROM"
    Emu_SanitizeFileTag = res
End Function

Public Function Emu_OpenWritableTextFile(ByVal fileName As String, ByRef outPath As String, _
                                         ByRef outFF As Integer, Optional ByRef outErr As String = "") As Boolean
    Dim dirs(0 To 2) As String
    Dim slashPos As Long, i As Long, ff As Integer
    Dim lastErr As String

    ' 1순위: 실행 폴더(App.Path), 2순위: ROM 폴더, 3순위: TEMP 폴더
    dirs(0) = App.path
    If Len(g_CurrentRomPath) > 0 Then
        slashPos = InStrRev(g_CurrentRomPath, "\")
        If slashPos > 1 Then dirs(1) = left$(g_CurrentRomPath, slashPos - 1)
    End If
    dirs(2) = Environ$("TEMP")

    For i = 0 To 2
        If Len(dirs(i)) > 0 Then
            outPath = Emu_JoinPath(dirs(i), fileName)
            On Error Resume Next
            Err.Clear
            ff = FreeFile
            Open outPath For Output As #ff
            If Err.Number = 0 Then
                On Error GoTo 0
                outFF = ff
                Emu_OpenWritableTextFile = True
                Exit Function
            End If
            lastErr = Err.Description
            Close #ff
            On Error GoTo 0
        End If
    Next i

    outPath = ""
    outFF = 0
    If Len(lastErr) = 0 Then lastErr = "쓰기 가능한 폴더를 찾지 못했습니다."
    outErr = lastErr
End Function

Public Sub Emu_RequestDlDump()
    Dim savedPath As String, errMsg As String
    If Not g_RomLoaded Then
        Emu_SetStatusMessage "로드된 ROM이 없습니다.", 2000
        Exit Sub
    End If

    If g_EmuPaused And F3D_HasCapturedDL() Then
        If F3D_WriteDlDumpFile(savedPath, errMsg) Then
            Emu_SetStatusMessage "DL 덤프 완료: " & savedPath, 3000
            If g_DebugOpen Then frmDebug.SetStatusText "DL 덤프 저장 완료: " & savedPath
        Else
            Emu_SetStatusMessage "DL 덤프 실패: " & errMsg, 4000
            If g_DebugOpen Then frmDebug.SetStatusText "DL 덤프 실패: " & errMsg
        End If
    Else
        g_DumpNextDL = True
        Emu_SetStatusMessage "다음 프레임 DL 덤프 예약됨", 2000
        If g_DebugOpen Then frmDebug.SetStatusText "다음 프레임 DL 덤프 예약 (실행 재개 또는 1프레임 스텝 시 저장)"
    End If
End Sub

Public Function Emu_BuildTriageText() As String
    Dim s As String, i As Long, idx As Long, cnt As Long

    ' 1. 최근 비-인터럽트 CPU 예외
    s = "[1. 최근 CPU 예외 (비-인터럽트 누적=" & g_NonIntrExcCount & ", 인터럽트=" & g_IntrCount & ")]" & vbCrLf
    If g_ExcLogCount = 0 Then
        s = s & "  (발생 없음)" & vbCrLf
    Else
        cnt = g_ExcLogCount: If cnt > 16 Then cnt = 16
        For i = 0 To cnt - 1
            idx = (g_ExcLogCount - cnt + i) And 15&
            s = s & "  Exc=" & right$("0" & CStr(g_ExcLogCode(idx)), 2) & _
                " PC=" & Hex32(g_ExcLogPC(idx)) & _
                " BadVA=" & Hex32(g_ExcLogBadVAddr(idx)) & _
                " Stat=" & Hex32(g_ExcLogStatus(idx)) & vbCrLf
        Next i
    End If

    ' 2. 미구현 CPU Opcode
    s = s & vbCrLf & "[2. 미구현 CPU Opcode (누적=" & g_UnknownOpCount & ", 고유=" & g_UnkLogCount & ")]" & vbCrLf
    If g_UnkLogCount = 0 Then
        s = s & "  (발생 없음)" & vbCrLf
    Else
        For i = 0 To g_UnkLogCount - 1
            s = s & "  " & Hex32(g_UnkLogPC(i)) & " " & Hex32(g_UnkLogInst(i)) & _
                " x" & CStr(g_UnkLogHits(i)) & " | " & DisasmMIPS(g_UnkLogPC(i), g_UnkLogInst(i)) & vbCrLf
        Next i
    End If

    ' 3. 미구현 F3D / RDP GBI 명령
    s = s & vbCrLf & "[3. 미구현 F3D/RDP 명령 (누적=" & g_F3D_UnkTotal & ", 고유=" & g_F3D_UnkCount & ")]" & vbCrLf
    If g_F3D_UnkCount = 0 Then
        s = s & "  (발생 없음)" & vbCrLf
    Else
        For i = 0 To g_F3D_UnkCount - 1
            s = s & "  " & RSP_GetUcodeName(g_F3D_UnkUcode(i)) & " op=0x" & Hex8(g_F3D_UnkCmd(i)) & _
                " w0=" & Hex32(g_F3D_UnkW0(i)) & " w1=" & Hex32(g_F3D_UnkW1(i)) & _
                " x" & CStr(g_F3D_UnkHits(i)) & vbCrLf
        Next i
    End If

    ' 4. 미구현 Audio HLE 명령
    s = s & vbCrLf & "[4. 미구현 Audio 명령 (누적=" & g_AudUnkTotal & ", 고유=" & g_AudUnkCount & ")]" & vbCrLf
    If g_AudUnkCount = 0 Then
        s = s & "  (발생 없음)" & vbCrLf
    Else
        For i = 0 To g_AudUnkCount - 1
            s = s & "  " & RSP_GetAudABIName(g_AudUnkABI(i)) & " op=0x" & Hex8(g_AudUnkCmd(i)) & _
                " w0=" & Hex32(g_AudUnkW0(i)) & " w1=" & Hex32(g_AudUnkW1(i)) & _
                " x" & CStr(g_AudUnkHits(i)) & vbCrLf
        Next i
    End If

    ' 5. 미지 RSP 태스크 & 미매핑 MMIO
    s = s & vbCrLf & "[5. 기타/미지 RSP 태스크 (고유=" & g_RspUnkCount & ") | 미매핑 MMIO=" & g_UnmappedMmioCount & "]" & vbCrLf
    If g_UnmappedMmioCount > 0 Then
        s = s & "  LastUnmappedMMIO=" & Hex32(g_LastUnmappedMmioAddr) & _
            IIf(g_LastUnmappedMmioWrite, " (WRITE)", " (READ)") & vbCrLf
    End If
    If g_RspUnkCount = 0 Then
        s = s & "  (미지 RSP 태스크 없음)" & vbCrLf
    Else
        For i = 0 To g_RspUnkCount - 1
            s = s & "  Type=" & g_RspUnkType(i) & " Ucode=" & Hex32(g_RspUnkUcode(i)) & _
                " Data=" & Hex32(g_RspUnkUcodeData(i)) & " Ptr=" & Hex32(g_RspUnkDataPtr(i)) & _
                " x" & CStr(g_RspUnkHits(i)) & vbCrLf
        Next i
    End If

    Emu_BuildTriageText = s
End Function

Public Function Emu_DumpDebugReport() As Boolean
    Dim fname As String, savedPath As String, errMsg As String
    Dim ff As Integer, i As Long, addr As Long, inst As Long, valid As Boolean
    Dim saveTag As String, qBytes As Long, qMs As Long
    Dim hitRate As Single, totTex As Long

    fname = "n64_debug_" & Emu_SanitizeFileTag(g_RomInfo.GameID) & ".txt"
    If Not Emu_OpenWritableTextFile(fname, savedPath, ff, errMsg) Then
        Emu_SetStatusMessage "디버그 저장 실패: " & errMsg, 4000
        If g_DebugOpen Then frmDebug.SetStatusText "디버그 저장 실패: " & errMsg
        MsgBox "디버그 파일 생성 실패:" & vbCrLf & errMsg, vbExclamation
        Exit Function
    End If

    On Error GoTo WriteErr

    If g_RomInfo.UseSRAM Then
        saveTag = "SRAM 32KB"
    ElseIf g_RomInfo.UseEEPROM16K Then
        saveTag = "EEPROM 16Kbit"
    Else
        saveTag = "EEPROM 4Kbit"
    End If

    qBytes = SDL2_GetQueuedAudioBytes()
    If g_AudioSampleRate > 0 Then qMs = (qBytes * 1000&) \ (g_AudioSampleRate * 4&) Else qMs = 0&
    totTex = g_F3D_TexCacheHits + g_F3D_TexCacheMisses
    If totTex > 0 Then hitRate = CSng(g_F3D_TexCacheHits) * 100! / CSng(totTex) Else hitRate = 0!

    Print #ff, "================================================================"
    Print #ff, "VB6-N64 Diagnostic Debug Report  (" & format$(Now, "yyyy-mm-dd hh:nn:ss") & ")"
    Print #ff, "================================================================"
    Print #ff, "ROM Path : " & g_CurrentRomPath
    Print #ff, "Title    : " & g_RomInfo.Title & " | ID=" & g_RomInfo.GameID & " | Format=" & g_RomInfo.FormatName
    Print #ff, "CRC1/CRC2: " & Hex32(g_RomInfo.CRC1) & " / " & Hex32(g_RomInfo.CRC2) & _
               " | Entry=" & Hex32(g_RomInfo.EntryPoint)
    Print #ff, "CIC      : CIC-" & g_RomInfo.CicType & " (Seed=0x" & Hex$(g_RomInfo.cicSeed) & _
               ", IPL3 CRC32=" & Hex32(g_RomInfo.CicCrc32) & ")"
    Print #ff, "Save/RAM : " & saveTag & " | OS RAM=" & (g_ReportedRamSize \ 1048576) & "MB"
    Print #ff, "Timing   : CpuCountStep=" & g_CpuCountStep & " | InstsPerFrame=" & g_InstsPerFrame & _
               " | VI Frame=" & g_VI_FrameCount
    Print #ff, "Gfx uCode: " & RSP_GetUcodeName(g_GfxUcode) & " | Banner: " & g_GfxUcodeBanner
    Print #ff, "Aud ABI  : " & RSP_GetAudABIName(g_AudABI) & " | Rate=" & g_AudioSampleRate & _
               "Hz | AI FIFO=" & g_AI_FifoCount & " (" & g_AI_FifoLen(0) & "B) | SDL2 Q=" & qBytes & "B (" & qMs & "ms)"
    Print #ff, "RSP/F3D  : GFX=" & g_RSP_GfxCount & " AUD=" & g_RSP_AudCount & " OTH=" & g_RSP_OtherCount & _
               " | Tri=" & g_F3D_TriCount & " | TexHit=" & format$(hitRate, "0.0") & "% (" & g_F3D_TexCacheHits & "/" & totTex & ")"
    Print #ff, ""

    Print #ff, "--- [CPU / COP0 / FPU 핵심 상태] ---"
    Print #ff, "PC=" & Hex32(g_PC) & " NextPC=" & Hex32(g_NextPC) & " Delay=" & CInt(g_NextDelaySlot)
    Print #ff, "Status=" & Hex32(g_CP0(12)) & " Cause=" & Hex32(g_CP0(13)) & _
               " EPC=" & Hex32(g_CP0(14)) & " BadVAddr=" & Hex32(g_CP0(8))
    Print #ff, "Count=" & Hex32(g_CP0(9)) & " Compare=" & Hex32(g_CP0(11)) & " FCR31=" & Hex32(g_FCR31)
    For i = 0 To 31 Step 4
        Print #ff, "  " & left$(GetGPRName(i) & "     ", 6) & "=" & HexRaw32(g_GPR_Lo(i)) & _
                   "  " & left$(GetGPRName(i + 1) & "     ", 6) & "=" & HexRaw32(g_GPR_Lo(i + 1)) & _
                   "  " & left$(GetGPRName(i + 2) & "     ", 6) & "=" & HexRaw32(g_GPR_Lo(i + 2)) & _
                   "  " & left$(GetGPRName(i + 3) & "     ", 6) & "=" & HexRaw32(g_GPR_Lo(i + 3))
    Next i
    Print #ff, ""

    Print #ff, "--- [현재 PC 주변 역어셈블리 (-8 ~ +12 명령)] ---"
    For i = -8 To 12
        addr = AddU32(g_PC And &HFFFFFFFC, i * 4&)
        inst = Debug_Peek32(addr, valid)
        If valid Then
            Print #ff, IIf(addr = (g_PC And &HFFFFFFFC), "=> ", "   ") & _
                       HexRaw32(addr) & ": " & HexRaw32(inst) & "  " & DisasmMIPS(addr, inst)
        Else
            Print #ff, IIf(addr = (g_PC And &HFFFFFFFC), "=> ", "   ") & HexRaw32(addr) & ": --------  <unmapped>"
        End If
    Next i
    Print #ff, ""

    Print #ff, "--- [HW / MMIO 레지스터] ---"
    Print #ff, "MI  Intr/Mask : " & Hex32(g_MI_Intr) & " / " & Hex32(g_MI_IntrMask) & " (Pending=" & CInt(g_MI_Pending) & ")"
    Print #ff, "SP  Stat/PC   : " & Hex32(g_SP_Status) & " / " & Hex32(g_SP_PC) & " (Starts=" & g_SP_StartCount & ")"
    Print #ff, "    LastTask  : Type=" & g_LastTask.TaskType & " Ucode=" & Hex32(g_LastTask.ucode) & _
               " UData=" & Hex32(g_LastTask.UcodeData) & " Data=" & Hex32(g_LastTask.dataPtr) & " Sz=" & Hex32(g_LastTask.dataSize)
    Print #ff, "DPC Start/End : " & Hex32(g_DPC_Start) & " / " & Hex32(g_DPC_End) & " Stat=" & Hex32(g_DPC_Status)
    Print #ff, "VI  Stat/Org  : " & Hex32(g_VI_Status) & " / " & Hex32(g_VI_Origin) & _
               " W=" & g_VI_Width & " Cur=" & g_VI_Current & " Intr=" & g_VI_Intr & " VSync=" & g_VI_VSync
    Print #ff, "AI  Dram/Len  : " & Hex32(g_AI_DramAddr) & " / " & Hex32(g_AI_Len) & _
               " Ctrl=" & g_AI_Control & " DacRate=" & g_AI_DacRate
    Print #ff, "PI  Dram/Cart : " & Hex32(g_PI_DramAddr) & " / " & Hex32(g_PI_CartAddr)
    Print #ff, "SI  Dram/Pkt  : " & Hex32(g_SI_DramAddr) & " / Packets=" & g_PIF_PacketCount
    Print #ff, ""

    Print #ff, "--- [이상 징후 통합 진단 (Triage)] ---"
    Print #ff, Emu_BuildTriageText()

    Print #ff, "--- [F3D / RDP 현재 상태] ---"
    Print #ff, F3D_GetDebugText()

    Print #ff, "--- [최근 디스플레이 리스트 후반부 (최대 256건)] ---"
    Print #ff, F3D_GetLastDlTailText(256&)

    Close #ff

    ' 실행 중이고 아직 DL이 미캡처 상태라면 다음 프레임 dl_dump도 함께 예약
    If (Not g_EmuPaused) And (Not F3D_HasCapturedDL()) Then g_DumpNextDL = True

    Emu_SetStatusMessage "리포트 저장: " & savedPath, 3000
    If g_DebugOpen Then frmDebug.SetStatusText "종합 디버그 리포트 저장 완료: " & savedPath
    Emu_DumpDebugReport = True
    Exit Function

WriteErr:
    errMsg = Err.Description
    On Error Resume Next
    If ff <> 0 Then Close #ff
    Emu_SetStatusMessage "디버그 저장 오류: " & errMsg, 4000
    If g_DebugOpen Then frmDebug.SetStatusText "디버그 저장 오류: " & errMsg
End Function


