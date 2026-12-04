Attribute VB_Name = "modMain"
Option Explicit

Public Const SDL_WINDOWEVENT As Long = &H200&
Public Const SDL_WINDOWEVENT_SIZE_CHANGED As Long = 6&

Public Sub Main()
    Dim romPath As String
    Dim winTitle As String
    Dim ev(0 To 13) As Long   ' SDL_Event = 56 bytes
    Dim running As Boolean
    Dim romLoaded As Boolean
    Dim angle As Single
    Dim lastStatTick As Long
    Dim nowTick As Long
    Dim framesSinceStat As Long
    Dim fps As Single

    Math64_Init

    ' 1. SDL2.dll 로드
    If Not SDL2_LoadLibrary() Then
        MsgBox "32비트 SDL2.dll을 실행 폴더(" & App.Path & ")에 배치해주세요.", vbCritical
        Exit Sub
    End If

    ' 2. 슈퍼마리오 64 ROM 로드 및 4단계 서브시스템 초기화
    romPath = App.Path & "\sm64.n64"
    If LoadN64Rom(romPath) And BootN64_HLE() Then
        CPU_Reset
        PIF_Reset
        PIF_LoadEEPROM App.Path & "\sm64.eep"
        RSP_Reset
        
        ' 서브시스템 초기화 블록 (RSP_Reset 아래에 추가)
        AudioHLE_Reset
        g_AudioMuted = False
    
        VI_Reset
        romLoaded = True
        winTitle = "VB6-N64 | Stage 4 Booting: " & g_RomInfo.Title
        Debug.Print "=== [4단계] 실시간 에뮬레이션 시작 (SI/VI/RSP 연동) ==="
    Else
        winTitle = "VB6-N64 | Stage 4 (sm64.z64 없음)"
    End If


    '''''
    ' 3. SDL2 OpenGL 윈도우 및 32000Hz 오디오 초기화 (F3D_Reset은 GL 컨텍스트 생성 후 호출!)
    If Not SDL2_InitVideoAndAudio(winTitle, 640, 480, 32000) Then
        MsgBox "SDL2 OpenGL/오디오 초기화 실패", vbCritical
        SDL2_Shutdown
        Exit Sub
    End If

    GL_InitRenderer 640, 480
    F3D_Reset
    lastStatTick = SDL2_GetTicks()

    Dim frameStartTick As Long
    Dim elapsedMs As Long
    Dim limit60FPS As Boolean
    limit60FPS = True

    running = True
    Do While running
        frameStartTick = SDL2_GetTicks()

        Do While SDL2_PollEvent(ev) <> 0
            Select Case ev(0)
                Case SDL_QUIT_EVENT
                    running = False
                Case SDL_WINDOWEVENT
                    If (ev(3) And &HFF&) = SDL_WINDOWEVENT_SIZE_CHANGED Then
                        GL_Resize ev(4), ev(5)
                    End If
                Case SDL_KEYDOWN
                    If ev(4) = SC_ESCAPE Then
                        running = False
                    ElseIf ev(4) = SC_F1 Then
                        limit60FPS = Not limit60FPS
                    ElseIf ev(4) = SC_F2 Then
                        g_AudioMuted = Not g_AudioMuted
                        If g_AudioMuted Then SDL2_ClearQueuedAudio
                    Else
                        Input_HandleKeyEvent ev(4), True
                    End If
                Case SDL_KEYUP
                    Input_HandleKeyEvent ev(4), False
            End Select
        Loop

        If romLoaded Then
            VI_RunOneFrame
            framesSinceStat = framesSinceStat + 1

            If g_FrameRendered Then
                SDL2_SwapWindow
                g_FrameRendered = False
            End If

            ' 60Hz 프레임 리미터 (F1로 터보 모드 전환 가능)
            If limit60FPS Then
                elapsedMs = SDL2_GetTicks() - frameStartTick
                If elapsedMs < 16 Then SDL2_Delay 16 - elapsedMs
            End If
        Else
            SDL2_Delay 16
        End If

        ' 0.5초마다 상태바 갱신 (FPS / 삼각형 / 오디오 큐 바이트)
        nowTick = SDL2_GetTicks()
        If nowTick - lastStatTick >= 500 Then
            fps = CSng(framesSinceStat) * 1000! / CSng(nowTick - lastStatTick)
            If romLoaded Then
                SDL2_SetWindowTitle "VB6-N64 | VI:" & format$(fps, "0.0") & _
                    " | GFX:" & g_RSP_GfxCount & _
                    " | AUD:" & g_RSP_AudCount & _
                    " | PIF:" & g_PIF_PacketCount & _
                    " | Tri:" & g_F3D_TriCount & _
                    " | Unk:" & g_UnknownOpCount & _
                    " | PC:" & Hex32(g_PC)
            End If
            framesSinceStat = 0
            lastStatTick = nowTick
        End If

        DoEvents
    Loop
    
    
    '''''''''''''''
    If romLoaded Then PIF_SaveEEPROM
    SDL2_Shutdown
End Sub

Private Sub PlayStartupTestTone(ByVal sampleRate As Long)
    Dim numFrames As Long
    Dim pcm() As Integer
    Dim i As Long
    Dim sampleVal As Integer
    Dim phase As Double

    numFrames = sampleRate \ 4 ' 0.25초
    ReDim pcm(0 To numFrames * 2 - 1) ' 스테레오 (L/R)

    For i = 0 To numFrames - 1
        phase = 2# * 3.14159265358979 * 440# * (CDbl(i) / CDbl(sampleRate))
        sampleVal = CInt(Sin(phase) * 4000#)
        pcm(i * 2) = sampleVal
        pcm(i * 2 + 1) = sampleVal
    Next i

    SDL2_QueueAudioPCM pcm, numFrames * 4 ' 1프레임 = 4바이트 (L 16bit + R 16bit)
End Sub

Private Sub RunStage3CPUTest()
    Dim stepIdx As Long
    Dim f As Long
    Dim fpuOk As Boolean

    Debug.Print "=== [3단계] VR4300 CPU / 64비트 / FPU 검증 ==="

    ' 1) FPU 단일 연산 간이 검증 (3.5 + 2.25 = 5.75)
    FPU_WriteS 2, 3.5!
    FPU_WriteS 4, 2.25!
    FPU_WriteS 6, FPU_ReadS(2) + FPU_ReadS(4)
    fpuOk = (FPU_ReadS(6) = 5.75!)
    Debug.Print "FPU 3.5 + 2.25 = " & FPU_ReadS(6) & " -> " & IIf(fpuOk, "PASS", "FAIL")

    ' 2) 슈퍼마리오 64 실제 부트 코드 5프레임(약 15만 명령어) 실행 테스트
    For f = 1 To 5
        For stepIdx = 1 To 30000
            CPU_Step
        Next stepIdx
        ' 프레임당 VI 인터럽트 1회 주입 (OS 스케줄러 진행 확인용)
        g_VI_Current = g_VI_Intr And &H3FE&
        MI_SetInterrupt MI_INTR_VI
        Debug.Print "Frame " & f & " | PC=" & Hex32(g_PC) & _
                    " | SP=" & Hex32(g_GPR_Lo(29)) & _
                    " | Status=" & Hex32(g_CP0(12)) & _
                    " | MI_Mask=" & Hex32(g_MI_IntrMask) & _
                    " | Exc=" & g_ExceptionCount & _
                    " | UnkOp=" & g_UnknownOpCount
    Next f
End Sub

