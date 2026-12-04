Attribute VB_Name = "modMain"
Option Explicit

Public Const SDL_WINDOWEVENT As Long = &H200&
Public Const SDL_WINDOWEVENT_SIZE_CHANGED As Long = 6&

' 실행 인자(드래그 앤 드롭) 우선, 없으면 실행 폴더에서 롬 자동 탐색
Private Function ResolveRomPath() As String
    Dim arg As String
    Dim candidates(0 To 7) As String
    Dim i As Long, f As String

    arg = Trim$(Command$)
    If left$(arg, 1) = """" And right$(arg, 1) = """" And Len(arg) > 2 Then
        arg = Mid$(arg, 2, Len(arg) - 2)
    End If
    If Len(arg) > 0 Then
        If Dir$(arg) <> "" Then
            ResolveRomPath = arg
            Exit Function
        End If
    End If

    ' 젤다 OoT / 슈퍼마리오 64 기본 파일명 순차 탐색
    candidates(0) = App.Path & "\oot.z64"
    candidates(1) = App.Path & "\oot.n64"
    candidates(2) = App.Path & "\oot.v64"
    candidates(3) = App.Path & "\zelda.z64"
    candidates(4) = App.Path & "\zelda.n64"
    candidates(5) = App.Path & "\sm64.n64"
    candidates(6) = App.Path & "\sm64.z64"
    candidates(7) = App.Path & "\sm64.v64"

    For i = 0 To 7
        If Dir$(candidates(i)) <> "" Then
            ResolveRomPath = candidates(i)
            Exit Function
        End If
    Next i

    ' 그 외 폴더 내 첫 번째 N64 롬 자동 선택
    f = Dir$(App.Path & "\*.z64")
    If Len(f) = 0 Then f = Dir$(App.Path & "\*.n64")
    If Len(f) = 0 Then f = Dir$(App.Path & "\*.v64")
    If Len(f) > 0 Then ResolveRomPath = App.Path & "\" & f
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

Public Sub Main()
    Dim romPath As String
    Dim winTitle As String
    Dim ev(0 To 13) As Long
    Dim running As Boolean
    Dim romLoaded As Boolean
    Dim lastStatTick As Long
    Dim nowTick As Long
    Dim framesSinceStat As Long
    Dim fps As Single
    Dim nextFrameTick As Double
    Dim waitMs As Long
    Dim limit60FPS As Boolean
    Dim ucodeTag As String

    Math64_Init

    ' 1. SDL2.dll 로드
    If Not SDL2_LoadLibrary() Then
        MsgBox "32비트 SDL2.dll을 실행 폴더(" & App.Path & ")에 배치해주세요.", vbCritical
        Exit Sub
    End If

    ' 2. ROM 탐색·로드 및 서브시스템 초기화 (SM64 / 젤다 OoT 자동 대응)
    romPath = ResolveRomPath()
    If Len(romPath) > 0 And LoadN64Rom(romPath) Then
        If BootN64_HLE() Then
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
            g_AudioMuted = False
            VI_Reset
            romLoaded = True
            winTitle = "VB6-N64 | " & g_RomInfo.Title & " (CIC-" & g_RomInfo.CicType & ")"
        End If
    End If

    If Not romLoaded Then
        winTitle = "VB6-N64 | ROM 없음 (oot.z64 또는 sm64.n64를 실행 폴더에 배치하거나 EXE로 드래그)"
    End If

    ' 3. SDL2 OpenGL 윈도우 및 32000Hz 오디오 초기화
    If Not SDL2_InitVideoAndAudio(winTitle, 640, 480, 32000) Then
        MsgBox "SDL2 OpenGL/오디오 초기화 실패", vbCritical
        SDL2_Shutdown
        Exit Sub
    End If

    GL_InitRenderer 640, 480
    F3D_Reset

    lastStatTick = SDL2_GetTicks()
    nextFrameTick = CDbl(lastStatTick)
    limit60FPS = True
    running = True

    Do While running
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
                        nextFrameTick = CDbl(SDL2_GetTicks())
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

            ' 정밀 60.0Hz 프레임 페이싱 (16.6667ms 누적 -> 오디오 큐 드리프트 억제)
            If limit60FPS Then
                nextFrameTick = nextFrameTick + 16.6666667
                nowTick = SDL2_GetTicks()
                waitMs = CLng(nextFrameTick - CDbl(nowTick))
                If waitMs > 1 And waitMs < 40 Then
                    SDL2_Delay waitMs
                ElseIf waitMs < -50 Then
                    nextFrameTick = CDbl(nowTick)
                End If
            End If
        Else
            SDL2_Delay 16
        End If

        ' 0.5초마다 상태바 갱신
        nowTick = SDL2_GetTicks()
        If nowTick - lastStatTick >= 500 Then
            fps = CSng(framesSinceStat) * 1000! / CSng(nowTick - lastStatTick)
            If romLoaded Then
                If g_GfxUcode = UCODE_F3DEX2 Then
                    ucodeTag = "EX2"
                ElseIf g_GfxUcode = UCODE_F3DEX Then
                    ucodeTag = "EX1"
                Else
                    ucodeTag = "F3D"
                End If

                SDL2_SetWindowTitle "VB6-N64 [" & ucodeTag & "] | VI:" & format$(fps, "0.0") & _
                    " | GFX:" & g_RSP_GfxCount & _
                    " | AUD:" & g_RSP_AudCount & _
                    " | Tri:" & g_F3D_TriCount & _
                    " | AQ:" & (SDL2_GetQueuedAudioBytes() \ 1024&) & "KB" & _
                    " | Unk:" & g_UnknownOpCount & _
                    " | PC:" & Hex32(g_PC)
            End If
            framesSinceStat = 0
            lastStatTick = nowTick
        End If

        DoEvents
    Loop

    If romLoaded Then
        If g_RomInfo.UseSRAM Then
            SRAM_Save
        Else
            PIF_SaveEEPROM
        End If
    End If
    SDL2_Shutdown
End Sub

