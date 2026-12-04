Attribute VB_Name = "modMain"
Option Explicit

Public Sub Main()
    Dim romPath As String
    Dim winTitle As String
    Dim ev(0 To 13) As Long   ' SDL_Event = 56 bytes (14 * 4)
    Dim running As Boolean
    Dim angle As Single


    ' 0. 64비트 연산 테이블 초기화 (Main 맨 첫 줄에 추가)
    Math64_Init
    
    
    ' 1. SDL2.dll 로드
    If Not SDL2_LoadLibrary() Then
        MsgBox "32비트 SDL2.dll을 실행 폴더(" & App.Path & ")에 배치해주세요.", vbCritical
        Exit Sub
    End If

    '''''
    ' 2. 슈퍼마리오 64 ROM 로드 및 2단계 HLE 부트 실행
    romPath = App.Path & "\sm64.n64"
    If LoadN64Rom(romPath) Then
        If BootN64_HLE() Then
            CPU_Reset
            RunStage3CPUTest
            winTitle = "VB6-N64 | Stage 3 CPU Running: " & g_RomInfo.Title & _
                       " PC=" & Hex32(g_PC)
        Else
            winTitle = "VB6-N64 | Boot Failed"
        End If
    Else
        winTitle = "VB6-N64 | Stage 2 (ROM 없음)"
        Debug.Print "sm64.n64를 " & App.Path & " 에 배치해주세요."
    End If
    
    
    '''''''

   

    ' 3. SDL2 OpenGL 윈도우(640x480) 및 32000Hz 오디오 초기화
    If Not SDL2_InitVideoAndAudio(winTitle, 640, 480, 32000) Then
        MsgBox "SDL2 OpenGL/오디오 초기화 실패", vbCritical
        SDL2_Shutdown
        Exit Sub
    End If

    GL_InitRenderer 640, 480

    ' 4. SDL2 QueueAudio 테스트 비프음 출력 (440Hz, 0.25초)
    PlayStartupTestTone 32000

    ' 5. 메인 루프 (ESC 또는 창 닫기 시 종료)
    running = True
    Do While running
        Do While SDL2_PollEvent(ev) <> 0
            If ev(0) = SDL_QUIT_EVENT Then
                running = False
            ElseIf ev(0) = SDL_KEYDOWN Then
                If ev(5) = SDLK_ESCAPE Then running = False
            End If
        Loop

        angle = angle + 1.5!
        If angle >= 360! Then angle = angle - 360!

        GL_RenderTestFrame angle
        SDL2_SwapWindow
        DoEvents
    Loop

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

