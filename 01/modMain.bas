Attribute VB_Name = "modMain"
Option Explicit

Public Sub Main()
    Dim romPath As String
    Dim winTitle As String
    Dim ev(0 To 13) As Long   ' SDL_Event = 56 bytes (14 * 4)
    Dim running As Boolean
    Dim angle As Single

    ' 1. SDL2.dll 로드
    If Not SDL2_LoadLibrary() Then
        MsgBox "32비트 SDL2.dll을 실행 폴더(" & App.Path & ")에 배치해주세요.", vbCritical
        Exit Sub
    End If

    ' 2. 슈퍼마리오 64 ROM 로드 테스트 (파일명은 실제 보유한 롬 경로로 수정)
    romPath = App.Path & "\sm64.n64"
    If LoadN64Rom(romPath) Then
        winTitle = "VB6-N64 | " & g_RomInfo.Title & _
                   " [" & g_RomInfo.CountryCode & "] PC=" & Hex32(g_RomInfo.EntryPoint)
        Debug.Print "=== ROM 로드 성공 ==="
        Debug.Print "포맷: " & g_RomInfo.FormatName
        Debug.Print "제목: " & g_RomInfo.Title & " (" & g_RomInfo.CountryCode & ")"
        Debug.Print "크기: " & (g_RomInfo.RomSize \ 1024) & " KB"
        Debug.Print "EntryPoint: " & Hex32(g_RomInfo.EntryPoint)
        Debug.Print "CRC1/CRC2: " & Hex32(g_RomInfo.CRC1) & " / " & Hex32(g_RomInfo.CRC2)
        Debug.Print "CIC: CIC-NUS-" & g_RomInfo.CicType
    Else
        winTitle = "VB6-N64 | Stage 1 (SDL2 OpenGL & Audio Test - ROM 없음)"
        Debug.Print "sm64.n64 없음 - SDL2 OpenGL/오디오 단독 테스트 모드로 실행"
    End If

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

