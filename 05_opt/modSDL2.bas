Attribute VB_Name = "modSDL2"
Option Explicit

' --- Win32 DLL 로딩 및 cdecl 호출 API ---
Private Declare Function LoadLibraryA Lib "kernel32.dll" (ByVal lpLibFileName As String) As Long
Private Declare Function FreeLibrary Lib "kernel32.dll" (ByVal hLibModule As Long) As Long
Private Declare Function GetProcAddress Lib "kernel32.dll" (ByVal hModule As Long, ByVal lpProcName As String) As Long
Private Declare Function DispCallFunc Lib "oleaut32.dll" ( _
    ByVal pvInstance As Long, _
    ByVal oVft As Long, _
    ByVal cc As Long, _
    ByVal vtReturn As Integer, _
    ByVal cActuals As Long, _
    ByVal prgvt As Long, _
    ByVal prgpvarg As Long, _
    ByRef pvargResult As Variant) As Long

Private Const CC_CDECL As Long = 1

' --- SDL2 상수 ---
Public Const SDL_INIT_TIMER As Long = &H1&
Public Const SDL_INIT_AUDIO As Long = &H10&
Public Const SDL_INIT_VIDEO As Long = &H20&

Public Const SDL_WINDOWPOS_CENTERED As Long = &H2FFF0000
Public Const SDL_WINDOW_OPENGL As Long = &H2&
Public Const SDL_WINDOW_SHOWN As Long = &H4&
Public Const SDL_WINDOW_RESIZABLE As Long = &H20&

Public Const SDL_GL_DOUBLEBUFFER As Long = 5
Public Const SDL_GL_DEPTH_SIZE As Long = 6

Public Const SDL_QUIT_EVENT As Long = &H100&
Public Const SDL_KEYDOWN As Long = &H300&
Public Const SDL_KEYUP As Long = &H301&
Public Const SDLK_ESCAPE As Long = 27

' AUDIO_S16LSB = 0x8010 (VB6 Signed Integer 비트 표현: -32752)
Public Const AUDIO_S16LSB As Integer = &H8010

' --- SDL_AudioSpec (32비트 x86 기준 24바이트 정확 정렬) ---
Public Type SDL_AudioSpec
    freq As Long        ' offset 0 (int)
    format As Integer   ' offset 4 (Uint16)
    channels As Byte    ' offset 6 (Uint8)
    silence As Byte     ' offset 7 (Uint8)
    samples As Integer  ' offset 8 (Uint16)
    padding As Integer  ' offset 10 (Uint16)
    size As Long        ' offset 12 (Uint32)
    callback As Long    ' offset 16 (ptr - QueueAudio 사용 시 0)
    userdata As Long    ' offset 20 (ptr)
End Type

' --- SDL2 함수 포인터 캐시 ---
Private m_hSDL As Long
Private pSDL_Init As Long
Private pSDL_Quit As Long
Private pSDL_GL_SetAttribute As Long
Private pSDL_CreateWindow As Long
Private pSDL_DestroyWindow As Long
Private pSDL_GL_CreateContext As Long
Private pSDL_GL_DeleteContext As Long
Private pSDL_GL_SwapWindow As Long
Private pSDL_GL_SetSwapInterval As Long
Private pSDL_PollEvent As Long
Private pSDL_OpenAudioDevice As Long
Private pSDL_CloseAudioDevice As Long
Private pSDL_PauseAudioDevice As Long
Private pSDL_QueueAudio As Long
Private pSDL_GetQueuedAudioSize As Long
Private pSDL_Delay As Long
Private pSDL_GetTicks As Long
Private pSDL_SetWindowTitle As Long
Private pSDL_ClearQueuedAudio As Long

' --- 공용 핸들 ---
Public g_Window As Long
Public g_GLContext As Long
Public g_AudioDev As Long
Public g_AudioSampleRate As Long
Public g_AudioMuted As Boolean

' --- cdecl 호출 헬퍼 (모든 인자를 32비트 Long으로 강제 전달) ---
Private Function CallCdecl(ByVal pFunc As Long, ByVal retType As Integer, ParamArray args() As Variant) As Long
    Dim argc As Long
    Dim i As Long
    Dim vArgs() As Variant
    Dim vTypes() As Integer
    Dim vPtrs() As Long
    Dim vRes As Variant
    Dim hr As Long

    If pFunc = 0 Then Exit Function

    argc = UBound(args) - LBound(args) + 1
    If argc > 0 Then
        ReDim vArgs(0 To argc - 1)
        ReDim vTypes(0 To argc - 1)
        ReDim vPtrs(0 To argc - 1)
        For i = 0 To argc - 1
            vArgs(i) = CLng(args(LBound(args) + i))
            vTypes(i) = vbLong
            vPtrs(i) = VarPtr(vArgs(i))
        Next i
        hr = DispCallFunc(0&, pFunc, CC_CDECL, retType, argc, VarPtr(vTypes(0)), VarPtr(vPtrs(0)), vRes)
    Else
        hr = DispCallFunc(0&, pFunc, CC_CDECL, retType, 0&, 0&, 0&, vRes)
    End If

    If hr = 0 And retType = vbLong Then
        CallCdecl = CLng(vRes)
    End If
End Function

Public Function SDL2_LoadLibrary() As Boolean
    Dim dllPath As String
    dllPath = App.path & "\SDL2.dll"
    m_hSDL = LoadLibraryA(dllPath)
    If m_hSDL = 0 Then m_hSDL = LoadLibraryA("SDL2.dll")
    If m_hSDL = 0 Then Exit Function

    pSDL_Init = GetProcAddress(m_hSDL, "SDL_Init")
    pSDL_Quit = GetProcAddress(m_hSDL, "SDL_Quit")
    pSDL_GL_SetAttribute = GetProcAddress(m_hSDL, "SDL_GL_SetAttribute")
    pSDL_CreateWindow = GetProcAddress(m_hSDL, "SDL_CreateWindow")
    pSDL_DestroyWindow = GetProcAddress(m_hSDL, "SDL_DestroyWindow")
    pSDL_GL_CreateContext = GetProcAddress(m_hSDL, "SDL_GL_CreateContext")
    pSDL_GL_DeleteContext = GetProcAddress(m_hSDL, "SDL_GL_DeleteContext")
    pSDL_GL_SwapWindow = GetProcAddress(m_hSDL, "SDL_GL_SwapWindow")
    pSDL_GL_SetSwapInterval = GetProcAddress(m_hSDL, "SDL_GL_SetSwapInterval")
    pSDL_PollEvent = GetProcAddress(m_hSDL, "SDL_PollEvent")
    pSDL_OpenAudioDevice = GetProcAddress(m_hSDL, "SDL_OpenAudioDevice")
    pSDL_CloseAudioDevice = GetProcAddress(m_hSDL, "SDL_CloseAudioDevice")
    pSDL_PauseAudioDevice = GetProcAddress(m_hSDL, "SDL_PauseAudioDevice")
    pSDL_QueueAudio = GetProcAddress(m_hSDL, "SDL_QueueAudio")
    pSDL_GetQueuedAudioSize = GetProcAddress(m_hSDL, "SDL_GetQueuedAudioSize")
    pSDL_Delay = GetProcAddress(m_hSDL, "SDL_Delay")
    pSDL_GetTicks = GetProcAddress(m_hSDL, "SDL_GetTicks")
    pSDL_SetWindowTitle = GetProcAddress(m_hSDL, "SDL_SetWindowTitle")
    pSDL_ClearQueuedAudio = GetProcAddress(m_hSDL, "SDL_ClearQueuedAudio")

    SDL2_LoadLibrary = (pSDL_Init <> 0 And pSDL_CreateWindow <> 0 And pSDL_OpenAudioDevice <> 0)
End Function

Public Function SDL2_InitAudioOnly(ByVal sampleRate As Long) As Boolean
    Dim want As SDL_AudioSpec
    Dim have As SDL_AudioSpec

    If CallCdecl(pSDL_Init, vbLong, SDL_INIT_AUDIO Or SDL_INIT_TIMER) <> 0 Then Exit Function

    want.freq = sampleRate
    want.format = AUDIO_S16LSB
    want.channels = 2
    want.samples = 512
    want.callback = 0
    want.userdata = 0

    g_AudioSampleRate = sampleRate
    g_AudioDev = CallCdecl(pSDL_OpenAudioDevice, vbLong, 0&, 0&, VarPtr(want), VarPtr(have), 0&)
    If g_AudioDev > 0 Then
        Call CallCdecl(pSDL_PauseAudioDevice, vbEmpty, g_AudioDev, 0&)
    End If

    SDL2_InitAudioOnly = True
End Function

Public Function SDL2_InitVideoAndAudio(ByVal Title As String, ByVal width As Long, ByVal height As Long, ByVal sampleRate As Long) As Boolean
    Dim titleBytes() As Byte
    Dim want As SDL_AudioSpec
    Dim have As SDL_AudioSpec

    If CallCdecl(pSDL_Init, vbLong, SDL_INIT_VIDEO Or SDL_INIT_AUDIO) <> 0 Then Exit Function

    Call CallCdecl(pSDL_GL_SetAttribute, vbLong, SDL_GL_DOUBLEBUFFER, 1&)
    Call CallCdecl(pSDL_GL_SetAttribute, vbLong, SDL_GL_DEPTH_SIZE, 24&)

    titleBytes = StrConv(Title & vbNullChar, vbFromUnicode)
    g_Window = CallCdecl(pSDL_CreateWindow, vbLong, VarPtr(titleBytes(0)), _
                         SDL_WINDOWPOS_CENTERED, SDL_WINDOWPOS_CENTERED, _
                         width, height, SDL_WINDOW_OPENGL Or SDL_WINDOW_SHOWN Or SDL_WINDOW_RESIZABLE)
    If g_Window = 0 Then Exit Function

    g_GLContext = CallCdecl(pSDL_GL_CreateContext, vbLong, g_Window)
    If g_GLContext = 0 Then Exit Function

    Call CallCdecl(pSDL_GL_SetSwapInterval, vbLong, 1&)

    want.freq = sampleRate
    want.format = AUDIO_S16LSB
    want.channels = 2
    want.samples = 512
    want.callback = 0
    want.userdata = 0

    g_AudioSampleRate = sampleRate
    g_AudioDev = CallCdecl(pSDL_OpenAudioDevice, vbLong, 0&, 0&, VarPtr(want), VarPtr(have), 0&)
    If g_AudioDev > 0 Then
        Call CallCdecl(pSDL_PauseAudioDevice, vbEmpty, g_AudioDev, 0&)
    End If

    SDL2_InitVideoAndAudio = True
End Function

Public Sub SDL2_SwapWindow()
    Call CallCdecl(pSDL_GL_SwapWindow, vbEmpty, g_Window)
End Sub

Public Function SDL2_PollEvent(ByRef evBuf() As Long) As Long
    SDL2_PollEvent = CallCdecl(pSDL_PollEvent, vbLong, VarPtr(evBuf(0)))
End Function

Public Sub SDL2_QueueAudioPCM(ByRef pcmBuf() As Integer, ByVal byteLen As Long)
    If g_AudioDev > 0 And byteLen > 0 Then
        Call CallCdecl(pSDL_QueueAudio, vbLong, g_AudioDev, VarPtr(pcmBuf(0)), byteLen)
    End If
End Sub

Public Function SDL2_GetQueuedAudioBytes() As Long
    If g_AudioDev > 0 Then
        SDL2_GetQueuedAudioBytes = CallCdecl(pSDL_GetQueuedAudioSize, vbLong, g_AudioDev)
    End If
End Function

Public Sub SDL2_Delay(ByVal ms As Long)
    Call CallCdecl(pSDL_Delay, vbEmpty, ms)
End Sub

Public Function SDL2_GetTicks() As Long
    SDL2_GetTicks = CallCdecl(pSDL_GetTicks, vbLong)
End Function

Public Sub SDL2_Shutdown()
    If g_AudioDev > 0 Then
        Call CallCdecl(pSDL_CloseAudioDevice, vbEmpty, g_AudioDev)
        g_AudioDev = 0
    End If
    If g_GLContext <> 0 Then
        Call CallCdecl(pSDL_GL_DeleteContext, vbEmpty, g_GLContext)
        g_GLContext = 0
    End If
    If g_Window <> 0 Then
        Call CallCdecl(pSDL_DestroyWindow, vbEmpty, g_Window)
        g_Window = 0
    End If
    If pSDL_Quit <> 0 Then
        Call CallCdecl(pSDL_Quit, vbEmpty)
    End If
    If m_hSDL <> 0 Then
        FreeLibrary m_hSDL
        m_hSDL = 0
    End If
End Sub

Public Sub SDL2_SetWindowTitle(ByVal Title As String)
    Dim titleBytes() As Byte
    If g_Window = 0 Or pSDL_SetWindowTitle = 0 Then Exit Sub
    titleBytes = StrConv(Title & vbNullChar, vbFromUnicode)
    Call CallCdecl(pSDL_SetWindowTitle, vbEmpty, g_Window, VarPtr(titleBytes(0)))
End Sub

Public Sub SDL2_ClearQueuedAudio()
    If g_AudioDev > 0 And pSDL_ClearQueuedAudio <> 0 Then
        Call CallCdecl(pSDL_ClearQueuedAudio, vbEmpty, g_AudioDev)
    End If
End Sub

Public Sub SDL2_ReopenAudio(ByVal newSampleRate As Long)
    Dim want As SDL_AudioSpec
    Dim have As SDL_AudioSpec

    If newSampleRate < 8000 Or newSampleRate > 48000 Then Exit Sub
    If Abs(newSampleRate - g_AudioSampleRate) < 100 And g_AudioDev > 0 Then Exit Sub

    If g_AudioDev > 0 Then
        Call CallCdecl(pSDL_CloseAudioDevice, vbEmpty, g_AudioDev)
        g_AudioDev = 0
    End If

    want.freq = newSampleRate
    want.format = AUDIO_S16LSB
    want.channels = 2
    want.samples = 512
    want.callback = 0
    want.userdata = 0

    g_AudioDev = CallCdecl(pSDL_OpenAudioDevice, vbLong, 0&, 0&, VarPtr(want), VarPtr(have), 0&)
    If g_AudioDev > 0 Then
        g_AudioSampleRate = newSampleRate
        Call CallCdecl(pSDL_PauseAudioDevice, vbEmpty, g_AudioDev, 0&)
    End If
End Sub

