Attribute VB_Name = "modOpengl"
Option Explicit

' --- OpenGL 1.1 API (Windows opengl32.dll = __stdcall) ---
Public Declare Sub glViewport Lib "opengl32.dll" (ByVal x As Long, ByVal y As Long, ByVal width As Long, ByVal height As Long)
Public Declare Sub glScissor Lib "opengl32.dll" (ByVal x As Long, ByVal y As Long, ByVal width As Long, ByVal height As Long)
Public Declare Sub glClearColor Lib "opengl32.dll" (ByVal red As Single, ByVal green As Single, ByVal blue As Single, ByVal alpha As Single)
Public Declare Sub glClearDepth Lib "opengl32.dll" (ByVal depth As Double)
Public Declare Sub glClear Lib "opengl32.dll" (ByVal mask As Long)

Public Declare Sub glEnable Lib "opengl32.dll" (ByVal cap As Long)
Public Declare Sub glDisable Lib "opengl32.dll" (ByVal cap As Long)
Public Declare Sub glDepthMask Lib "opengl32.dll" (ByVal flag As Byte)
Public Declare Sub glDepthFunc Lib "opengl32.dll" (ByVal func As Long)
Public Declare Sub glDepthRange Lib "opengl32.dll" (ByVal zNear As Double, ByVal zFar As Double)
Public Declare Sub glPolygonOffset Lib "opengl32.dll" (ByVal factor As Single, ByVal units As Single)
Public Declare Sub glCullFace Lib "opengl32.dll" (ByVal mode As Long)
Public Declare Sub glFrontFace Lib "opengl32.dll" (ByVal mode As Long)
Public Declare Sub glBlendFunc Lib "opengl32.dll" (ByVal sfactor As Long, ByVal dfactor As Long)
Public Declare Sub glAlphaFunc Lib "opengl32.dll" (ByVal func As Long, ByVal ref As Single)

Public Declare Sub glMatrixMode Lib "opengl32.dll" (ByVal mode As Long)
Public Declare Sub glLoadIdentity Lib "opengl32.dll" ()
Public Declare Sub glOrtho Lib "opengl32.dll" (ByVal left As Double, ByVal right As Double, ByVal bottom As Double, ByVal top As Double, ByVal zNear As Double, ByVal zFar As Double)

Public Declare Sub glBegin Lib "opengl32.dll" (ByVal mode As Long)
Public Declare Sub glEnd Lib "opengl32.dll" ()
Public Declare Sub glColor4f Lib "opengl32.dll" (ByVal red As Single, ByVal green As Single, ByVal blue As Single, ByVal alpha As Single)
Public Declare Sub glTexCoord2f Lib "opengl32.dll" (ByVal s As Single, ByVal t As Single)
Public Declare Sub glVertex2f Lib "opengl32.dll" (ByVal x As Single, ByVal y As Single)
Public Declare Sub glVertex4f Lib "opengl32.dll" (ByVal x As Single, ByVal y As Single, ByVal z As Single, ByVal w As Single)

Public Declare Sub glGenTextures Lib "opengl32.dll" (ByVal n As Long, ByRef textures As Long)
Public Declare Sub glDeleteTextures Lib "opengl32.dll" (ByVal n As Long, ByRef textures As Long)
Public Declare Sub glBindTexture Lib "opengl32.dll" (ByVal target As Long, ByVal texture As Long)
Public Declare Sub glTexParameteri Lib "opengl32.dll" (ByVal target As Long, ByVal pname As Long, ByVal param As Long)
Public Declare Sub glTexEnvi Lib "opengl32.dll" (ByVal target As Long, ByVal pname As Long, ByVal param As Long)
Public Declare Sub glTexEnvfv Lib "opengl32.dll" (ByVal target As Long, ByVal pname As Long, ByRef params As Single)
Public Declare Sub glTexImage2D Lib "opengl32.dll" ( _
    ByVal target As Long, ByVal level As Long, ByVal internalformat As Long, _
    ByVal width As Long, ByVal height As Long, ByVal border As Long, _
    ByVal format As Long, ByVal dataType As Long, ByVal pixels As Long)

' --- OpenGL 기본 상수 ---
Public Const GL_DEPTH_BUFFER_BIT As Long = &H100&
Public Const GL_COLOR_BUFFER_BIT As Long = &H4000&

Public Const GL_TRIANGLES As Long = 4&
Public Const GL_QUADS As Long = 7&

Public Const GL_LEQUAL As Long = &H203&
Public Const GL_GREATER As Long = &H204&
Public Const GL_ALWAYS As Long = &H207&

Public Const GL_ZERO As Long = &H0&
Public Const GL_ONE As Long = &H1&
Public Const GL_SRC_COLOR As Long = &H300&
Public Const GL_SRC_ALPHA As Long = &H302&
Public Const GL_ONE_MINUS_SRC_ALPHA As Long = &H303&
Public Const GL_DST_COLOR As Long = &H306&

Public Const GL_FRONT As Long = &H404&
Public Const GL_BACK As Long = &H405&
Public Const GL_FRONT_AND_BACK As Long = &H408&
Public Const GL_CW As Long = &H900&
Public Const GL_CCW As Long = &H901&

Public Const GL_CULL_FACE As Long = &HB44&
Public Const GL_DEPTH_TEST As Long = &HB71&
Public Const GL_ALPHA_TEST As Long = &HBC0&
Public Const GL_BLEND As Long = &HBE2&
Public Const GL_SCISSOR_TEST As Long = &HC11&
Public Const GL_TEXTURE_2D As Long = &HDE1&
Public Const GL_POLYGON_OFFSET_FILL As Long = &H8037&

Public Const GL_MODELVIEW As Long = &H1700&
Public Const GL_PROJECTION As Long = &H1701&
Public Const GL_TEXTURE As Long = &H1702&

Public Const GL_UNSIGNED_BYTE As Long = &H1401&
Public Const GL_RGBA As Long = &H1908&

Public Const GL_ADD As Long = &H104&
Public Const GL_MODULATE As Long = &H2100&
Public Const GL_DECAL As Long = &H2101&
Public Const GL_TEXTURE_ENV_MODE As Long = &H2200&
Public Const GL_TEXTURE_ENV_COLOR As Long = &H2201&
Public Const GL_TEXTURE_ENV As Long = &H2300&

Public Const GL_NEAREST As Long = &H2600&
Public Const GL_LINEAR As Long = &H2601&
Public Const GL_TEXTURE_MAG_FILTER As Long = &H2800&
Public Const GL_TEXTURE_MIN_FILTER As Long = &H2801&
Public Const GL_TEXTURE_WRAP_S As Long = &H2802&
Public Const GL_TEXTURE_WRAP_T As Long = &H2803&
Public Const GL_CLAMP As Long = &H2900&
Public Const GL_REPEAT As Long = &H2901&
Public Const GL_CLAMP_TO_EDGE As Long = &H812F&
Public Const GL_MIRRORED_REPEAT As Long = &H8370&

' --- OpenGL 1.3 GL_COMBINE / GL_INTERPOLATE 상수 ---
Public Const GL_COMBINE As Long = &H8570&
Public Const GL_COMBINE_RGB As Long = &H8571&
Public Const GL_COMBINE_ALPHA As Long = &H8572&
Public Const GL_INTERPOLATE As Long = &H8575&
Public Const GL_CONSTANT As Long = &H8576&
Public Const GL_PRIMARY_COLOR As Long = &H8577&
Public Const GL_SRC0_RGB As Long = &H8580&
Public Const GL_SRC1_RGB As Long = &H8581&
Public Const GL_SRC2_RGB As Long = &H8582&
Public Const GL_SRC0_ALPHA As Long = &H8588&
Public Const GL_SRC1_ALPHA As Long = &H8589&
Public Const GL_SRC2_ALPHA As Long = &H858A&
Public Const GL_OPERAND0_RGB As Long = &H8590&
Public Const GL_OPERAND1_RGB As Long = &H8591&
Public Const GL_OPERAND2_RGB As Long = &H8592&
Public Const GL_OPERAND0_ALPHA As Long = &H8598&
Public Const GL_OPERAND1_ALPHA As Long = &H8599&
Public Const GL_OPERAND2_ALPHA As Long = &H859A&

' --- 공용 창 크기 / 프레임 상태 ---
Public g_WinWidth As Long
Public g_WinHeight As Long
Public g_FrameRendered As Boolean

' --- OpenGL 1.1 Vertex Array API (modOpengl.bas 선언부에 추가) ---
Public Declare Sub glEnableClientState Lib "opengl32.dll" (ByVal arr As Long)
Public Declare Sub glDisableClientState Lib "opengl32.dll" (ByVal arr As Long)
Public Declare Sub glVertexPointer Lib "opengl32.dll" ( _
    ByVal size As Long, ByVal dataType As Long, ByVal stride As Long, ByRef pointer As Any)
Public Declare Sub glColorPointer Lib "opengl32.dll" ( _
    ByVal size As Long, ByVal dataType As Long, ByVal stride As Long, ByRef pointer As Any)
Public Declare Sub glTexCoordPointer Lib "opengl32.dll" ( _
    ByVal size As Long, ByVal dataType As Long, ByVal stride As Long, ByRef pointer As Any)
Public Declare Sub glDrawArrays Lib "opengl32.dll" ( _
    ByVal mode As Long, ByVal first As Long, ByVal count As Long)

' --- OpenGL 1.1 Vertex Array 상수 (modOpengl.bas 상수부에 추가) ---
Public Const GL_FLOAT As Long = &H1406&
Public Const GL_VERTEX_ARRAY As Long = &H8074&
Public Const GL_COLOR_ARRAY As Long = &H8076&
Public Const GL_TEXTURE_COORD_ARRAY As Long = &H8078&

' === WGL (VB6 PictureBox 직접 OpenGL 바인딩) ===
Private Type PIXELFORMATDESCRIPTOR
    nSize As Integer
    nVersion As Integer
    dwFlags As Long
    iPixelType As Byte
    cColorBits As Byte
    cRedBits As Byte
    cRedShift As Byte
    cGreenBits As Byte
    cGreenShift As Byte
    cBlueBits As Byte
    cBlueShift As Byte
    cAlphaBits As Byte
    cAlphaShift As Byte
    cAccumBits As Byte
    cAccumRedBits As Byte
    cAccumGreenBits As Byte
    cAccumBlueBits As Byte
    cAccumAlphaBits As Byte
    cDepthBits As Byte
    cStencilBits As Byte
    cAuxBuffers As Byte
    iLayerType As Byte
    bReserved As Byte
    dwLayerMask As Long
    dwVisibleMask As Long
    dwDamageMask As Long
End Type

Private Declare Function ChoosePixelFormat Lib "gdi32.dll" ( _
    ByVal hdc As Long, ByRef ppfd As PIXELFORMATDESCRIPTOR) As Long
Private Declare Function SetPixelFormat Lib "gdi32.dll" ( _
    ByVal hdc As Long, ByVal iPixelFormat As Long, ByRef ppfd As PIXELFORMATDESCRIPTOR) As Long
Private Declare Function SwapBuffers Lib "gdi32.dll" (ByVal hdc As Long) As Long
Private Declare Function wglCreateContext Lib "opengl32.dll" (ByVal hdc As Long) As Long
Private Declare Function wglMakeCurrent Lib "opengl32.dll" (ByVal hdc As Long, ByVal hglrc As Long) As Long
Private Declare Function wglDeleteContext Lib "opengl32.dll" (ByVal hglrc As Long) As Long

Private Const PFD_DRAW_TO_WINDOW As Long = &H4&
Private Const PFD_SUPPORT_OPENGL As Long = &H20&
Private Const PFD_DOUBLEBUFFER As Long = &H1&

Public g_WGL_HDC As Long
Public g_WGL_HRC As Long

Public Sub GL_Resize(ByVal width As Long, ByVal height As Long)
    If width <= 0 Or height <= 0 Then Exit Sub
    g_WinWidth = width
    g_WinHeight = height
    If g_WGL_HRC <> 0 Then glViewport 0, 0, width, height
End Sub

Public Function WGL_CreateContext(ByVal targetHDC As Long, ByVal width As Long, ByVal height As Long) As Boolean
    Dim pfd As PIXELFORMATDESCRIPTOR
    Dim fmt As Long

    pfd.nSize = 40
    pfd.nVersion = 1
    pfd.dwFlags = PFD_DRAW_TO_WINDOW Or PFD_SUPPORT_OPENGL Or PFD_DOUBLEBUFFER
    pfd.iPixelType = 0
    pfd.cColorBits = 32
    pfd.cDepthBits = 24
    pfd.cStencilBits = 8
    pfd.iLayerType = 0

    fmt = ChoosePixelFormat(targetHDC, pfd)
    If fmt = 0 Then Exit Function
    If SetPixelFormat(targetHDC, fmt, pfd) = 0 Then Exit Function

    g_WGL_HRC = wglCreateContext(targetHDC)
    If g_WGL_HRC = 0 Then Exit Function
    If wglMakeCurrent(targetHDC, g_WGL_HRC) = 0 Then
        wglDeleteContext g_WGL_HRC
        g_WGL_HRC = 0
        Exit Function
    End If

    g_WGL_HDC = targetHDC
    GL_InitRenderer width, height
    WGL_CreateContext = True
End Function

Public Sub WGL_SwapBuffers()
    If g_WGL_HDC <> 0 Then SwapBuffers g_WGL_HDC
End Sub

Public Sub WGL_DestroyContext()
    If g_WGL_HRC <> 0 Then
        wglMakeCurrent 0&, 0&
        wglDeleteContext g_WGL_HRC
        g_WGL_HRC = 0
    End If
    g_WGL_HDC = 0
End Sub

Public Sub GL_InitRenderer(ByVal width As Long, ByVal height As Long)
    g_WinWidth = width
    g_WinHeight = height
    g_FrameRendered = False

    glViewport 0, 0, width, height
    glClearColor 0!, 0!, 0!, 1!
    glClearDepth 1#
    glEnable GL_DEPTH_TEST
    glDepthFunc GL_LEQUAL
    glFrontFace GL_CCW
    glBlendFunc GL_SRC_ALPHA, GL_ONE_MINUS_SRC_ALPHA
    glTexEnvi GL_TEXTURE_ENV, GL_TEXTURE_ENV_MODE, GL_MODULATE

    glMatrixMode GL_PROJECTION
    glLoadIdentity
    glMatrixMode GL_MODELVIEW
    glLoadIdentity

    glClear GL_COLOR_BUFFER_BIT Or GL_DEPTH_BUFFER_BIT
End Sub


