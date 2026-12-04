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
Public Declare Sub glTexImage2D Lib "opengl32.dll" ( _
    ByVal target As Long, ByVal level As Long, ByVal internalformat As Long, _
    ByVal width As Long, ByVal height As Long, ByVal border As Long, _
    ByVal format As Long, ByVal dataType As Long, ByVal pixels As Long)

' --- OpenGL 상수 ---
Public Const GL_DEPTH_BUFFER_BIT As Long = &H100&
Public Const GL_COLOR_BUFFER_BIT As Long = &H4000&

Public Const GL_TRIANGLES As Long = 4&
Public Const GL_QUADS As Long = 7&

Public Const GL_LEQUAL As Long = &H203&
Public Const GL_GREATER As Long = &H204&

Public Const GL_FRONT As Long = &H404&
Public Const GL_BACK As Long = &H405&
Public Const GL_CCW As Long = &H901&

Public Const GL_CULL_FACE As Long = &HB44&
Public Const GL_DEPTH_TEST As Long = &HB71&
Public Const GL_ALPHA_TEST As Long = &HBC0&
Public Const GL_BLEND As Long = &HBE2&
Public Const GL_SCISSOR_TEST As Long = &HC11&
Public Const GL_TEXTURE_2D As Long = &HDE1&

Public Const GL_SRC_ALPHA As Long = &H302&
Public Const GL_ONE_MINUS_SRC_ALPHA As Long = &H303&

Public Const GL_MODELVIEW As Long = &H1700&
Public Const GL_PROJECTION As Long = &H1701&

Public Const GL_UNSIGNED_BYTE As Long = &H1401&
Public Const GL_RGBA As Long = &H1908&

Public Const GL_TEXTURE_ENV As Long = &H2300&
Public Const GL_TEXTURE_ENV_MODE As Long = &H2200&
Public Const GL_MODULATE As Long = &H2100&

Public Const GL_TEXTURE_MAG_FILTER As Long = &H2800&
Public Const GL_TEXTURE_MIN_FILTER As Long = &H2801&
Public Const GL_TEXTURE_WRAP_S As Long = &H2802&
Public Const GL_TEXTURE_WRAP_T As Long = &H2803&
Public Const GL_NEAREST As Long = &H2600&
Public Const GL_LINEAR As Long = &H2601&
Public Const GL_REPEAT As Long = &H2901&
Public Const GL_CLAMP_TO_EDGE As Long = &H812F&
Public Const GL_MIRRORED_REPEAT As Long = &H8370&

' 현재 SDL2 창 크기 (시저 및 2D 좌표 변환에 사용)
Public g_WinWidth As Long
Public g_WinHeight As Long
Public g_FrameRendered As Boolean

'Public Const GL_MODULATE As Long = &H2100&
Public Const GL_DECAL As Long = &H2101&
Public Const GL_ADD As Long = &H104&

' API 선언부(glDepthFunc 아래 등)에 추가
Public Declare Sub glPolygonOffset Lib "opengl32.dll" (ByVal factor As Single, ByVal units As Single)

' 상수부(GL_CCW 근처)에 추가
Public Const GL_CW As Long = &H900&
Public Const GL_POLYGON_OFFSET_FILL As Long = &H8037&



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

Public Sub GL_Resize(ByVal width As Long, ByVal height As Long)
    If width <= 0 Or height <= 0 Then Exit Sub
    g_WinWidth = width
    g_WinHeight = height
    glViewport 0, 0, width, height
End Sub

