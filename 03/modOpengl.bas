Attribute VB_Name = "modOpengl"
Option Explicit

' --- OpenGL 1.1 API (Windows opengl32.dll은 __stdcall) ---
Public Declare Sub glViewport Lib "opengl32.dll" (ByVal x As Long, ByVal y As Long, ByVal width As Long, ByVal height As Long)
Public Declare Sub glClearColor Lib "opengl32.dll" (ByVal red As Single, ByVal green As Single, ByVal blue As Single, ByVal alpha As Single)
Public Declare Sub glClearDepth Lib "opengl32.dll" (ByVal depth As Double)
Public Declare Sub glClear Lib "opengl32.dll" (ByVal mask As Long)
Public Declare Sub glEnable Lib "opengl32.dll" (ByVal cap As Long)
Public Declare Sub glMatrixMode Lib "opengl32.dll" (ByVal mode As Long)
Public Declare Sub glLoadIdentity Lib "opengl32.dll" ()
Public Declare Sub glOrtho Lib "opengl32.dll" (ByVal left As Double, ByVal right As Double, ByVal bottom As Double, ByVal top As Double, ByVal zNear As Double, ByVal zFar As Double)
Public Declare Sub glRotatef Lib "opengl32.dll" (ByVal angle As Single, ByVal x As Single, ByVal y As Single, ByVal z As Single)
Public Declare Sub glBegin Lib "opengl32.dll" (ByVal mode As Long)
Public Declare Sub glEnd Lib "opengl32.dll" ()
Public Declare Sub glColor3f Lib "opengl32.dll" (ByVal red As Single, ByVal green As Single, ByVal blue As Single)
Public Declare Sub glVertex3f Lib "opengl32.dll" (ByVal x As Single, ByVal y As Single, ByVal z As Single)

Public Const GL_DEPTH_BUFFER_BIT As Long = &H100&
Public Const GL_COLOR_BUFFER_BIT As Long = &H4000&
Public Const GL_DEPTH_TEST As Long = &HB71&
Public Const GL_TRIANGLES As Long = 4&
Public Const GL_MODELVIEW As Long = &H1700&
Public Const GL_PROJECTION As Long = &H1701&

Public Sub GL_InitRenderer(ByVal width As Long, ByVal height As Long)
    glViewport 0, 0, width, height
    glEnable GL_DEPTH_TEST
    glClearColor 0.08!, 0.12!, 0.25!, 1!
    glClearDepth 1#

    glMatrixMode GL_PROJECTION
    glLoadIdentity
    glOrtho -1.333, 1.333, -1#, 1#, -10#, 10#

    glMatrixMode GL_MODELVIEW
    glLoadIdentity
End Sub

' 1단계 동작 검증용 3D 회전 삼각형 (5단계에서 Fast3D HLE 렌더러로 대체)
Public Sub GL_RenderTestFrame(ByVal angleDeg As Single)
    glClear GL_COLOR_BUFFER_BIT Or GL_DEPTH_BUFFER_BIT

    glMatrixMode GL_MODELVIEW
    glLoadIdentity
    glRotatef angleDeg, 0!, 1!, 0!

    glBegin GL_TRIANGLES
        glColor3f 1!, 0.2!, 0.2!
        glVertex3f 0!, 0.6!, 0!

        glColor3f 0.2!, 1!, 0.2!
        glVertex3f -0.6!, -0.5!, 0!

        glColor3f 0.2!, 0.4!, 1!
        glVertex3f 0.6!, -0.5!, 0!
    glEnd
End Sub
