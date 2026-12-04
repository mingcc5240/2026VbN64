Attribute VB_Name = "modVI"
Option Explicit

Public g_VI_FrameCount As Long
Public g_InstsPerFrame As Long
Private m_ViOriginLogged As Boolean

Public Sub VI_Reset()
    g_VI_FrameCount = 0
    ' 유휴 스레드 스킵이 내장되어 있어 충분한 예산을 주어도 유휴 구간 오버헤드 없음
    g_InstsPerFrame = 300000
    m_ViOriginLogged = False
End Sub

' --- 1프레임(60Hz VI 주기) 분량의 CPU 실행 및 VI_CURRENT / VI_INTR 스케줄링 ---
Public Sub VI_RunOneFrame()
    Const SLICES As Long = 64
    Dim instsPerSlice As Long
    Dim s As Long
    Dim prevLine As Long, curLine As Long
    Dim targetLine As Long
    Dim intrFired As Boolean

    instsPerSlice = g_InstsPerFrame \ SLICES
    prevLine = -1
    intrFired = False

    For s = 0 To SLICES - 1
        curLine = ((s * 524&) \ (SLICES - 1)) And &H3FE&
        g_VI_Current = curLine

        ' VI_INTR 라인 통과 시 정확히 1회 VI 인터럽트 발생
        targetLine = g_VI_Intr And &H3FE&
        If (Not intrFired) And targetLine <= 524& Then
            If prevLine < targetLine And curLine >= targetLine Then
                MI_SetInterrupt MI_INTR_VI
                intrFired = True
            End If
        End If

        CPU_RunSlice instsPerSlice

        prevLine = curLine
    Next s

    g_VI_FrameCount = g_VI_FrameCount + 1

    ' VI 프레임버퍼 주소가 처음 설정되었을 때 진단 로그 1회 출력
    If (Not m_ViOriginLogged) And g_VI_Origin <> 0 Then
        m_ViOriginLogged = True
        Debug.Print "[VI] 프레임버퍼 활성화! Origin=" & Hex32(g_VI_Origin) & _
                    " Width=" & g_VI_Width & " Status=" & Hex32(g_VI_Status)
    End If
End Sub

