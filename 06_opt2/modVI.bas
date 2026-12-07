Attribute VB_Name = "modVI"
Option Explicit

Public g_VI_FrameCount As Long
Public g_InstsPerFrame As Long
Private m_ViOriginLogged As Boolean

Public Sub VI_Reset()
    g_VI_FrameCount = 0
    ' NWR: 260,000 * 3 = 780,000틱/프레임, 그 외: 390,000 * 2 = 780,000틱/프레임
    If left$(g_RomInfo.GameID, 3) = "NWR" Then
        g_InstsPerFrame = 260000
    Else
        g_InstsPerFrame = 390000
    End If
    m_ViOriginLogged = False
End Sub

' --- 1프레임(60Hz/50Hz VI 주기) CPU 실행 및 VI_CURRENT / VI_INTR / AI FIFO 스케줄링 ---
Public Sub VI_RunOneFrame()
    Const SLICES As Long = 64
    Dim instsPerSlice As Long
    Dim s As Long
    Dim maxLine As Long
    Dim prevLine As Long, curLine As Long
    Dim targetLine As Long
    Dim intrFired As Boolean

    instsPerSlice = g_InstsPerFrame \ SLICES

    ' NTSC(524) / PAL(624) 자동 대응
    If g_VI_VSync > 100 And g_VI_VSync <= 700 Then
        maxLine = g_VI_VSync And &H3FE&
    Else
        maxLine = 524&
    End If

    prevLine = -1
    intrFired = False

    For s = 0 To SLICES - 1
        curLine = ((s * maxLine) \ (SLICES - 1)) And &H3FE&
        g_VI_Current = curLine

        targetLine = g_VI_Intr And &H3FE&
        If (Not intrFired) And targetLine <= maxLine Then
            If prevLine < targetLine And curLine >= targetLine Then
                MI_SetInterrupt MI_INTR_VI
                intrFired = True
            End If
        End If

        CPU_RunSlice instsPerSlice
        AI_StepSlice SLICES
        If g_BP_Hit Then Exit Sub
        prevLine = curLine
    Next s

    g_VI_FrameCount = g_VI_FrameCount + 1

    If (Not m_ViOriginLogged) And g_VI_Origin <> 0 Then
        m_ViOriginLogged = True
        Debug.Print "[VI] 프레임버퍼 활성화! Origin=" & Hex32(g_VI_Origin) & _
                    " Width=" & g_VI_Width & " Status=" & Hex32(g_VI_Status)
    End If
End Sub

