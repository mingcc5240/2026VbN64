Attribute VB_Name = "modVI"
Option Explicit

Public g_VI_FrameCount As Long
Public g_InstsPerFrame As Long
Private m_ViOriginLogged As Boolean

Public Sub VI_Reset()
    g_VI_FrameCount = 0
    ' IDE 실행 시 반응성을 위해 기본 120,000 명령어/프레임 (네이티브 EXE 컴파일 시 300,000~500,000 권장)
    g_InstsPerFrame = 240000 '450000 '120000
    m_ViOriginLogged = False
End Sub

' --- 1프레임(60Hz VI 주기) 분량의 CPU 실행 및 VI_CURRENT / VI_INTR 스케줄링 ---
Public Sub VI_RunOneFrame()
    Const SLICES As Long = 64
    Dim instsPerSlice As Long
    Dim s As Long, k As Long
    Dim prevLine As Long, curLine As Long
    Dim targetLine As Long
    Dim intrFired As Boolean
  
  '　Dim physPC As Long, remInsts As Long, cDiff As Double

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

        'For k = 1 To instsPerSlice
        '    CPU_Step
        'Next k
        '＇＇＇＇＇＇＇＇＇＇＇＇＇＇＇
        Dim physPC As Long, remInsts As Long, cDiff As Double

        For k = 1 To instsPerSlice
            ' 32명령어마다 유휴 스레드(BEQ $zero,$zero,-1 + NOP) 감지 시 남은 슬라이스 고속 스킵
            If (k And 31&) = 1& Then
                If Not g_NextDelaySlot Then
                    If (g_CP0(12) And g_CP0(13) And &HFF00&) = 0 Then
                        If (g_PC And &HC0000000) = &H80000000 Then
                            physPC = g_PC And &H1FFFFFFF
                            If physPC < RDRAM_ALLOC_SIZE - 7 Then
                                If ReadBE32Arr(g_RDRAM, physPC) = &H1000FFFF And _
                                   ReadBE32Arr(g_RDRAM, physPC + 4) = 0& Then
                                    remInsts = instsPerSlice - k + 1
                                    cDiff = U32ToDbl(g_CP0(11)) - U32ToDbl(g_CP0(9))
                                    If cDiff < 0# Then cDiff = cDiff + TWO_POW_32
                                    If cDiff > 6# And (CDbl(remInsts) * 6# < cDiff) Then
                                        g_CP0(9) = AddU32(g_CP0(9), remInsts * 6&)
                                        Exit For
                                    End If
                                End If
                            End If
                        End If
                    End If
                End If
            End If
            CPU_Step
        Next k
  
  
        '＇＇＇＇＇＇＇＇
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

