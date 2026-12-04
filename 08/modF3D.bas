Attribute VB_Name = "modF3D"
Option Explicit

Private Declare Sub CopyMemory Lib "kernel32.dll" Alias "RtlMoveMemory" ( _
    ByRef Destination As Any, ByRef Source As Any, ByVal Length As Long)

' --- 공통 Geometry Mode 플래그 ---
Private Const G_ZBUFFER As Long = &H1&
Private Const G_SHADE As Long = &H4&
Private Const G_LIGHTING As Long = &H20000
Private Const G_TEXTURE_GEN As Long = &H40000

' F3D / F3DEX 컬링 비트 vs F3DEX2 컬링 비트
Private Const G_CULL_FRONT_F3D As Long = &H1000&
Private Const G_CULL_BACK_F3D As Long = &H2000&
Private Const G_CULL_FRONT_EX2 As Long = &H200&
Private Const G_CULL_BACK_EX2 As Long = &H400&

Private Const INV_255 As Single = 3.921569E-03!

' --- 4x4 행렬 ---
Private Type Mtx44
    m(0 To 15) As Single
End Type

' --- 정점 버퍼 (F3D=16 / F3DEX·F3DEX2=32 슬롯) ---
Private Type F3DVertex
    cx As Single
    cy As Single
    cz As Single
    cw As Single
    sTexel As Single
    tTexel As Single
    r As Single
    g As Single
    b As Single
    a As Single
End Type

' --- 조명 (최대 8개: 0..numLights-1 방향광, numLights 환경광) ---
Private Type F3DLight
    r As Single
    g As Single
    b As Single
    dx As Single
    dy As Single
    dz As Single
End Type

' --- RDP 타일 디스크립터 (0..7) ---
Private Type RDPTile
    fmt As Long
    siz As Long
    line As Long
    tmem As Long
    palette As Long
    cmT As Long
    maskT As Long
    shiftT As Long
    cmS As Long
    maskS As Long
    shiftS As Long
    uls As Long
    ult As Long
    lrs As Long
    lrt As Long
End Type

' --- OpenGL 텍스처 캐시 (256슬롯 - 젤다 OoT 다중 텍스처 대응) ---
Private Const TEX_CACHE_SIZE As Long = 256
Private Type TexCacheEntry
    glId As Long
    hashKey As Long
    fmt As Long
    siz As Long
    w As Long
    h As Long
    cmS As Long
    cmT As Long
    lastUsed As Long
End Type

' --- F3D / F3DEX2 상태 변수 ---
Private m_Segments(0 To 15) As Long
Private m_DLStack(0 To 63) As Long
Private m_DLStackPtr As Long

Private m_ProjMtx As Mtx44
Private m_MVStack(0 To 31) As Mtx44
Private m_MVPtr As Long
Private m_MVPMtx As Mtx44

Private m_Vtx(0 To 31) As F3DVertex
Private m_Lights(0 To 7) As F3DLight
Private m_NumLights As Long

Private m_GeomMode As Long
Private m_OtherModeL As Long
Private m_OtherModeH As Long
Private m_CombineHi As Long
Private m_CombineLo As Long
Private m_Half1 As Long
Private m_Half2 As Long

' 컴바이너 해석 캐시
'Private m_CombUseTex As Boolean
'Private m_CombUseShade As Boolean
'Private m_CombUsePrim As Boolean
'Private m_CombUseEnv As Boolean
'Private m_CombUseShadeA As Boolean
'Private m_CombUsePrimA As Boolean
'Private m_CombUseEnvA As Boolean
'Private m_CombTexMode As Long ' 0 = GL_MODULATE, 1 = GL_ADD, 2 = GL_DECAL

' 컴바이너 해석 캐시
Private m_CombUseTex As Boolean
Private m_CombUseTexA As Boolean
Private m_CombUseShade As Boolean
Private m_CombUsePrim As Boolean
Private m_CombUseEnv As Boolean
Private m_CombMulPrim As Boolean
Private m_CombMulEnv As Boolean
Private m_CombUseShadeA As Boolean
Private m_CombUsePrimA As Boolean
Private m_CombUseEnvA As Boolean
Private m_CombTexMode As Long ' 0 = GL_MODULATE, 1 = GL_ADD, 2 = GL_DECAL

' 컬러 레지스터
Private m_FillColor As Long
Private m_PrimR As Single, m_PrimG As Single, m_PrimB As Single, m_PrimA As Single
Private m_EnvR As Single, m_EnvG As Single, m_EnvB As Single, m_EnvA As Single
Private m_FogR As Single, m_FogG As Single, m_FogB As Single, m_FogA As Single

' 이미지 및 텍스처 상태
Private m_ColorImgAddr As Long
Private m_ColorImgWidth As Long
Private m_DepthImgAddr As Long
Private m_TImgAddr As Long
Private m_TImgFmt As Long
Private m_TImgSiz As Long
Private m_TImgWidth As Long

Private m_TexOn As Boolean
Private m_TexTile As Long
Private m_TexScaleS As Single
Private m_TexScaleT As Single

Private m_Tiles(0 To 7) As RDPTile
Private m_TMEM(0 To 4095) As Byte
Private m_TLUT_R(0 To 255) As Byte
Private m_TLUT_G(0 To 255) As Byte
Private m_TLUT_B(0 To 255) As Byte
Private m_TLUT_A(0 To 255) As Byte

Private m_TexCache(0 To TEX_CACHE_SIZE - 1) As TexCacheEntry
Private m_TexRGBA() As Byte
Private m_CacheUseCounter As Long
Private m_ActiveTexId As Long
Private m_ActiveTexW As Long
Private m_ActiveTexH As Long
Private m_TileDirty As Boolean
Private m_LastBoundTile As Long

' 삼각형 배칭 상태 및 사전 계산 컬러/알파 모드
Private m_InTriBatch As Boolean
Private m_BatchUseTex As Boolean
Private m_BatchColorMode As Long ' 0=White, 1=Shade, 2=Shade*Env, 3=Shade*Prim, 4=Shade*Env*Prim, 5=Const
Private m_BatchConstR As Single, m_BatchConstG As Single, m_BatchConstB As Single
Private m_BatchAlphaMode As Long ' 0=Const, 1=ShadeA
Private m_BatchConstA As Single
Private m_BatchUls As Single, m_BatchUlt As Single
Private m_BatchInvW As Single, m_BatchInvH As Single
Private m_BatchShiftS As Single, m_BatchShiftT As Single

' 뷰포트
Private m_VpScaleX As Single, m_VpScaleY As Single
Private m_VpTransX As Single, m_VpTransY As Single

' 통계
Public g_F3D_TriCount As Long

Public g_DumpNextDL As Boolean

' =============================================================================
' 초기화 및 리셋
' =============================================================================
Public Sub F3D_Reset()
    Dim i As Long
    Erase m_Segments
    Erase m_TMEM
    m_DLStackPtr = 0
    m_MVPtr = 0
    SetIdentity m_ProjMtx
    SetIdentity m_MVStack(0)
    SetIdentity m_MVPMtx

    m_GeomMode = 0
    m_OtherModeL = 0
    m_OtherModeH = 0
    m_CombineHi = 0: m_CombineLo = 0
    m_Half1 = 0: m_Half2 = 0
    m_CombTexMode = 0
    m_NumLights = 1
    m_ColorImgAddr = 0: m_ColorImgWidth = 320
    m_DepthImgAddr = 0
    m_TexOn = False: m_TexTile = 0
    m_TexScaleS = 1!: m_TexScaleT = 1!
    m_PrimR = 1!: m_PrimG = 1!: m_PrimB = 1!: m_PrimA = 1!
    m_EnvR = 1!: m_EnvG = 1!: m_EnvB = 1!: m_EnvA = 1!
    m_FogR = 0!: m_FogG = 0!: m_FogB = 0!: m_FogA = 1!

    m_VpScaleX = 160!: m_VpScaleY = 120!
    m_VpTransX = 160!: m_VpTransY = 120!

    m_CacheUseCounter = 0
    m_ActiveTexId = 0
    m_TileDirty = True
    m_LastBoundTile = -1
    m_InTriBatch = False

    ReDim m_TexRGBA(0 To 262143)

    For i = 0 To TEX_CACHE_SIZE - 1
        If m_TexCache(i).glId <> 0 Then
            glDeleteTextures 1&, m_TexCache(i).glId
            m_TexCache(i).glId = 0
        End If
        m_TexCache(i).hashKey = 0
        m_TexCache(i).lastUsed = 0
    Next i
End Sub

Private Sub FlushTriBatch()
    If m_InTriBatch Then
        glEnd
        m_InTriBatch = False
    End If
End Sub

Private Sub Apply3DViewport()
    Dim vpW As Single, vpH As Single, vpLeft As Single, vpTop As Single
    Dim glX As Long, glY As Long, glW As Long, glH As Long

    vpW = Abs(m_VpScaleX) * 2!
    vpH = Abs(m_VpScaleY) * 2!
    If vpW < 16! Or vpH < 16! Then
        glViewport 0, 0, g_WinWidth, g_WinHeight
        Exit Sub
    End If

    vpLeft = m_VpTransX - Abs(m_VpScaleX)
    vpTop = m_VpTransY - Abs(m_VpScaleY)
    glX = CLng(vpLeft * CSng(g_WinWidth) / 320!)
    glW = CLng(vpW * CSng(g_WinWidth) / 320!)
    glH = CLng(vpH * CSng(g_WinHeight) / 240!)
    glY = g_WinHeight - CLng((vpTop + vpH) * CSng(g_WinHeight) / 240!)

    If glW >= 16 And glH >= 16 Then
        glViewport glX, glY, glW, glH
    Else
        glViewport 0, 0, g_WinWidth, g_WinHeight
    End If
End Sub

Private Function SegToPhys(ByVal segAddr As Long) As Long
    Dim seg As Long
    If segAddr < 0 Then
        SegToPhys = segAddr And &H1FFFFFFF
    Else
        seg = (segAddr \ &H1000000) And &HF&
        SegToPhys = (m_Segments(seg) + (segAddr And &HFFFFFF)) And &H7FFFFF
    End If
End Function

' =============================================================================
' 통합 디스플레이 리스트 인터프리터 (F3D / F3DEX / F3DEX2 자동 분기)
' =============================================================================
Public Sub F3D_ProcessDisplayList(ByVal startAddr As Long)
    Dim pc As Long
    Dim w0 As Long, w1 As Long, cmd As Long
    Dim nextW0 As Long, nextW1 As Long, nextCmd As Long
    Dim sRaw As Long, tRaw As Long, dsdx As Long, dtdy As Long
    Dim cmdCount As Long
    Dim targetAddr As Long
    Dim isEX2 As Boolean, isEX1 As Boolean
    Dim numPop As Long

    pc = SegToPhys(startAddr)
    m_DLStackPtr = 0
    m_MVPtr = 0
    SetIdentity m_MVStack(0)
    m_ActiveTexId = 0
    m_TileDirty = True
    m_LastBoundTile = -1
    m_InTriBatch = False
    g_F3D_TriCount = 0

    isEX2 = (g_GfxUcode = UCODE_F3DEX2)
    isEX1 = (g_GfxUcode = UCODE_F3DEX)

    glViewport 0, 0, g_WinWidth, g_WinHeight
    glDisable GL_SCISSOR_TEST

    glMatrixMode GL_PROJECTION
    glLoadIdentity
    glMatrixMode GL_MODELVIEW
    glLoadIdentity

    Do While cmdCount < 120000
        If pc < 0 Or pc + 7 >= RDRAM_ALLOC_SIZE Then Exit Do

        w0 = ReadBE32Arr(g_RDRAM, pc)
        w1 = ReadBE32Arr(g_RDRAM, pc + 4)
        pc = pc + 8
        cmdCount = cmdCount + 1

        If w0 < 0 Then
            cmd = ((w0 And &H7FFFFFFF) \ &H1000000) Or &H80&
        Else
            cmd = w0 \ &H1000000
        End If

        ' --- 1. 공통 RDP 명령어 (0xE4 ~ 0xFF) ---
        If cmd >= &HE4& Then
            Select Case cmd
                Case &HE4&, &HE5& ' G_TEXRECT / G_TEXRECTFLIP
                    FlushTriBatch
                    sRaw = 0: tRaw = 0: dsdx = 1024: dtdy = 1024
                    If pc + 7 < RDRAM_ALLOC_SIZE Then
                        nextW0 = ReadBE32Arr(g_RDRAM, pc)
                        nextW1 = ReadBE32Arr(g_RDRAM, pc + 4)
                        nextCmd = SRL32(nextW0, 24)
                        If nextCmd = &HB4& Or nextCmd = &HE1& Then
                            sRaw = SignExt16(SRL32(nextW1, 16) And &HFFFF&)
                            tRaw = SignExt16(nextW1 And &HFFFF&)
                            pc = pc + 8
                        End If
                    End If
                    If pc + 7 < RDRAM_ALLOC_SIZE Then
                        nextW0 = ReadBE32Arr(g_RDRAM, pc)
                        nextW1 = ReadBE32Arr(g_RDRAM, pc + 4)
                        nextCmd = SRL32(nextW0, 24)
                        If nextCmd = &HB3& Or nextCmd = &HF1& Then
                            dsdx = SignExt16(SRL32(nextW1, 16) And &HFFFF&)
                            dtdy = SignExt16(nextW1 And &HFFFF&)
                            pc = pc + 8
                        End If
                    End If
                    Cmd_TexRect w0, w1, sRaw, tRaw, dsdx, dtdy, (cmd = &HE5&)

                Case &HED& ' G_SETSCISSOR
                    FlushTriBatch
                    Cmd_SetScissor w0, w1

                Case &HEF& ' G_RDPSETOTHERMODE
                    FlushTriBatch
                    m_OtherModeH = w0 And &HFFFFFF
                    m_OtherModeL = w1
                    DecodeCombine
                    m_TileDirty = True

                Case &HF0& ' G_LOADTLUT
                    FlushTriBatch
                    Cmd_LoadTLUT w1

                Case &HF1& ' G_RDPHALF_2
                    m_Half2 = w1

                Case &HF2& ' G_SETTILESIZE
                    FlushTriBatch
                    Cmd_SetTileSize w0, w1

                Case &HF3& ' G_LOADBLOCK
                    FlushTriBatch
                    Cmd_LoadBlock w0, w1

                Case &HF4& ' G_LOADTILE
                    FlushTriBatch
                    Cmd_LoadTile w0, w1

                Case &HF5& ' G_SETTILE
                    FlushTriBatch
                    Cmd_SetTile w0, w1

                Case &HF6& ' G_FILLRECT
                    FlushTriBatch
                    Cmd_FillRect w0, w1

                Case &HF7& ' G_SETFILLCOLOR
                    m_FillColor = w1

                Case &HF8& ' G_SETFOGCOLOR
                    m_FogR = CSng(SRL32(w1, 24) And &HFF&) * INV_255
                    m_FogG = CSng((w1 And &HFF0000) \ &H10000) * INV_255
                    m_FogB = CSng((w1 And &HFF00&) \ &H100&) * INV_255
                    m_FogA = CSng(w1 And &HFF&) * INV_255

                Case &HFA& ' G_SETPRIMCOLOR
                    FlushTriBatch
                    m_PrimR = CSng(SRL32(w1, 24) And &HFF&) * INV_255
                    m_PrimG = CSng((w1 And &HFF0000) \ &H10000) * INV_255
                    m_PrimB = CSng((w1 And &HFF00&) \ &H100&) * INV_255
                    m_PrimA = CSng(w1 And &HFF&) * INV_255

                Case &HFB& ' G_SETENVCOLOR
                    FlushTriBatch
                    m_EnvR = CSng(SRL32(w1, 24) And &HFF&) * INV_255
                    m_EnvG = CSng((w1 And &HFF0000) \ &H10000) * INV_255
                    m_EnvB = CSng((w1 And &HFF00&) \ &H100&) * INV_255
                    m_EnvA = CSng(w1 And &HFF&) * INV_255

                Case &HFC& ' G_SETCOMBINE
                    FlushTriBatch
                    m_CombineHi = w0
                    m_CombineLo = w1
                    DecodeCombine

                Case &HFD& ' G_SETTIMG
                    m_TImgFmt = SRL32(w0, 21) And 7&
                    m_TImgSiz = SRL32(w0, 19) And 3&
                    m_TImgWidth = (w0 And &HFFF&) + 1
                    m_TImgAddr = SegToPhys(w1)

                Case &HFE& ' G_SETZIMG
                    m_DepthImgAddr = SegToPhys(w1)

                Case &HFF& ' G_SETCIMG
                    FlushTriBatch
                    m_ColorImgWidth = (w0 And &HFFF&) + 1
                    m_ColorImgAddr = SegToPhys(w1)
            End Select

        ' --- 2. F3DEX2 / F3DZEX (GBI2: 젤다의 전설 OoT) ---
        ElseIf isEX2 Then
            Select Case cmd
                Case &H1& ' G_VTX (F3DEX2)
                    FlushTriBatch
                    Cmd_Vtx_EX2 w0, w1

                Case &H2& ' G_MODIFYVTX
                    FlushTriBatch
                    Cmd_ModifyVtx_EX2 w0, w1

                Case &H5& ' G_TRI1 (F3DEX2)
                    EmitTriangle (w0 And &HFF0000) \ &H20000, _
                                 (w0 And &HFF00&) \ &H200&, _
                                 (w0 And &HFF&) \ 2&

                Case &H6&, &H7& ' G_TRI2 / G_QUAD (F3DEX2)
                    EmitTriangle (w0 And &HFF0000) \ &H20000, _
                                 (w0 And &HFF00&) \ &H200&, _
                                 (w0 And &HFF&) \ 2&
                    EmitTriangle (w1 And &HFF0000) \ &H20000, _
                                 (w1 And &HFF00&) \ &H200&, _
                                 (w1 And &HFF&) \ 2&

                Case &HD7& ' G_TEXTURE (F3DEX2)
                    FlushTriBatch
                    m_TexTile = (w0 And &H700&) \ &H100&
                    m_TexOn = ((w0 And &HFF&) <> 0)
                    m_TexScaleS = CSng(U32ToDbl(SRL32(w1, 16) And &HFFFF&) / 65536#)
                    m_TexScaleT = CSng(U32ToDbl(w1 And &HFFFF&) / 65536#)
                    m_TileDirty = True

                Case &HD8& ' G_POPMTX (F3DEX2)
                    numPop = w1 \ 64&
                    If numPop < 1 Then numPop = 1
                    m_MVPtr = m_MVPtr - numPop
                    If m_MVPtr < 0 Then m_MVPtr = 0
                    UpdateMVP

                Case &HD9& ' G_GEOMETRYMODE (F3DEX2)
                    FlushTriBatch
                    m_GeomMode = (m_GeomMode And (w0 And &HFFFFFF)) Or w1

                Case &HDA& ' G_MTX (F3DEX2)
                    Cmd_MTX_EX2 w0, w1

                Case &HDB& ' G_MOVEWORD (F3DEX2)
                    Cmd_MoveWord_EX2 w0, w1

                Case &HDC& ' G_MOVEMEM (F3DEX2)
                    FlushTriBatch
                    Cmd_MoveMem_EX2 w0, w1

                Case &HDE& ' G_DL (F3DEX2)
                    targetAddr = SegToPhys(w1)
                    If ((w0 And &HFF0000) = 0) Then
                        If m_DLStackPtr < 64 Then
                            m_DLStack(m_DLStackPtr) = pc
                            m_DLStackPtr = m_DLStackPtr + 1
                        End If
                    End If
                    pc = targetAddr

                Case &HDF& ' G_ENDDL (F3DEX2)
                    If m_DLStackPtr > 0 Then
                        m_DLStackPtr = m_DLStackPtr - 1
                        pc = m_DLStack(m_DLStackPtr)
                    Else
                        Exit Do
                    End If

                Case &HE1& ' G_RDPHALF_1
                    m_Half1 = w1

                Case &HE2& ' G_SETOTHERMODE_L (F3DEX2)
                    FlushTriBatch
                    Cmd_SetOtherMode_EX2 False, w0, w1

                Case &HE3& ' G_SETOTHERMODE_H (F3DEX2)
                    FlushTriBatch
                    Cmd_SetOtherMode_EX2 True, w0, w1
            End Select

        ' --- 3. F3D / F3DEX (GBI0/GBI1: 슈퍼마리오 64) ---
        Else
            Select Case cmd
                Case &H1& ' G_MTX
                    Cmd_MTX_F3D w0, w1

                Case &H3& ' G_MOVEMEM
                    FlushTriBatch
                    Cmd_MoveMem_F3D w0, w1

                Case &H4& ' G_VTX
                    FlushTriBatch
                    If isEX1 Then
                        Cmd_Vtx_EX1 w0, w1
                    Else
                        Cmd_Vtx_F3D w0, w1
                    End If

                Case &H6& ' G_DL
                    targetAddr = SegToPhys(w1)
                    If ((w0 And &HFF0000) = 0) Then
                        If m_DLStackPtr < 64 Then
                            m_DLStack(m_DLStackPtr) = pc
                            m_DLStackPtr = m_DLStackPtr + 1
                        End If
                    End If
                    pc = targetAddr

                Case &HB1& ' G_TRI2 (F3DEX)
                    EmitTriangle (w0 And &HFF0000) \ &H20000, _
                                 (w0 And &HFF00&) \ &H200&, _
                                 (w0 And &HFF&) \ 2&
                    EmitTriangle (w1 And &HFF0000) \ &H20000, _
                                 (w1 And &HFF00&) \ &H200&, _
                                 (w1 And &HFF&) \ 2&

                Case &HB6& ' G_CLEARGEOMETRYMODE
                    FlushTriBatch
                    m_GeomMode = m_GeomMode And (Not w1)

                Case &HB7& ' G_SETGEOMETRYMODE
                    FlushTriBatch
                    m_GeomMode = m_GeomMode Or w1

                Case &HB8& ' G_ENDDL
                    If m_DLStackPtr > 0 Then
                        m_DLStackPtr = m_DLStackPtr - 1
                        pc = m_DLStack(m_DLStackPtr)
                    Else
                        Exit Do
                    End If

                Case &HB9& ' G_SETOTHERMODE_L
                    FlushTriBatch
                    Cmd_SetOtherMode_F3D False, w0, w1

                Case &HBA& ' G_SETOTHERMODE_H
                    FlushTriBatch
                    Cmd_SetOtherMode_F3D True, w0, w1

                Case &HBB& ' G_TEXTURE
                    FlushTriBatch
                    m_TexTile = (w0 And &H700&) \ &H100&
                    m_TexOn = ((w0 And &HFF&) <> 0)
                    m_TexScaleS = CSng(U32ToDbl(SRL32(w1, 16) And &HFFFF&) / 65536#)
                    m_TexScaleT = CSng(U32ToDbl(w1 And &HFFFF&) / 65536#)
                    m_TileDirty = True

                Case &HBC& ' G_MOVEWORD
                    Cmd_MoveWord_F3D w0, w1

                Case &HBD& ' G_POPMTX
                    If m_MVPtr > 0 Then
                        m_MVPtr = m_MVPtr - 1
                        UpdateMVP
                    End If

                Case &HBF& ' G_TRI1
                    If isEX1 Then
                        EmitTriangle (w1 And &HFF0000) \ &H20000, _
                                     (w1 And &HFF00&) \ &H200&, _
                                     (w1 And &HFF&) \ 2&
                    Else
                        EmitTriangle (w1 And &HFF0000) \ &HA0000, _
                                     (w1 And &HFF00&) \ &HA00&, _
                                     (w1 And &HFF&) \ 10&
                    End If
            End Select
        End If
    Loop

    FlushTriBatch
    glDisable GL_SCISSOR_TEST
    g_FrameRendered = True
End Sub

' =============================================================================
' 행렬 연산 (S15.16 고정소수점 -> Float 4x4)
' =============================================================================
Private Sub SetIdentity(ByRef m As Mtx44)
    Dim i As Long
    For i = 0 To 15: m.m(i) = 0!: Next i
    m.m(0) = 1!: m.m(5) = 1!: m.m(10) = 1!: m.m(15) = 1!
End Sub

Private Sub LoadN64Matrix(ByVal physAddr As Long, ByRef dst As Mtx44)
    Dim i As Long, offI As Long, offF As Long
    Dim intPart As Long, fracPart As Long
    If physAddr < 0 Or physAddr + 63 >= RDRAM_ALLOC_SIZE Then
        SetIdentity dst
        Exit Sub
    End If
    offI = physAddr
    offF = physAddr + 32
    For i = 0 To 15
        intPart = (CLng(g_RDRAM(offI)) * 256&) Or CLng(g_RDRAM(offI + 1))
        If intPart >= 32768 Then intPart = intPart - 65536
        fracPart = (CLng(g_RDRAM(offF)) * 256&) Or CLng(g_RDRAM(offF + 1))
        dst.m(i) = CSng(intPart) + CSng(fracPart) * 1.525879E-05!
        offI = offI + 2
        offF = offF + 2
    Next i
End Sub

Private Sub MulMtx44(ByRef a As Mtx44, ByRef b As Mtx44, ByRef dst As Mtx44)
    Dim r As Long, c As Long, r4 As Long
    Dim tmp As Mtx44
    For r = 0 To 3
        r4 = r * 4
        For c = 0 To 3
            tmp.m(r4 + c) = a.m(r4) * b.m(c) + _
                            a.m(r4 + 1) * b.m(4 + c) + _
                            a.m(r4 + 2) * b.m(8 + c) + _
                            a.m(r4 + 3) * b.m(12 + c)
        Next c
    Next r
    dst = tmp
End Sub

Private Sub UpdateMVP()
    MulMtx44 m_MVStack(m_MVPtr), m_ProjMtx, m_MVPMtx
End Sub

Private Sub ApplyMatrixOp(ByVal physAddr As Long, ByVal isProj As Boolean, _
                          ByVal isLoad As Boolean, ByVal isPush As Boolean)
    Dim incoming As Mtx44
    LoadN64Matrix physAddr, incoming

    If isProj Then
        If isLoad Then
            m_ProjMtx = incoming
        Else
            MulMtx44 incoming, m_ProjMtx, m_ProjMtx
        End If
    Else
        If isPush And m_MVPtr < 31 Then
            m_MVStack(m_MVPtr + 1) = m_MVStack(m_MVPtr)
            m_MVPtr = m_MVPtr + 1
        End If
        If isLoad Then
            m_MVStack(m_MVPtr) = incoming
        Else
            MulMtx44 incoming, m_MVStack(m_MVPtr), m_MVStack(m_MVPtr)
        End If
    End If

    UpdateMVP
End Sub

Private Sub Cmd_MTX_F3D(ByVal w0 As Long, ByVal w1 As Long)
    Dim params As Long
    params = (w0 And &HFF0000) \ &H10000
    ApplyMatrixOp SegToPhys(w1), ((params And &H1&) <> 0), ((params And &H2&) <> 0), ((params And &H4&) <> 0)
End Sub

Private Sub Cmd_MTX_EX2(ByVal w0 As Long, ByVal w1 As Long)
    Dim params As Long
    ' F3DEX2: 비트0이 반전 저장됨 (0=PUSH, 1=NOPUSH) -> Xor 1로 정규화
    params = (w0 And &HFF&) Xor &H1&
    ApplyMatrixOp SegToPhys(w1), ((params And &H4&) <> 0), ((params And &H2&) <> 0), ((params And &H1&) <> 0)
End Sub

' =============================================================================
' MoveMem / MoveWord / SetOtherMode (F3D & F3DEX2)
' =============================================================================
Private Sub LoadViewportFromDram(ByVal addr As Long)
    m_VpScaleX = CSng(SignExt16(ReadBE16Arr(g_RDRAM, addr))) * 0.25!
    m_VpScaleY = CSng(SignExt16(ReadBE16Arr(g_RDRAM, addr + 2))) * 0.25!
    m_VpTransX = CSng(SignExt16(ReadBE16Arr(g_RDRAM, addr + 8))) * 0.25!
    m_VpTransY = CSng(SignExt16(ReadBE16Arr(g_RDRAM, addr + 10))) * 0.25!
End Sub

Private Sub LoadLightFromDram(ByVal lIdx As Long, ByVal addr As Long)
    If lIdx < 0 Or lIdx > 7 Then Exit Sub
    m_Lights(lIdx).r = CSng(g_RDRAM(addr)) * INV_255
    m_Lights(lIdx).g = CSng(g_RDRAM(addr + 1)) * INV_255
    m_Lights(lIdx).b = CSng(g_RDRAM(addr + 2)) * INV_255
    m_Lights(lIdx).dx = CSng(SignExt8(g_RDRAM(addr + 8))) / 127!
    m_Lights(lIdx).dy = CSng(SignExt8(g_RDRAM(addr + 9))) / 127!
    m_Lights(lIdx).dz = CSng(SignExt8(g_RDRAM(addr + 10))) / 127!
End Sub

Private Sub Cmd_MoveMem_F3D(ByVal w0 As Long, ByVal w1 As Long)
    Dim idx As Long, addr As Long
    idx = (w0 And &HFF0000) \ &H10000
    addr = SegToPhys(w1)
    If addr < 0 Or addr + 15 >= RDRAM_ALLOC_SIZE Then Exit Sub

    If idx = &H80& Then
        LoadViewportFromDram addr
    ElseIf idx >= &H86& And idx <= &H94& Then
        LoadLightFromDram (idx - &H86&) \ 2&, addr
    End If
End Sub

Private Sub Cmd_MoveMem_EX2(ByVal w0 As Long, ByVal w1 As Long)
    Dim idx As Long, rawOff As Long, addr As Long
    idx = w0 And &HFF&
    rawOff = (w0 And &HFF00&) \ &H100&
    addr = SegToPhys(w1)
    If addr < 0 Or addr + 15 >= RDRAM_ALLOC_SIZE Then Exit Sub

    Select Case idx
        Case 8& ' G_MV_VIEWPORT
            LoadViewportFromDram addr
        Case 10& ' G_MV_LIGHT (rawOff: 0=LookAtX, 3=LookAtY, 6=L0, 9=L1, 12=L2...)
            If rawOff >= 6& Then
                LoadLightFromDram (rawOff - 6&) \ 3&, addr
            End If
        Case 14& ' G_MV_MATRIX
            LoadN64Matrix addr, m_MVPMtx
    End Select
End Sub

Private Sub Cmd_MoveWord_F3D(ByVal w0 As Long, ByVal w1 As Long)
    Dim idx As Long, offset As Long, n As Long
    idx = w0 And &HFF&
    offset = (w0 And &HFFFF00) \ &H100&

    Select Case idx
        Case &H2& ' G_MW_NUMLIGHT
            n = ((w1 And &H7FFFFFFF) \ 32&) - 1&
            If n < 0 Then n = 0
            If n > 7 Then n = 7
            m_NumLights = n
        Case &H6& ' G_MW_SEGMENT
            m_Segments((offset \ 4&) And &HF&) = w1 And &HFFFFFF
    End Select
End Sub

Private Sub Cmd_MoveWord_EX2(ByVal w0 As Long, ByVal w1 As Long)
    Dim idx As Long, offset As Long, n As Long
    idx = (w0 And &HFF0000) \ &H10000
    offset = w0 And &HFFFF&

    Select Case idx
        Case &H2& ' G_MW_NUMLIGHT (F3DEX2: light 개수 * 24)
            n = (w1 And &H7FFFFFFF) \ 24&
            If n < 0 Then n = 0
            If n > 7 Then n = 7
            m_NumLights = n
        Case &H6& ' G_MW_SEGMENT
            m_Segments((offset \ 4&) And &HF&) = w1 And &HFFFFFF
    End Select
End Sub

Private Sub Cmd_SetOtherMode_F3D(ByVal isHigh As Boolean, ByVal w0 As Long, ByVal w1 As Long)
    Dim shift As Long, Length As Long, mask As Long
    shift = (w0 And &HFF00&) \ &H100&
    Length = w0 And &HFF&
    If Length >= 32 Then
        mask = -1&
    ElseIf Length <= 0 Then
        mask = 0&
    Else
        mask = SHL32(g_MaskLow(Length), shift)
    End If

    If isHigh Then
        m_OtherModeH = (m_OtherModeH And (Not mask)) Or w1
        DecodeCombine
        m_TileDirty = True
    Else
        m_OtherModeL = (m_OtherModeL And (Not mask)) Or w1
    End If
End Sub

Private Sub Cmd_SetOtherMode_EX2(ByVal isHigh As Boolean, ByVal w0 As Long, ByVal w1 As Long)
    Dim shift As Long, Length As Long, mask As Long
    Length = (w0 And &HFF&) + 1&
    shift = 32& - ((w0 And &HFF00&) \ &H100&) - Length
    If shift < 0 Then shift = 0
    If Length >= 32 Then
        mask = -1&
    ElseIf Length <= 0 Then
        mask = 0&
    Else
        mask = SHL32(g_MaskLow(Length), shift)
    End If

    If isHigh Then
        m_OtherModeH = (m_OtherModeH And (Not mask)) Or w1
        DecodeCombine
        m_TileDirty = True
    Else
        m_OtherModeL = (m_OtherModeL And (Not mask)) Or w1
    End If
End Sub

' =============================================================================
' 정점 로드·변환·조명 (F3D / F3DEX / F3DEX2 공통 고속 커널)
' =============================================================================
Private Sub Cmd_Vtx_F3D(ByVal w0 As Long, ByVal w1 As Long)
    Dim n As Long, v0 As Long
    n = ((w0 And &HF00000) \ &H100000) + 1&
    v0 = (w0 And &HF0000) \ &H10000
    LoadVertices v0, n, SegToPhys(w1), 15&
End Sub

Private Sub Cmd_Vtx_EX1(ByVal w0 As Long, ByVal w1 As Long)
    Dim n As Long, v0 As Long
    v0 = ((w0 And &HFF0000) \ &H10000) \ 2&
    n = (w0 And &HFC00&) \ &H400&
    LoadVertices v0, n, SegToPhys(w1), 31&
End Sub

Private Sub Cmd_Vtx_EX2(ByVal w0 As Long, ByVal w1 As Long)
    Dim n As Long, v0 As Long
    n = (w0 And &HFF000) \ &H1000&
    v0 = ((w0 And &HFF&) \ 2&) - n
    If v0 < 0 Then v0 = 0
    LoadVertices v0, n, SegToPhys(w1), 31&
End Sub

Private Sub Cmd_ModifyVtx_EX2(ByVal w0 As Long, ByVal w1 As Long)
    Dim where As Long, slot As Long
    where = (w0 And &HFF0000) \ &H10000
    slot = (w0 And &HFFFF&) \ 2&
    If slot < 0 Or slot > 31 Then Exit Sub

    Select Case where
        Case &H10& ' G_MWO_POINT_RGBA
            m_Vtx(slot).r = CSng(SRL32(w1, 24) And &HFF&) * INV_255
            m_Vtx(slot).g = CSng((w1 And &HFF0000) \ &H10000) * INV_255
            m_Vtx(slot).b = CSng((w1 And &HFF00&) \ &H100&) * INV_255
            m_Vtx(slot).a = CSng(w1 And &HFF&) * INV_255
        Case &H14& ' G_MWO_POINT_ST
            m_Vtx(slot).sTexel = CSng(SignExt16(SRL32(w1, 16) And &HFFFF&)) * 0.03125!
            m_Vtx(slot).tTexel = CSng(SignExt16(w1 And &HFFFF&)) * 0.03125!
    End Select
End Sub

Private Sub LoadVertices(ByVal v0 As Long, ByVal n As Long, ByVal addr As Long, ByVal maxSlot As Long)
    Dim i As Long, slot As Long, off As Long
    Dim vx As Single, vy As Single, vz As Single
    Dim u16 As Long, sRaw As Long, tRaw As Long
    Dim nx As Single, ny As Single, nz As Single
    Dim tnx As Single, tny As Single, tnz As Single, invLen As Single, lenSq As Single
    Dim lr As Single, lg As Single, lb As Single, dot As Single
    Dim li As Long
    Dim useLight As Boolean, useTexGen As Boolean, flipY As Boolean
    Dim sScale As Single, tScale As Single
    Dim m00 As Single, m01 As Single, m02 As Single, m03 As Single
    Dim m10 As Single, m11 As Single, m12 As Single, m13 As Single
    Dim m20 As Single, m21 As Single, m22 As Single, m23 As Single
    Dim m30 As Single, m31 As Single, m32 As Single, m33 As Single
    Dim mv00 As Single, mv01 As Single, mv02 As Single
    Dim mv10 As Single, mv11 As Single, mv12 As Single
    Dim mv20 As Single, mv21 As Single, mv22 As Single
    Dim ambR As Single, ambG As Single, ambB As Single

    useLight = ((m_GeomMode And G_LIGHTING) <> 0)
    useTexGen = ((m_GeomMode And G_TEXTURE_GEN) <> 0)
    flipY = (m_VpScaleY < 0!)

    ' N64 실기 규격: F3D/F3DEX는 G_VTX 시점에, F3DEX2는 G_TRI 시점에 TexScale 적용
    If g_GfxUcode = UCODE_F3DEX2 Then
        sScale = 0.03125!
        tScale = 0.03125!
    Else
        sScale = m_TexScaleS * 0.03125!
        tScale = m_TexScaleT * 0.03125!
    End If

    m00 = m_MVPMtx.m(0):  m01 = m_MVPMtx.m(1):  m02 = m_MVPMtx.m(2):  m03 = m_MVPMtx.m(3)
    m10 = m_MVPMtx.m(4):  m11 = m_MVPMtx.m(5):  m12 = m_MVPMtx.m(6):  m13 = m_MVPMtx.m(7)
    m20 = m_MVPMtx.m(8):  m21 = m_MVPMtx.m(9):  m22 = m_MVPMtx.m(10): m23 = m_MVPMtx.m(11)
    m30 = m_MVPMtx.m(12): m31 = m_MVPMtx.m(13): m32 = m_MVPMtx.m(14): m33 = m_MVPMtx.m(15)

    If useLight Then
        mv00 = m_MVStack(m_MVPtr).m(0): mv01 = m_MVStack(m_MVPtr).m(1): mv02 = m_MVStack(m_MVPtr).m(2)
        mv10 = m_MVStack(m_MVPtr).m(4): mv11 = m_MVStack(m_MVPtr).m(5): mv12 = m_MVStack(m_MVPtr).m(6)
        mv20 = m_MVStack(m_MVPtr).m(8): mv21 = m_MVStack(m_MVPtr).m(9): mv22 = m_MVStack(m_MVPtr).m(10)
        ambR = m_Lights(m_NumLights).r
        ambG = m_Lights(m_NumLights).g
        ambB = m_Lights(m_NumLights).b
    End If

    For i = 0 To n - 1
        slot = v0 + i
        If slot > maxSlot Then Exit For
        off = addr + i * 16
        If off < 0 Or off + 15 >= RDRAM_ALLOC_SIZE Then Exit For

        u16 = (CLng(g_RDRAM(off)) * 256&) Or CLng(g_RDRAM(off + 1))
        If u16 >= 32768 Then vx = CSng(u16 - 65536) Else vx = CSng(u16)
        u16 = (CLng(g_RDRAM(off + 2)) * 256&) Or CLng(g_RDRAM(off + 3))
        If u16 >= 32768 Then vy = CSng(u16 - 65536) Else vy = CSng(u16)
        u16 = (CLng(g_RDRAM(off + 4)) * 256&) Or CLng(g_RDRAM(off + 5))
        If u16 >= 32768 Then vz = CSng(u16 - 65536) Else vz = CSng(u16)

        m_Vtx(slot).cx = vx * m00 + vy * m10 + vz * m20 + m30
        If flipY Then
            m_Vtx(slot).cy = -(vx * m01 + vy * m11 + vz * m21 + m31)
        Else
            m_Vtx(slot).cy = vx * m01 + vy * m11 + vz * m21 + m31
        End If
        m_Vtx(slot).cz = vx * m02 + vy * m12 + vz * m22 + m32
        m_Vtx(slot).cw = vx * m03 + vy * m13 + vz * m23 + m33

        sRaw = (CLng(g_RDRAM(off + 8)) * 256&) Or CLng(g_RDRAM(off + 9))
        If sRaw >= 32768 Then sRaw = sRaw - 65536
        tRaw = (CLng(g_RDRAM(off + 10)) * 256&) Or CLng(g_RDRAM(off + 11))
        If tRaw >= 32768 Then tRaw = tRaw - 65536

        m_Vtx(slot).sTexel = CSng(sRaw) * sScale
        m_Vtx(slot).tTexel = CSng(tRaw) * tScale
        m_Vtx(slot).a = CSng(g_RDRAM(off + 15)) * INV_255

        If useLight Then
            u16 = g_RDRAM(off + 12): If u16 >= 128& Then nx = CSng(u16 - 256&) Else nx = CSng(u16)
            u16 = g_RDRAM(off + 13): If u16 >= 128& Then ny = CSng(u16 - 256&) Else ny = CSng(u16)
            u16 = g_RDRAM(off + 14): If u16 >= 128& Then nz = CSng(u16 - 256&) Else nz = CSng(u16)

            tnx = nx * mv00 + ny * mv10 + nz * mv20
            tny = nx * mv01 + ny * mv11 + nz * mv21
            tnz = nx * mv02 + ny * mv12 + nz * mv22

            lenSq = tnx * tnx + tny * tny + tnz * tnz
            If lenSq > 0.000001! Then
                invLen = 1! / CSng(Sqr(CDbl(lenSq)))
                tnx = tnx * invLen: tny = tny * invLen: tnz = tnz * invLen
            End If

            lr = ambR: lg = ambG: lb = ambB
            For li = 0 To m_NumLights - 1
                dot = tnx * m_Lights(li).dx + tny * m_Lights(li).dy + tnz * m_Lights(li).dz
                If dot > 0! Then
                    lr = lr + dot * m_Lights(li).r
                    lg = lg + dot * m_Lights(li).g
                    lb = lb + dot * m_Lights(li).b
                End If
            Next li

            If lr > 1! Then lr = 1!
            If lg > 1! Then lg = 1!
            If lb > 1! Then lb = 1!
            m_Vtx(slot).r = lr
            m_Vtx(slot).g = lg
            m_Vtx(slot).b = lb

            If useTexGen Then
                If g_GfxUcode = UCODE_F3DEX2 Then
                    If m_TexScaleS > 0.0001! Then
                        m_Vtx(slot).sTexel = ((tnx * 0.5! + 0.5!) * 32!) / m_TexScaleS
                    Else
                        m_Vtx(slot).sTexel = 0!
                    End If
                    If m_TexScaleT > 0.0001! Then
                        m_Vtx(slot).tTexel = ((-tny * 0.5! + 0.5!) * 32!) / m_TexScaleT
                    Else
                        m_Vtx(slot).tTexel = 0!
                    End If
                Else
                    m_Vtx(slot).sTexel = (tnx * 0.5! + 0.5!) * 32!
                    m_Vtx(slot).tTexel = (-tny * 0.5! + 0.5!) * 32!
                End If
            End If
        Else
            m_Vtx(slot).r = CSng(g_RDRAM(off + 12)) * INV_255
            m_Vtx(slot).g = CSng(g_RDRAM(off + 13)) * INV_255
            m_Vtx(slot).b = CSng(g_RDRAM(off + 14)) * INV_255
        End If
    Next i
End Sub


' =============================================================================
' Color Combiner 해석 및 OpenGL 렌더 상태 적용
' =============================================================================
Private Sub DecodeCombine()
    Dim a0 As Long, b0 As Long, c0 As Long, d0 As Long
    Dim aa0 As Long, ab0 As Long, ac0 As Long, ad0 As Long
    Dim a1 As Long, b1 As Long, c1 As Long, d1 As Long
    Dim aa1 As Long, ab1 As Long, ac1 As Long, ad1 As Long
    Dim is2Cycle As Boolean
    Dim rgbAct0 As Boolean, alpAct0 As Boolean
    Dim rgbAct1 As Boolean, alpAct1 As Boolean
    Dim c1UsesCombRGB As Boolean, c1UsesCombA As Boolean

    a0 = SRL32(m_CombineHi, 20) And &HF&
    c0 = SRL32(m_CombineHi, 15) And &H1F&
    aa0 = SRL32(m_CombineHi, 12) And &H7&
    ac0 = SRL32(m_CombineHi, 9) And &H7&
    a1 = SRL32(m_CombineHi, 5) And &HF&
    c1 = m_CombineHi And &H1F&

    b0 = SRL32(m_CombineLo, 28) And &HF&
    b1 = SRL32(m_CombineLo, 24) And &HF&
    aa1 = SRL32(m_CombineLo, 21) And &H7&
    ac1 = SRL32(m_CombineLo, 18) And &H7&
    d0 = SRL32(m_CombineLo, 15) And &H7&
    ab0 = SRL32(m_CombineLo, 12) And &H7&
    ad0 = SRL32(m_CombineLo, 9) And &H7&
    d1 = SRL32(m_CombineLo, 6) And &H7&
    ab1 = SRL32(m_CombineLo, 3) And &H7&
    ad1 = m_CombineLo And &H7&

    is2Cycle = (((SRL32(m_OtherModeH, 20) And 3&) = 1&))

    rgbAct0 = (Not (a0 >= 8& And b0 >= 8&)) And (a0 <> b0) And (c0 < 16&)
    alpAct0 = (aa0 <> ab0) And (ac0 <> 7&)

    m_CombUseTex = False: m_CombUseTexA = False
    m_CombUseShade = False: m_CombUsePrim = False: m_CombUseEnv = False
    m_CombMulPrim = False: m_CombMulEnv = False
    m_CombUseShadeA = False: m_CombUsePrimA = False: m_CombUseEnvA = False

    If is2Cycle Then
        rgbAct1 = (Not (a1 >= 8& And b1 >= 8&)) And (a1 <> b1) And (c1 < 16&)
        alpAct1 = (aa1 <> ab1) And (ac1 <> 7&)

        c1UsesCombRGB = (d1 = 0&) Or (rgbAct1 And (a1 = 0& Or b1 = 0& Or c1 = 0& Or c1 = 7&))
        c1UsesCombA = (ad1 = 0&) Or (alpAct1 And (aa1 = 0& Or ab1 = 0&))
    Else
        c1UsesCombRGB = True
        c1UsesCombA = True
    End If

    If c1UsesCombRGB Then
        If d0 = 1& Or (rgbAct0 And (a0 = 1& Or b0 = 1& Or c0 = 1& Or c0 = 8&)) Then m_CombUseTex = True
        If d0 = 4& Or (rgbAct0 And (a0 = 4& Or b0 = 4& Or c0 = 4&)) Then m_CombUseShade = True
        If d0 = 3& Or (rgbAct0 And (a0 = 3& Or b0 = 3& Or c0 = 3&)) Then m_CombUsePrim = True
        If d0 = 5& Or (rgbAct0 And (a0 = 5& Or b0 = 5& Or c0 = 5&)) Then m_CombUseEnv = True

        ' b >= 8 (0 상수)일 때만 a, c를 곱셈 인자로 취급 ((PRIM - ENV)*TEX + ENV는 곱셈 제외)
        If rgbAct0 And b0 >= 8& Then
            If a0 = 3& Or c0 = 3& Then m_CombMulPrim = True
            If a0 = 5& Or c0 = 5& Then m_CombMulEnv = True
        End If
    End If

    If c1UsesCombA Then
        If ad0 = 1& Or (alpAct0 And (aa0 = 1& Or ab0 = 1& Or ac0 = 1&)) Then
            m_CombUseTex = True
            m_CombUseTexA = True
        End If
        If ad0 = 4& Or (alpAct0 And (aa0 = 4& Or ab0 = 4& Or ac0 = 4&)) Then m_CombUseShadeA = True
        If ad0 = 3& Or (alpAct0 And (aa0 = 3& Or ab0 = 3& Or ac0 = 3&)) Then m_CombUsePrimA = True
        If ad0 = 5& Or (alpAct0 And (aa0 = 5& Or ab0 = 5& Or ac0 = 5&)) Then m_CombUseEnvA = True
    End If

    If is2Cycle Then
        If d1 = 1& Or (rgbAct1 And (a1 = 1& Or b1 = 1& Or c1 = 1& Or c1 = 8&)) Then m_CombUseTex = True
        If d1 = 4& Or (rgbAct1 And (a1 = 4& Or b1 = 4& Or c1 = 4&)) Then m_CombUseShade = True
        If d1 = 3& Or (rgbAct1 And (a1 = 3& Or b1 = 3& Or c1 = 3&)) Then m_CombUsePrim = True
        If d1 = 5& Or (rgbAct1 And (a1 = 5& Or b1 = 5& Or c1 = 5&)) Then m_CombUseEnv = True

        If rgbAct1 And b1 >= 8& Then
            If a1 = 3& Or c1 = 3& Then m_CombMulPrim = True
            If a1 = 5& Or c1 = 5& Then m_CombMulEnv = True
        End If

        If ad1 = 1& Or (alpAct1 And (aa1 = 1& Or ab1 = 1& Or ac1 = 1&)) Then
            m_CombUseTex = True
            m_CombUseTexA = True
        End If
        If ad1 = 4& Or (alpAct1 And (aa1 = 4& Or ab1 = 4& Or ac1 = 4&)) Then m_CombUseShadeA = True
        If ad1 = 3& Or (alpAct1 And (aa1 = 3& Or ab1 = 3& Or ac1 = 3&)) Then m_CombUsePrimA = True
        If ad1 = 5& Or (alpAct1 And (aa1 = 5& Or ab1 = 5& Or ac1 = 5&)) Then m_CombUseEnvA = True
    End If

    ' 0 = GL_MODULATE, 1 = GL_ADD(스페큘러/하이라이트), 2 = GL_DECAL(데칼)
    m_CombTexMode = 0
    If m_CombUseTex And m_CombUseShade Then
        If (a0 = 1& And b0 = 4& And c0 = 8& And d0 = 4&) Then
            m_CombTexMode = 2
        ElseIf (d0 = 4&) Or (is2Cycle And d1 = 4&) Or _
               (d0 = 1& And b0 >= 8&) Or (is2Cycle And d1 = 1& And b1 >= 8&) Then
            m_CombTexMode = 1
        End If
    End If
End Sub



Private Sub ApplyRenderStates(ByVal is2D As Boolean)
    Dim zCmp As Boolean, zUpd As Boolean, zDecal As Boolean
    Dim cullFront As Boolean, cullBack As Boolean
    Dim forceBlend As Boolean, alphaCutout As Boolean

    If is2D Then
        glDisable GL_DEPTH_TEST
        glDepthMask 0
        glDisable GL_POLYGON_OFFSET_FILL
        glDisable GL_CULL_FACE
        glFrontFace GL_CCW
    Else
        zCmp = ((m_GeomMode And G_ZBUFFER) <> 0) And ((m_OtherModeL And &H10&) <> 0)
        zUpd = ((m_OtherModeL And &H20&) <> 0)
        zDecal = ((m_OtherModeL And &HC00&) = &HC00&)

        If zCmp Then glEnable GL_DEPTH_TEST Else glDisable GL_DEPTH_TEST
        If zUpd Then glDepthMask 1 Else glDepthMask 0

        If zDecal And zCmp Then
            glEnable GL_POLYGON_OFFSET_FILL
            glPolygonOffset -1!, -1!
        Else
            glDisable GL_POLYGON_OFFSET_FILL
        End If

        If m_VpScaleY < 0! Then glFrontFace GL_CW Else glFrontFace GL_CCW

        If g_GfxUcode = UCODE_F3DEX2 Then
            cullFront = ((m_GeomMode And G_CULL_FRONT_EX2) <> 0)
            cullBack = ((m_GeomMode And G_CULL_BACK_EX2) <> 0)
        Else
            cullFront = ((m_GeomMode And G_CULL_FRONT_F3D) <> 0)
            cullBack = ((m_GeomMode And G_CULL_BACK_F3D) <> 0)
        End If

        If cullBack And (Not cullFront) Then
            glEnable GL_CULL_FACE
            glCullFace GL_BACK
        ElseIf cullFront And (Not cullBack) Then
            glEnable GL_CULL_FACE
            glCullFace GL_FRONT
        Else
            glDisable GL_CULL_FACE
        End If
    End If

    alphaCutout = ((m_OtherModeL And &H3&) = 1&) Or (((m_OtherModeL And &H1000&) <> 0) And m_CombUseTexA)
    forceBlend = ((m_OtherModeL And &H4000&) <> 0) Or is2D

    If alphaCutout Then
        glEnable GL_ALPHA_TEST
        glAlphaFunc GL_GREATER, 0.25!
    Else
        glDisable GL_ALPHA_TEST
    End If

    If forceBlend Or alphaCutout Then
        glEnable GL_BLEND
    Else
        glDisable GL_BLEND
    End If
End Sub

Private Sub ApplyRenderStates0(ByVal is2D As Boolean)
    Dim zCmp As Boolean, zUpd As Boolean
    Dim cullFront As Boolean, cullBack As Boolean
    Dim forceBlend As Boolean, alphaCutout As Boolean

    If is2D Then
        glDisable GL_DEPTH_TEST
        glDepthMask 0
        glDisable GL_CULL_FACE
    Else
        zCmp = ((m_GeomMode And G_ZBUFFER) <> 0) And ((m_OtherModeL And &H10&) <> 0)
        zUpd = ((m_OtherModeL And &H20&) <> 0)
        If zCmp Then glEnable GL_DEPTH_TEST Else glDisable GL_DEPTH_TEST
        If zUpd Then glDepthMask 1 Else glDepthMask 0

        If g_GfxUcode = UCODE_F3DEX2 Then
            cullFront = ((m_GeomMode And G_CULL_FRONT_EX2) <> 0)
            cullBack = ((m_GeomMode And G_CULL_BACK_EX2) <> 0)
        Else
            cullFront = ((m_GeomMode And G_CULL_FRONT_F3D) <> 0)
            cullBack = ((m_GeomMode And G_CULL_BACK_F3D) <> 0)
        End If

        If cullBack And (Not cullFront) Then
            glEnable GL_CULL_FACE
            glCullFace GL_BACK
        ElseIf cullFront And (Not cullBack) Then
            glEnable GL_CULL_FACE
            glCullFace GL_FRONT
        Else
            glDisable GL_CULL_FACE
        End If
    End If

    ' 실제 N64 RDP: 3D 블렌딩은 FORCE_BL(0x4000) 또는 알파 컷아웃(AC_THRESHOLD / CVG_X_ALPHA)일 때만 활성
    alphaCutout = ((m_OtherModeL And &H3&) = 1&) Or (((m_OtherModeL And &H1000&) <> 0) And m_CombUseTexA)
    forceBlend = ((m_OtherModeL And &H4000&) <> 0) Or is2D

    If alphaCutout Then
        glEnable GL_ALPHA_TEST
        glAlphaFunc GL_GREATER, 0.25!
    Else
        glDisable GL_ALPHA_TEST
    End If

    If forceBlend Or alphaCutout Then
        glEnable GL_BLEND
    Else
        glDisable GL_BLEND
    End If
End Sub

' =============================================================================
' 통합 삼각형 배칭 렌더러 (F3D / F3DEX / F3DEX2 공통)
' =============================================================================
Private Sub EmitTriangle(ByVal i0 As Long, ByVal i1 As Long, ByVal i2 As Long)
    Dim idx(0 To 2) As Long
    Dim k As Long, slot As Long
    Dim u As Single, v As Single
    Dim cr As Single, cg As Single, cb As Single, ca As Single

    If i0 < 0 Or i0 > 31 Or i1 < 0 Or i1 > 31 Or i2 < 0 Or i2 > 31 Then Exit Sub

    If Not m_InTriBatch Then
        Apply3DViewport
        ApplyRenderStates False

        m_BatchUseTex = m_TexOn And m_CombUseTex
        If m_BatchUseTex Then
            BindTileTexture m_TexTile
            glEnable GL_TEXTURE_2D
            If m_CombTexMode = 1 Then
                glTexEnvi GL_TEXTURE_ENV, GL_TEXTURE_ENV_MODE, GL_ADD
            ElseIf m_CombTexMode = 2 Then
                glTexEnvi GL_TEXTURE_ENV, GL_TEXTURE_ENV_MODE, GL_DECAL
            Else
                glTexEnvi GL_TEXTURE_ENV, GL_TEXTURE_ENV_MODE, GL_MODULATE
            End If
            m_BatchUls = CSng(m_Tiles(m_TexTile).uls) * 0.25!
            m_BatchUlt = CSng(m_Tiles(m_TexTile).ult) * 0.25!
            If g_GfxUcode = UCODE_F3DEX2 Then
                m_BatchShiftS = GetShiftScale(m_Tiles(m_TexTile).shiftS) * m_TexScaleS
                m_BatchShiftT = GetShiftScale(m_Tiles(m_TexTile).shiftT) * m_TexScaleT
            Else
                m_BatchShiftS = GetShiftScale(m_Tiles(m_TexTile).shiftS)
                m_BatchShiftT = GetShiftScale(m_Tiles(m_TexTile).shiftT)
            End If
            If m_ActiveTexW > 0 Then m_BatchInvW = 1! / CSng(m_ActiveTexW) Else m_BatchInvW = 0!
            If m_ActiveTexH > 0 Then m_BatchInvH = 1! / CSng(m_ActiveTexH) Else m_BatchInvH = 0!
        Else
            glDisable GL_TEXTURE_2D
        End If

        ' 배치당 1회 컬러 계산 (실제 곱셈 항 m_CombMulPrim/m_CombMulEnv만 승산)
        If m_CombTexMode <> 0 Then
            m_BatchColorMode = 1
        ElseIf m_CombUseShade Then
            If m_CombMulEnv And m_CombMulPrim Then
                m_BatchColorMode = 4
                m_BatchConstR = m_EnvR * m_PrimR
                m_BatchConstG = m_EnvG * m_PrimG
                m_BatchConstB = m_EnvB * m_PrimB
            ElseIf m_CombMulEnv Then
                m_BatchColorMode = 2
            ElseIf m_CombMulPrim Then
                m_BatchColorMode = 3
            Else
                m_BatchColorMode = 1
            End If
        ElseIf m_CombUsePrim Then
            m_BatchColorMode = 5
            If m_CombMulEnv And m_CombMulPrim Then
                m_BatchConstR = m_PrimR * m_EnvR: m_BatchConstG = m_PrimG * m_EnvG: m_BatchConstB = m_PrimB * m_EnvB
            Else
                m_BatchConstR = m_PrimR: m_BatchConstG = m_PrimG: m_BatchConstB = m_PrimB
            End If
        ElseIf m_CombUseEnv Then
            m_BatchColorMode = 5
            m_BatchConstR = m_EnvR: m_BatchConstG = m_EnvG: m_BatchConstB = m_EnvB
        Else
            m_BatchColorMode = 0
        End If

        If m_CombUseEnvA Then
            m_BatchAlphaMode = 0: m_BatchConstA = m_EnvA
        ElseIf m_CombUsePrimA Then
            m_BatchAlphaMode = 0: m_BatchConstA = m_PrimA
        ElseIf m_CombUseShadeA Then
            m_BatchAlphaMode = 1
        Else
            m_BatchAlphaMode = 0: m_BatchConstA = 1!
        End If

        glBegin GL_TRIANGLES
        m_InTriBatch = True
    End If

    idx(0) = i0: idx(1) = i1: idx(2) = i2

    For k = 0 To 2
        slot = idx(k)

        Select Case m_BatchColorMode
            Case 1: cr = m_Vtx(slot).r: cg = m_Vtx(slot).g: cb = m_Vtx(slot).b
            Case 2: cr = m_Vtx(slot).r * m_EnvR: cg = m_Vtx(slot).g * m_EnvG: cb = m_Vtx(slot).b * m_EnvB
            Case 3: cr = m_Vtx(slot).r * m_PrimR: cg = m_Vtx(slot).g * m_PrimG: cb = m_Vtx(slot).b * m_PrimB
            Case 4: cr = m_Vtx(slot).r * m_BatchConstR: cg = m_Vtx(slot).g * m_BatchConstG: cb = m_Vtx(slot).b * m_BatchConstB
            Case 5: cr = m_BatchConstR: cg = m_BatchConstG: cb = m_BatchConstB
            Case Else: cr = 1!: cg = 1!: cb = 1!
        End Select

        If m_BatchAlphaMode = 1 Then ca = m_Vtx(slot).a Else ca = m_BatchConstA

        glColor4f cr, cg, cb, ca

        If m_BatchUseTex Then
            u = (m_Vtx(slot).sTexel * m_BatchShiftS - m_BatchUls) * m_BatchInvW
            v = (m_Vtx(slot).tTexel * m_BatchShiftT - m_BatchUlt) * m_BatchInvH
            glTexCoord2f u, v
        End If

        glVertex4f m_Vtx(slot).cx, m_Vtx(slot).cy, m_Vtx(slot).cz, m_Vtx(slot).cw
    Next k

    g_F3D_TriCount = g_F3D_TriCount + 1
End Sub


' =============================================================================
' 2D 명령: Scissor / FillRect / TexRect
' =============================================================================
Private Sub Cmd_SetScissor(ByVal w0 As Long, ByVal w1 As Long)
    Dim ulx As Single, uly As Single, lrx As Single, lry As Single
    Dim sx As Long, sy As Long, sw As Long, sh As Long

    ulx = CSng((w0 And &HFFF000) \ &H1000&) * 0.25!
    uly = CSng(w0 And &HFFF&) * 0.25!
    lrx = CSng((w1 And &HFFF000) \ &H1000&) * 0.25!
    lry = CSng(w1 And &HFFF&) * 0.25!

    sx = CLng(ulx * CSng(g_WinWidth) / 320!)
    sw = CLng((lrx - ulx) * CSng(g_WinWidth) / 320!)
    sh = CLng((lry - uly) * CSng(g_WinHeight) / 240!)
    sy = g_WinHeight - CLng(lry * CSng(g_WinHeight) / 240!)

    If sw > 0 And sh > 0 Then
        glEnable GL_SCISSOR_TEST
        glScissor sx, sy, sw, sh
    End If
End Sub

Private Sub Cmd_FillRect(ByVal w0 As Long, ByVal w1 As Long)
    Dim xl As Single, yl As Single, xh As Single, yh As Single
    Dim cycleType As Long
    Dim r As Single, g As Single, b As Single, a As Single
    Dim c16 As Long

    xl = CSng((w0 And &HFFF000) \ &H1000&) * 0.25!
    yl = CSng(w0 And &HFFF&) * 0.25!
    xh = CSng((w1 And &HFFF000) \ &H1000&) * 0.25!
    yh = CSng(w1 And &HFFF&) * 0.25!

    ' Z-버퍼 대상 FillRect -> Depth Clear
    If m_ColorImgAddr = m_DepthImgAddr And m_DepthImgAddr <> 0 Then
        glDepthMask 1
        glClear GL_DEPTH_BUFFER_BIT
        Exit Sub
    End If

    cycleType = SRL32(m_OtherModeH, 20) And 3&
    If cycleType = 3 Then ' G_CYC_FILL
        xl = xl + 1!: yl = yl + 1!
        c16 = SRL32(m_FillColor, 16) And &HFFFF&
        r = CSng((c16 \ 2048&) And 31&) / 31!
        g = CSng((c16 \ 64&) And 31&) / 31!
        b = CSng((c16 \ 2&) And 31&) / 31!
        a = 1!
        If xh <= 2! And yh <= 2! And xl >= 316! And yl >= 236! Then
            glClearColor r, g, b, 1!
            glClear GL_COLOR_BUFFER_BIT
            Exit Sub
        End If
    Else
        If m_CombUsePrim Then
            r = m_PrimR: g = m_PrimG: b = m_PrimB: a = m_PrimA
        ElseIf m_CombUseEnv Then
            r = m_EnvR: g = m_EnvG: b = m_EnvB: a = m_EnvA
        Else
            r = m_PrimR: g = m_PrimG: b = m_PrimB: a = m_PrimA
        End If
    End If

    glViewport 0, 0, g_WinWidth, g_WinHeight
    glDisable GL_TEXTURE_2D
    glDisable GL_DEPTH_TEST
    glDepthMask 0
    glDisable GL_CULL_FACE
    If a < 0.99! Then glEnable GL_BLEND Else glDisable GL_BLEND

    glMatrixMode GL_PROJECTION
    glLoadIdentity
    glOrtho 0#, 320#, 240#, 0#, -1#, 1#
    glMatrixMode GL_MODELVIEW
    glLoadIdentity

    glColor4f r, g, b, a
    glBegin GL_QUADS
        glVertex2f xh, yh
        glVertex2f xl, yh
        glVertex2f xl, yl
        glVertex2f xh, yl
    glEnd

    glMatrixMode GL_PROJECTION
    glLoadIdentity
    glMatrixMode GL_MODELVIEW
    glLoadIdentity
End Sub

Private Sub Cmd_TexRect(ByVal w0 As Long, ByVal w1 As Long, _
                        ByVal sRaw As Long, ByVal tRaw As Long, _
                        ByVal dsdx As Long, ByVal dtdy As Long, _
                        ByVal isFlip As Boolean)
    Dim xl As Single, yl As Single, xh As Single, yh As Single
    Dim tileIdx As Long, cycleType As Long
    Dim ds As Single, dt As Single
    Dim s0 As Single, t0 As Single, s1 As Single, t1 As Single
    Dim u0 As Single, v0 As Single, u1 As Single, v1 As Single
    Dim uls As Single, ult As Single
    Dim r As Single, g As Single, b As Single, a As Single

    xl = CSng((w0 And &HFFF000) \ &H1000&) * 0.25!
    yl = CSng(w0 And &HFFF&) * 0.25!
    tileIdx = SRL32(w1, 24) And 7&
    xh = CSng((w1 And &HFFF000) \ &H1000&) * 0.25!
    yh = CSng(w1 And &HFFF&) * 0.25!

    cycleType = SRL32(m_OtherModeH, 20) And 3&
    If cycleType = 2 Then ' G_CYC_COPY
        xl = xl + 1!: yl = yl + 1!
        ds = CSng(dsdx) / 4096!
        dt = CSng(dtdy) / 1024!
    Else
        ds = CSng(dsdx) / 1024!
        dt = CSng(dtdy) / 1024!
    End If

    BindTileTexture tileIdx
    If m_ActiveTexW <= 0 Or m_ActiveTexH <= 0 Then Exit Sub

    uls = CSng(m_Tiles(tileIdx).uls) * 0.25!
    ult = CSng(m_Tiles(tileIdx).ult) * 0.25!

    s0 = CSng(sRaw) * 0.03125! - uls
    t0 = CSng(tRaw) * 0.03125! - ult
    If isFlip Then
        s1 = s0 + (yl - yh) * ds
        t1 = t0 + (xl - xh) * dt
    Else
        s1 = s0 + (xl - xh) * ds
        t1 = t0 + (yl - yh) * dt
    End If

    u0 = s0 / CSng(m_ActiveTexW): u1 = s1 / CSng(m_ActiveTexW)
    v0 = t0 / CSng(m_ActiveTexH): v1 = t1 / CSng(m_ActiveTexH)

    glViewport 0, 0, g_WinWidth, g_WinHeight
    ApplyRenderStates True
    glEnable GL_TEXTURE_2D
    glTexEnvi GL_TEXTURE_ENV, GL_TEXTURE_ENV_MODE, GL_MODULATE

    If m_CombUsePrim Then
        r = m_PrimR: g = m_PrimG: b = m_PrimB
    ElseIf m_CombUseEnv Then
        r = m_EnvR: g = m_EnvG: b = m_EnvB
    Else
        r = 1!: g = 1!: b = 1!
    End If

    If m_CombUseEnvA Then
        a = m_EnvA
    ElseIf m_CombUsePrimA Then
        a = m_PrimA
    Else
        a = 1!
    End If

    glMatrixMode GL_PROJECTION
    glLoadIdentity
    glOrtho 0#, 320#, 240#, 0#, -1#, 1#
    glMatrixMode GL_MODELVIEW
    glLoadIdentity

    glColor4f r, g, b, a
    glBegin GL_QUADS
        If isFlip Then
            glTexCoord2f u0, v0: glVertex2f xh, yh
            glTexCoord2f u0, v1: glVertex2f xl, yh
            glTexCoord2f u1, v1: glVertex2f xl, yl
            glTexCoord2f u1, v0: glVertex2f xh, yl
        Else
            glTexCoord2f u0, v0: glVertex2f xh, yh
            glTexCoord2f u1, v0: glVertex2f xl, yh
            glTexCoord2f u1, v1: glVertex2f xl, yl
            glTexCoord2f u0, v1: glVertex2f xh, yl
        End If
    glEnd

    glMatrixMode GL_PROJECTION
    glLoadIdentity
    glMatrixMode GL_MODELVIEW
    glLoadIdentity
End Sub

' =============================================================================
' TMEM 로딩 및 텍스처 타일 관리 (CopyMemory 고속화 + 다중 팔레트 TLUT)
' =============================================================================
Private Sub Cmd_SetTile(ByVal w0 As Long, ByVal w1 As Long)
    Dim t As Long
    t = SRL32(w1, 24) And 7&
    m_Tiles(t).fmt = SRL32(w0, 21) And 7&
    m_Tiles(t).siz = SRL32(w0, 19) And 3&
    m_Tiles(t).line = SRL32(w0, 9) And &H1FF&
    m_Tiles(t).tmem = w0 And &H1FF&
    m_Tiles(t).palette = SRL32(w1, 20) And &HF&
    m_Tiles(t).cmT = SRL32(w1, 18) And 3&
    m_Tiles(t).maskT = SRL32(w1, 14) And &HF&
    m_Tiles(t).shiftT = SRL32(w1, 10) And &HF&
    m_Tiles(t).cmS = SRL32(w1, 8) And 3&
    m_Tiles(t).maskS = SRL32(w1, 4) And &HF&
    m_Tiles(t).shiftS = w1 And &HF&
    m_TileDirty = True
End Sub

Private Sub Cmd_SetTileSize(ByVal w0 As Long, ByVal w1 As Long)
    Dim t As Long
    t = SRL32(w1, 24) And 7&
    m_Tiles(t).uls = (w0 And &HFFF000) \ &H1000&
    m_Tiles(t).ult = w0 And &HFFF&
    m_Tiles(t).lrs = (w1 And &HFFF000) \ &H1000&
    m_Tiles(t).lrt = w1 And &HFFF&
    m_TileDirty = True
End Sub

Private Sub Cmd_LoadBlock(ByVal w0 As Long, ByVal w1 As Long)
    Dim t As Long, lrs As Long, texels As Long, byteLen As Long
    Dim tmemOff As Long, srcAddr As Long

    t = SRL32(w1, 24) And 7&
    lrs = (w1 And &HFFF000) \ &H1000&
    texels = lrs + 1

    Select Case m_Tiles(t).siz
        Case 0: byteLen = (texels + 1) \ 2
        Case 1: byteLen = texels
        Case 2: byteLen = texels * 2
        Case 3: byteLen = texels * 4
    End Select

    tmemOff = (m_Tiles(t).tmem * 8) And &HFFF&
    srcAddr = m_TImgAddr
    If tmemOff + byteLen > 4096 Then byteLen = 4096 - tmemOff
    If srcAddr < 0 Or srcAddr >= RDRAM_ALLOC_SIZE Or byteLen <= 0 Then Exit Sub
    If srcAddr + byteLen > RDRAM_ALLOC_SIZE Then byteLen = RDRAM_ALLOC_SIZE - srcAddr

    CopyMemory m_TMEM(tmemOff), g_RDRAM(srcAddr), byteLen
    m_TileDirty = True
End Sub

Private Sub Cmd_LoadTile(ByVal w0 As Long, ByVal w1 As Long)
    Dim t As Long, uls As Long, ult As Long, lrs As Long, lrt As Long
    Dim w As Long, h As Long, row As Long
    Dim srcStride As Long, dstStride As Long, copyBytes As Long, cLen As Long
    Dim srcOff As Long, dstOff As Long, bppNum As Long

    t = SRL32(w1, 24) And 7&
    uls = ((w0 And &HFFF000) \ &H1000&) \ 4
    ult = (w0 And &HFFF&) \ 4
    lrs = ((w1 And &HFFF000) \ &H1000&) \ 4
    lrt = (w1 And &HFFF&) \ 4

    w = lrs - uls + 1
    h = lrt - ult + 1
    If w <= 0 Or h <= 0 Then Exit Sub

    Select Case m_TImgSiz
        Case 0: bppNum = 1
        Case 1: bppNum = 2
        Case 2: bppNum = 4
        Case 3: bppNum = 8
    End Select

    srcStride = (m_TImgWidth * bppNum) \ 2
    copyBytes = (w * bppNum + 1) \ 2
   ' dstStride = m_Tiles(t).line * 8
   
     If m_Tiles(t).siz = 3 Then
        dstStride = m_Tiles(t).line * 16
    Else
        dstStride = m_Tiles(t).line * 8
    End If
    
    If dstStride <= 0 Then dstStride = copyBytes

    For row = 0 To h - 1
        srcOff = m_TImgAddr + (ult + row) * srcStride + ((uls * bppNum) \ 2)
        dstOff = ((m_Tiles(t).tmem * 8) + row * dstStride) And &HFFF&
        If srcOff >= 0 And srcOff < RDRAM_ALLOC_SIZE And dstOff < 4096 Then
            cLen = copyBytes
            If srcOff + cLen > RDRAM_ALLOC_SIZE Then cLen = RDRAM_ALLOC_SIZE - srcOff
            If dstOff + cLen > 4096 Then cLen = 4096 - dstOff
            If cLen > 0 Then CopyMemory m_TMEM(dstOff), g_RDRAM(srcOff), cLen
        End If
    Next row
    m_TileDirty = True
End Sub

Private Sub Cmd_LoadTLUT(ByVal w1 As Long)
    Dim t As Long, palStart As Long, dstIdx As Long
    Dim count As Long, i As Long, srcOff As Long, p16 As Long
    Dim lutType As Long, c5 As Long

    t = SRL32(w1, 24) And 7&
    count = (((w1 And &HFFF000) \ &H1000&) \ 4) + 1
    If count > 256 Then count = 256

    ' TMEM 상위 절반(0x100..0x1FF)의 팔레트 오프셋 반영 (OoT 다중 CI4 팔레트 지원)
    If m_Tiles(t).tmem >= &H100& Then
        palStart = (m_Tiles(t).tmem - &H100&) And &HFF&
    Else
        palStart = 0&
    End If

    lutType = SRL32(m_OtherModeH, 14) And 3&

    For i = 0 To count - 1
        srcOff = m_TImgAddr + i * 2
        If srcOff >= 0 And srcOff + 1 < RDRAM_ALLOC_SIZE Then
            dstIdx = (palStart + i) And &HFF&
            p16 = (CLng(g_RDRAM(srcOff)) * 256&) Or CLng(g_RDRAM(srcOff + 1))
            If lutType = 3 Then ' IA16 TLUT
                m_TLUT_R(dstIdx) = CByte((p16 \ 256&) And &HFF&)
                m_TLUT_G(dstIdx) = m_TLUT_R(dstIdx)
                m_TLUT_B(dstIdx) = m_TLUT_R(dstIdx)
                m_TLUT_A(dstIdx) = CByte(p16 And &HFF&)
            Else ' RGBA16 TLUT
                c5 = (p16 \ 2048&) And 31&
                m_TLUT_R(dstIdx) = CByte((c5 * 8&) Or (c5 \ 4&))
                c5 = (p16 \ 64&) And 31&
                m_TLUT_G(dstIdx) = CByte((c5 * 8&) Or (c5 \ 4&))
                c5 = (p16 \ 2&) And 31&
                m_TLUT_B(dstIdx) = CByte((c5 * 8&) Or (c5 \ 4&))
                If (p16 And 1&) <> 0 Then m_TLUT_A(dstIdx) = 255 Else m_TLUT_A(dstIdx) = 0
            End If
        End If
    Next i
    m_TileDirty = True
End Sub

' =============================================================================
' OpenGL 텍스처 캐시 조회 / TMEM -> RGBA8888 디코딩
' =============================================================================
Private Sub BindTileTexture(ByVal tileIdx As Long)
    Dim w As Long, h As Long, tsW As Long, tsH As Long
    Dim tileW As Long, tileH As Long
    Dim rowStride As Long, tmemBase As Long, hashKey As Long
    Dim i As Long, freeSlot As Long, oldestSlot As Long, oldestUse As Long
    Dim wrapS As Long, wrapT As Long, filt As Long

    If (Not m_TileDirty) And (tileIdx = m_LastBoundTile) And (m_ActiveTexId <> 0) Then
        Exit Sub
    End If

    tsW = ((m_Tiles(tileIdx).lrs - m_Tiles(tileIdx).uls) \ 4) + 1
    tsH = ((m_Tiles(tileIdx).lrt - m_Tiles(tileIdx).ult) \ 4) + 1
    If tsW < 1 Then tsW = 1
    If tsH < 1 Then tsH = 1

    If m_Tiles(tileIdx).maskS > 0 And m_Tiles(tileIdx).maskS <= 8 Then
        tileW = g_Pow2(m_Tiles(tileIdx).maskS)
    Else
        tileW = tsW
    End If

    If m_Tiles(tileIdx).maskT > 0 And m_Tiles(tileIdx).maskT <= 8 Then
        tileH = g_Pow2(m_Tiles(tileIdx).maskT)
    Else
        tileH = tsH
    End If

    ' N64 하드웨어 규격: CLAMP 시 tsW(최대 256)까지 미러/반복 확장 후 클램프, WRAP 시 2^mask 단위 반복
    If (m_Tiles(tileIdx).cmS And 2&) <> 0 Then
        w = tsW
        wrapS = GL_CLAMP_TO_EDGE
    ElseIf m_Tiles(tileIdx).maskS > 0 And m_Tiles(tileIdx).maskS <= 8 Then
        w = tileW
        If (m_Tiles(tileIdx).cmS And 1&) <> 0 Then wrapS = GL_MIRRORED_REPEAT Else wrapS = GL_REPEAT
    Else
        w = tsW
        wrapS = GL_CLAMP_TO_EDGE
    End If

    If (m_Tiles(tileIdx).cmT And 2&) <> 0 Then
        h = tsH
        wrapT = GL_CLAMP_TO_EDGE
    ElseIf m_Tiles(tileIdx).maskT > 0 And m_Tiles(tileIdx).maskT <= 8 Then
        h = tileH
        If (m_Tiles(tileIdx).cmT And 1&) <> 0 Then wrapT = GL_MIRRORED_REPEAT Else wrapT = GL_REPEAT
    Else
        h = tsH
        wrapT = GL_CLAMP_TO_EDGE
    End If

    If w < 1 Then w = 1
    If h < 1 Then h = 1
    If w > 256 Then w = 256
    If h > 256 Then h = 256

    m_ActiveTexW = w
    m_ActiveTexH = h

    If m_Tiles(tileIdx).siz = 3 Then
        rowStride = m_Tiles(tileIdx).line * 16
    Else
        rowStride = m_Tiles(tileIdx).line * 8
    End If
    If rowStride <= 0 Then
        Select Case m_Tiles(tileIdx).siz
            Case 0: rowStride = (tileW + 1) \ 2
            Case 1: rowStride = tileW
            Case 2: rowStride = tileW * 2
            Case 3: rowStride = tileW * 4
        End Select
    End If

    tmemBase = (m_Tiles(tileIdx).tmem * 8) And &HFFF&
    hashKey = ComputeTileHash(tileIdx, tmemBase, rowStride, tileW, tileH)
    m_CacheUseCounter = m_CacheUseCounter + 1

    freeSlot = -1
    oldestSlot = 0
    oldestUse = &H7FFFFFFF

    For i = 0 To TEX_CACHE_SIZE - 1
        If m_TexCache(i).glId = 0 Then
            If freeSlot = -1 Then freeSlot = i
        Else
            If m_TexCache(i).hashKey = hashKey And _
               m_TexCache(i).fmt = m_Tiles(tileIdx).fmt And _
               m_TexCache(i).siz = m_Tiles(tileIdx).siz And _
               m_TexCache(i).w = w And m_TexCache(i).h = h And _
               m_TexCache(i).cmS = m_Tiles(tileIdx).cmS And _
               m_TexCache(i).cmT = m_Tiles(tileIdx).cmT Then
                m_TexCache(i).lastUsed = m_CacheUseCounter
                If m_ActiveTexId <> m_TexCache(i).glId Then
                    glBindTexture GL_TEXTURE_2D, m_TexCache(i).glId
                    m_ActiveTexId = m_TexCache(i).glId
                End If
                m_TileDirty = False
                m_LastBoundTile = tileIdx
                Exit Sub
            End If
            If m_TexCache(i).lastUsed < oldestUse Then
                oldestUse = m_TexCache(i).lastUsed
                oldestSlot = i
            End If
        End If
    Next i

    If freeSlot = -1 Then freeSlot = oldestSlot
    If m_TexCache(freeSlot).glId = 0 Then
        glGenTextures 1&, m_TexCache(freeSlot).glId
    End If

    DecodeTMEMToRGBA tileIdx, tmemBase, rowStride, w, h, tileW, tileH

    glBindTexture GL_TEXTURE_2D, m_TexCache(freeSlot).glId
    m_ActiveTexId = m_TexCache(freeSlot).glId

    If ((SRL32(m_OtherModeH, 12) And 3&) = 0&) Then
        filt = GL_NEAREST
    Else
        filt = GL_LINEAR
    End If

    glTexParameteri GL_TEXTURE_2D, GL_TEXTURE_MIN_FILTER, filt
    glTexParameteri GL_TEXTURE_2D, GL_TEXTURE_MAG_FILTER, filt
    glTexParameteri GL_TEXTURE_2D, GL_TEXTURE_WRAP_S, wrapS
    glTexParameteri GL_TEXTURE_2D, GL_TEXTURE_WRAP_T, wrapT

    glTexImage2D GL_TEXTURE_2D, 0&, GL_RGBA, w, h, 0&, GL_RGBA, GL_UNSIGNED_BYTE, VarPtr(m_TexRGBA(0))

    m_TexCache(freeSlot).hashKey = hashKey
    m_TexCache(freeSlot).fmt = m_Tiles(tileIdx).fmt
    m_TexCache(freeSlot).siz = m_Tiles(tileIdx).siz
    m_TexCache(freeSlot).w = w
    m_TexCache(freeSlot).h = h
    m_TexCache(freeSlot).cmS = m_Tiles(tileIdx).cmS
    m_TexCache(freeSlot).cmT = m_Tiles(tileIdx).cmT
    m_TexCache(freeSlot).lastUsed = m_CacheUseCounter

    m_TileDirty = False
    m_LastBoundTile = tileIdx
End Sub



Private Function ComputeTileHash(ByVal tileIdx As Long, ByVal tmemBase As Long, _
                                 ByVal rowStride As Long, ByVal tileW As Long, ByVal tileH As Long) As Long
    Dim hVal As Long, totalBytes As Long, stepB As Long, i As Long, idx As Long, pBase As Long
    hVal = (m_Tiles(tileIdx).fmt * 131&) Xor (m_Tiles(tileIdx).siz * 17&) Xor _
           (m_Tiles(tileIdx).palette * 4099&) Xor (tileW * 65537) Xor (tileH * 257&) Xor _
           (m_Tiles(tileIdx).maskS * 521&) Xor (m_Tiles(tileIdx).maskT * 1031&)

    totalBytes = rowStride * tileH
    If totalBytes > 4096 Then totalBytes = 4096
    stepB = totalBytes \ 256
    If stepB < 1 Then stepB = 1

    For i = 0 To totalBytes - 1 Step stepB
        idx = (tmemBase + i) And &HFFF&
        hVal = AddU32(SHL32(hVal, 5), hVal) Xor CLng(m_TMEM(idx))
    Next i
    If m_Tiles(tileIdx).fmt = 2 Then
        If m_Tiles(tileIdx).siz = 0 Then pBase = m_Tiles(tileIdx).palette * 16& Else pBase = 0&
        hVal = hVal Xor CLng(m_TLUT_R(pBase)) Xor (CLng(m_TLUT_G((pBase + 1) And &HFF&)) * 256&) _
               Xor (CLng(m_TLUT_B((pBase + 5) And &HFF&)) * 65536)
    End If

    ComputeTileHash = hVal
End Function


Private Sub DecodeTMEMToRGBA(ByVal tileIdx As Long, ByVal tmemBase As Long, _
                             ByVal rowStride As Long, ByVal w As Long, ByVal h As Long, _
                             ByVal tileW As Long, ByVal tileH As Long)
    Dim fmt As Long, siz As Long, palBase As Long
    Dim useMaskS As Boolean, useMaskT As Boolean, mirS As Boolean, mirT As Boolean
    Dim x As Long, y As Long, tx As Long, ty As Long
    Dim dst As Long, rowOff As Long, src As Long
    Dim b As Long, p16 As Long, nib As Long, v As Long, c5 As Long

    fmt = m_Tiles(tileIdx).fmt
    siz = m_Tiles(tileIdx).siz
    palBase = m_Tiles(tileIdx).palette * 16

    useMaskS = (m_Tiles(tileIdx).maskS > 0 And m_Tiles(tileIdx).maskS <= 8 And tileW > 0)
    useMaskT = (m_Tiles(tileIdx).maskT > 0 And m_Tiles(tileIdx).maskT <= 8 And tileH > 0)
    mirS = ((m_Tiles(tileIdx).cmS And 1&) <> 0)
    mirT = ((m_Tiles(tileIdx).cmT And 1&) <> 0)

    dst = 0

    For y = 0 To h - 1
        If useMaskT Then
            ty = y And (tileH - 1&)
            If mirT And ((y And tileH) <> 0) Then ty = (tileH - 1&) - ty
        Else
            ty = y
        End If
        rowOff = tmemBase + ty * rowStride

        For x = 0 To w - 1
            If useMaskS Then
                tx = x And (tileW - 1&)
                If mirS And ((x And tileW) <> 0) Then tx = (tileW - 1&) - tx
            Else
                tx = x
            End If

            Select Case fmt
                Case 0 ' RGBA
                    If siz = 2 Then ' RGBA16 (5551)
                        src = (rowOff + tx * 2) And &HFFE&
                        p16 = (CLng(m_TMEM(src)) * 256&) Or CLng(m_TMEM(src + 1))
                        c5 = (p16 \ 2048&) And 31&
                        m_TexRGBA(dst) = CByte((c5 * 8&) Or (c5 \ 4&))
                        c5 = (p16 \ 64&) And 31&
                        m_TexRGBA(dst + 1) = CByte((c5 * 8&) Or (c5 \ 4&))
                        c5 = (p16 \ 2&) And 31&
                        m_TexRGBA(dst + 2) = CByte((c5 * 8&) Or (c5 \ 4&))
                        If (p16 And 1&) <> 0 Then m_TexRGBA(dst + 3) = 255 Else m_TexRGBA(dst + 3) = 0
                    Else ' RGBA32
                        src = (rowOff + tx * 4) And &HFFC&
                        m_TexRGBA(dst) = m_TMEM(src)
                        m_TexRGBA(dst + 1) = m_TMEM(src + 1)
                        m_TexRGBA(dst + 2) = m_TMEM(src + 2)
                        m_TexRGBA(dst + 3) = m_TMEM(src + 3)
                    End If

                Case 2 ' CI
                    If siz = 0 Then ' CI4
                        src = (rowOff + (tx \ 2)) And &HFFF&
                        b = m_TMEM(src)
                        If (tx And 1&) = 0 Then nib = (b \ 16&) And &HF& Else nib = b And &HF&
                        v = (palBase + nib) And &HFF&
                    Else ' CI8
                        src = (rowOff + tx) And &HFFF&
                        v = m_TMEM(src)
                    End If
                    m_TexRGBA(dst) = m_TLUT_R(v)
                    m_TexRGBA(dst + 1) = m_TLUT_G(v)
                    m_TexRGBA(dst + 2) = m_TLUT_B(v)
                    m_TexRGBA(dst + 3) = m_TLUT_A(v)

                Case 3 ' IA
                    If siz = 0 Then ' IA4
                        src = (rowOff + (tx \ 2)) And &HFFF&
                        b = m_TMEM(src)
                        If (tx And 1&) = 0 Then nib = (b \ 16&) And &HF& Else nib = b And &HF&
                        v = (((nib \ 2&) And 7&) * 255&) \ 7&
                        m_TexRGBA(dst) = CByte(v)
                        m_TexRGBA(dst + 1) = CByte(v)
                        m_TexRGBA(dst + 2) = CByte(v)
                        If (nib And 1&) <> 0 Then m_TexRGBA(dst + 3) = 255 Else m_TexRGBA(dst + 3) = 0
                    ElseIf siz = 1 Then ' IA8
                        src = (rowOff + tx) And &HFFF&
                        b = m_TMEM(src)
                        v = ((b \ 16&) And &HF&) * 17&
                        m_TexRGBA(dst) = CByte(v)
                        m_TexRGBA(dst + 1) = CByte(v)
                        m_TexRGBA(dst + 2) = CByte(v)
                        m_TexRGBA(dst + 3) = CByte((b And &HF&) * 17&)
                    Else ' IA16
                        src = (rowOff + tx * 2) And &HFFE&
                        m_TexRGBA(dst) = m_TMEM(src)
                        m_TexRGBA(dst + 1) = m_TMEM(src)
                        m_TexRGBA(dst + 2) = m_TMEM(src)
                        m_TexRGBA(dst + 3) = m_TMEM(src + 1)
                    End If

                Case 4 ' I
                    If siz = 0 Then ' I4
                        src = (rowOff + (tx \ 2)) And &HFFF&
                        b = m_TMEM(src)
                        If (tx And 1&) = 0 Then nib = (b \ 16&) And &HF& Else nib = b And &HF&
                        v = nib * 17&
                    Else ' I8
                        src = (rowOff + tx) And &HFFF&
                        v = m_TMEM(src)
                    End If
                    m_TexRGBA(dst) = CByte(v)
                    m_TexRGBA(dst + 1) = CByte(v)
                    m_TexRGBA(dst + 2) = CByte(v)
                    m_TexRGBA(dst + 3) = CByte(v)

                Case Else
                    m_TexRGBA(dst) = 255: m_TexRGBA(dst + 1) = 255
                    m_TexRGBA(dst + 2) = 255: m_TexRGBA(dst + 3) = 255
            End Select

            dst = dst + 4
        Next x
    Next y
End Sub

Private Function GetGLWrapMode(ByVal cm As Long, ByVal mask As Long) As Long
    If (cm And 2&) <> 0 Or mask = 0 Then
        GetGLWrapMode = GL_CLAMP_TO_EDGE
    ElseIf (cm And 1&) <> 0 Then
        GetGLWrapMode = GL_MIRRORED_REPEAT
    Else
        GetGLWrapMode = GL_REPEAT
    End If
End Function

Private Function GetShiftScale(ByVal shift As Long) As Single
    If shift = 0 Then
        GetShiftScale = 1!
    ElseIf shift <= 10 Then
        GetShiftScale = 1! / CSng(g_Pow2(shift))
    Else
        GetShiftScale = CSng(g_Pow2(16 - shift))
    End If
End Function

