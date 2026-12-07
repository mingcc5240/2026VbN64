Attribute VB_Name = "modF3D"
Option Explicit

Private Declare Sub CopyMemory Lib "kernel32.dll" Alias "RtlMoveMemory" ( _
    ByRef Destination As Any, ByRef Source As Any, ByVal Length As Long)

' --- 공통 Geometry Mode 플래그 ---
Private Const G_ZBUFFER As Long = &H1&
Private Const G_SHADE As Long = &H4&
Private Const G_LIGHTING As Long = &H20000
Private Const G_TEXTURE_GEN As Long = &H40000
Private Const G_TEXTURE_GEN_LINEAR As Long = &H80000

Private Const G_CULL_FRONT_F3D As Long = &H1000&
Private Const G_CULL_BACK_F3D As Long = &H2000&
Private Const G_CULL_FRONT_EX2 As Long = &H200&
Private Const G_CULL_BACK_EX2 As Long = &H400&

Private Const INV_255 As Single = 3.921569E-03!
Private Const TEX_CACHE_SIZE As Long = 1024 ' 128버킷 x 8-Way

' --- 4x4 행렬 ---
Private Type Mtx44
    m(0 To 15) As Single
End Type

' --- 정점 버퍼 ---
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

' --- 조명 ---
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

' --- OpenGL 텍스처 캐시 (이중 32비트=64비트급 해시 + rawW/rawH/lutMode 검증) ---
Private Type TexCacheEntry
    glId As Long
    hash1 As Long
    hash2 As Long
    fmt As Long
    siz As Long
    w As Long
    h As Long
    rawW As Long
    rawH As Long
    cmS As Long
    cmT As Long
    lutMode As Long
    lastUsed As Long
End Type

' --- 후반부 1,024 명령어 DL 덤프 링버퍼 ---
Private Type DlDumpRec
    seq As Long
    tri As Long
    cmd As Long
    w0 As Long
    w1 As Long
    omH As Long
    omL As Long
    geom As Long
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
Private m_CombUseTex As Boolean
Private m_CombUseTexA As Boolean
Private m_CombUseTex1Only As Boolean
Private m_CombUseBothTex As Boolean
Private m_CombUseShade As Boolean
Private m_CombUsePrim As Boolean
Private m_CombUseEnv As Boolean
Private m_CombMulPrim As Boolean
Private m_CombMulEnv As Boolean
Private m_CombUseShadeA As Boolean
Private m_CombUsePrimA As Boolean
Private m_CombUseEnvA As Boolean
Private m_CombTexMode As Long ' 0=MODULATE, 1=ADD, 2=DECAL, 3=BLEND/INTERP
Private m_CombBlendSrcA As Long
Private m_CombBlendSrcB As Long
Private m_CombBlendAddB As Boolean
Private m_TexEnvColor(0 To 3) As Single
Private m_CombDualMode As Long
Private m_CombDualFactorSrc As Long

Private m_CombBlendCAlpha As Boolean
Private m_CombAlphaInterp As Boolean
Private m_CombAlphaSrcA As Long
Private m_CombAlphaSrcB As Long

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
Private m_TmemDxt(0 To 511) As Long

Private m_TLUT_R(0 To 255) As Byte
Private m_TLUT_G(0 To 255) As Byte
Private m_TLUT_B(0 To 255) As Byte
Private m_TLUT_A(0 To 255) As Byte

Private m_TexCache(0 To TEX_CACHE_SIZE - 1) As TexCacheEntry
Private m_TexRGBA() As Byte
Private m_CacheUseCounter As Long
Private m_ActiveTexId As Long
Private m_ActiveRawW As Long
Private m_ActiveRawH As Long
Private m_ActiveTexW As Long
Private m_ActiveTexH As Long
Private m_TileDirty As Boolean
Private m_LastBoundTile As Long
Private m_TileCached(0 To 7) As Boolean
Private m_TileTexId(0 To 7) As Long
Private m_TileTexW(0 To 7) As Long
Private m_TileTexH(0 To 7) As Long

' 고속 CRC32 해시 테이블 (ComputeTileHash용)
Private m_HashCrc(0 To 255) As Long
Private m_HashReady As Boolean

' 삼각형 배칭 상태
Private m_InTriBatch As Boolean
Private m_BatchUseTex As Boolean
Private m_BatchColorMode As Long
Private m_BatchConstR As Single, m_BatchConstG As Single, m_BatchConstB As Single
Private m_BatchAlphaMode As Long
Private m_BatchConstA As Single
Private m_BatchUls As Single, m_BatchUlt As Single
Private m_BatchInvW As Single, m_BatchInvH As Single
Private m_BatchShiftS As Single, m_BatchShiftT As Single

' 뷰포트 / 깊이 / 시저
Private m_VpScaleX As Single, m_VpScaleY As Single, m_VpScaleZ As Single
Private m_VpTransX As Single, m_VpTransY As Single, m_VpTransZ As Single
Private m_LogicalX As Single, m_LogicalY As Single
Private m_LogicalW As Single, m_LogicalH As Single
Private m_PrimDepthZ As Single
Private m_ScissorActive As Boolean
Private m_ScissorX As Long, m_ScissorY As Long, m_ScissorW As Long, m_ScissorH As Long

' OpenGL 중복 호출 방지 상태 캐시
Private m_GL_StateValid As Boolean
Private m_GL_LastIs2D As Boolean
Private m_GL_LastGeom As Long
Private m_GL_LastOtherL As Long
Private m_GL_LastOtherH As Long
Private m_GL_LastUseTexA As Boolean
Private m_GL_LastFlipX As Boolean
Private m_GL_LastFlipY As Boolean

Private m_GL_VpValid As Boolean
Private m_GL_LastVpX As Long, m_GL_LastVpY As Long
Private m_GL_LastVpW As Long, m_GL_LastVpH As Long

' S2DEX2 프리렌더 배경 캐시
Private m_BgTexId As Long
Private m_BgRGBA() As Byte
Private m_BgLastAddr As Long
Private m_BgLastHash As Long
Private m_BgLastW As Long
Private m_BgLastH As Long

' DL 링버퍼
Private m_DlTail(0 To 1023) As DlDumpRec

' 통계 및 디버그 플래그
Public g_F3D_TriCount As Long
Public g_DumpNextDL As Boolean

Public g_F3D_UnkTotal As Long
Public g_F3D_UnkCount As Long
Public g_F3D_UnkUcode(0 To 31) As Long
Public g_F3D_UnkCmd(0 To 31) As Long
Public g_F3D_UnkW0(0 To 31) As Long
Public g_F3D_UnkW1(0 To 31) As Long
Public g_F3D_UnkHits(0 To 31) As Long
Public g_F3D_TexCacheHits As Long
Public g_F3D_TexCacheMisses As Long

Private m_LastDlStart As Long
Private m_LastDlTotal As Long
Private m_LastDlUcode As Long
Private m_LastDlTri As Long

' --- Vertex Array 인터리브드 정점 (10 Single = 40바이트 고정 정렬) ---
Private Const MAX_BATCH_VERTS As Long = 1536&  ' 512 삼각형 x 3 정점
Private Const BATCH_VTX_STRIDE As Long = 40&

Private Type GLBatchVtx
    x As Single
    y As Single
    z As Single
    w As Single
    r As Single
    g As Single
    b As Single
    a As Single
    u As Single
    v As Single
End Type

Private m_BatchVtx(0 To MAX_BATCH_VERTS - 1) As GLBatchVtx
Private m_BatchVertCount As Long
Private m_VA_TexEnabled As Boolean

' =============================================================================
' 초기화 및 리셋
' =============================================================================
Private Sub InitHashTable()
    Dim i As Long, j As Long, c As Long
    If m_HashReady Then Exit Sub
    For i = 0 To 255
        c = i
        For j = 0 To 7
            If (c And 1&) <> 0 Then
                If c < 0 Then
                    c = (((c And &H7FFFFFFF) \ 2&) Or &H40000000) Xor &HEDB88320
                Else
                    c = (c \ 2&) Xor &HEDB88320
                End If
            Else
                If c < 0 Then
                    c = ((c And &H7FFFFFFF) \ 2&) Or &H40000000
                Else
                    c = c \ 2&
                End If
            End If
        Next j
        m_HashCrc(i) = c
    Next i
    m_HashReady = True
End Sub

Public Sub F3D_Reset()
    Dim i As Long
    InitHashTable
    Erase m_Segments
    Erase m_TMEM
    For i = 0 To 511
        m_TmemDxt(i) = -1&
    Next i
    ReDim m_TexRGBA(0 To 1048575) ' 최대 512x512 RGBA8888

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
    m_CombBlendCAlpha = False
    m_CombAlphaInterp = False
    m_CombAlphaSrcA = 0: m_CombAlphaSrcB = 0
    m_NumLights = 1
    m_ColorImgAddr = 0: m_ColorImgWidth = 320
    m_DepthImgAddr = 0
    m_TexOn = False: m_TexTile = 0
    m_TexScaleS = 1!: m_TexScaleT = 1!
    m_PrimR = 1!: m_PrimG = 1!: m_PrimB = 1!: m_PrimA = 1!
    m_EnvR = 1!: m_EnvG = 1!: m_EnvB = 1!: m_EnvA = 1!
    m_FogR = 0!: m_FogG = 0!: m_FogB = 0!: m_FogA = 1!

    m_VpScaleX = 160!: m_VpScaleY = 120!: m_VpScaleZ = 511!
    m_VpTransX = 160!: m_VpTransY = 120!: m_VpTransZ = 511!
    m_LogicalX = 0!: m_LogicalY = 0!
    m_LogicalW = 320!: m_LogicalH = 240!
    m_PrimDepthZ = 1!
    m_ScissorActive = False

    m_CacheUseCounter = 0
    m_ActiveTexId = 0
    InvalidateAllTiles
    m_LastBoundTile = -1
    m_InTriBatch = False
    
    m_BatchVertCount = 0&
    m_VA_TexEnabled = False
    
    m_GL_StateValid = False
    m_GL_VpValid = False

    For i = 0 To TEX_CACHE_SIZE - 1
        If m_TexCache(i).glId <> 0 Then
            glDeleteTextures 1&, m_TexCache(i).glId
            m_TexCache(i).glId = 0
        End If
        m_TexCache(i).hash1 = 0
        m_TexCache(i).hash2 = 0
        m_TexCache(i).lastUsed = 0
    Next i

    If m_BgTexId <> 0 Then
        glDeleteTextures 1&, m_BgTexId
        m_BgTexId = 0
    End If
    ReDim m_BgRGBA(0 To 524287) ' 512 x 256 x 4
    m_BgLastAddr = -1&
    m_BgLastHash = 0&
    m_BgLastW = 0&: m_BgLastH = 0&
    F3D_ClearDiagLogs
    m_LastDlTotal = 0&
End Sub

Private Sub InvalidateAllTiles()
    Dim t As Long
    For t = 0 To 7
        m_TileCached(t) = False
    Next t
    m_TileDirty = True
End Sub

Private Sub BeginVertexArrayFrame()
    m_BatchVertCount = 0&
    m_InTriBatch = False
    glEnableClientState GL_VERTEX_ARRAY
    glEnableClientState GL_COLOR_ARRAY
    glVertexPointer 4&, GL_FLOAT, BATCH_VTX_STRIDE, m_BatchVtx(0).x
    glColorPointer 4&, GL_FLOAT, BATCH_VTX_STRIDE, m_BatchVtx(0).r
    glTexCoordPointer 2&, GL_FLOAT, BATCH_VTX_STRIDE, m_BatchVtx(0).u
    glDisableClientState GL_TEXTURE_COORD_ARRAY
    m_VA_TexEnabled = False
End Sub

Private Sub EndVertexArrayFrame()
    FlushTriBatch
    glDisableClientState GL_VERTEX_ARRAY
    glDisableClientState GL_COLOR_ARRAY
    If m_VA_TexEnabled Then
        glDisableClientState GL_TEXTURE_COORD_ARRAY
        m_VA_TexEnabled = False
    End If
End Sub

' 버퍼가 가득 찼을 때 상태 재설정 없이 현재 누적 정점만 GPU로 전송
Private Sub FlushBatchDrawOnly()
    If m_BatchVertCount > 0& Then
        If m_BatchUseTex <> m_VA_TexEnabled Then
            If m_BatchUseTex Then
                glEnableClientState GL_TEXTURE_COORD_ARRAY
            Else
                glDisableClientState GL_TEXTURE_COORD_ARRAY
            End If
            m_VA_TexEnabled = m_BatchUseTex
        End If
        glDrawArrays GL_TRIANGLES, 0&, m_BatchVertCount
        m_BatchVertCount = 0&
    End If
End Sub

Private Sub FlushTriBatch()
    If m_InTriBatch Then
        FlushBatchDrawOnly
        m_InTriBatch = False
    End If
End Sub

'Private Sub FlushTriBatch()
'    If m_InTriBatch Then
'        glEnd
'        m_InTriBatch = False
'    End If
'End Sub

Private Sub Apply3DViewport()
    Dim vpW As Single, vpH As Single, vpLeft As Single, vpTop As Single
    Dim glX As Long, glY As Long, glW As Long, glH As Long
    Dim nearZ As Double, farZ As Double

    vpW = Abs(m_VpScaleX) * 2!
    vpH = Abs(m_VpScaleY) * 2!
    If vpW < 16! Or vpH < 16! Then
        glX = 0: glY = 0: glW = g_WinWidth: glH = g_WinHeight
    Else
        vpLeft = (m_VpTransX - Abs(m_VpScaleX)) - m_LogicalX
        vpTop = (m_VpTransY - Abs(m_VpScaleY)) - m_LogicalY
        glX = CLng(vpLeft * CSng(g_WinWidth) / m_LogicalW)
        glW = CLng(vpW * CSng(g_WinWidth) / m_LogicalW)
        glH = CLng(vpH * CSng(g_WinHeight) / m_LogicalH)
        glY = g_WinHeight - CLng((vpTop + vpH) * CSng(g_WinHeight) / m_LogicalH)
        If glW < 16 Or glH < 16 Then
            glX = 0: glY = 0: glW = g_WinWidth: glH = g_WinHeight
        End If
    End If

    If m_GL_VpValid And glX = m_GL_LastVpX And glY = m_GL_LastVpY And _
       glW = m_GL_LastVpW And glH = m_GL_LastVpH Then
        Exit Sub
    End If

    m_GL_VpValid = True
    m_GL_LastVpX = glX: m_GL_LastVpY = glY
    m_GL_LastVpW = glW: m_GL_LastVpH = glH
    glViewport glX, glY, glW, glH

    If Abs(m_VpScaleZ) > 0.1! Then
        nearZ = (CDbl(m_VpTransZ) - CDbl(m_VpScaleZ)) / 1023#
        farZ = (CDbl(m_VpTransZ) + CDbl(m_VpScaleZ)) / 1023#
        If nearZ < 0# Then nearZ = 0# Else If nearZ > 1# Then nearZ = 1#
        If farZ < 0# Then farZ = 0# Else If farZ > 1# Then farZ = 1#
    Else
        nearZ = 0#: farZ = 1#
    End If
    glDepthRange nearZ, farZ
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
' 통합 삼각형 배칭 렌더러 (F3D / F3DEX / F3DEX2 / F3DWRUS 공통)
' =============================================================================

' =============================================================================
' 통합 삼각형 Vertex Array 배칭 렌더러 (F3D / F3DEX / F3DEX2 / F3DWRUS 공통)
' =============================================================================
Private Sub EmitTriangle(ByVal i0 As Long, ByVal i1 As Long, ByVal i2 As Long)
    Dim idx(0 To 2) As Long
    Dim k As Long, slot As Long, vi As Long
    Dim cr As Single, cg As Single, cb As Single, ca As Single
    Dim useTile As Long
    Dim usePrimZ As Boolean

    If i0 < 0 Or i0 > 31 Or i1 < 0 Or i1 > 31 Or i2 < 0 Or i2 > 31 Then Exit Sub

    If m_TexOn And m_CombUseBothTex Then
        EmitDualTexTriangle i0, i1, i2
        Exit Sub
    End If

    If Not m_InTriBatch Then
        Apply3DViewport
        ApplyRenderStates False

        m_BatchUseTex = m_TexOn And m_CombUseTex

        If m_BatchUseTex Then
            If m_CombUseTex1Only Then useTile = (m_TexTile + 1&) And 7& Else useTile = m_TexTile
            BindTileTexture useTile
            glEnable GL_TEXTURE_2D

            If m_CombTexMode = 3 Then
                If m_CombAlphaInterp Then
                    ApplyTexCombineInterp
                Else
                    SetTexEnvColorFromSrc m_CombBlendSrcA, m_CombBlendSrcB, m_CombBlendAddB
                    glTexEnvi GL_TEXTURE_ENV, GL_TEXTURE_ENV_MODE, GL_BLEND
                    glTexEnvfv GL_TEXTURE_ENV, GL_TEXTURE_ENV_COLOR, m_TexEnvColor(0)
                End If
            ElseIf m_CombTexMode = 1 Then
                glTexEnvi GL_TEXTURE_ENV, GL_TEXTURE_ENV_MODE, GL_ADD
            ElseIf m_CombTexMode = 2 Then
                glTexEnvi GL_TEXTURE_ENV, GL_TEXTURE_ENV_MODE, GL_DECAL
            Else
                glTexEnvi GL_TEXTURE_ENV, GL_TEXTURE_ENV_MODE, GL_MODULATE
            End If

            m_BatchUls = CSng(m_Tiles(useTile).uls) * 0.25!
            m_BatchUlt = CSng(m_Tiles(useTile).ult) * 0.25!
            If g_GfxUcode = UCODE_F3DEX2 Then
                m_BatchShiftS = GetShiftScale(m_Tiles(useTile).shiftS) * m_TexScaleS
                m_BatchShiftT = GetShiftScale(m_Tiles(useTile).shiftT) * m_TexScaleT
            Else
                m_BatchShiftS = GetShiftScale(m_Tiles(useTile).shiftS)
                m_BatchShiftT = GetShiftScale(m_Tiles(useTile).shiftT)
            End If
            If m_ActiveTexW > 0 Then m_BatchInvW = 1! / CSng(m_ActiveTexW) Else m_BatchInvW = 0!
            If m_ActiveTexH > 0 Then m_BatchInvH = 1! / CSng(m_ActiveTexH) Else m_BatchInvH = 0!
        Else
            glDisable GL_TEXTURE_2D
        End If

        If m_CombTexMode = 3 Or m_CombTexMode = 2 Then
            Select Case m_CombBlendSrcB
                Case 1&
                    m_BatchColorMode = 5
                    m_BatchConstR = m_PrimR: m_BatchConstG = m_PrimG: m_BatchConstB = m_PrimB
                Case 2&
                    m_BatchColorMode = 5
                    m_BatchConstR = m_EnvR: m_BatchConstG = m_EnvG: m_BatchConstB = m_EnvB
                Case 3&
                    m_BatchColorMode = 1
                Case 5&
                    m_BatchColorMode = 5
                    m_BatchConstR = 0!: m_BatchConstG = 0!: m_BatchConstB = 0!
                Case Else
                    m_BatchColorMode = 0
            End Select
        ElseIf m_CombTexMode = 1 Then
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
        ElseIf m_CombUsePrim And (m_CombMulPrim Or (Not m_CombUseTex)) Then
            m_BatchColorMode = 5
            If m_CombMulEnv And m_CombMulPrim Then
                m_BatchConstR = m_PrimR * m_EnvR: m_BatchConstG = m_PrimG * m_EnvG: m_BatchConstB = m_PrimB * m_EnvB
            Else
                m_BatchConstR = m_PrimR: m_BatchConstG = m_PrimG: m_BatchConstB = m_PrimB
            End If
        ElseIf m_CombUseEnv And (m_CombMulEnv Or (Not m_CombUseTex)) Then
            m_BatchColorMode = 5
            m_BatchConstR = m_EnvR: m_BatchConstG = m_EnvG: m_BatchConstB = m_EnvB
        Else
            m_BatchColorMode = 0
        End If

        If m_BatchUseTex And m_CombTexMode = 3 And m_CombAlphaInterp Then
            If m_CombAlphaSrcB = 3& Then
                m_BatchAlphaMode = 1
            Else
                m_BatchAlphaMode = 0
                m_BatchConstA = GetCombAlphaVal(m_CombAlphaSrcB)
            End If
        ElseIf m_CombUseEnvA Then
            m_BatchAlphaMode = 0: m_BatchConstA = m_EnvA
        ElseIf m_CombUsePrimA Then
            m_BatchAlphaMode = 0: m_BatchConstA = m_PrimA
        ElseIf m_CombUseShadeA Then
            m_BatchAlphaMode = 1
        Else
            m_BatchAlphaMode = 0: m_BatchConstA = 1!
        End If

        m_BatchVertCount = 0&
        m_InTriBatch = True
    ElseIf m_BatchVertCount + 3& > MAX_BATCH_VERTS Then
        FlushBatchDrawOnly
    End If

    idx(0) = i0: idx(1) = i1: idx(2) = i2
    usePrimZ = ((m_OtherModeL And &H4&) <> 0)
    vi = m_BatchVertCount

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

        m_BatchVtx(vi).r = cr
        m_BatchVtx(vi).g = cg
        m_BatchVtx(vi).b = cb
        m_BatchVtx(vi).a = ca

        If m_BatchUseTex Then
            m_BatchVtx(vi).u = (m_Vtx(slot).sTexel * m_BatchShiftS - m_BatchUls + 0.5!) * m_BatchInvW
            m_BatchVtx(vi).v = (m_Vtx(slot).tTexel * m_BatchShiftT - m_BatchUlt + 0.5!) * m_BatchInvH
        End If

        m_BatchVtx(vi).x = m_Vtx(slot).cx
        m_BatchVtx(vi).y = m_Vtx(slot).cy
        If usePrimZ Then
            m_BatchVtx(vi).z = m_PrimDepthZ * m_Vtx(slot).cw
        Else
            m_BatchVtx(vi).z = m_Vtx(slot).cz
        End If
        m_BatchVtx(vi).w = m_Vtx(slot).cw

        vi = vi + 1&
    Next k

    m_BatchVertCount = vi
    g_F3D_TriCount = g_F3D_TriCount + 1
End Sub

' =============================================================================
' 통합 디스플레이 리스트 인터프리터 (F3D / F3DEX / F3DEX2 / F3DWRUS)
' =============================================================================
Public Sub F3D_ProcessDisplayList(ByVal startAddr As Long)
    Dim pc As Long
    Dim w0 As Long, w1 As Long, cmd As Long
    Dim nextW0 As Long, nextW1 As Long, nextCmd As Long
    Dim sRaw As Long, tRaw As Long, dsdx As Long, dtdy As Long
    Dim cmdCount As Long
    Dim targetAddr As Long
    Dim isEX2 As Boolean, isEX1 As Boolean, isWRUS As Boolean
    Dim numPop As Long
    Dim vIdx As Long, scrZ As Double
    Dim where As Long, slot As Long
    Dim doDump As Boolean, dumpTotal As Long, startI As Long, di As Long, rIdx As Long
    Dim dumpFF As Integer
    Dim captureDL As Boolean, savedPath As String, errMsg As String

    m_GL_StateValid = False: m_GL_VpValid = False

    pc = SegToPhys(startAddr)
    m_DLStackPtr = 0
    m_MVPtr = 0
    SetIdentity m_MVStack(0)
    UpdateMVP

    m_VpScaleZ = 511!: m_VpTransZ = 511!
    m_PrimDepthZ = 1!
    m_ScissorActive = False
    glDepthRange 0#, 1#

    m_ActiveTexId = 0
    InvalidateAllTiles
    m_LastBoundTile = -1
    m_InTriBatch = False
    g_F3D_TriCount = 0

    m_LogicalX = 0!: m_LogicalY = 0!
    m_LogicalW = 320!: m_LogicalH = 240!

    isEX2 = (g_GfxUcode = UCODE_F3DEX2)
    isEX1 = (g_GfxUcode = UCODE_F3DEX)
    isWRUS = (g_GfxUcode = UCODE_F3DWRUS)

    glViewport 0, 0, g_WinWidth, g_WinHeight
    glDisable GL_SCISSOR_TEST
    glMatrixMode GL_PROJECTION
    glLoadIdentity
    glMatrixMode GL_MODELVIEW
    glLoadIdentity

    ' 1) 루프 진입 직전 (glMatrixMode GL_MODELVIEW / glLoadIdentity 바로 아래):
    BeginVertexArrayFrame
    
    doDump = False
    dumpTotal = 0&
    If g_DumpNextDL Then
        g_DumpNextDL = False
        doDump = True
    End If

    captureDL = doDump Or g_DebugOpen
    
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

        If captureDL Then
            rIdx = dumpTotal And 1023&
            m_DlTail(rIdx).seq = dumpTotal
            m_DlTail(rIdx).tri = g_F3D_TriCount
            m_DlTail(rIdx).cmd = cmd
            m_DlTail(rIdx).w0 = w0
            m_DlTail(rIdx).w1 = w1
            m_DlTail(rIdx).omH = m_OtherModeH
            m_DlTail(rIdx).omL = m_OtherModeL
            m_DlTail(rIdx).geom = m_GeomMode
            dumpTotal = dumpTotal + 1&
        End If

        ' --- 1. 공통 RDP 명령어 (0xE4 ~ 0xFF) ---
        If cmd >= &HE4& Then
            Select Case cmd
                Case &HE6&, &HE7&, &HE8&, &HE9&, &HEA&, &HEB&, &HEC&, &HF9&
                    ' SYNC / 무해 RDP 명령어

                Case &HE4&, &HE5& ' G_TEXRECT / G_TEXRECTFLIP
                    FlushTriBatch
                    sRaw = 0: tRaw = 0: dsdx = 1024: dtdy = 1024
                    If pc + 7 < RDRAM_ALLOC_SIZE Then
                        nextW0 = ReadBE32Arr(g_RDRAM, pc)
                        nextW1 = ReadBE32Arr(g_RDRAM, pc + 4)
                        nextCmd = SRL32(nextW0, 24)
                        If nextCmd = &HE1& Or nextCmd = &HB4& Or nextCmd = &HB3& Then
                            sRaw = SignExt16(SRL32(nextW1, 16) And &HFFFF&)
                            tRaw = SignExt16(nextW1 And &HFFFF&)
                            pc = pc + 8
                            If pc + 7 < RDRAM_ALLOC_SIZE Then
                                nextW0 = ReadBE32Arr(g_RDRAM, pc)
                                nextW1 = ReadBE32Arr(g_RDRAM, pc + 4)
                                nextCmd = SRL32(nextW0, 24)
                                'If nextCmd = &HF1& Or nextCmd = &HB3& Or ((Not isEX1) And nextCmd = &HB2&) Then
                                ' 기존: If nextCmd = &HF1& Or nextCmd = &HB3& Or ((Not isEX1) And nextCmd = &HB2&) Then
                                ' 수정: F3DEX 0.95에서도 G_RDPHALF_CONT(하위 24비트=0)는 안전하게 파싱하고, 실제 G_MODIFYVTX(where<>0)만 분리
                                 If nextCmd = &HF1& Or nextCmd = &HB3& Or (nextCmd = &HB2& And ((Not isEX1) Or ((nextW0 And &HFFFFFF) = 0&))) Then
                                    dsdx = SignExt16(SRL32(nextW1, 16) And &HFFFF&)
                                    dtdy = SignExt16(nextW1 And &HFFFF&)
                                    pc = pc + 8
                                End If
                            End If
                        End If
                    End If
                    Cmd_TexRect w0, w1, sRaw, tRaw, dsdx, dtdy, (cmd = &HE5&)

                Case &HED& ' G_SETSCISSOR
                    FlushTriBatch
                    Cmd_SetScissor w0, w1

                Case &HEE& ' G_SETPRIMDEPTH
                    FlushTriBatch
                    m_PrimDepthZ = (CSng(SRL32(w1, 16) And &H7FFF&) / 16383.5!) - 1!

                Case &HEF& ' G_RDPSETOTHERMODE
                    FlushTriBatch
                    m_OtherModeH = w0 And &HFFFFFF
                    m_OtherModeL = w1
                    DecodeCombine
                    InvalidateAllTiles

                Case &HF0& ' G_LOADTLUT
                    FlushTriBatch
                    Cmd_LoadTLUT w0, w1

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
                Case Else: LogUnknownGbiCmd cmd, w0, w1
            End Select

        ' --- 2. F3DEX2 / F3DZEX (GBI2: 젤다 OoT / 릿지레이서 64) ---
        ElseIf isEX2 Then
            Select Case cmd
                Case &H0&, &H3&, &HC0&
                    ' NOOP / G_CULLDL

                Case &H1& ' G_VTX (F3DEX2)
                    FlushTriBatch
                    Cmd_Vtx_EX2 w0, w1

                Case &H2& ' G_MODIFYVTX
                    FlushTriBatch
                    Cmd_ModifyVtx_EX2 w0, w1

                Case &H4& ' G_BRANCH_Z
                    FlushTriBatch
                    vIdx = (w0 And &HFFF&) \ 2&
                    If vIdx >= 0 And vIdx <= 31 Then
                        If m_Vtx(vIdx).cw <= 0.0001! Then
                            If w1 >= 0& Then pc = SegToPhys(m_Half1)
                        Else
                            scrZ = (CDbl(m_Vtx(vIdx).cz) / CDbl(m_Vtx(vIdx).cw)) * CDbl(m_VpScaleZ) + CDbl(m_VpTransZ)
                            If scrZ < 0# Then scrZ = 0#
                            If scrZ > 1023# Then scrZ = 1023#
                            If (scrZ * 65536#) <= CDbl(w1) Then
                                pc = SegToPhys(m_Half1)
                            End If
                        End If
                    End If

                Case &H5& ' G_TRI1
                    EmitTriangle (w0 And &HFF0000) \ &H20000, _
                                 (w0 And &HFF00&) \ &H200&, _
                                 (w0 And &HFF&) \ 2&

                Case &H6&, &H7& ' G_TRI2 / G_QUAD
                    EmitTriangle (w0 And &HFF0000) \ &H20000, _
                                 (w0 And &HFF00&) \ &H200&, _
                                 (w0 And &HFF&) \ 2&
                    EmitTriangle (w1 And &HFF0000) \ &H20000, _
                                 (w1 And &HFF00&) \ &H200&, _
                                 (w1 And &HFF&) \ 2&

                Case &H9& ' S2DEX2 G_BG_1CYC
                    FlushTriBatch
                    Cmd_S2DEX_Bg w1, False

                Case &HA& ' S2DEX2 G_BG_COPY
                    FlushTriBatch
                    Cmd_S2DEX_Bg w1, True

                Case &HD7& ' G_TEXTURE
                    FlushTriBatch
                    m_TexTile = (w0 And &H700&) \ &H100&
                    m_TexOn = ((w0 And &HFF&) <> 0)
                    m_TexScaleS = CSng(U32ToDbl(SRL32(w1, 16) And &HFFFF&) / 65536#)
                    m_TexScaleT = CSng(U32ToDbl(w1 And &HFFFF&) / 65536#)
                    m_TileDirty = True

                Case &HD8& ' G_POPMTX
                    FlushTriBatch
                    numPop = SRL32(w1, 6)
                    If numPop < 1 Then numPop = 1
                    m_MVPtr = m_MVPtr - numPop
                    If m_MVPtr < 0 Then m_MVPtr = 0
                    UpdateMVP

                Case &HD9& ' G_GEOMETRYMODE
                    FlushTriBatch
                    m_GeomMode = (m_GeomMode And (w0 And &HFFFFFF)) Or w1

                Case &HDA& ' G_MTX
                    FlushTriBatch
                    Cmd_MTX_EX2 w0, w1

                Case &HDB& ' G_MOVEWORD
                    Cmd_MoveWord_EX2 w0, w1

                Case &HDC& ' G_MOVEMEM
                    FlushTriBatch
                    Cmd_MoveMem_EX2 w0, w1

                Case &HDE& ' G_DL
                    targetAddr = SegToPhys(w1)
                    If ((w0 And &HFF0000) = 0) Then
                        If m_DLStackPtr < 64 Then
                            m_DLStack(m_DLStackPtr) = pc
                            m_DLStackPtr = m_DLStackPtr + 1
                        End If
                    End If
                    pc = targetAddr

                Case &HDF& ' G_ENDDL
                    If m_DLStackPtr > 0 Then
                        m_DLStackPtr = m_DLStackPtr - 1
                        pc = m_DLStack(m_DLStackPtr)
                    Else
                        Exit Do
                    End If

                Case &HE1& ' G_RDPHALF_1
                    m_Half1 = w1

                Case &HE2& ' G_SETOTHERMODE_L
                    FlushTriBatch
                    Cmd_SetOtherMode_EX2 False, w0, w1

                Case &HE3& ' G_SETOTHERMODE_H
                    FlushTriBatch
                    Cmd_SetOtherMode_EX2 True, w0, w1
                Case Else: LogUnknownGbiCmd cmd, w0, w1
            End Select

        ' --- 3. F3D / F3DEX / F3DWRUS (GBI0/GBI1: SM64 / 웨이브레이스 / 마리오 카트) ---
        Else
            Select Case cmd
                Case &H1& ' G_MTX
                    FlushTriBatch
                    Cmd_MTX_F3D w0, w1

                Case &H3& ' G_MOVEMEM
                    FlushTriBatch
                    Cmd_MoveMem_F3D w0, w1

                Case &H4& ' G_VTX
                    FlushTriBatch
                    If isWRUS Then
                        Cmd_Vtx_WRUS w0, w1
                    ElseIf isEX1 Then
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

                Case &HB0& ' F3DEX G_BRANCH_Z
                    If isEX1 Then
                        FlushTriBatch
                        vIdx = (w0 And &HFFF&) \ 2&
                        If vIdx >= 0 And vIdx <= 31 Then
                            If m_Vtx(vIdx).cw <= 0.0001! Then
                                If w1 >= 0& Then pc = SegToPhys(m_Half1)
                            Else
                                scrZ = (CDbl(m_Vtx(vIdx).cz) / CDbl(m_Vtx(vIdx).cw)) * CDbl(m_VpScaleZ) + CDbl(m_VpTransZ)
                                If scrZ < 0# Then scrZ = 0#
                                If scrZ > 1023# Then scrZ = 1023#
                                If (scrZ * 65536#) <= CDbl(w1) Then
                                    pc = SegToPhys(m_Half1)
                                End If
                            End If
                        End If
                    End If

                Case &HB1& ' G_TRI2 (F3DEX / F3DWRUS)
                    If isWRUS Then
                        EmitTriangle (w0 And &HFF0000) \ &H50000, _
                                     (w0 And &HFF00&) \ &H500&, _
                                     (w0 And &HFF&) \ 5&
                        EmitTriangle (w1 And &HFF0000) \ &H50000, _
                                     (w1 And &HFF00&) \ &H500&, _
                                     (w1 And &HFF&) \ 5&
                    Else
                        EmitTriangle (w0 And &HFF0000) \ &H20000, _
                                     (w0 And &HFF00&) \ &H200&, _
                                     (w0 And &HFF&) \ 2&
                        EmitTriangle (w1 And &HFF0000) \ &H20000, _
                                     (w1 And &HFF00&) \ &H200&, _
                                     (w1 And &HFF&) \ 2&
                    End If

                Case &HB2& ' F3DEX G_MODIFYVTX / F3D G_RDPHALF_CONT
                    If isEX1 Then
                        FlushTriBatch
                        where = (w0 And &HFF0000) \ &H10000
                        slot = (w0 And &HFFFF&) \ 2&
                        If slot >= 0 And slot <= 31 Then
                            If where = &H10& Then
                                m_Vtx(slot).r = CSng(SRL32(w1, 24) And &HFF&) * INV_255
                                m_Vtx(slot).g = CSng((w1 And &HFF0000) \ &H10000) * INV_255
                                m_Vtx(slot).b = CSng((w1 And &HFF00&) \ &H100&) * INV_255
                                m_Vtx(slot).a = CSng(w1 And &HFF&) * INV_255
                            ElseIf where = &H14& Then
                                m_Vtx(slot).sTexel = CSng(SignExt16(SRL32(w1, 16) And &HFFFF&)) * 0.03125!
                                m_Vtx(slot).tTexel = CSng(SignExt16(w1 And &HFFFF&)) * 0.03125!
                            End If
                        End If
                    Else
                        m_Half2 = w1
                    End If

                Case &HB3& ' G_RDPHALF_2
                    m_Half2 = w1

                Case &HB4& ' G_RDPHALF_1
                    m_Half1 = w1

                Case &HB5& ' G_QUAD
                    If isWRUS Then
                        EmitTriangle (SRL32(w1, 24) And &HFF&) \ 5&, _
                                     ((w1 And &HFF0000) \ &H10000) \ 5&, _
                                     ((w1 And &HFF00&) \ &H100&) \ 5&
                        EmitTriangle (SRL32(w1, 24) And &HFF&) \ 5&, _
                                     ((w1 And &HFF00&) \ &H100&) \ 5&, _
                                     (w1 And &HFF&) \ 5&
                    ElseIf isEX1 Then
                        EmitTriangle (w1 And &HFF0000) \ &H20000, _
                                (w1 And &HFF00&) \ &H200&, _
                               (w1 And &HFF&) \ 2&
                        EmitTriangle (w1 And &HFF0000) \ &H20000, _
                               (w1 And &HFF&) \ 2&, _
                               (SRL32(w1, 24) And &HFF&) \ 2&
                    End If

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
                    FlushTriBatch
                    If m_MVPtr > 0 Then
                        m_MVPtr = m_MVPtr - 1
                        UpdateMVP
                    End If

                Case &HBF& ' G_TRI1
                    If isWRUS Then
                        EmitTriangle (w1 And &HFF0000) \ &H50000, _
                                     (w1 And &HFF00&) \ &H500&, _
                                     (w1 And &HFF&) \ 5&
                    ElseIf isEX1 Then
                        EmitTriangle (w1 And &HFF0000) \ &H20000, _
                                     (w1 And &HFF00&) \ &H200&, _
                                     (w1 And &HFF&) \ 2&
                    Else
                        EmitTriangle (w1 And &HFF0000) \ &HA0000, _
                                     (w1 And &HFF00&) \ &HA00&, _
                                     (w1 And &HFF&) \ 10&
                    End If
                Case Else: LogUnknownGbiCmd cmd, w0, w1
            End Select
        End If
    Loop

    'FlushTriBatch
    ' 2) 루프 종료 직후 (기존 FlushTriBatch 자리를 교체):
    EndVertexArrayFrame
     
    If captureDL Then
        m_LastDlStart = startAddr
        m_LastDlTotal = dumpTotal
        m_LastDlUcode = g_GfxUcode
        m_LastDlTri = g_F3D_TriCount
    End If

    If doDump Then
        If F3D_WriteDlDumpFile(savedPath, errMsg) Then
            Emu_SetStatusMessage "DL 덤프 완료: " & savedPath, 3000
            If g_DebugOpen Then frmDebug.SetStatusText "DL 덤프 저장 완료: " & savedPath
        Else
            Emu_SetStatusMessage "DL 덤프 실패: " & errMsg, 4000
            If g_DebugOpen Then frmDebug.SetStatusText "DL 덤프 실패: " & errMsg
        End If
    End If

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
    Dim v As Double
    For r = 0 To 3
        r4 = r * 4
        For c = 0 To 3
            v = CDbl(a.m(r4)) * CDbl(b.m(c)) + _
                CDbl(a.m(r4 + 1)) * CDbl(b.m(4 + c)) + _
                CDbl(a.m(r4 + 2)) * CDbl(b.m(8 + c)) + _
                CDbl(a.m(r4 + 3)) * CDbl(b.m(12 + c))
            If v > 1E+30 Then
                v = 1E+30
            ElseIf v < -1E+30 Then
                v = -1E+30
            End If
            tmp.m(r4 + c) = CSng(v)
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
    params = (w0 And &HFF&) Xor &H1&
    ApplyMatrixOp SegToPhys(w1), ((params And &H4&) <> 0), ((params And &H2&) <> 0), ((params And &H1&) <> 0)
End Sub

' =============================================================================
' MoveMem / MoveWord / SetOtherMode (F3D & F3DEX2)
' =============================================================================
Private Sub LoadViewportFromDram(ByVal addr As Long)
    m_VpScaleX = CSng(SignExt16(ReadBE16Arr(g_RDRAM, addr))) * 0.25!
    m_VpScaleY = CSng(SignExt16(ReadBE16Arr(g_RDRAM, addr + 2))) * 0.25!
    m_VpScaleZ = CSng(SignExt16(ReadBE16Arr(g_RDRAM, addr + 4)))
    m_VpTransX = CSng(SignExt16(ReadBE16Arr(g_RDRAM, addr + 8))) * 0.25!
    m_VpTransY = CSng(SignExt16(ReadBE16Arr(g_RDRAM, addr + 10))) * 0.25!
    m_VpTransZ = CSng(SignExt16(ReadBE16Arr(g_RDRAM, addr + 12)))

    m_LogicalX = 0!: m_LogicalY = 0!
    If g_VI_Width > 320 And g_VI_Width <= 640 Then
        m_LogicalW = CSng(g_VI_Width)
        m_LogicalH = CSng((g_VI_Width * 3&) \ 4&)
    Else
        m_LogicalW = 320!
        m_LogicalH = 240!
    End If
    m_GL_VpValid = False
    m_GL_StateValid = False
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
        Case 2&
            LoadN64Matrix addr, m_MVStack(m_MVPtr)
            UpdateMVP
        Case 6&
            LoadN64Matrix addr, m_ProjMtx
            UpdateMVP
        Case 8&
            LoadViewportFromDram addr
        Case 10&
            If rawOff >= 6& Then LoadLightFromDram (rawOff - 6&) \ 3&, addr
        Case 14&
            LoadN64Matrix addr, m_MVPMtx
    End Select
End Sub

Private Sub InsertMatrixWord(ByVal offset As Long, ByVal w1 As Long)
    Dim idx As Long, hi16 As Long, lo16 As Long
    Dim curF As Double, intP As Double, fracP As Double

    hi16 = SRL32(w1, 16) And &HFFFF&
    lo16 = w1 And &HFFFF&

    If offset >= 0 And offset < 32 Then
        idx = offset \ 2&
        If idx <= 14 Then
            curF = CDbl(m_MVPMtx.m(idx)): fracP = curF - Int(curF)
            m_MVPMtx.m(idx) = CSng(CDbl(SignExt16(hi16)) + fracP)
            curF = CDbl(m_MVPMtx.m(idx + 1)): fracP = curF - Int(curF)
            m_MVPMtx.m(idx + 1) = CSng(CDbl(SignExt16(lo16)) + fracP)
        End If
    ElseIf offset >= 32 And offset < 64 Then
        idx = (offset - 32&) \ 2&
        If idx <= 14 Then
            intP = Int(CDbl(m_MVPMtx.m(idx)))
            m_MVPMtx.m(idx) = CSng(intP + CDbl(hi16) / 65536#)
            intP = Int(CDbl(m_MVPMtx.m(idx + 1)))
            m_MVPMtx.m(idx + 1) = CSng(intP + CDbl(lo16) / 65536#)
        End If
    End If
End Sub

Private Sub Cmd_MoveWord_F3D(ByVal w0 As Long, ByVal w1 As Long)
    Dim idx As Long, offset As Long, n As Long
    idx = w0 And &HFF&
    offset = (w0 And &HFFFF00) \ &H100&

    Select Case idx
        Case &H0& ' G_MW_MATRIX (gSPInsertMatrix)
           FlushTriBatch
           InsertMatrixWord offset, w1
        Case &H2&
            n = ((w1 And &H7FFFFFFF) \ 32&) - 1&
            If n < 0 Then n = 0
            If n > 7 Then n = 7
            m_NumLights = n
        Case &H6&
            m_Segments((offset \ 4&) And &HF&) = w1 And &HFFFFFF
    End Select
End Sub

Private Sub Cmd_MoveWord_EX2(ByVal w0 As Long, ByVal w1 As Long)
    Dim idx As Long, offset As Long, n As Long
    idx = (w0 And &HFF0000) \ &H10000
    offset = w0 And &HFFFF&

    Select Case idx
        Case &H0&
            FlushTriBatch
            InsertMatrixWord offset, w1
        Case &H2&
            n = (w1 And &H7FFFFFFF) \ 24&
            If n < 0 Then n = 0
            If n > 7 Then n = 7
            m_NumLights = n
        Case &H6&
            m_Segments((offset \ 4&) And &HF&) = w1 And &HFFFFFF
    End Select
End Sub

Private Sub Cmd_SetOtherMode_F3D(ByVal isHigh As Boolean, ByVal w0 As Long, ByVal w1 As Long)
    Dim Shift As Long, Length As Long, mask As Long
    Shift = (w0 And &HFF00&) \ &H100&
    Length = w0 And &HFF&
    If Length >= 32 Then
        mask = -1&
    ElseIf Length <= 0 Then
        mask = 0&
    Else
        mask = SHL32(g_MaskLow(Length), Shift)
    End If

    If isHigh Then
        m_OtherModeH = (m_OtherModeH And (Not mask)) Or w1
        DecodeCombine
        InvalidateAllTiles
    Else
        m_OtherModeL = (m_OtherModeL And (Not mask)) Or w1
    End If
End Sub

Private Sub Cmd_SetOtherMode_EX2(ByVal isHigh As Boolean, ByVal w0 As Long, ByVal w1 As Long)
    Dim Shift As Long, Length As Long, mask As Long
    Length = (w0 And &HFF&) + 1&
    Shift = 32& - ((w0 And &HFF00&) \ &H100&) - Length
    If Shift < 0 Then Shift = 0
    If Length >= 32 Then
        mask = -1&
    ElseIf Length <= 0 Then
        mask = 0&
    Else
        mask = SHL32(g_MaskLow(Length), Shift)
    End If

    If isHigh Then
        m_OtherModeH = (m_OtherModeH And (Not mask)) Or (w1 And mask)
        DecodeCombine
        InvalidateAllTiles
    Else
        m_OtherModeL = (m_OtherModeL And (Not mask)) Or (w1 And mask)
    End If
End Sub

' =============================================================================
' 정점 로드·변환·조명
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

Private Sub Cmd_Vtx_WRUS(ByVal w0 As Long, ByVal w1 As Long)
    Dim n As Long, v0 As Long
    v0 = ((w0 And &HFF0000) \ &H10000) \ 5&
    n = (w0 And &HFE00&) \ &H200&
    If n <= 0 Then n = ((w0 And &HFFFF&) + 1&) \ 16&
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
        Case &H10&
            m_Vtx(slot).r = CSng(SRL32(w1, 24) And &HFF&) * INV_255
            m_Vtx(slot).g = CSng((w1 And &HFF0000) \ &H10000) * INV_255
            m_Vtx(slot).b = CSng((w1 And &HFF00&) \ &H100&) * INV_255
            m_Vtx(slot).a = CSng(w1 And &HFF&) * INV_255
        Case &H14&
            m_Vtx(slot).sTexel = CSng(SignExt16(SRL32(w1, 16) And &HFFFF&)) * 0.03125!
            m_Vtx(slot).tTexel = CSng(SignExt16(w1 And &HFFFF&)) * 0.03125!
    End Select
End Sub

Private Sub LoadVertices(ByVal v0 As Long, ByVal n As Long, ByVal addr As Long, ByVal maxSlot As Long)
    Dim i As Long, slot As Long, off As Long
    Dim vx As Single, vy As Single, vz As Single
    Dim cx As Single, cy As Single, cz As Single, cw As Single
    Dim u16 As Long, sRaw As Long, tRaw As Long
    Dim nx As Single, ny As Single, nz As Single
    Dim tnx As Single, tny As Single, tnz As Single, invLen As Single, lenSq As Single
    Dim lr As Single, lg As Single, lb As Single, dot As Single
    Dim li As Long
    Dim useLight As Boolean, useTexGen As Boolean, flipX As Boolean, flipY As Boolean
    Dim sScale As Single, tScale As Single
    Dim m00 As Single, m01 As Single, m02 As Single, m03 As Single
    Dim m10 As Single, m11 As Single, m12 As Single, m13 As Single
    Dim m20 As Single, m21 As Single, m22 As Single, m23 As Single
    Dim m30 As Single, m31 As Single, m32 As Single, m33 As Single
    Dim mv00 As Single, mv01 As Single, mv02 As Single
    Dim mv10 As Single, mv11 As Single, mv12 As Single
    Dim mv20 As Single, mv21 As Single, mv22 As Single
    Dim ambR As Single, ambG As Single, ambB As Single
    Dim tgW As Single, tgH As Single
    
    useLight = ((m_GeomMode And G_LIGHTING) <> 0)
    useTexGen = ((m_GeomMode And (G_TEXTURE_GEN Or G_TEXTURE_GEN_LINEAR)) <> 0)
    flipX = (m_VpScaleX < 0!)
    flipY = (m_VpScaleY < 0!)

    If g_GfxUcode = UCODE_F3DEX2 Then
        sScale = 0.03125!: tScale = 0.03125!
    Else
        sScale = m_TexScaleS * 0.03125!: tScale = m_TexScaleT * 0.03125!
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

        cx = vx * m00 + vy * m10 + vz * m20 + m30
        cy = vx * m01 + vy * m11 + vz * m21 + m31
        cz = vx * m02 + vy * m12 + vz * m22 + m32
        cw = vx * m03 + vy * m13 + vz * m23 + m33

        If cw > 0! Then
            If cz > cw * 0.9995! And cz <= cw * 1.02! Then cz = cw * 0.9995!
        End If

        If flipX Then m_Vtx(slot).cx = -cx Else m_Vtx(slot).cx = cx
        If flipY Then m_Vtx(slot).cy = -cy Else m_Vtx(slot).cy = cy
        m_Vtx(slot).cz = cz
        m_Vtx(slot).cw = cw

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
             
               If m_TexScaleS > 0.005! And m_TexScaleS < 0.25! Then tgW = m_TexScaleS * 1024! Else tgW = 32!
               If m_TexScaleT > 0.005! And m_TexScaleT < 0.25! Then tgH = m_TexScaleT * 1024! Else tgH = 32!
               m_Vtx(slot).sTexel = (tnx * 0.5! + 0.5!) * tgW
               m_Vtx(slot).tTexel = (-tny * 0.5! + 0.5!) * tgH
            End If
        Else
            m_Vtx(slot).r = CSng(g_RDRAM(off + 12)) * INV_255
            m_Vtx(slot).g = CSng(g_RDRAM(off + 13)) * INV_255
            m_Vtx(slot).b = CSng(g_RDRAM(off + 14)) * INV_255
        End If
    Next i
End Sub

' =============================================================================
' Color Combiner 해석 및 OpenGL 1.3 GL_COMBINE 보간
' =============================================================================
Private Function MapDualFactorSrc(ByVal cCode As Long) As Long
    Select Case cCode
        Case 3&:  MapDualFactorSrc = 1&
        Case 5&:  MapDualFactorSrc = 2&
        Case 10&: MapDualFactorSrc = 3&
        Case 12&: MapDualFactorSrc = 4&
        Case 11&: MapDualFactorSrc = 5&
        Case 8&, 9&: MapDualFactorSrc = 6&
        Case Else: MapDualFactorSrc = 0&
    End Select
End Function

Private Function MapCombSrc(ByVal code As Long) As Long
    Select Case code
        Case 3&: MapCombSrc = 1&
        Case 5&: MapCombSrc = 2&
        Case 4&: MapCombSrc = 3&
        Case 6&: MapCombSrc = 0&
        Case Else: MapCombSrc = 5&
    End Select
End Function

Private Function TryDetectTexBlend(ByVal a As Long, ByVal b As Long, ByVal c As Long, _
                                   ByVal d As Long, ByVal rgbAct As Boolean, ByVal isCyc1 As Boolean) As Boolean
    Dim isTexA As Boolean, isTexC As Boolean, isTexAlphaC As Boolean
    If Not rgbAct Then Exit Function

    If isCyc1 Then
        isTexA = (a >= 0& And a <= 2&)
        isTexC = (c >= 0& And c <= 2&)
        isTexAlphaC = (c >= 7& And c <= 9&)
    Else
        isTexA = (a = 1& Or a = 2&)
        isTexC = (c = 1& Or c = 2&)
        isTexAlphaC = (c = 8& Or c = 9&)
    End If

    If (b = d) And (b = 3& Or b = 4& Or b = 5&) Then
        If isTexA And isTexAlphaC Then
            m_CombTexMode = 2 ' GL_DECAL
            m_CombBlendSrcB = MapCombSrc(b)
            TryDetectTexBlend = True
        ElseIf isTexC Or isTexAlphaC Then
            If a = 3& Or a = 5& Or a = 6& Or a >= 8& Then
                m_CombTexMode = 3 ' GL_BLEND / GL_INTERPOLATE
                m_CombBlendSrcA = MapCombSrc(a)
                m_CombBlendSrcB = MapCombSrc(b)
                m_CombBlendAddB = False
                m_CombBlendCAlpha = Not isTexC
                TryDetectTexBlend = True
            End If
        End If
    End If
End Function

Private Sub SetTexEnvColorFromSrc(ByVal srcA As Long, ByVal srcB As Long, ByVal addB As Boolean)
    Dim ar As Single, ag As Single, ab As Single
    Dim br As Single, bg As Single, bb As Single

    Select Case srcA
        Case 1&: ar = m_PrimR: ag = m_PrimG: ab = m_PrimB
        Case 2&: ar = m_EnvR:  ag = m_EnvG:  ab = m_EnvB
        Case 5&: ar = 0!:      ag = 0!:      ab = 0!
        Case Else: ar = 1!:    ag = 1!:      ab = 1!
    End Select

    If addB Then
        Select Case srcB
            Case 1&: br = m_PrimR: bg = m_PrimG: bb = m_PrimB
            Case 2&: br = m_EnvR:  bg = m_EnvG:  bb = m_EnvB
            Case 5&: br = 0!:      bg = 0!:      bb = 0!
            Case Else: br = 1!:    bg = 1!:      bb = 1!
        End Select
        ar = ar + br: If ar > 1! Then ar = 1!
        ag = ag + bg: If ag > 1! Then ag = 1!
        ab = ab + bb: If ab > 1! Then ab = 1!
    End If

    m_TexEnvColor(0) = ar
    m_TexEnvColor(1) = ag
    m_TexEnvColor(2) = ab
    m_TexEnvColor(3) = 1!
End Sub

Private Function GetCombAlphaVal(ByVal src As Long) As Single
    Select Case src
        Case 1&: GetCombAlphaVal = m_PrimA
        Case 2&: GetCombAlphaVal = m_EnvA
        Case 5&: GetCombAlphaVal = 0!
        Case Else: GetCombAlphaVal = 1!
    End Select
End Function

Private Sub ApplyTexCombineInterp()
    SetTexEnvColorFromSrc m_CombBlendSrcA, m_CombBlendSrcB, m_CombBlendAddB
    m_TexEnvColor(3) = GetCombAlphaVal(m_CombAlphaSrcA)

    glTexEnvfv GL_TEXTURE_ENV, GL_TEXTURE_ENV_COLOR, m_TexEnvColor(0)
    glTexEnvi GL_TEXTURE_ENV, GL_TEXTURE_ENV_MODE, GL_COMBINE

    glTexEnvi GL_TEXTURE_ENV, GL_COMBINE_RGB, GL_INTERPOLATE
    glTexEnvi GL_TEXTURE_ENV, GL_SRC0_RGB, GL_CONSTANT
    glTexEnvi GL_TEXTURE_ENV, GL_OPERAND0_RGB, GL_SRC_COLOR
    glTexEnvi GL_TEXTURE_ENV, GL_SRC1_RGB, GL_PRIMARY_COLOR
    glTexEnvi GL_TEXTURE_ENV, GL_OPERAND1_RGB, GL_SRC_COLOR
    glTexEnvi GL_TEXTURE_ENV, GL_SRC2_RGB, GL_TEXTURE
    If m_CombBlendCAlpha Then
        glTexEnvi GL_TEXTURE_ENV, GL_OPERAND2_RGB, GL_SRC_ALPHA
    Else
        glTexEnvi GL_TEXTURE_ENV, GL_OPERAND2_RGB, GL_SRC_COLOR
    End If

    glTexEnvi GL_TEXTURE_ENV, GL_COMBINE_ALPHA, GL_INTERPOLATE
    glTexEnvi GL_TEXTURE_ENV, GL_SRC0_ALPHA, GL_CONSTANT
    glTexEnvi GL_TEXTURE_ENV, GL_OPERAND0_ALPHA, GL_SRC_ALPHA
    glTexEnvi GL_TEXTURE_ENV, GL_SRC1_ALPHA, GL_PRIMARY_COLOR
    glTexEnvi GL_TEXTURE_ENV, GL_OPERAND1_ALPHA, GL_SRC_ALPHA
    glTexEnvi GL_TEXTURE_ENV, GL_SRC2_ALPHA, GL_TEXTURE
    glTexEnvi GL_TEXTURE_ENV, GL_OPERAND2_ALPHA, GL_SRC_ALPHA
End Sub

Private Sub DecodeCombine()
    Dim a0 As Long, b0 As Long, c0 As Long, d0 As Long
    Dim aa0 As Long, ab0 As Long, ac0 As Long, ad0 As Long
    Dim a1 As Long, b1 As Long, c1 As Long, d1 As Long
    Dim aa1 As Long, ab1 As Long, ac1 As Long, ad1 As Long
    Dim is2Cycle As Boolean
    Dim rgbAct0 As Boolean, alpAct0 As Boolean
    Dim rgbAct1 As Boolean, alpAct1 As Boolean
    Dim c1UsesCombRGB As Boolean, c1UsesCombA As Boolean
    Dim hasTex0 As Boolean, hasTex1 As Boolean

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

    is2Cycle = ((SRL32(m_OtherModeH, 20) And 3&) = 1&)
    rgbAct0 = (Not (a0 >= 8& And b0 >= 8&)) And (a0 <> b0) And (c0 < 16&)
    alpAct0 = (aa0 <> ab0) And (ac0 <> 7&)
    rgbAct1 = is2Cycle And (Not (a1 >= 8& And b1 >= 8&)) And (a1 <> b1) And (c1 < 16&)
    alpAct1 = is2Cycle And (aa1 <> ab1) And (ac1 <> 7&)

    c1UsesCombRGB = (Not is2Cycle) Or (d1 = 0&) Or (rgbAct1 And (a1 = 0& Or b1 = 0& Or c1 = 0& Or c1 = 7&))
    c1UsesCombA = (Not is2Cycle) Or (ad1 = 0&) Or (alpAct1 And (aa1 = 0& Or ab1 = 0& Or ac1 = 0&))

    hasTex0 = False: hasTex1 = False
    m_CombUseTex = False: m_CombUseTexA = False: m_CombUseTex1Only = False: m_CombUseBothTex = False
    m_CombUseShade = False: m_CombUsePrim = False: m_CombUseEnv = False
    m_CombMulPrim = False: m_CombMulEnv = False
    m_CombUseShadeA = False: m_CombUsePrimA = False: m_CombUseEnvA = False
    m_CombAlphaInterp = False
    m_CombAlphaSrcA = 0: m_CombAlphaSrcB = 0

    If c1UsesCombRGB Then
        If d0 = 1& Or (rgbAct0 And (a0 = 1& Or b0 = 1& Or c0 = 1& Or c0 = 8&)) Then hasTex0 = True
        If d0 = 2& Or (rgbAct0 And (a0 = 2& Or b0 = 2& Or c0 = 2& Or c0 = 9&)) Then hasTex1 = True
        If d0 = 4& Or (rgbAct0 And (a0 = 4& Or b0 = 4& Or c0 = 4&)) Then m_CombUseShade = True
        If d0 = 3& Or (rgbAct0 And (a0 = 3& Or b0 = 3& Or c0 = 3&)) Then m_CombUsePrim = True
        If d0 = 5& Or (rgbAct0 And (a0 = 5& Or b0 = 5& Or c0 = 5&)) Then m_CombUseEnv = True
        If rgbAct0 And b0 >= 8& Then
            If a0 = 3& Or c0 = 3& Then m_CombMulPrim = True
            If a0 = 5& Or c0 = 5& Then m_CombMulEnv = True
        End If
    End If

    If c1UsesCombA Then
        If ad0 = 1& Or (alpAct0 And (aa0 = 1& Or ab0 = 1& Or ac0 = 1&)) Then
            hasTex0 = True: m_CombUseTexA = True
        End If
        If ad0 = 2& Or (alpAct0 And (aa0 = 2& Or ab0 = 2& Or ac0 = 2&)) Then
            hasTex1 = True: m_CombUseTexA = True
        End If
        If alpAct0 And (ab0 = ad0) And (ac0 = 1& Or ac0 = 2&) Then
            If aa0 = 4& Then m_CombUseShadeA = True
            If aa0 = 3& Then m_CombUsePrimA = True
            If aa0 = 5& Then m_CombUseEnvA = True
            m_CombAlphaInterp = True
            m_CombAlphaSrcA = MapCombSrc(aa0)
            m_CombAlphaSrcB = MapCombSrc(ab0)
        Else
            If ad0 = 4& Or (alpAct0 And ab0 = 7& And (aa0 = 4& Or ac0 = 4&)) Then m_CombUseShadeA = True
            If ad0 = 3& Or (alpAct0 And ab0 = 7& And (aa0 = 3& Or ac0 = 3&)) Then m_CombUsePrimA = True
            If ad0 = 5& Or (alpAct0 And ab0 = 7& And (aa0 = 5& Or ac0 = 5&)) Then m_CombUseEnvA = True
        End If
    End If

    If is2Cycle Then
        If d1 = 1& Or (rgbAct1 And (a1 = 1& Or b1 = 1& Or c1 = 1& Or c1 = 8&)) Then hasTex0 = True
        If d1 = 2& Or (rgbAct1 And (a1 = 2& Or b1 = 2& Or c1 = 2& Or c1 = 9&)) Then hasTex1 = True
        If d1 = 4& Or (rgbAct1 And (a1 = 4& Or b1 = 4& Or c1 = 4&)) Then m_CombUseShade = True
        If d1 = 3& Or (rgbAct1 And (a1 = 3& Or b1 = 3& Or c1 = 3&)) Then m_CombUsePrim = True
        If d1 = 5& Or (rgbAct1 And (a1 = 5& Or b1 = 5& Or c1 = 5&)) Then m_CombUseEnv = True
        If rgbAct1 And b1 >= 8& Then
            If a1 = 3& Or c1 = 3& Then m_CombMulPrim = True
            If a1 = 5& Or c1 = 5& Then m_CombMulEnv = True
        End If

        If ad1 = 1& Or (alpAct1 And (aa1 = 1& Or ab1 = 1& Or ac1 = 1&)) Then
            hasTex0 = True: m_CombUseTexA = True
        End If
        If ad1 = 2& Or (alpAct1 And (aa1 = 2& Or ab1 = 2& Or ac1 = 2&)) Then
            hasTex1 = True: m_CombUseTexA = True
        End If
        If alpAct1 And (ab1 = ad1) And (ac1 = 1& Or ac1 = 2&) Then
            If aa1 = 4& Then m_CombUseShadeA = True
            If aa1 = 3& Then m_CombUsePrimA = True
            If aa1 = 5& Then m_CombUseEnvA = True
            m_CombAlphaInterp = True
            m_CombAlphaSrcA = MapCombSrc(aa1)
            m_CombAlphaSrcB = MapCombSrc(ab1)
        Else
            If ad1 = 4& Or (alpAct1 And ab1 = 7& And (aa1 = 4& Or ac1 = 4&)) Then m_CombUseShadeA = True
            If ad1 = 3& Or (alpAct1 And ab1 = 7& And (aa1 = 3& Or ac1 = 3&)) Then m_CombUsePrimA = True
            If ad1 = 5& Or (alpAct1 And ab1 = 7& And (aa1 = 5& Or ac1 = 5&)) Then m_CombUseEnvA = True
        End If
    End If

    m_CombUseTex = hasTex0 Or hasTex1
    m_CombUseTex1Only = hasTex1 And (Not hasTex0)
    m_CombUseBothTex = hasTex0 And hasTex1

    m_CombDualMode = 0
    m_CombDualFactorSrc = 0
    If m_CombUseBothTex Then
        If (b0 = 2& And d0 = 2&) Then
            m_CombDualMode = 1: m_CombDualFactorSrc = MapDualFactorSrc(c0)
        ElseIf (is2Cycle And b1 = 2& And d1 = 2&) Then
            m_CombDualMode = 1: m_CombDualFactorSrc = MapDualFactorSrc(c1)
        ElseIf (b0 = 1& And d0 = 1&) Then
            m_CombDualMode = 3: m_CombDualFactorSrc = MapDualFactorSrc(c0)
        ElseIf (is2Cycle And b1 = 1& And d1 = 1&) Then
            m_CombDualMode = 3: m_CombDualFactorSrc = MapDualFactorSrc(c1)
        ElseIf (d0 = 2& And b0 >= 8&) Or (is2Cycle And d1 = 2& And b1 >= 8&) Then
            m_CombDualMode = 4
        Else
            m_CombDualMode = 2
        End If
    End If

    m_CombTexMode = 0
    m_CombBlendSrcA = 0
    m_CombBlendSrcB = 0
    m_CombBlendAddB = False
    m_CombBlendCAlpha = False

    If m_CombUseTex And (Not m_CombUseBothTex) Then
        If is2Cycle And TryDetectTexBlend(a1, b1, c1, d1, rgbAct1, True) Then
        ElseIf c1UsesCombRGB And TryDetectTexBlend(a0, b0, c0, d0, rgbAct0, False) Then
        ElseIf is2Cycle And rgbAct1 And b1 = 0& And d1 = 0& And (a1 = 3& Or a1 = 5&) Then
            If a1 = 5& Then m_CombMulEnv = True
            If a1 = 3& Then m_CombMulPrim = True
        ElseIf m_CombUseShade Then
            If (d0 = 4&) Or (is2Cycle And d1 = 4&) Or _
               (d0 = 1& And b0 < 8&) Or (is2Cycle And d1 = 1& And b1 < 8&) Then
                m_CombTexMode = 1
            End If
        End If
    End If
End Sub

Private Sub ApplyRenderStates(ByVal is2D As Boolean)
    Dim zCmp As Boolean, zUpd As Boolean, zDecal As Boolean
    Dim cullFront As Boolean, cullBack As Boolean
    Dim forceBlend As Boolean, alphaCutout As Boolean
    Dim is2Cycle As Boolean, blM As Long, blB As Long
    Dim usesMemBlend As Boolean
    Dim curFlipX As Boolean, curFlipY As Boolean

    curFlipX = (m_VpScaleX < 0!)
    curFlipY = (m_VpScaleY < 0!)
    If m_GL_StateValid And (is2D = m_GL_LastIs2D) And (m_GeomMode = m_GL_LastGeom) And _
       (m_OtherModeL = m_GL_LastOtherL) And (m_OtherModeH = m_GL_LastOtherH) And _
       (m_CombUseTexA = m_GL_LastUseTexA) And (curFlipX = m_GL_LastFlipX) And (curFlipY = m_GL_LastFlipY) Then
        Exit Sub
    End If

    m_GL_StateValid = True
    m_GL_LastIs2D = is2D: m_GL_LastGeom = m_GeomMode
    m_GL_LastOtherL = m_OtherModeL: m_GL_LastOtherH = m_OtherModeH
    m_GL_LastUseTexA = m_CombUseTexA: m_GL_LastFlipX = curFlipX: m_GL_LastFlipY = curFlipY

    is2Cycle = ((SRL32(m_OtherModeH, 20) And 3&) = 1&)
    If is2Cycle Then
        blM = SRL32(m_OtherModeL, 20) And 3&
        blB = SRL32(m_OtherModeL, 16) And 3&
    Else
        blM = SRL32(m_OtherModeL, 22) And 3&
        blB = SRL32(m_OtherModeL, 18) And 3&
    End If

    If is2D Then
        glDisable GL_DEPTH_TEST
        glDepthMask 0
        glDisable GL_POLYGON_OFFSET_FILL
        glDisable GL_CULL_FACE
        glFrontFace GL_CCW
    Else
        zCmp = (((m_GeomMode And G_ZBUFFER) <> 0) Or ((m_OtherModeL And &H4&) <> 0)) And ((m_OtherModeL And &H10&) <> 0)
        zUpd = ((m_OtherModeL And &H20&) <> 0)
        zDecal = ((m_OtherModeL And &HC00&) = &HC00&)

        If zCmp Then
            glEnable GL_DEPTH_TEST
            glDepthFunc GL_LEQUAL
        ElseIf zUpd Then
            glEnable GL_DEPTH_TEST
            glDepthFunc GL_ALWAYS
        Else
            glDisable GL_DEPTH_TEST
        End If
        If zUpd Then glDepthMask 1 Else glDepthMask 0

        If zDecal And zCmp Then
            glEnable GL_POLYGON_OFFSET_FILL
            glPolygonOffset -1!, -1!
        Else
            glDisable GL_POLYGON_OFFSET_FILL
        End If

        ' 백미러 이중 와인딩 반전 방지: GL_CCW 고정
        glFrontFace GL_CCW

        If g_GfxUcode = UCODE_F3DEX2 Then
            cullFront = ((m_GeomMode And G_CULL_FRONT_EX2) <> 0)
            cullBack = ((m_GeomMode And G_CULL_BACK_EX2) <> 0)
        Else
            cullFront = ((m_GeomMode And G_CULL_FRONT_F3D) <> 0)
            cullBack = ((m_GeomMode And G_CULL_BACK_F3D) <> 0)
        End If

        If cullBack And cullFront Then
            glEnable GL_CULL_FACE
            glCullFace GL_FRONT_AND_BACK
        ElseIf cullBack Then
            glEnable GL_CULL_FACE
            glCullFace GL_BACK
        ElseIf cullFront Then
            glEnable GL_CULL_FACE
            glCullFace GL_FRONT
        Else
            glDisable GL_CULL_FACE
        End If
    End If

    usesMemBlend = ((m_OtherModeL And &H4000&) <> 0) And (blM = 1& Or blM = 3&)
    alphaCutout = ((m_OtherModeL And &H3&) = 1&) Or _
                  (((m_OtherModeL And &H1000&) <> 0) And (Not usesMemBlend) And m_CombUseTexA)
    forceBlend = usesMemBlend Or is2D

    If alphaCutout Then
        glEnable GL_ALPHA_TEST
        If forceBlend Then glAlphaFunc GL_GREATER, 0.1! Else glAlphaFunc GL_GREATER, 0.45!
    Else
        glDisable GL_ALPHA_TEST
    End If

    If forceBlend Then
        glEnable GL_BLEND
        If (Not is2D) And usesMemBlend And blM = 1& And blB = 2& Then
            glBlendFunc GL_SRC_ALPHA, GL_ONE
        Else
            glBlendFunc GL_SRC_ALPHA, GL_ONE_MINUS_SRC_ALPHA
        End If
    Else
        glDisable GL_BLEND
    End If
End Sub

Private Sub EmitDualTexTriangle(ByVal i0 As Long, ByVal i1 As Long, ByVal i2 As Long)
    Dim idx(0 To 2) As Long
    Dim t0 As Long, t1 As Long, baseTile As Long, overTile As Long
    Dim k As Long, slot As Long
    Dim uls As Single, ult As Single, invW As Single, invH As Single
    Dim shS As Single, shT As Single, u As Single, v As Single
    Dim blendFac As Single, useVtxAlpha As Boolean, skipPass2 As Boolean
    Dim mulR As Single, mulG As Single, mulB As Single
    Dim cr As Single, cg As Single, cb As Single, ca As Single
    Dim usePrimZ As Boolean

    FlushTriBatch
    Apply3DViewport
    ApplyRenderStates False

    idx(0) = i0: idx(1) = i1: idx(2) = i2
    t0 = m_TexTile
    t1 = (m_TexTile + 1&) And 7&

    If m_CombDualMode = 1 Or m_CombDualMode = 4 Then
        baseTile = t1: overTile = t0
    Else
        baseTile = t0: overTile = t1
    End If

    mulR = 1!: mulG = 1!: mulB = 1!
    If m_CombMulPrim Then
        mulR = mulR * m_PrimR: mulG = mulG * m_PrimG: mulB = mulB * m_PrimB
    End If
    If m_CombMulEnv Then
        mulR = mulR * m_EnvR: mulG = mulG * m_EnvG: mulB = mulB * m_EnvB
    End If

    blendFac = 1!
    useVtxAlpha = False
    skipPass2 = False
    If m_CombDualMode = 1 Or m_CombDualMode = 3 Then
        Select Case m_CombDualFactorSrc
            Case 1&: blendFac = (m_PrimR + m_PrimG + m_PrimB) * 0.333333!
            Case 2&: blendFac = (m_EnvR + m_EnvG + m_EnvB) * 0.333333!
            Case 3&: blendFac = m_PrimA
            Case 4&: blendFac = m_EnvA
            Case 5&: useVtxAlpha = True
            Case Else: blendFac = 1!
        End Select
        If (Not useVtxAlpha) And blendFac <= 0.004! Then skipPass2 = True
    End If

    usePrimZ = ((m_OtherModeL And &H4&) <> 0)

    ' --- Pass 1 ---
    BindTileTexture baseTile
    glEnable GL_TEXTURE_2D
    glTexEnvi GL_TEXTURE_ENV, GL_TEXTURE_ENV_MODE, GL_MODULATE

    uls = CSng(m_Tiles(baseTile).uls) * 0.25!
    ult = CSng(m_Tiles(baseTile).ult) * 0.25!
    If g_GfxUcode = UCODE_F3DEX2 Then
        shS = GetShiftScale(m_Tiles(baseTile).shiftS) * m_TexScaleS
        shT = GetShiftScale(m_Tiles(baseTile).shiftT) * m_TexScaleT
    Else
        shS = GetShiftScale(m_Tiles(baseTile).shiftS)
        shT = GetShiftScale(m_Tiles(baseTile).shiftT)
    End If
    If m_ActiveTexW > 0 Then invW = 1! / CSng(m_ActiveTexW) Else invW = 0!
    If m_ActiveTexH > 0 Then invH = 1! / CSng(m_ActiveTexH) Else invH = 0!

    glBegin GL_TRIANGLES
    For k = 0 To 2
        slot = idx(k)
        If m_CombUseShade Then
            glColor4f m_Vtx(slot).r * mulR, m_Vtx(slot).g * mulG, m_Vtx(slot).b * mulB, 1!
        Else
            glColor4f mulR, mulG, mulB, 1!
        End If
        u = (m_Vtx(slot).sTexel * shS - uls + 0.5!) * invW
        v = (m_Vtx(slot).tTexel * shT - ult + 0.5!) * invH
        glTexCoord2f u, v
        If usePrimZ Then
            glVertex4f m_Vtx(slot).cx, m_Vtx(slot).cy, m_PrimDepthZ * m_Vtx(slot).cw, m_Vtx(slot).cw
        Else
            glVertex4f m_Vtx(slot).cx, m_Vtx(slot).cy, m_Vtx(slot).cz, m_Vtx(slot).cw
        End If
    Next k
    glEnd

    ' --- Pass 2 ---
    If Not skipPass2 Then
        BindTileTexture overTile
        glDepthMask 0
        glDepthFunc GL_LEQUAL
        glEnable GL_BLEND
        If m_CombDualMode = 2 Then
            glBlendFunc GL_DST_COLOR, GL_ZERO
        ElseIf m_CombDualMode = 4 Then
            glBlendFunc GL_SRC_ALPHA, GL_ONE
        Else
            glBlendFunc GL_SRC_ALPHA, GL_ONE_MINUS_SRC_ALPHA
        End If

        uls = CSng(m_Tiles(overTile).uls) * 0.25!
        ult = CSng(m_Tiles(overTile).ult) * 0.25!
        If g_GfxUcode = UCODE_F3DEX2 Then
            shS = GetShiftScale(m_Tiles(overTile).shiftS) * m_TexScaleS
            shT = GetShiftScale(m_Tiles(overTile).shiftT) * m_TexScaleT
        Else
            shS = GetShiftScale(m_Tiles(overTile).shiftS)
            shT = GetShiftScale(m_Tiles(overTile).shiftT)
        End If
        If m_ActiveTexW > 0 Then invW = 1! / CSng(m_ActiveTexW) Else invW = 0!
        If m_ActiveTexH > 0 Then invH = 1! / CSng(m_ActiveTexH) Else invH = 0!

        glBegin GL_TRIANGLES
        For k = 0 To 2
            slot = idx(k)
            If m_CombUseShade Then
                cr = m_Vtx(slot).r * mulR: cg = m_Vtx(slot).g * mulG: cb = m_Vtx(slot).b * mulB
            Else
                cr = mulR: cg = mulG: cb = mulB
            End If
            If useVtxAlpha Then ca = m_Vtx(slot).a Else ca = blendFac
            glColor4f cr, cg, cb, ca

            u = (m_Vtx(slot).sTexel * shS - uls + 0.5!) * invW
            v = (m_Vtx(slot).tTexel * shT - ult + 0.5!) * invH
            glTexCoord2f u, v
            If usePrimZ Then
                glVertex4f m_Vtx(slot).cx, m_Vtx(slot).cy, m_PrimDepthZ * m_Vtx(slot).cw, m_Vtx(slot).cw
            Else
                glVertex4f m_Vtx(slot).cx, m_Vtx(slot).cy, m_Vtx(slot).cz, m_Vtx(slot).cw
            End If
        Next k
        glEnd

        glBlendFunc GL_SRC_ALPHA, GL_ONE_MINUS_SRC_ALPHA
        If (m_OtherModeL And &H20&) <> 0 Then glDepthMask 1
    End If

    g_F3D_TriCount = g_F3D_TriCount + 1
End Sub

Private Function NextPow2(ByVal v As Long) As Long
    Dim p As Long
    p = 1&
    Do While p < v And p < 512&
        p = p * 2&
    Loop
    NextPow2 = p
End Function

' =============================================================================
' 2D 명령: Scissor / FillRect / TexRect
' =============================================================================
Private Sub Cmd_SetScissor(ByVal w0 As Long, ByVal w1 As Long)
    Dim ulx As Single, uly As Single, lrx As Single, lry As Single
    Dim sx As Long, sy As Long, sw As Long, sh As Long

    ulx = CSng((w0 And &HFFF000) \ &H1000&) * 0.25! - m_LogicalX
    uly = CSng(w0 And &HFFF&) * 0.25! - m_LogicalY
    lrx = CSng((w1 And &HFFF000) \ &H1000&) * 0.25! - m_LogicalX
    lry = CSng(w1 And &HFFF&) * 0.25! - m_LogicalY

    sx = CLng(ulx * CSng(g_WinWidth) / m_LogicalW)
    sw = CLng((lrx - ulx) * CSng(g_WinWidth) / m_LogicalW)
    sh = CLng((lry - uly) * CSng(g_WinHeight) / m_LogicalH)
    sy = g_WinHeight - CLng(lry * CSng(g_WinHeight) / m_LogicalH)

    If sw > 0 And sh > 0 Then
        m_ScissorActive = True
        m_ScissorX = sx: m_ScissorY = sy: m_ScissorW = sw: m_ScissorH = sh
        glEnable GL_SCISSOR_TEST
        glScissor sx, sy, sw, sh
    End If
End Sub

Private Sub Cmd_FillRect(ByVal w0 As Long, ByVal w1 As Long)
    Dim xl As Single, yl As Single, xh As Single, yh As Single
    Dim cycleType As Long
    Dim r As Single, g As Single, b As Single, a As Single
    Dim c16 As Long
    Dim blP As Long, blA As Long, blM As Long, blB As Long
    Dim zx As Long, zy As Long, zw As Long, zh As Long

    xl = CSng((w0 And &HFFF000) \ &H1000&) * 0.25!
    yl = CSng(w0 And &HFFF&) * 0.25!
    xh = CSng((w1 And &HFFF000) \ &H1000&) * 0.25!
    yh = CSng(w1 And &HFFF&) * 0.25!

    If (m_ColorImgAddr = m_DepthImgAddr And m_DepthImgAddr <> 0) Or (m_FillColor = &HFFFCFFFC) Then
        zx = CLng((xh - m_LogicalX) * CSng(g_WinWidth) / m_LogicalW)
        zw = CLng((xl - xh + 1!) * CSng(g_WinWidth) / m_LogicalW)
        zh = CLng((yl - yh + 1!) * CSng(g_WinHeight) / m_LogicalH)
        zy = g_WinHeight - CLng((yl + 1! - m_LogicalY) * CSng(g_WinHeight) / m_LogicalH)
        If zw > 0 And zh > 0 Then
            glEnable GL_SCISSOR_TEST
            glScissor zx, zy, zw, zh
            glDepthMask 1
            glClear GL_DEPTH_BUFFER_BIT
            If m_ScissorActive Then
                glScissor m_ScissorX, m_ScissorY, m_ScissorW, m_ScissorH
            Else
                glDisable GL_SCISSOR_TEST
            End If
        End If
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
        If xh <= (m_LogicalX + 2!) And yh <= (m_LogicalY + 2!) And _
           xl >= (m_LogicalX + m_LogicalW - 4!) And yl >= (m_LogicalY + m_LogicalH - 4!) Then
            glClearColor r, g, b, 1!
            glClear GL_COLOR_BUFFER_BIT
            Exit Sub
        End If
    Else
        If (m_OtherModeL And &H4000&) <> 0 Then
            If cycleType = 1 Then
                blP = SRL32(m_OtherModeL, 28) And 3&
                blA = SRL32(m_OtherModeL, 24) And 3&
                blM = SRL32(m_OtherModeL, 20) And 3&
                blB = SRL32(m_OtherModeL, 16) And 3&
            Else
                blP = SRL32(m_OtherModeL, 30) And 3&
                blA = SRL32(m_OtherModeL, 26) And 3&
                blM = SRL32(m_OtherModeL, 22) And 3&
                blB = SRL32(m_OtherModeL, 18) And 3&
            End If
            If (blP = 1& And blM = 1&) Or (blA = 3& And blM = 1& And blB = 0&) Then Exit Sub
        End If

        If m_CombUsePrim Then
            r = m_PrimR: g = m_PrimG: b = m_PrimB: a = m_PrimA
        ElseIf m_CombUseEnv Then
            r = m_EnvR: g = m_EnvG: b = m_EnvB: a = m_EnvA
        Else
            r = 0!: g = 0!: b = 0!: a = 1!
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
    glOrtho CDbl(m_LogicalX), CDbl(m_LogicalX + m_LogicalW), CDbl(m_LogicalY + m_LogicalH), CDbl(m_LogicalY), -1#, 1#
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

    m_GL_StateValid = False: m_GL_VpValid = False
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

    r = 1!: g = 1!: b = 1!: a = 1!
    If cycleType = 2 Then
        glTexEnvi GL_TEXTURE_ENV, GL_TEXTURE_ENV_MODE, GL_MODULATE
    Else
        If m_CombTexMode = 3 Then
            If m_CombAlphaInterp Then
                ApplyTexCombineInterp
                a = GetCombAlphaVal(m_CombAlphaSrcB)
            Else
                SetTexEnvColorFromSrc m_CombBlendSrcA, m_CombBlendSrcB, m_CombBlendAddB
                glTexEnvi GL_TEXTURE_ENV, GL_TEXTURE_ENV_MODE, GL_BLEND
                glTexEnvfv GL_TEXTURE_ENV, GL_TEXTURE_ENV_COLOR, m_TexEnvColor(0)
                If m_CombUseEnvA Then
                    a = m_EnvA
                ElseIf m_CombUsePrimA Then
                    a = m_PrimA
                End If
            End If
            Select Case m_CombBlendSrcB
                Case 1&: r = m_PrimR: g = m_PrimG: b = m_PrimB
                Case 2&: r = m_EnvR:  g = m_EnvG:  b = m_EnvB
                Case 5&: r = 0!:      g = 0!:      b = 0!
            End Select
        Else
            glTexEnvi GL_TEXTURE_ENV, GL_TEXTURE_ENV_MODE, GL_MODULATE
            If m_CombUsePrim Then
                r = m_PrimR: g = m_PrimG: b = m_PrimB
            ElseIf m_CombUseEnv Then
                r = m_EnvR: g = m_EnvG: b = m_EnvB
            End If
            If m_CombUseEnvA Then
                a = m_EnvA
            ElseIf m_CombUsePrimA Then
                a = m_PrimA
            End If
        End If
    End If

    glMatrixMode GL_PROJECTION
    glLoadIdentity
    glOrtho CDbl(m_LogicalX), CDbl(m_LogicalX + m_LogicalW), CDbl(m_LogicalY + m_LogicalH), CDbl(m_LogicalY), -1#, 1#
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

    m_GL_StateValid = False: m_GL_VpValid = False
End Sub

' =============================================================================
' TMEM 로딩 (젤다 OoT RGBA32 2뱅크 TMEM 분리 저장 포함)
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
    m_TileCached(t) = False
End Sub

Private Sub Cmd_SetTileSize(ByVal w0 As Long, ByVal w1 As Long)
    Dim t As Long
    t = SRL32(w1, 24) And 7&
    m_Tiles(t).uls = (w0 And &HFFF000) \ &H1000&
    m_Tiles(t).ult = w0 And &HFFF&
    m_Tiles(t).lrs = (w1 And &HFFF000) \ &H1000&
    m_Tiles(t).lrt = w1 And &HFFF&
    m_TileDirty = True
    m_TileCached(t) = False
End Sub

Private Sub Cmd_LoadBlock(ByVal w0 As Long, ByVal w1 As Long)
    Dim t As Long, uls As Long, ult As Long, lrs As Long, texels As Long
    Dim startPx As Long, startOff As Long, byteLen As Long
    Dim tmemOff As Long, srcAddr As Long
    Dim dxtVal As Long, wIdx As Long, wEnd1 As Long
    Dim p As Long, sOff As Long, dLow As Long, dHi As Long, tmemLow As Long

    t = SRL32(w1, 24) And 7&
    uls = ((w0 And &HFFF000) \ &H1000&) \ 4&
    ult = (w0 And &HFFF&) \ 4&
    lrs = (w1 And &HFFF000) \ &H1000&
    If lrs >= uls Then texels = lrs - uls + 1& Else texels = lrs + 1&

    startPx = ult * m_TImgWidth + uls
    dxtVal = w1 And &HFFF&

    ' RGBA32(siz=3): 하위 2KB(0x000..0x7FF)=R,G / 상위 2KB(0x800..0xFFF)=B,A 2뱅크 분리 저장
    'If m_Tiles(t).siz = 3& Or m_TImgSiz = 3& Then
    ' 기존: If m_Tiles(t).siz = 3& Or m_TImgSiz = 3& Then
    If m_Tiles(t).siz = 3& Then
        srcAddr = m_TImgAddr + startPx * 4&
        If srcAddr < 0& Or srcAddr >= RDRAM_ALLOC_SIZE Or texels <= 0& Then Exit Sub
        If texels > 1024& Then texels = 1024&
        If srcAddr + texels * 4& > RDRAM_ALLOC_SIZE Then
            texels = (RDRAM_ALLOC_SIZE - srcAddr) \ 4&
        End If
        If texels <= 0& Then Exit Sub

        tmemLow = (m_Tiles(t).tmem * 8&) And &H7FF&
        For p = 0 To texels - 1&
            sOff = srcAddr + p * 4&
            dLow = (tmemLow + p * 2&) And &H7FF&
            dHi = dLow Or &H800&
            m_TMEM(dLow) = g_RDRAM(sOff)
            m_TMEM(dLow + 1&) = g_RDRAM(sOff + 1&)
            m_TMEM(dHi) = g_RDRAM(sOff + 2&)
            m_TMEM(dHi + 1&) = g_RDRAM(sOff + 3&)
            m_TmemDxt(dLow \ 8&) = dxtVal
            m_TmemDxt(dHi \ 8&) = dxtVal
        Next p
        InvalidateAllTiles
        Exit Sub
    End If

    Select Case m_Tiles(t).siz
        Case 0: byteLen = (texels + 1&) \ 2&: startOff = startPx \ 2&
        Case 1: byteLen = texels:             startOff = startPx
        Case Else: byteLen = texels * 2&:     startOff = startPx * 2&
    End Select

    tmemOff = (m_Tiles(t).tmem * 8&) And &HFFF&
    srcAddr = m_TImgAddr + startOff
    If tmemOff + byteLen > 4096& Then byteLen = 4096& - tmemOff
    If srcAddr < 0& Or srcAddr >= RDRAM_ALLOC_SIZE Or byteLen <= 0& Then Exit Sub
    If srcAddr + byteLen > RDRAM_ALLOC_SIZE Then byteLen = RDRAM_ALLOC_SIZE - srcAddr

    CopyMemory m_TMEM(tmemOff), g_RDRAM(srcAddr), byteLen

    wEnd1 = (tmemOff + byteLen - 1&) \ 8&
    If wEnd1 > 511& Then wEnd1 = 511&
    For wIdx = (tmemOff \ 8&) To wEnd1
        m_TmemDxt(wIdx) = dxtVal
    Next wIdx
    InvalidateAllTiles
End Sub

Private Sub Cmd_LoadTile(ByVal w0 As Long, ByVal w1 As Long)
    Dim t As Long, uls As Long, ult As Long, lrs As Long, lrt As Long
    Dim w As Long, h As Long, row As Long, col As Long
    Dim srcStride As Long, dstStride As Long, copyBytes As Long, cLen As Long
    Dim srcOff As Long, dstOff As Long, bppNum As Long
    Dim wIdx As Long, wEnd1 As Long
    Dim tmemLowBase As Long, dstRowLow As Long, sOff As Long, dLow As Long, dHi As Long

    t = SRL32(w1, 24) And 7&
    uls = ((w0 And &HFFF000) \ &H1000&) \ 4&
    ult = (w0 And &HFFF&) \ 4&
    lrs = ((w1 And &HFFF000) \ &H1000&) \ 4&
    lrt = (w1 And &HFFF&) \ 4&
    If lrs < uls Or lrt < ult Then Exit Sub

    w = lrs - uls + 1&
    h = lrt - ult + 1&

    ' RGBA32(siz=3): 2뱅크 TMEM 분리 로드 (젤다 OoT 타이틀 160x160 로고 및 HUD 대응)
    'If m_TImgSiz = 3& Or m_Tiles(t).siz = 3& Then
    ' 기존: If m_TImgSiz = 3& Or m_Tiles(t).siz = 3& Then
    If m_Tiles(t).siz = 3& And m_TImgSiz = 3& Then
        srcStride = m_TImgWidth * 4&
        dstStride = m_Tiles(t).line * 8& ' 각 2KB 뱅크당 행 바이트 수
        If dstStride <= 0& Then dstStride = w * 2&
        tmemLowBase = (m_Tiles(t).tmem * 8&) And &H7FF&

        For row = 0 To h - 1&
            srcOff = m_TImgAddr + (ult + row) * srcStride + uls * 4&
            dstRowLow = (tmemLowBase + row * dstStride) And &H7FF&
            If srcOff >= 0& And srcOff < RDRAM_ALLOC_SIZE Then
                For col = 0 To w - 1&
                    sOff = srcOff + col * 4&
                    If sOff + 3& >= RDRAM_ALLOC_SIZE Then Exit For
                    dLow = (dstRowLow + col * 2&) And &H7FF&
                    dHi = dLow Or &H800&
                    m_TMEM(dLow) = g_RDRAM(sOff)
                    m_TMEM(dLow + 1&) = g_RDRAM(sOff + 1&)
                    m_TMEM(dHi) = g_RDRAM(sOff + 2&)
                    m_TMEM(dHi + 1&) = g_RDRAM(sOff + 3&)
                    m_TmemDxt(dLow \ 8&) = -1&
                    m_TmemDxt(dHi \ 8&) = -1&
                Next col
            End If
        Next row
        InvalidateAllTiles
        Exit Sub
    End If

    Select Case m_TImgSiz
        Case 0: bppNum = 1&
        Case 1: bppNum = 2&
        Case Else: bppNum = 4&
    End Select

    srcStride = (m_TImgWidth * bppNum) \ 2&
    copyBytes = (w * bppNum + 1&) \ 2&
    dstStride = m_Tiles(t).line * 8&
    If dstStride <= 0& Then dstStride = copyBytes

    For row = 0 To h - 1&
        srcOff = m_TImgAddr + (ult + row) * srcStride + ((uls * bppNum) \ 2&)
        dstOff = ((m_Tiles(t).tmem * 8&) + row * dstStride) And &HFFF&
        If srcOff >= 0& And srcOff < RDRAM_ALLOC_SIZE And dstOff < 4096& Then
            cLen = copyBytes
            If srcOff + cLen > RDRAM_ALLOC_SIZE Then cLen = RDRAM_ALLOC_SIZE - srcOff
            If dstOff + cLen > 4096& Then cLen = 4096& - dstOff
            If cLen > 0& Then
                CopyMemory m_TMEM(dstOff), g_RDRAM(srcOff), cLen
                wEnd1 = (dstOff + cLen - 1&) \ 8&
                If wEnd1 > 511& Then wEnd1 = 511&
                For wIdx = (dstOff \ 8&) To wEnd1
                    m_TmemDxt(wIdx) = -1&
                Next wIdx
            End If
        End If
    Next row
    InvalidateAllTiles
End Sub

Private Sub Cmd_LoadTLUT(ByVal w0 As Long, ByVal w1 As Long)
    Dim t As Long, palStart As Long, dstIdx As Long
    Dim uls As Long, lrs As Long, count As Long
    Dim i As Long, srcOff As Long, p16 As Long
    Dim lutType As Long, c5 As Long

    t = SRL32(w1, 24) And 7&
    uls = ((w0 And &HFFF000) \ &H1000&) \ 4&
    lrs = ((w1 And &HFFF000) \ &H1000&) \ 4&
    If lrs >= uls Then count = lrs - uls + 1& Else count = lrs + 1&
    If count > 256& Then count = 256&

    If m_Tiles(t).tmem >= &H100& Then
        palStart = (m_Tiles(t).tmem - &H100&) And &HFF&
    Else
        palStart = 0&
    End If

    lutType = SRL32(m_OtherModeH, 14) And 3&

    For i = 0 To count - 1&
        srcOff = m_TImgAddr + (uls + i) * 2&
        If srcOff >= 0& And srcOff + 1& < RDRAM_ALLOC_SIZE Then
            dstIdx = (palStart + i) And &HFF&
            p16 = (CLng(g_RDRAM(srcOff)) * 256&) Or CLng(g_RDRAM(srcOff + 1&))
            If lutType = 3& Then ' IA16 TLUT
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
    InvalidateAllTiles
End Sub

' =============================================================================
' OpenGL 텍스처 캐시 조회 / 전체 TMEM+팔레트 이중 32비트 해싱 / RGBA8888 디코딩
' =============================================================================
Private Sub HashMixLong(ByRef h1 As Long, ByRef h2 As Long, ByVal v As Long)
    Dim b As Long
    b = v And &HFF&
    If h1 < 0 Then h1 = (((h1 And &H7FFFFFFF) \ 256&) Or &H800000) Xor m_HashCrc((h1 Xor b) And &HFF&) _
    Else h1 = (h1 \ 256&) Xor m_HashCrc((h1 Xor b) And &HFF&)
    h2 = ((h2 And &H3FFFFFF) * 31&) Xor (v And &HFFFF&)

    b = (v And &HFF00&) \ 256&
    If h1 < 0 Then h1 = (((h1 And &H7FFFFFFF) \ 256&) Or &H800000) Xor m_HashCrc((h1 Xor b) And &HFF&) _
    Else h1 = (h1 \ 256&) Xor m_HashCrc((h1 Xor b) And &HFF&)
End Sub

Private Sub ComputeTileHash(ByVal tileIdx As Long, ByVal tmemBase As Long, _
                            ByVal rowStride As Long, ByVal rawW As Long, ByVal rawH As Long, _
                            ByVal tileW As Long, ByVal tileH As Long, ByVal lutMode As Long, _
                            ByRef outH1 As Long, ByRef outH2 As Long)
    Dim h1 As Long, h2 As Long
    Dim hashH As Long, totalBytes As Long, i As Long
    Dim b As Long, effFmt As Long, pBase As Long, pCnt As Long, p As Long, idx As Long
    Dim lowOff As Long

    InitHashTable
    h1 = -1&
    h2 = &H13579BD

    HashMixLong h1, h2, m_Tiles(tileIdx).fmt
    HashMixLong h1, h2, m_Tiles(tileIdx).siz
    HashMixLong h1, h2, m_Tiles(tileIdx).palette
    HashMixLong h1, h2, rawW
    HashMixLong h1, h2, rawH
    HashMixLong h1, h2, tileW
    HashMixLong h1, h2, tileH
    HashMixLong h1, h2, m_Tiles(tileIdx).maskS
    HashMixLong h1, h2, m_Tiles(tileIdx).maskT
    HashMixLong h1, h2, m_Tiles(tileIdx).cmS
    HashMixLong h1, h2, m_Tiles(tileIdx).cmT
    HashMixLong h1, h2, rowStride
    HashMixLong h1, h2, lutMode
    If m_TmemDxt((tmemBase \ 8&) And 511&) = 0& Then HashMixLong h1, h2, &H5A5A5A5A

    If m_Tiles(tileIdx).maskT > 0 And m_Tiles(tileIdx).maskT <= 8 And tileH < rawH Then
        hashH = tileH
    Else
        hashH = rawH
    End If

    If m_Tiles(tileIdx).siz = 3& Then
        ' RGBA32: 하위 2KB 뱅크 + 상위 2KB 뱅크 전체 해싱
        totalBytes = rowStride * hashH
        If totalBytes > 2048& Then totalBytes = 2048&
        If totalBytes < 8& Then totalBytes = 8&
        For i = 0 To totalBytes - 1&
            lowOff = (tmemBase + i) And &H7FF&
            b = m_TMEM(lowOff)
            If h1 < 0 Then h1 = (((h1 And &H7FFFFFFF) \ 256&) Or &H800000) Xor m_HashCrc((h1 Xor b) And &HFF&) _
            Else h1 = (h1 \ 256&) Xor m_HashCrc((h1 Xor b) And &HFF&)
            h2 = ((h2 And &H3FFFFFF) * 31&) Xor b

            b = m_TMEM(lowOff Or &H800&)
            If h1 < 0 Then h1 = (((h1 And &H7FFFFFFF) \ 256&) Or &H800000) Xor m_HashCrc((h1 Xor b) And &HFF&) _
            Else h1 = (h1 \ 256&) Xor m_HashCrc((h1 Xor b) And &HFF&)
            h2 = ((h2 And &H3FFFFFF) * 31&) Xor b
        Next i
    Else
        ' 일반 포맷: TMEM 사용 영역 전체 누락 없이 해싱
        totalBytes = rowStride * hashH
        If totalBytes > 4096& Then totalBytes = 4096&
        If totalBytes < 8& Then totalBytes = 8&

        If tmemBase + totalBytes <= 4096& Then
            For i = tmemBase To tmemBase + totalBytes - 1&
                b = m_TMEM(i)
                If h1 < 0 Then h1 = (((h1 And &H7FFFFFFF) \ 256&) Or &H800000) Xor m_HashCrc((h1 Xor b) And &HFF&) _
                Else h1 = (h1 \ 256&) Xor m_HashCrc((h1 Xor b) And &HFF&)
                h2 = ((h2 And &H3FFFFFF) * 31&) Xor b
            Next i
        Else
            For i = 0 To totalBytes - 1&
                b = m_TMEM((tmemBase + i) And &HFFF&)
                If h1 < 0 Then h1 = (((h1 And &H7FFFFFFF) \ 256&) Or &H800000) Xor m_HashCrc((h1 Xor b) And &HFF&) _
                Else h1 = (h1 \ 256&) Xor m_HashCrc((h1 Xor b) And &HFF&)
                h2 = ((h2 And &H3FFFFFF) * 31&) Xor b
            Next i
        End If
    End If

    ' CI4/CI8 팔레트 전체 해싱
    If m_Tiles(tileIdx).fmt = 0& And m_Tiles(tileIdx).siz <= 1& And lutMode >= 2& Then
        effFmt = 2&
    Else
        effFmt = m_Tiles(tileIdx).fmt
    End If

    If effFmt = 2& Then
        If m_Tiles(tileIdx).siz = 0& Then
            pBase = m_Tiles(tileIdx).palette * 16&
            pCnt = 16&
        Else
            pBase = 0&
            pCnt = 256&
        End If
        For p = 0 To pCnt - 1&
            idx = (pBase + p) And &HFF&
            b = m_TLUT_R(idx)
            If h1 < 0 Then h1 = (((h1 And &H7FFFFFFF) \ 256&) Or &H800000) Xor m_HashCrc((h1 Xor b) And &HFF&) _
            Else h1 = (h1 \ 256&) Xor m_HashCrc((h1 Xor b) And &HFF&)
            h2 = ((h2 And &H3FFFFFF) * 31&) Xor (b + CLng(m_TLUT_G(idx)) * 256&)

            b = m_TLUT_B(idx) Xor m_TLUT_A(idx)
            If h1 < 0 Then h1 = (((h1 And &H7FFFFFFF) \ 256&) Or &H800000) Xor m_HashCrc((h1 Xor b) And &HFF&) _
            Else h1 = (h1 \ 256&) Xor m_HashCrc((h1 Xor b) And &HFF&)
            h2 = ((h2 And &H3FFFFFF) * 31&) Xor (CLng(m_TLUT_B(idx)) + CLng(m_TLUT_A(idx)) * 256&)
        Next p
    End If

    outH1 = Not h1
    outH2 = h2
End Sub

Private Sub DecodeTMEMToRGBA(ByVal tileIdx As Long, ByVal tmemBase As Long, _
                             ByVal rowStride As Long, ByVal rawW As Long, ByVal rawH As Long, _
                             ByVal potW As Long, ByVal potH As Long, _
                             ByVal tileW As Long, ByVal tileH As Long)
    Dim fmt As Long, siz As Long, palBase As Long, lutMode As Long, effFmt As Long
    Dim useMaskS As Boolean, useMaskT As Boolean, mirS As Boolean, mirT As Boolean
    Dim x As Long, y As Long, cx As Long, cy As Long, tx As Long, ty As Long
    Dim dst As Long, rowOff As Long, src As Long, dLow As Long, dHi As Long
    Dim b As Long, p16 As Long, nib As Long, v As Long, c5 As Long
    Dim applyOddSwap As Boolean, oddXor As Long

    fmt = m_Tiles(tileIdx).fmt
    siz = m_Tiles(tileIdx).siz
    palBase = m_Tiles(tileIdx).palette * 16&

    useMaskS = (m_Tiles(tileIdx).maskS > 0 And m_Tiles(tileIdx).maskS <= 8 And tileW > 0)
    useMaskT = (m_Tiles(tileIdx).maskT > 0 And m_Tiles(tileIdx).maskT <= 8 And tileH > 0)
    mirS = ((m_Tiles(tileIdx).cmS And 1&) <> 0)
    mirT = ((m_Tiles(tileIdx).cmT And 1&) <> 0)
    applyOddSwap = (m_TmemDxt((tmemBase \ 8&) And 511&) = 0&) And (siz <> 3&)

    lutMode = SRL32(m_OtherModeH, 14) And 3&
    If fmt = 0& And siz <= 1& And lutMode >= 2& Then effFmt = 2& Else effFmt = fmt

    dst = 0
    For y = 0 To potH - 1&
        cy = y: If cy >= rawH Then cy = rawH - 1&
        If useMaskT Then
            ty = cy And (tileH - 1&)
            If mirT And ((cy And tileH) <> 0) Then ty = (tileH - 1&) - ty
        Else
            ty = cy
        End If
        rowOff = tmemBase + ty * rowStride
        If applyOddSwap And ((ty And 1&) <> 0) Then oddXor = 4& Else oddXor = 0&

        For x = 0 To potW - 1&
            cx = x: If cx >= rawW Then cx = rawW - 1&
            If useMaskS Then
                tx = cx And (tileW - 1&)
                If mirS And ((cx And tileW) <> 0) Then tx = (tileW - 1&) - tx
            Else
                tx = cx
            End If

            Select Case effFmt
                Case 0 ' RGBA
                    If siz = 2& Then
                        src = ((rowOff + tx * 2&) Xor oddXor) And &HFFE&
                        p16 = (CLng(m_TMEM(src)) * 256&) Or CLng(m_TMEM(src + 1&))
                        c5 = (p16 \ 2048&) And 31&: m_TexRGBA(dst) = CByte((c5 * 8&) Or (c5 \ 4&))
                        c5 = (p16 \ 64&) And 31&:   m_TexRGBA(dst + 1&) = CByte((c5 * 8&) Or (c5 \ 4&))
                        c5 = (p16 \ 2&) And 31&:    m_TexRGBA(dst + 2&) = CByte((c5 * 8&) Or (c5 \ 4&))
                        If (p16 And 1&) <> 0 Then m_TexRGBA(dst + 3&) = 255 Else m_TexRGBA(dst + 3&) = 0
                    Else
                        ' RGBA32 2뱅크 TMEM 복원 (하위 2KB=R,G / 상위 2KB=B,A)
                        dLow = (rowOff + tx * 2&) And &H7FF&
                        dHi = dLow Or &H800&
                        m_TexRGBA(dst) = m_TMEM(dLow)
                        m_TexRGBA(dst + 1&) = m_TMEM(dLow + 1&)
                        m_TexRGBA(dst + 2&) = m_TMEM(dHi)
                        m_TexRGBA(dst + 3&) = m_TMEM(dHi + 1&)
                    End If

                Case 2 ' CI
                    If siz = 0& Then
                        src = ((rowOff + (tx \ 2&)) Xor oddXor) And &HFFF&
                        b = m_TMEM(src)
                        If (tx And 1&) = 0 Then nib = (b \ 16&) And &HF& Else nib = b And &HF&
                        v = (palBase + nib) And &HFF&
                    Else
                        src = ((rowOff + tx) Xor oddXor) And &HFFF&
                        v = m_TMEM(src)
                    End If
                    m_TexRGBA(dst) = m_TLUT_R(v)
                    m_TexRGBA(dst + 1&) = m_TLUT_G(v)
                    m_TexRGBA(dst + 2&) = m_TLUT_B(v)
                    m_TexRGBA(dst + 3&) = m_TLUT_A(v)

                Case 3 ' IA
                    If siz = 0& Then
                        src = ((rowOff + (tx \ 2&)) Xor oddXor) And &HFFF&
                        b = m_TMEM(src)
                        If (tx And 1&) = 0 Then nib = (b \ 16&) And &HF& Else nib = b And &HF&
                        v = (((nib \ 2&) And 7&) * 255&) \ 7&
                        m_TexRGBA(dst) = CByte(v): m_TexRGBA(dst + 1&) = CByte(v): m_TexRGBA(dst + 2&) = CByte(v)
                        If (nib And 1&) <> 0 Then m_TexRGBA(dst + 3&) = 255 Else m_TexRGBA(dst + 3&) = 0
                    ElseIf siz = 1& Then
                        src = ((rowOff + tx) Xor oddXor) And &HFFF&
                        b = m_TMEM(src)
                        v = ((b \ 16&) And &HF&) * 17&
                        m_TexRGBA(dst) = CByte(v): m_TexRGBA(dst + 1&) = CByte(v): m_TexRGBA(dst + 2&) = CByte(v)
                        m_TexRGBA(dst + 3&) = CByte((b And &HF&) * 17&)
                    Else
                        src = ((rowOff + tx * 2&) Xor oddXor) And &HFFE&
                        m_TexRGBA(dst) = m_TMEM(src): m_TexRGBA(dst + 1&) = m_TMEM(src)
                        m_TexRGBA(dst + 2&) = m_TMEM(src): m_TexRGBA(dst + 3&) = m_TMEM(src + 1&)
                    End If

                Case 4 ' I
                    If siz = 0& Then
                        src = ((rowOff + (tx \ 2&)) Xor oddXor) And &HFFF&
                        b = m_TMEM(src)
                        If (tx And 1&) = 0 Then nib = (b \ 16&) And &HF& Else nib = b And &HF&
                        v = nib * 17&
                    Else
                        src = ((rowOff + tx) Xor oddXor) And &HFFF&
                        v = m_TMEM(src)
                    End If
                    m_TexRGBA(dst) = CByte(v): m_TexRGBA(dst + 1&) = CByte(v)
                    m_TexRGBA(dst + 2&) = CByte(v): m_TexRGBA(dst + 3&) = CByte(v)

                Case Else
                    m_TexRGBA(dst) = 255: m_TexRGBA(dst + 1&) = 255
                    m_TexRGBA(dst + 2&) = 255: m_TexRGBA(dst + 3&) = 255
            End Select

            dst = dst + 4&
        Next x
    Next y
End Sub

Private Sub BindTileTexture(ByVal tileIdx As Long)
    Dim w As Long, h As Long, potW As Long, potH As Long
    Dim tsW As Long, tsH As Long, tileW As Long, tileH As Long
    Dim rowStride As Long, tmemBase As Long, lutMode As Long
    Dim h1 As Long, h2 As Long
    Dim i As Long, freeSlot As Long, oldestSlot As Long, oldestUse As Long
    Dim wrapS As Long, wrapT As Long, filt As Long
    Dim bucketBase As Long

    If m_TileCached(tileIdx) And m_TileTexId(tileIdx) <> 0 Then
        m_ActiveTexW = m_TileTexW(tileIdx)
        m_ActiveTexH = m_TileTexH(tileIdx)
        If m_ActiveTexId <> m_TileTexId(tileIdx) Then
            glBindTexture GL_TEXTURE_2D, m_TileTexId(tileIdx)
            m_ActiveTexId = m_TileTexId(tileIdx)
        End If
        m_LastBoundTile = tileIdx
        Exit Sub
    End If

    tsW = ((m_Tiles(tileIdx).lrs - m_Tiles(tileIdx).uls) \ 4&) + 1&
    tsH = ((m_Tiles(tileIdx).lrt - m_Tiles(tileIdx).ult) \ 4&) + 1&
    If tsW < 1& Then tsW = 1&
    If tsH < 1& Then tsH = 1&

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

    If (m_Tiles(tileIdx).cmS And 2&) <> 0 Then
        w = tsW: wrapS = GL_CLAMP_TO_EDGE
    ElseIf m_Tiles(tileIdx).maskS > 0 And m_Tiles(tileIdx).maskS <= 8 Then
        w = tileW
        If (m_Tiles(tileIdx).cmS And 1&) <> 0 Then wrapS = GL_MIRRORED_REPEAT Else wrapS = GL_REPEAT
    Else
        w = tsW: wrapS = GL_CLAMP_TO_EDGE
    End If

    If (m_Tiles(tileIdx).cmT And 2&) <> 0 Then
        h = tsH: wrapT = GL_CLAMP_TO_EDGE
    ElseIf m_Tiles(tileIdx).maskT > 0 And m_Tiles(tileIdx).maskT <= 8 Then
        h = tileH
        If (m_Tiles(tileIdx).cmT And 1&) <> 0 Then wrapT = GL_MIRRORED_REPEAT Else wrapT = GL_REPEAT
    Else
        h = tsH: wrapT = GL_CLAMP_TO_EDGE
    End If

    If w < 1& Then w = 1& Else If w > 512& Then w = 512&
    If h < 1& Then h = 1& Else If h > 512& Then h = 512&

    potW = NextPow2(w)
    potH = NextPow2(h)
    m_ActiveRawW = w: m_ActiveRawH = h
    m_ActiveTexW = potW: m_ActiveTexH = potH

    ' RGBA32(siz=3)는 2KB 뱅크당 행 바이트 수 = line * 8 (기본 fallback = tileW * 2)
    rowStride = m_Tiles(tileIdx).line * 8&
    If rowStride <= 0& Then
        Select Case m_Tiles(tileIdx).siz
            Case 0: rowStride = (tileW + 1&) \ 2&
            Case 1: rowStride = tileW
            Case Else: rowStride = tileW * 2&
        End Select
    End If

    lutMode = SRL32(m_OtherModeH, 14) And 3&
    If m_Tiles(tileIdx).siz = 3& Then
        tmemBase = (m_Tiles(tileIdx).tmem * 8&) And &H7FF&
    Else
        tmemBase = (m_Tiles(tileIdx).tmem * 8&) And &HFFF&
    End If

    ComputeTileHash tileIdx, tmemBase, rowStride, w, h, tileW, tileH, lutMode, h1, h2
    m_CacheUseCounter = m_CacheUseCounter + 1&

    bucketBase = ((h1 Xor h2) And &H7F&) * 8&
    freeSlot = -1
    oldestSlot = bucketBase
    oldestUse = &H7FFFFFFF

    For i = bucketBase To bucketBase + 7&
        If m_TexCache(i).glId = 0 Then
            If freeSlot = -1 Then freeSlot = i
        Else
            If m_TexCache(i).hash1 = h1 And m_TexCache(i).hash2 = h2 And _
               m_TexCache(i).fmt = m_Tiles(tileIdx).fmt And _
               m_TexCache(i).siz = m_Tiles(tileIdx).siz And _
               m_TexCache(i).w = potW And m_TexCache(i).h = potH And _
               m_TexCache(i).rawW = w And m_TexCache(i).rawH = h And _
               m_TexCache(i).cmS = m_Tiles(tileIdx).cmS And _
               m_TexCache(i).cmT = m_Tiles(tileIdx).cmT And _
               m_TexCache(i).lutMode = lutMode Then
                m_TexCache(i).lastUsed = m_CacheUseCounter
                
                g_F3D_TexCacheHits = g_F3D_TexCacheHits + 1
                
                If m_ActiveTexId <> m_TexCache(i).glId Then
                    glBindTexture GL_TEXTURE_2D, m_TexCache(i).glId
                    m_ActiveTexId = m_TexCache(i).glId
                End If
                m_TileCached(tileIdx) = True
                m_TileTexId(tileIdx) = m_ActiveTexId
                m_TileTexW(tileIdx) = potW
                m_TileTexH(tileIdx) = potH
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
    If m_TexCache(freeSlot).glId = 0 Then glGenTextures 1&, m_TexCache(freeSlot).glId

    g_F3D_TexCacheMisses = g_F3D_TexCacheMisses + 1
    
    DecodeTMEMToRGBA tileIdx, tmemBase, rowStride, w, h, potW, potH, tileW, tileH

    glBindTexture GL_TEXTURE_2D, m_TexCache(freeSlot).glId
    m_ActiveTexId = m_TexCache(freeSlot).glId

    If ((SRL32(m_OtherModeH, 12) And 3&) = 0&) Then filt = GL_NEAREST Else filt = GL_LINEAR
    glTexParameteri GL_TEXTURE_2D, GL_TEXTURE_MIN_FILTER, filt
    glTexParameteri GL_TEXTURE_2D, GL_TEXTURE_MAG_FILTER, filt
    glTexParameteri GL_TEXTURE_2D, GL_TEXTURE_WRAP_S, wrapS
    glTexParameteri GL_TEXTURE_2D, GL_TEXTURE_WRAP_T, wrapT
    glTexImage2D GL_TEXTURE_2D, 0&, GL_RGBA, potW, potH, 0&, GL_RGBA, GL_UNSIGNED_BYTE, VarPtr(m_TexRGBA(0))

    m_TexCache(freeSlot).hash1 = h1
    m_TexCache(freeSlot).hash2 = h2
    m_TexCache(freeSlot).fmt = m_Tiles(tileIdx).fmt
    m_TexCache(freeSlot).siz = m_Tiles(tileIdx).siz
    m_TexCache(freeSlot).w = potW
    m_TexCache(freeSlot).h = potH
    m_TexCache(freeSlot).rawW = w
    m_TexCache(freeSlot).rawH = h
    m_TexCache(freeSlot).cmS = m_Tiles(tileIdx).cmS
    m_TexCache(freeSlot).cmT = m_Tiles(tileIdx).cmT
    m_TexCache(freeSlot).lutMode = lutMode
    m_TexCache(freeSlot).lastUsed = m_CacheUseCounter

    m_TileCached(tileIdx) = True
    m_TileTexId(tileIdx) = m_ActiveTexId
    m_TileTexW(tileIdx) = potW
    m_TileTexH(tileIdx) = potH
    m_TileDirty = False
    m_LastBoundTile = tileIdx
End Sub

Private Function GetShiftScale(ByVal Shift As Long) As Single
    If Shift = 0 Then
        GetShiftScale = 1!
    ElseIf Shift <= 10 Then
        GetShiftScale = 1! / CSng(g_Pow2(Shift))
    Else
        GetShiftScale = CSng(g_Pow2(16 - Shift))
    End If
End Function

' =============================================================================
' S2DEX2 배경 렌더링 (RGBA16 / RGBA32 / CI8 / CI4 완비)
' =============================================================================
Private Sub Cmd_S2DEX_Bg(ByVal w1 As Long, ByVal isCopy As Boolean)
    Dim objAddr As Long
    Dim imgX As Single, imgY As Single, imgW As Long, imgH As Long
    Dim frmX As Single, frmY As Single, frmW As Single, frmH As Single
    Dim imgPhys As Long, imgFmt As Long, imgSiz As Long, imgPal As Long, imgFlip As Long
    Dim scaleW As Single, scaleH As Single
    Dim copyW As Long, copyH As Long, bpp As Long
    Dim hVal As Long, totalBytes As Long, stepB As Long, i As Long
    Dim x As Long, y As Long, src As Long, dst As Long, p16 As Long, c5 As Long, idx As Long, bByte As Long
    Dim u0 As Single, v0 As Single, u1 As Single, v1 As Single, tmpU As Single

    objAddr = SegToPhys(w1)
    If objAddr < 0 Or objAddr + 31 >= RDRAM_ALLOC_SIZE Then Exit Sub

    imgX = CSng(ReadBE16Arr(g_RDRAM, objAddr)) * 0.03125!
    imgW = ReadBE16Arr(g_RDRAM, objAddr + 2) \ 4&
    frmX = CSng(SignExt16(ReadBE16Arr(g_RDRAM, objAddr + 4))) * 0.25!
    frmW = CSng(ReadBE16Arr(g_RDRAM, objAddr + 6)) * 0.25!
    imgY = CSng(ReadBE16Arr(g_RDRAM, objAddr + 8)) * 0.03125!
    imgH = ReadBE16Arr(g_RDRAM, objAddr + 10) \ 4&
    frmY = CSng(SignExt16(ReadBE16Arr(g_RDRAM, objAddr + 12))) * 0.25!
    frmH = CSng(ReadBE16Arr(g_RDRAM, objAddr + 14)) * 0.25!
    imgPhys = SegToPhys(ReadBE32Arr(g_RDRAM, objAddr + 16))
    imgFmt = g_RDRAM(objAddr + 22)
    imgSiz = g_RDRAM(objAddr + 23)
    imgPal = ReadBE16Arr(g_RDRAM, objAddr + 24) And &HF&
    imgFlip = ReadBE16Arr(g_RDRAM, objAddr + 26)

    If imgW <= 0 Or imgH <= 0 Or frmW <= 0! Or frmH <= 0! Then Exit Sub
    If imgPhys < 0 Or imgPhys >= RDRAM_ALLOC_SIZE Then Exit Sub

    copyW = imgW: If copyW > 512& Then copyW = 512&
    copyH = imgH: If copyH > 256& Then copyH = 256&

    Select Case imgSiz
        Case 0: bpp = 0&
        Case 1: bpp = 1&
        Case 3: bpp = 4&
        Case Else: bpp = 2&
    End Select

    'If bpp = 0& Then totalBytes = (imgW * copyH) \ 2& Else totalBytes = imgW * copyH * bpp
    If bpp = 0& Then totalBytes = ((imgW + 1&) \ 2&) * copyH Else totalBytes = imgW * copyH * bpp
    
    If totalBytes <= 0 Or imgPhys + totalBytes > RDRAM_ALLOC_SIZE Then Exit Sub

    hVal = (imgPhys Xor (copyW * 65537) Xor (copyH * 257&) Xor (imgFmt * 131&) Xor (imgSiz * 17&))
    stepB = totalBytes \ 64&
    If stepB < 1& Then stepB = 1&
    For i = 0 To totalBytes - 1 Step stepB
        hVal = AddU32(SHL32(hVal, 5), hVal) Xor CLng(g_RDRAM(imgPhys + i))
    Next i

    If m_BgTexId = 0 Then glGenTextures 1&, m_BgTexId

    If m_BgLastAddr <> imgPhys Or m_BgLastHash <> hVal Or m_BgLastW <> copyW Or m_BgLastH <> copyH Then
        For y = 0 To copyH - 1
            dst = y * 2048&
            If bpp = 0& Then src = imgPhys + ((y * imgW) \ 2&) Else src = imgPhys + y * imgW * bpp

            If imgFmt = 0 And imgSiz = 2 Then
                For x = 0 To copyW - 1
                    p16 = (CLng(g_RDRAM(src)) * 256&) Or CLng(g_RDRAM(src + 1))
                    c5 = (p16 \ 2048&) And 31&: m_BgRGBA(dst) = CByte((c5 * 8&) Or (c5 \ 4&))
                    c5 = (p16 \ 64&) And 31&:   m_BgRGBA(dst + 1) = CByte((c5 * 8&) Or (c5 \ 4&))
                    c5 = (p16 \ 2&) And 31&:    m_BgRGBA(dst + 2) = CByte((c5 * 8&) Or (c5 \ 4&))
                    If (p16 And 1&) <> 0 Then m_BgRGBA(dst + 3) = 255 Else m_BgRGBA(dst + 3) = 0
                    src = src + 2: dst = dst + 4
                Next x
            ElseIf imgFmt = 0 And imgSiz = 3 Then
                CopyMemory m_BgRGBA(dst), g_RDRAM(src), copyW * 4&
            ElseIf imgFmt = 2 And imgSiz = 1 Then
                For x = 0 To copyW - 1
                    idx = g_RDRAM(src)
                    m_BgRGBA(dst) = m_TLUT_R(idx)
                    m_BgRGBA(dst + 1) = m_TLUT_G(idx)
                    m_BgRGBA(dst + 2) = m_TLUT_B(idx)
                    m_BgRGBA(dst + 3) = m_TLUT_A(idx)
                    src = src + 1: dst = dst + 4
                Next x
            ElseIf imgFmt = 2 And imgSiz = 0 Then
                For x = 0 To copyW - 1
                    bByte = g_RDRAM(src + (x \ 2&))
                    If (x And 1&) <> 0 Then
                        idx = (imgPal * 16& + (bByte And &HF&)) And &HFF&
                    Else
                        idx = (imgPal * 16& + ((bByte \ 16&) And &HF&)) And &HFF&
                    End If
                    m_BgRGBA(dst) = m_TLUT_R(idx)
                    m_BgRGBA(dst + 1) = m_TLUT_G(idx)
                    m_BgRGBA(dst + 2) = m_TLUT_B(idx)
                    m_BgRGBA(dst + 3) = m_TLUT_A(idx)
                    dst = dst + 4
                Next x
            End If
        Next y

        glBindTexture GL_TEXTURE_2D, m_BgTexId
        glTexParameteri GL_TEXTURE_2D, GL_TEXTURE_MIN_FILTER, GL_LINEAR
        glTexParameteri GL_TEXTURE_2D, GL_TEXTURE_MAG_FILTER, GL_LINEAR
        glTexParameteri GL_TEXTURE_2D, GL_TEXTURE_WRAP_S, GL_CLAMP_TO_EDGE
        glTexParameteri GL_TEXTURE_2D, GL_TEXTURE_WRAP_T, GL_CLAMP_TO_EDGE
        glTexImage2D GL_TEXTURE_2D, 0&, GL_RGBA, 512&, 256&, 0&, GL_RGBA, GL_UNSIGNED_BYTE, VarPtr(m_BgRGBA(0))

        m_BgLastAddr = imgPhys
        m_BgLastHash = hVal
        m_BgLastW = copyW
        m_BgLastH = copyH
    Else
        glBindTexture GL_TEXTURE_2D, m_BgTexId
    End If

    If isCopy Then
        scaleW = 1!: scaleH = 1!
    Else
        scaleW = CSng(ReadBE16Arr(g_RDRAM, objAddr + 28)) / 1024!
        scaleH = CSng(ReadBE16Arr(g_RDRAM, objAddr + 30)) / 1024!
        If scaleW <= 0.001! Then scaleW = 1!
        If scaleH <= 0.001! Then scaleH = 1!
    End If

    u0 = imgX / 512!
    v0 = imgY / 256!
    u1 = (imgX + frmW * scaleW) / 512!
    v1 = (imgY + frmH * scaleH) / 256!
    If (imgFlip And 1&) <> 0 Then tmpU = u0: u0 = u1: u1 = tmpU

    glViewport 0, 0, g_WinWidth, g_WinHeight
    glDisable GL_DEPTH_TEST
    glDepthMask 0
    glDisable GL_POLYGON_OFFSET_FILL
    glDisable GL_CULL_FACE
    glDisable GL_ALPHA_TEST
    If isCopy Then glDisable GL_BLEND Else glEnable GL_BLEND
    glEnable GL_TEXTURE_2D
    glTexEnvi GL_TEXTURE_ENV, GL_TEXTURE_ENV_MODE, GL_MODULATE

    glMatrixMode GL_PROJECTION
    glLoadIdentity
    glOrtho CDbl(m_LogicalX), CDbl(m_LogicalX + m_LogicalW), CDbl(m_LogicalY + m_LogicalH), CDbl(m_LogicalY), -1#, 1#
    glMatrixMode GL_MODELVIEW
    glLoadIdentity

    glColor4f 1!, 1!, 1!, 1!
    glBegin GL_QUADS
        glTexCoord2f u0, v0: glVertex2f frmX, frmY
        glTexCoord2f u1, v0: glVertex2f frmX + frmW, frmY
        glTexCoord2f u1, v1: glVertex2f frmX + frmW, frmY + frmH
        glTexCoord2f u0, v1: glVertex2f frmX, frmY + frmH
    glEnd

    glMatrixMode GL_PROJECTION
    glLoadIdentity
    glMatrixMode GL_MODELVIEW
    glLoadIdentity

    m_ActiveTexId = 0
    InvalidateAllTiles
    m_GL_StateValid = False: m_GL_VpValid = False
End Sub

' =============================================================================
' 디버거 창(frmDebug)용 상태 문자열 및 VRAM/TMEM BGRA 프리뷰 추출
' =============================================================================
Public Function F3D_GetDebugText() As String
    Dim s As String, t As Long
    s = "[F3D / RDP State]" & vbCrLf & _
        "Combine : " & Hex32(m_CombineHi) & " " & Hex32(m_CombineLo) & _
        " (Tex=" & CInt(m_CombUseTex) & " Mode=" & m_CombTexMode & " AInt=" & CInt(m_CombAlphaInterp) & ")" & vbCrLf & _
        "OtherH/L: " & Hex32(m_OtherModeH) & " / " & Hex32(m_OtherModeL) & vbCrLf & _
        "GeomMode: " & Hex32(m_GeomMode) & " | TexOn=" & CInt(m_TexOn) & " Tile=" & m_TexTile & _
        " (" & m_ActiveTexW & "x" & m_ActiveTexH & ")" & vbCrLf & _
        "TImg    : " & Hex32(m_TImgAddr) & " fmt=" & m_TImgFmt & " siz=" & m_TImgSiz & " w=" & m_TImgWidth & vbCrLf & _
        "S2DEX Bg: " & Hex32(m_BgLastAddr) & " (" & m_BgLastW & "x" & m_BgLastH & ")" & vbCrLf & _
        "Tiles (fmt/siz/line/tmem/cmS/cmT/mS/mT):" & vbCrLf

    For t = 0 To 7
        If m_Tiles(t).line > 0 Or m_Tiles(t).lrs > 0 Or t = m_TexTile Then
            s = s & "  T" & t & ": f=" & m_Tiles(t).fmt & " s=" & m_Tiles(t).siz & _
                " ln=" & m_Tiles(t).line & " tm=0x" & Hex$(m_Tiles(t).tmem) & _
                " cm=" & m_Tiles(t).cmS & "/" & m_Tiles(t).cmT & _
                " mk=" & m_Tiles(t).maskS & "/" & m_Tiles(t).maskT & _
                " sz=" & (((m_Tiles(t).lrs - m_Tiles(t).uls) \ 4) + 1) & "x" & _
                         (((m_Tiles(t).lrt - m_Tiles(t).ult) \ 4) + 1) & vbCrLf
        End If
    Next t

    F3D_GetDebugText = s
End Function

Public Sub F3D_CopyPreviewBGRA(ByVal viewMode As Long, ByRef dstBGRA() As Byte, _
                               ByRef outW As Long, ByRef outH As Long)
    Dim x As Long, y As Long, src As Long, dst As Long
    Dim p16 As Long, c5 As Long, palIdx As Long
    Dim fbAddr As Long, fbW As Long, sx As Long, sy As Long
    Dim aVal As Long

    Select Case viewMode
        Case 0
            outW = 256&: outH = 256&
            ReDim dstBGRA(0 To outW * outH * 4& - 1&)

            If m_ActiveTexW > 0 And m_ActiveTexH > 0 Then
                For y = 0 To 191
                    sy = (y * m_ActiveTexH) \ 192&
                    For x = 0 To 255
                        sx = (x * m_ActiveTexW) \ 256&
                        src = (sy * m_ActiveTexW + sx) * 4&
                        dst = (y * 256& + x) * 4&
                        aVal = CLng(m_TexRGBA(src + 3))
                        dstBGRA(dst) = CByte((CLng(m_TexRGBA(src + 2)) * aVal) \ 255&)
                        dstBGRA(dst + 1) = CByte((CLng(m_TexRGBA(src + 1)) * aVal) \ 255&)
                        dstBGRA(dst + 2) = CByte((CLng(m_TexRGBA(src)) * aVal) \ 255&)
                        dstBGRA(dst + 3) = 255
                    Next x
                Next y
            End If

            For y = 0 To 63
                For x = 0 To 255
                    palIdx = ((y \ 4&) * 16&) + (x \ 16&)
                    dst = ((192& + y) * 256& + x) * 4&
                    dstBGRA(dst) = m_TLUT_B(palIdx)
                    dstBGRA(dst + 1) = m_TLUT_G(palIdx)
                    dstBGRA(dst + 2) = m_TLUT_R(palIdx)
                    dstBGRA(dst + 3) = 255
                Next x
            Next y

        Case 1
            outW = 320&: outH = 240&
            ReDim dstBGRA(0 To outW * outH * 4& - 1&)
            If m_BgLastW > 0 And m_BgLastH > 0 Then
                For y = 0 To 239
                    For x = 0 To 319
                        src = y * 2048& + x * 4&
                        dst = (y * 320& + x) * 4&
                        dstBGRA(dst) = m_BgRGBA(src + 2)
                        dstBGRA(dst + 1) = m_BgRGBA(src + 1)
                        dstBGRA(dst + 2) = m_BgRGBA(src)
                        dstBGRA(dst + 3) = 255
                    Next x
                Next y
            End If

        Case 2
            outW = 320&: outH = 240&
            ReDim dstBGRA(0 To outW * outH * 4& - 1&)
            fbAddr = g_VI_Origin And &H7FFFFE
            fbW = g_VI_Width
            If fbW < 64 Or fbW > 640 Then fbW = 320&
            If fbAddr > 0 And fbAddr + fbW * 240& * 2& <= RDRAM_ALLOC_SIZE Then
                For y = 0 To 239
                    For x = 0 To 319
                        sx = (x * fbW) \ 320&
                        src = fbAddr + (y * fbW + sx) * 2&
                        p16 = (CLng(g_RDRAM(src)) * 256&) Or CLng(g_RDRAM(src + 1))
                        dst = (y * 320& + x) * 4&
                        c5 = (p16 \ 2&) And 31&:    dstBGRA(dst) = CByte((c5 * 8&) Or (c5 \ 4&))
                        c5 = (p16 \ 64&) And 31&:   dstBGRA(dst + 1) = CByte((c5 * 8&) Or (c5 \ 4&))
                        c5 = (p16 \ 2048&) And 31&: dstBGRA(dst + 2) = CByte((c5 * 8&) Or (c5 \ 4&))
                        dstBGRA(dst + 3) = 255
                    Next x
                Next y
            End If

        Case 3
            outW = 64&: outH = 32&
            ReDim dstBGRA(0 To outW * outH * 4& - 1&)
            For y = 0 To 31
                For x = 0 To 63
                    src = (y * 64& + x) * 2&
                    p16 = (CLng(m_TMEM(src)) * 256&) Or CLng(m_TMEM(src + 1))
                    dst = (y * 64& + x) * 4&
                    c5 = (p16 \ 2&) And 31&:    dstBGRA(dst) = CByte((c5 * 8&) Or (c5 \ 4&))
                    c5 = (p16 \ 64&) And 31&:   dstBGRA(dst + 1) = CByte((c5 * 8&) Or (c5 \ 4&))
                    c5 = (p16 \ 2048&) And 31&: dstBGRA(dst + 2) = CByte((c5 * 8&) Or (c5 \ 4&))
                    dstBGRA(dst + 3) = 255
                Next x
            Next y
    End Select
End Sub

' =============================================================================
' 세이브 스테이트 직렬화 (4단계 modSaveState 연동용)
' =============================================================================
Public Sub F3D_SaveState(ByVal ff As Integer)
    Put #ff, , m_Segments
    Put #ff, , m_GeomMode
    Put #ff, , m_OtherModeL
    Put #ff, , m_OtherModeH
    Put #ff, , m_CombineHi
    Put #ff, , m_CombineLo
    Put #ff, , m_FillColor
    Put #ff, , m_PrimR: Put #ff, , m_PrimG: Put #ff, , m_PrimB: Put #ff, , m_PrimA
    Put #ff, , m_EnvR:  Put #ff, , m_EnvG:  Put #ff, , m_EnvB:  Put #ff, , m_EnvA
    Put #ff, , m_ColorImgAddr
    Put #ff, , m_ColorImgWidth
    Put #ff, , m_DepthImgAddr
    Put #ff, , m_Tiles
    Put #ff, , m_TMEM
    Put #ff, , m_TmemDxt
    Put #ff, , m_TLUT_R
    Put #ff, , m_TLUT_G
    Put #ff, , m_TLUT_B
    Put #ff, , m_TLUT_A
End Sub

Public Function F3D_LoadState(ByVal ff As Integer) As Boolean
    On Error GoTo LoadErr
    Get #ff, , m_Segments
    Get #ff, , m_GeomMode
    Get #ff, , m_OtherModeL
    Get #ff, , m_OtherModeH
    Get #ff, , m_CombineHi
    Get #ff, , m_CombineLo
    Get #ff, , m_FillColor
    Get #ff, , m_PrimR: Get #ff, , m_PrimG: Get #ff, , m_PrimB: Get #ff, , m_PrimA
    Get #ff, , m_EnvR:  Get #ff, , m_EnvG:  Get #ff, , m_EnvB:  Get #ff, , m_EnvA
    Get #ff, , m_ColorImgAddr
    Get #ff, , m_ColorImgWidth
    Get #ff, , m_DepthImgAddr
    Get #ff, , m_Tiles
    Get #ff, , m_TMEM
    Get #ff, , m_TmemDxt
    Get #ff, , m_TLUT_R
    Get #ff, , m_TLUT_G
    Get #ff, , m_TLUT_B
    Get #ff, , m_TLUT_A

    DecodeCombine
    InvalidateAllTiles
    m_InTriBatch = False
    
    m_BatchVertCount = 0&
    m_VA_TexEnabled = False
    
    m_GL_StateValid = False
    m_GL_VpValid = False
    m_ActiveTexId = 0
    m_LastBoundTile = -1
    m_BgLastAddr = -1&
    F3D_LoadState = True
    Exit Function
LoadErr:
    F3D_LoadState = False
End Function

Public Sub F3D_ClearDiagLogs()
    g_F3D_UnkTotal = 0
    g_F3D_UnkCount = 0
    Erase g_F3D_UnkUcode
    Erase g_F3D_UnkCmd
    Erase g_F3D_UnkW0
    Erase g_F3D_UnkW1
    Erase g_F3D_UnkHits
    g_F3D_TexCacheHits = 0
    g_F3D_TexCacheMisses = 0
End Sub

Private Sub LogUnknownGbiCmd(ByVal cmd As Long, ByVal w0 As Long, ByVal w1 As Long)
    Dim i As Long
    g_F3D_UnkTotal = g_F3D_UnkTotal + 1
    For i = 0 To g_F3D_UnkCount - 1
        If g_F3D_UnkUcode(i) = g_GfxUcode And g_F3D_UnkCmd(i) = cmd Then
            g_F3D_UnkHits(i) = g_F3D_UnkHits(i) + 1
            Exit Sub
        End If
    Next i
    If g_F3D_UnkCount < 32 Then
        g_F3D_UnkUcode(g_F3D_UnkCount) = g_GfxUcode
        g_F3D_UnkCmd(g_F3D_UnkCount) = cmd
        g_F3D_UnkW0(g_F3D_UnkCount) = w0
        g_F3D_UnkW1(g_F3D_UnkCount) = w1
        g_F3D_UnkHits(g_F3D_UnkCount) = 1
        g_F3D_UnkCount = g_F3D_UnkCount + 1
    End If
End Sub

Public Function F3D_HasCapturedDL() As Boolean
    F3D_HasCapturedDL = (m_LastDlTotal > 0&)
End Function

Public Function F3D_GetLastDlTailText(Optional ByVal maxLines As Long = 256&) As String
    Dim s As String, startI As Long, di As Long, rIdx As Long, keepCnt As Long
    If m_LastDlTotal <= 0& Then
        F3D_GetLastDlTailText = "(캡처된 디스플레이 리스트 없음 - 아직 M_GFXTASK 미실행)" & vbCrLf
        Exit Function
    End If
    keepCnt = maxLines
    If keepCnt > 1024& Then keepCnt = 1024&
    If m_LastDlTotal > keepCnt Then startI = m_LastDlTotal - keepCnt Else startI = 0&

    s = "Ucode=" & RSP_GetUcodeName(m_LastDlUcode) & " Start=" & Hex32(m_LastDlStart) & _
        " TotalCmds=" & m_LastDlTotal & " TailFrom=" & startI & " Tri=" & m_LastDlTri & vbCrLf
    For di = startI To m_LastDlTotal - 1&
        rIdx = di And 1023&
        s = s & right$("0000" & CStr(m_DlTail(rIdx).seq), 4) & _
            " tri=" & m_DlTail(rIdx).tri & _
            " op=0x" & right$("0" & Hex$(m_DlTail(rIdx).cmd), 2) & _
            " w0=" & Hex32(m_DlTail(rIdx).w0) & _
            " w1=" & Hex32(m_DlTail(rIdx).w1) & _
            " omH=" & Hex32(m_DlTail(rIdx).omH) & _
            " omL=" & Hex32(m_DlTail(rIdx).omL) & _
            " gm=" & Hex32(m_DlTail(rIdx).geom) & vbCrLf
    Next di
    F3D_GetLastDlTailText = s
End Function

Public Function F3D_WriteDlDumpFile(ByRef outPath As String, Optional ByRef outErr As String = "") As Boolean
    Dim ff As Integer, fname As String
    Dim startI As Long, di As Long, rIdx As Long

    If m_LastDlTotal <= 0& Then
        outErr = "캡처된 DL 없음"
        Exit Function
    End If

    fname = "dl_dump_" & Emu_SanitizeFileTag(g_RomInfo.GameID) & ".txt"
   
    If Not Emu_OpenWritableTextFile(fname, outPath, ff, outErr) Then Exit Function

    On Error GoTo WriteErr
    If m_LastDlTotal > 1024& Then startI = m_LastDlTotal - 1024& Else startI = 0&
    Print #ff, "ROM=" & g_RomInfo.Title & " (" & g_RomInfo.GameID & ") Banner=" & g_GfxUcodeBanner
    Print #ff, "Ucode=" & RSP_GetUcodeName(m_LastDlUcode) & " Start=" & Hex32(m_LastDlStart) & _
               " TotalCmds=" & m_LastDlTotal & " TailFrom=" & startI & " Tri=" & m_LastDlTri
    For di = startI To m_LastDlTotal - 1&
        rIdx = di And 1023&
        Print #ff, right$("0000" & CStr(m_DlTail(rIdx).seq), 4) & _
                   " tri=" & m_DlTail(rIdx).tri & _
                   " op=0x" & right$("0" & Hex$(m_DlTail(rIdx).cmd), 2) & _
                   " w0=" & Hex32(m_DlTail(rIdx).w0) & _
                   " w1=" & Hex32(m_DlTail(rIdx).w1) & _
                   " omH=" & Hex32(m_DlTail(rIdx).omH) & _
                   " omL=" & Hex32(m_DlTail(rIdx).omL) & _
                   " gm=" & Hex32(m_DlTail(rIdx).geom)
    Next di
    Close #ff
    F3D_WriteDlDumpFile = True
    Exit Function
WriteErr:
    outErr = Err.Description
    On Error Resume Next
    If ff <> 0 Then Close #ff
End Function

