Attribute VB_Name = "modRSP"
Option Explicit

Public Const M_GFXTASK As Long = 1&
Public Const M_AUDTASK As Long = 2&
Public Const M_VIDTASK As Long = 3&
Public Const M_JPGTASK As Long = 4&

Public Type N64OSTask
    TaskType As Long        ' 0xFC0
    flags As Long           ' 0xFC4
    UcodeBoot As Long       ' 0xFC8
    UcodeBootSize As Long   ' 0xFCC
    Ucode As Long           ' 0xFD0
    UcodeSize As Long       ' 0xFD4
    UcodeData As Long       ' 0xFD8
    UcodeDataSize As Long   ' 0xFDC
    DramStack As Long       ' 0xFE0
    DramStackSize As Long   ' 0xFE4
    OutputBuff As Long      ' 0xFE8
    OutputBuffSize As Long  ' 0xFEC
    dataPtr As Long         ' 0xFF0 (디스플레이/오디오 리스트 시작 주소)
    dataSize As Long        ' 0xFF4
    YieldDataPtr As Long    ' 0xFF8
    YieldDataSize As Long   ' 0xFFC
End Type

Public g_LastTask As N64OSTask
Public g_RSP_GfxCount As Long
Public g_RSP_AudCount As Long
Public g_RSP_OtherCount As Long

Public Sub RSP_Reset()
    g_RSP_GfxCount = 0
    g_RSP_AudCount = 0
    g_RSP_OtherCount = 0
End Sub

' --- SP_STATUS에서 HALT 비트가 해제될 때 호출 ---
Public Sub RSP_ExecuteTask()
    ' DMEM 0x0FC0 ~ 0x0FFF에서 OSTask 구조체(64바이트) 읽기
    g_LastTask.TaskType = ReadBE32Arr(g_SP_DMEM, &HFC0&)
    g_LastTask.flags = ReadBE32Arr(g_SP_DMEM, &HFC4&)
    g_LastTask.UcodeBoot = ReadBE32Arr(g_SP_DMEM, &HFC8&)
    g_LastTask.UcodeBootSize = ReadBE32Arr(g_SP_DMEM, &HFCC&)
    g_LastTask.Ucode = ReadBE32Arr(g_SP_DMEM, &HFD0&)
    g_LastTask.UcodeSize = ReadBE32Arr(g_SP_DMEM, &HFD4&)
    g_LastTask.UcodeData = ReadBE32Arr(g_SP_DMEM, &HFD8&)
    g_LastTask.UcodeDataSize = ReadBE32Arr(g_SP_DMEM, &HFDC&)
    g_LastTask.DramStack = ReadBE32Arr(g_SP_DMEM, &HFE0&)
    g_LastTask.DramStackSize = ReadBE32Arr(g_SP_DMEM, &HFE4&)
    g_LastTask.OutputBuff = ReadBE32Arr(g_SP_DMEM, &HFE8&)
    g_LastTask.OutputBuffSize = ReadBE32Arr(g_SP_DMEM, &HFEC&)
    g_LastTask.dataPtr = ReadBE32Arr(g_SP_DMEM, &HFF0&)
    g_LastTask.dataSize = ReadBE32Arr(g_SP_DMEM, &HFF4&)
    g_LastTask.YieldDataPtr = ReadBE32Arr(g_SP_DMEM, &HFF8&)
    g_LastTask.YieldDataSize = ReadBE32Arr(g_SP_DMEM, &HFFC&)

    Select Case g_LastTask.TaskType
        
        
        Case M_GFXTASK
            g_RSP_GfxCount = g_RSP_GfxCount + 1
            F3D_ProcessDisplayList g_LastTask.dataPtr

            ' SP 완료(HALT | BROKE | SIG2=TASKDONE, Yield 클리어) + DP 인터럽트
            g_SP_Status = (g_SP_Status And (Not &H180&)) Or &H203&
            If (g_SP_Status And &H40&) <> 0 Then MI_SetInterrupt MI_INTR_SP
            MI_SetInterrupt MI_INTR_DP
            
         If g_RSP_GfxCount <= 3 Then
                Debug.Print "[GFX #" & g_RSP_GfxCount & "] DL=" & Hex32(g_LastTask.dataPtr) & _
                            " Tri=" & g_F3D_TriCount & " VI_Org=" & Hex32(g_VI_Origin)
         End If
            
        Case M_AUDTASK
            g_RSP_AudCount = g_RSP_AudCount + 1
            AudioHLE_ProcessList g_LastTask.dataPtr, g_LastTask.dataSize

            g_SP_Status = (g_SP_Status And (Not &H180&)) Or &H203&
            If (g_SP_Status And &H40&) <> 0 Then MI_SetInterrupt MI_INTR_SP
        Case Else
            g_RSP_OtherCount = g_RSP_OtherCount + 1
            If g_RSP_OtherCount <= 5 Then
                Debug.Print "[RSP OTHER #" & g_RSP_OtherCount & "] Type=" & Hex32(g_LastTask.TaskType) & _
                            " DataPtr=" & Hex32(g_LastTask.dataPtr) & _
                            " SP_Mem=" & Hex32(g_SP_MemAddr) & _
                            " SP_Dram=" & Hex32(g_SP_DramAddr)
            End If
            g_SP_Status = (g_SP_Status And (Not &H180&)) Or &H203&
            If (g_SP_Status And &H40&) <> 0 Then MI_SetInterrupt MI_INTR_SP
            MI_SetInterrupt MI_INTR_DP
    End Select
End Sub

' --- 4단계 검증용: 최초 2회 GFX 태스크의 Fast3D 디스플레이 리스트 덤프 ---
Private Sub HandleGfxTask_Stage4()
    Dim i As Long
    Dim dlAddr As Long
    Dim w0 As Long, w1 As Long, cmd As Long

    If g_RSP_GfxCount > 2 Then Exit Sub

    dlAddr = g_LastTask.dataPtr
    Debug.Print "=== [RSP] GFX 태스크 #" & g_RSP_GfxCount & _
                " | Ucode=" & Hex32(g_LastTask.Ucode) & _
                " | DL=" & Hex32(dlAddr) & _
                " | VI_Origin=" & Hex32(g_VI_Origin) & " ==="

    For i = 0 To 9
        w0 = MemRead32(dlAddr + i * 8)
        w1 = MemRead32(dlAddr + i * 8 + 4)
        cmd = SRL32(w0, 24)
        Debug.Print "  [" & i & "] " & Hex32(w0) & " " & Hex32(w1) & "  (" & Fast3DOpName(cmd) & ")"
        If cmd = &HB8& Then Exit For ' G_ENDDL
    Next i
End Sub

Private Function Fast3DOpName(ByVal op As Long) As String
    Select Case op
        Case &H0&:  Fast3DOpName = "G_SPNOOP"
        Case &H1&:  Fast3DOpName = "G_MTX"
        Case &H3&:  Fast3DOpName = "G_MOVEMEM"
        Case &H4&:  Fast3DOpName = "G_VTX"
        Case &H6&:  Fast3DOpName = "G_DL (SubList)"
        Case &HB6&: Fast3DOpName = "G_CLEARGEOMETRYMODE"
        Case &HB7&: Fast3DOpName = "G_SETGEOMETRYMODE"
        Case &HB8&: Fast3DOpName = "G_ENDDL"
        Case &HB9&: Fast3DOpName = "G_SETOTHERMODE_L"
        Case &HBA&: Fast3DOpName = "G_SETOTHERMODE_H"
        Case &HBB&: Fast3DOpName = "G_TEXTURE"
        Case &HBC&: Fast3DOpName = "G_MOVEWORD"
        Case &HBD&: Fast3DOpName = "G_POPMTX"
        Case &HBF&: Fast3DOpName = "G_TRI1"
        Case &HE6&: Fast3DOpName = "G_RDPLOADSYNC"
        Case &HE7&: Fast3DOpName = "G_RDPPIPESYNC"
        Case &HE8&: Fast3DOpName = "G_RDPTILESYNC"
        Case &HE9&: Fast3DOpName = "G_RDPFULLSYNC"
        Case &HED&: Fast3DOpName = "G_SETSCISSOR"
        Case &HF5&: Fast3DOpName = "G_SETTILE"
        Case &HF6&: Fast3DOpName = "G_FILLRECT"
        Case &HF7&: Fast3DOpName = "G_SETFILLCOLOR"
        Case &HFC&: Fast3DOpName = "G_SETCOMBINE"
        Case &HFD&: Fast3DOpName = "G_SETTIMG"
        Case &HFE&: Fast3DOpName = "G_SETZIMG"
        Case &HFF&: Fast3DOpName = "G_SETCIMG"
        Case Else:  Fast3DOpName = "OP_0x" & right$("0" & Hex$(op), 2)
    End Select
End Function

