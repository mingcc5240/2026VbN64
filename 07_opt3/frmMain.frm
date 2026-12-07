VERSION 5.00
Begin VB.Form frmMain 
   Caption         =   "VB6-N64 Emulator"
   ClientHeight    =   7200
   ClientLeft      =   165
   ClientTop       =   810
   ClientWidth     =   9600
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   OLEDropMode     =   1  '수동
   ScaleHeight     =   480
   ScaleMode       =   3  '픽셀
   ScaleWidth      =   640
   StartUpPosition =   2  '화면 가운데
   Begin VB.PictureBox picScreen 
      BackColor       =   &H00000000&
      BorderStyle     =   0  '없음
      ClipControls    =   0   'False
      Height          =   7200
      Left            =   0
      OLEDropMode     =   1  '수동
      ScaleHeight     =   480
      ScaleMode       =   3  '픽셀
      ScaleWidth      =   640
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   0
      Width           =   9600
   End
   Begin VB.Menu mnuFile 
      Caption         =   "파일(&F)"
      Begin VB.Menu mnuOpenRom 
         Caption         =   "롬 파일 열기(&O)..."
         Shortcut        =   ^O
      End
      Begin VB.Menu mnuReset 
         Caption         =   "소프트 리셋(&R)"
         Shortcut        =   ^R
      End
      Begin VB.Menu mnuPause 
         Caption         =   "일시정지(&P)"
         Shortcut        =   {F5}
      End
      Begin VB.Menu mnuSep1 
         Caption         =   "-"
      End
      Begin VB.Menu mnuExit 
         Caption         =   "종료(&X)"
      End
   End
   Begin VB.Menu mnuState 
      Caption         =   "스테이트(&S)"
      Begin VB.Menu mnuStateSave 
         Caption         =   "현재 슬롯 저장 (F9)"
      End
      Begin VB.Menu mnuStateLoad 
         Caption         =   "현재 슬롯 로드 (F10)"
      End
      Begin VB.Menu mnuStateNext 
         Caption         =   "다음 슬롯 전환 (F11)"
      End
      Begin VB.Menu mnuSepState 
         Caption         =   "-"
      End
      Begin VB.Menu mnuSlot 
         Caption         =   "슬롯 0 (.st0)"
         Checked         =   -1  'True
         Index           =   0
      End
      Begin VB.Menu mnuSlot 
         Caption         =   "슬롯 1 (.st1)"
         Index           =   1
      End
      Begin VB.Menu mnuSlot 
         Caption         =   "슬롯 2 (.st2)"
         Index           =   2
      End
      Begin VB.Menu mnuSlot 
         Caption         =   "슬롯 3 (.st3)"
         Index           =   3
      End
      Begin VB.Menu mnuSlot 
         Caption         =   "슬롯 4 (.st4)"
         Index           =   4
      End
      Begin VB.Menu mnuSlot 
         Caption         =   "슬롯 5 (.st5)"
         Index           =   5
      End
      Begin VB.Menu mnuSlot 
         Caption         =   "슬롯 6 (.st6)"
         Index           =   6
      End
      Begin VB.Menu mnuSlot 
         Caption         =   "슬롯 7 (.st7)"
         Index           =   7
      End
      Begin VB.Menu mnuSlot 
         Caption         =   "슬롯 8 (.st8)"
         Index           =   8
      End
      Begin VB.Menu mnuSlot 
         Caption         =   "슬롯 9 (.st9)"
         Index           =   9
      End
   End
   Begin VB.Menu mnuScreen 
      Caption         =   "화면(&V)"
      Begin VB.Menu mnuRes 
         Caption         =   "640 x 480 (1)"
         Checked         =   -1  'True
         Index           =   0
      End
      Begin VB.Menu mnuRes 
         Caption         =   "800 x 600 (2)"
         Index           =   1
      End
      Begin VB.Menu mnuRes 
         Caption         =   "1024 x 768 (3)"
         Index           =   2
      End
      Begin VB.Menu mnuRes 
         Caption         =   "1280 x 960 (4)"
         Index           =   3
      End
      Begin VB.Menu mnuSep2 
         Caption         =   "-"
      End
      Begin VB.Menu mnuLimitFPS 
         Caption         =   "60 FPS 제한 (F1)"
         Checked         =   -1  'True
      End
   End
   Begin VB.Menu mnuAudio 
      Caption         =   "오디오(&A)"
      Begin VB.Menu mnuMute 
         Caption         =   "음소거 (F2)"
      End
   End
   Begin VB.Menu mnuDebugMenu 
      Caption         =   "디버그(&D)"
      Begin VB.Menu mnuShowDebug 
         Caption         =   "디버거 창 열기/닫기 (F4)"
      End
      Begin VB.Menu mnuDumpDL 
         Caption         =   "현재 프레임 후반부 DL 덤프 (F3)"
      End
   End
End
Attribute VB_Name = "frmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Type OPENFILENAME
    lStructSize As Long
    hwndOwner As Long
    hInstance As Long
    lpstrFilter As String
    lpstrCustomFilter As String
    nMaxCustFilter As Long
    nFilterIndex As Long
    lpstrFile As String
    nMaxFile As Long
    lpstrFileTitle As String
    nMaxFileTitle As Long
    lpstrInitialDir As String
    lpstrTitle As String
    flags As Long
    nFileOffset As Integer
    nFileExtension As Integer
    lpstrDefExt As String
    lCustData As Long
    lpfnHook As Long
    lpTemplateName As String
End Type

Private Declare Function GetOpenFileNameA Lib "comdlg32.dll" (ByRef pOpenfilename As OPENFILENAME) As Long

Private Const OFN_FILEMUSTEXIST As Long = &H1000&
Private Const OFN_HIDEREADONLY As Long = &H4&
Private Const OFN_NOCHANGEDIR As Long = &H8&

Public Sub SetClientResolution(ByVal reqW As Long, ByVal reqH As Long, ByVal menuIdx As Long)
    Dim dxTwips As Long, dyTwips As Long
    Dim i As Long

    If Me.WindowState <> vbNormal Then Me.WindowState = vbNormal

    dxTwips = Me.width - (Me.ScaleWidth * Screen.TwipsPerPixelX)
    dyTwips = Me.height - (Me.ScaleHeight * Screen.TwipsPerPixelY)

    Me.width = (reqW * Screen.TwipsPerPixelX) + dxTwips
    Me.height = (reqH * Screen.TwipsPerPixelY) + dyTwips

    picScreen.Move 0, 0, Me.ScaleWidth, Me.ScaleHeight
   ' GL_Resize picScreen.ScaleWidth, picScreen.ScaleHeight
    If g_WGL_HRC <> 0 Then GL_Resize picScreen.ScaleWidth, picScreen.ScaleHeight
    For i = 0 To 3
        mnuRes(i).Checked = (i = menuIdx)
    Next i
End Sub

Public Sub UpdateSlotMenuChecks()
    Dim i As Long
    For i = 0 To 9
        mnuSlot(i).Checked = (i = g_SaveSlot)
    Next i
End Sub

Private Function ShowRomOpenDialog() As String
    Dim ofn As OPENFILENAME
    Dim buf As String, nulPos As Long

    buf = String$(260, vbNullChar)
    ofn.lStructSize = Len(ofn)
    ofn.hwndOwner = Me.hWnd
    ofn.hInstance = App.hInstance
    ofn.lpstrFilter = "N64 ROM (*.z64;*.v64;*.n64)" & vbNullChar & "*.z64;*.v64;*.n64" & vbNullChar & _
                      "모든 파일 (*.*)" & vbNullChar & "*.*" & vbNullChar & vbNullChar
    ofn.nFilterIndex = 1
    ofn.lpstrFile = buf
    ofn.nMaxFile = 260
    ofn.lpstrInitialDir = App.path
    ofn.lpstrTitle = "N64 롬 파일 선택"
    ofn.flags = OFN_FILEMUSTEXIST Or OFN_HIDEREADONLY Or OFN_NOCHANGEDIR

    If GetOpenFileNameA(ofn) <> 0 Then
        nulPos = InStr(ofn.lpstrFile, vbNullChar)
        If nulPos > 1 Then ShowRomOpenDialog = left$(ofn.lpstrFile, nulPos - 1)
    End If
End Function

Private Sub HandleDroppedFiles(ByVal Data As DataObject)
    Dim path As String, ext As String
    If Not Data.GetFormat(vbCFFiles) Then Exit Sub
    If Data.Files.count < 1 Then Exit Sub

    path = Data.Files(1)
    ext = LCase$(right$(path, 4))
    If ext = ".z64" Or ext = ".v64" Or ext = ".n64" Then
        Input_ClearKeys
        If Emu_LoadAndBootRom(path) Then
            g_EmuPaused = False
            mnuPause.Checked = False
        End If
    End If
End Sub

Private Sub Form_OLEDragDrop(Data As DataObject, Effect As Long, Button As Integer, Shift As Integer, x As Single, y As Single)
    HandleDroppedFiles Data
End Sub

Private Sub picScreen_OLEDragDrop(Data As DataObject, Effect As Long, Button As Integer, Shift As Integer, x As Single, y As Single)
    HandleDroppedFiles Data
End Sub

Private Sub Form_Deactivate()
    Input_ClearKeys
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    Select Case KeyCode
        Case vbKeyEscape
            g_AppRunning = False
        Case vbKeyF1
            mnuLimitFPS_Click
        Case vbKeyF2
            mnuMute_Click
        Case vbKeyF3
            mnuDumpDL_Click
        Case vbKeyF4
            mnuShowDebug_Click
        Case vbKeyF9
            mnuStateSave_Click
        Case vbKeyF10
            mnuStateLoad_Click
        Case vbKeyF11
            mnuStateNext_Click
        Case vbKey1
            SetClientResolution 640, 480, 0
        Case vbKey2
            SetClientResolution 800, 600, 1
        Case vbKey3
            SetClientResolution 1024, 768, 2
        Case vbKey4
            SetClientResolution 1280, 960, 3
        Case Else
            Input_HandleVBKey CLng(KeyCode), True
    End Select
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
    Input_HandleVBKey CLng(KeyCode), False
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    g_AppRunning = False
End Sub

Private Sub Form_Resize()
    If Me.WindowState = vbMinimized Then Exit Sub
    If Me.ScaleWidth > 0 And Me.ScaleHeight > 0 Then
        picScreen.Move 0, 0, Me.ScaleWidth, Me.ScaleHeight
        If g_WGL_HRC <> 0 Then
            GL_Resize picScreen.ScaleWidth, picScreen.ScaleHeight
        End If
    End If
End Sub

Private Sub mnuOpenRom_Click()
    Dim path As String
    Dim prevPaused As Boolean
    prevPaused = g_EmuPaused
    g_EmuPaused = True
    Input_ClearKeys

    path = ShowRomOpenDialog()
    If Len(path) > 0 Then
        If Emu_LoadAndBootRom(path) Then
            g_EmuPaused = False
            mnuPause.Checked = False
            Exit Sub
        End If
    End If

    g_EmuPaused = prevPaused
    g_ResetFramePacing = True
End Sub

Private Sub mnuReset_Click()
    If Len(g_CurrentRomPath) > 0 Then
        Emu_LoadAndBootRom g_CurrentRomPath
        g_EmuPaused = False
        mnuPause.Checked = False
    End If
End Sub

Private Sub mnuPause_Click()
    Emu_TogglePause
End Sub

Private Sub mnuExit_Click()
    g_AppRunning = False
End Sub

Private Sub mnuStateSave_Click()
    Emu_SaveStateSlot
End Sub

Private Sub mnuStateLoad_Click()
    Emu_LoadStateSlot
End Sub

Private Sub mnuStateNext_Click()
    Emu_CycleSaveSlot
End Sub

Private Sub mnuSlot_Click(Index As Integer)
    Emu_SelectSaveSlot CLng(Index)
End Sub

Private Sub mnuRes_Click(Index As Integer)
    Select Case Index
        Case 0: SetClientResolution 640, 480, 0
        Case 1: SetClientResolution 800, 600, 1
        Case 2: SetClientResolution 1024, 768, 2
        Case 3: SetClientResolution 1280, 960, 3
    End Select
End Sub

Private Sub mnuLimitFPS_Click()
    g_Limit60FPS = Not g_Limit60FPS
    mnuLimitFPS.Checked = g_Limit60FPS
    g_ResetFramePacing = True
End Sub

Private Sub mnuMute_Click()
    g_AudioMuted = Not g_AudioMuted
    mnuMute.Checked = g_AudioMuted
    If g_AudioMuted Then SDL2_ClearQueuedAudio
End Sub

Private Sub mnuShowDebug_Click()
    If g_DebugOpen Then
        g_DebugOpen = False
        Unload frmDebug
    Else
        g_DebugOpen = True
        frmDebug.Show vbModeless
    End If
    mnuShowDebug.Checked = g_DebugOpen
End Sub

Private Sub mnuDumpDL_Click()
    'g_DumpNextDL = True
    'Emu_SetStatusMessage "DL 덤프 예약 (dl_dump.txt)", 1500
    Emu_DumpDebugReport
End Sub
