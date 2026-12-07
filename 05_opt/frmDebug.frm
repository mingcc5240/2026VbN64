VERSION 5.00
Begin VB.Form frmDebug 
   BorderStyle     =   1  '단일 고정
   Caption         =   "VB6-N64 Advanced Debugger (F3 리포트 / F4 토글 / F5 일시정지)"
   ClientHeight    =   8775
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   12795
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   8775
   ScaleWidth      =   12795
   StartUpPosition =   3  'Windows 기본값
   Begin VB.CommandButton cmdPause 
      Caption         =   "일시정지"
      Height          =   330
      Left            =   120
      TabIndex        =   0
      Top             =   90
      Width           =   1050
   End
   Begin VB.CommandButton cmdStep1 
      Caption         =   "1명령(F7)"
      Height          =   330
      Left            =   1230
      TabIndex        =   1
      Top             =   90
      Width           =   960
   End
   Begin VB.CommandButton cmdStep10 
      Caption         =   "10명령"
      Height          =   330
      Left            =   2250
      TabIndex        =   2
      Top             =   90
      Width           =   780
   End
   Begin VB.CommandButton cmdStepFrame 
      Caption         =   "1프레임"
      Height          =   330
      Left            =   3090
      TabIndex        =   3
      Top             =   90
      Width           =   870
   End
   Begin VB.TextBox txtBP 
      BeginProperty Font 
         Name            =   "굴림체"
         Size            =   9
         Charset         =   129
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   4590
      TabIndex        =   4
      Text            =   "0x80246000"
      Top             =   105
      Width           =   1260
   End
   Begin VB.CheckBox chkBP 
      Caption         =   "BP 활성"
      Height          =   255
      Left            =   5910
      TabIndex        =   5
      Top             =   135
      Width           =   930
   End
   Begin VB.CheckBox chkBreakUnk 
      Caption         =   "Unk 정지"
      BeginProperty Font 
         Name            =   "굴림"
         Size            =   8.25
         Charset         =   129
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   6900
      TabIndex        =   6
      Top             =   135
      Width           =   1020
   End
   Begin VB.CheckBox chkAuto 
      Caption         =   "자동 갱신"
      Height          =   255
      Left            =   7980
      TabIndex        =   7
      Top             =   135
      Value           =   1  '확인
      Width           =   960
   End
   Begin VB.CommandButton cmdRefresh 
      Caption         =   "새로고침"
      Height          =   330
      Left            =   9000
      TabIndex        =   8
      Top             =   90
      Width           =   870
   End
   Begin VB.CommandButton cmdDumpDL 
      Caption         =   "DL 덤프"
      Height          =   330
      Left            =   9930
      TabIndex        =   9
      Top             =   90
      Width           =   1020
   End
   Begin VB.CommandButton cmdSaveReport 
      Caption         =   "리포트 저장(F3)"
      Height          =   330
      Left            =   11010
      TabIndex        =   55
      Top             =   90
      Width           =   1470
   End
   Begin VB.CommandButton cmdTab 
      Caption         =   "1. 시스템 / VRAM / 오버라이드"
      BeginProperty Font 
         Name            =   "굴림"
         Size            =   8.25
         Charset         =   129
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Index           =   0
      Left            =   120
      TabIndex        =   10
      Top             =   495
      Width           =   2430
   End
   Begin VB.CommandButton cmdTab 
      Caption         =   "2. MIPS 역어셈블리"
      Height          =   345
      Index           =   1
      Left            =   2595
      TabIndex        =   11
      Top             =   495
      Width           =   2430
   End
   Begin VB.CommandButton cmdTab 
      Caption         =   "3. GPR / COP0 / FPU"
      Height          =   345
      Index           =   2
      Left            =   5070
      TabIndex        =   12
      Top             =   495
      Width           =   2430
   End
   Begin VB.CommandButton cmdTab 
      Caption         =   "4. TLB / 메모리 덤프"
      Height          =   345
      Index           =   3
      Left            =   7545
      TabIndex        =   13
      Top             =   495
      Width           =   2430
   End
   Begin VB.CommandButton cmdTab 
      Caption         =   "5. HW / 예외 / 미구현 진단"
      Height          =   345
      Index           =   4
      Left            =   10020
      TabIndex        =   14
      Top             =   495
      Width           =   2460
   End
   Begin VB.Frame fraTab 
      BorderStyle     =   0  '없음
      Height          =   7110
      Index           =   0
      Left            =   120
      TabIndex        =   15
      Top             =   900
      Width           =   12360
      Begin VB.ComboBox cboView 
         Height          =   300
         Left            =   0
         Style           =   2  '드롭다운 목록
         TabIndex        =   16
         Top             =   60
         Width           =   6000
      End
      Begin VB.PictureBox picVram 
         AutoRedraw      =   -1  'True
         BackColor       =   &H00000000&
         Height          =   5640
         Left            =   0
         ScaleHeight     =   372
         ScaleMode       =   3  '픽셀
         ScaleWidth      =   396
         TabIndex        =   17
         Top             =   450
         Width           =   6000
      End
      Begin VB.ComboBox cboJpegDiv 
         Height          =   300
         Left            =   0
         Style           =   2  '드롭다운 목록
         TabIndex        =   18
         Top             =   6210
         Width           =   960
      End
      Begin VB.CheckBox chkJpegAAN 
         Caption         =   "JPEG AAN"
         Height          =   255
         Left            =   1050
         TabIndex        =   19
         Top             =   6240
         Width           =   1200
      End
      Begin VB.ComboBox cboUcodeOvr 
         Height          =   300
         Left            =   3030
         Style           =   2  '드롭다운 목록
         TabIndex        =   56
         Top             =   6210
         Width           =   2970
      End
      Begin VB.ComboBox cboAbiOvr 
         Height          =   300
         Left            =   840
         Style           =   2  '드롭다운 목록
         TabIndex        =   57
         Top             =   6630
         Width           =   2100
      End
      Begin VB.ComboBox cboStepOvr 
         Height          =   300
         Left            =   4020
         Style           =   2  '드롭다운 목록
         TabIndex        =   58
         Top             =   6630
         Width           =   1980
      End
      Begin VB.TextBox txtInfo 
         BeginProperty Font 
            Name            =   "굴림체"
            Size            =   9
            Charset         =   129
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   6930
         Left            =   6240
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         ScrollBars      =   3  '양방향
         TabIndex        =   20
         Top             =   0
         Width           =   6240
      End
      Begin VB.Label lblUcodeOvr 
         Caption         =   "uCode:"
         Height          =   240
         Left            =   2340
         TabIndex        =   59
         Top             =   6255
         Width           =   660
      End
      Begin VB.Label lblAbiOvr 
         Caption         =   "Aud ABI:"
         Height          =   240
         Left            =   0
         TabIndex        =   60
         Top             =   6675
         Width           =   780
      End
      Begin VB.Label lblStepOvr 
         Caption         =   "CPU Step:"
         Height          =   240
         Left            =   3090
         TabIndex        =   61
         Top             =   6675
         Width           =   900
      End
   End
   Begin VB.Frame fraTab 
      BorderStyle     =   0  '없음
      Height          =   7110
      Index           =   1
      Left            =   120
      TabIndex        =   21
      Top             =   900
      Visible         =   0   'False
      Width           =   12360
      Begin VB.TextBox txtDisAddr 
         BeginProperty Font 
            Name            =   "굴림체"
            Size            =   9
            Charset         =   129
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   990
         TabIndex        =   22
         Text            =   "0x80246000"
         Top             =   60
         Width           =   1500
      End
      Begin VB.CommandButton cmdDisGo 
         Caption         =   "이동"
         Height          =   300
         Left            =   2580
         TabIndex        =   23
         Top             =   60
         Width           =   840
      End
      Begin VB.CommandButton cmdDisPC 
         Caption         =   "현재 PC로"
         Height          =   300
         Left            =   3480
         TabIndex        =   24
         Top             =   60
         Width           =   1140
      End
      Begin VB.CheckBox chkFollowPC 
         Caption         =   "PC 자동 추적"
         Height          =   255
         Left            =   4740
         TabIndex        =   25
         Top             =   90
         Value           =   1  '확인
         Width           =   1440
      End
      Begin VB.CommandButton cmdSetSelBP 
         Caption         =   "선택 줄 BP 토글"
         Height          =   300
         Left            =   6300
         TabIndex        =   26
         Top             =   60
         Width           =   1860
      End
      Begin VB.ListBox lstDisasm 
         BeginProperty Font 
            Name            =   "굴림체"
            Size            =   9
            Charset         =   129
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   6540
         IntegralHeight  =   0   'False
         Left            =   0
         TabIndex        =   27
         Top             =   450
         Width           =   7800
      End
      Begin VB.TextBox txtQuickReg 
         BeginProperty Font 
            Name            =   "굴림체"
            Size            =   9
            Charset         =   129
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   6540
         Left            =   7920
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         ScrollBars      =   3  '양방향
         TabIndex        =   28
         Top             =   450
         Width           =   4440
      End
      Begin VB.Label lblDisAddr 
         Caption         =   "시작 주소:"
         Height          =   240
         Left            =   0
         TabIndex        =   29
         Top             =   105
         Width           =   960
      End
      Begin VB.Label lblDisHint 
         Caption         =   "(항목 더블클릭으로 브레이크포인트 설정)"
         Height          =   240
         Left            =   8280
         TabIndex        =   30
         Top             =   105
         Width           =   4080
      End
   End
   Begin VB.Frame fraTab 
      BorderStyle     =   0  '없음
      Height          =   7110
      Index           =   2
      Left            =   120
      TabIndex        =   31
      Top             =   900
      Visible         =   0   'False
      Width           =   12360
      Begin VB.TextBox txtGPR 
         BeginProperty Font 
            Name            =   "굴림체"
            Size            =   9
            Charset         =   129
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   6930
         Left            =   0
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         ScrollBars      =   3  '양방향
         TabIndex        =   32
         Top             =   60
         Width           =   4440
      End
      Begin VB.TextBox txtCOP0 
         BeginProperty Font 
            Name            =   "굴림체"
            Size            =   9
            Charset         =   129
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   6930
         Left            =   4560
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         ScrollBars      =   3  '양방향
         TabIndex        =   33
         Top             =   60
         Width           =   3480
      End
      Begin VB.TextBox txtFPU 
         BeginProperty Font 
            Name            =   "굴림체"
            Size            =   9
            Charset         =   129
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   6930
         Left            =   8160
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         ScrollBars      =   3  '양방향
         TabIndex        =   34
         Top             =   60
         Width           =   4200
      End
   End
   Begin VB.Frame fraTab 
      BorderStyle     =   0  '없음
      Height          =   7110
      Index           =   3
      Left            =   120
      TabIndex        =   35
      Top             =   900
      Visible         =   0   'False
      Width           =   12360
      Begin VB.TextBox txtTLB 
         BeginProperty Font 
            Name            =   "굴림체"
            Size            =   9
            Charset         =   129
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2850
         Left            =   0
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         ScrollBars      =   3  '양방향
         TabIndex        =   36
         Top             =   300
         Width           =   12360
      End
      Begin VB.TextBox txtMemAddr 
         BeginProperty Font 
            Name            =   "굴림체"
            Size            =   9
            Charset         =   129
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   1020
         TabIndex        =   37
         Text            =   "0x80000300"
         Top             =   3255
         Width           =   1560
      End
      Begin VB.CommandButton cmdMemGo 
         Caption         =   "조회"
         Height          =   300
         Left            =   2670
         TabIndex        =   38
         Top             =   3255
         Width           =   780
      End
      Begin VB.CommandButton cmdMemPreset 
         Caption         =   "OS변수"
         Height          =   300
         Index           =   0
         Left            =   3600
         TabIndex        =   39
         Top             =   3255
         Width           =   1080
      End
      Begin VB.CommandButton cmdMemPreset 
         Caption         =   "DMEM"
         Height          =   300
         Index           =   1
         Left            =   4740
         TabIndex        =   40
         Top             =   3255
         Width           =   960
      End
      Begin VB.CommandButton cmdMemPreset 
         Caption         =   "PIF RAM"
         Height          =   300
         Index           =   2
         Left            =   5760
         TabIndex        =   41
         Top             =   3255
         Width           =   1020
      End
      Begin VB.CommandButton cmdMemPreset 
         Caption         =   "현재 $sp"
         Height          =   300
         Index           =   3
         Left            =   6840
         TabIndex        =   42
         Top             =   3255
         Width           =   1080
      End
      Begin VB.CommandButton cmdMemPreset 
         Caption         =   "현재 PC"
         Height          =   300
         Index           =   4
         Left            =   7980
         TabIndex        =   43
         Top             =   3255
         Width           =   1080
      End
      Begin VB.CommandButton cmdMemPrev 
         Caption         =   "◀ -256B"
         Height          =   300
         Left            =   9480
         TabIndex        =   44
         Top             =   3255
         Width           =   1380
      End
      Begin VB.CommandButton cmdMemNext 
         Caption         =   "+256B ▶"
         Height          =   300
         Left            =   10920
         TabIndex        =   45
         Top             =   3255
         Width           =   1440
      End
      Begin VB.TextBox txtMemDump 
         BeginProperty Font 
            Name            =   "굴림체"
            Size            =   9
            Charset         =   129
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3345
         Left            =   0
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         ScrollBars      =   3  '양방향
         TabIndex        =   46
         Top             =   3645
         Width           =   12360
      End
      Begin VB.Label lblTLB 
         Caption         =   "VR4300 TLB 32엔트리 매핑 테이블 (활성 엔트리 표시)"
         Height          =   240
         Left            =   0
         TabIndex        =   47
         Top             =   30
         Width           =   6000
      End
      Begin VB.Label lblMem 
         Caption         =   "메모리 주소:"
         Height          =   240
         Left            =   0
         TabIndex        =   48
         Top             =   3300
         Width           =   1020
      End
   End
   Begin VB.Frame fraTab 
      BorderStyle     =   0  '없음
      Height          =   7110
      Index           =   4
      Left            =   120
      TabIndex        =   49
      Top             =   900
      Visible         =   0   'False
      Width           =   12360
      Begin VB.TextBox txtHW 
         BeginProperty Font 
            Name            =   "굴림체"
            Size            =   9
            Charset         =   129
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   6930
         Left            =   0
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         ScrollBars      =   3  '양방향
         TabIndex        =   50
         Top             =   60
         Width           =   5640
      End
      Begin VB.TextBox txtUnkLog 
         BeginProperty Font 
            Name            =   "굴림체"
            Size            =   9
            Charset         =   129
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   6390
         Left            =   5760
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         ScrollBars      =   3  '양방향
         TabIndex        =   51
         Top             =   60
         Width           =   6600
      End
      Begin VB.CommandButton cmdClearUnk 
         Caption         =   "진단 로그 비우기"
         Height          =   345
         Left            =   5760
         TabIndex        =   52
         Top             =   6570
         Width           =   2040
      End
      Begin VB.CommandButton cmdCopyUnk 
         Caption         =   "진단 로그 복사"
         Height          =   345
         Left            =   7920
         TabIndex        =   62
         Top             =   6570
         Width           =   2160
      End
      Begin VB.CommandButton cmdSaveReportTab 
         Caption         =   "전체 리포트 저장(F3)"
         Height          =   345
         Left            =   10200
         TabIndex        =   63
         Top             =   6570
         Width           =   2160
      End
   End
   Begin VB.Label lblBP 
      Caption         =   "BP PC:"
      Height          =   240
      Left            =   4050
      TabIndex        =   53
      Top             =   150
      Width           =   510
   End
   Begin VB.Label lblStatus 
      Caption         =   "상태: 준비"
      Height          =   270
      Left            =   240
      TabIndex        =   54
      Top             =   8280
      Width           =   12360
   End
End
Attribute VB_Name = "frmDebug"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Type BITMAPINFOHEADER
    biSize As Long
    biWidth As Long
    biHeight As Long
    biPlanes As Integer
    biBitCount As Integer
    biCompression As Long
    biSizeImage As Long
    biXPelsPerMeter As Long
    biYPelsPerMeter As Long
    biClrUsed As Long
    biClrImportant As Long
End Type

Private Declare Function StretchDIBits Lib "gdi32.dll" ( _
    ByVal hdc As Long, ByVal x As Long, ByVal y As Long, _
    ByVal dx As Long, ByVal dy As Long, ByVal SrcX As Long, ByVal SrcY As Long, _
    ByVal wSrcWidth As Long, ByVal wSrcHeight As Long, ByRef lpBits As Any, _
    ByRef lpBitsInfo As BITMAPINFOHEADER, ByVal wUsage As Long, ByVal dwRop As Long) As Long

Private Const DIB_RGB_COLORS As Long = 0&
Private Const SRCCOPY As Long = &HCC0020
Private Const DISASM_ROWS As Long = 32

Private m_Init As Boolean
Private m_ActiveTab As Long
Private m_PreviewBuf() As Byte
Private m_DisasmBase As Long
Private m_DisasmAddrs(0 To DISASM_ROWS - 1) As Long
Private m_MemBase As Long
Private m_CustomStatusUntil As Long

Public Sub SetStatusText(ByVal msg As String, Optional ByVal holdMs As Long = 3000&)
    lblStatus.Caption = msg
    m_CustomStatusUntil = SDL2_GetTicks() + holdMs
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    Select Case KeyCode
        Case vbKeyF3
            Emu_DumpDebugReport
            KeyCode = 0
        Case vbKeyF4
            Unload Me
            KeyCode = 0
        Case vbKeyF5
            Emu_TogglePause
            RefreshDebugView
            KeyCode = 0
        Case vbKeyF7
            Emu_StepInstructions 1&
            RefreshDebugView
            KeyCode = 0
        Case vbKeyF8
            Emu_StepOneFrame
            RefreshDebugView
            KeyCode = 0
    End Select
End Sub

Private Sub Form_Load()
    m_Init = True
    m_ActiveTab = 0
    m_DisasmBase = g_PC
    m_MemBase = &H80000300

    cboView.Clear
    cboView.AddItem "0: 현재 바인딩 텍스처 + TLUT 팔레트 (256x256)"
    cboView.AddItem "1: S2DEX2 / JPEG 프리렌더 배경 (320x240)"
    cboView.AddItem "2: RDRAM 프레임버퍼 (VI_Origin 320x240)"
    cboView.AddItem "3: 원시 TMEM 4KB 덤프 (64x32 RGBA16)"
    cboView.ListIndex = 1

    cboJpegDiv.Clear
    cboJpegDiv.AddItem "÷1"
    cboJpegDiv.AddItem "÷4"
    cboJpegDiv.AddItem "÷8"
    cboJpegDiv.AddItem "÷16"
    cboJpegDiv.AddItem "÷32"
    cboJpegDiv.AddItem "÷64"
    Select Case CLng(g_JpegDiv)
        Case 1:  cboJpegDiv.ListIndex = 0
        Case 4:  cboJpegDiv.ListIndex = 1
        Case 8:  cboJpegDiv.ListIndex = 2
        Case 32: cboJpegDiv.ListIndex = 4
        Case 64: cboJpegDiv.ListIndex = 5
        Case Else: cboJpegDiv.ListIndex = 3
    End Select

    ' 신규 게임 테스트용 실시간 오버라이드 콤보박스
    cboUcodeOvr.Clear
    cboUcodeOvr.AddItem "자동 감지"
    cboUcodeOvr.AddItem "강제: F3D (GBI0)"
    cboUcodeOvr.AddItem "강제: F3DEX (GBI1)"
    cboUcodeOvr.AddItem "강제: F3DEX2 (GBI2)"
    cboUcodeOvr.AddItem "강제: F3DWRUS"
    If g_GfxUcodeOverride >= 0& And g_GfxUcodeOverride <= 3& Then
        cboUcodeOvr.ListIndex = g_GfxUcodeOverride + 1&
    Else
        cboUcodeOvr.ListIndex = 0
    End If

    cboAbiOvr.Clear
    cboAbiOvr.AddItem "자동 감지"
    cboAbiOvr.AddItem "강제: ABI1"
    cboAbiOvr.AddItem "강제: ABI2 (Nead)"
    If g_AudABIOverride = AUD_ABI_1 Then
        cboAbiOvr.ListIndex = 1
    ElseIf g_AudABIOverride = AUD_ABI_2 Then
        cboAbiOvr.ListIndex = 2
    Else
        cboAbiOvr.ListIndex = 0
    End If

    cboStepOvr.Clear
    cboStepOvr.AddItem "자동"
    cboStepOvr.AddItem "강제: +1"
    cboStepOvr.AddItem "강제: +2"
    cboStepOvr.AddItem "강제: +3"
    cboStepOvr.AddItem "강제: +4"
    If g_CpuCountStepOverride >= 1& And g_CpuCountStepOverride <= 4& Then
        cboStepOvr.ListIndex = g_CpuCountStepOverride
    Else
        cboStepOvr.ListIndex = 0
    End If

    If g_JpegUseAAN Then chkJpegAAN.Value = 1 Else chkJpegAAN.Value = 0
    If g_BP_Enabled Then chkBP.Value = 1 Else chkBP.Value = 0
    If g_BreakOnUnk Then chkBreakUnk.Value = 1 Else chkBreakUnk.Value = 0
    If g_BP_Addr <> 0 Then txtBP.text = Hex32(g_BP_Addr) Else txtBP.text = Hex32(g_PC)
    txtDisAddr.text = Hex32(m_DisasmBase)
    txtMemAddr.text = Hex32(m_MemBase)

    SwitchTab 0
    m_Init = False
    RefreshDebugView
End Sub

Private Sub Form_Unload(Cancel As Integer)
    g_DebugOpen = False
    On Error Resume Next
    frmMain.mnuShowDebug.Checked = False
End Sub

Private Sub SwitchTab(ByVal tabIdx As Long)
    Dim i As Long
    m_ActiveTab = tabIdx
    For i = 0 To 4
        fraTab(i).Visible = (i = tabIdx)
        cmdTab(i).Font.Bold = (i = tabIdx)
    Next i
    If Not m_Init Then RefreshDebugView
End Sub

Public Sub OnBreakpointHit()
    SwitchTab 1
    chkFollowPC.Value = 1
    SetStatusText "★ 브레이크포인트/예외 정지! PC=" & Hex32(g_PC) & " | Delay=" & CInt(g_NextDelaySlot), 5000
    RefreshDebugView
End Sub

Private Sub cmdTab_Click(Index As Integer)
    SwitchTab Index
End Sub

Private Sub cmdPause_Click()
    Emu_TogglePause
    RefreshDebugView
End Sub

Private Sub cmdStep1_Click()
    Emu_StepInstructions 1&
    RefreshDebugView
End Sub

Private Sub cmdStep10_Click()
    Emu_StepInstructions 10&
    RefreshDebugView
End Sub

Private Sub cmdStepFrame_Click()
    Emu_StepOneFrame
    RefreshDebugView
End Sub

Private Sub chkBP_Click()
    Dim addr As Long
    If m_Init Then Exit Sub
    If chkBP.Value = 1 Then
        If Debug_ParseHex32(txtBP.text, addr) Then
            g_BP_Addr = addr And &HFFFFFFFC
            txtBP.text = Hex32(g_BP_Addr)
            g_BP_Enabled = True
            SetStatusText "브레이크포인트 활성화: " & Hex32(g_BP_Addr)
        Else
            chkBP.Value = 0
            g_BP_Enabled = False
            SetStatusText "오류: 올바른 32비트 Hex 주소를 입력하세요 (예: 0x80246000)"
        End If
    Else
        g_BP_Enabled = False
        SetStatusText "브레이크포인트 해제됨"
    End If
    RefreshDebugView
End Sub

Private Sub chkBreakUnk_Click()
    If Not m_Init Then g_BreakOnUnk = (chkBreakUnk.Value = 1)
End Sub

Private Sub cmdRefresh_Click()
    RefreshDebugView
End Sub

Private Sub cmdDumpDL_Click()
    Emu_RequestDlDump
End Sub

Private Sub cmdSaveReport_Click()
    Emu_DumpDebugReport
End Sub

Private Sub cmdSaveReportTab_Click()
    Emu_DumpDebugReport
End Sub

Private Sub cboView_Click()
    If Not m_Init Then RefreshDebugView
End Sub

Private Sub cboJpegDiv_Click()
    If m_Init Then Exit Sub
    Select Case cboJpegDiv.ListIndex
        Case 0: g_JpegDiv = 1!
        Case 1: g_JpegDiv = 4!
        Case 2: g_JpegDiv = 8!
        Case 3: g_JpegDiv = 16!
        Case 4: g_JpegDiv = 32!
        Case 5: g_JpegDiv = 64!
    End Select
    RefreshDebugView
End Sub

Private Sub chkJpegAAN_Click()
    If Not m_Init Then
        g_JpegUseAAN = (chkJpegAAN.Value = 1)
        RefreshDebugView
    End If
End Sub

Private Sub cboUcodeOvr_Click()
    If m_Init Then Exit Sub
    If cboUcodeOvr.ListIndex <= 0 Then
        g_GfxUcodeOverride = -1&
        RSP_OnStateLoaded
        SetStatusText "Gfx uCode: 자동 감지 복원"
    Else
        g_GfxUcodeOverride = cboUcodeOvr.ListIndex - 1&
        g_GfxUcode = g_GfxUcodeOverride
        SetStatusText "Gfx uCode 강제 전환 -> " & RSP_GetUcodeName(g_GfxUcode)
    End If
    RefreshDebugView
End Sub

Private Sub cboAbiOvr_Click()
    If m_Init Then Exit Sub
    Select Case cboAbiOvr.ListIndex
        Case 1
            g_AudABIOverride = AUD_ABI_1
            g_AudABI = AUD_ABI_1
            SetStatusText "Audio ABI 강제 전환 -> ABI1"
        Case 2
            g_AudABIOverride = AUD_ABI_2
            g_AudABI = AUD_ABI_2
            SetStatusText "Audio ABI 강제 전환 -> ABI2 (Nead)"
        Case Else
            g_AudABIOverride = -1&
            RSP_OnStateLoaded
            SetStatusText "Audio ABI: 자동 감지 복원"
    End Select
    RefreshDebugView
End Sub

Private Sub cboStepOvr_Click()
    If m_Init Then Exit Sub
    g_CpuCountStepOverride = cboStepOvr.ListIndex
    CPU_ApplyCountStep
    SetStatusText "CPU Count Step -> +" & CStr(g_CpuCountStep)
    RefreshDebugView
End Sub

' --- Tab 1: 역어셈블리 컨트롤 ---
Private Sub cmdDisGo_Click()
    Dim addr As Long
    If Debug_ParseHex32(txtDisAddr.text, addr) Then
        chkFollowPC.Value = 0
        m_DisasmBase = addr And &HFFFFFFFC
        txtDisAddr.text = Hex32(m_DisasmBase)
        RefreshDisasmTab
    End If
End Sub

Private Sub cmdDisPC_Click()
    chkFollowPC.Value = 1
    m_DisasmBase = SubU32(g_PC And &HFFFFFFFC, 24&)
    txtDisAddr.text = Hex32(m_DisasmBase)
    RefreshDisasmTab
End Sub

Private Sub ToggleSelectedLineBP()
    Dim idx As Long, addr As Long
    idx = lstDisasm.ListIndex
    If idx < 0 Or idx >= DISASM_ROWS Then Exit Sub
    addr = m_DisasmAddrs(idx)
    If g_BP_Enabled And g_BP_Addr = addr Then
        g_BP_Enabled = False
        chkBP.Value = 0
    Else
        g_BP_Addr = addr
        txtBP.text = Hex32(addr)
        g_BP_Enabled = True
        chkBP.Value = 1
    End If
    RefreshDisasmTab
End Sub

Private Sub cmdSetSelBP_Click()
    ToggleSelectedLineBP
End Sub

Private Sub lstDisasm_DblClick()
    ToggleSelectedLineBP
End Sub

' --- Tab 3: 메모리 덤프 컨트롤 ---
Private Sub cmdMemGo_Click()
    Dim addr As Long
    If Debug_ParseHex32(txtMemAddr.text, addr) Then
        m_MemBase = addr And &HFFFFFFF0
        txtMemAddr.text = Hex32(m_MemBase)
        RefreshTLBAndMemTab
    End If
End Sub

Private Sub cmdMemPreset_Click(Index As Integer)
    Select Case Index
        Case 0: m_MemBase = &H80000300
        Case 1: m_MemBase = &HA4000000
        Case 2: m_MemBase = &HBFC007C0
        Case 3: m_MemBase = g_GPR_Lo(29) And &HFFFFFFF0
        Case 4: m_MemBase = g_PC And &HFFFFFFF0
    End Select
    txtMemAddr.text = Hex32(m_MemBase)
    RefreshTLBAndMemTab
End Sub

Private Sub cmdMemPrev_Click()
    m_MemBase = SubU32(m_MemBase, 256&)
    txtMemAddr.text = Hex32(m_MemBase)
    RefreshTLBAndMemTab
End Sub

Private Sub cmdMemNext_Click()
    m_MemBase = AddU32(m_MemBase, 256&)
    txtMemAddr.text = Hex32(m_MemBase)
    RefreshTLBAndMemTab
End Sub

' --- Tab 4: 통합 진단 로그 비우기 / 복사 ---
Private Sub cmdClearUnk_Click()
    CPU_ClearDiagLogs
    F3D_ClearDiagLogs
    AudioHLE_ClearDiagLogs
    RSP_ClearDiagLogs
    g_UnmappedMmioCount = 0&
    SetStatusText "모든 진단 로그(예외/CPU/GBI/Audio/RSP) 초기화됨"
    RefreshHWAndUnkTab
End Sub

Private Sub cmdCopyUnk_Click()
    On Error Resume Next
    Clipboard.Clear
    Clipboard.SetText txtHW.text & vbCrLf & vbCrLf & txtUnkLog.text
    SetStatusText "HW 상태 및 이상 진단 로그를 클립보드에 복사했습니다."
End Sub

' =============================================================================
' 메인 갱신 디스패처 (현재 활성 탭 1개만 갱신해 60fps 유지)
' =============================================================================
Public Sub RefreshDebugView()
    Dim nowTick As Long
    If Not g_DebugOpen Then Exit Sub

    nowTick = SDL2_GetTicks()
    If g_EmuPaused Then
        cmdPause.Caption = "재개(F5)"
        If nowTick >= m_CustomStatusUntil Then
            lblStatus.Caption = "상태: 일시정지 | PC=" & Hex32(g_PC) & _
                                " | NextPC=" & Hex32(g_NextPC) & " | Delay=" & CInt(g_NextDelaySlot) & _
                                " | BP=" & IIf(g_BP_Enabled, Hex32(g_BP_Addr), "OFF")
        End If
    Else
        cmdPause.Caption = "일시정지"
        If nowTick >= m_CustomStatusUntil Then
            lblStatus.Caption = "상태: 실행 중 | PC=" & Hex32(g_PC) & _
                                " | VI=" & g_VI_FrameCount & _
                                " | Gfx=" & RSP_GetUcodeName(g_GfxUcode) & _
                                " | Aud=" & RSP_GetAudABIName(g_AudABI) & _
                                " | BP=" & IIf(g_BP_Enabled, Hex32(g_BP_Addr), "OFF")
        End If
    End If

    Select Case m_ActiveTab
        Case 0: RefreshSystemVramTab
        Case 1: RefreshDisasmTab
        Case 2: RefreshRegistersTab
        Case 3: RefreshTLBAndMemTab
        Case 4: RefreshHWAndUnkTab
    End Select
End Sub

' --- Tab 0: 시스템 요약 + VRAM/TMEM 뷰어 ---
Private Sub RefreshSystemVramTab()
    Dim w As Long, h As Long
    Dim bmi As BITMAPINFOHEADER
    Dim info As String, qtStr As String, subStr As String
    Dim i As Long, saveTag As String
    Dim qBytes As Long, qMs As Long
    Dim totTex As Long, hitRate As Single

    F3D_CopyPreviewBGRA cboView.ListIndex, m_PreviewBuf, w, h
    If w > 0 And h > 0 Then
        bmi.biSize = 40
        bmi.biWidth = w
        bmi.biHeight = -h
        bmi.biPlanes = 1
        bmi.biBitCount = 32
        bmi.biCompression = 0

        StretchDIBits picVram.hdc, 0, 0, picVram.ScaleWidth, picVram.ScaleHeight, _
                      0, 0, w, h, m_PreviewBuf(0), bmi, DIB_RGB_COLORS, SRCCOPY
        picVram.Refresh
    End If

    qtStr = "": subStr = ""
    For i = 0 To 7
        qtStr = qtStr & CStr(g_JpegQtY(i)) & " "
        subStr = subStr & CStr(g_JpegSub0(i)) & " "
    Next i

    If g_RomInfo.UseSRAM Then
        saveTag = "SRAM 32KB"
    ElseIf g_RomInfo.UseEEPROM16K Then
        saveTag = "EEPROM 16Kbit"
    Else
        saveTag = "EEPROM 4Kbit"
    End If

    qBytes = SDL2_GetQueuedAudioBytes()
    If g_AudioSampleRate > 0 Then qMs = (qBytes * 1000&) \ (g_AudioSampleRate * 4&) Else qMs = 0&
    totTex = g_F3D_TexCacheHits + g_F3D_TexCacheMisses
    If totTex > 0 Then hitRate = CSng(g_F3D_TexCacheHits) * 100! / CSng(totTex) Else hitRate = 0!

    info = "[ROM / 호환성 진단]" & vbCrLf & _
           "ROM     : " & g_RomInfo.Title & " (" & g_RomInfo.GameID & ", CIC-" & g_RomInfo.CicType & ")" & vbCrLf & _
           "CRC1/2  : " & Hex32(g_RomInfo.CRC1) & " / " & Hex32(g_RomInfo.CRC2) & " (IPL3=" & Hex32(g_RomInfo.CicCrc32) & ")" & vbCrLf & _
           "Save/RAM: " & saveTag & " | OS RAM=" & (g_ReportedRamSize \ 1048576) & "MB | Step=+" & g_CpuCountStep & vbCrLf & _
           "Gfx uC  : " & RSP_GetUcodeName(g_GfxUcode) & vbCrLf & _
           "Banner  : " & g_GfxUcodeBanner & vbCrLf & _
           "Audio   : " & RSP_GetAudABIName(g_AudABI) & " | " & g_AudioSampleRate & "Hz | FIFO=" & g_AI_FifoCount & _
           " | Q=" & (qBytes \ 1024&) & "KB (" & qMs & "ms)" & vbCrLf & _
           "Triage  : Exc=" & g_NonIntrExcCount & " CPUUnk=" & g_UnknownOpCount & _
           " GBIUnk=" & g_F3D_UnkTotal & " AudUnk=" & g_AudUnkTotal & " MMIO?=" & g_UnmappedMmioCount & vbCrLf & vbCrLf & _
           "[CPU / RSP / VI]" & vbCrLf & _
           "PC / SP : " & Hex32(g_PC) & " / " & Hex32(g_GPR_Lo(29)) & vbCrLf & _
           "Status  : " & Hex32(g_CP0(12)) & " | Cause: " & Hex32(g_CP0(13)) & vbCrLf & _
           "Count   : " & Hex32(g_CP0(9)) & " | Cmp  : " & Hex32(g_CP0(11)) & vbCrLf & _
           "MI I/M  : " & Hex32(g_MI_Intr) & " / " & Hex32(g_MI_IntrMask) & _
           " | VI Org=" & Hex32(g_VI_Origin) & " (W=" & g_VI_Width & ")" & vbCrLf & _
           "RSP Cnt : GFX=" & g_RSP_GfxCount & " AUD=" & g_RSP_AudCount & " OTH=" & g_RSP_OtherCount & _
           " | Tri=" & g_F3D_TriCount & " | TexHit=" & format$(hitRate, "0.0") & "%" & vbCrLf & vbCrLf & _
           "[M_JPGTASK (njpgdsp)]" & vbCrLf & _
           "Buf=" & Hex32(g_JpegLastBuf) & " MB=" & g_JpegLastMb & " Mode=" & g_JpegLastMode & _
           " | Div=" & g_JpegDiv & " AAN=" & CInt(g_JpegUseAAN) & vbCrLf & _
           "qtY[0..7]: " & qtStr & vbCrLf & vbCrLf & _
           F3D_GetDebugText()

    txtInfo.text = info
End Sub

' --- Tab 1: MIPS III 역어셈블러 + 핵심 레지스터 요약 ---
Private Sub RefreshDisasmTab()
    Dim i As Long, addr As Long, inst As Long, valid As Boolean
    Dim mark As String, lineStr As String, pcRow As Long
    Dim s As String

    If chkFollowPC.Value = 1 Then
        m_DisasmBase = SubU32(g_PC And &HFFFFFFFC, 24&)
        txtDisAddr.text = Hex32(m_DisasmBase)
    End If

    pcRow = -1
    lstDisasm.Clear
    For i = 0 To DISASM_ROWS - 1
        addr = AddU32(m_DisasmBase, i * 4&)
        m_DisasmAddrs(i) = addr
        inst = Debug_Peek32(addr, valid)

        If addr = g_PC And g_BP_Enabled And addr = g_BP_Addr Then
            mark = "*>"
            pcRow = i
        ElseIf addr = g_PC Then
            mark = "=>"
            pcRow = i
        ElseIf g_BP_Enabled And addr = g_BP_Addr Then
            mark = "* "
        Else
            mark = "  "
        End If

        If valid Then
            lineStr = mark & HexRaw32(addr) & ": " & HexRaw32(inst) & "  " & DisasmMIPS(addr, inst)
        Else
            lineStr = mark & HexRaw32(addr) & ": --------  <unmapped>"
        End If
        lstDisasm.AddItem lineStr
    Next i
    If pcRow >= 0 Then lstDisasm.ListIndex = pcRow

    s = "[Execution]" & vbCrLf & _
        "PC     : " & Hex32(g_PC) & vbCrLf & _
        "NextPC : " & Hex32(g_NextPC) & " (Delay=" & CInt(g_NextDelaySlot) & ")" & vbCrLf & _
        "HI     : " & HexRaw32(g_HI_Hi) & "_" & HexRaw32(g_HI_Lo) & vbCrLf & _
        "LO     : " & HexRaw32(g_LO_Hi) & "_" & HexRaw32(g_LO_Lo) & vbCrLf & _
        "Status : " & Hex32(g_CP0(12)) & vbCrLf & _
        "Cause  : " & Hex32(g_CP0(13)) & vbCrLf & _
        "EPC    : " & Hex32(g_CP0(14)) & vbCrLf & _
        "FCR31  : " & Hex32(g_FCR31) & " (C=" & CInt((g_FCR31 And &H800000) <> 0) & ")" & vbCrLf & vbCrLf & _
        "[Key GPR (Lo32)]" & vbCrLf & _
        "$v0=" & HexRaw32(g_GPR_Lo(2)) & "  $v1=" & HexRaw32(g_GPR_Lo(3)) & vbCrLf & _
        "$a0=" & HexRaw32(g_GPR_Lo(4)) & "  $a1=" & HexRaw32(g_GPR_Lo(5)) & vbCrLf & _
        "$a2=" & HexRaw32(g_GPR_Lo(6)) & "  $a3=" & HexRaw32(g_GPR_Lo(7)) & vbCrLf & _
        "$t0=" & HexRaw32(g_GPR_Lo(8)) & "  $t1=" & HexRaw32(g_GPR_Lo(9)) & vbCrLf & _
        "$t2=" & HexRaw32(g_GPR_Lo(10)) & "  $t3=" & HexRaw32(g_GPR_Lo(11)) & vbCrLf & _
        "$s0=" & HexRaw32(g_GPR_Lo(16)) & "  $s1=" & HexRaw32(g_GPR_Lo(17)) & vbCrLf & _
        "$s2=" & HexRaw32(g_GPR_Lo(18)) & "  $s3=" & HexRaw32(g_GPR_Lo(19)) & vbCrLf & _
        "$gp=" & HexRaw32(g_GPR_Lo(28)) & "  $sp=" & HexRaw32(g_GPR_Lo(29)) & vbCrLf & _
        "$fp=" & HexRaw32(g_GPR_Lo(30)) & "  $ra=" & HexRaw32(g_GPR_Lo(31)) & vbCrLf

    txtQuickReg.text = s
End Sub

' --- Tab 2: 전체 GPR(64비트) / COP0 / FPU 레지스터 ---
Private Sub RefreshRegistersTab()
    Dim i As Long, s As String, nm As String

    s = "[GPR 64-bit (Hi_Lo)]" & vbCrLf
    For i = 0 To 31
        nm = left$(GetGPRName(i) & "     ", 6)
        s = s & right$("0" & CStr(i), 2) & " " & nm & ": " & _
            HexRaw32(g_GPR_Hi(i)) & "_" & HexRaw32(g_GPR_Lo(i)) & vbCrLf
    Next i
    s = s & "HI       : " & HexRaw32(g_HI_Hi) & "_" & HexRaw32(g_HI_Lo) & vbCrLf
    s = s & "LO       : " & HexRaw32(g_LO_Hi) & "_" & HexRaw32(g_LO_Lo)
    txtGPR.text = s

    s = "[COP0 Registers]" & vbCrLf
    For i = 0 To 31
        nm = left$(GetCP0Name(i) & "          ", 10)
        s = s & right$("0" & CStr(i), 2) & " " & nm & ": " & Hex32(g_CP0(i)) & vbCrLf
    Next i
    txtCOP0.text = s

    s = "[COP1 / FPU] FR=" & CInt((g_CP0(12) And &H4000000) <> 0) & _
        " FCR31=" & Hex32(g_FCR31) & vbCrLf
    For i = 0 To 31
        s = s & "$f" & right$("0" & CStr(i), 2) & " " & HexRaw32(g_FPR_Lo(i)) & _
            " S=" & left$(Debug_FormatSingle(i) & "          ", 10)
        If (i And 1&) = 0 Then
            s = s & " D=" & Debug_FormatDouble(i)
        End If
        s = s & vbCrLf
    Next i
    txtFPU.text = s
End Sub

' --- Tab 3: TLB 32엔트리 + 메모리 Hex/ASCII 덤프 ---
Private Sub RefreshTLBAndMemTab()
    Dim i As Long, s As String, activeCnt As Long
    Dim pMask As Long, pageKB As Long, vpn As Long
    Dim pfn0 As Long, pfn1 As Long, v0 As Long, v1 As Long, gBit As Long
    Dim row As Long, col As Long, addr As Long, b As Byte, ok As Boolean
    Dim hexPart As String, ascPart As String

    s = "Idx | VPN2       | Size   | PFN0 (V)       | PFN1 (V)       | ASID | G" & vbCrLf & _
        "----+------------+--------+----------------+----------------+------+--" & vbCrLf
    activeCnt = 0
    For i = 0 To 31
        v0 = (g_TLB(i).EntryLo0 And 2&) \ 2&
        v1 = (g_TLB(i).EntryLo1 And 2&) \ 2&
        If v0 <> 0 Or v1 <> 0 Or g_TLB(i).EntryHi <> 0 Then
            activeCnt = activeCnt + 1
            pMask = (g_TLB(i).PageMask And &H1FFE000) Or &H1FFF&
            pageKB = ((pMask \ 2&) + 1&) \ 1024&
            vpn = g_TLB(i).EntryHi And (Not pMask)
            pfn0 = SHL32(g_TLB(i).EntryLo0 And &H3FFFFFC0, 6&)
            pfn1 = SHL32(g_TLB(i).EntryLo1 And &H3FFFFFC0, 6&)
            gBit = (g_TLB(i).EntryLo0 And 1&) And (g_TLB(i).EntryLo1 And 1&)

            s = s & " " & right$("0" & CStr(i), 2) & " | " & Hex32(vpn) & " | " & _
                right$("    " & CStr(pageKB) & "K", 6) & " | " & _
                Hex32(pfn0) & "(" & CStr(v0) & ") | " & _
                Hex32(pfn1) & "(" & CStr(v1) & ") | 0x" & _
                Hex8(g_TLB(i).EntryHi) & " | " & CStr(gBit) & vbCrLf
        End If
    Next i
    If activeCnt = 0 Then s = s & "(유효한 TLB 매핑 없음 - KSEG0/KSEG1 직접 매핑 사용 중)"
    txtTLB.text = s

    s = "Address  | 00 01 02 03 04 05 06 07  08 09 0A 0B 0C 0D 0E 0F | ASCII" & vbCrLf & _
        "---------+--------------------------------------------------+----------------" & vbCrLf
    For row = 0 To 15
        addr = AddU32(m_MemBase, row * 16&)
        hexPart = ""
        ascPart = ""
        For col = 0 To 15
            b = Debug_PeekU8(AddU32(addr, col), ok)
            If ok Then
                hexPart = hexPart & Hex8(b) & " "
                If b >= 32 And b <= 126 Then ascPart = ascPart & Chr$(b) Else ascPart = ascPart & "."
            Else
                hexPart = hexPart & "-- "
                ascPart = ascPart & " "
            End If
            If col = 7 Then hexPart = hexPart & " "
        Next col
        s = s & HexRaw32(addr) & " | " & hexPart & "| " & ascPart & vbCrLf
    Next row
    txtMemDump.text = s
End Sub

' --- Tab 4: HW/MMIO 레지스터 + 통합 이상 징후 진단 (예외/CPU/GBI/Audio/RSP) ---
Private Sub RefreshHWAndUnkTab()
    Dim s As String, intrStr As String

    intrStr = ""
    If (g_MI_Intr And MI_INTR_SP) <> 0 Then intrStr = intrStr & "SP "
    If (g_MI_Intr And MI_INTR_SI) <> 0 Then intrStr = intrStr & "SI "
    If (g_MI_Intr And MI_INTR_AI) <> 0 Then intrStr = intrStr & "AI "
    If (g_MI_Intr And MI_INTR_VI) <> 0 Then intrStr = intrStr & "VI "
    If (g_MI_Intr And MI_INTR_PI) <> 0 Then intrStr = intrStr & "PI "
    If (g_MI_Intr And MI_INTR_DP) <> 0 Then intrStr = intrStr & "DP "
    If Len(intrStr) = 0 Then intrStr = "(없음)"

    s = "[MI - MIPS Interface]" & vbCrLf & _
        "Mode / Ver : " & Hex32(g_MI_Mode) & " / " & Hex32(g_MI_Version) & vbCrLf & _
        "Intr / Mask: " & Hex32(g_MI_Intr) & " / " & Hex32(g_MI_IntrMask) & " [" & Trim$(intrStr) & "]" & vbCrLf & vbCrLf & _
        "[SP / RSP & Last OSTask]" & vbCrLf & _
        "Status / PC: " & Hex32(g_SP_Status) & " / " & Hex32(g_SP_PC) & " (Starts=" & g_SP_StartCount & ")" & vbCrLf & _
        "DMA Mem/DRM: " & Hex32(g_SP_MemAddr) & " / " & Hex32(g_SP_DramAddr) & vbCrLf & _
        "Last Task  : Type=" & g_LastTask.TaskType & " Data=" & Hex32(g_LastTask.dataPtr) & _
        " Sz=" & Hex32(g_LastTask.dataSize) & vbCrLf & _
        "Ucode/Data : " & Hex32(g_LastTask.ucode) & " / " & Hex32(g_LastTask.UcodeData) & vbCrLf & vbCrLf & _
        "[DPC - RDP Command]" & vbCrLf & _
        "Start/End  : " & Hex32(g_DPC_Start) & " / " & Hex32(g_DPC_End) & vbCrLf & _
        "Cur/Status : " & Hex32(g_DPC_Current) & " / " & Hex32(g_DPC_Status) & vbCrLf & vbCrLf & _
        "[VI - Video Interface]" & vbCrLf & _
        "Status/Org : " & Hex32(g_VI_Status) & " / " & Hex32(g_VI_Origin) & " (W=" & g_VI_Width & ")" & vbCrLf & _
        "Cur/Intr/VS: " & g_VI_Current & " / " & g_VI_Intr & " / " & g_VI_VSync & vbCrLf & vbCrLf & _
        "[AI - Audio Interface (2-Stage FIFO)]" & vbCrLf & _
        "Dram/Len   : " & Hex32(g_AI_DramAddr) & " / " & Hex32(g_AI_Len) & " (Ctrl=" & g_AI_Control & ")" & vbCrLf & _
        "FIFO Cnt/0 : " & g_AI_FifoCount & " / " & g_AI_FifoLen(0) & "B | 1=" & g_AI_FifoLen(1) & "B" & vbCrLf & _
        "DacRate/Hz : " & g_AI_DacRate & " / " & g_AudioSampleRate & "Hz | SDL2 Q=" & _
        SDL2_GetQueuedAudioBytes() & "B" & vbCrLf & vbCrLf & _
        "[PI / SI - Cart & Joybus]" & vbCrLf & _
        "PI Dram/Crt: " & Hex32(g_PI_DramAddr) & " / " & Hex32(g_PI_CartAddr) & vbCrLf & _
        "SI Dram/Pkt: " & Hex32(g_SI_DramAddr) & " / PIF Packets=" & g_PIF_PacketCount

    txtHW.text = s
    txtUnkLog.text = Emu_BuildTriageText()
End Sub
