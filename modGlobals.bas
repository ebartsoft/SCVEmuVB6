Attribute VB_Name = "modGlobals"
Option Explicit

Public Const SCR_W             As Long = 192
Public Const SCR_H             As Long = 222
Public Const DISPLAY_ASPECT_W  As Long = 4
Public Const DISPLAY_ASPECT_H  As Long = 3
Public Const BUF_DIM           As Long = 320
Public Const MACHINE_EPOCH     As Long = 0
Public Const MACHINE_YENO      As Long = 1
Public Const F_CY              As Long = &H1
Public Const F_L0              As Long = &H4
Public Const F_L1              As Long = &H8
Public Const F_HC              As Long = &H10
Public Const F_SK              As Long = &H20
Public Const F_Z               As Long = &H40
Public Const INTF0             As Long = &H1
Public Const INTFT             As Long = &H2
Public Const INTF1             As Long = &H4
Public Const INTF2             As Long = &H8
Public Const INTFS             As Long = &H10
Public Const P_A               As Long = 0
Public Const P_B               As Long = 1
Public Const P_C               As Long = 2
Public Const SIG_UPD7801_INTF0 As Long = 0
Public Const SIG_UPD7801_INTF1 As Long = 1
Public Const SIG_UPD7801_INTF2 As Long = 2
Public Const SIG_UPD7801_WAIT  As Long = 3
Public Const VRAM_SIZE         As Long = 8192
Public Const CART_SIZE         As Long = &H20000
Public Const SRAM_SIZE         As Long = &H2000
Public Const CART_NONE         As Long = 0
Public Const CART_ROM32        As Long = 1
Public Const CART_32RAM8       As Long = 2
Public Const CART_128          As Long = 3
Public Const CART_40           As Long = 4
Public Const CART_64           As Long = 5
Public Const CART_128RAM4      As Long = 6
Public Const SND_SAMPLE_RATE   As Long = 44100

Public gMachine                  As Long
Public gopLen(0 To 255)          As Long
Public gopCyc(0 To 255)          As Long
Public gop48Len(0 To 255)        As Long
Public gop48Cyc(0 To 255)        As Long
Public gop4cLen(0 To 255)        As Long
Public gop4cCyc(0 To 255)        As Long
Public gop4dLen(0 To 255)        As Long
Public gop4dCyc(0 To 255)        As Long
Public gop60Len(0 To 255)        As Long
Public gop60Cyc(0 To 255)        As Long
Public gop64Len(0 To 255)        As Long
Public gop64Cyc(0 To 255)        As Long
Public gop70Len(0 To 255)        As Long
Public gop70Cyc(0 To 255)        As Long
Public gop74Len(0 To 255)        As Long
Public gop74Cyc(0 To 255)        As Long
Public gBios(0 To 4095)          As Long
Public gFontRom(0 To 1023)       As Long
Public gSoundRom(0 To 1023)      As Long
Public gVram(0 To VRAM_SIZE - 1) As Long
Public gIntRam(0 To 127)         As Long
Public gCart(0 To CART_SIZE - 1) As Long
Public gSram(0 To SRAM_SIZE - 1) As Long
Public gCpuMem(0 To &HFFFF&)     As Long
Public gCartType                 As Long
Public gCartBankOfs              As Long
Public gCartExtraRam             As Boolean
Public gCartLoaded               As Boolean
Public gCartPath                 As String
Public gRomDir                   As String
Public gSramDirty                As Boolean
Public gSramPresent              As Boolean
Public gSramBattery              As Boolean
Public gSramFile                 As String
Public gCartCrc                  As Long
Public gCartMd5                  As String
Public gPortA                    As Long
Public gPortB                    As Long
Public gPortC                    As Long
Public gCPUPortC                 As Long
Public gPortPaused               As Boolean
Public gTextBuf(0 To 102399)     As Long
Public gFont(0 To 1023)          As Long
Public gVdc0                     As Long
Public gVdc1                     As Long
Public gVdc2                     As Long
Public gVdc3                     As Long
Public gShadowAtb(0 To 511)      As Long
Public gShadowVdc(0 To 3)        As Long
Public gFrame(0 To 42623)        As Long
Public gPalette(0 To 15)         As Long
Public gVblankIrq                As Boolean
Public gFrameCount               As Long
Public gCpuTimeline              As Double
Public gFrameBase                As Double
Public gSoundInit                As Boolean
Public gSndHostPending           As Boolean
Public gSndHostVal               As Long
Public gSndHostCountdown         As Long
Public gAudioBuf(0 To 1023)      As Long
Public gAudioSamples             As Long
Public gMuted                    As Boolean
Public gMasterVolume             As Long
Public gUseAudio                 As Boolean
Public gBilinearFilter           As Boolean
Public gGamepadEnabled           As Boolean
Public gPauseOnFocusLoss         As Boolean
Public gUiHudEnabled             As Boolean
Public gUiHudMode                As Long
Public gUiHudCorner              As Long
Public gUiNotifyEnabled          As Boolean
Public gUiPointerMode            As Long
Public gLetterboxR               As Long
Public gLetterboxG               As Long
Public gLetterboxB               As Long
Public gFullscreenTopmost        As Boolean
Public gLastError                As String
#If SCV_DEBUG Then
Public gAudioCapturePath         As String
Public gPcTraceOn                As Boolean
Public gPcTraceIdx               As Long
Public gPcTraceLimit             As Long
Public gPcTracePC(0 To 199999)   As Long
Public gPcTraceCyc(0 To 199999)  As Long
#End If
