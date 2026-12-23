Attribute VB_Name = "modTestMain"
Option Explicit

#If SCV_DEBUG Then
Private mOutDir         As String
Private mLog            As String
Private mSndTestLast    As Long
Private mSndTestHasLast As Boolean
Private mSndTestSum     As Double
Private mSndTestMin     As Long
Private mSndTestMax     As Long
Private mSndTestN       As Long
Private mKfrMode        As Boolean

'================================================
' LogLine
'================================================
Private Sub LogLine(ByVal s As String)
    mLog = mLog & s & vbCrLf
End Sub

'================================================
' ArgValue
'================================================
Private Function ArgValue(ByVal name As String, ByRef found As Boolean) As String
    Dim i   As Long
    Dim a   As String
    Dim p   As Long
    Dim cmd As String
    found = False
    cmd = " " & Command$ & " "
    Dim toks() As String
    Dim t      As String
    Dim k      As Long
    Dim inQ    As Boolean
    Dim c      As String
    k = 0
    For i = 1 To Len(cmd)
        c = Mid$(cmd, i, 1)
        If c = """" Then
            inQ = Not inQ
        ElseIf c = " " And Not inQ Then
            If Len(t) > 0 Then
                k = k + 1
                ReDim Preserve toks(1 To k)
                toks(k) = t
                t = ""
            End If
        Else
            t = t & c
        End If
    Next i
    If Len(t) > 0 Then
        k = k + 1
        ReDim Preserve toks(1 To k)
        toks(k) = t
    End If
    For i = 1 To k
        a = toks(i)
        If Left$(a, 1) = "/" Or Left$(a, 1) = "-" Then
            p = InStr(1, a, ":", vbTextCompare)
            If p > 2 Then
                If StrComp(Mid$(a, 2, p - 2), name, vbTextCompare) = 0 Then
                    found = True
                    ArgValue = Mid$(a, p + 1)
                    Exit Function
                End If
            ElseIf p = 0 Then
                If StrComp(Mid$(a, 2), name, vbTextCompare) = 0 Then
                    found = True
                    ArgValue = "1"
                    Exit Function
                End If
            End If
        End If
    Next i
End Function

'================================================
' HasArg
'================================================
Private Function HasArg(ByVal name As String) As Boolean
    Dim f As Boolean
    Dim v As String
    v = ArgValue(name, f)
    HasArg = f
End Function

'================================================
' Main
'================================================
Public Sub Main()
    Dim f         As Boolean
    Dim s         As String
    Dim rom       As String
    Dim outPath   As String
    Dim frames    As Long
    Dim i         As Long
    Dim k         As Long
    Dim bitv      As Long
    Dim t0        As Double
    Dim dt        As Double
    Dim machine   As String
    Dim traceN    As Long
    Dim tracePath As String
    Dim wavPath   As String
    Dim bmpEvery  As Long
    Dim shotsDir  As String
    gAppDir = App.Path
    mOutDir = ArgValue("dir", f): If Not f Then mOutDir = gAppDir & "\testout"
    If Len(Dir$(mOutDir, vbDirectory)) = 0 Then MkDir mOutDir
    machine = LCase$(ArgValue("machine", f))
    If machine = "yeno" Or machine = "pal" Then gMachine = MACHINE_YENO Else gMachine = MACHINE_EPOCH
    frames = 120
    s = ArgValue("frames", f)
    If f Then frames = CLng(Val(s))
    bitv = 0
    s = ArgValue("buttons", f)
    If f Then bitv = CLng(Val(s))
    rom = ArgValue("rom", f)
    If Not f Then
        Dim toks() As String
        toks = Split(" " & Command$ & " ", " ")
        For i = 0 To UBound(toks)
            s = Trim$(toks(i))
            If Len(s) > 2 Then
                If Left$(s, 1) <> "/" And Left$(s, 1) <> "-" And InStr(s, "=") = 0 Then
                    rom = s
                    Exit For
                End If
            End If
        Next i
    End If
    If HasArg("wavecheck") Then
        If AudioOutSelfTest() Then
            WriteResult "WAVECHECK=OK" & vbCrLf & "STATUS=OK"
        Else
            WriteResult "WAVECHECK=FAIL" & vbCrLf & "STATUS=ERROR: waveOut block buffers are not contiguous"
        End If
        Exit Sub
    End If
    Progress "start"
    If Not LoadBiosFiles(gAppDir) Then
        WriteResult "ERROR: " & gLastError
        Exit Sub
    End If
    Progress "bios"
    MachineInit
    Progress "init"
    If HasArg("inputtest") Then
        RunInputTest
        Exit Sub
    End If
    If HasArg("pointertest") Then
        RunPointerTest
        Exit Sub
    End If
    If HasArg("menutest") Then
        RunUiMenuTest
        Exit Sub
    End If
    If HasArg("sndtest") Then
        RunSoundSelfTest
        Exit Sub
    End If
    mKfrMode = HasArg("kfr")
    If Len(rom) > 0 Then
        If Not LoadCart(rom) Then
            WriteResult "ERROR: " & gLastError
            Exit Sub
        End If
    End If
    Progress "cart"
    MachineReset
    Progress "reset"
    traceN = 0
    s = ArgValue("preframes", f)
    If f Then
        For i = 1 To CLng(Val(s))
            MachineRunFrame
        Next i
    End If
#If SCV_DEBUG Then
    s = ArgValue("pctrace", f)
    If f Then
        traceN = CLng(Val(s))
        Open mOutDir & "\pc_trace.txt" For Output As #1
        Dim usedPc As Long
        For i = 1 To traceN
            usedPc = CpuStep()
            Print #1, Right$("0000" & Hex$(gPrevPC), 4) & " " & CStr(usedPc)
            SoundAdvanceMain usedPc
        Next i
        Close #1
        WriteResult "PC_TRACE_DONE" & vbCrLf & "STATUS=OK"
        Exit Sub
    End If
    s = ArgValue("steptrace", f)
    If f Then
        traceN = CLng(Val(s))
        tracePath = mOutDir & "\cpu_trace.txt"
        Dim pc0  As Long
        Dim used As Long
        Dim b0   As Long
        Dim b1   As Long
        Open tracePath For Output As #1
        For i = 1 To traceN
            pc0 = gPC
            b0 = MemRead8(pc0): b1 = MemRead8((pc0 + 1) And &HFFFF&)
            used = CpuStep()
            Print #1, Format$(i, "00000"); " PC="; Hex$(pc0); " OP="; Hex$(b0); " "; Hex$(b1); " ->PC="; Hex$(gPC); " SP="; Hex$(gSP); " V="; Hex$(rV); " A="; Hex$(rA); " BC="; Hex$(GetBC()); " DE="; Hex$(GetDE()); " HL="; Hex$(GetHL()); " PSW="; Hex$(rPSW); " IRR="; Hex$(rIRR); " IFF="; Hex$(rIFF); " T="; used
            SoundAdvanceMain used
        Next i
        Close #1
    End If
#End If
    If HasArg("statetest") Then
        RunStateTest
        Exit Sub
    End If
#If SCV_DEBUG Then
    s = ArgValue("frametrace", f)
    If f Then
        RunFrameTrace CLng(Val(s))
        Exit Sub
    End If
#End If
    wavPath = ArgValue("wav", f)
    shotsDir = ArgValue("shots", f)
    s = ArgValue("every", f)
    bmpEvery = 0
    If f Then bmpEvery = CLng(Val(s))
    t0 = Timer
    For k = 1 To frames
        ApplyScriptButtons k, bitv
        MachineRunFrame
        If (k Mod 20) = 0 Then Progress "frame " & k & " pc=" & Hex$(gPC)
        If bmpEvery > 0 And (k Mod bmpEvery) = 0 Then
            If Len(shotsDir) = 0 Then shotsDir = mOutDir
            If Len(Dir$(shotsDir, vbDirectory)) = 0 Then MkDir shotsDir
            WritePpm shotsDir & "\frame_" & Format$(k, "00000") & ".ppm"
        End If
        If Len(wavPath) > 0 Then AppendWavFrame wavPath
    Next k
    dt = Timer - t0
    outPath = ArgValue("out", f)
    If Len(outPath) = 0 Then outPath = mOutDir & "\frame.ppm"
    WritePpm outPath
    If Len(wavPath) > 0 Then FinalizeWav wavPath
    LogLine "BIOS_MD5_OK"
    LogLine "ROM=" & gCartPath
    LogLine "CART_TYPE=" & gCartType
    LogLine "CART_CRC=" & Hex$(gCartCrc)
    LogLine "MACHINE=" & gMachine
    LogLine "FRAMES=" & frames
    LogLine "FRAME_HASH=" & FrameHash()
    LogLine "PC=" & Hex$(gPC)
    LogLine "PSW=" & Hex$(rPSW)
    LogLine "IRR=" & Hex$(rIRR)
    LogLine "IFF=" & Hex$(rIFF)
    LogLine "MK=" & Hex$(rMK)
    LogLine "SP=" & Hex$(gSP)
    LogLine "FRAME_COUNT=" & gFrameCount
    LogLine "AUDIO_SAMPLES_LAST=" & gAudioSamples & " PEAK=" & gSndPeak & " WRITES=" & gSndWrites & " PCM=" & gSndPcm
    LogLine "OUT=" & outPath
    LogLine "STATUS=OK"
    WriteResult mLog
End Sub

'================================================
' RunPointerTest
'================================================
Private Sub RunPointerTest()
    Dim ok  As Boolean
    Dim frm As Object
    ok = True
    Set frm = Nothing
    UiPointer_Init frm
    If UiPointer_GetMode() <> UI_POINTER_IDLE Then ok = False
    If UiPointer_IsHidden() Then ok = False
    UiPointer_Tick 1000
    UiPointer_Tick 3999
    If UiPointer_IsHidden() Then ok = False
    If UiPointer_TimeLeft(3999) <> 1 Then ok = False
    UiPointer_Tick 4000
    If Not UiPointer_IsHidden() Then ok = False
    If UiPointer_TimeLeft(4000) <> 0 Then ok = False
    UiPointer_MouseMove 10, 10
    If UiPointer_IsHidden() Then ok = False
    UiPointer_Tick 5000
    If UiPointer_TimeLeft(5000) <> UI_POINTER_IDLE_MS Then ok = False
    UiPointer_MouseMove 10, 10
    UiPointer_Tick 7999
    If UiPointer_IsHidden() Then ok = False
    UiPointer_Tick 8000
    If Not UiPointer_IsHidden() Then ok = False
    UiPointer_MouseMove 10, 10
    If Not UiPointer_IsHidden() Then ok = False
    UiPointer_MouseMove 11, 10
    If UiPointer_IsHidden() Then ok = False
    UiPointer_Tick 9000
    UiPointer_MouseDown
    If UiPointer_IsHidden() Then ok = False
    UiPointer_Tick 10000
    UiPointer_MouseUp
    If UiPointer_IsHidden() Then ok = False
    UiPointer_Tick 11000
    UiPointer_Tick 13999
    If UiPointer_IsHidden() Then ok = False
    UiPointer_Tick 14000
    If Not UiPointer_IsHidden() Then ok = False
    UiPointer_SetMode UI_POINTER_ALWAYS
    If Not UiPointer_IsHidden() Then ok = False
    UiPointer_Tick 15000
    If Not UiPointer_IsHidden() Then ok = False
    UiPointer_MouseMove 12, 10
    If Not UiPointer_IsHidden() Then ok = False
    If UiPointer_TimeLeft(15000) <> 0 Then ok = False
    UiPointer_SetMode UI_POINTER_NEVER
    If UiPointer_IsHidden() Then ok = False
    UiPointer_Tick 50000
    If UiPointer_IsHidden() Then ok = False
    UiPointer_MouseMove 13, 10
    If UiPointer_IsHidden() Then ok = False
    UiPointer_SetMode 99
    If UiPointer_GetMode() <> UI_POINTER_IDLE Then ok = False
    If UiPointer_IsHidden() Then ok = False
    UiPointer_Tick 51000
    UiPointer_Tick 54000
    If Not UiPointer_IsHidden() Then ok = False
    UiPointer_Shutdown
    If UiPointer_IsHidden() Then ok = False
    LogLine "POINTER_TEST_OK=" & BoolWord(ok)
    If ok Then
        LogLine "STATUS=OK"
    Else
        LogLine "STATUS=ERROR: pointer policy check failed"
    End If
    WriteResult mLog
End Sub

'================================================
' RunInputTest
'================================================
Private Sub RunInputTest()
    Dim ok   As Boolean
    Dim i    As Long
    Dim keys As Variant
    ok = True
    gGamepadEnabled = True
    InputResetBindings
    InputTestReset
    FillMemory gUiKeyState(0), 256, 0
    gUiPadState(0) = 0
    gUiPadState(1) = 0
    keys = Array(38, 40, 37, 39, 88, 67)
    For i = 0 To UBound(keys)
        gUiKeyState(CLng(keys(i))) = 1
    Next i
    If (InputReadJoy(0) And &H3F&) <> &H3F& Then ok = False
    If gUiKeyBind(SCV_BIND_P1_UP) <> 38 Or gUiKeyBind(SCV_BIND_P1_FIRE_L) <> 88 Or gUiKeyBind(SCV_BIND_P1_FIRE_R) <> 67 Then ok = False
    For i = 0 To UBound(keys)
        gUiKeyState(CLng(keys(i))) = 0
    Next i
    If (InputReadJoy(0) And &H3F&) <> 0 Then ok = False
    gUiKeyState(65) = 1
    If (InputReadJoy(0) And &H3F&) <> 0 Then ok = False
    gUiKeyState(65) = 0
    gUiKeyState(83) = 1
    If (InputReadJoy(0) And &H3F&) <> 0 Then ok = False
    gUiKeyState(83) = 0
    InputBindingsSetString "38;40;37;39;90,65;88,83;73;75;74;76;78;77;32;48;49;50;51;52;53;54;55;56;57;8;13"
    If InputBindingDisplay(SCV_BIND_P1_FIRE_L) <> "Z" Then ok = False
    If InputBindingDisplay(SCV_BIND_P1_FIRE_R) <> "X" Then ok = False
    If gUiKeyBind(SCV_BIND_P1_FIRE_L) <> 90 Or gUiKeyBind(SCV_BIND_P1_FIRE_R) <> 88 Then ok = False
    gUiKeyState(65) = 1
    If (InputReadJoy(0) And &H3F&) <> 0 Then ok = False
    gUiKeyState(65) = 0
    gUiKeyState(90) = 1
    If (InputReadJoy(0) And &H3F&) <> &H10& Then ok = False
    gUiKeyState(90) = 0
    InputResetBindings
    InputBindAction SCV_BIND_P1_UP, 65
    If gUiKeyBind(SCV_BIND_P1_UP) <> 65 Then ok = False
    gUiKeyState(65) = 1
    If (InputReadJoy(0) And &H3F&) <> &H1& Then ok = False
    gUiKeyState(65) = 0
    InputBindAction SCV_BIND_P1_DOWN, 65
    If gUiKeyBind(SCV_BIND_P1_UP) <> 0 Or gUiKeyBind(SCV_BIND_P1_DOWN) <> 65 Then ok = False
    gUiKeyState(1) = 1
    If (InputReadJoy(0) And &H3F&) <> 0 Then ok = False
    gUiKeyState(1) = 0
    gUiKeyState(65) = 1
    If (InputReadJoy(0) And &H3F&) <> &H2& Then ok = False
    gUiKeyState(65) = 0
    InputResetBindings
    If gUiKeyBind(SCV_BIND_P1_UP) <> 38 Or gUiKeyBind(SCV_BIND_P1_DOWN) <> 40 Then ok = False
    If gUiKeyBind(SCV_BIND_P1_FIRE_L) <> 88 Or gUiKeyBind(SCV_BIND_P1_FIRE_R) <> 67 Then ok = False
    keys = Array(73, 75, 74, 76, 78, 77)
    For i = 0 To UBound(keys)
        gUiKeyState(CLng(keys(i))) = 1
    Next i
    If (InputReadJoy(0) And &H3F&) <> 0 Or (InputReadJoy(1) And &H3F&) <> 0 Then ok = False
    For i = 0 To UBound(keys)
        gUiKeyState(CLng(keys(i))) = 0
    Next i
    InputBindAction SCV_BIND_P2_UP, 73
    gUiKeyState(73) = 1
    If (InputReadJoy(1) And &H3F&) <> &H1& Then ok = False
    gUiKeyState(73) = 0
    InputResetBindings
    If (InputReadJoy(1) And &H3F&) <> 0 Then ok = False
    gUiKeyState(13) = 1
    If (InputReadJoy(0) And &H3F&) <> &H30& Or Not InputReadKey(11) Then ok = False
    gUiKeyState(13) = 0
    InputBindAction SCV_BIND_KEYPAD_EN, 81
    gUiKeyState(81) = 1
    If Not InputReadKey(11) Or (InputReadJoy(0) And &H3F&) <> 0 Then ok = False
    gUiKeyState(81) = 0
    gUiKeyState(88) = 1
    If (InputReadJoy(0) And &H3F&) <> &H10& Or InputReadKey(11) Then ok = False
    gUiKeyState(88) = 0
    InputResetBindings
    If InputReadKey(11) Or (InputReadJoy(0) And &H3F&) <> 0 Then ok = False
    gUiKeyState(49) = 1
    If Not InputReadKey(1) Then ok = False
    gUiKeyState(49) = 0
    gUiKeyState(8) = 1
    If Not InputReadKey(10) Then ok = False
    gUiKeyState(8) = 0
    gUiKeyState(37) = 1
    gUiPadState(0) = UI_PAD_UP Or UI_PAD_FIRE1
    gUiPadState(1) = UI_PAD_FIRE2
    If (InputReadJoy(0) And &H3F&) <> (UI_PAD_UP Or UI_PAD_FIRE1 Or &H4&) Then ok = False
    If (InputReadJoy(1) And &H3F&) <> UI_PAD_FIRE2 Then ok = False
    gUiKeyState(37) = 0
    gUiPadState(0) = 0
    gUiPadState(1) = 0
    If (InputReadJoy(0) And &H3F&) <> 0 Or (InputReadJoy(1) And &H3F&) <> 0 Then ok = False
    LogLine "INPUT_SHARED_OK=" & BoolWord(ok)
    If ok Then
        LogLine "STATUS=OK"
    Else
        LogLine "STATUS=ERROR: shared keyboard/pad input state check failed"
    End If
    WriteResult mLog
End Sub

'================================================
' RunUiMenuTest
'================================================
Private Sub RunUiMenuTest()
    Dim ok               As Boolean
    Dim act              As Long
    Dim arg              As Long
    Dim slotAfter        As Long
    Dim muteVal          As Boolean
    Dim volAfter         As Long
    Dim syncAct          As Long
    Dim machineAct       As Long
    Dim machineArg       As Long
    Dim backClosed       As Boolean
    Dim captureOk        As Boolean
    Dim keypadOk         As Boolean
    Dim roundtripOk      As Boolean
    Dim filterOn         As Boolean
    Dim topmostOn        As Boolean
    Dim gamepadAfter     As Boolean
    Dim focusPauseAfter  As Boolean
    Dim tabAfter7        As Long
    Dim tabAfterPrev     As Long
    Dim tabAfterReset    As Long
    Dim hudOff           As Boolean
    Dim hudEnabledAfter  As Boolean
    Dim hudCompactAfter  As Boolean
    Dim hudDetailedAfter As Boolean
    Dim hudClearAfter    As Boolean
    Dim hudCornerAfter   As Long
    Dim notifyToggleOk   As Boolean
    Dim pointerCycleOk   As Boolean
    Dim osdHudOk         As Boolean
    Dim osdDetailOk      As Boolean
    Dim osdClearOk       As Boolean
    Dim osdClearNotifyOk As Boolean
    Dim osdNotifyOk      As Boolean
    Dim notifyExpired    As Boolean
    Dim notifySuppressOk As Boolean
    Dim notifyReplaceOk  As Boolean
    Dim hotDefaultsOk    As Boolean
    Dim hotLegacyOk      As Boolean
    Dim hotDedupOk       As Boolean
    Dim hotSortOk        As Boolean
    Dim uiPageIdx        As Long
    Dim infoCaptureOk    As Boolean
    Dim infoConflictOk   As Boolean
    Dim lbOk             As Boolean
    Dim hotCaptureOk     As Boolean
    Dim hotReservedOk    As Boolean
    Dim hotConflictOk    As Boolean
    Dim hotRoundtripOk   As Boolean
    Dim hotResetOk       As Boolean
    Dim fsComboOk        As Boolean
    Dim f11Hot           As Boolean
    Dim sharedOk         As Boolean
    Dim quitComboOk      As Boolean
    Dim titleOk          As Boolean
    Dim escEdgeOk        As Boolean
    Dim hotStr           As String
    Dim titleAfter       As String
    Dim bindStr          As String
    Dim defUp            As String
    Dim i                As Long
    Dim dx               As Long
    Dim dy               As Long
    Dim dw               As Long
    Dim dh               As Long
    Dim testDib(0 To 63) As Long
    Dim shotPath         As String
    Dim p                As String
    ok = True
    gMachine = MACHINE_YENO
    gMuted = False
    gMasterVolume = 50
    gBilinearFilter = False
    gGamepadEnabled = True
    gPauseOnFocusLoss = False
    gUseAudio = True
    gUiHudEnabled = False
    gUiHudMode = UI_HUD_MODE_CLEAR
    gUiHudCorner = UI_HUD_TL
    gUiNotifyEnabled = True
    gUiPointerMode = UI_POINTER_IDLE
    gFullscreenTopmost = False
    gLetterboxR = 0
    gLetterboxG = 0
    gLetterboxB = 0
    gCartLoaded = False
    gCartPath = ""
    gScvUiSlot = 1
    gUiHasBackdrop = False
    InputResetBindings
    UiHotkeys_Reset
    hotDefaultsOk = (UiHotkeys_GetKey(UI_HOT_PAUSE) = 113) And (UiHotkeys_GetKey(UI_HOT_STEP) = 114) And (UiHotkeys_GetKey(UI_HOT_RESET) = 115) And (UiHotkeys_GetKey(UI_HOT_QUICK_SAVE) = 116) And (UiHotkeys_GetKey(UI_HOT_QUICK_LOAD) = 117) And (UiHotkeys_GetKey(UI_HOT_MUTE) = 118) And (UiHotkeys_GetKey(UI_HOT_SCREENSHOT) = 123) And (UiHotkeys_GetKey(UI_HOT_VOL_DOWN) = 120) And (UiHotkeys_GetKey(UI_HOT_VOL_UP) = 119) And (UiHotkeys_GetKey(UI_HOT_INFO) = 112) And (UiHotkeys_GetKey(UI_HOT_MENU) = 27) And (UiHotkeys_GetKey(UI_HOT_FULLSCREEN) = 122) And (UiHotkeys_GetKey(UI_HOT_OPEN_MEDIA) = 121) And (UiHotkeys_ActionLabel(UI_HOT_INFO) = "Toggle Info Overlay") And (UiHotkeys_ActionLabel(UI_HOT_OPEN_MEDIA) = "Open Media")
    UiFullscreen_Init 0
    UiPresent_Init
    ScvUiHost_Build
    uiPageIdx = Ui_FindPage("ui")
    hotSortOk = (uiPageIdx >= 0) And (gUiPageItems(uiPageIdx) = 24)
    For i = 0 To UI_HOT_COUNT - 1
        act = UiHotkeys_DisplayAction(i)
        If act < 0 Then
            hotSortOk = False
        ElseIf gUiItemKey(uiPageIdx, 9 + i) <> "hot_" & CStr(act) Then
            hotSortOk = False
        ElseIf gUiItemValue(uiPageIdx, 9 + i) <> UiHotkeys_KeyName(UiHotkeys_GetKey(act)) Then
            hotSortOk = False
        End If
    Next i
    If hotSortOk Then
        If gUiItemValue(uiPageIdx, 9) <> "Esc" Or gUiItemValue(uiPageIdx, 21) <> "F12" Then hotSortOk = False
        If gUiItemKey(uiPageIdx, 9) <> "hot_" & CStr(UI_HOT_MENU) Then hotSortOk = False
        If gUiItemKey(uiPageIdx, 10) <> "hot_" & CStr(UI_HOT_INFO) Then hotSortOk = False
        If gUiItemKey(uiPageIdx, 17) <> "hot_" & CStr(UI_HOT_VOL_UP) Then hotSortOk = False
        If gUiItemKey(uiPageIdx, 18) <> "hot_" & CStr(UI_HOT_VOL_DOWN) Then hotSortOk = False
    End If
    Ui_NotifyClear
    Ui_Open
    Ui_Render
    p = mOutDir & "\ui_main.ppm"
    If Not UiPresent_SavePpm(p) Then ok = False
    For i = 1 To 7
        Call Ui_Input(UI_ACT_TAB_NEXT, True, 1000 + i * 2)
        ScvUiHost_ProcessRequests
    Next i
    tabAfter7 = Ui_GetPageIndex()
    Call Ui_Input(UI_ACT_TAB_PREV, True, 1030)
    ScvUiHost_ProcessRequests
    tabAfterPrev = Ui_GetPageIndex()
    Call Ui_Input(UI_ACT_TAB_NEXT, True, 1040)
    Ui_ResetInput
    Call Ui_Input(UI_ACT_TAB_NEXT, True, 1050)
    ScvUiHost_ProcessRequests
    tabAfterReset = Ui_GetPageIndex()
    Ui_Render
    If Not UiPresent_SavePpm(mOutDir & "\ui_state.ppm") Then ok = False
    Call Ui_Input(UI_ACT_RIGHT, True, 1100)
    Call Ui_Input(UI_ACT_RIGHT, False, 1101)
    ScvUiHost_ProcessRequests
    slotAfter = gScvUiSlot
    Ui_GotoPageByKey "audio"
    ScvUiHost_ProcessRequests
    Ui_Render
    If Not UiPresent_SavePpm(mOutDir & "\ui_audio.ppm") Then ok = False
    Call Ui_Input(UI_ACT_CONFIRM, True, 1200)
    Call Ui_Input(UI_ACT_CONFIRM, False, 1201)
    ScvUiHost_ProcessRequests
    muteVal = gMuted
    syncAct = ScvUiHost_TakeAction(arg)
    Call Ui_Input(UI_ACT_DOWN, True, 1300)
    Call Ui_Input(UI_ACT_DOWN, False, 1301)
    Call Ui_Input(UI_ACT_RIGHT, True, 1310)
    Call Ui_Input(UI_ACT_RIGHT, False, 1311)
    ScvUiHost_ProcessRequests
    volAfter = gMasterVolume
    Call ScvUiHost_TakeAction(arg)
    Ui_GotoPageByKey "video"
    ScvUiHost_ProcessRequests
    Call Ui_Input(UI_ACT_DOWN, True, 1350)
    Call Ui_Input(UI_ACT_DOWN, False, 1351)
    Call Ui_Input(UI_ACT_CONFIRM, True, 1352)
    Call Ui_Input(UI_ACT_CONFIRM, False, 1353)
    ScvUiHost_ProcessRequests
    topmostOn = gFullscreenTopmost And UiFullscreen_GetTopmost()
    Call Ui_Input(UI_ACT_DOWN, True, 1354)
    Call Ui_Input(UI_ACT_DOWN, False, 1355)
    Call Ui_Input(UI_ACT_CONFIRM, True, 1360)
    Call Ui_Input(UI_ACT_CONFIRM, False, 1361)
    ScvUiHost_ProcessRequests
    filterOn = gBilinearFilter
    Ui_Render
    If Not UiPresent_SavePpm(mOutDir & "\ui_video.ppm") Then ok = False
    Ui_GotoPageByKey "input"
    ScvUiHost_ProcessRequests
    Ui_Render
    If Not UiPresent_SavePpm(mOutDir & "\ui_input.ppm") Then ok = False
    Call Ui_Input(UI_ACT_CONFIRM, True, 1400)
    Call Ui_Input(UI_ACT_CONFIRM, False, 1401)
    ScvUiHost_ProcessRequests
    Ui_Render
    If Not UiPresent_SavePpm(mOutDir & "\ui_capture.ppm") Then ok = False
    Call ScvUiHost_CaptureKey(90, 1420)
    ScvUiHost_ProcessRequests
    captureOk = (Not Ui_IsCapturing()) And (InputBindingDisplay(SCV_BIND_P1_UP) = "Z")
    Call InputBindAction(SCV_BIND_KEYPAD_EN, 81)
    keypadOk = (InputBindingDisplay(SCV_BIND_KEYPAD_EN) = "Q")
    bindStr = InputBindingsGetString()
    InputResetBindings
    InputBindingsSetString bindStr
    roundtripOk = (InputBindingDisplay(SCV_BIND_P1_UP) = "Z") And (InputBindingDisplay(SCV_BIND_KEYPAD_EN) = "Q")
    InputResetBindings
    defUp = InputBindingDisplay(SCV_BIND_P1_UP)
    ScvUiHost_Refresh
    Ui_GotoPageByKey "system"
    ScvUiHost_ProcessRequests
    Call Ui_Input(UI_ACT_CONFIRM, True, 1500)
    Call Ui_Input(UI_ACT_CONFIRM, False, 1501)
    ScvUiHost_ProcessRequests
    machineAct = ScvUiHost_TakeAction(machineArg)
    gMachine = MACHINE_EPOCH
    ScvUiHost_Refresh
    titleAfter = gUiTitle
    gMachine = MACHINE_YENO
    ScvUiHost_Refresh
    titleOk = (titleAfter = "Epoch Super Cassette Vision") And (gUiTitle = "Yeno Super Cassette Vision")
    Call Ui_Input(UI_ACT_DOWN, True, 1520)
    Call Ui_Input(UI_ACT_DOWN, False, 1521)
    Call Ui_Input(UI_ACT_CONFIRM, True, 1530)
    Call Ui_Input(UI_ACT_CONFIRM, False, 1531)
    ScvUiHost_ProcessRequests
    gamepadAfter = gGamepadEnabled
    Call Ui_Input(UI_ACT_DOWN, True, 1532)
    Call Ui_Input(UI_ACT_DOWN, False, 1533)
    Call Ui_Input(UI_ACT_CONFIRM, True, 1534)
    Call Ui_Input(UI_ACT_CONFIRM, False, 1535)
    ScvUiHost_ProcessRequests
    focusPauseAfter = gPauseOnFocusLoss
    Call Ui_Input(UI_ACT_DOWN, True, 1536)
    Call Ui_Input(UI_ACT_DOWN, False, 1537)
    Call Ui_Input(UI_ACT_CONFIRM, True, 1538)
    Call Ui_Input(UI_ACT_CONFIRM, False, 1539)
    ScvUiHost_ProcessRequests
    pointerCycleOk = (gUiPointerMode = UI_POINTER_ALWAYS)
    Call Ui_Input(UI_ACT_CONFIRM, True, 1540)
    Call Ui_Input(UI_ACT_CONFIRM, False, 1541)
    ScvUiHost_ProcessRequests
    pointerCycleOk = pointerCycleOk And (gUiPointerMode = UI_POINTER_NEVER)
    Call Ui_Input(UI_ACT_CONFIRM, True, 1542)
    Call Ui_Input(UI_ACT_CONFIRM, False, 1543)
    ScvUiHost_ProcessRequests
    pointerCycleOk = pointerCycleOk And (gUiPointerMode = UI_POINTER_IDLE)
    Ui_Render
    If Not UiPresent_SavePpm(mOutDir & "\ui_system.ppm") Then ok = False
    Ui_GotoPageByKey "ui"
    ScvUiHost_ProcessRequests
    Ui_Render
    If Not UiPresent_SavePpm(mOutDir & "\ui_ui.ppm") Then ok = False
    hudOff = Not gUiHudEnabled
    Call Ui_Input(UI_ACT_CONFIRM, True, 1710)
    Call Ui_Input(UI_ACT_CONFIRM, False, 1711)
    ScvUiHost_ProcessRequests
    hudEnabledAfter = gUiHudEnabled
    Call Ui_Input(UI_ACT_DOWN, True, 1720)
    Call Ui_Input(UI_ACT_DOWN, False, 1721)
    Call Ui_Input(UI_ACT_CONFIRM, True, 1722)
    Call Ui_Input(UI_ACT_CONFIRM, False, 1723)
    ScvUiHost_ProcessRequests
    hudCompactAfter = (gUiHudMode = UI_HUD_MODE_COMPACT)
    Call Ui_Input(UI_ACT_CONFIRM, True, 1724)
    Call Ui_Input(UI_ACT_CONFIRM, False, 1725)
    ScvUiHost_ProcessRequests
    hudDetailedAfter = (gUiHudMode = UI_HUD_MODE_DETAILED)
    Call Ui_Input(UI_ACT_CONFIRM, True, 1726)
    Call Ui_Input(UI_ACT_CONFIRM, False, 1727)
    ScvUiHost_ProcessRequests
    hudClearAfter = (gUiHudMode = UI_HUD_MODE_CLEAR)
    Call Ui_Input(UI_ACT_DOWN, True, 1730)
    Call Ui_Input(UI_ACT_DOWN, False, 1731)
    Call Ui_Input(UI_ACT_CONFIRM, True, 1732)
    Call Ui_Input(UI_ACT_CONFIRM, False, 1733)
    ScvUiHost_ProcessRequests
    hudCornerAfter = gUiHudCorner
    Call Ui_Input(UI_ACT_DOWN, True, 1740)
    Call Ui_Input(UI_ACT_DOWN, False, 1741)
    Call Ui_Input(UI_ACT_CONFIRM, True, 1742)
    Call Ui_Input(UI_ACT_CONFIRM, False, 1743)
    ScvUiHost_ProcessRequests
    notifyToggleOk = Not gUiNotifyEnabled
    Call Ui_Input(UI_ACT_CONFIRM, True, 1744)
    Call Ui_Input(UI_ACT_CONFIRM, False, 1745)
    ScvUiHost_ProcessRequests
    Call Ui_Input(UI_ACT_DOWN, True, 1756)
    Call Ui_Input(UI_ACT_DOWN, False, 1757)
    Call Ui_Input(UI_ACT_RIGHT, True, 1758)
    Call Ui_Input(UI_ACT_RIGHT, False, 1759)
    ScvUiHost_ProcessRequests
    Call Ui_Input(UI_ACT_DOWN, True, 1760)
    Call Ui_Input(UI_ACT_DOWN, False, 1761)
    Call Ui_Input(UI_ACT_RIGHT, True, 1762)
    Call Ui_Input(UI_ACT_RIGHT, False, 1763)
    ScvUiHost_ProcessRequests
    Call Ui_Input(UI_ACT_DOWN, True, 1764)
    Call Ui_Input(UI_ACT_DOWN, False, 1765)
    Call Ui_Input(UI_ACT_RIGHT, True, 1766)
    Call Ui_Input(UI_ACT_RIGHT, False, 1767)
    ScvUiHost_ProcessRequests
    lbOk = (gLetterboxR = 8) And (gLetterboxG = 8) And (gLetterboxB = 8)
    Call Ui_Input(UI_ACT_DOWN, True, 1770)
    Call Ui_Input(UI_ACT_DOWN, False, 1771)
    Call Ui_Input(UI_ACT_DOWN, True, 1772)
    Call Ui_Input(UI_ACT_DOWN, False, 1773)
    ScvUiHost_ProcessRequests
    Ui_Render
    If Not UiPresent_SavePpm(mOutDir & "\ui_ui_scrolled.ppm") Then ok = False
    Call Ui_Input(UI_ACT_CONFIRM, True, 1772)
    Call Ui_Input(UI_ACT_CONFIRM, False, 1773)
    ScvUiHost_ProcessRequests
    Call ScvUiHost_CaptureKey(9, 1774)
    hotReservedOk = Ui_IsCapturing() And (UiHotkeys_GetKey(UI_HOT_INFO) = 112)
    Call ScvUiHost_CaptureKey(27, 1775)
    Call Ui_Input(UI_ACT_CONFIRM, True, 1776)
    Call Ui_Input(UI_ACT_CONFIRM, False, 1777)
    ScvUiHost_ProcessRequests
    Call ScvUiHost_CaptureKey(121, 1778)
    ScvUiHost_ProcessRequests
    infoCaptureOk = (Not Ui_IsCapturing()) And (UiHotkeys_GetKey(UI_HOT_INFO) = 121)
    UiHotkeys_SetKey UI_HOT_STEP, 121
    hotConflictOk = (UiHotkeys_GetKey(UI_HOT_INFO) = 0) And (UiHotkeys_GetKey(UI_HOT_STEP) = 121)
    UiHotkeys_Reset
    UiHotkeys_SetKey UI_HOT_SCREENSHOT, 121
    hotStr = UiHotkeys_GetString()
    UiHotkeys_Reset
    UiHotkeys_SetString hotStr
    hotRoundtripOk = (UiHotkeys_GetKey(UI_HOT_SCREENSHOT) = 121) And (UiHotkeys_GetKey(UI_HOT_PAUSE) = 113) And (UiHotkeys_ActionForKey(113) = UI_HOT_PAUSE) And (UiHotkeys_GetKey(UI_HOT_INFO) = 112) And (UiHotkeys_GetKey(UI_HOT_VOL_UP) = 119) And (UiHotkeys_GetKey(UI_HOT_VOL_DOWN) = 120)
    fsComboOk = UiHotkeys_IsFullscreenCombo(13, 4) And (Not UiHotkeys_IsFullscreenCombo(13, 0))
    f11Hot = (UiHotkeys_ActionForKey(122) = UI_HOT_FULLSCREEN)
    quitComboOk = UiHotkeys_HandleQuitKey(115, 4) And (Not UiHotkeys_HandleQuitKey(115, 0)) And (UiHotkeys_ActionForKeyMod(115, 4) = -1) And (UiHotkeys_ActionForKeyMod(115, 0) = UI_HOT_RESET) And (UiHotkeys_ActionForKeyMod(113, 4) = -1) And (UiHotkeys_ActionForKeyMod(113, 2) = -1)
    Call Ui_Input(UI_ACT_DOWN, True, 1802)
    Call Ui_Input(UI_ACT_DOWN, False, 1803)
    ScvUiHost_ProcessRequests
    Call Ui_Input(UI_ACT_CONFIRM, True, 1804)
    Call Ui_Input(UI_ACT_CONFIRM, False, 1805)
    ScvUiHost_ProcessRequests
    Call ScvUiHost_CaptureKey(121, 1806)
    ScvUiHost_ProcessRequests
    hotCaptureOk = (Not Ui_IsCapturing()) And (UiHotkeys_GetKey(UI_HOT_PAUSE) = 121)
    UiHotkeys_SetKey UI_HOT_INFO, 119
    infoConflictOk = (UiHotkeys_GetKey(UI_HOT_INFO) = 119) And (UiHotkeys_GetKey(UI_HOT_VOL_UP) = 0)
    For i = 1 To 11
        Call Ui_Input(UI_ACT_DOWN, True, 1810 + i)
        Call Ui_Input(UI_ACT_DOWN, False, 1830 + i)
    Next i
    ScvUiHost_ProcessRequests
    Call Ui_Input(UI_ACT_CONFIRM, True, 1850)
    Call Ui_Input(UI_ACT_CONFIRM, False, 1851)
    ScvUiHost_ProcessRequests
    hotResetOk = (UiHotkeys_GetKey(UI_HOT_SCREENSHOT) = 123) And (UiHotkeys_GetKey(UI_HOT_PAUSE) = 113) And (UiHotkeys_GetKey(UI_HOT_VOL_DOWN) = 120) And (UiHotkeys_GetKey(UI_HOT_VOL_UP) = 119) And (UiHotkeys_GetKey(UI_HOT_INFO) = 112) And (UiHotkeys_GetKey(UI_HOT_MENU) = 27) And (UiHotkeys_GetKey(UI_HOT_FULLSCREEN) = 122) And (UiHotkeys_GetKey(UI_HOT_OPEN_MEDIA) = 121)
    UiHotkeys_SetString "113;114;115;116;117;118;123;189;187"
    hotLegacyOk = (UiHotkeys_GetKey(UI_HOT_VOL_DOWN) = 120) And (UiHotkeys_GetKey(UI_HOT_VOL_UP) = 119) And (UiHotkeys_GetKey(UI_HOT_INFO) = 112)
    UiHotkeys_SetString "121;114;115;116;117;118;123;189;187"
    hotLegacyOk = hotLegacyOk And (UiHotkeys_GetKey(UI_HOT_PAUSE) = 121) And (UiHotkeys_GetKey(UI_HOT_VOL_DOWN) = 189) And (UiHotkeys_GetKey(UI_HOT_VOL_UP) = 187) And (UiHotkeys_GetKey(UI_HOT_INFO) = 112)
    UiHotkeys_SetString "112;114;115;116;117;118;123;189;187"
    hotDedupOk = (UiHotkeys_GetKey(UI_HOT_PAUSE) = 112) And (UiHotkeys_GetKey(UI_HOT_INFO) = 0)
    UiHotkeys_Reset
    Ui_GotoPageByKey "ui"
    Call Ui_Input(UI_ACT_HOME, True, 1900)
    Call Ui_Input(UI_ACT_HOME, False, 1901)
    Call Ui_Input(UI_ACT_DOWN, True, 1902)
    Call Ui_Input(UI_ACT_DOWN, False, 1903)
    ScvUiHost_ProcessRequests
    Ui_NotifyClear
    Call Ui_Tick(2000)
    Ui_Render
    If Not UiPresent_SavePpm(mOutDir & "\ui_footer_start.ppm") Then ok = False
    Call Ui_Tick(4900)
    Ui_Render
    If Not UiPresent_SavePpm(mOutDir & "\ui_footer_wait.ppm") Then ok = False
    Call Ui_Tick(5200)
    Ui_Render
    If Not UiPresent_SavePpm(mOutDir & "\ui_footer_scroll.ppm") Then ok = False
    Call Ui_Tick(8520)
    Ui_Render
    If Not UiPresent_SavePpm(mOutDir & "\ui_footer_end.ppm") Then ok = False
    Call Ui_Tick(11020)
    Ui_Render
    If Not UiPresent_SavePpm(mOutDir & "\ui_footer_loop.ppm") Then ok = False
    gFrameBase = 1
    ScvUiHost_CaptureBackdrop
    Ui_GotoPageByKey "main"
    ScvUiHost_ProcessRequests
    Ui_Render
    If Not UiPresent_SavePpm(mOutDir & "\ui_backdrop.ppm") Then ok = False
    Call Ui_Input(UI_ACT_BACK, True, 1600)
    Call Ui_Input(UI_ACT_BACK, False, 1601)
    backClosed = Not Ui_IsOpen()
    gUiHudEnabled = True
    gUiHudMode = UI_HUD_MODE_COMPACT
    ScvUiHost_UpdateHud 59.9, False
    Ui_NotifyClear
    Ui_NotifyTick 1800
    UiOsd_Render
    osdHudOk = UiOsd_HasContent()
    If Not UiPresent_SaveOsdPpm(mOutDir & "\ui_osd_hud.ppm") Then ok = False
    gUiHudMode = UI_HUD_MODE_DETAILED
    ScvUiHost_UpdateHud 60#, True
    UiOsd_Render
    osdDetailOk = UiOsd_HasContent()
    If Not UiPresent_SaveOsdPpm(mOutDir & "\ui_osd_detail.ppm") Then ok = False
    gUiHudMode = UI_HUD_MODE_CLEAR
    ScvUiHost_UpdateHud 60#, False
    Ui_NotifyClear
    Ui_NotifyTick 1900
    UiOsd_Render
    osdClearOk = UiOsd_HasContent() And (gUiOsdRectCount = 1) And gUiOsdRectTransparent(0) And OsdClearStyleOk()
    If Not UiPresent_SaveOsdPpm(mOutDir & "\ui_osd_clear.ppm") Then ok = False
    ScvUiHost_NotifyScreenshot True, 1950
    Ui_NotifyTick 1950
    ScvUiHost_UpdateHud 60#, False
    UiOsd_Render
    osdClearNotifyOk = UiOsd_HasContent() And (gUiOsdRectCount = 2) And gUiOsdRectTransparent(0) And gUiOsdRectTransparent(1) And OsdClearStyleOk()
    If Not UiPresent_SaveOsdPpm(mOutDir & "\ui_osd_clear_notify.ppm") Then ok = False
    Ui_NotifyTick 9000
    gUiHudMode = UI_HUD_MODE_COMPACT
    ScvUiHost_UpdateHud 60#, False
    gUiNotifyEnabled = False
    Ui_NotifyClear
    ScvUiHost_NotifyScreenshot False, 2000
    notifySuppressOk = Not Ui_NotifyActive()
    gUiNotifyEnabled = True
    ScvUiHost_NotifyScreenshot True, 2100
    Ui_NotifyTick 2100
    ScvUiHost_UpdateHud 60#, False
    UiOsd_Render
    osdNotifyOk = UiOsd_HasContent() And Ui_NotifyActive() And (Ui_NotifyKind() = UI_NOTIFY_SCREENSHOT)
    If Not UiPresent_SaveOsdPpm(mOutDir & "\ui_osd_notify.ppm") Then ok = False
    Ui_NotifyTick 5000
    notifyExpired = Not Ui_NotifyActive()
    gUiNotifyEnabled = False
    ScvUiHost_Notify "hidden", UI_NOTIFY_INFO, 6000
    notifySuppressOk = notifySuppressOk And (Not Ui_NotifyActive())
    gUiNotifyEnabled = True
    Ui_NotifyClear
    Ui_Notify "First", UI_NOTIFY_INFO, 3000, 1000
    Ui_Notify "Second", UI_NOTIFY_SUCCESS, 3500, 1800
    notifyReplaceOk = Ui_NotifyActive() And (Ui_NotifyText() = "Second") And (Ui_NotifyKind() = UI_NOTIFY_SUCCESS) And (Ui_NotifyTimeLeft(3500) = 1800)
    Ui_NotifyTick 4200
    notifyReplaceOk = notifyReplaceOk And Ui_NotifyActive() And (Ui_NotifyText() = "Second")
    Ui_NotifyTick 5300
    notifyReplaceOk = notifyReplaceOk And (Not Ui_NotifyActive())
    sharedOk = True
    Call UiKeys_ActionForKey(38, 0, act)
    If act <> UI_ACT_UP Then sharedOk = False
    UiVideo_Init 8, 8, 4, 3
    If Not UiVideo_DestRect(800, 800, dx, dy, dw, dh) Then sharedOk = False
    If dx <> 0 Or dy <> 100 Or dw <> 800 Or dh <> 600 Then sharedOk = False
    For i = 0 To 63
        testDib(i) = (i * 65793) And &HFFFFFF
    Next i
    If Not UiVideo_SaveBmp(mOutDir & "\test_video.bmp", testDib, 8, 8) Then sharedOk = False
    If Len(Dir$(mOutDir & "\test_video.bmp")) = 0 Then sharedOk = False
    shotPath = ""
    If Not UiScreenshot_TakeDib(mOutDir, testDib, 8, 8, shotPath) Then sharedOk = False
    If Len(shotPath) = 0 Or Len(Dir$(shotPath)) = 0 Then sharedOk = False
    shotPath = ""
    If Not UiScreenshot_TakeDibPtr(mOutDir, VarPtr(testDib(0)), 8, 8, shotPath) Then sharedOk = False
    If Len(shotPath) = 0 Or Len(Dir$(shotPath)) = 0 Then sharedOk = False
    If UiSlots_MakePath(mOutDir, "slot", ".ss1") <> (mOutDir & "\slot.ss1") Then sharedOk = False
    If Not UiSlots_EnsureDir(mOutDir & "\slottest") Then sharedOk = False
    If Len(Dir$(mOutDir & "\slottest", vbDirectory)) = 0 Then sharedOk = False
    UiIni_Set "TestKey", "42"
    If UiIni_GetLong("TestKey", 0) <> 42 Then sharedOk = False
    UiIni_Save mOutDir & "\test.ini"
    UiIni_Load mOutDir & "\test.ini"
    If UiIni_Get("TestKey", "") <> "42" Then sharedOk = False
    If UiGamepad_Count() < 0 Or UiGamepad_Count() > 2 Then sharedOk = False
    If UiWindow_FormatRect(10, 20, 640, 480) <> "10,20,640,480" Then sharedOk = False
    If Not UiWindow_ParseRect("10,20,640,480", dx, dy, dw, dh) Then sharedOk = False
    If dx <> 10 Or dy <> 20 Or dw <> 640 Or dh <> 480 Then sharedOk = False
    If UiWindow_ParseRect("bad", dx, dy, dw, dh) Then sharedOk = False
    If Len(UiWindow_GetPlacementString(0)) <> 0 Then sharedOk = False
    If UiFullscreen_HandleKey(13, 4) Then sharedOk = False
    UiKeys_ResetMenuKey
    escEdgeOk = UiKeys_MenuToggleEdge(27)
    If UiKeys_MenuToggleEdge(27) Then escEdgeOk = False
    UiKeys_MenuKeyUp 27
    If Not UiKeys_MenuToggleEdge(27) Then escEdgeOk = False
    UiKeys_MenuKeyUp 27
    UiKeys_ResetMenuKey
    UiVideo_Shutdown
    If gUiPageCount <> 7 Then ok = False
    If tabAfter7 <> 0 Then ok = False
    If tabAfterPrev <> 6 Then ok = False
    If tabAfterReset <> 1 Then ok = False
    If slotAfter <> 2 Then ok = False
    If Not muteVal Then ok = False
    If volAfter <> 55 Then ok = False
    If syncAct <> SCVUI_ACT_SYNC_AUDIO Then ok = False
    If Not filterOn Then ok = False
    If Not captureOk Then ok = False
    If Not keypadOk Then ok = False
    If Not roundtripOk Then ok = False
    If defUp <> "Up" Then ok = False
    If machineAct <> SCVUI_ACT_MACHINE Then ok = False
    If machineArg <> MACHINE_EPOCH Then ok = False
    If gamepadAfter Then ok = False
    If Not focusPauseAfter Then ok = False
    If Not backClosed Then ok = False
    If Not hudOff Then ok = False
    If Not hudEnabledAfter Then ok = False
    If Not hudCompactAfter Then ok = False
    If Not hudDetailedAfter Then ok = False
    If Not hudClearAfter Then ok = False
    If hudCornerAfter <> UI_HUD_TR Then ok = False
    If Not notifyToggleOk Then ok = False
    If Not pointerCycleOk Then ok = False
    If Not topmostOn Then ok = False
    If Not osdHudOk Then ok = False
    If Not osdDetailOk Then ok = False
    If Not osdClearOk Then ok = False
    If Not osdClearNotifyOk Then ok = False
    If Not osdNotifyOk Then ok = False
    If Not notifyExpired Then ok = False
    If Not notifySuppressOk Then ok = False
    If Not lbOk Then ok = False
    If Not hotCaptureOk Then ok = False
    If Not hotReservedOk Then ok = False
    If Not hotConflictOk Then ok = False
    If Not hotRoundtripOk Then ok = False
    If Not hotResetOk Then ok = False
    If Not fsComboOk Then ok = False
    If Not f11Hot Then ok = False
    If Not notifyReplaceOk Then ok = False
    If Not hotDefaultsOk Then ok = False
    If Not hotLegacyOk Then ok = False
    If Not hotDedupOk Then ok = False
    If Not hotSortOk Then ok = False
    If Not infoCaptureOk Then ok = False
    If Not infoConflictOk Then ok = False
    If Not quitComboOk Then ok = False
    If Not titleOk Then ok = False
    If Not escEdgeOk Then ok = False
    If Not sharedOk Then ok = False
    LogLine "UI_VERSION=" & UI_VERSION_TEXT
    LogLine "UI_PAGES=" & CStr(gUiPageCount)
    LogLine "UI_TAB_AFTER_7=" & CStr(tabAfter7)
    LogLine "UI_TAB_AFTER_PREV=" & CStr(tabAfterPrev)
    LogLine "UI_TAB_AFTER_RESET=" & CStr(tabAfterReset)
    LogLine "UI_SLOT_AFTER=" & CStr(slotAfter)
    LogLine "UI_MUTE=" & Bool01(muteVal)
    LogLine "UI_VOLUME=" & CStr(volAfter)
    LogLine "UI_SYNC_ACTION=" & CStr(syncAct)
    LogLine "UI_FILTER=" & Bool01(filterOn)
    LogLine "UI_TOPMOST=" & Bool01(topmostOn)
    LogLine "UI_CAPTURE_BOUND=" & BoolWord(captureOk)
    LogLine "UI_KEYPAD_BIND=" & BoolWord(keypadOk)
    LogLine "UI_BIND_ROUNDTRIP=" & BoolWord(roundtripOk)
    LogLine "UI_DEFAULT_P1UP=" & defUp
    LogLine "UI_MACHINE_ACTION=" & CStr(machineAct)
    LogLine "UI_MACHINE_ARG=" & CStr(machineArg)
    LogLine "UI_GAMEPAD=" & Bool01(gamepadAfter)
    LogLine "UI_FOCUS_PAUSE=" & Bool01(focusPauseAfter)
    LogLine "UI_BACK_CLOSED=" & BoolWord(backClosed)
    LogLine "UI_HUD_OFF=" & Bool01(hudOff)
    LogLine "UI_HUD_ON=" & Bool01(hudEnabledAfter)
    LogLine "UI_HUD_DETAILED=" & Bool01(hudDetailedAfter)
    LogLine "UI_HUD_CLEAR=" & Bool01(hudClearAfter)
    LogLine "UI_HUD_CORNER=" & CStr(hudCornerAfter)
    LogLine "UI_NOTIFY_TOGGLE=" & Bool01(notifyToggleOk)
    LogLine "UI_POINTER_CYCLE=" & Bool01(pointerCycleOk)
    LogLine "UI_OSD_HUD=" & BoolWord(osdHudOk)
    LogLine "UI_OSD_DETAIL=" & BoolWord(osdDetailOk)
    LogLine "UI_OSD_CLEAR=" & BoolWord(osdClearOk)
    LogLine "UI_OSD_CLEAR_NOTIFY=" & BoolWord(osdClearNotifyOk)
    LogLine "UI_OSD_NOTIFY=" & BoolWord(osdNotifyOk)
    LogLine "UI_NOTIFY_EXPIRED=" & BoolWord(notifyExpired)
    LogLine "UI_NOTIFY_SUPPRESS=" & BoolWord(notifySuppressOk)
    LogLine "UI_NOTIFY_REPLACE=" & BoolWord(notifyReplaceOk)
    LogLine "UI_HOT_DEFAULTS=" & BoolWord(hotDefaultsOk)
    LogLine "UI_HOT_LEGACY=" & BoolWord(hotLegacyOk)
    LogLine "UI_HOT_DEDUP=" & BoolWord(hotDedupOk)
    LogLine "UI_HOT_SORTED=" & BoolWord(hotSortOk)
    LogLine "UI_HOT_INFO=" & BoolWord(infoCaptureOk)
    LogLine "UI_HOT_INFO_CONFLICT=" & BoolWord(infoConflictOk)
    LogLine "UI_LETTERBOX=" & BoolWord(lbOk)
    LogLine "UI_HOT_CAPTURE=" & BoolWord(hotCaptureOk)
    LogLine "UI_HOT_RESERVED=" & BoolWord(hotReservedOk)
    LogLine "UI_HOT_CONFLICT=" & BoolWord(hotConflictOk)
    LogLine "UI_HOT_ROUNDTRIP=" & BoolWord(hotRoundtripOk)
    LogLine "UI_HOT_RESET=" & BoolWord(hotResetOk)
    LogLine "UI_FULLSCREEN_COMBO=" & BoolWord(fsComboOk)
    LogLine "UI_F11_HOT=" & BoolWord(f11Hot)
    LogLine "UI_QUIT_COMBO=" & BoolWord(quitComboOk)
    LogLine "UI_TITLE_AFTER=" & titleAfter
    LogLine "UI_TITLE_OK=" & BoolWord(titleOk)
    LogLine "UI_ESC_EDGE=" & BoolWord(escEdgeOk)
    LogLine "UI_SHARED_OK=" & BoolWord(sharedOk)
    If ok Then
        LogLine "STATUS=OK"
    Else
        LogLine "STATUS=ERROR: ui menu self-test failed"
    End If
    WriteResult mLog
End Sub

'================================================
' OsdClearStyleOk
'================================================
Private Function OsdClearStyleOk() As Boolean
    Dim i     As Long
    Dim c     As Long
    Dim white As Long
    Dim black As Long
    For i = 0 To UI_PIXELS - 1
        c = gUiOsdPix(i)
        If c = UI_COL_WHITE Then
            white = white + 1
        ElseIf c = 0 Then
            black = black + 1
        ElseIf c <> UI_COL_OSD_KEY Then
            Exit Function
        End If
    Next i
    OsdClearStyleOk = (white > 0) And (black > 0)
End Function

'================================================
' RunSoundSelfTest
'================================================
Private Sub RunSoundSelfTest()
    Dim l                As Long
    Dim tonePkt(0 To 2)  As Long
    Dim noisePkt(0 To 8) As Long
    Dim pcmPkt(0 To 20)  As Long
    Dim peak             As Long
    Dim changes          As Long
    Dim ackBefore        As Long
    Dim ok               As Boolean
    Dim detail           As String
    ok = True
    detail = ""
    tonePkt(0) = &H80&: tonePkt(1) = &H35&: tonePkt(2) = &H15&
    SndSelfReset
    For l = 1 To 500: SoundCpuCycle: Next l
    ackBefore = gSndAck
    If Not SndSelfSendPacket(&H02&, tonePkt, 3, 8000) Then
        ok = False: detail = detail & " tone_handshake"
    End If
    For l = 1 To 12500
        SndSelfMeasure SoundCpuCycle(), peak, changes
    Next l
    LogLine "SNDTEST_TONE_PEAK=" & CStr(peak)
    LogLine "SNDTEST_TONE_CHANGES=" & CStr(changes)
    LogLine "SNDTEST_TONE_ACKS=" & CStr(gSndAck - ackBefore)
    LogLine "SNDTEST_TONE_MEAN=" & Format$(mSndTestSum / mSndTestN, "0.00") & " MIN=" & CStr(mSndTestMin) & " MAX=" & CStr(mSndTestMax)
    LogLine "SNDTEST_TONE_PC=" & Hex$(sndPC)
    If peak < 20 Or changes < 20 Or sndPC >= &H100& Then
        ok = False: detail = detail & " tone_output"
    End If
    noisePkt(0) = &H00&: noisePkt(1) = &H45&: noisePkt(2) = &H00&
    noisePkt(3) = &H45&: noisePkt(4) = &H1F&: noisePkt(5) = &H3E&
    noisePkt(6) = &H00&: noisePkt(7) = &H10&: noisePkt(8) = &H28&
    SndSelfReset
    For l = 1 To 500: SoundCpuCycle: Next l
    ackBefore = gSndAck
    If Not SndSelfSendPacket(&H01&, noisePkt, 9, 12000) Then
        ok = False: detail = detail & " noise_handshake"
    End If
    peak = 0: changes = 0
    For l = 1 To 12500
        SndSelfMeasure SoundCpuCycle(), peak, changes
    Next l
    LogLine "SNDTEST_NOISE_PEAK=" & CStr(peak)
    LogLine "SNDTEST_NOISE_CHANGES=" & CStr(changes)
    LogLine "SNDTEST_NOISE_ACKS=" & CStr(gSndAck - ackBefore)
    LogLine "SNDTEST_NOISE_MEAN=" & Format$(mSndTestSum / mSndTestN, "0.00") & " MIN=" & CStr(mSndTestMin) & " MAX=" & CStr(mSndTestMax)
    LogLine "SNDTEST_NOISE_PC=" & Hex$(sndPC)
    If peak < 20 Or changes < 5 Or sndPC >= &H100& Then
        ok = False: detail = detail & " noise_output"
    End If
    pcmPkt(0) = &H06&: pcmPkt(1) = &H64&: pcmPkt(2) = &H01&: pcmPkt(3) = &H00&
    pcmPkt(4) = &H99&
    For l = 5 To 19: pcmPkt(l) = &HAA&: Next l
    pcmPkt(20) = &HFE&
    SndSelfReset
    For l = 1 To 500: SoundCpuCycle: Next l
    ackBefore = gSndAck
    If Not SndSelfSendPacket(&H1F&, pcmPkt, 21, 100000) Then
        ok = False: detail = detail & " pcm_handshake"
    End If
    peak = 0: changes = 0
    For l = 1 To 12500
        SndSelfMeasure SoundCpuCycle(), peak, changes
    Next l
    LogLine "SNDTEST_PCM_PEAK=" & CStr(peak)
    LogLine "SNDTEST_PCM_CHANGES=" & CStr(changes)
    LogLine "SNDTEST_PCM_ACKS=" & CStr(gSndAck - ackBefore)
    LogLine "SNDTEST_PCM_MEAN=" & Format$(mSndTestSum / mSndTestN, "0.00") & " MIN=" & CStr(mSndTestMin) & " MAX=" & CStr(mSndTestMax)
    LogLine "SNDTEST_PCM_PC=" & Hex$(sndPC)
    If peak < 20 Or changes < 20 Or (gSndAck - ackBefore) < 20 Or sndPC >= &H100& Then
        ok = False: detail = detail & " pcm_output"
    End If
    If ok Then
        LogLine "STATUS=OK"
    Else
        LogLine "STATUS=ERROR:" & detail
    End If
    WriteResult mLog
End Sub

'================================================
' SndSelfReset
'================================================
Private Sub SndSelfReset()
    SoundCpuReset
    sndInReset = False
    gSndAcc = 0: gSndRawCount = 0
    gSndWrites = 0: gSndPcm = 0: gSndAck = 0: gSndPeak = 0
    mSndTestHasLast = False: mSndTestLast = 0
    mSndTestSum = 0: mSndTestMin = 0: mSndTestMax = 0: mSndTestN = 0
End Sub

'================================================
' SndSelfMeasure
'================================================
Private Sub SndSelfMeasure(ByVal pcm9 As Long, ByRef peak As Long, ByRef changes As Long)
    Dim av As Long
    av = Abs(pcm9)
    If av > peak Then peak = av
    If mSndTestHasLast Then
        If pcm9 <> mSndTestLast Then changes = changes + 1
    Else
        mSndTestHasLast = True
    End If
    mSndTestLast = pcm9
    mSndTestSum = mSndTestSum + pcm9
    mSndTestN = mSndTestN + 1
    If pcm9 < mSndTestMin Then mSndTestMin = pcm9
    If pcm9 > mSndTestMax Then mSndTestMax = pcm9
End Sub

'================================================
' SndSelfSendPacket
'================================================
Private Function SndSelfSendPacket(ByVal hdr As Long, ByRef params() As Long, ByVal count As Long, ByVal timeoutCycles As Long) As Boolean
    Dim i     As Long
    Dim guard As Long
    SndSelfSendPacket = False
    SoundHostWrite hdr
    For i = 0 To count - 1
        guard = 0
        Do While (sndPboReg And 1) = 0
            SoundCpuCycle
            guard = guard + 1
            If guard > timeoutCycles Then Exit Function
        Loop
        SoundHostWrite params(i)
        guard = 0
        Do While (sndPboReg And 1) <> 0
            SoundCpuCycle
            guard = guard + 1
            If guard > timeoutCycles Then Exit Function
        Loop
    Next i
    SndSelfSendPacket = True
End Function

#If SCV_DEBUG Then
'================================================
' RunFrameTrace
'================================================
Private Sub RunFrameTrace(ByVal n As Long)
    Dim i As Long
    gPcTraceLimit = n - 1
    gPcTraceIdx = 0
    gPcTraceOn = True
    Do While gPcTraceIdx < n
        MachineRunFrame
    Loop
    gPcTraceOn = False
    Open mOutDir & "\frame_pc_trace.txt" For Output As #1
    For i = 0 To n - 1
        Print #1, Right$("0000" & Hex$(gPcTracePC(i)), 4) & " " & CStr(gPcTraceCyc(i))
    Next i
    Close #1
    WriteResult "FRAME_TRACE_DONE=" & gPcTraceIdx & vbCrLf & "STATUS=OK"
End Sub
#End If

'================================================
' RunStateTest
'================================================
Private Sub RunStateTest()
    Dim sp      As String
    Dim i       As Long
    Dim h0      As String
    Dim h1      As String
    Dim h2      As String
    Dim hA      As String
    Dim savedOk As Boolean
    Dim loadOk  As Boolean
    sp = mOutDir & "\statetest.ss"
    InputTestSetHardware 0, 0, 0
    MachineReset
    For i = 1 To 100: MachineRunFrame: Next i
    h0 = FrameHash()
    savedOk = StateSave(sp)
    For i = 1 To 60: MachineRunFrame: Next i
    h1 = FrameHash()
    gLastError = ""
    loadOk = StateLoad(sp)
    For i = 1 To 60: MachineRunFrame: Next i
    h2 = FrameHash()
    MachineReset
    For i = 1 To 160: MachineRunFrame: Next i
    hA = FrameHash()
    LogLine "STATE_SAVED=" & savedOk
    LogLine "STATE_LOADED=" & loadOk
    LogLine "STATE_ERROR=" & gLastError
    LogLine "HASH_AT_SAVE=" & h0
    LogLine "HASH_SPLIT_AFTER_LOAD=" & h2
    LogLine "HASH_CONTINUOUS=" & hA
    LogLine "HASH_BEFORE_LOAD=" & h1
    If savedOk And loadOk And h2 = hA Then
        LogLine "STATUS=OK"
    Else
        LogLine "STATUS=ERROR: save state mismatch"
    End If
    WriteResult mLog
End Sub

'================================================
' ApplyScriptButtons
'================================================
Private Sub ApplyScriptButtons(ByVal frame As Long, ByVal buttons As Long)
    Dim down       As Boolean
    Dim ph         As Long
    Dim joy0       As Long
    Dim keypadMask As Long
    down = (frame >= 30 And buttons <> 0)
    joy0 = 0
    keypadMask = 0
    If down Then
        If (buttons And 1) <> 0 Then joy0 = joy0 Or &H01&
        If (buttons And 2) <> 0 Then joy0 = joy0 Or &H02&
        If (buttons And 4) <> 0 Then joy0 = joy0 Or &H04&
        If (buttons And 8) <> 0 Then joy0 = joy0 Or &H08&
        If (buttons And 16) <> 0 Then joy0 = joy0 Or &H10&
        If (buttons And 32) <> 0 Then joy0 = joy0 Or &H20&
    End If
    If down And ((buttons And 32) <> 0) Then keypadMask = keypadMask Or CLng(2 ^ 11)
    If mKfrMode Then
        joy0 = 0: keypadMask = 0
        If frame >= 20 And frame <= 23 Then keypadMask = keypadMask Or CLng(2 ^ 1)
        If frame >= 35 And frame <= 38 Then keypadMask = keypadMask Or CLng(2 ^ 1)
        If frame >= 50 And frame <= 54 Then
            keypadMask = keypadMask Or CLng(2 ^ 11)
            joy0 = joy0 Or &H30&
        End If
        If frame >= 700 Then
            ph = (frame - 700) Mod 90
            If ph < 4 Then joy0 = joy0 Or &H10&
            If ph >= 20 And ph < 24 Then joy0 = joy0 Or &H20&
            If ph >= 45 And ph < 49 Then joy0 = joy0 Or &H11&
        End If
    End If
    InputTestSetHardware joy0, 0, keypadMask
End Sub

'================================================
' FrameHash
'================================================
Public Function FrameHash() As String
    Dim crc As Long
    Dim x   As Long
    Dim y   As Long
    Dim c   As Long
    crc = &HFFFFFFFF
    For y = 0 To SCR_H - 1
        For x = 0 To SCR_W - 1
            c = gFrame(y * SCR_W + x) And 15
            crc = Crc32UpdateByte(crc, c)
        Next x
    Next y
    FrameHash = Hex$(crc Xor &HFFFFFFFF)
End Function

'================================================
' Crc32UpdateByte
'================================================
Private Function Crc32UpdateByte(ByVal crc As Long, ByVal b As Long) As Long
    Dim j        As Long
    Dim crcShift As Long
    crc = (crc Xor b) And &HFFFFFFFF
    For j = 0 To 7
        crcShift = (crc And &H7FFFFFFF) \ 2
        If crc < 0 Then crcShift = crcShift Or &H40000000
        If (crc And 1) <> 0 Then
            crc = crcShift Xor &HEDB88320
        Else
            crc = crcShift
        End If
    Next j
    Crc32UpdateByte = crc
End Function

'================================================
' Bool01
'================================================
Private Function Bool01(ByVal v As Boolean) As String
    If v Then Bool01 = "1" Else Bool01 = "0"
End Function

'================================================
' BoolWord
'================================================
Private Function BoolWord(ByVal v As Boolean) As String
    If v Then BoolWord = "True" Else BoolWord = "False"
End Function

'================================================
' WritePpm
'================================================
Public Sub WritePpm(ByVal path As String)
    Dim f     As Long
    Dim x     As Long
    Dim y     As Long
    Dim c     As Long
    Dim row() As Byte
    f = FreeFile
    Open path For Binary Access Write As #f
    Put #f, , "P6" & vbLf & CStr(SCR_W) & " " & CStr(SCR_H) & vbLf & "255" & vbLf
    ReDim row(0 To SCR_W * 3 - 1)
    For y = 0 To SCR_H - 1
        For x = 0 To SCR_W - 1
            c = gPalette(gFrame(y * SCR_W + x) And 15)
            row(x * 3) = CByte((c \ 65536) And &HFF&)
            row(x * 3 + 1) = CByte((c \ 256) And &HFF&)
            row(x * 3 + 2) = CByte(c And &HFF&)
        Next x
        Put #f, , row
    Next y
    Close #f
End Sub

'================================================
' AppendWavFrame
'================================================
Private Sub AppendWavFrame(ByVal path As String)
    On Error Resume Next
    Dim f As Long
    Dim i As Long
    Dim s As Long
    f = FreeFile
    Open path For Binary Access Write As #f
    Seek #f, LOF(f) + 1
    For i = 0 To gAudioSamples - 1
        s = gAudioBuf(i) And &HFFFF&
        Put #f, , CInt(CLng(s - (s >= 32768) * 65536))
    Next i
    Close #f
End Sub

'================================================
' FinalizeWav
'================================================
Private Sub FinalizeWav(ByVal path As String)
    Dim b()   As Byte
    Dim raw() As Byte
    Dim n     As Long
    Dim i     As Long
    On Error Resume Next
    If Not ReadBinFile(path, raw) Then Exit Sub
    n = UBound(raw) + 1
    ReDim b(0 To 43 + n)
    PutU32T b, 0, &H46464952: PutU32T b, 4, 36 + n: PutU32T b, 8, &H45564157
    PutU32T b, 12, &H20746D66: PutU32T b, 16, 16: PutU16T b, 20, 1: PutU16T b, 22, 1
    PutU32T b, 24, SND_SAMPLE_RATE: PutU32T b, 28, SND_SAMPLE_RATE * 2
    PutU16T b, 32, 2: PutU16T b, 34, 16: PutU32T b, 36, &H61746164: PutU32T b, 40, n
    For i = 0 To n - 1: b(44 + i) = raw(i): Next i
    WriteBinFile path, b
End Sub

'================================================
' PutU16T
'================================================
Private Sub PutU16T(ByRef b() As Byte, ByVal off As Long, ByVal v As Long)
    b(off) = CByte(v And &HFF&): b(off + 1) = CByte((v \ 256) And &HFF&)
End Sub

'================================================
' PutU32T
'================================================
Private Sub PutU32T(ByRef b() As Byte, ByVal off As Long, ByVal v As Long)
    b(off) = CByte(v And &HFF&): b(off + 1) = CByte((v \ 256) And &HFF&)
    b(off + 2) = CByte((v \ 65536) And &HFF&)
    b(off + 3) = CByte(((v And &H7FFFFFFF) \ 16777216) And &HFF&)
End Sub

'================================================
' Progress
'================================================
Private Sub Progress(ByVal text As String)
    On Error Resume Next
    Dim f As Long
    f = FreeFile
    Open mOutDir & "\progress.txt" For Append As #f
    Print #f, text
    Close #f
End Sub

'================================================
' WriteResult
'================================================
Private Sub WriteResult(ByVal text As String)
    Dim f As Long
    Dim p As String
    p = mOutDir & "\result.txt"
    f = FreeFile
    Open p For Output As #f
    Print #f, text
    Close #f
End Sub
#End If
