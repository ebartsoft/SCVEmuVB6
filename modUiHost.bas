Attribute VB_Name = "modUiHost"
Option Explicit

Public Const SCVUI_ACT_NONE       As Long = 0
Public Const SCVUI_ACT_RESUME     As Long = 1
Public Const SCVUI_ACT_RESET      As Long = 2
Public Const SCVUI_ACT_OPEN       As Long = 3
Public Const SCVUI_ACT_SAVE       As Long = 4
Public Const SCVUI_ACT_LOAD       As Long = 5
Public Const SCVUI_ACT_SHOT       As Long = 6
Public Const SCVUI_ACT_MACHINE    As Long = 8
Public Const SCVUI_ACT_FULLSCREEN As Long = 9
Public Const SCVUI_ACT_EXIT       As Long = 10
Public Const SCVUI_ACT_SYNC_AUDIO As Long = 11

Public gScvUiAction     As Long
Public gScvUiArg        As Long
Public gScvUiSlot       As Long
Private mBuilt          As Boolean
Private mPgMain         As Long
Private mPgState        As Long
Private mPgVideo        As Long
Private mPgAudio        As Long
Private mPgInput        As Long
Private mPgSystem       As Long
Private mPgUi           As Long
Private mItSound        As Long
Private mItVolume       As Long
Private mItFull         As Long
Private mItFullTop      As Long
Private mItBilinear     As Long
Private mItSlot         As Long
Private mItMachine      As Long
Private mItGamepad      As Long
Private mItFocusPause   As Long
Private mItHud          As Long
Private mItHudMode      As Long
Private mItHudCorner    As Long
Private mItNotify       As Long
Private mItPointer      As Long
Private mItLbR          As Long
Private mItLbG          As Long
Private mItLbB          As Long
Private mHotFirst       As Long
Private mItHotReset     As Long
Private mInputBindFirst As Long
Private mItInputReset   As Long
Private mCaptureKind    As Long
Private mCaptureAction  As Long

'================================================
' SetAction
'================================================
Private Sub SetAction(ByVal act As Long, ByVal arg As Long)
    gScvUiAction = act
    gScvUiArg = arg
End Sub

'================================================
' ScvUiHost_TakeAction
'================================================
Public Function ScvUiHost_TakeAction(ByRef arg As Long) As Long
    ScvUiHost_TakeAction = gScvUiAction
    arg = gScvUiArg
    gScvUiAction = SCVUI_ACT_NONE
    gScvUiArg = 0
End Function

'================================================
' ActionLabel
'================================================
Private Function ActionLabel(ByVal actionId As Long) As String
    Select Case actionId
    Case SCV_BIND_P1_UP: ActionLabel = "Player 1 Up"
    Case SCV_BIND_P1_DOWN: ActionLabel = "Player 1 Down"
    Case SCV_BIND_P1_LEFT: ActionLabel = "Player 1 Left"
    Case SCV_BIND_P1_RIGHT: ActionLabel = "Player 1 Right"
    Case SCV_BIND_P1_FIRE_L: ActionLabel = "Player 1 Fire L"
    Case SCV_BIND_P1_FIRE_R: ActionLabel = "Player 1 Fire R"
    Case SCV_BIND_P2_UP: ActionLabel = "Player 2 Up"
    Case SCV_BIND_P2_DOWN: ActionLabel = "Player 2 Down"
    Case SCV_BIND_P2_LEFT: ActionLabel = "Player 2 Left"
    Case SCV_BIND_P2_RIGHT: ActionLabel = "Player 2 Right"
    Case SCV_BIND_P2_FIRE_L: ActionLabel = "Player 2 Fire L"
    Case SCV_BIND_P2_FIRE_R: ActionLabel = "Player 2 Fire R"
    Case SCV_BIND_START: ActionLabel = "Start"
    Case SCV_BIND_KEYPAD_0 To &H16&: ActionLabel = "Keypad " & CStr(actionId - SCV_BIND_KEYPAD_0)
    Case SCV_BIND_KEYPAD_CL: ActionLabel = "Keypad CL"
    Case SCV_BIND_KEYPAD_EN: ActionLabel = "Keypad EN"
    Case Else: ActionLabel = "Control " & CStr(actionId)
    End Select
End Function

'================================================
' ScvUiHost_Build
'================================================
Public Sub ScvUiHost_Build()
    Dim p                                  As Long
    Dim a                                  As Long
    Dim act                                As Long
    Dim i                                  As Long
    Dim bindIcons(0 To SCV_BIND_COUNT - 1) As Long
    Dim hotIcons(0 To UI_HOT_COUNT - 1)    As Long
    If gScvUiSlot < 1 Or gScvUiSlot > 5 Then gScvUiSlot = 1
    gScvUiAction = SCVUI_ACT_NONE
    gScvUiArg = 0
    mCaptureKind = 0
    mCaptureAction = -1
    UiIcons_Init
    Ui_Reset
    Ui_SetTitle DeviceTitle()
    bindIcons(0) = UiIcons_Find("input.up")
    bindIcons(1) = UiIcons_Find("input.down")
    bindIcons(2) = UiIcons_Find("input.left")
    bindIcons(3) = UiIcons_Find("input.right")
    bindIcons(4) = UiIcons_Find("input.btn1")
    bindIcons(5) = UiIcons_Find("input.btn2")
    bindIcons(6) = UiIcons_Find("input.up")
    bindIcons(7) = UiIcons_Find("input.down")
    bindIcons(8) = UiIcons_Find("input.left")
    bindIcons(9) = UiIcons_Find("input.right")
    bindIcons(10) = UiIcons_Find("input.btn1")
    bindIcons(11) = UiIcons_Find("input.btn2")
    bindIcons(12) = UiIcons_Find("input.btnstart")
    For i = 13 To 24
        bindIcons(i) = UiIcons_Find("input.numpad")
    Next i
    For i = 0 To UI_HOT_COUNT - 1
        hotIcons(i) = UiIcons_Find("ui.hot_" & CStr(i))
        If hotIcons(i) < 0 Then hotIcons(i) = UiIcons_Find("ui.hot_0")
    Next i
    p = Ui_AddPage("main", "Main Menu", "Main")
    mPgMain = p
    Ui_AddItem p, UI_ITEM_ACTION, "resume", "Resume", "", "Return to the game", UiIcons_Find("main.resume"), True
    Ui_AddItem p, UI_ITEM_ACTION, "reset", "Reset", "", "Restart the current game", UiIcons_Find("main.reset"), True
    Ui_AddItem p, UI_ITEM_ACTION, "open", "Open Cartridge", "", "Load a .zip/.bin/.rom game", UiIcons_Find("main.open"), True
    Ui_AddItem p, UI_ITEM_ACTION, "shot", "Screenshot", "", "Save a BMP screenshot", UiIcons_Find("main.shot"), True
    Ui_AddItem p, UI_ITEM_ACTION, "exit", "Exit", "", "Close SCVEmuVB6", UiIcons_Find("main.exit"), True
    p = Ui_AddPage("state", "Save States", "State")
    mPgState = p
    mItSlot = Ui_AddItem(p, UI_ITEM_CHOICE, "slot", "State Slot", "Slot 1", "Select save slot 1-5", UiIcons_Find("state.slot"), True)
    Ui_AddItem p, UI_ITEM_ACTION, "save", "Save State", "", "Save to the selected slot", UiIcons_Find("state.save"), True
    Ui_AddItem p, UI_ITEM_ACTION, "load", "Load State", "", "Load from the selected slot", UiIcons_Find("state.load"), True
    p = Ui_AddPage("video", "Video", "Video")
    mPgVideo = p
    mItFull = Ui_AddItem(p, UI_ITEM_TOGGLE, "fullscreen", "Fullscreen", "Off", "Toggle fullscreen display", UiIcons_Find("video.fullscreen"), True)
    mItFullTop = Ui_AddItem(p, UI_ITEM_TOGGLE, "full_topmost", "Always-on-Top", "Off", "Keep fullscreen window above other windows", UiIcons_Find("video.full_topmost"), True)
    mItBilinear = Ui_AddItem(p, UI_ITEM_TOGGLE, "bilinear", "Bilinear Filter", "Off", "Smooth game image with bilinear filter", UiIcons_Find("video.bilinear"), True)
    p = Ui_AddPage("audio", "Audio", "Audio")
    mPgAudio = p
    mItSound = Ui_AddItem(p, UI_ITEM_TOGGLE, "sound", "Sound", "On", "Toggle audio output", UiIcons_Find("audio.sound"), True)
    mItVolume = Ui_AddItem(p, UI_ITEM_RANGE, "volume", "Volume", "50%", "Left/Right adjust volume by 5", UiIcons_Find("audio.volume"), True)
    p = Ui_AddPage("input", "Input", "Input")
    mPgInput = p
    mInputBindFirst = 0
    For a = 0 To SCV_BIND_COUNT - 1
        Ui_AddItem p, UI_ITEM_KEY, "bind_" & CStr(a), ActionLabel(a), InputBindingDisplay(a), "Press Enter to rebind selected control", bindIcons(a), True
    Next a
    mItInputReset = Ui_AddItem(p, UI_ITEM_ACTION, "reset_defaults", "Reset Defaults", "", "Restore default keyboard bindings", UiIcons_Find("input.reset_defaults"), True)
    p = Ui_AddPage("system", "System", "System")
    mPgSystem = p
    mItMachine = Ui_AddItem(p, UI_ITEM_CHOICE, "machine", "Machine", "Yeno (PAL)", "Left/Right switch console model", UiIcons_Find("scv.system.machine"), True)
    mItGamepad = Ui_AddItem(p, UI_ITEM_TOGGLE, "gamepad", "Gamepad", "On", "Enable optional gamepads", UiIcons_Find("system.gamepad"), True)
    mItFocusPause = Ui_AddItem(p, UI_ITEM_TOGGLE, "focus_pause", "Pause On Focus Loss", "Off", "Pause emulation when the window loses focus", UiIcons_Find("system.focus_pause"), True)
    mItPointer = Ui_AddItem(p, UI_ITEM_CHOICE, "pointer", "Mouse Pointer", "Idle", "Never: always visible; idle: hides after 3s; always: hidden in window", UiIcons_Find("system.pointer"), True)
    p = Ui_AddPage("ui", "RetroUI Settings", "UI")
    mPgUi = p
    mItHud = Ui_AddItem(p, UI_ITEM_TOGGLE, "hud", "Info Overlay", "Off", "Show FPS and status badge over the game", UiIcons_Find("ui.hud"), True)
    mItHudMode = Ui_AddItem(p, UI_ITEM_CHOICE, "hud_mode", "Overlay Mode", "Clear", "Compact: FPS; detailed: adds info; clear: plain text", UiIcons_Find("ui.hud_mode"), True)
    mItHudCorner = Ui_AddItem(p, UI_ITEM_CHOICE, "hud_corner", "Overlay Corner", "Top Left", "Where to place the RetroUI info badge", UiIcons_Find("ui.hud_corner"), True)
    mItNotify = Ui_AddItem(p, UI_ITEM_TOGGLE, "notify", "Notifications", "On", "Show RetroUI notifications during gameplay", UiIcons_Find("ui.notify"), True)
    Ui_AddItem p, UI_ITEM_SEPARATOR, "sep_colors", "", "", "", -1, False
    mItLbR = Ui_AddItem(p, UI_ITEM_RANGE, "lb_r", "Background R", "0", "Red channel of the background", UiIcons_Find("ui.lb_r"), True)
    mItLbG = Ui_AddItem(p, UI_ITEM_RANGE, "lb_g", "Background G", "0", "Green channel of the background", UiIcons_Find("ui.lb_g"), True)
    mItLbB = Ui_AddItem(p, UI_ITEM_RANGE, "lb_b", "Background B", "0", "Blue channel of the background", UiIcons_Find("ui.lb_b"), True)
    Ui_AddItem p, UI_ITEM_SEPARATOR, "sep_hotkeys", "", "", "", -1, False
    mHotFirst = mItLbB + 2
    For a = 0 To UI_HOT_COUNT - 1
        act = UiHotkeys_DisplayAction(a)
        Ui_AddItem p, UI_ITEM_KEY, "hot_" & CStr(act), UiHotkeys_ActionLabel(act), UiHotkeys_KeyName(UiHotkeys_GetKey(act)), "Press Enter to rebind RetroUI key", hotIcons(act), True
    Next a
    Ui_AddItem p, UI_ITEM_SEPARATOR, "sep_reset_hotkeys", "", "", "", -1, False
    mItHotReset = Ui_AddItem(p, UI_ITEM_ACTION, "hot_reset", "Reset Hotkeys", "", "Restore default RetroUI shortcuts", UiIcons_Find("ui.hot_reset"), True)
    mBuilt = True
    ScvUiHost_Refresh
End Sub

'================================================
' ScvUiHost_Refresh
'================================================
Public Sub ScvUiHost_Refresh()
    Dim s As String
    Dim a As Long
    If Not mBuilt Then Exit Sub
    Ui_SetTitle DeviceTitle()
    If gUseAudio Then
        Ui_SetItemEnabled mPgAudio, mItSound, True
        If gMuted Then s = "Off" Else s = "On"
    Else
        Ui_SetItemEnabled mPgAudio, mItSound, False
        s = "Off"
    End If
    Ui_SetItemValue mPgAudio, mItSound, s
    Ui_SetItemValue mPgAudio, mItVolume, CStr(gMasterVolume) & "%"
    If UiFullscreen_IsActive() Then s = "On" Else s = "Off"
    Ui_SetItemValue mPgVideo, mItFull, s
    If gFullscreenTopmost Then s = "On" Else s = "Off"
    Ui_SetItemValue mPgVideo, mItFullTop, s
    If gBilinearFilter Then s = "On" Else s = "Off"
    Ui_SetItemValue mPgVideo, mItBilinear, s
    Ui_SetItemValue mPgState, mItSlot, "Slot " & CStr(gScvUiSlot)
    If gMachine = MACHINE_YENO Then s = "Yeno (PAL)" Else s = "Epoch (NTSC)"
    Ui_SetItemValue mPgSystem, mItMachine, s
    If gGamepadEnabled Then s = "On" Else s = "Off"
    Ui_SetItemValue mPgSystem, mItGamepad, s
    If gPauseOnFocusLoss Then s = "On" Else s = "Off"
    Ui_SetItemValue mPgSystem, mItFocusPause, s
    For a = 0 To SCV_BIND_COUNT - 1
        Ui_SetItemValue mPgInput, mInputBindFirst + a, InputBindingDisplay(a)
    Next a
    If gUiHudEnabled Then s = "On" Else s = "Off"
    Ui_SetItemValue mPgUi, mItHud, s
    If gUiHudMode = UI_HUD_MODE_DETAILED Then
        s = "Detailed"
    ElseIf gUiHudMode = UI_HUD_MODE_CLEAR Then
        s = "Clear"
    Else
        s = "Compact"
    End If
    Ui_SetItemValue mPgUi, mItHudMode, s
    Select Case gUiHudCorner
    Case UI_HUD_TR: s = "Top Right"
    Case UI_HUD_BL: s = "Bottom Left"
    Case UI_HUD_BR: s = "Bottom Right"
    Case Else: s = "Top Left"
    End Select
    Ui_SetItemValue mPgUi, mItHudCorner, s
    If gUiNotifyEnabled Then s = "On" Else s = "Off"
    Ui_SetItemValue mPgUi, mItNotify, s
    If gUiPointerMode = UI_POINTER_NEVER Then
        s = "Never"
    ElseIf gUiPointerMode = UI_POINTER_ALWAYS Then
        s = "Always"
    Else
        s = "Idle"
    End If
    Ui_SetItemValue mPgSystem, mItPointer, s
    Ui_SetItemValue mPgUi, mItLbR, CStr(gLetterboxR)
    Ui_SetItemValue mPgUi, mItLbG, CStr(gLetterboxG)
    Ui_SetItemValue mPgUi, mItLbB, CStr(gLetterboxB)
    For a = 0 To UI_HOT_COUNT - 1
        Ui_SetItemValue mPgUi, mHotFirst + a, UiHotkeys_KeyName(UiHotkeys_GetKey(UiHotkeys_DisplayAction(a)))
    Next a
    ScvUiHost_ApplyHudSettings
    ScvUiHost_ApplyBackColor
End Sub

'================================================
' ScvUiHost_ApplyPointerSettings
'================================================
Public Sub ScvUiHost_ApplyPointerSettings()
    UiPointer_SetMode gUiPointerMode
End Sub

'================================================
' ScvUiHost_ApplyHudSettings
'================================================
Public Sub ScvUiHost_ApplyHudSettings()
    Ui_HudSetEnabled gUiHudEnabled
    If gUiHudCorner < 0 Or gUiHudCorner >= UI_HUD_CORNER_COUNT Then gUiHudCorner = UI_HUD_TL
    Ui_HudSetCorner gUiHudCorner
    Ui_HudSetMode gUiHudMode
End Sub

'================================================
' ScvUiHost_ToggleHud
'================================================
Public Sub ScvUiHost_ToggleHud(ByVal announce As Boolean, ByVal nowMs As Long)
    gUiHudEnabled = Not gUiHudEnabled
    ScvUiHost_ApplyHudSettings
    If announce Then
        If gUiHudEnabled Then
            ScvUiHost_Notify "Info Overlay enabled", UI_NOTIFY_INFO, nowMs
        Else
            ScvUiHost_Notify "Info Overlay disabled", UI_NOTIFY_INFO, nowMs
        End If
    End If
End Sub

'================================================
' ScvUiHost_ApplyBackColor
'================================================
Public Sub ScvUiHost_ApplyBackColor()
    If gLetterboxR < 0 Then gLetterboxR = 0
    If gLetterboxR > 255 Then gLetterboxR = 255
    If gLetterboxG < 0 Then gLetterboxG = 0
    If gLetterboxG > 255 Then gLetterboxG = 255
    If gLetterboxB < 0 Then gLetterboxB = 0
    If gLetterboxB > 255 Then gLetterboxB = 255
    UiPresent_SetBackColor gLetterboxR, gLetterboxG, gLetterboxB
End Sub

'================================================
' ScvUiHost_UpdateHud
'================================================
Public Sub ScvUiHost_UpdateHud(ByVal fps As Double, ByVal paused As Boolean)
    Dim s     As String
    Dim title As String
    Dim model As String
    ScvUiHost_ApplyHudSettings
    Ui_HudClearLines
    If gUiHudMode = UI_HUD_MODE_DETAILED Then
        s = Format$(fps, "0.0") & " FPS"
        If paused Then s = s & "  Paused"
        If gMuted Then s = s & "  Mute" Else s = s & "  Vol " & CStr(gMasterVolume) & "%"
        Ui_HudSetLine 0, s
        If gMachine = MACHINE_YENO Then model = "Yeno PAL 50 Hz" Else model = "Epoch NTSC 60 Hz"
        Ui_HudSetLine 1, model
        If gCartLoaded Then title = BaseNameNoExt(gCartPath) Else title = "SCV BIOS"
        If Len(title) > 24 Then title = left$(title, 21) & "..."
        Ui_HudSetLine 2, title
    Else
        s = Format$(fps, "0.0") & " FPS"
        If paused Then s = s & "  Paused"
        If gMuted Then s = s & "  Mute"
        Ui_HudSetLine 0, s
    End If
End Sub

'================================================
' ScvUiHost_Notify
'================================================
Public Sub ScvUiHost_Notify(ByVal msg As String, ByVal kind As Long, ByVal nowMs As Long)
    If gUiNotifyEnabled Then Ui_Notify msg, kind, nowMs
End Sub

'================================================
' ScvUiHost_NotifyScreenshot
'================================================
Public Sub ScvUiHost_NotifyScreenshot(ByVal ok As Boolean, ByVal nowMs As Long)
    If Not gUiNotifyEnabled Then Exit Sub
    If ok Then
        Ui_Notify "Screenshot saved", UI_NOTIFY_SCREENSHOT, nowMs
    Else
        Ui_Notify "Screenshot failed", UI_NOTIFY_ERROR, nowMs
    End If
End Sub

'================================================
' ScvUiHost_CaptureBackdrop
'================================================
Public Sub ScvUiHost_CaptureBackdrop()
    Dim x  As Long
    Dim y  As Long
    Dim sx As Long
    Dim sy As Long
    Dim c  As Long
    Dim r  As Long
    Dim g  As Long
    Dim b  As Long
    If Not gCartLoaded And gFrameBase = 0 Then
        gUiHasBackdrop = False
        Exit Sub
    End If
    For y = 0 To UI_H - 1
        sy = (y * SCR_H) \ UI_H
        For x = 0 To UI_W - 1
            sx = (x * SCR_W) \ UI_W
            c = gPalette(gFrame(sy * SCR_W + sx) And 15)
            r = ((c \ 65536) And &HFF&) \ 4
            g = ((c \ 256) And &HFF&) \ 4
            b = (c And &HFF&) \ 4
            gUiBackdrop(y * UI_W + x) = r * 65536 + g * 256 + b
        Next x
    Next y
    gUiHasBackdrop = True
End Sub

'================================================
' ScvUiHost_CaptureKey
'================================================
Public Function ScvUiHost_CaptureKey(ByVal keyCode As Long, ByVal nowMs As Long) As Boolean
    Dim nm As String
    If Not Ui_IsCapturing() Then Exit Function
    ScvUiHost_CaptureKey = True
    If keyCode = 27 Then
        Ui_EndKeyCapture
        mCaptureKind = 0
        mCaptureAction = -1
        ScvUiHost_Notify "Rebind cancelled", UI_NOTIFY_INFO, nowMs
        ScvUiHost_Refresh
        Exit Function
    End If
    If mCaptureKind = 2 Then
        If UiHotkeys_KeyReserved(keyCode) Then
            ScvUiHost_Notify "Key reserved by menu shortcut", UI_NOTIFY_WARN, nowMs
            Exit Function
        End If
        If InputKeyInUse(keyCode) Then
            ScvUiHost_Notify "Key used by emulator control", UI_NOTIFY_WARN, nowMs
            Exit Function
        End If
        If mCaptureAction >= 0 And mCaptureAction < UI_HOT_COUNT Then
            UiHotkeys_SetKey mCaptureAction, keyCode
            nm = UiHotkeys_KeyName(keyCode)
            Ui_EndKeyCapture
            ScvUiHost_Refresh
            ScvUiHost_Notify "Bound " & UiHotkeys_ActionLabel(mCaptureAction) & " to " & nm, UI_NOTIFY_SUCCESS, nowMs
            mCaptureKind = 0
            mCaptureAction = -1
        End If
        Exit Function
    End If
    If InputKeyReserved(keyCode) Then
        ScvUiHost_Notify "Key reserved by system shortcut", UI_NOTIFY_WARN, nowMs
        Exit Function
    End If
    If UiHotkeys_KeyInUse(keyCode) Then
        ScvUiHost_Notify "Key used by RetroUI hotkey", UI_NOTIFY_WARN, nowMs
        Exit Function
    End If
    If mCaptureAction >= 0 And mCaptureAction < SCV_BIND_COUNT Then
        InputBindAction mCaptureAction, keyCode
        nm = InputKeyName(keyCode)
        Ui_EndKeyCapture
        ScvUiHost_Refresh
        ScvUiHost_Notify "Bound " & ActionLabel(mCaptureAction) & " to " & nm, UI_NOTIFY_SUCCESS, nowMs
        mCaptureKind = 0
        mCaptureAction = -1
    End If
End Function

'================================================
' OnOffWord
'================================================
Private Function OnOffWord(ByVal v As Boolean) As String
    If v Then OnOffWord = "enabled" Else OnOffWord = "disabled"
End Function

'================================================
' DeviceTitle
'================================================
Private Function DeviceTitle() As String
    If gMachine = MACHINE_YENO Then
        DeviceTitle = "Yeno Super Cassette Vision"
    Else
        DeviceTitle = "Epoch Super Cassette Vision"
    End If
End Function

'================================================
' ScvUiHost_ProcessRequests
'================================================
Public Sub ScvUiHost_ProcessRequests()
    Dim req As Long
    Dim pg  As Long
    Dim it  As Long
    Dim dir As Long
    Dim key As String
    Dim a   As Long
    If Not mBuilt Then Exit Sub
    Do While Ui_NextRequest(req, pg, it, dir)
        If req = UI_REQ_PAGE Then
            ScvUiHost_Refresh
        ElseIf req = UI_REQ_ACTIVATE Or req = UI_REQ_CHANGE Then
            If pg = mPgInput Then
                HandleInputRequest req, it
            ElseIf pg = mPgUi Then
                HandleUiRequest req, it, dir
            Else
                key = LCase$(Ui_GetItemKey(pg, it))
                HandleItem key, req, dir
            End If
        End If
    Loop
    ScvUiHost_Refresh
End Sub

'================================================
' HandleInputRequest
'================================================
Private Sub HandleInputRequest(ByVal req As Long, ByVal it As Long)
    Dim a As Long
    If it >= mInputBindFirst And it < mInputBindFirst + SCV_BIND_COUNT Then
        a = it - mInputBindFirst
        If req = UI_REQ_ACTIVATE Then
            mCaptureKind = 1
            mCaptureAction = a
            Ui_BeginKeyCapture ActionLabel(a), InputBindingDisplay(a)
        End If
    ElseIf it = mItInputReset Then
        If req = UI_REQ_ACTIVATE Then
            InputResetBindings
            ScvUiHost_Refresh
            ScvUiHost_Notify "Default bindings restored", UI_NOTIFY_SUCCESS, timeGetTime()
        End If
    End If
End Sub

'================================================
' ResetUiHotkeys
'================================================
Private Sub ResetUiHotkeys()
    Dim a As Long
    Dim k As Long
    UiHotkeys_Reset
    For a = 0 To UI_HOT_COUNT - 1
        k = UiHotkeys_GetKey(a)
        If k <> 0 Then InputRemoveKeyFromAll k
    Next a
End Sub

'================================================
' HandleUiRequest
'================================================
Private Sub HandleUiRequest(ByVal req As Long, ByVal it As Long, ByVal dir As Long)
    Dim key As String
    If it >= mHotFirst And it < mHotFirst + UI_HOT_COUNT Then
        If req = UI_REQ_ACTIVATE Then
            mCaptureKind = 2
            mCaptureAction = UiHotkeys_DisplayAction(it - mHotFirst)
            If mCaptureAction < 0 Then Exit Sub
            Ui_BeginKeyCapture UiHotkeys_ActionLabel(mCaptureAction), UiHotkeys_KeyName(UiHotkeys_GetKey(mCaptureAction))
        End If
        Exit Sub
    End If
    If it = mItHotReset Then
        If req = UI_REQ_ACTIVATE Then
            ResetUiHotkeys
            ScvUiHost_Refresh
            ScvUiHost_Notify "Default hotkeys restored", UI_NOTIFY_SUCCESS, timeGetTime()
        End If
        Exit Sub
    End If
    key = LCase$(Ui_GetItemKey(mPgUi, it))
    HandleItem key, req, dir
End Sub

'================================================
' HandleItem
'================================================
Private Sub HandleItem(ByVal key As String, ByVal req As Long, ByVal dir As Long)
    Dim v As Long
    Dim m As Long
    Select Case key
    Case "resume"
        Ui_Close
        SetAction SCVUI_ACT_RESUME, 0
    Case "reset"
        Ui_Close
        SetAction SCVUI_ACT_RESET, 0
    Case "open"
        SetAction SCVUI_ACT_OPEN, 0
    Case "shot"
        SetAction SCVUI_ACT_SHOT, 0
    Case "exit"
        SetAction SCVUI_ACT_EXIT, 0
    Case "slot"
        v = gScvUiSlot
        If dir < 0 Then
            v = v - 1
            If v < 1 Then v = 5
        Else
            v = v + 1
            If v > 5 Then v = 1
        End If
        gScvUiSlot = v
    Case "save"
        SetAction SCVUI_ACT_SAVE, gScvUiSlot
    Case "load"
        SetAction SCVUI_ACT_LOAD, gScvUiSlot
    Case "sound"
        If gUseAudio Then
            gMuted = Not gMuted
            SetAction SCVUI_ACT_SYNC_AUDIO, 0
        End If
    Case "volume"
        If req = UI_REQ_CHANGE Then
            v = gMasterVolume + dir * 5
            If v < 0 Then v = 0
            If v > 100 Then v = 100
        Else
            v = gMasterVolume + 5
            If v > 100 Then v = 0
        End If
        gMasterVolume = v
        SetAction SCVUI_ACT_SYNC_AUDIO, 0
    Case "fullscreen"
        SetAction SCVUI_ACT_FULLSCREEN, 0
    Case "full_topmost"
        gFullscreenTopmost = Not gFullscreenTopmost
        UiFullscreen_SetTopmost gFullscreenTopmost
    Case "bilinear"
        gBilinearFilter = Not gBilinearFilter
    Case "gamepad"
        gGamepadEnabled = Not gGamepadEnabled
        ScvUiHost_Notify "Gamepads " & OnOffWord(gGamepadEnabled), UI_NOTIFY_INFO, timeGetTime()
    Case "focus_pause"
        gPauseOnFocusLoss = Not gPauseOnFocusLoss
    Case "machine"
        If gMachine = MACHINE_YENO Then m = MACHINE_EPOCH Else m = MACHINE_YENO
        SetAction SCVUI_ACT_MACHINE, m
    Case "hud"
        ScvUiHost_ToggleHud False, 0
    Case "hud_mode"
        v = gUiHudMode
        If req = UI_REQ_CHANGE And dir < 0 Then
            v = v - 1
            If v < 0 Then v = UI_HUD_MODE_COUNT - 1
        Else
            v = v + 1
            If v >= UI_HUD_MODE_COUNT Then v = 0
        End If
        gUiHudMode = v
        ScvUiHost_ApplyHudSettings
    Case "hud_corner"
        v = gUiHudCorner
        If req = UI_REQ_CHANGE And dir < 0 Then
            v = v - 1
            If v < 0 Then v = UI_HUD_CORNER_COUNT - 1
        Else
            v = v + 1
            If v >= UI_HUD_CORNER_COUNT Then v = 0
        End If
        gUiHudCorner = v
        ScvUiHost_ApplyHudSettings
    Case "notify"
        gUiNotifyEnabled = Not gUiNotifyEnabled
        If Not gUiNotifyEnabled Then Ui_NotifyClear
    Case "pointer"
        v = gUiPointerMode
        If req = UI_REQ_CHANGE And dir < 0 Then
            v = v - 1
            If v < 0 Then v = UI_POINTER_COUNT - 1
        Else
            v = v + 1
            If v >= UI_POINTER_COUNT Then v = 0
        End If
        gUiPointerMode = v
        ScvUiHost_ApplyPointerSettings
    Case "lb_r"
        v = gLetterboxR
        If req = UI_REQ_CHANGE And dir < 0 Then v = v - 8 Else v = v + 8
        If v < 0 Then v = 0
        If v > 255 Then v = 255
        gLetterboxR = v
        ScvUiHost_ApplyBackColor
    Case "lb_g"
        v = gLetterboxG
        If req = UI_REQ_CHANGE And dir < 0 Then v = v - 8 Else v = v + 8
        If v < 0 Then v = 0
        If v > 255 Then v = 255
        gLetterboxG = v
        ScvUiHost_ApplyBackColor
    Case "lb_b"
        v = gLetterboxB
        If req = UI_REQ_CHANGE And dir < 0 Then v = v - 8 Else v = v + 8
        If v < 0 Then v = 0
        If v > 255 Then v = 255
        gLetterboxB = v
        ScvUiHost_ApplyBackColor
    End Select
End Sub
