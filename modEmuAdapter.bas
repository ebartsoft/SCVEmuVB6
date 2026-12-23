Attribute VB_Name = "modEmuAdapter"
Option Explicit

Private mLastError  As String
Private mGameTitle  As String
Private mSavesDir   As String
Private mStartupRom As String

'================================================
' DeviceTitle
'================================================
Private Function DeviceTitle() As String
    If gMachine = MACHINE_YENO Then DeviceTitle = "Yeno Super Cassette Vision" Else DeviceTitle = "Epoch Super Cassette Vision"
End Function

'================================================
' QuickStatePath
'================================================
Private Function QuickStatePath(ByVal ext As String) As String
    Dim stem As String
    If Len(mSavesDir) = 0 Then mSavesDir = App.path & "\saves"
    If gCartLoaded Then stem = SafeFileStem(BaseNameNoExt(gCartPath)) Else stem = "_bios"
    QuickStatePath = UiSlots_MakePath(mSavesDir, stem, ext)
End Function

'================================================
' TempStatePath
'================================================
Private Function TempStatePath() As String
    TempStatePath = App.path & "\_scv_state_transfer.tmp"
End Function

'================================================
' UpdateRomDirFromPath
'================================================
Private Sub UpdateRomDirFromPath(ByVal path As String)
    Dim pos As Long
    pos = InStrRev(path, "\")
    If pos > 0 Then gRomDir = Left$(path, pos - 1)
End Sub

'================================================
' ParseCommandLine
'================================================
Private Sub ParseCommandLine()
    Dim toks()     As String
    Dim i          As Long
    Dim a          As String
    Dim p          As Long
    Dim rom        As String
    Dim machineArg As String
    If Len(Command$) = 0 Then Exit Sub
    toks = SplitCommand(Command$)
    On Error Resume Next
    For i = 0 To UBound(toks)
        a = toks(i)
        If Len(a) > 0 Then
            If Left$(a, 1) = "/" Or Left$(a, 1) = "-" Then
                p = InStr(1, a, ":", vbTextCompare)
                If p > 2 Then
                    If StrComp(Mid$(a, 2, p - 2), "machine", vbTextCompare) = 0 Then
                        machineArg = LCase$(Mid$(a, p + 1))
#If SCV_DEBUG Then
                    ElseIf StrComp(Mid$(a, 2, p - 2), "audiocap", vbTextCompare) = 0 Then
                        gAudioCapturePath = Mid$(a, p + 1)
#End If
                    End If
                ElseIf StrComp(Mid$(a, 2), "mute", vbTextCompare) = 0 Then
                    gMuted = True
                ElseIf StrComp(Mid$(a, 2), "noaudio", vbTextCompare) = 0 Then
                    gUseAudio = False
                End If
            ElseIf Len(rom) = 0 Then
                rom = a
            End If
        End If
    Next i
    If machineArg = "yeno" Or machineArg = "pal" Then gMachine = MACHINE_YENO
    If machineArg = "epoch" Or machineArg = "ntsc" Then gMachine = MACHINE_EPOCH
    mStartupRom = rom
End Sub

'================================================
' SplitCommand
'================================================
Private Function SplitCommand(ByVal cmd As String) As String()
    Dim i     As Long
    Dim c     As String
    Dim t     As String
    Dim k     As Long
    Dim inQ   As Boolean
    Dim res() As String
    For i = 1 To Len(cmd)
        c = Mid$(cmd, i, 1)
        If c = """" Then
            inQ = Not inQ
        ElseIf c = " " And Not inQ Then
            If Len(t) > 0 Then
                k = k + 1: ReDim Preserve res(0 To k - 1): res(k - 1) = t: t = ""
            End If
        Else
            t = t & c
        End If
    Next i
    If Len(t) > 0 Then
        k = k + 1: ReDim Preserve res(0 To k - 1): res(k - 1) = t
    End If
    SplitCommand = res
End Function

'================================================
' UpdateGameTitle
'================================================
Private Sub UpdateGameTitle()
    If gCartLoaded Then
        mGameTitle = BaseNameNoExt(gCartPath)
    Else
        mGameTitle = "BIOS"
    End If
End Sub

'================================================
' ApplyMachineSettings
'================================================
Private Sub ApplyMachineSettings()
    RetroSettings_SetLong "Machine", gMachine
    If gUseAudio And gAudioOK Then AudioOutFlush
End Sub

'================================================
' EmuAdapter_GetInfo
'================================================
Public Sub EmuAdapter_GetInfo(ByRef info As RetroEmuInfo)
    info.DeviceName = DeviceTitle()
    info.ScreenWidth = SCR_W
    info.ScreenHeight = SCR_H
    info.AspectW = DISPLAY_ASPECT_W
    info.AspectH = DISPLAY_ASPECT_H
    info.TargetFps = 50#
    info.DefaultVolume = 50
    info.DefaultMuted = False
    info.SupportsRotation = False
    info.DefaultRotation = RETRO_ROT_0
    info.RotationModes = 0
    info.AdapterHandlesRotation = False
    info.SupportsState = True
End Sub

'================================================
' EmuAdapter_Init
'================================================
Public Sub EmuAdapter_Init()
    Dim lastRom  As String
    Dim autoPath As String
    mLastError = ""
    mGameTitle = ""
    gCartMd5 = ""
    mSavesDir = App.path & "\saves"
    gRomDir = App.path & "\roms"
    If Len(Dir$(gRomDir, vbDirectory)) = 0 Then gRomDir = App.path
    lastRom = RetroSettings_GetString("LastRom", "")
    If Len(lastRom) > 0 Then UpdateRomDirFromPath lastRom
    UiSlots_EnsureDir mSavesDir
    gMachine = RetroSettings_GetLong("Machine", MACHINE_YENO)
    If gMachine <> MACHINE_YENO And gMachine <> MACHINE_EPOCH Then gMachine = MACHINE_YENO
    gUseAudio = RetroSettings_GetBool("Audio", True)
    gMuted = False
    gMasterVolume = 50
    mStartupRom = ""
    ParseCommandLine
    If gMachine <> MACHINE_YENO And gMachine <> MACHINE_EPOCH Then gMachine = MACHINE_YENO
    If Not LoadBiosFiles(App.path) Then
        mLastError = "SCV BIOS not found." & vbCrLf & vbCrLf & gLastError & vbCrLf & vbCrLf & "Place upd7801g.s01 in the bios folder next to SCVEmuVB6.exe."
        Exit Sub
    End If
    MachineInit
    If Len(mStartupRom) = 0 Then
        If Len(lastRom) > 0 Then
            If Len(Dir$(lastRom)) > 0 Then mStartupRom = lastRom
        End If
    End If
    If Len(mStartupRom) > 0 Then
        If LoadCart(mStartupRom) Then
            RetroSettings_SetString "LastRom", mStartupRom
            UpdateRomDirFromPath mStartupRom
        Else
            mLastError = "Could not load cartridge:" & vbCrLf & gLastError
            Exit Sub
        End If
    End If
    MachineReset
    If gCartLoaded Then
        autoPath = QuickStatePath(".auto")
        If Len(Dir$(autoPath)) > 0 Then StateLoad autoPath
    End If
    UpdateGameTitle
    If gUseAudio Then
        AudioOutInit
#If SCV_DEBUG Then
        If gAudioOK And Len(gAudioCapturePath) > 0 Then AudioOutCaptureStart gAudioCapturePath
#End If
    End If
End Sub

'================================================
' RegisterAction
'================================================
Private Sub RegisterAction(ByVal actionId As Long, ByVal label As String, ByVal iconKey As String)
    RetroInput_DefineActionAt actionId, label, UiIcons_Find(iconKey)
End Sub

'================================================
' EmuAdapter_Register
'================================================
Public Sub EmuAdapter_Register()
    Dim k As Long
    RegisterAction SCV_BIND_P1_UP, "Player 1 Up", "input.up"
    RegisterAction SCV_BIND_P1_DOWN, "Player 1 Down", "input.down"
    RegisterAction SCV_BIND_P1_LEFT, "Player 1 Left", "input.left"
    RegisterAction SCV_BIND_P1_RIGHT, "Player 1 Right", "input.right"
    RegisterAction SCV_BIND_P1_FIRE_L, "Player 1 Fire L", "input.btn1"
    RegisterAction SCV_BIND_P1_FIRE_R, "Player 1 Fire R", "input.btn2"
    RegisterAction SCV_BIND_P2_UP, "Player 2 Up", "input.up"
    RegisterAction SCV_BIND_P2_DOWN, "Player 2 Down", "input.down"
    RegisterAction SCV_BIND_P2_LEFT, "Player 2 Left", "input.left"
    RegisterAction SCV_BIND_P2_RIGHT, "Player 2 Right", "input.right"
    RegisterAction SCV_BIND_P2_FIRE_L, "Player 2 Fire L", "input.btn1"
    RegisterAction SCV_BIND_P2_FIRE_R, "Player 2 Fire R", "input.btn2"
    RetroInput_AddDefaultKeyForRole SCV_BIND_P1_UP, RETRO_INPUT_UP
    RetroInput_AddDefaultKeyForRole SCV_BIND_P1_DOWN, RETRO_INPUT_DOWN
    RetroInput_AddDefaultKeyForRole SCV_BIND_P1_LEFT, RETRO_INPUT_LEFT
    RetroInput_AddDefaultKeyForRole SCV_BIND_P1_RIGHT, RETRO_INPUT_RIGHT
    RetroInput_AddDefaultKeyForRole SCV_BIND_P1_FIRE_L, RETRO_INPUT_BTN1
    RetroInput_AddDefaultKeyForRole SCV_BIND_P1_FIRE_R, RETRO_INPUT_BTN2
    RetroInput_AddDefaultKeyForRole SCV_BIND_P2_UP, RETRO_INPUT_UP, 2
    RetroInput_AddDefaultKeyForRole SCV_BIND_P2_DOWN, RETRO_INPUT_DOWN, 2
    RetroInput_AddDefaultKeyForRole SCV_BIND_P2_LEFT, RETRO_INPUT_LEFT, 2
    RetroInput_AddDefaultKeyForRole SCV_BIND_P2_RIGHT, RETRO_INPUT_RIGHT, 2
    RetroInput_AddDefaultKeyForRole SCV_BIND_P2_FIRE_L, RETRO_INPUT_BTN1, 2
    RetroInput_AddDefaultKeyForRole SCV_BIND_P2_FIRE_R, RETRO_INPUT_BTN2, 2
    RetroInput_AddDefaultPad SCV_BIND_P1_UP, UiGamepad_MakeCode(0, UI_PADCTL_UP)
    RetroInput_AddDefaultPad SCV_BIND_P1_DOWN, UiGamepad_MakeCode(0, UI_PADCTL_DOWN)
    RetroInput_AddDefaultPad SCV_BIND_P1_LEFT, UiGamepad_MakeCode(0, UI_PADCTL_LEFT)
    RetroInput_AddDefaultPad SCV_BIND_P1_RIGHT, UiGamepad_MakeCode(0, UI_PADCTL_RIGHT)
    RetroInput_AddDefaultPad SCV_BIND_P1_FIRE_L, UiGamepad_MakeCode(0, UI_PADCTL_FIRE1)
    RetroInput_AddDefaultPad SCV_BIND_P1_FIRE_R, UiGamepad_MakeCode(0, UI_PADCTL_FIRE2)
    RetroInput_AddDefaultPad SCV_BIND_P2_UP, UiGamepad_MakeCode(1, UI_PADCTL_UP)
    RetroInput_AddDefaultPad SCV_BIND_P2_DOWN, UiGamepad_MakeCode(1, UI_PADCTL_DOWN)
    RetroInput_AddDefaultPad SCV_BIND_P2_LEFT, UiGamepad_MakeCode(1, UI_PADCTL_LEFT)
    RetroInput_AddDefaultPad SCV_BIND_P2_RIGHT, UiGamepad_MakeCode(1, UI_PADCTL_RIGHT)
    RetroInput_AddDefaultPad SCV_BIND_P2_FIRE_L, UiGamepad_MakeCode(1, UI_PADCTL_FIRE1)
    RetroInput_AddDefaultPad SCV_BIND_P2_FIRE_R, UiGamepad_MakeCode(1, UI_PADCTL_FIRE2)
    RegisterAction SCV_BIND_START, "Start", "input.btnstart"
    RetroInput_AddDefaultKeyForRole SCV_BIND_START, RETRO_INPUT_START
    RetroInput_AddDefaultPad SCV_BIND_START, UiGamepad_MakeCode(0, UI_PADCTL_BTN_START)
    For k = 0 To 9
        RegisterAction SCV_BIND_KEYPAD_0 + k, "Keypad " & CStr(k), "input.numpad"
        RetroInput_AddDefaultKey SCV_BIND_KEYPAD_0 + k, 48 + k
    Next k
    RegisterAction SCV_BIND_KEYPAD_CL, "Keypad CL", "input.numpad"
    RetroInput_AddDefaultKey SCV_BIND_KEYPAD_CL, 8
    RetroInput_AddDefaultPad SCV_BIND_KEYPAD_CL, UiGamepad_MakeCode(0, UI_PADCTL_BTN_SELECT)
    RegisterAction SCV_BIND_KEYPAD_EN, "Keypad EN", "input.numpad"
    RetroInput_AddDefaultKey SCV_BIND_KEYPAD_EN, 13
    RetroMenu_AddItem "system", UI_ITEM_CHOICE, "machine", "Machine", "Yeno (PAL)", "Left/Right switch console model", UiIcons_Find("scv.system.machine")
End Sub

'================================================
' EmuAdapter_GetMediaFilter
'================================================
Public Function EmuAdapter_GetMediaFilter() As String
    EmuAdapter_GetMediaFilter = "SCV cartridges (*.zip;*.bin;*.rom;*.0)|*.zip;*.bin;*.rom;*.0|" & "ZIP archives (*.zip)|*.zip|" & "Raw ROMs (*.bin;*.rom;*.0)|*.bin;*.rom;*.0|" & "All files (*.*)|*.*"
End Function

'================================================
' EmuAdapter_GetMediaDialogTitle
'================================================
Public Function EmuAdapter_GetMediaDialogTitle() As String
    EmuAdapter_GetMediaDialogTitle = "Open Super Cassette Vision cartridge"
End Function

'================================================
' EmuAdapter_GetTargetFps
'================================================
Public Function EmuAdapter_GetTargetFps() As Double
    EmuAdapter_GetTargetFps = MachineFrameRate()
End Function

'================================================
' EmuAdapter_GetMediaStartDir
'================================================
Public Function EmuAdapter_GetMediaStartDir() As String
    If Len(gRomDir) > 0 Then
        On Error Resume Next
        If Len(Dir$(gRomDir, vbDirectory)) > 0 Then
            EmuAdapter_GetMediaStartDir = gRomDir
            Exit Function
        End If
        On Error GoTo 0
    End If
    EmuAdapter_GetMediaStartDir = App.path
End Function

'================================================
' EmuAdapter_GetGameTitle
'================================================
Public Function EmuAdapter_GetGameTitle() As String
    EmuAdapter_GetGameTitle = mGameTitle
End Function

'================================================
' EmuAdapter_GetMediaHash
'================================================
Public Function EmuAdapter_GetMediaHash() As String
    EmuAdapter_GetMediaHash = gCartMd5
End Function

'================================================
' EmuAdapter_LoadMedia
'================================================
Public Function EmuAdapter_LoadMedia(ByVal path As String) As Boolean
    mLastError = ""
    If Not LoadCart(path) Then
        mLastError = gLastError
        Exit Function
    End If
    MachineReset
    If gUseAudio And gAudioOK Then AudioOutFlush
    RetroSettings_SetString "LastRom", path
    UpdateRomDirFromPath path
    UpdateGameTitle
    EmuAdapter_LoadMedia = True
End Function

'================================================
' EmuAdapter_Reset
'================================================
Public Sub EmuAdapter_Reset()
    MachineReset
    If gUseAudio And gAudioOK Then AudioOutFlush
    UpdateGameTitle
End Sub

'================================================
' EmuAdapter_RunFrame
'================================================
Public Function EmuAdapter_RunFrame() As Boolean
    MachineRunFrame
    VideoBuildDib
    If gUseAudio And gAudioOK Then AudioOutPushFrame
    EmuAdapter_RunFrame = True
End Function

'================================================
' EmuAdapter_GetFrameDib
'================================================
Public Function EmuAdapter_GetFrameDib(ByRef width As Long, ByRef height As Long) As Long
    width = SCR_W
    height = SCR_H
    EmuAdapter_GetFrameDib = VideoDibPtr()
End Function

'================================================
' EmuAdapter_SaveState
'================================================
Public Function EmuAdapter_SaveState(ByRef data() As Byte) As Boolean
    Dim tmp As String
    mLastError = ""
    tmp = TempStatePath()
    If Not StateSave(tmp) Then
        mLastError = gLastError
        Exit Function
    End If
    If Not ReadBinFile(tmp, data) Then
        mLastError = "State transfer read failed"
        On Error Resume Next
        Kill tmp
        Exit Function
    End If
    On Error Resume Next
    Kill tmp
    EmuAdapter_SaveState = True
End Function

'================================================
' EmuAdapter_LoadState
'================================================
Public Function EmuAdapter_LoadState(ByRef data() As Byte) As Boolean
    Dim tmp As String
    mLastError = ""
    tmp = TempStatePath()
    If Not WriteBinFile(tmp, data) Then
        mLastError = "State transfer write failed"
        Exit Function
    End If
    If Not StateLoad(tmp) Then
        mLastError = gLastError
        On Error Resume Next
        Kill tmp
        Exit Function
    End If
    On Error Resume Next
    Kill tmp
    UpdateGameTitle
    EmuAdapter_LoadState = True
End Function

'================================================
' EmuAdapter_SetAudio
'================================================
Public Sub EmuAdapter_SetAudio(ByVal volume As Long, ByVal muted As Boolean)
    If volume < 0 Then volume = 0
    If volume > 100 Then volume = 100
    gMasterVolume = volume
    gMuted = muted
    If muted And gUseAudio And gAudioOK Then AudioOutFlush
End Sub

'================================================
' EmuAdapter_SetPaused
'================================================
Public Sub EmuAdapter_SetPaused(ByVal paused As Boolean)
    If paused And gUseAudio And gAudioOK Then AudioOutFlush
End Sub

'================================================
' EmuAdapter_RefreshMenu
'================================================
Public Sub EmuAdapter_RefreshMenu()
    If gMachine = MACHINE_YENO Then
        RetroMenu_SetValue "system", "machine", "Yeno (PAL)"
    Else
        RetroMenu_SetValue "system", "machine", "Epoch (NTSC)"
    End If
End Sub

'================================================
' EmuAdapter_MenuAction
'================================================
Public Function EmuAdapter_MenuAction(ByVal key As String) As Boolean
    Select Case key
    Case "machine"
        If gMachine = MACHINE_YENO Then gMachine = MACHINE_EPOCH Else gMachine = MACHINE_YENO
        MachineReset
        ApplyMachineSettings
        UpdateGameTitle
        RetroNotify "Machine: " & DeviceTitle(), UI_NOTIFY_INFO
        EmuAdapter_MenuAction = True
    End Select
End Function

'================================================
' EmuAdapter_MenuChange
'================================================
Public Function EmuAdapter_MenuChange(ByVal key As String, ByVal dir As Long) As Boolean
    Select Case key
    Case "machine"
        If gMachine = MACHINE_YENO Then gMachine = MACHINE_EPOCH Else gMachine = MACHINE_YENO
        MachineReset
        ApplyMachineSettings
        UpdateGameTitle
        RetroNotify "Machine: " & DeviceTitle(), UI_NOTIFY_INFO
        EmuAdapter_MenuChange = True
    End Select
End Function

'================================================
' EmuAdapter_GetLastError
'================================================
Public Function EmuAdapter_GetLastError() As String
    EmuAdapter_GetLastError = mLastError
End Function

'================================================
' EmuAdapter_Shutdown
'================================================
Public Sub EmuAdapter_Shutdown()
    On Error Resume Next
    SaveSramFile
    If gCartLoaded And Len(mSavesDir) > 0 Then StateSave QuickStatePath(".auto")
    AudioOutShutdown
End Sub
