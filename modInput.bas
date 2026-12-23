Attribute VB_Name = "modInput"
Option Explicit

Public Const SCV_BIND_P1_UP     As Long = 0
Public Const SCV_BIND_P1_DOWN   As Long = 1
Public Const SCV_BIND_P1_LEFT   As Long = 2
Public Const SCV_BIND_P1_RIGHT  As Long = 3
Public Const SCV_BIND_P1_FIRE_L As Long = 4
Public Const SCV_BIND_P1_FIRE_R As Long = 5
Public Const SCV_BIND_P2_UP     As Long = 6
Public Const SCV_BIND_P2_DOWN   As Long = 7
Public Const SCV_BIND_P2_LEFT   As Long = 8
Public Const SCV_BIND_P2_RIGHT  As Long = 9
Public Const SCV_BIND_P2_FIRE_L As Long = 10
Public Const SCV_BIND_P2_FIRE_R As Long = 11
Public Const SCV_BIND_START     As Long = 12
Public Const SCV_BIND_KEYPAD_0  As Long = 13
Public Const SCV_BIND_KEYPAD_CL As Long = 23
Public Const SCV_BIND_KEYPAD_EN As Long = 24
Public Const SCV_BIND_COUNT     As Long = 25

Private mDefaultTableBuilt                   As Boolean
Private mDefaultKey(0 To SCV_BIND_COUNT - 1) As Long
Private mDefaultsBuilt                       As Boolean
#If SCV_DEBUG Then
Private mTestOverride                        As Boolean
Private mTestJoy(0 To 1)                     As Long
Private mTestKey(0 To 11)                    As Boolean

'================================================
' InputTestReset
'================================================
Public Sub InputTestReset()
    Dim i As Long
    mTestOverride = False
    For i = 0 To 1: mTestJoy(i) = 0: Next i
    For i = 0 To 11: mTestKey(i) = False: Next i
End Sub

'================================================
' InputTestSetHardware
'================================================
Public Sub InputTestSetHardware(ByVal joy0 As Long, ByVal joy1 As Long, ByVal keypadMask As Long)
    Dim i As Long
    mTestOverride = True
    mTestJoy(0) = joy0 And &H3F&
    mTestJoy(1) = joy1 And &H3F&
    For i = 0 To 11
        mTestKey(i) = ((keypadMask And CLng(2 ^ i)) <> 0)
    Next i
End Sub
#End If

'================================================
' InputEnsureDefaultTable
'================================================
Private Sub InputEnsureDefaultTable()
    Dim k As Long
    If mDefaultTableBuilt Then Exit Sub
    mDefaultKey(SCV_BIND_P1_UP) = 38
    mDefaultKey(SCV_BIND_P1_DOWN) = 40
    mDefaultKey(SCV_BIND_P1_LEFT) = 37
    mDefaultKey(SCV_BIND_P1_RIGHT) = 39
    mDefaultKey(SCV_BIND_P1_FIRE_L) = 88
    mDefaultKey(SCV_BIND_P1_FIRE_R) = 67
    mDefaultKey(SCV_BIND_START) = 13
    For k = 0 To 9
        mDefaultKey(SCV_BIND_KEYPAD_0 + k) = 48 + k
    Next k
    mDefaultKey(SCV_BIND_KEYPAD_CL) = 8
    mDefaultKey(SCV_BIND_KEYPAD_EN) = 13
    mDefaultTableBuilt = True
End Sub

'================================================
' InputDefaultKey
'================================================
Public Function InputDefaultKey(ByVal actionId As Long) As Long
    If actionId < 0 Or actionId >= SCV_BIND_COUNT Then Exit Function
    InputEnsureDefaultTable
    InputDefaultKey = mDefaultKey(actionId)
End Function

'================================================
' InputEnsureDefaults
'================================================
Private Sub InputEnsureDefaults()
    Dim a As Long
    If mDefaultsBuilt Then Exit Sub
    If UiBindings_IsBuilt() Then
        mDefaultsBuilt = True
        Exit Sub
    End If
    UiBindings_Init SCV_BIND_COUNT
    InputEnsureDefaultTable
    For a = 0 To SCV_BIND_COUNT - 1
        UiBindings_AddDefault a, mDefaultKey(a)
    Next a
    mDefaultsBuilt = True
End Sub

'================================================
' InputResetBindings
'================================================
Public Sub InputResetBindings()
    InputEnsureDefaults
    UiBindings_ResetDefaults
End Sub

'================================================
' InputKeyName
'================================================
Public Function InputKeyName(ByVal keyCode As Long) As String
    InputKeyName = UiKeys_Name(keyCode)
End Function

'================================================
' InputKeyReserved
'================================================
Public Function InputKeyReserved(ByVal keyCode As Long) As Boolean
    InputKeyReserved = UiKeys_ReservedControl(keyCode)
End Function

'================================================
' InputKeyInUse
'================================================
Public Function InputKeyInUse(ByVal keyCode As Long) As Boolean
    InputEnsureDefaults
    InputKeyInUse = UiBindings_KeyInUse(keyCode)
End Function

'================================================
' InputRemoveKeyFromAll
'================================================
Public Sub InputRemoveKeyFromAll(ByVal keyCode As Long)
    InputEnsureDefaults
    UiBindings_RemoveKey keyCode
End Sub

'================================================
' InputBindingDisplay
'================================================
Public Function InputBindingDisplay(ByVal actionId As Long) As String
    InputEnsureDefaults
    InputBindingDisplay = UiBindings_Display(actionId)
End Function

'================================================
' InputBindAction
'================================================
Public Sub InputBindAction(ByVal actionId As Long, ByVal keyCode As Long)
    InputEnsureDefaults
    UiBindings_BindAction actionId, keyCode
End Sub

'================================================
' InputBindingsGetString
'================================================
Public Function InputBindingsGetString() As String
    InputEnsureDefaults
    InputBindingsGetString = UiBindings_GetString()
End Function

'================================================
' InputBindingsSetString
'================================================
Public Sub InputBindingsSetString(ByVal s As String)
    InputEnsureDefaults
    If Len(s) = 0 Then InputResetBindings: Exit Sub
    UiBindings_SetString s, SCV_BIND_COUNT
    If Len(Trim$(UiBindings_GetString())) = 0 Then InputResetBindings
End Sub

'================================================
' InputReadJoy
'================================================
Public Function InputReadJoy(ByVal player As Long) As Long
    Dim bits As Long
    Dim p    As Long
    p = 0
    If player <> 0 Then p = 1
#If SCV_DEBUG Then
    If mTestOverride Then InputReadJoy = mTestJoy(p): Exit Function
#End If
#If RETROUI_SHELL Then
    If p = 0 Then
        If RetroInput_ActionDown(SCV_BIND_P1_UP) Then bits = bits Or &H1&
        If RetroInput_ActionDown(SCV_BIND_P1_DOWN) Then bits = bits Or &H2&
        If RetroInput_ActionDown(SCV_BIND_P1_LEFT) Then bits = bits Or &H4&
        If RetroInput_ActionDown(SCV_BIND_P1_RIGHT) Then bits = bits Or &H8&
        If RetroInput_ActionDown(SCV_BIND_P1_FIRE_L) Then bits = bits Or &H10&
        If RetroInput_ActionDown(SCV_BIND_P1_FIRE_R) Then bits = bits Or &H20&
        If RetroInput_ActionDown(SCV_BIND_START) Then bits = bits Or &H30&
    Else
        If RetroInput_ActionDown(SCV_BIND_P2_UP) Then bits = bits Or &H1&
        If RetroInput_ActionDown(SCV_BIND_P2_DOWN) Then bits = bits Or &H2&
        If RetroInput_ActionDown(SCV_BIND_P2_LEFT) Then bits = bits Or &H4&
        If RetroInput_ActionDown(SCV_BIND_P2_RIGHT) Then bits = bits Or &H8&
        If RetroInput_ActionDown(SCV_BIND_P2_FIRE_L) Then bits = bits Or &H10&
        If RetroInput_ActionDown(SCV_BIND_P2_FIRE_R) Then bits = bits Or &H20&
    End If
    InputReadJoy = bits
#Else
    If p = 0 Then
        If gUiKeyState(gUiKeyBind(SCV_BIND_P1_UP)) <> 0 Then bits = bits Or &H1&
        If gUiKeyState(gUiKeyBind(SCV_BIND_P1_DOWN)) <> 0 Then bits = bits Or &H2&
        If gUiKeyState(gUiKeyBind(SCV_BIND_P1_LEFT)) <> 0 Then bits = bits Or &H4&
        If gUiKeyState(gUiKeyBind(SCV_BIND_P1_RIGHT)) <> 0 Then bits = bits Or &H8&
        If gUiKeyState(gUiKeyBind(SCV_BIND_P1_FIRE_L)) <> 0 Then bits = bits Or &H10&
        If gUiKeyState(gUiKeyBind(SCV_BIND_P1_FIRE_R)) <> 0 Then bits = bits Or &H20&
        If gUiKeyState(gUiKeyBind(SCV_BIND_START)) <> 0 Then bits = bits Or &H30&
    Else
        If gUiKeyState(gUiKeyBind(SCV_BIND_P2_UP)) <> 0 Then bits = bits Or &H1&
        If gUiKeyState(gUiKeyBind(SCV_BIND_P2_DOWN)) <> 0 Then bits = bits Or &H2&
        If gUiKeyState(gUiKeyBind(SCV_BIND_P2_LEFT)) <> 0 Then bits = bits Or &H4&
        If gUiKeyState(gUiKeyBind(SCV_BIND_P2_RIGHT)) <> 0 Then bits = bits Or &H8&
        If gUiKeyState(gUiKeyBind(SCV_BIND_P2_FIRE_L)) <> 0 Then bits = bits Or &H10&
        If gUiKeyState(gUiKeyBind(SCV_BIND_P2_FIRE_R)) <> 0 Then bits = bits Or &H20&
    End If
    InputReadJoy = bits Or (gUiPadState(p) And &H3F&)
#End If
End Function

'================================================
' InputReadKey
'================================================
Public Function InputReadKey(ByVal keyIdx As Long) As Boolean
#If SCV_DEBUG Then
    If mTestOverride Then
        If keyIdx >= 0 And keyIdx <= 11 Then InputReadKey = mTestKey(keyIdx)
        Exit Function
    End If
#End If
#If RETROUI_SHELL Then
    Select Case keyIdx
    Case 0 To 9
        InputReadKey = RetroInput_ActionDown(SCV_BIND_KEYPAD_0 + keyIdx)
    Case 10
        InputReadKey = RetroInput_ActionDown(SCV_BIND_KEYPAD_CL)
    Case 11
        InputReadKey = RetroInput_ActionDown(SCV_BIND_KEYPAD_EN) Or RetroInput_ActionDown(SCV_BIND_START)
    End Select
#Else
    Select Case keyIdx
    Case 0 To 9
        InputReadKey = (gUiKeyState(gUiKeyBind(SCV_BIND_KEYPAD_0 + keyIdx)) <> 0)
    Case 10
        InputReadKey = (gUiKeyState(gUiKeyBind(SCV_BIND_KEYPAD_CL)) <> 0)
    Case 11
        InputReadKey = (gUiKeyState(gUiKeyBind(SCV_BIND_KEYPAD_EN)) <> 0) Or (gUiKeyState(gUiKeyBind(SCV_BIND_START)) <> 0)
    End Select
#End If
End Function
