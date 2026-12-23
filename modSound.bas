Attribute VB_Name = "modSound"
Option Explicit

Private Const SND_DAC_GAIN As Double = 64#
Private Const SND_DC_R     As Double = 0.9985

#If SCV_DEBUG Then
Public gSndWrites            As Long
Public gSndPcm               As Long
Public gSndAck               As Long
Public gSndPeak              As Long
#End If
Public gSndAcc               As Long
Public gSndRawCount          As Long
Public gSndRaw(0 To 14000)   As Long
Public gSndDcX1              As Double
Public gSndDcY1              As Double
Private gSndPref(0 To 14001) As Long

'================================================
' SoundInit
'================================================
Public Sub SoundInit()
    SoundRomInit
    gSoundInit = True
End Sub

'================================================
' SoundReset
'================================================
Public Sub SoundReset()
    SoundCpuReset
    sndInReset = ((gPortC And &H08&) = 0)
    gSndAcc = 0
    gSndRawCount = 0
    gSndHostPending = False: gSndHostCountdown = 0
    gSndDcX1 = 0: gSndDcY1 = 0
#If SCV_DEBUG Then
    gSndWrites = 0: gSndPcm = 0: gSndAck = 0: gSndPeak = 0
#End If
    gAudioSamples = 0
End Sub

'================================================
' SoundAdvanceMain
'================================================
Public Sub SoundAdvanceMain(ByVal mainCycles As Long)
    Dim s         As Long
    Dim sndCycles As Long
    Dim k         As Long
    Dim raw       As Long
    If mainCycles <= 0 Then Exit Sub
    gSndAcc = gSndAcc + mainCycles * 3
    sndCycles = gSndAcc \ 16
    If sndCycles <= 0 Then Exit Sub
    gSndAcc = gSndAcc - sndCycles * 16
    raw = gSndRawCount
    For k = 1 To sndCycles
        If sndInReset Then
            s = 0
        Else
            s = SoundCpuCycle()
        End If
        If raw <= 14000 Then
            gSndRaw(raw) = s
            raw = raw + 1
        End If
        If gSndHostPending Then
            gSndHostCountdown = gSndHostCountdown - 1
            If gSndHostCountdown <= 0 Then
                SoundHostWrite gSndHostVal
                gSndHostPending = False
            End If
        End If
    Next k
    gSndRawCount = raw
End Sub

'================================================
' SoundMixFrame
'================================================
Public Sub SoundMixFrame()
    Dim n        As Long
    Dim i        As Long
    Dim j        As Long
    Dim rawCount As Long
    Dim stepSize As Double
    Dim a        As Double
    Dim b        As Double
    Dim avg      As Double
    Dim val      As Long
    Dim y        As Double
    Dim ia       As Double
    Dim ib       As Double
    Dim pref     As Long
#If SCV_DEBUG Then
    Dim av As Long
#End If
    If gMachine = MACHINE_YENO Then n = 882 Else n = 735
    gAudioSamples = n
    rawCount = gSndRawCount
    If rawCount <= 0 Then
        For i = 0 To n - 1: gAudioBuf(i) = 0: Next i
        Exit Sub
    End If
    pref = 0
    gSndPref(0) = 0
    For j = 0 To rawCount - 1
        pref = pref + gSndRaw(j)
        gSndPref(j + 1) = pref
    Next j
    stepSize = CDbl(rawCount) / CDbl(n)
    For i = 0 To n - 1
        a = CDbl(i) * stepSize
        b = CDbl(i + 1) * stepSize
        If a <= 0 Then
            ia = 0#
        ElseIf a >= rawCount Then
            ia = gSndPref(rawCount)
        Else
            j = Int(a)
            ia = gSndPref(j) + (a - j) * gSndRaw(j)
        End If
        If b <= 0 Then
            ib = 0#
        ElseIf b >= rawCount Then
            ib = gSndPref(rawCount)
        Else
            j = Int(b)
            ib = gSndPref(j) + (b - j) * gSndRaw(j)
        End If
        avg = (ib - ia) / stepSize
        val = CLng(avg * SND_DAC_GAIN)
        y = CDbl(val) - gSndDcX1 + SND_DC_R * gSndDcY1
        gSndDcX1 = CDbl(val)
        gSndDcY1 = y
        val = CLng(y)
        If val > 32767 Then val = 32767
        If val < -32768 Then val = -32768
#If SCV_DEBUG Then
        av = Abs(val)
        If av > gSndPeak Then gSndPeak = av
#End If
        gAudioBuf(i) = val
    Next i
    gSndRawCount = 0
End Sub
