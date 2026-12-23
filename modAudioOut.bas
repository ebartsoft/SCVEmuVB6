Attribute VB_Name = "modAudioOut"
Option Explicit

Private Const NUM_BUFS     As Long = 4
Private Const BUF_SAMPLES  As Long = 1024
Private Const START_BLOCKS As Long = 3
Private Const RING_SIZE    As Long = 32768

Public gAudioOK                                   As Boolean
Private gHwo                                      As Long
Private gWaveFmt                                  As WAVEFORMATEX
Private gHdr(0 To NUM_BUFS - 1)                   As WAVEHDR
Private gHdrBusy(0 To NUM_BUFS - 1)               As Boolean
Private gWaveBuf(0 To NUM_BUFS * BUF_SAMPLES - 1) As Integer
Private gRing(0 To RING_SIZE - 1)                 As Long
Private gRingHead                                 As Long
Private gRingTail                                 As Long
Private gRingCount                                As Long
Private gAudioStarted                             As Boolean
#If SCV_DEBUG Then
Private gCapFile                                  As Long
Private gCapOpen                                  As Boolean
Private gCapBytes                                 As Long
Private gCapBuf(0 To BUF_SAMPLES * 2 - 1)         As Byte
Private gCapHdr(0 To 43)                          As Byte
#End If

'================================================
' AudioOutInit
'================================================
Public Function AudioOutInit() As Boolean
    Dim rc As Long
    Dim i  As Long
    AudioOutShutdown
    gAudioOK = False
    gRingHead = 0: gRingTail = 0: gRingCount = 0
    gAudioStarted = False
    For i = 0 To NUM_BUFS - 1: gHdrBusy(i) = False: Next i
    gWaveFmt.wFormatTag = 1
    gWaveFmt.nChannels = 1
    gWaveFmt.nSamplesPerSec = SND_SAMPLE_RATE
    gWaveFmt.wBitsPerSample = 16
    gWaveFmt.nBlockAlign = 2
    gWaveFmt.nAvgBytesPerSec = SND_SAMPLE_RATE * 2
    gWaveFmt.cbSize = 0
    rc = waveOutOpen(gHwo, WAVE_MAPPER, gWaveFmt, 0, 0, 0)
    If rc <> 0 Then Exit Function
    gAudioOK = True
    AudioOutInit = True
End Function

#If SCV_DEBUG Then
'================================================
' AudioOutCaptureStart
'================================================
Public Sub AudioOutCaptureStart(ByVal path As String)
    Dim i As Long
    On Error GoTo Fail
    AudioOutCaptureStop
    If Len(path) = 0 Then Exit Sub
    For i = 0 To 43: gCapHdr(i) = 0: Next i
    gCapFile = FreeFile
    Open path For Binary Access Write As #gCapFile
    Put #gCapFile, , gCapHdr
    gCapBytes = 0
    gCapOpen = True
    Exit Sub
Fail:
    gCapOpen = False
End Sub

'================================================
' AudioOutCaptureStop
'================================================
Public Sub AudioOutCaptureStop()
    On Error Resume Next
    If gCapOpen Then
        CaptureHeader
        Seek #gCapFile, 1
        Put #gCapFile, , gCapHdr
        Close #gCapFile
        gCapOpen = False
    End If
End Sub

'================================================
' CaptureHeader
'================================================
Private Sub CaptureHeader()
    Dim dataLen As Long
    dataLen = gCapBytes
    PutU32A gCapHdr, 0, &H46464952: PutU32A gCapHdr, 4, 36 + dataLen: PutU32A gCapHdr, 8, &H45564157
    PutU32A gCapHdr, 12, &H20746D66: PutU32A gCapHdr, 16, 16: PutU16A gCapHdr, 20, 1: PutU16A gCapHdr, 22, 1
    PutU32A gCapHdr, 24, SND_SAMPLE_RATE: PutU32A gCapHdr, 28, SND_SAMPLE_RATE * 2
    PutU16A gCapHdr, 32, 2: PutU16A gCapHdr, 34, 16: PutU32A gCapHdr, 36, &H61746164: PutU32A gCapHdr, 40, dataLen
End Sub

'================================================
' PutU16A
'================================================
Private Sub PutU16A(ByRef b() As Byte, ByVal off As Long, ByVal v As Long)
    b(off) = CByte(v And &HFF&): b(off + 1) = CByte((v \ 256) And &HFF&)
End Sub

'================================================
' PutU32A
'================================================
Private Sub PutU32A(ByRef b() As Byte, ByVal off As Long, ByVal v As Long)
    b(off) = CByte(v And &HFF&): b(off + 1) = CByte((v \ 256) And &HFF&)
    b(off + 2) = CByte((v \ 65536) And &HFF&)
    b(off + 3) = CByte(((v And &H7FFFFFFF) \ 16777216) And &HFF&)
End Sub
#End If

'================================================
' AudioOutShutdown
'================================================
Public Sub AudioOutShutdown()
    Dim i As Long
#If SCV_DEBUG Then
    AudioOutCaptureStop
#End If
    If gHwo <> 0 Then
        waveOutReset gHwo
        For i = 0 To NUM_BUFS - 1
            If gHdrBusy(i) Then
                waveOutUnprepareHeader gHwo, gHdr(i), Len(gHdr(i))
                gHdrBusy(i) = False
            End If
        Next i
        waveOutClose gHwo
        gHwo = 0
    End If
    gAudioOK = False
    gAudioStarted = False
End Sub

'================================================
' AudioOutPushFrame
'================================================
Public Sub AudioOutPushFrame()
    Dim i    As Long
    Dim v    As Long
    Dim vol  As Long
    Dim head As Long
    Dim cnt  As Long
    If Not gAudioOK Then Exit Sub
    vol = gMasterVolume: If gMuted Then vol = 0
    head = gRingHead: cnt = gRingCount
    For i = 0 To gAudioSamples - 1
        If cnt < RING_SIZE Then
            If vol = 100 Then
                v = gAudioBuf(i)
            Else
                v = (gAudioBuf(i) * vol) \ 100
            End If
            gRing(head) = v
            head = (head + 1) And (RING_SIZE - 1)
            cnt = cnt + 1
        End If
    Next i
    gRingHead = head: gRingCount = cnt
    AudioOutService
End Sub

'================================================
' AudioOutService
'================================================
Private Sub AudioOutService()
    Dim i       As Long
    Dim k       As Long
    Dim rc      As Long
    Dim v       As Long
    Dim base    As Long
    Dim anyBusy As Boolean
    Dim tail    As Long
    Dim cnt     As Long
    If Not gAudioOK Then Exit Sub
    anyBusy = False
    For i = 0 To NUM_BUFS - 1
        If gHdrBusy(i) Then
            If (gHdr(i).dwFlags And WHDR_DONE) <> 0 Then
                waveOutUnprepareHeader gHwo, gHdr(i), Len(gHdr(i))
                gHdrBusy(i) = False
            Else
                anyBusy = True
            End If
        End If
    Next i
    tail = gRingTail
    cnt = gRingCount
    If gAudioStarted And Not anyBusy And cnt < START_BLOCKS * BUF_SAMPLES Then
        gAudioStarted = False
    End If
    If Not gAudioStarted Then
        If cnt < START_BLOCKS * BUF_SAMPLES Then Exit Sub
        gAudioStarted = True
    End If
    For i = 0 To NUM_BUFS - 1
        If Not gHdrBusy(i) Then
            If cnt < BUF_SAMPLES Then Exit For
            base = i * BUF_SAMPLES
            For k = 0 To BUF_SAMPLES - 1
                v = gRing(tail)
                tail = (tail + 1) And (RING_SIZE - 1)
                cnt = cnt - 1
                gWaveBuf(base + k) = CInt(v)
            Next k
#If SCV_DEBUG Then
            If gCapOpen Then
                On Error Resume Next
                CopyMemory gCapBuf(0), ByVal VarPtr(gWaveBuf(base)), BUF_SAMPLES * 2
                Put #gCapFile, , gCapBuf
                gCapBytes = gCapBytes + BUF_SAMPLES * 2
            End If
#End If
            gHdr(i).lpData = VarPtr(gWaveBuf(base))
            gHdr(i).dwBufferLength = BUF_SAMPLES * 2
            gHdr(i).dwBytesRecorded = 0
            gHdr(i).dwUser = 0
            gHdr(i).dwFlags = 0
            gHdr(i).dwLoops = 0
            gHdr(i).lpNext = 0
            gHdr(i).reserved = 0
            rc = waveOutPrepareHeader(gHwo, gHdr(i), Len(gHdr(i)))
            If rc = 0 Then
                rc = waveOutWrite(gHwo, gHdr(i), Len(gHdr(i)))
                If rc = 0 Then
                    gHdrBusy(i) = True
                Else
                    waveOutUnprepareHeader gHwo, gHdr(i), Len(gHdr(i))
                End If
            End If
        End If
    Next i
    gRingTail = tail
    gRingCount = cnt
End Sub

#If SCV_DEBUG Then
'================================================
' AudioOutSelfTest
'================================================
Public Function AudioOutSelfTest() As Boolean
    Dim i      As Long
    Dim k      As Long
    Dim base   As Long
    Dim ok     As Boolean
    Dim back() As Integer
    ReDim back(0 To BUF_SAMPLES - 1)
    ok = True
    For i = 0 To NUM_BUFS - 1
        base = i * BUF_SAMPLES
        For k = 0 To BUF_SAMPLES - 1
            gWaveBuf(base + k) = CInt(((i + 1) * 1000 + k) Mod 30000)
        Next k
    Next i
    For i = 0 To NUM_BUFS - 1
        base = i * BUF_SAMPLES
        CopyMemory back(0), ByVal VarPtr(gWaveBuf(base)), BUF_SAMPLES * 2
        For k = 0 To BUF_SAMPLES - 1
            If back(k) <> (((i + 1) * 1000 + k) Mod 30000) Then ok = False: Exit For
        Next k
    Next i
    AudioOutSelfTest = ok
End Function
#End If

'================================================
' AudioOutFlush
'================================================
Public Sub AudioOutFlush()
    Dim i As Long
    gRingHead = 0: gRingTail = 0: gRingCount = 0
    gAudioStarted = False
    If gAudioOK Then
        waveOutReset gHwo
        For i = 0 To NUM_BUFS - 1
            If gHdrBusy(i) Then
                waveOutUnprepareHeader gHwo, gHdr(i), Len(gHdr(i))
                gHdrBusy(i) = False
            End If
        Next i
    End If
End Sub
