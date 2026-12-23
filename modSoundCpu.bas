Attribute VB_Name = "modSoundCpu"
' Instruction-level functional port of the GPL MiSTer upd1771c.sv core
' (Copyright (c) 2024 David Hunter) with the SCV board wiring.
Option Explicit

Public sndPC                 As Long
Public sndA                  As Long
Public sndSA                 As Long
Public sndH                  As Long
Public sndSP                 As Long
Public sndX                  As Long
Public sndY                  As Long
Public sndN                  As Long
Public sndMD                 As Long
Public sndTS                 As Boolean
Public sndSS                 As Boolean
Public sndFl0                As Boolean
Public sndDA                 As Long
Public sndDacOut             As Long
Public sndTapMask            As Long
Public sndToneMask           As Long
Public sndMdToneIe           As Boolean
Public sndMdNsIe             As Boolean
Public sndMdNss              As Boolean
Public sndMdTimeIe           As Boolean
Public sndSkip               As Boolean
Public sndSkipS              As Boolean
Public sndNC                 As Long
Public sndNuc                As Long
Public sndNCeqD              As Boolean
Public sndToneCondD          As Boolean
Public sndToneTrig           As Boolean
Public sndTC                 As Long
Public sndNSSel              As Boolean
Public sndTimeCondD          As Boolean
Public sndIntPendingD        As Long
Public sndIntActive          As Long
Public sndIntLoadPC          As Long
Public sndPnc1               As Long
Public sndPnc2               As Long
Public sndPaoReg             As Long
Public sndPboReg             As Long
Public sndInReset            As Boolean
Public sndRam(0 To 63)       As Long
Public sndTblPending         As Boolean
Public sndTblDest            As Long
Public sndTblPtr             As Long
Public sndRomWords(0 To 511) As Long

'================================================
' SoundRomInit
'================================================
Public Sub SoundRomInit()
    Dim i As Long
    For i = 0 To 511
        sndRomWords(i) = (gSoundRom(i * 2) And &HFF&) Or ((gSoundRom(i * 2 + 1) And &HFF&) * 256)
    Next i
End Sub

'================================================
' SndTableByte
'================================================
Private Function SndTableByte(ByVal byteAddr As Long) As Long
    Dim wa As Long
    Dim w  As Long
    byteAddr = byteAddr And &HFFFF&
    wa = byteAddr \ 2
    If wa >= &H200& Then
        w = 0
    Else
        w = sndRomWords(wa And &H1FF&)
    End If
    If (byteAddr And 1) <> 0 Then
        SndTableByte = (w \ 256) And &HFF&
    Else
        SndTableByte = w And &HFF&
    End If
End Function

'================================================
' SndPushPC
'================================================
Private Sub SndPushPC(ByVal pc As Long)
    Dim base As Long
    base = &H20& + sndSP * 2
    sndRam(base) = pc And &HFF&
    sndRam(base + 1) = (pc \ 256) And &HFF&
    sndSP = (sndSP + 1) And 7
End Sub

'================================================
' SndPopPC
'================================================
Private Function SndPopPC() As Long
    Dim base As Long
    sndSP = (sndSP - 1) And 7
    base = &H20& + sndSP * 2
    SndPopPC = (sndRam(base) Or (sndRam(base + 1) * 256)) And &HFFF&
End Function

'================================================
' SndWritePB
'================================================
Private Sub SndWritePB(ByVal v As Long)
    Dim old0 As Boolean
    Dim new0 As Boolean
    old0 = (sndPboReg And 1) <> 0
    sndPboReg = v And &HFF&
    new0 = (sndPboReg And 1) <> 0
    If new0 And Not old0 Then
#If SCV_DEBUG Then
        gSndAck = gSndAck + 1
#End If
        CpuWriteSignal SIG_UPD7801_INTF1, 1, 1
    End If
End Sub

'================================================
' SoundCpuReset
'================================================
Public Sub SoundCpuReset()
    Dim i As Long
    sndPC = 0
    sndA = 0: sndSA = 0
    sndH = 0: sndSP = 0
    sndX = 0: sndY = 0
    sndN = 0
    sndMD = &H80&
    sndTS = False: sndSS = False: sndFl0 = False
    sndDA = 0: sndDacOut = 0
    sndTapMask = &H100&: sndToneMask = 0
    sndMdToneIe = False: sndMdNsIe = False: sndMdNss = False: sndMdTimeIe = False
    sndSkip = False: sndSkipS = False
    sndNC = 0: sndNuc = 0: sndNCeqD = False
    sndToneCondD = False: sndToneTrig = False
    sndTC = 0: sndNSSel = False: sndTimeCondD = False
    sndIntPendingD = 0: sndIntActive = 0: sndIntLoadPC = 0
    sndPnc1 = 0: sndPnc2 = 0
    sndPaoReg = 0: sndPboReg = 0
    sndTblPending = False: sndTblDest = 0: sndTblPtr = 0
    For i = 0 To 63: sndRam(i) = 0: Next i
End Sub

'================================================
' SndSyncDerived
'================================================
Public Sub SndSyncDerived()
    Select Case (sndMD \ 256) And 3
    Case 0: sndTapMask = &H100&
    Case 1: sndTapMask = &H080&
    Case 2: sndTapMask = &H020&
    Case 3: sndTapMask = &H010&
    End Select
    sndMdToneIe = (sndMD And &H02&) <> 0
    sndMdNsIe = (sndMD And &H04&) <> 0
    sndMdNss = (sndMD And &H08&) <> 0
    sndMdTimeIe = (sndMD And &H10&) <> 0
    If sndN < 8 Then
        sndToneMask = 0
    ElseIf sndN < &H10& Then
        sndToneMask = 4
    ElseIf sndN < &H20& Then
        sndToneMask = 2
    ElseIf sndN < &H40& Then
        sndToneMask = 1
    Else
        sndToneMask = 16
    End If
End Sub

'================================================
' SoundSetReset
'================================================
Public Sub SoundSetReset(ByVal pc3High As Boolean)
    If pc3High Then
        sndInReset = False
    Else
        SoundCpuReset
        sndInReset = True
    End If
End Sub

'================================================
' SoundHostWrite
'================================================
Public Sub SoundHostWrite(ByVal value As Long)
    sndPaoReg = value And &HFF&
#If SCV_DEBUG Then
    gSndWrites = gSndWrites + 1
#End If
End Sub

'================================================
' SndIntVector
'================================================
Private Function SndIntVector() As Long
    Dim v As Long
    v = 0
    If (sndIntLoadPC And 1) <> 0 Then
        v = &H20&
        If sndN >= &H40& Then
            v = v Or &H0C&
        ElseIf sndN >= &H20& Then
            v = v Or &H08&
        ElseIf sndN >= &H10& Then
            v = v Or &H04&
        End If
    End If
    If (sndIntLoadPC And 2) <> 0 Then v = v Or &H48&
    If (sndIntLoadPC And 4) <> 0 Then v = v Or &H60&
    If (sndIntLoadPC And 8) <> 0 Then v = v Or &H80&
    SndIntVector = v And &HFFF&
End Function

'================================================
' SoundCpuCycles
'================================================
Public Function SoundCpuCycles(ByVal cycleCount As Long, ByVal recordRaw As Boolean, ByRef raw As Long) As Long
    Dim op          As Long
    Dim nextPC      As Long
    Dim r           As Long
    Dim n           As Long
    Dim k           As Long
    Dim src         As Long
    Dim dst         As Long
    Dim res         As Long
    Dim sum         As Long
    Dim cycleIdx    As Long
    Dim co          As Boolean
    Dim zero        As Boolean
    Dim clearSkip   As Boolean
    Dim testOut     As Boolean
    Dim testIfSet   As Boolean
    Dim clrActive   As Long
    Dim isH         As Boolean
    Dim memAddr     As Long
    Dim base        As Long
    Dim idx         As Long
    Dim b8          As Boolean
    Dim b9          As Boolean
    Dim b10         As Boolean
    Dim b11         As Boolean
    Dim b12         As Boolean
    Dim xorb        As Boolean
    Dim tmp         As Long
    Dim dstIsA      As Boolean
    Dim memIsH      As Boolean
    Dim skipSpecial As Boolean
    Dim toneCond    As Boolean
    Dim nsTap       As Boolean
    Dim nsTrig      As Boolean
    Dim timeTrig    As Boolean
    Dim setPend     As Long
    Dim pendingComb As Long
    Dim prio        As Long
    Dim oldPnc1     As Long
    Dim oldPnc2     As Long
    Dim nsNow       As Boolean
    Dim fb          As Long
    Dim tc          As Long
    For cycleIdx = 1 To cycleCount
    clrActive = 0
    If sndIntLoadPC <> 0 Then
        SndPushPC sndPC
        sndSA = sndA
        sndSkipS = sndSkip
        sndSkip = False
        sndPC = SndIntVector()
        sndIntLoadPC = 0
        GoTo Finish
    End If
    If sndTblPending Then
        tmp = SndTableByte(sndTblPtr)
        If (sndTblDest And 1) <> 0 Then
            sndA = tmp And &HFF&
        End If
        If (sndTblDest And 2) <> 0 Then
            sndX = tmp And &H7F&
            sndTS = (tmp And &H80&) <> 0
        End If
        If (sndTblDest And 4) <> 0 Then
            sndY = tmp And &H1F&
        End If
        sndTblPending = False
        If sndIntLoadPC <> 0 Then
            SndPushPC sndPC
            sndSA = sndA
            sndSkipS = sndSkip
            sndSkip = False
            sndPC = SndIntVector()
            sndIntLoadPC = 0
        End If
        GoTo Finish
    End If
    If sndSkip Then
        sndSkip = False
        sndPC = (sndPC + 1) And &HFFF&
        GoTo Finish
    End If
    If sndPC < &H200& Then op = sndRomWords(sndPC) Else op = 0
    nextPC = (sndPC + 1) And &HFFF&
    sndPC = nextPC
    clearSkip = True
    testOut = False
    testIfSet = True
    clrActive = 0
    skipSpecial = False
    If op = &H050C& Then
        If (sndY And 1) <> 0 Then
            sndA = ((sndA + sndX) \ 2) And &H7F&
        Else
            sndA = (sndA \ 2) And &H7F&
        End If
        sndY = (sndY \ 2) And &H1F&
        sndSkip = False
        GoTo Finish
    ElseIf op = &H0401& Then
        sndA = sndPaoReg And &HFF&
        sndSkip = False
        GoTo Finish
    ElseIf op = &H0000& Then
        sndSkip = False
        GoTo Finish
    ElseIf op = &H0408& Then
        sndA = (((sndA * 2) And &HFF&) Or ((sndA \ 128) And 1)) And &HFF&
        sndSkip = False
        GoTo Finish
    ElseIf op = &H0800& Then
        sndSP = (sndSP - 1) And 7
        tmp = &H20& + sndSP * 2
        sndPC = (sndRam(tmp) Or (sndRam(tmp + 1) * 256)) And &HFFF&
        sndSkip = False
        GoTo Finish
    ElseIf op = &H090F& Then
        sndSP = (sndSP - 1) And 7
        tmp = &H20& + sndSP * 2
        sndPC = (sndRam(tmp) Or (sndRam(tmp + 1) * 256)) And &HFFF&
        sndA = sndSA And &HFF&
        sndSkip = sndSkipS
        clrActive = 15
        GoTo Finish
    ElseIf op = &H0502& Then
        sndDA = sndA And &HFF&
        If sndSS Then sndDA = sndDA Or &H100&
        If sndSS Xor sndTS Then sndDA = sndDA Or &H200&
        sndDacOut = sndDA And &HFF&
        If (sndDA And &H200&) <> 0 Then sndDacOut = sndDacOut Xor &HFF&
        If (sndDA And &H100&) <> 0 Then sndDacOut = -(sndDacOut + 1)
#If SCV_DEBUG Then
        gSndPcm = gSndPcm + 1
#End If
        sndSkip = False
        GoTo Finish
    End If
    Select Case (op And &HF000&)
    Case &H0000&, &H1000&
        Select Case op
        Case &H050C&:
            If (sndY And 1) <> 0 Then
                sndA = ((sndA + sndX) \ 2) And &H7F&
            Else
                sndA = (sndA \ 2) And &H7F&
            End If
            sndY = (sndY \ 2) And &H1F&
        Case &H0401&:
            sndA = sndPaoReg And &HFF&
        Case &H0000&:
        Case &H0408&:
            sndA = (((sndA * 2) And &HFF&) Or ((sndA \ 128) And 1)) And &HFF&
        Case &H0800&:
            sndPC = SndPopPC()
        Case &H0502&:
            sndDA = sndA And &HFF&
            If sndSS Then sndDA = sndDA Or &H100&
            If sndSS Xor sndTS Then sndDA = sndDA Or &H200&
            sndDacOut = sndDA And &HFF&
            If (sndDA And &H200&) <> 0 Then sndDacOut = sndDacOut Xor &HFF&
            If (sndDA And &H100&) <> 0 Then sndDacOut = -(sndDacOut + 1)
#If SCV_DEBUG Then
            gSndPcm = gSndPcm + 1
#End If
        Case &H0208&:
            sndX = sndA And &H7F&
        Case &H0201&:
            sndN = sndA And &HFF&
            If sndN < 8 Then
                sndToneMask = 0
            ElseIf sndN < &H10& Then
                sndToneMask = 4
            ElseIf sndN < &H20& Then
                sndToneMask = 2
            ElseIf sndN < &H40& Then
                sndToneMask = 1
            Else
                sndToneMask = 16
            End If
        Case &H0002&:
            sndPaoReg = sndA And &HFF&
        Case &H0004&:
            SndWritePB sndA
        Case &H0008&:
            sndX = sndPnc1 And &H7F&
        Case &H0402&:
            sndA = 0
        Case &H0404&:
            sndA = (((sndA And 1) * 128) Or ((sndA And &HFF&) \ 2)) And &HFF&
        Case &H0504&:
            If (sndY And 1) = 0 Then sndA = (sndA \ 2) And &H7F&
            sndY = (sndY \ 2) And &H1F&
        Case &H1405&:
            sndA = sndRam(sndH And &H3F&) And &HFF&
        Case &H1601&:
            sndRam(sndH And &H3F&) = sndA And &HFF&
        Case &H1605&:
            tmp = sndRam(sndH And &H3F&)
            sndRam(sndH And &H3F&) = sndA And &HFF&
            sndA = tmp And &HFF&
        Case Else
            tmp = op And &HFE0F&
            If tmp = &H1201& Then
                r = (op \ 16) And &H1F&
                sndRam(r) = sndA And &HFF&
            ElseIf tmp = &H1409& Then
                r = (op \ 16) And &H1F&
                dst = sndRam(r) And &HFF&
                xorb = sndMdNss And ((sndPnc2 And 4) <> 0)
                If sndTS Xor xorb Then
                    co = dst < (sndA And &HFF&)
                    res = (dst - (sndA And &HFF&)) And &HFF&
                Else
                    sum = dst + (sndA And &HFF&)
                    co = sum > &HFF&
                    res = sum And &HFF&
                End If
                sndSS = sndTS Xor co
                sndA = res
            ElseIf tmp = &H1000& Then
                r = (op \ 16) And &H1F&
                sndY = sndRam(r) And &H1F&
            ElseIf tmp = &H1005& Then
                r = (op \ 16) And &H1F&
                sndA = sndRam(r) And &HFF&
            ElseIf tmp = &H1205& Then
                r = (op \ 16) And &H1F&
                tmp = sndRam(r)
                sndRam(r) = sndA And &HFF&
                sndA = tmp And &HFF&
            ElseIf tmp = &H100A& Then
                r = (op \ 16) And &H1F&
                sndH = sndRam(r) And &H3F&
            ElseIf tmp = &H1202& Then
                r = (op \ 16) And &H1F&
                sndRam(r) = sndH And &H3F&
            ElseIf tmp = &H120A& Then
                r = (op \ 16) And &H1F&
                tmp = sndRam(r)
                sndRam(r) = sndH And &H3F&
                sndH = tmp And &H3F&
            ElseIf (op And &HF900&) = &H0900& Then
                sndPC = SndPopPC()
                sndA = sndSA And &HFF&
                sndSkip = sndSkipS
                If (op And 1) <> 0 Then clrActive = clrActive Or 1
                If (op And 2) <> 0 Then clrActive = clrActive Or 2
                If (op And 4) <> 0 Then clrActive = clrActive Or 8
                If (op And 8) <> 0 Then clrActive = clrActive Or 4
                clearSkip = False
                skipSpecial = True
            ElseIf ((op And &HFE00&) = &H1800&) Or ((op And &HFE00&) = &H1A00&) Then
                r = (op \ 16) And &H1E&
                sndTblPtr = (sndRam(r And &H3F&) Or (sndRam((r + 1) And &H3F&) * 256)) And &HFFFF&
                sndTblDest = op And &HF&
                sndTblPending = True
            End If
        End Select
    Case &H2000&
        If (op And &HFF80&) = &H2100& Then
            n = op And &H7F&
            sndMD = (sndMD And &HE0&) Or (n And &H1F&)
            If (n And &H40&) <> 0 Then sndMD = sndMD Or &H200&
            If (n And &H20&) <> 0 Then sndMD = sndMD Or &H100&
            SndSyncDerived
        End If
    Case &H3000&
        If (op And &HFF00&) = &H3400& Then
            sndA = op And &HFF&
        ElseIf (op And &HFFC0&) = &H3800& Then
            sndH = op And &H3F&
        ElseIf (op And &HFF00&) = &H3200& Then
            sndRam(sndH And &H3F&) = op And &HFF&
        ElseIf (op And &HFF1F&) = &H3100& Then
            n = op And &HFF&
            sndMD = (sndMD And &H1F&) Or ((n \ 32) And &H07&) * 32
            sndMD = (sndMD And &HE0&) Or (n And &H1F&)
            If (n And &H40&) <> 0 Then sndMD = sndMD Or &H200&
            If (n And &H20&) <> 0 Then sndMD = sndMD Or &H100&
            SndSyncDerived
        End If
    Case &H4000&, &H5000&
        r = (op \ 256) And &H1F&
        sndRam(r) = op And &HFF&
    Case &H6000&
        sndPC = op And &HFFF&
    Case &H7000&
        SndPushPC nextPC
        sndPC = op And &HFFF&
    Case &H8000&
        b8 = (op And &H0100&) <> 0
        k = (op \ 512) And 7
        n = op And &HFF&
        If b8 Then
        Else
            dst = sndA And &HFF&
            src = n
            Select Case k And 3
            Case 0:
                sum = dst + src
                res = sum And &HFF&
                co = sum > &HFF&
            Case 1:
                res = (dst And src) And &HFF&
            Case 2:
                res = (dst - src) And &HFF&
                co = dst < src
            End Select
            If k = 3 Then
                res = (dst Or src) And &HFF&
            ElseIf k = 7 Then
                res = (dst Xor src) And &HFF&
            End If
            zero = (res = 0)
            If k < 4 Then
                clearSkip = True
                sndA = res
            ElseIf k = 4 Then
                clearSkip = False: testOut = co: testIfSet = True
                sndA = res
            ElseIf k = 5 Then
                clearSkip = False: testOut = zero: testIfSet = True
                sndA = res
            ElseIf k = 6 Then
                clearSkip = False: testOut = co: testIfSet = True
                sndA = res
            Else
                clearSkip = True
                sndA = res
            End If
        End If
    Case &H9000&
        If (op And &H0100&) = 0 Then
            k = (op \ 512) And 7
            n = op And &HFF&
            dst = sndA And &HFF&
            Select Case k And 3
            Case 0:
                sum = dst + n
                res = sum And &HFF&
                co = sum > &HFF&
            Case 1:
                res = (dst And n) And &HFF&
            Case 2:
                res = (dst - n) And &HFF&
                co = dst < n
            Case 3:
                res = (dst Xor n) And &HFF&
            End Select
            zero = (res = 0)
            clearSkip = False
            If (k And 1) = 0 Then testOut = co Else testOut = zero
            If (k And 4) <> 0 Then testIfSet = True Else testIfSet = False
        End If
    Case &HA000&, &HB000&
        b8 = (op And &H0100&) <> 0
        b9 = (op And &H0200&) <> 0
        b10 = (op And &H0400&) <> 0
        b11 = (op And &H0800&) <> 0
        b12 = (op And &H1000&) <> 0
        n = op And &HFF&
        isH = b8
        If isH Then dst = sndH And &H3F& Else dst = sndRam(sndH And &H3F&) And &HFF&
        If b10 And Not b9 Then
            res = (dst - n) And &HFF&
            co = dst < n
        ElseIf b9 Then
            If Not b10 Then
                res = (dst And n) And &HFF&
            ElseIf b12 Or b11 Then
                res = (dst Xor n) And &HFF&
            Else
                res = (dst Or n) And &HFF&
            End If
        Else
            sum = dst + n
            res = sum And &HFF&
            co = sum > &HFF&
        End If
        zero = (res = 0)
        If Not b12 Then
            If isH Then
                sndH = res And &H3F&
            Else
                sndRam(sndH And &H3F&) = res And &HFF&
            End If
        End If
        clearSkip = (Not b12) And ((Not b11) Or (b11 And b10 And b9))
        If Not clearSkip Then
            If b9 Then testOut = zero Else testOut = co
            testIfSet = b11
        End If
    Case &HC000&, &HD000&
        base = ((op \ 256) And &HFE&)
        idx = (base - &HC0&) \ 2
        b8 = (op And &H0100&) <> 0
        b9 = (op And &H0200&) <> 0
        b10 = (op And &H0400&) <> 0
        b11 = (op And &H0800&) <> 0
        dstIsA = (op And 8) = 0
        memIsH = (op And 1) <> 0
        If memIsH Then memAddr = sndH And &H3F& Else memAddr = (op \ 16) And &H1F&
        If dstIsA Then
            dst = sndA And &HFF&
            src = sndRam(memAddr) And &HFF&
        Else
            dst = sndRam(memAddr) And &HFF&
            src = sndA And &HFF&
        End If
        Select Case (idx And 7)
        Case 0, 4:
            sum = dst + src
            res = sum And &HFF&
            co = sum > &HFF&
        Case 1, 5:
            res = (dst And src) And &HFF&
        Case 2, 6:
            res = (dst - src) And &HFF&
            co = dst < src
        Case 3:
            If idx < 8 Then res = (dst Or src) And &HFF& Else res = (dst Xor src) And &HFF&
        Case 7:
            res = (dst Xor src) And &HFF&
        End Select
        zero = (res = 0)
        If idx < 8 Then
            If dstIsA Then
                sndA = res
            Else
                sndRam(memAddr) = res And &HFF&
            End If
            If idx <= 3 Or idx = 7 Then
                clearSkip = True
            Else
                clearSkip = False
                testIfSet = True
                If idx = 4 Then testOut = co
                If idx = 5 Then testOut = zero
                If idx = 6 Then testOut = co
            End If
        Else
            clearSkip = False
            If (idx And 1) = 0 Then b9 = False Else b9 = True
            If b9 Then testOut = zero Else testOut = co
            testIfSet = b11
        End If
    Case &HE000&
        k = (op \ 512) And 7
        r = (op \ 16) And &H1F&
        n = op And &HF&
        dst = sndRam(r) And &HFF&
        If (k And 2) = 0 Then
            sum = dst + n
            res = sum And &HFF&
            co = sum > &HFF&
        Else
            res = (dst - n) And &HFF&
            co = dst < n
        End If
        If (k And 4) = 0 Then sndRam(r) = res And &HFF&
        If k = 0 Or k = 2 Then
            clearSkip = True
        Else
            clearSkip = False
            testOut = co
            If (k And 1) <> 0 Then testIfSet = True Else testIfSet = False
        End If
    Case &HF000&
        r = (op \ 16) And &H1F&
        n = op And &HF&
        dst = sndRam(r) And &HFF&
        b9 = (op And &H0200&) <> 0
        b11 = (op And &H0800&) <> 0
        If b9 Then
            If (sndMD And 1) = 0 Then
                res = (dst And &HE0&) Or ((dst + n) And &H1F&)
                co = ((dst And &H1F&) + n) > 31
            Else
                res = (dst And &HC0&) Or ((dst + n) And &H3F&)
                co = ((dst And &H3F&) + n) > 63
            End If
            If Not b11 Then sndRam(r) = res And &HFF&
            clearSkip = False
            testOut = co
            testIfSet = True
        ElseIf b11 Then
            clearSkip = False
            testOut = False
            testIfSet = True
        Else
            res = (dst And &HE0&) Or ((dst + n) And &H1F&)
            sndRam(r) = res And &HFF&
            clearSkip = True
        End If
    End Select
    If skipSpecial Then
    ElseIf clearSkip Then
        sndSkip = False
    Else
        sndSkip = (testOut = testIfSet)
    End If
Finish:
    If sndToneMask = 16 Then
        toneCond = sndNCeqD
    Else
        toneCond = (sndNuc And sndToneMask) <> 0
    End If
    tc = sndTC
    nsTap = (tc And sndTapMask) <> 0
    nsTrig = (Not nsTap) And sndNSSel
    timeTrig = ((tc And &H100&) = 0) And sndTimeCondD
    setPend = 0
    If sndToneTrig And sndMdToneIe Then setPend = 1
    If nsTrig And sndMdNsIe Then setPend = setPend Or 2
    If timeTrig And sndMdTimeIe Then setPend = setPend Or 8
    If sndIntActive = 0 Then
        pendingComb = sndIntPendingD Or setPend
        If pendingComb = 0 Then
            sndIntLoadPC = 0
        Else
            prio = (pendingComb And (-pendingComb)) And (Not clrActive)
            sndIntLoadPC = prio
            sndIntActive = prio
            sndIntPendingD = pendingComb
        End If
    Else
        pendingComb = (sndIntPendingD Or setPend) And (Not sndIntActive)
        sndIntPendingD = pendingComb
        sndIntActive = sndIntActive And (Not clrActive)
        sndIntLoadPC = 0
    End If
    sndToneTrig = (Not toneCond) And sndToneCondD
    sndToneCondD = toneCond
    sndTimeCondD = (tc And &H100&) <> 0
    If sndNC = 1 Then
        sndNC = sndN
        If sndNCeqD Then sndNuc = (sndNuc + 1) And 7
        sndNCeqD = True
    Else
        sndNC = (sndNC - 1) And &HFF&
        If sndNCeqD Then sndNuc = (sndNuc + 1) And 7
        sndNCeqD = False
    End If
    sndNSSel = nsTap
    sndTC = (tc + 1) And &H1FF&
    If nsTrig Then
        oldPnc1 = sndPnc1 And &H7F&
        oldPnc2 = sndPnc2 And 7
        nsNow = sndMdNss And ((oldPnc2 And 4) <> 0)
        fb = 1
        If ((oldPnc1 And &H20&) <> 0) Xor ((oldPnc1 And &H40&) <> 0) Then fb = 0
        sndPnc1 = (((oldPnc1 And &H3F&) * 2) Or fb) And &H7F&
        If sndMdNss Then
            fb = 1
            If (oldPnc2 And 1) <> 0 Then fb = 0
        Else
            fb = 1
            If (((oldPnc2 And 2) <> 0) Xor nsNow) Then fb = 0
        End If
        sndPnc2 = (((oldPnc2 And 3) * 2) Or fb) And 7
    End If
    If recordRaw Then
        If raw <= 14000 Then
            gSndRaw(raw) = sndDacOut
            raw = raw + 1
        End If
        If gSndHostPending Then
            gSndHostCountdown = gSndHostCountdown - 1
            If gSndHostCountdown <= 0 Then
                SoundHostWrite gSndHostVal
                gSndHostPending = False
            End If
        End If
    End If
    Next cycleIdx
    SoundCpuCycles = sndDacOut
End Function

'================================================
' SoundCpuCycle
'================================================
Public Function SoundCpuCycle() As Long
    Dim dummyRaw As Long
    SoundCpuCycles 1, False, dummyRaw
    SoundCpuCycle = sndDacOut
End Function
