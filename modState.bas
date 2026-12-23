Attribute VB_Name = "modState"
Option Explicit

Private Const STATE_MAGIC   As String = "SCVST005"
Private Const STATE_VERSION As Long = 5

'================================================
' StateSave
'================================================
Public Function StateSave(ByVal path As String) As Boolean
    Dim f     As Long
    Dim dummy As Long
    dummy = 0
    On Error GoTo Fail
    f = FreeFile
    Open path For Binary Access Write As #f
    Put #f, , STATE_MAGIC
    Put #f, , STATE_VERSION
    Put #f, , gCartCrc
    Put #f, , gMachine
    Put #f, , gFrameCount
    Put #f, , rV: Put #f, , rA: Put #f, , rB: Put #f, , rC
    Put #f, , rD: Put #f, , rE: Put #f, , rH: Put #f, , rL
    Put #f, , rV2: Put #f, , rA2: Put #f, , rB2: Put #f, , rC2
    Put #f, , rD2: Put #f, , rE2: Put #f, , rH2: Put #f, , rL2
    Put #f, , gPC: Put #f, , gSP: Put #f, , gPrevPC
    Put #f, , rPSW: Put #f, , rIRR: Put #f, , rIFF: Put #f, , rSIRQ: Put #f, , rHALT
    Put #f, , rMK: Put #f, , rMB: Put #f, , rMC: Put #f, , rTM0: Put #f, , rTM1: Put #f, , rSR
    Put #f, , rSAK: Put #f, , rTO: Put #f, , rHLDA
    Put #f, , gSIO: Put #f, , gSCK
    Put #f, , gSioCount: Put #f, , gScount: Put #f, , gTcount
    Put #f, , gCpuWait: Put #f, , gCpuPeriod
    Put #f, , gPortA: Put #f, , gPortB: Put #f, , gPortC: Put #f, , gCPUPortC
    Put #f, , gPortPaused
    Put #f, , gVram
    Put #f, , gIntRam
    Put #f, , gSram
    Put #f, , gVdc0: Put #f, , gVdc1: Put #f, , gVdc2: Put #f, , gVdc3
    Put #f, , gShadowAtb
    Put #f, , gShadowVdc
    Put #f, , gVblankIrq
    Put #f, , sndInReset
    Put #f, , sndPC: Put #f, , sndA: Put #f, , sndSA: Put #f, , sndH: Put #f, , sndSP
    Put #f, , sndX: Put #f, , sndY: Put #f, , sndN: Put #f, , sndMD
    Put #f, , sndTS: Put #f, , sndSS: Put #f, , sndFl0: Put #f, , sndDA
    Put #f, , sndSkip: Put #f, , sndSkipS
    Put #f, , sndNC: Put #f, , sndNuc: Put #f, , sndNCeqD
    Put #f, , sndToneCondD: Put #f, , sndToneTrig
    Put #f, , sndTC: Put #f, , sndNSSel: Put #f, , sndTimeCondD
    Put #f, , sndIntPendingD: Put #f, , sndIntActive: Put #f, , sndIntLoadPC
    Put #f, , sndPnc1: Put #f, , sndPnc2
    Put #f, , sndPaoReg: Put #f, , sndPboReg
    Put #f, , sndRam
    Put #f, , sndTblPending: Put #f, , sndTblDest: Put #f, , sndTblPtr
    Put #f, , gSndAcc
    Put #f, , gSndHostPending: Put #f, , gSndHostVal: Put #f, , gSndHostCountdown
    Put #f, , gSndDcX1: Put #f, , gSndDcY1
#If SCV_DEBUG Then
    Put #f, , gSndWrites: Put #f, , dummy: Put #f, , gSndPcm: Put #f, , gSndAck: Put #f, , gSndPeak
#Else
    Put #f, , dummy: Put #f, , dummy: Put #f, , dummy: Put #f, , dummy: Put #f, , dummy
#End If
    Put #f, , gCpuTimeline
    Put #f, , gFrameBase
    Close #f
    StateSave = True
    Exit Function
Fail:
    On Error Resume Next
    Close #f
    StateSave = False
End Function

'================================================
' StateLoad
'================================================
Public Function StateLoad(ByVal path As String) As Boolean
    Dim f     As Long
    Dim ver   As Long
    Dim crc   As Long
    Dim mach  As Long
    Dim dummy As Long
    Dim magic As String * 8
    StateLoad = False
    On Error GoTo Fail
    If Len(Dir$(path)) = 0 Then gLastError = "State file not found.": Exit Function
    f = FreeFile
    Open path For Binary Access Read As #f
    Get #f, , magic
    If Left$(magic, 8) <> STATE_MAGIC Then Close #f: gLastError = "Bad state magic.": Exit Function
    Get #f, , ver
    If ver <> STATE_VERSION Then Close #f: gLastError = "Bad state version.": Exit Function
    Get #f, , crc
    If crc <> gCartCrc Then Close #f: gLastError = "Save state is for a different cartridge.": Exit Function
    Get #f, , mach
    If mach <> gMachine Then Close #f: gLastError = "Save state is for a different console model.": Exit Function
    Get #f, , gFrameCount
    Get #f, , rV: Get #f, , rA: Get #f, , rB: Get #f, , rC
    Get #f, , rD: Get #f, , rE: Get #f, , rH: Get #f, , rL
    Get #f, , rV2: Get #f, , rA2: Get #f, , rB2: Get #f, , rC2
    Get #f, , rD2: Get #f, , rE2: Get #f, , rH2: Get #f, , rL2
    Get #f, , gPC: Get #f, , gSP: Get #f, , gPrevPC
    Get #f, , rPSW: Get #f, , rIRR: Get #f, , rIFF: Get #f, , rSIRQ: Get #f, , rHALT
    Get #f, , rMK: Get #f, , rMB: Get #f, , rMC: Get #f, , rTM0: Get #f, , rTM1: Get #f, , rSR
    Get #f, , rSAK: Get #f, , rTO: Get #f, , rHLDA
    Get #f, , gSIO: Get #f, , gSCK
    Get #f, , gSioCount: Get #f, , gScount: Get #f, , gTcount
    Get #f, , gCpuWait: Get #f, , gCpuPeriod
    Get #f, , gPortA: Get #f, , gPortB: Get #f, , gPortC: Get #f, , gCPUPortC
    SyncCartMapping
    Get #f, , gPortPaused
    Get #f, , gVram
    Get #f, , gIntRam
    Get #f, , gSram
    SyncMemoryMap
    Get #f, , gVdc0: Get #f, , gVdc1: Get #f, , gVdc2: Get #f, , gVdc3
    Get #f, , gShadowAtb
    Get #f, , gShadowVdc
    Get #f, , gVblankIrq
    Get #f, , sndInReset
    Get #f, , sndPC: Get #f, , sndA: Get #f, , sndSA: Get #f, , sndH: Get #f, , sndSP
    Get #f, , sndX: Get #f, , sndY: Get #f, , sndN: Get #f, , sndMD
    Get #f, , sndTS: Get #f, , sndSS: Get #f, , sndFl0: Get #f, , sndDA
    sndDacOut = sndDA And &HFF&
    If (sndDA And &H200&) <> 0 Then sndDacOut = sndDacOut Xor &HFF&
    If (sndDA And &H100&) <> 0 Then sndDacOut = -(sndDacOut + 1)
    Get #f, , sndSkip: Get #f, , sndSkipS
    Get #f, , sndNC: Get #f, , sndNuc: Get #f, , sndNCeqD
    Get #f, , sndToneCondD: Get #f, , sndToneTrig
    Get #f, , sndTC: Get #f, , sndNSSel: Get #f, , sndTimeCondD
    Get #f, , sndIntPendingD: Get #f, , sndIntActive: Get #f, , sndIntLoadPC
    Get #f, , sndPnc1: Get #f, , sndPnc2
    Get #f, , sndPaoReg: Get #f, , sndPboReg
    Get #f, , sndRam
    Get #f, , sndTblPending: Get #f, , sndTblDest: Get #f, , sndTblPtr
    Get #f, , gSndAcc
    Get #f, , gSndHostPending: Get #f, , gSndHostVal: Get #f, , gSndHostCountdown
    Get #f, , gSndDcX1: Get #f, , gSndDcY1
#If SCV_DEBUG Then
    Get #f, , gSndWrites: Get #f, , dummy: Get #f, , gSndPcm: Get #f, , gSndAck: Get #f, , gSndPeak
#Else
    Get #f, , dummy: Get #f, , dummy: Get #f, , dummy: Get #f, , dummy: Get #f, , dummy
#End If
    Get #f, , gCpuTimeline
    Get #f, , gFrameBase
    SndSyncDerived
    Close #f
    gSndRawCount = 0
    StateLoad = True
    Exit Function
Fail:
    gLastError = "State read error " & CStr(Err.Number) & ": " & Err.Description
    On Error Resume Next
    Close #f
    StateLoad = False
End Function
