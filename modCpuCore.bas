Attribute VB_Name = "modCpuCore"
' Ported from eSCV / Libretro-EmuSCV (GPL-3.0-or-later).
Option Explicit

Public Const ALU_ANA   As Long = 0
Public Const ALU_XRA   As Long = 1
Public Const ALU_ORA   As Long = 2
Public Const ALU_ADDNC As Long = 3
Public Const ALU_GTA   As Long = 4
Public Const ALU_SUBNB As Long = 5
Public Const ALU_LTA   As Long = 6
Public Const ALU_ADD   As Long = 7
Public Const ALU_ADC   As Long = 8
Public Const ALU_SUB   As Long = 9
Public Const ALU_NEA   As Long = 10
Public Const ALU_SBB   As Long = 11
Public Const ALU_EQA   As Long = 12
Public Const ALU_ONA   As Long = 13
Public Const ALU_OFFA  As Long = 14

Public rV         As Long
Public rA         As Long
Public rB         As Long
Public rC         As Long
Public rD         As Long
Public rE         As Long
Public rH         As Long
Public rL         As Long
Public rV2        As Long
Public rA2        As Long
Public rB2        As Long
Public rC2        As Long
Public rD2        As Long
Public rE2        As Long
Public rH2        As Long
Public rL2        As Long
Public gPC        As Long
Public gSP        As Long
Public gPrevPC    As Long
Public rPSW       As Long
Public rIRR       As Long
Public rIFF       As Long
Public rSIRQ      As Long
Public rHALT      As Long
Public rMK        As Long
Public rMB        As Long
Public rMC        As Long
Public rTM0       As Long
Public rTM1       As Long
Public rSR        As Long
Public rSAK       As Long
Public rTO        As Long
Public rHLDA      As Long
Public gSIO       As Boolean
Public gSCK       As Boolean
Public gSioCount  As Long
Public gScount    As Long
Public gTcount    As Long
Public gCpuWait   As Boolean
Public gCpuPeriod As Long

'================================================
' Fetch8
'================================================
Public Function Fetch8() As Long
    Dim addr As Long
    addr = gPC And &HFFFF&
    Fetch8 = gCpuMem(addr)
    gPC = (addr + 1) And &HFFFF&
End Function

'================================================
' Fetch16
'================================================
Public Function Fetch16() As Long
    Dim addr As Long
    addr = gPC And &HFFFF&
    Fetch16 = gCpuMem(addr) + gCpuMem((addr + 1) And &HFFFF&) * 256
    gPC = (addr + 2) And &HFFFF&
End Function

'================================================
' FetchWA
'================================================
Public Function FetchWA() As Long
    Dim addr As Long
    addr = gPC And &HFFFF&
    FetchWA = rV * 256 + gCpuMem(addr)
    gPC = (addr + 1) And &HFFFF&
End Function

'================================================
' Push8
'================================================
Public Sub Push8(ByVal v As Long)
    gSP = (gSP - 1) And &HFFFF&
    v = v And &HFF&
    If gSP >= &HFF80& Then
        gIntRam(gSP - &HFF80&) = v
        gCpuMem(gSP) = v
    Else
        MemWrite8 gSP, v
    End If
End Sub

'================================================
' Pop8
'================================================
Public Function Pop8() As Long
    Dim a As Long
    a = gSP And &HFFFF&
    Pop8 = gCpuMem(a)
    gSP = (a + 1) And &HFFFF&
End Function

'================================================
' Push16
'================================================
Public Sub Push16(ByVal v As Long)
    gSP = (gSP - 2) And &HFFFF&
    MemWrite16 gSP, v And &HFFFF&
End Sub

'================================================
' Pop16
'================================================
Public Function Pop16() As Long
    Dim a As Long
    a = gSP And &HFFFF&
    Pop16 = gCpuMem(a) + gCpuMem((a + 1) And &HFFFF&) * 256
    gSP = (a + 2) And &HFFFF&
End Function

'================================================
' RGet
'================================================
Public Function RGet(ByVal idx As Long) As Long
    Select Case idx
    Case 0: RGet = rV
    Case 1: RGet = rA
    Case 2: RGet = rB
    Case 3: RGet = rC
    Case 4: RGet = rD
    Case 5: RGet = rE
    Case 6: RGet = rH
    Case 7: RGet = rL
    End Select
End Function

'================================================
' GetBC
'================================================
Public Function GetBC() As Long
    GetBC = rB * 256 + rC
End Function

'================================================
' GetDE
'================================================
Public Function GetDE() As Long
    GetDE = rD * 256 + rE
End Function

'================================================
' GetHL
'================================================
Public Function GetHL() As Long
    GetHL = rH * 256 + rL
End Function

'================================================
' GetVA
'================================================
Public Function GetVA() As Long
    GetVA = rV * 256 + rA
End Function

'================================================
' SetBC
'================================================
Public Sub SetBC(ByVal w As Long)
    rB = (w \ 256) And &HFF&
    rC = w And &HFF&
End Sub

'================================================
' SetDE
'================================================
Public Sub SetDE(ByVal w As Long)
    rD = (w \ 256) And &HFF&
    rE = w And &HFF&
End Sub

'================================================
' SetHL
'================================================
Public Sub SetHL(ByVal w As Long)
    rH = (w \ 256) And &HFF&
    rL = w And &HFF&
End Sub

'================================================
' SetVA
'================================================
Public Sub SetVA(ByVal w As Long)
    rV = (w \ 256) And &HFF&
    rA = w And &HFF&
End Sub

'================================================
' SetZ
'================================================
Public Sub SetZ(ByVal n As Long)
    If (n And &HFF&) <> 0 Then
        rPSW = rPSW And Not F_Z
    Else
        rPSW = rPSW Or F_Z
    End If
End Sub

'================================================
' ZhcAdd
'================================================
Public Sub ZhcAdd(ByVal res As Long, ByVal src As Long, ByVal cy As Long)
    res = res And &HFF&
    src = src And &HFF&
    cy = cy And 1
    If res <> 0 Then rPSW = rPSW And Not F_Z Else rPSW = rPSW Or F_Z
    If res = src Then
        rPSW = (rPSW And Not F_CY) Or cy
    ElseIf res < src Then
        rPSW = rPSW Or F_CY
    Else
        rPSW = rPSW And Not F_CY
    End If
    If (res And 15) < (src And 15) Then
        rPSW = rPSW Or F_HC
    Else
        rPSW = rPSW And Not F_HC
    End If
End Sub

'================================================
' ZhcSub
'================================================
Public Sub ZhcSub(ByVal res As Long, ByVal src As Long, ByVal cyIn As Long)
    Dim rn As Long
    Dim sn As Long
    res = res And &HFF&
    src = src And &HFF&
    cyIn = cyIn And 1
    rn = res And 15
    sn = src And 15
    If res <> 0 Then rPSW = rPSW And Not F_Z Else rPSW = rPSW Or F_Z
    If res = src Then
        rPSW = (rPSW And Not F_CY) Or cyIn
    ElseIf res > src Then
        rPSW = rPSW Or F_CY
    Else
        rPSW = rPSW And Not F_CY
    End If
    If rn > sn Or (rn = sn And cyIn <> 0) Then
        rPSW = rPSW Or F_HC
    Else
        rPSW = rPSW And Not F_HC
    End If
End Sub

'================================================
' SkipCY
'================================================
Public Sub SkipCY()
    If (rPSW And F_CY) <> 0 Then rPSW = rPSW Or F_SK
End Sub

'================================================
' SkipNC
'================================================
Public Sub SkipNC()
    If (rPSW And F_CY) = 0 Then rPSW = rPSW Or F_SK
End Sub

'================================================
' SkipZ
'================================================
Public Sub SkipZ()
    If (rPSW And F_Z) <> 0 Then rPSW = rPSW Or F_SK
End Sub

'================================================
' SkipNZ
'================================================
Public Sub SkipNZ()
    If (rPSW And F_Z) = 0 Then rPSW = rPSW Or F_SK
End Sub

'================================================
' AluR
'================================================
Public Function AluR(ByVal kind As Long, ByVal acc As Long, ByVal n As Long) As Long
    Dim res As Long
    Dim cy  As Long
    acc = acc And &HFF&
    n = n And &HFF&
    Select Case kind
    Case ALU_ANA
        res = acc And n: SetZ res: AluR = res
    Case ALU_XRA
        res = acc Xor n: SetZ res: AluR = res
    Case ALU_ORA
        res = acc Or n: SetZ res: AluR = res
    Case ALU_ADDNC
        res = (acc + n) And &HFF&: ZhcAdd res, acc, 0
        SkipNC
        AluR = res
    Case ALU_GTA
        res = (acc - n - 1) And &HFF&: ZhcSub res, acc, 1
        SkipNC
        AluR = acc
    Case ALU_SUBNB
        res = (acc - n) And &HFF&: ZhcSub res, acc, 0
        SkipNC
        AluR = res
    Case ALU_LTA
        res = (acc - n) And &HFF&: ZhcSub res, acc, 0
        SkipCY
        AluR = acc
    Case ALU_ADD
        res = (acc + n) And &HFF&: ZhcAdd res, acc, 0: AluR = res
    Case ALU_ADC
        cy = rPSW And F_CY
        res = (acc + n + cy) And &HFF&: ZhcAdd res, acc, cy: AluR = res
    Case ALU_SUB
        res = (acc - n) And &HFF&: ZhcSub res, acc, 0: AluR = res
    Case ALU_NEA
        res = (acc - n) And &HFF&: ZhcSub res, acc, 0
        SkipNZ
        AluR = acc
    Case ALU_SBB
        cy = rPSW And F_CY
        res = (acc - n - cy) And &HFF&: ZhcSub res, acc, cy: AluR = res
    Case ALU_EQA
        res = (acc - n) And &HFF&: ZhcSub res, acc, 0
        SkipZ
        AluR = acc
    Case ALU_ONA
        If (acc And n) <> 0 Then
            rPSW = (rPSW And Not F_Z) Or F_SK
        Else
            rPSW = rPSW Or F_Z
        End If
        AluR = acc
    Case ALU_OFFA
        If (acc And n) <> 0 Then
            rPSW = rPSW And Not F_Z
        Else
            rPSW = rPSW Or F_Z Or F_SK
        End If
        AluR = acc
    Case Else
        AluR = acc
    End Select
End Function

'================================================
' AluA
'================================================
Public Function AluA(ByVal kind As Long, ByVal acc As Long, ByVal n As Long) As Long
    Dim res As Long
    Dim cy  As Long
    acc = acc And &HFF&
    n = n And &HFF&
    Select Case kind
    Case 0
        res = acc And n: SetZ res: AluA = res
    Case 1
        res = acc Xor n: SetZ res: AluA = res
    Case 2
        res = acc Or n: SetZ res: AluA = res
    Case 3
        res = (acc + n) And &HFF&: ZhcAdd res, acc, 0
        SkipNC
        AluA = res
    Case 4
        res = (acc - n - 1) And &HFF&: ZhcSub res, acc, 1
        SkipNC
        AluA = acc
    Case 5
        res = (acc - n) And &HFF&: ZhcSub res, acc, 0
        SkipNC
        AluA = res
    Case 6
        res = (acc - n) And &HFF&: ZhcSub res, acc, 0
        SkipCY
        AluA = acc
    Case 7
        res = (acc + n) And &HFF&: ZhcAdd res, acc, 0: AluA = res
    Case 8
        If (acc And n) <> 0 Then
            rPSW = (rPSW And Not F_Z) Or F_SK
        Else
            rPSW = rPSW Or F_Z
        End If
        AluA = acc
    Case 9
        cy = rPSW And F_CY
        res = (acc + n + cy) And &HFF&: ZhcAdd res, acc, cy: AluA = res
    Case 10
        If (acc And n) <> 0 Then
            rPSW = rPSW And Not F_Z
        Else
            rPSW = rPSW Or F_Z Or F_SK
        End If
        AluA = acc
    Case 11
        res = (acc - n) And &HFF&: ZhcSub res, acc, 0: AluA = res
    Case 12
        res = (acc - n) And &HFF&: ZhcSub res, acc, 0
        SkipNZ
        AluA = acc
    Case 13
        cy = rPSW And F_CY
        res = (acc - n - cy) And &HFF&: ZhcSub res, acc, cy: AluA = res
    Case 14
        res = (acc - n) And &HFF&: ZhcSub res, acc, 0
        SkipZ
        AluA = acc
    Case Else
        AluA = acc
    End Select
End Function

'================================================
' DoRegReg
'================================================
Public Sub DoRegReg(ByVal kind As Long, ByVal dstIdx As Long, ByVal srcVal As Long)
    Select Case dstIdx
    Case 0: rV = AluR(kind, rV, srcVal) And &HFF&
    Case 1: rA = AluR(kind, rA, srcVal) And &HFF&
    Case 2: rB = AluR(kind, rB, srcVal) And &HFF&
    Case 3: rC = AluR(kind, rC, srcVal) And &HFF&
    Case 4: rD = AluR(kind, rD, srcVal) And &HFF&
    Case 5: rE = AluR(kind, rE, srcVal) And &HFF&
    Case 6: rH = AluR(kind, rH, srcVal) And &HFF&
    Case 7: rL = AluR(kind, rL, srcVal) And &HFF&
    End Select
End Sub

'================================================
' DoAWith
'================================================
Public Sub DoAWith(ByVal kind As Long, ByVal srcVal As Long)
    rA = AluA(kind, rA, srcVal)
End Sub

'================================================
' IN8
'================================================
Public Function IN8(ByVal port As Long) As Long
    If port = P_C Then
        IN8 = (IOReadPort(P_C) And &H87&) Or (gCPUPortC And &H78&)
    Else
        IN8 = IOReadPort(port)
    End If
End Function

'================================================
' OUT8
'================================================
Public Sub OUT8(ByVal port As Long, ByVal val As Long)
    val = val And &HFF&
    If port = P_C Then gCPUPortC = val
    IOWritePort port, val
End Sub

'================================================
' UpdatePortC
'================================================
Public Sub UpdatePortC(ByVal iom As Long)
    Dim mc2 As Long
    mc2 = (rMC And &H7F&) Or ((rMC And &H40&) * 2)
    IOWritePort P_C, ((gCPUPortC And mc2) Or ((rSAK Or rTO Or iom Or rHLDA) And (Not mc2))) And &HFF&
End Sub

'================================================
' IOGetTarget
'================================================
Public Function IOGetTarget(ByVal target As Long) As Long
    If target = 3 Then
        IOGetTarget = rMK
    Else
        IOGetTarget = IN8(target)
    End If
End Function

'================================================
' IOSetTarget
'================================================
Public Sub IOSetTarget(ByVal target As Long, ByVal val As Long)
    If target = 3 Then
        rMK = val And &HFF&
    Else
        OUT8 target, val
    End If
End Sub

'================================================
' DoIOImm
'================================================
Public Sub DoIOImm(ByVal kind As Long, ByVal target As Long, ByVal imm As Long)
    Dim oldv As Long
    Dim newv As Long
    oldv = IOGetTarget(target)
    newv = AluA(kind, oldv, imm)
    Select Case kind
    Case 4, 6, 8, 10, 12, 14
        Exit Sub
    End Select
    IOSetTarget target, newv
End Sub

'================================================
' CpuReset
'================================================
Public Sub CpuReset()
    gPC = 0: gSP = 0
    SetVA rV * 256 + rA
    rPSW = 0: rIRR = 0: rIFF = 0: rSIRQ = 0: rHALT = 0
    rV = &HFF: rMB = &HFF: rMC = &HFF: rTM0 = &HFF: rTM1 = &HFF: rSR = &HFF
    rV2 = rV: rA2 = rA: rB2 = rB: rC2 = rC: rD2 = rD: rE2 = rE: rH2 = rH: rL2 = rL
    rMK = &H1F
    gCPUPortC = 0: gCPUPortC = 0
    rTO = 0: rSAK = 0: rHLDA = 0
    gSioCount = 0: gScount = 0: gTcount = 0
    gCpuWait = False: gSIO = False: gSCK = False
    gCpuPeriod = 0: gPrevPC = 0
End Sub

'================================================
' CpuWriteSignal
'================================================
Public Sub CpuWriteSignal(ByVal sig As Long, ByVal data As Long, ByVal mask As Long)
    data = data And mask
    Select Case sig
    Case SIG_UPD7801_INTF0
        If data <> 0 Then rIRR = rIRR Or INTF0 Else rIRR = rIRR And Not INTF0
    Case SIG_UPD7801_INTF1
        If (data And mask) <> 0 Then rIRR = rIRR Or INTF1 Else rIRR = rIRR And Not INTF1
    Case SIG_UPD7801_INTF2
        If (data And mask) <> 0 Then
            If (rMK And &H20&) <> 0 Then rIRR = rIRR Or INTF2
        Else
            If (rMK And &H20&) = 0 Then rIRR = rIRR Or INTF2
        End If
    Case SIG_UPD7801_WAIT
        gCpuWait = ((data And mask) <> 0)
    End Select
End Sub

'================================================
' CpuStep
'================================================
Public Function CpuStep() As Long
    Dim ope   As Long
    Dim idx   As Long
    Dim bitv  As Long
    Dim tmp   As Long
    Dim res   As Long
    Dim dst   As Long
    Dim carry As Long
    Dim oldv  As Long
    Dim lo    As Long
    Dim hi    As Long
    Dim diff  As Long
    Dim cyc   As Long
    Dim pend  As Long
    If (rMC And &H40&) = 0 Then
        If rHLDA = 0 Then
            rHLDA = &H40
            UpdatePortC 0
        End If
    ElseIf rHLDA <> 0 Then
        rHLDA = 0
        UpdatePortC 0
    End If
    If rHLDA <> 0 Or gCpuWait Then
        gCpuPeriod = 1
        GoTo StepDone
    End If
    If (rIFF And 2) <> 0 Then rIFF = rIFF - 1
    gCpuPeriod = 0
    gPrevPC = gPC
    dst = gPC And &HFFFF&
    ope = gCpuMem(dst)
    gPC = (dst + 1) And &HFFFF&
    If (rPSW And F_SK) <> 0 And ope <> &H72& Then
        If ope >= &HC0& Then
            rPSW = rPSW And Not (F_SK Or F_L0 Or F_L1)
            gPC = (gPC + gopLen(ope) - 1) And &HFFFF&
            gCpuPeriod = gCpuPeriod + gopCyc(ope)
            GoTo StepDone
        End If
        Select Case ope
        Case &H48&: rPSW = rPSW And Not (F_SK Or F_L0 Or F_L1): idx = Fetch8(): gPC = (gPC + gop48Len(idx) - 2) And &HFFFF&: gCpuPeriod = gCpuPeriod + gop48Cyc(idx)
        Case &H4C&: rPSW = rPSW And Not (F_SK Or F_L0 Or F_L1): idx = Fetch8(): gPC = (gPC + gop4cLen(idx) - 2) And &HFFFF&: gCpuPeriod = gCpuPeriod + gop4cCyc(idx)
        Case &H4D&: rPSW = rPSW And Not (F_SK Or F_L0 Or F_L1): idx = Fetch8(): gPC = (gPC + gop4dLen(idx) - 2) And &HFFFF&: gCpuPeriod = gCpuPeriod + gop4dCyc(idx)
        Case &H60&: rPSW = rPSW And Not (F_SK Or F_L0 Or F_L1): idx = Fetch8(): gPC = (gPC + gop60Len(idx) - 2) And &HFFFF&: gCpuPeriod = gCpuPeriod + gop60Cyc(idx)
        Case &H64&: rPSW = rPSW And Not (F_SK Or F_L0 Or F_L1): idx = Fetch8(): gPC = (gPC + gop64Len(idx) - 2) And &HFFFF&: gCpuPeriod = gCpuPeriod + gop64Cyc(idx)
        Case &H70&: rPSW = rPSW And Not (F_SK Or F_L0 Or F_L1): idx = Fetch8(): gPC = (gPC + gop70Len(idx) - 2) And &HFFFF&: gCpuPeriod = gCpuPeriod + gop70Cyc(idx)
        Case &H74&: rPSW = rPSW And Not (F_SK Or F_L0 Or F_L1): idx = Fetch8(): gPC = (gPC + gop74Len(idx) - 2) And &HFFFF&: gCpuPeriod = gCpuPeriod + gop74Cyc(idx)
        Case &H34&: rPSW = rPSW And Not (F_SK Or F_L1): gPC = (gPC + gopLen(ope) - 1) And &HFFFF&: gCpuPeriod = gCpuPeriod + gopCyc(ope)
        Case &H69&: rPSW = rPSW And Not (F_SK Or F_L0): gPC = (gPC + gopLen(ope) - 1) And &HFFFF&: gCpuPeriod = gCpuPeriod + gopCyc(ope)
        Case &H6F&: rPSW = rPSW And Not (F_SK Or F_L1): gPC = (gPC + gopLen(ope) - 1) And &HFFFF&: gCpuPeriod = gCpuPeriod + gopCyc(ope)
        Case Else: rPSW = rPSW And Not (F_SK Or F_L0 Or F_L1): gPC = (gPC + gopLen(ope) - 1) And &HFFFF&: gCpuPeriod = gCpuPeriod + gopCyc(ope)
        End Select
        GoTo StepDone
    End If
    gCpuPeriod = gopCyc(ope)
    Select Case ope
    Case &H00&:
    Case &H01&:
        rHALT = 1: gPC = (gPC - 1) And &HFFFF&
    Case &H02&: gSP = (gSP + 1) And &HFFFF&
    Case &H03&: gSP = (gSP - 1) And &HFFFF&
    Case &H04&: gSP = Fetch16()
    Case &H05&:
        dst = FetchWA(): tmp = Fetch8(): res = AluR(ALU_ANA, MemRead8(dst), tmp): MemWrite8 dst, res
    Case &H06&:
    Case &H07&:
        rA = AluR(ALU_ANA, rA, Fetch8())
    Case &H08&: gPC = Pop16()
    Case &H09&: gScount = 4: gSioCount = 0
    Case &H0A&: rA = rB
    Case &H0B&: rA = rC
    Case &H0C&: rA = rD
    Case &H0D&: rA = rE
    Case &H0E&: rA = rH
    Case &H0F&: rA = rL
    Case &H10&:
        tmp = rV: rV = rV2: rV2 = tmp
        tmp = rA: rA = rA2: rA2 = tmp
    Case &H11&:
        tmp = rB: rB = rB2: rB2 = tmp: tmp = rC: rC = rC2: rC2 = tmp
        tmp = rD: rD = rD2: rD2 = tmp: tmp = rE: rE = rE2: rE2 = tmp
        tmp = rH: rH = rH2: rH2 = tmp: tmp = rL: rL = rL2: rL2 = tmp
    Case &H12&:
        rC = rC + 1: If rC > 255 Then rC = 0: rB = (rB + 1) And &HFF&
    Case &H13&:
        If rC = 0 Then rC = 255: rB = (rB - 1) And &HFF& Else rC = rC - 1
    Case &H14&:
        SetBC Fetch16()
    Case &H15&:
        dst = FetchWA(): tmp = Fetch8(): res = AluR(ALU_ORA, MemRead8(dst), tmp): MemWrite8 dst, res
    Case &H16&:
        rA = AluR(ALU_XRA, rA, Fetch8())
    Case &H17&:
        rA = AluR(ALU_ORA, rA, Fetch8())
    Case &H18&:
        gPC = Pop16(): rPSW = rPSW Or F_SK
    Case &H19&:
        If rTO = 0 Then rTO = &H10: UpdatePortC 0
        gTcount = (((rTM0 Or (rTM1 * 256)) And &HFFF&) + 1) * 16
    Case &H1A&: rB = rA
    Case &H1B&: rC = rA
    Case &H1C&: rD = rA
    Case &H1D&: rE = rA
    Case &H1E&: rH = rA
    Case &H1F&: rL = rA
    Case &H20&:
        dst = FetchWA(): oldv = MemRead8(dst): carry = rPSW And F_CY
        res = AluR(ALU_ADD, oldv, 1): MemWrite8 dst, res
        SkipCY
        rPSW = (rPSW And Not F_CY) Or carry
    Case &H21&:
        SetBC MemRead16((gPC + rA + 1) And &HFFFF&)
    Case &H22&:
        rE = rE + 1: If rE > 255 Then rE = 0: rD = (rD + 1) And &HFF&
    Case &H23&:
        If rE = 0 Then rE = 255: rD = (rD - 1) And &HFF& Else rE = rE - 1
    Case &H24&: SetDE Fetch16()
    Case &H25&:
        dst = FetchWA(): oldv = MemRead8(dst): tmp = Fetch8(): AluR ALU_GTA, oldv, tmp
    Case &H26&:
        rA = AluR(ALU_ADDNC, rA, Fetch8())
    Case &H27&:
        AluR ALU_GTA, rA, Fetch8()
    Case &H28&: rA = MemRead8(FetchWA())
    Case &H29&: rA = MemRead8(GetBC())
    Case &H2A&: rA = MemRead8(GetDE())
    Case &H2B&:
        rA = gCpuMem(rH * 256 + rL)
    Case &H2C&: rA = MemRead8(GetDE()): AddDE 1
    Case &H2D&: rA = MemRead8(GetHL()): AddHL 1
    Case &H2E&: rA = MemRead8(GetDE()): AddDE -1
    Case &H2F&: rA = MemRead8(GetHL()): AddHL -1
    Case &H30&
        dst = FetchWA()
        oldv = MemRead8(dst)
        carry = rPSW And F_CY
        res = AluR(ALU_SUB, oldv, 1)
        MemWrite8 dst, res
        SkipCY
        rPSW = (rPSW And Not F_CY) Or carry
    Case &H31&:
        dst = rD * 256 + rE
        oldv = rH * 256 + rL
        MemWrite8 dst, gCpuMem(oldv)
        dst = (dst + 1) And &HFFFF&
        rD = dst \ 256: rE = dst And &HFF&
        oldv = (oldv + 1) And &HFFFF&
        rH = oldv \ 256: rL = oldv And &HFF&
        tmp = rC: rC = (rC - 1) And &HFF&
        If tmp <> 0 Then rPSW = rPSW And Not F_CY: gPC = (gPC - 1) And &HFFFF& Else rPSW = rPSW Or F_CY
    Case &H32&: AddHL 1
    Case &H33&: AddHL -1
    Case &H34&:
        If (rPSW And F_L0) <> 0 Then
            gPC = (gPC + 2) And &HFFFF&
        Else
            SetHL Fetch16()
        End If
        rPSW = (rPSW And Not F_L1) Or F_L0: GoTo StepDone
    Case &H35&:
        dst = FetchWA(): oldv = MemRead8(dst): tmp = Fetch8(): AluR ALU_LTA, oldv, tmp
    Case &H36&: rA = AluR(ALU_SUBNB, rA, Fetch8())
    Case &H37&: AluR ALU_LTA, rA, Fetch8()
    Case &H38&: MemWrite8 FetchWA(), rA
    Case &H39&: MemWrite8 GetBC(), rA
    Case &H3A&: MemWrite8 GetDE(), rA
    Case &H3B&: MemWrite8 GetHL(), rA
    Case &H3C&: MemWrite8 GetDE(), rA: AddDE 1
    Case &H3D&: MemWrite8 GetHL(), rA: AddHL 1
    Case &H3E&: MemWrite8 GetDE(), rA: AddDE -1
    Case &H3F&: MemWrite8 GetHL(), rA: AddHL -1
    Case &H40&:
    Case &H41&:
        oldv = rA + 1
        If oldv > 255 Then
            rA = 0
            rPSW = rPSW Or F_Z Or F_HC Or F_SK
        Else
            rA = oldv
            rPSW = rPSW And Not F_Z
            If (oldv And 15) = 0 Then rPSW = rPSW Or F_HC Else rPSW = rPSW And Not F_HC
        End If
    Case &H42&:
        carry = rPSW And F_CY: rB = AluR(ALU_ADD, rB, 1)
        SkipCY
        rPSW = (rPSW And Not F_CY) Or carry
    Case &H43&:
        carry = rPSW And F_CY: rC = AluR(ALU_ADD, rC, 1)
        SkipCY
        rPSW = (rPSW And Not F_CY) Or carry
    Case &H44&:
        dst = Fetch16(): Push16 gPC: gPC = dst
    Case &H45&:
        dst = FetchWA(): tmp = Fetch8(): AluR ALU_ONA, MemRead8(dst), tmp
    Case &H46&: rA = AluR(ALU_ADD, rA, Fetch8())
    Case &H47&: AluR ALU_ONA, rA, Fetch8()
    Case &H48&:
        dst = gPC And &HFFFF&
        idx = gCpuMem(dst)
        gPC = (dst + 1) And &HFFFF&
        gCpuPeriod = gCpuPeriod + gop48Cyc(idx)
        Select Case idx
        Case &H03&
            If (rIRR And INTF2) <> 0 Then rPSW = rPSW Or F_SK
            rIRR = rIRR And Not INTF2
        Case &H0A&
            If (rPSW And F_CY) <> 0 Then rPSW = rPSW Or F_SK
        Case &H0C&
            If (rPSW And F_Z) <> 0 Then rPSW = rPSW Or F_SK
        Case &H0E&
            Push16 rV * 256 + rA
        Case &H0F&
            oldv = Pop16()
            rV = (oldv \ 256) And &HFF&
            rA = oldv And &HFF&
        Case &H1E&
            Push16 rB * 256 + rC
        Case &H1F&
            oldv = Pop16()
            rB = (oldv \ 256) And &HFF&
            rC = oldv And &HFF&
        Case &H20&
            rIFF = 2
        Case &H30&
            oldv = rPSW And F_CY
            rPSW = (rPSW And Not F_CY) Or ((rA \ 128) And 1)
            rA = ((rA * 2) And &HFF&) Or oldv
        Case &H31&
            oldv = (rPSW And F_CY) * 128
            rPSW = (rPSW And Not F_CY) Or (rA And 1)
            rA = (rA \ 2) Or oldv
        Case &H32&
            oldv = rPSW And F_CY
            rPSW = (rPSW And Not F_CY) Or ((rC \ 128) And 1)
            rC = ((rC * 2) And &HFF&) Or oldv
        Case &H33&
            oldv = (rPSW And F_CY) * 128
            rPSW = (rPSW And Not F_CY) Or (rC And 1)
            rC = (rC \ 2) Or oldv
        Case &H34&
            rPSW = (rPSW And Not F_CY) Or ((rA \ 128) And 1)
            rA = (rA * 2) And &HFF&
        Case &H35&
            rPSW = (rPSW And Not F_CY) Or (rA And 1)
            rA = rA \ 2
        Case &H36&
            rPSW = (rPSW And Not F_CY) Or ((rC \ 128) And 1)
            rC = (rC * 2) And &HFF&
        Case &H37&
            rPSW = (rPSW And Not F_CY) Or (rC And 1)
            rC = rC \ 2
        Case &H3E&
            Push16 rH * 256 + rL
        Case &H3F&
            oldv = Pop16()
            rH = (oldv \ 256) And &HFF&
            rL = oldv And &HFF&
        Case Else
            Op48Op idx
        End Select
    Case &H49&: MemWrite8 GetBC(), Fetch8()
    Case &H4A&: MemWrite8 GetDE(), Fetch8()
    Case &H4B&: MemWrite8 GetHL(), Fetch8()
    Case &H4C&: Op4C
    Case &H4D&: Op4D
    Case &H4E&, &H4F&:
        tmp = Fetch8()
        If (ope And 1) <> 0 Then
            gPC = (gPC - (256 - tmp)) And &HFFFF&
        Else
            gPC = (gPC + tmp) And &HFFFF&
        End If
    Case &H50&:
    Case &H51&:
        carry = rPSW And F_CY: rA = AluR(ALU_SUB, rA, 1)
        SkipCY
        rPSW = (rPSW And Not F_CY) Or carry
    Case &H52&:
        carry = rPSW And F_CY: rB = AluR(ALU_SUB, rB, 1)
        SkipCY
        rPSW = (rPSW And Not F_CY) Or carry
    Case &H53&:
        carry = rPSW And F_CY: rC = AluR(ALU_SUB, rC, 1)
        SkipCY
        rPSW = (rPSW And Not F_CY) Or carry
    Case &H54&: gPC = Fetch16()
    Case &H55&:
        dst = FetchWA(): tmp = Fetch8(): AluR ALU_OFFA, MemRead8(dst), tmp
    Case &H56&: rA = AluR(ALU_ADC, rA, Fetch8())
    Case &H57&: AluR ALU_OFFA, rA, Fetch8()
    Case &H58& To &H5F&:
        bitv = ope - &H58&
        dst = FetchWA()
        If (MemRead8(dst) And (2 ^ bitv)) <> 0 Then rPSW = rPSW Or F_SK
    Case &H60&: Op60
    Case &H61&:
        lo = rA And &HF: hi = rA \ 16: diff = 0
        If lo <= 9 And (rPSW And F_HC) = 0 Then
            If hi >= 10 Or (rPSW And F_CY) <> 0 Then diff = &H60 Else diff = 0
        ElseIf lo >= 10 And (rPSW And F_HC) = 0 Then
            If hi >= 9 Or (rPSW And F_CY) <> 0 Then diff = &H66 Else diff = &H06
        ElseIf lo <= 2 And (rPSW And F_HC) <> 0 Then
            If hi >= 10 Or (rPSW And F_CY) <> 0 Then diff = &H66 Else diff = &H06
        End If
        rA = (rA + diff) And &HFF&
        SetZ rA
        If (rPSW And F_CY) = 0 Then
            If lo <= 9 Then
                If hi >= 10 Then rPSW = rPSW Or F_CY
            ElseIf hi >= 9 Then
                rPSW = rPSW Or F_CY
            End If
        End If
        If lo >= 10 Then rPSW = rPSW Or F_HC Else rPSW = rPSW And Not F_HC
    Case &H62&:
        gPC = Pop16(): rPSW = Pop8(): rSIRQ = 0: GoTo StepDone
    Case &H63&:
        Push16 gPC: gPC = GetBC()
    Case &H64&:
        dst = gPC And &HFFFF&
        idx = gCpuMem(dst)
        gPC = (dst + 1) And &HFFFF&
        gCpuPeriod = gCpuPeriod + gop64Cyc(idx)
        Op64Op idx
    Case &H65&:
        dst = FetchWA(): oldv = MemRead8(dst): tmp = Fetch8(): AluR ALU_NEA, oldv, tmp
    Case &H66&: rA = AluR(ALU_SUB, rA, Fetch8())
    Case &H67&: AluR ALU_NEA, rA, Fetch8()
    Case &H68&: rV = Fetch8()
    Case &H69&:
        If (rPSW And F_L1) <> 0 Then
            gPC = (gPC + 1) And &HFFFF&
        Else
            rA = Fetch8()
        End If
        rPSW = (rPSW And Not F_L0) Or F_L1: GoTo StepDone
    Case &H6A&: rB = Fetch8()
    Case &H6B&: rC = Fetch8()
    Case &H6C&: rD = Fetch8()
    Case &H6D&: rE = Fetch8()
    Case &H6E&: rH = Fetch8()
    Case &H6F&:
        If (rPSW And F_L0) <> 0 Then
            gPC = (gPC + 1) And &HFFFF&
        Else
            rL = Fetch8()
        End If
        rPSW = (rPSW And Not F_L1) Or F_L0: GoTo StepDone
    Case &H70&:
        dst = gPC And &HFFFF&
        idx = gCpuMem(dst)
        gPC = (dst + 1) And &HFFFF&
        gCpuPeriod = gCpuPeriod + gop70Cyc(idx)
        If idx = &H3F& Then
            lo = gPC And &HFFFF&
            dst = gCpuMem(lo) + gCpuMem((lo + 1) And &HFFFF&) * 256
            gPC = (lo + 2) And &HFFFF&
            rL = gCpuMem(dst)
            rH = gCpuMem((dst + 1) And &HFFFF&)
        ElseIf idx >= &H68& And idx <= &H6F& Then
            lo = gPC And &HFFFF&
            dst = gCpuMem(lo) + gCpuMem((lo + 1) And &HFFFF&) * 256
            gPC = (lo + 2) And &HFFFF&
            tmp = gCpuMem(dst) And &HFF&
            Select Case idx And 7
            Case 0: rV = tmp
            Case 1: rA = tmp
            Case 2: rB = tmp
            Case 3: rC = tmp
            Case 4: rD = tmp
            Case 5: rE = tmp
            Case 6: rH = tmp
            Case 7: rL = tmp
            End Select
        ElseIf idx >= &H81& Then
            Op70Op idx
        ElseIf (idx >= &H0E& And idx <= &H3F&) Or (idx >= &H78& And idx <= &H7F&) Then
            Op70Op idx
        End If
    Case &H71&:
        dst = FetchWA(): MemWrite8 dst, Fetch8()
    Case &H72&:
        Push8 rPSW: Push16 gPC: rPSW = rPSW And Not F_SK: rSIRQ = 1: gPC = &H60&
    Case &H73&: gPC = rB * 256 + rC
    Case &H74&:
        dst = gPC And &HFFFF&
        idx = gCpuMem(dst)
        gPC = (dst + 1) And &HFFFF&
        gCpuPeriod = gCpuPeriod + gop74Cyc(idx)
        If idx >= &H88& And idx <= &HF8& And (idx And 7) = 0 Then
            lo = (idx \ 8) - &H11&
            If lo >= 0 And lo <= 14 Then
                dst = gPC And &HFFFF&
                tmp = gCpuMem(dst)
                gPC = (dst + 1) And &HFFFF&
                DoAWith lo, gCpuMem(rV * 256 + tmp)
            End If
        End If
    Case &H75&:
        dst = FetchWA(): oldv = MemRead8(dst): tmp = Fetch8(): AluR ALU_EQA, oldv, tmp
    Case &H76&: rA = AluR(ALU_SBB, rA, Fetch8())
    Case &H77&:
        dst = gPC And &HFFFF&
        oldv = gCpuMem(dst)
        gPC = (dst + 1) And &HFFFF&
        res = (rA - oldv) And &HFF&
        If res = 0 Then
            rPSW = rPSW Or F_Z Or F_SK
        Else
            rPSW = rPSW And Not F_Z
        End If
        If oldv > rA Then rPSW = rPSW Or F_CY Else rPSW = rPSW And Not F_CY
        If (res And 15) > (rA And 15) Then rPSW = rPSW Or F_HC Else rPSW = rPSW And Not F_HC
    Case &H78& To &H7F&:
        dst = &H800& + ((ope And 7) * 256) + Fetch8()
        Push16 gPC: gPC = dst
    Case &H80& To &HBF&:
        dst = MemRead16(&H80& + ((ope And &H3F&) * 2))
        Push16 gPC: gPC = dst
    Case &HC0& To &HDF&:
        gPC = (gPC + (ope And &H1F&)) And &HFFFF&
    Case &HE0& To &HFF&:
        gPC = (gPC - (&H20& - (ope And &H1F&))) And &HFFFF&
    End Select
    rPSW = rPSW And Not (F_L0 Or F_L1)
StepDone:
    cyc = gCpuPeriod
    If gScount > 0 Then
        gScount = gScount - cyc
        Do While gScount <= 0
            If ((rMC And 4) <> 0 Or (IN8(P_C) And 4) = 0) And (rMC And &H80&) = 0 Then
                rSR = (rSR * 2) And &HFF&
                If gSIO Then rSR = rSR Or 1
                gSioCount = gSioCount + 1
                If gSioCount = 8 Then
                    rIRR = rIRR Or INTFS
                    If rSAK <> 0 Then rSAK = 0: UpdatePortC 0
                    gScount = 0: gSioCount = 0
                    Exit Do
                End If
            End If
            gScount = gScount + 4
        Loop
    End If
    tmp = gTcount
    If tmp > 0 Then
        tmp = tmp - cyc
        If tmp <= 0 Then
            tmp = tmp + (((rTM0 Or (rTM1 * 256)) And &HFFF&) + 1) * 16
            rIRR = rIRR Or INTFT
            If rTO <> 0 Then rTO = 0: UpdatePortC 0
        End If
        gTcount = tmp
    End If
    If rIFF = 1 And rSIRQ = 0 Then
        pend = rIRR And (Not rMK)
        If pend <> 0 Then
            If (pend And INTF0) <> 0 Then
                bitv = INTF0: dst = &H4&
            ElseIf (pend And INTFT) <> 0 Then
                bitv = INTFT: dst = &H8&
            ElseIf (pend And INTF1) <> 0 Then
                bitv = INTF1: dst = &H10&
            ElseIf (pend And INTF2) <> 0 Then
                bitv = INTF2: dst = &H20&
            ElseIf (pend And INTFS) <> 0 Then
                bitv = INTFS: dst = &H40&
            Else
                bitv = 0
            End If
            If bitv <> 0 Then
                If rHALT <> 0 Then
                    rHALT = 0
                    gPC = (gPC + 1) And &HFFFF&
                End If
                Push8 rPSW
                Push16 gPC
                gPC = dst
                rPSW = rPSW And Not (F_SK Or F_L0 Or F_L1)
                rIFF = 0
                rIRR = rIRR And Not bitv
            End If
        End If
    End If
#If SCV_DEBUG Then
    If gPcTraceOn And gPcTraceIdx <= gPcTraceLimit Then
        gPcTracePC(gPcTraceIdx) = gPrevPC
        gPcTraceCyc(gPcTraceIdx) = cyc
        gPcTraceIdx = gPcTraceIdx + 1
    End If
#End If
    CpuStep = cyc
End Function

'================================================
' AddDE
'================================================
Public Sub AddDE(ByVal delta As Long)
    SetDE (GetDE() + delta) And &HFFFF&
End Sub

'================================================
' AddHL
'================================================
Public Sub AddHL(ByVal delta As Long)
    SetHL (GetHL() + delta) And &HFFFF&
End Sub
