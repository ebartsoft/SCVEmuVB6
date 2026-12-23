Attribute VB_Name = "modCpuOps"
' Ported from eSCV / Libretro-EmuSCV (GPL-3.0-or-later).
Option Explicit

'================================================
' Op48Op
'================================================
Public Sub Op48Op(ByVal ope As Long)
    Dim tmp   As Long
    Dim newhl As Long
    Select Case ope
    Case &H00&:
        If (rIRR And INTF0) <> 0 Then rPSW = rPSW Or F_SK
        rIRR = rIRR And Not INTF0
    Case &H01&:
        If (rIRR And INTFT) <> 0 Then rPSW = rPSW Or F_SK
        rIRR = rIRR And Not INTFT
    Case &H02&:
        If (rIRR And INTF1) <> 0 Then rPSW = rPSW Or F_SK
        rIRR = rIRR And Not INTF1
    Case &H03&:
        If (rIRR And INTF2) <> 0 Then rPSW = rPSW Or F_SK
        rIRR = rIRR And Not INTF2
    Case &H04&:
        If (rIRR And INTFS) <> 0 Then rPSW = rPSW Or F_SK
        rIRR = rIRR And Not INTFS
    Case &H0A&: SkipCY
    Case &H0C&: SkipZ
    Case &H0E&: Push16 GetVA()
    Case &H0F&: SetVA Pop16()
    Case &H10&:
        If (rIRR And INTF0) = 0 Then rPSW = rPSW Or F_SK
        rIRR = rIRR And Not INTF0
    Case &H11&:
        If (rIRR And INTFT) = 0 Then rPSW = rPSW Or F_SK
        rIRR = rIRR And Not INTFT
    Case &H12&:
        If (rIRR And INTF1) = 0 Then rPSW = rPSW Or F_SK
        rIRR = rIRR And Not INTF1
    Case &H13&:
        If (rIRR And INTF2) = 0 Then rPSW = rPSW Or F_SK
        rIRR = rIRR And Not INTF2
    Case &H14&:
        If (rIRR And INTFS) = 0 Then rPSW = rPSW Or F_SK
        rIRR = rIRR And Not INTFS
    Case &H1A&: SkipNC
    Case &H1C&: SkipNZ
    Case &H1E&: Push16 GetBC()
    Case &H1F&: SetBC Pop16()
    Case &H20&: rIFF = 2
    Case &H24&: rIFF = 0
    Case &H2A&: rPSW = rPSW And Not F_CY
    Case &H2B&: rPSW = rPSW Or F_CY
    Case &H2C&, &H2D&, &H3C&:
    Case &H2E&: Push16 GetDE()
    Case &H2F&: SetDE Pop16()
    Case &H30&:
        tmp = rPSW And F_CY
        rPSW = (rPSW And Not F_CY) Or ((rA \ 128) And 1)
        rA = ((rA * 2) And &HFF&) Or tmp
    Case &H31&:
        tmp = (rPSW And F_CY) * 128
        rPSW = (rPSW And Not F_CY) Or (rA And 1)
        rA = (rA \ 2) Or tmp
    Case &H32&:
        tmp = rPSW And F_CY
        rPSW = (rPSW And Not F_CY) Or ((rC \ 128) And 1)
        rC = ((rC * 2) And &HFF&) Or tmp
    Case &H33&:
        tmp = (rPSW And F_CY) * 128
        rPSW = (rPSW And Not F_CY) Or (rC And 1)
        rC = (rC \ 2) Or tmp
    Case &H34&:
        rPSW = (rPSW And Not F_CY) Or ((rA \ 128) And 1)
        rA = (rA * 2) And &HFF&
    Case &H35&:
        rPSW = (rPSW And Not F_CY) Or (rA And 1)
        rA = rA \ 2
    Case &H36&:
        rPSW = (rPSW And Not F_CY) Or ((rC \ 128) And 1)
        rC = (rC * 2) And &HFF&
    Case &H37&:
        rPSW = (rPSW And Not F_CY) Or (rC And 1)
        rC = rC \ 2
    Case &H38&:
        tmp = MemRead8(GetHL())
        newhl = ((tmp * 16) And &HFF&) Or (rA And &HF)
        rA = (rA And &HF0&) Or ((tmp \ 16) And &HF)
        MemWrite8 GetHL(), newhl
    Case &H39&:
        tmp = MemRead8(GetHL())
        newhl = ((rA * 16) And &HFF&) Or ((tmp \ 16) And &HF)
        rA = (rA And &HF0&) Or (tmp And &HF)
        MemWrite8 GetHL(), newhl
    Case &H3E&: Push16 GetHL()
    Case &H3F&: SetHL Pop16()
    End Select
End Sub

'================================================
' Op4C
'================================================
Public Sub Op4C()
    Dim ope As Long
    ope = Fetch8()
    gCpuPeriod = gCpuPeriod + gop4cCyc(ope)
    Select Case ope
    Case &HC0&: rA = IN8(P_A)
    Case &HC1&: rA = IN8(P_B)
    Case &HC2&: rA = IN8(P_C)
    Case &HC3&: rA = rMK
    Case &HC4&: rA = rMB
    Case &HC5&: rA = rMC
    Case &HC6&: rA = rTM0
    Case &HC7&: rA = rTM1
    Case &HC8&:
        If rSAK = 0 Then rSAK = 8: UpdatePortC 0
        rA = rSR
    Case Else
        If ope < &HC0& Then
            UpdatePortC &H20&
            rA = MemRead8(rB * 256 + ope)
            UpdatePortC 0
        End If
    End Select
End Sub

'================================================
' Op4D
'================================================
Public Sub Op4D()
    Dim ope As Long
    ope = Fetch8()
    gCpuPeriod = gCpuPeriod + gop4dCyc(ope)
    Select Case ope
    Case &HC0&: OUT8 P_A, rA
    Case &HC1&: OUT8 P_B, rA
    Case &HC2&: OUT8 P_C, rA
    Case &HC3&: rMK = rA
    Case &HC4&: rMB = rA
    Case &HC5&:
        If rMC <> rA Then
            rMC = rA
            UpdatePortC 0
        Else
            rMC = rA
        End If
    Case &HC6&: rTM0 = rA
    Case &HC7&: rTM1 = rA
    Case &HC8&:
        If rSAK = 0 Then rSAK = 8: UpdatePortC 0
        rSR = rA
    Case Else
        If ope < &HC0& Then
            UpdatePortC &H20&
            MemWrite8 (rB * 256 + ope), rA
            UpdatePortC 0
        End If
    End Select
End Sub

'================================================
' RowKind
'================================================
Private Function RowKind(ByVal grp As Long) As Long
    Select Case grp
    Case 1: RowKind = ALU_ANA
    Case 2: RowKind = ALU_XRA
    Case 3: RowKind = ALU_ORA
    Case 4: RowKind = ALU_ADDNC
    Case 5: RowKind = ALU_GTA
    Case 6: RowKind = ALU_SUBNB
    Case 7: RowKind = ALU_LTA
    Case 8: RowKind = ALU_ADD
    Case 10: RowKind = ALU_ADC
    Case 12: RowKind = ALU_SUB
    Case 13: RowKind = ALU_NEA
    Case 14: RowKind = ALU_SBB
    Case 15: RowKind = ALU_EQA
    Case Else: RowKind = -1
    End Select
End Function

'================================================
' Op60
'================================================
Public Sub Op60()
    Dim ope  As Long
    Dim kind As Long
    Dim idx  As Long
    ope = Fetch8()
    gCpuPeriod = gCpuPeriod + gop60Cyc(ope)
    If ope < &H80& Then
        idx = ope And 7
        kind = RowKind(ope \ 8)
        If kind >= 0 Then DoRegReg kind, idx, rA
    ElseIf ope >= &H88& Then
        kind = (ope \ 8) - &H11&
        If kind >= 0 And kind <= 14 Then DoAWith kind, RGet(ope And 7)
    End If
End Sub

'================================================
' Op64Op
'================================================
Public Sub Op64Op(ByVal ope As Long)
    Dim kind   As Long
    Dim target As Long
    Dim imm    As Long
    If ope < &H80& Then
        If ope >= &H08& Then
            kind = RowKind(ope \ 8)
            If ope >= &H48& And ope <= &H4F& Then kind = ALU_ONA
            If ope >= &H58& And ope <= &H5F& Then kind = ALU_OFFA
            If kind >= 0 Then
                imm = Fetch8()
                DoRegReg kind, (ope And 7), imm
            End If
        End If
    ElseIf ope >= &H88& Then
        target = ope And 3
        If (ope And 4) = 0 Then
            kind = (ope \ 8) - &H11&
            If kind >= 0 And kind <= 14 Then
                imm = Fetch8()
                DoIOImm kind, target, imm
            End If
        End If
    End If
End Sub

'================================================
' Op70Op
'================================================
Public Sub Op70Op(ByVal ope As Long)
    Dim idx   As Long
    Dim hi    As Long
    Dim kind  As Long
    Dim dst   As Long
    Dim v     As Long
    Dim hasOp As Long
    If ope >= &H68& And ope <= &H6F& Then
        dst = Fetch8()
        dst = dst + Fetch8() * 256
        If dst >= &HFF80& Then
            v = gIntRam(dst - &HFF80&)
        Else
            v = MemRead8(dst)
        End If
        v = v And &HFF&
        Select Case ope And 7
        Case 0: rV = v
        Case 1: rA = v
        Case 2: rB = v
        Case 3: rC = v
        Case 4: rD = v
        Case 5: rE = v
        Case 6: rH = v
        Case 7: rL = v
        End Select
        Exit Sub
    ElseIf ope = &H3F& Then
        dst = Fetch8()
        dst = dst + Fetch8() * 256
        If dst >= &HFF80& And dst <= &HFFFE& Then
            rL = gIntRam(dst - &HFF80&)
            rH = gIntRam(dst + 1 - &HFF80&)
        Else
            SetHL MemRead16(dst)
        End If
        Exit Sub
    ElseIf ope >= &H78& And ope <= &H7F& Then
        dst = Fetch8()
        dst = dst + Fetch8() * 256
        Select Case ope And 7
        Case 0: v = rV
        Case 1: v = rA
        Case 2: v = rB
        Case 3: v = rC
        Case 4: v = rD
        Case 5: v = rE
        Case 6: v = rH
        Case 7: v = rL
        End Select
        If dst >= &HFF80& Then
            v = v And &HFF&
            gIntRam(dst - &HFF80&) = v
            gCpuMem(dst) = v
        Else
            MemWrite8 dst, v
        End If
        Exit Sub
    ElseIf ope < &H81& Then
        Select Case ope
        Case &H0E&: dst = Fetch16(): MemWrite16 dst, gSP
        Case &H0F&: dst = Fetch16(): gSP = MemRead16(dst)
        Case &H1E&: dst = Fetch16(): MemWrite16 dst, GetBC()
        Case &H1F&: dst = Fetch16(): SetBC MemRead16(dst)
        Case &H2E&: dst = Fetch16(): MemWrite16 dst, GetDE()
        Case &H2F&: dst = Fetch16(): SetDE MemRead16(dst)
        Case &H3E&: dst = Fetch16(): MemWrite16 dst, GetHL()
        End Select
        Exit Sub
    End If
    idx = ope And 7
    hi = ope \ 16
    If idx >= 1 Then
        Select Case hi
        Case 8: kind = 0: hasOp = 1
        Case 9: kind = 1: hasOp = 1
        Case 10
            hasOp = 1
            If (ope And 8) = 0 Then kind = 3 Else kind = 4
        Case 11
            hasOp = 1
            If (ope And 8) = 0 Then kind = 5 Else kind = 6
        Case 12
            hasOp = 1
            If (ope And 8) = 0 Then kind = 7 Else kind = 8
        Case 13
            hasOp = 1
            If (ope And 8) = 0 Then kind = 9 Else kind = 10
        Case 14
            hasOp = 1
            If (ope And 8) = 0 Then kind = 11 Else kind = 12
        Case 15
            hasOp = 1
            If (ope And 8) = 0 Then kind = 13 Else kind = 14
        Case Else: hasOp = 0
        End Select
        If hasOp <> 0 Then
            Select Case idx
            Case 1: v = rB * 256 + rC
            Case 2: v = rD * 256 + rE
            Case 3: v = rH * 256 + rL
            Case 4: v = rD * 256 + rE: AddDE 1
            Case 5: v = rH * 256 + rL: AddHL 1
            Case 6: v = rD * 256 + rE: AddDE -1
            Case 7: v = rH * 256 + rL: AddHL -1
            End Select
            DoAWith kind, MemRead8(v)
        End If
    End If
End Sub
