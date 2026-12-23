Attribute VB_Name = "modVideo"
' Ported from eSCV (GPL-2.0-or-later) / Libretro-EmuSCV (GPL-3.0-or-later).
Option Explicit

Private Const COLPAIR_X  As String = "0 0 8 9 2 3 10 11 4 5 11 12 6 4 14 0"
Private Const COLPAIR_Y  As String = "0 0 11 0 8 9 12 0 2 3 6 0 0 11 0 0"
Private Const COLPAIR_XY As String = "0 15 12 0 10 0 8 0 6 7 5 4 2 3 0 1"

Private gPairX(0 To 15)  As Long
Private gPairY(0 To 15)  As Long
Private gPairXY(0 To 15) As Long

'================================================
' VdpResetState
'================================================
Public Sub VdpResetState()
    Dim i As Long
    gVdc0 = 0: gVdc1 = 0: gVdc2 = 0: gVdc3 = 0
    For i = 0 To BUF_DIM * BUF_DIM - 1
        gTextBuf(i) = 0
    Next i
End Sub

'================================================
' VdpInitFont
'================================================
Public Sub VdpInitFont()
    Dim i     As Long
    Dim k     As Long
    Dim s     As Variant
    Dim t     As Variant
    Dim rows  As Variant
    Dim fBase As Long
    gPalette(0) = &H88&: gPalette(1) = &H80808: gPalette(2) = &HE0&: gPalette(3) = &HD000F8
    gPalette(4) = &HF000&: gPalette(5) = &H80E878: gPalette(6) = &HE0D8&: gPalette(7) = &HD800&
    gPalette(8) = &HE80000: gPalette(9) = &HF0A020: gPalette(10) = &HF040E8: gPalette(11) = &HF8B8C8
    gPalette(12) = &HE8E800: gPalette(13) = &HD0B810: gPalette(14) = &HA8A8A8: gPalette(15) = &HE8E8E8
    s = Split(COLPAIR_X, " "): For i = 0 To 15: gPairX(i) = CLng(s(i)): Next i
    s = Split(COLPAIR_Y, " "): For i = 0 To 15: gPairY(i) = CLng(s(i)): Next i
    s = Split(COLPAIR_XY, " "): For i = 0 To 15: gPairXY(i) = CLng(s(i)): Next i
    fBase = 0
    rows = Array("00 00 00 00 00 00 00 00", "00 00 04 74 88 88 74 00", "30 48 70 48 70 40 40 40", "00 00 44 A8 10 10 10 10", "00 00 F8 50 50 54 88 00", "FC 84 40 20 40 84 FC 00", "30 48 84 84 84 48 CC 00", "20 70 F8 F8 F8 20 70 00", "50 F8 F8 F8 F8 70 20 00", "20 20 70 F8 70 20 20 00", "20 70 A8 F8 A8 20 70 00", "30 48 B4 A4 A4 B4 48 30", "80 80 80 90 48 3C 08 10", "04 04 04 24 48 F0 40 20", "20 00 00 F8 00 00 20 00", "00 80 40 20 10 08 04 00")
    For i = 0 To 15
        t = Split(rows(i), " ")
        For k = 0 To 7
            gFont((fBase + i) * 8 + k) = CLng("&H" & t(k))
        Next k
    Next i
    fBase = fBase + 16
    rows = Array("00 78 84 84 84 84 78 00", "00 78 FC FC FC FC 78 00", "00 78 84 B4 B4 84 78 00", "FC 84 84 84 84 84 84 FC", "A8 54 A8 54 A8 54 A8 54", "FC 80 80 80 80 80 80 80", "FC 04 04 04 04 04 04 04", "80 80 80 80 80 80 80 FC", "04 04 04 04 04 04 04 FC", "F8 00 F8 20 20 20 20 00", "10 18 14 14 14 74 F0 60", "10 18 14 14 14 74 90 60", "00 10 08 FC 08 10 00 00", "00 20 40 FC 40 20 00 00", "00 10 38 54 10 10 10 10", "00 10 10 10 10 54 38 10")
    For i = 0 To 15
        t = Split(rows(i), " ")
        For k = 0 To 7
            gFont((fBase + i) * 8 + k) = CLng("&H" & t(k))
        Next k
    Next i
    fBase = fBase + 16
    rows = Array("00 00 00 00 00 00 00 00", "10 10 10 10 00 00 10 00", "48 48 48 00 00 00 00 00", "48 48 FC 48 FC 48 48 00", "20 78 A0 70 28 F0 20 00", "00 C4 C8 10 20 4C 8C 00", "60 90 90 60 94 88 74 00", "10 20 40 00 00 00 00 00", "04 08 10 10 10 08 04 00", "40 20 10 10 10 20 40 00", "10 54 38 7C 38 54 10 00", "00 10 10 7C 10 10 00 00", "00 00 00 00 10 10 20 00", "00 00 00 7C 00 00 00 00", "00 00 00 00 00 30 30 00", "00 04 08 10 20 40 80 00")
    For i = 0 To 15
        t = Split(rows(i), " ")
        For k = 0 To 7
            gFont((fBase + i) * 8 + k) = CLng("&H" & t(k))
        Next k
    Next i
    fBase = fBase + 16
    rows = Array("78 84 8C B4 C4 84 78 00", "10 30 50 10 10 10 7C 00", "78 84 04 18 60 80 FC 00", "78 84 04 38 04 84 78 00", "08 18 28 48 FC 08 08 00", "FC 80 F8 04 04 84 78 00", "38 40 80 F8 84 84 78 00", "FC 84 08 10 20 20 20 00", "78 84 84 78 84 84 78 00", "78 84 84 7C 04 08 70 00", "00 00 10 00 00 10 00 00", "00 00 10 00 00 10 10 20", "1C 30 60 C0 60 30 1C 00", "00 00 FC 00 FC 00 00 00", "E0 30 18 0C 18 30 E0 00", "78 84 04 18 20 00 20 00")
    For i = 0 To 15
        t = Split(rows(i), " ")
        For k = 0 To 7
            gFont((fBase + i) * 8 + k) = CLng("&H" & t(k))
        Next k
    Next i
    fBase = fBase + 16
    rows = Array("38 44 94 AC 98 40 38 00", "30 48 84 FC 84 84 84 00", "F8 44 44 78 44 44 F8 00", "38 44 80 80 80 44 38 00", "F0 48 44 44 44 48 F0 00", "FC 80 80 F0 80 80 FC 00", "FC 80 80 F0 80 80 80 00", "38 44 80 9C 84 44 38 00", "84 84 84 FC 84 84 84 00", "38 10 10 10 10 10 38 00", "1C 08 08 08 08 88 70 00", "84 88 90 E0 90 88 84 00", "80 80 80 80 80 80 FC 00", "84 CC B4 B4 84 84 84 00", "84 C4 A4 94 8C 84 84 00", "30 48 84 84 84 48 30 00")
    For i = 0 To 15
        t = Split(rows(i), " ")
        For k = 0 To 7
            gFont((fBase + i) * 8 + k) = CLng("&H" & t(k))
        Next k
    Next i
    fBase = fBase + 16
    rows = Array("F8 84 84 F8 80 80 80 00", "30 48 84 84 94 48 34 00", "F8 84 84 F8 90 88 84 00", "78 84 80 78 04 84 78 00", "7C 10 10 10 10 10 10 00", "84 84 84 84 84 84 78 00", "84 84 84 48 48 30 30 00", "84 84 84 B4 B4 CC 48 00", "84 84 48 30 48 84 84 00", "44 44 44 38 10 10 10 00", "FC 04 08 30 40 80 FC 00", "78 40 40 40 40 40 78 00", "44 44 28 7C 10 7C 10 00", "78 08 08 08 08 08 78 00", "10 28 44 00 00 00 00 00", "00 00 00 00 00 00 FC 00")
    For i = 0 To 15
        t = Split(rows(i), " ")
        For k = 0 To 7
            gFont((fBase + i) * 8 + k) = CLng("&H" & t(k))
        Next k
    Next i
    fBase = fBase + 16
    rows = Array("00 00 00 00 00 00 00 00", "00 00 78 08 78 88 74 00", "80 80 B8 C4 84 C4 B8 00", "00 00 78 84 80 84 78 00", "04 04 74 8C 84 8C 74 00", "00 00 78 84 FC 80 78 00", "18 24 20 F8 20 20 20 00", "00 00 74 8C 8C 74 04 78", "80 80 B8 C4 84 84 84 00", "10 00 30 10 10 10 38 00", "08 00 18 08 08 08 48 30", "40 40 44 48 50 68 44 00", "30 10 10 10 10 10 38 00", "00 00 A8 54 54 54 54 00", "00 00 B8 C4 84 84 84 00", "00 00 78 84 84 84 78 00")
    For i = 0 To 15
        t = Split(rows(i), " ")
        For k = 0 To 7
            gFont((fBase + i) * 8 + k) = CLng("&H" & t(k))
        Next k
    Next i
    fBase = fBase + 16
    rows = Array("00 00 B8 C4 C4 B8 80 80", "00 00 74 8C 8C 74 04 04", "00 00 B8 C4 80 80 80 00", "00 00 7C 80 78 04 F8 00", "20 20 F8 20 20 24 18 00", "00 00 84 84 84 8C 74 00", "00 00 84 84 84 48 30 00", "00 00 84 B4 B4 B4 48 00", "00 00 84 48 30 48 84 00", "00 00 84 84 8C 74 04 78", "00 00 FC 08 30 40 FC 00", "1C 20 20 40 20 20 1C 00", "20 20 00 00 00 20 20 00", "E0 10 10 08 10 10 E0 00", "20 54 08 00 00 00 00 00", "FC FC FC FC FC FC FC FC")
    For i = 0 To 15
        t = Split(rows(i), " ")
        For k = 0 To 7
            gFont((fBase + i) * 8 + k) = CLng("&H" & t(k))
        Next k
    Next i
    fBase = fBase + 16
    For i = 0 To 511: gShadowAtb(i) = 0: Next i
    For i = 0 To 3: gShadowVdc(i) = 0: Next i
End Sub

'================================================
' DrawText
'================================================
Private Sub DrawText(ByVal dx As Long, ByVal dy As Long, ByVal data As Long, ByVal tcol As Long, ByVal bcol As Long)
    Dim x8  As Long
    Dim y16 As Long
    Dim l   As Long
    Dim pat As Long
    Dim p   As Long
    Dim fb  As Long
    x8 = dx * 8 + 6: y16 = dy * 16
    p = y16 * BUF_DIM + x8
    For l = 0 To 15
        gTextBuf(p) = bcol: gTextBuf(p + 1) = bcol: gTextBuf(p + 2) = bcol: gTextBuf(p + 3) = bcol
        gTextBuf(p + 4) = bcol: gTextBuf(p + 5) = bcol: gTextBuf(p + 6) = bcol: gTextBuf(p + 7) = bcol
        p = p + BUF_DIM
    Next l
    If data <> 0 Then
        fb = (data And &H7F) * 8
        p = y16 * BUF_DIM + x8
        For l = 0 To 7
            pat = gFont(fb + l)
            If (pat And &H80&) <> 0 Then gTextBuf(p) = tcol
            If (pat And &H40&) <> 0 Then gTextBuf(p + 1) = tcol
            If (pat And &H20&) <> 0 Then gTextBuf(p + 2) = tcol
            If (pat And &H10&) <> 0 Then gTextBuf(p + 3) = tcol
            If (pat And &H08&) <> 0 Then gTextBuf(p + 4) = tcol
            If (pat And &H04&) <> 0 Then gTextBuf(p + 5) = tcol
            If (pat And &H02&) <> 0 Then gTextBuf(p + 6) = tcol
            If (pat And &H01&) <> 0 Then gTextBuf(p + 7) = tcol
            p = p + BUF_DIM
        Next l
    End If
End Sub

'================================================
' DrawBlock
'================================================
Private Sub DrawBlock(ByVal dx As Long, ByVal dy As Long, ByVal data As Long)
    Dim x8  As Long
    Dim y16 As Long
    Dim l   As Long
    Dim cu  As Long
    Dim cl  As Long
    Dim p   As Long
    x8 = dx * 8 + 4: y16 = dy * 16
    cu = (data \ 16) And 15: cl = data And 15
    If cu <> 0 Then
        p = y16 * BUF_DIM + x8
        For l = 0 To 7
            gTextBuf(p) = cu: gTextBuf(p + 1) = cu: gTextBuf(p + 2) = cu: gTextBuf(p + 3) = cu
            gTextBuf(p + 4) = cu: gTextBuf(p + 5) = cu: gTextBuf(p + 6) = cu: gTextBuf(p + 7) = cu
            p = p + BUF_DIM
        Next l
    End If
    If cl <> 0 Then
        p = (y16 + 8) * BUF_DIM + x8
        For l = 8 To 15
            gTextBuf(p) = cl: gTextBuf(p + 1) = cl: gTextBuf(p + 2) = cl: gTextBuf(p + 3) = cl
            gTextBuf(p + 4) = cl: gTextBuf(p + 5) = cl: gTextBuf(p + 6) = cl: gTextBuf(p + 7) = cl
            p = p + BUF_DIM
        Next l
    End If
End Sub

'================================================
' DrawGraph
'================================================
Private Sub DrawGraph(ByVal dx As Long, ByVal dy As Long, ByVal data As Long, ByVal col As Long)
    Dim x8  As Long
    Dim y16 As Long
    Dim p   As Long
    x8 = dx * 8: y16 = dy * 16
    If (data And &H80&) <> 0 Then p = y16 * BUF_DIM + x8: DrawGraphQuad p, col
    If (data And &H40&) <> 0 Then p = y16 * BUF_DIM + x8 + 4: DrawGraphQuad p, col
    If (data And &H20&) <> 0 Then p = (y16 + 4) * BUF_DIM + x8: DrawGraphQuad p, col
    If (data And &H10&) <> 0 Then p = (y16 + 4) * BUF_DIM + x8 + 4: DrawGraphQuad p, col
    If (data And &H08&) <> 0 Then p = (y16 + 8) * BUF_DIM + x8: DrawGraphQuad p, col
    If (data And &H04&) <> 0 Then p = (y16 + 8) * BUF_DIM + x8 + 4: DrawGraphQuad p, col
    If (data And &H02&) <> 0 Then p = (y16 + 12) * BUF_DIM + x8: DrawGraphQuad p, col
    If (data And &H01&) <> 0 Then p = (y16 + 12) * BUF_DIM + x8 + 4: DrawGraphQuad p, col
End Sub

'================================================
' DrawGraphQuad
'================================================
Private Sub DrawGraphQuad(ByVal p As Long, ByVal col As Long)
    Dim l As Long
    For l = 0 To 3
        gTextBuf(p) = col: gTextBuf(p + 1) = col: gTextBuf(p + 2) = col: gTextBuf(p + 3) = col
        p = p + BUF_DIM
    Next l
End Sub

'================================================
' DrawSprite
'================================================
Private Sub DrawSprite(ByVal dx As Long, ByVal dy As Long, ByVal sx As Long, ByVal ex As Long, ByVal sy As Long, ByVal ey As Long, ByVal no As Long, ByVal col As Long)
    Dim y      As Long
    Dim x      As Long
    Dim y2u    As Long
    Dim rowU   As Long
    Dim rowL   As Long
    Dim y4     As Long
    Dim x4     As Long
    Dim p      As Long
    Dim ystart As Long
    If dx < 12 Or dx > 270 Or dy < 7 Or dy > 245 Then Exit Sub
    ystart = sy: If ystart < 0 Then ystart = 0
    For y = ystart To ey - 1
        y2u = y * 2 + dy + 2
        rowU = y2u * BUF_DIM
        rowL = rowU + BUF_DIM
        y4 = y * 4 + no * 32
        For x = sx To ex - 1
            x4 = (dx + x * 4) And &HFF&
            p = gVram(y4 + x)
            If (p And &H80) <> 0 Then gTextBuf(rowU + x4) = col
            If (p And &H40) <> 0 Then gTextBuf(rowU + x4 + 1) = col
            If (p And &H20) <> 0 Then gTextBuf(rowU + x4 + 2) = col
            If (p And &H10) <> 0 Then gTextBuf(rowU + x4 + 3) = col
            If (p And &H08) <> 0 Then gTextBuf(rowL + x4) = col
            If (p And &H04) <> 0 Then gTextBuf(rowL + x4 + 1) = col
            If (p And &H02) <> 0 Then gTextBuf(rowL + x4 + 2) = col
            If (p And &H01) <> 0 Then gTextBuf(rowL + x4 + 3) = col
        Next x
    Next y
End Sub

'================================================
' DrawSpriteScreen
'================================================
Private Sub DrawSpriteScreen(ByVal vdc0 As Long, ByVal useShadow As Boolean)
    Dim nbsprite As Long
    Dim idx      As Long
    Dim a        As Long
    Dim atb0     As Long
    Dim atb1     As Long
    Dim atb2     As Long
    Dim atb3     As Long
    Dim dx       As Long
    Dim dy       As Long
    Dim col1     As Long
    Dim col2     As Long
    Dim conx     As Boolean
    Dim cony     As Boolean
    Dim sx       As Long
    Dim ex       As Long
    Dim sy       As Long
    Dim ey       As Long
    Dim no1      As Long
    Dim no2      As Long
    nbsprite = 128
    If (vdc0 And &H04&) <> 0 Then nbsprite = 64
    For idx = 0 To nbsprite - 1
        a = idx * 4
        If useShadow Then
            atb0 = gShadowAtb(a): atb1 = gShadowAtb(a + 1)
            atb2 = gShadowAtb(a + 2): atb3 = gShadowAtb(a + 3)
        Else
            atb0 = gVram(&H1200& + a): atb1 = gVram(&H1200& + a + 1)
            atb2 = gVram(&H1200& + a + 2): atb3 = gVram(&H1200& + a + 3)
        End If
        col1 = atb1 And &HF&
        If col1 <> 0 Then
            dx = atb2 And &HFE&
            dy = atb0 And &HFE&
            If Not (((idx And &HF0&) <> 0) And (dx = 0 Or dy = 0)) Then
                conx = ((atb2 And 1) <> 0)
                cony = ((atb0 And 1) <> 0)
                sx = 0: ex = 4: sy = atb1 \ 16: ey = 8
                If (atb3 And &H80&) <> 0 Then
                    If (atb3 And &H40&) <> 0 Then
                        If cony Then sy = 4: ey = 8: dy = dy - 8 Else sy = 0: ey = 4
                        cony = False
                    End If
                    If conx Then sx = 2: ex = 4: dx = dx - 8 Else sx = 0: ex = 2
                    conx = False
                    atb3 = atb3 And &H7F&
                End If
                If ((idx And &H20&) <> 0) And ((vdc0 And &H20&) <> 0) Then
                    no1 = atb3
                    If conx Or cony Then
                        If conx And cony Then
                            no2 = atb3 Xor 9
                            col2 = gPairXY(col1)
                        ElseIf cony Then
                            If idx = 123 Or idx = 124 Then
                                no2 = atb3 Xor 8
                                col2 = gPairX(col1)
                            Else
                                no2 = atb3 Xor 1
                                col2 = gPairY(col1)
                            End If
                        Else
                            no2 = atb3 Xor 8
                            col2 = gPairX(col1)
                        End If
                        DrawSprite dx, dy, sx, ex, sy, ey, no1, col1
                        DrawSprite dx, dy, sx, ex, sy, ey, no2, col2
                    Else
                        DrawSprite dx, dy, sx, ex, sy, ey, no1, col1
                    End If
                Else
                    no1 = atb3
                    DrawSprite dx, dy, sx, ex, sy, ey, no1, col1
                    If cony Then DrawSprite dx, dy + 16, sx, ex, sy - 8, 8, atb3 Or 1, col1
                    If conx Then DrawSprite dx + 16, dy, 0, 4, sy, ey, atb3 Or 8, col1
                    If conx And cony Then DrawSprite dx + 16, dy + 16, 0, 4, sy - 8, 8, atb3 Or 9, col1
                End If
            End If
        End If
    Next idx
End Sub

'================================================
' DrawTextScreen
'================================================
Private Sub DrawTextScreen(ByVal vdc0 As Long, ByVal vdc1 As Long, ByVal vdc2 As Long, ByVal vdc3 As Long)
    Dim xmax   As Long
    Dim ymax   As Long
    Dim xs     As Long
    Dim xe     As Long
    Dim ys     As Long
    Dim ye     As Long
    Dim ct     As Long
    Dim cb     As Long
    Dim cg     As Long
    Dim x      As Long
    Dim y      As Long
    Dim isText As Boolean
    Dim data   As Long
    Dim base   As Long
    xmax = (vdc2 And &HF&) * 2
    ymax = (vdc2 \ 16) And 15
    If (vdc0 And &H40&) <> 0 Then xs = xmax: xe = 32 Else xs = 0: xe = xmax
    If (vdc0 And &H80&) <> 0 Then ys = ymax: ye = 16 Else ys = 0: ye = ymax
    ct = (vdc3 \ 16) And 15: cb = vdc3 And 15: cg = (vdc1 \ 16) And 15
    For y = 1 To 15
        isText = (ys <= y And y < ye)
        base = &H1000& + y * 32
        For x = 27 To 2 Step -1
            data = gVram(base + x)
            If isText And xs <= x And x < xe Then
                DrawText x, y, data And &H7F&, ct, cb
            ElseIf (vdc0 And 3) = 1 Then
                DrawGraph x, y, data, cg
            ElseIf (vdc0 And 3) = 3 Then
                DrawBlock x, y, data
            End If
        Next x
    Next y
End Sub

'================================================
' VdpDrawScreen
'================================================
Public Sub VdpDrawScreen()
    Dim x         As Long
    Dim y         As Long
    Dim bg        As Long
    Dim i         As Long
    Dim p         As Long
    Dim vdc0      As Long
    Dim vdc1      As Long
    Dim vdc2      As Long
    Dim vdc3      As Long
    Dim useShadow As Boolean
    gVdc0 = gVram(&H1400&): gVdc1 = gVram(&H1401&)
    gVdc2 = gVram(&H1402&): gVdc3 = gVram(&H1403&)
    vdc0 = gVdc0: vdc1 = gVdc1: vdc2 = gVdc2: vdc3 = gVdc3
    useShadow = (vdc0 = &H78& And vdc2 = &H32&)
    If useShadow Then
        vdc0 = gShadowVdc(0): vdc1 = gShadowVdc(1)
        vdc2 = gShadowVdc(2): vdc3 = gShadowVdc(3)
    Else
        For i = 0 To 511: gShadowAtb(i) = gVram(&H1200& + i): Next i
        gShadowVdc(0) = vdc0: gShadowVdc(1) = vdc1
        gShadowVdc(2) = vdc2: gShadowVdc(3) = vdc3
    End If
    bg = vdc1 And &HF&
    For y = 23 To 247
        p = y * BUF_DIM + 27
        For x = 0 To 191 Step 8
            gTextBuf(p + x) = bg: gTextBuf(p + x + 1) = bg: gTextBuf(p + x + 2) = bg: gTextBuf(p + x + 3) = bg
            gTextBuf(p + x + 4) = bg: gTextBuf(p + x + 5) = bg: gTextBuf(p + x + 6) = bg: gTextBuf(p + x + 7) = bg
        Next x
        For x = 192 To 197
            gTextBuf(p + x) = bg
        Next x
    Next y
    DrawTextScreen vdc0, vdc1, vdc2, vdc3
    If (vdc0 And &H10&) <> 0 Then DrawSpriteScreen vdc0, useShadow
    p = 23 * BUF_DIM + 30
    i = 0
    For y = 0 To SCR_H - 1
        For x = 0 To SCR_W - 1 Step 8
            gFrame(i + x) = gTextBuf(p + x) And 15
            gFrame(i + x + 1) = gTextBuf(p + x + 1) And 15
            gFrame(i + x + 2) = gTextBuf(p + x + 2) And 15
            gFrame(i + x + 3) = gTextBuf(p + x + 3) And 15
            gFrame(i + x + 4) = gTextBuf(p + x + 4) And 15
            gFrame(i + x + 5) = gTextBuf(p + x + 5) And 15
            gFrame(i + x + 6) = gTextBuf(p + x + 6) And 15
            gFrame(i + x + 7) = gTextBuf(p + x + 7) And 15
        Next x
        p = p + BUF_DIM
        i = i + SCR_W
    Next y
End Sub
