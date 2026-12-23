Attribute VB_Name = "modMemory"
Option Explicit

Public gAppDir               As String
Public gBiosDir              As String
Public gSavesDir             As String
Private gLineStart(0 To 262) As Long
Private gLineInit            As Boolean
Private mMapInit             As Boolean
Private mMapCartType         As Long

'================================================
' ReadBinFile
'================================================
Public Function ReadBinFile(ByVal path As String, ByRef data() As Byte) As Boolean
    Dim f As Long
    Dim n As Long
    On Error GoTo Fail
    If Len(Dir$(path)) = 0 Then Exit Function
    f = FreeFile
    Open path For Binary Access Read As #f
    n = LOF(f)
    If n <= 0 Then Close #f: Exit Function
    ReDim data(0 To n - 1)
    Get #f, , data
    Close #f
    ReadBinFile = True
    Exit Function
Fail:
    On Error Resume Next
    Close #f
    ReadBinFile = False
End Function

'================================================
' WriteBinFile
'================================================
Public Function WriteBinFile(ByVal path As String, ByRef data() As Byte) As Boolean
    Dim f As Long
    On Error GoTo Fail
    f = FreeFile
    Open path For Binary Access Write As #f
    Put #f, , data
    Close #f
    WriteBinFile = True
    Exit Function
Fail:
    On Error Resume Next
    Close #f
    WriteBinFile = False
End Function

'================================================
' Crc32Bytes
'================================================
Public Function Crc32Bytes(ByRef data() As Byte, ByVal count As Long) As Long
    Dim crc      As Long
    Dim i        As Long
    Dim j        As Long
    Dim b        As Long
    Dim crcShift As Long
    crc = &HFFFFFFFF
    For i = 0 To count - 1
        b = data(i) And &HFF
        crc = (crc Xor b) And &HFFFFFFFF
        For j = 0 To 7
            crcShift = (crc And &H7FFFFFFF) \ 2
            If crc < 0 Then crcShift = crcShift Or &H40000000
            If (crc And 1) <> 0 Then
                crc = crcShift Xor &HEDB88320
            Else
                crc = crcShift
            End If
        Next j
    Next i
    Crc32Bytes = (crc Xor &HFFFFFFFF)
End Function

'================================================
' LoadBiosFiles
'================================================
Public Function LoadBiosFiles(ByVal baseDir As String) As Boolean
    Dim p As String
    gAppDir = baseDir
    gBiosDir = baseDir & "\bios"
    LoadBiosFiles = False
    p = FindExisting(Array(gBiosDir & "\upd7801g.s01", gBiosDir & "\upd7801g.bin", gBiosDir & "\bios.bin", gBiosDir & "\[BIOS] Super Cassette Vision (Japan, France) (En).bin", baseDir & "\upd7801g.s01", baseDir & "\bios.bin"))
    If p = "" Then gLastError = "SCV BIOS not found (expected bios\upd7801g.s01).": Exit Function
    If Not LoadRomArray(p, gBios, 4096) Then gLastError = "Cannot read BIOS: " & p: Exit Function
    p = FindExisting(Array(gBiosDir & "\epochtv.chr.s02", gBiosDir & "\epochtv.chr", baseDir & "\epochtv.chr.s02"))
    If p <> "" Then LoadRomArray p, gFontRom, 1024
    p = FindExisting(Array(gBiosDir & "\upd1771c-017.s03", gBiosDir & "\upd1771c.s03", baseDir & "\upd1771c-017.s03"))
    If p <> "" Then LoadRomArray p, gSoundRom, 1024
    LoadBiosFiles = True
End Function

'================================================
' FindExisting
'================================================
Public Function FindExisting(ByRef paths As Variant) As String
    Dim i As Long
    Dim p As String
    For i = LBound(paths) To UBound(paths)
        p = CStr(paths(i))
        If Len(Dir$(p)) > 0 Then FindExisting = p: Exit Function
    Next i
    FindExisting = ""
End Function

'================================================
' LoadRomArray
'================================================
Public Function LoadRomArray(ByVal path As String, ByRef dest() As Long, ByVal maxLen As Long) As Boolean
    Dim b() As Byte
    Dim i   As Long
    Dim n   As Long
    If Not ReadBinFile(path, b) Then Exit Function
    n = UBound(b) + 1
    If n > maxLen Then n = maxLen
    For i = 0 To n - 1
        dest(i) = b(i) And &HFF
    Next i
    LoadRomArray = True
End Function

'================================================
' MemRead8
'================================================
Public Function MemRead8(ByVal addr As Long) As Long
    MemRead8 = gCpuMem(addr And &HFFFF&)
End Function

'================================================
' SyncCartMapping
'================================================
Public Sub SyncCartMapping()
    Dim newOfs   As Long
    Dim newExtra As Boolean
    newOfs = (((gPortC \ 32) And 3) - 1) * &H8000&
    newExtra = (gCartType = CART_32RAM8 Or gCartType = CART_128RAM4)
    If mMapInit And newOfs = gCartBankOfs And gCartType = mMapCartType Then
        gCartExtraRam = newExtra
        Exit Sub
    End If
    gCartBankOfs = newOfs
    gCartExtraRam = newExtra
    MapCartWindow
End Sub

'================================================
' SyncMemoryMap
'================================================
Public Sub SyncMemoryMap()
    Dim i As Long
    For i = 0 To &HFFF&: gCpuMem(i) = gBios(i): Next i
    For i = &H1000& To &H1FFF&: gCpuMem(i) = &HFF&: Next i
    For i = 0 To &H1FFF&: gCpuMem(&H2000& + i) = gVram(i): Next i
    For i = &H4000& To &H7FFF&: gCpuMem(i) = &HFF&: Next i
    gCartBankOfs = (((gPortC \ 32) And 3) - 1) * &H8000&
    gCartExtraRam = (gCartType = CART_32RAM8 Or gCartType = CART_128RAM4)
    MapCartWindow
End Sub

'================================================
' MapCartWindow
'================================================
Private Sub MapCartWindow()
    Dim bank As Long
    bank = (gPortC \ 32) And 3
    CopyMemory gCpuMem(&H8000&), gCart(bank * &H8000&), &H8000& * 4&
    If gCartType = CART_32RAM8 Then
        If (bank And 1) <> 0 Then
            CopyMemory gCpuMem(&HE000&), gSram(0), &H1F80& * 4&
        End If
    ElseIf gCartType = CART_128RAM4 Then
        If (bank And 2) <> 0 Then
            CopyMemory gCpuMem(&HF000&), gSram(0), &HF80& * 4&
        End If
    End If
    CopyMemory gCpuMem(&HFF80&), gIntRam(0), 128& * 4&
    mMapInit = True
    mMapCartType = gCartType
End Sub

'================================================
' MemWrite8
'================================================
Public Sub MemWrite8(ByVal addr As Long, ByVal value As Long)
    Dim a As Long
    addr = addr And &HFFFF&
    value = value And &HFF&
    If addr >= &H2000& And addr <= &H3FFF& Then
        If addr >= &H3400& And addr <= &H35FF& Then
            gVram(&H1400& + (addr And 3)) = value
            For a = &H3400& + (addr And 3) To &H35FF& Step 4
                gCpuMem(a) = value
            Next a
        Else
            gVram(addr - &H2000&) = value
            gCpuMem(addr) = value
        End If
        If addr = &H3600& Then
            If gSndHostPending Then SoundHostWrite gSndHostVal
            gSndHostVal = value
            gSndHostPending = True
            gSndHostCountdown = 2
        End If
    ElseIf addr >= &H8000& And addr <= &HFF7F& Then
        CartWrite addr, value
    ElseIf addr >= &HFF80& Then
        gIntRam(addr - &HFF80&) = value
        gCpuMem(addr) = value
    End If
End Sub

'================================================
' MemRead16
'================================================
Public Function MemRead16(ByVal addr As Long) As Long
    addr = addr And &HFFFF&
    MemRead16 = gCpuMem(addr) + gCpuMem((addr + 1) And &HFFFF&) * 256
End Function

'================================================
' MemWrite16
'================================================
Public Sub MemWrite16(ByVal addr As Long, ByVal value As Long)
    Dim v As Long
    addr = addr And &HFFFF&
    If addr >= &HFF80& And addr <= &HFFFE& Then
        v = value And &HFF&
        gIntRam(addr - &HFF80&) = v
        gCpuMem(addr) = v
        v = (value \ 256) And &HFF&
        gIntRam(addr + 1 - &HFF80&) = v
        gCpuMem(addr + 1) = v
        Exit Sub
    End If
    MemWrite8 addr, value And &HFF&
    MemWrite8 (addr + 1) And &HFFFF&, (value \ 256) And &HFF&
End Sub

'================================================
' CartBank
'================================================
Public Function CartBank() As Long
    CartBank = (gPortC \ 32) And 3
End Function

'================================================
' CartWrite
'================================================
Public Sub CartWrite(ByVal addr As Long, ByVal value As Long)
    Dim bank As Long
    bank = CartBank()
    Select Case gCartType
    Case CART_32RAM8
        If (bank And 1) <> 0 And addr >= &HE000& Then
            gSram((addr - &HE000&) And (SRAM_SIZE - 1)) = value
            gCpuMem(addr) = value
            gSramDirty = True
        End If
    Case CART_128RAM4
        If (bank And 2) <> 0 And addr >= &HF000& Then
            gSram((addr - &HF000&) And (SRAM_SIZE - 1)) = value
            gCpuMem(addr) = value
            gSramDirty = True
        End If
    End Select
End Sub

'================================================
' IOWritePort
'================================================
Public Sub IOWritePort(ByVal port As Long, ByVal data As Long)
    Dim oldPC3 As Boolean
    data = data And &HFF&
    Select Case port
    Case P_A
        gPortA = data
    Case P_B
        gPortB = data
    Case P_C
        oldPC3 = (gPortC And &H08&) <> 0
        gPortC = data
        SyncCartMapping
        If ((data And &H08&) <> 0) <> oldPC3 Then
            SoundSetReset ((data And &H08&) <> 0)
        End If
    End Select
End Sub

'================================================
' IOReadPort
'================================================
Public Function IOReadPort(ByVal port As Long) As Long
    Dim v    As Long
    Dim joy0 As Long
    Dim joy1 As Long
    v = &HFF&
    Select Case port
    Case P_A
        IOReadPort = gPortA
    Case P_B
        joy0 = InputReadJoy(0)
        joy1 = InputReadJoy(1)
        If (gPortA And &H01&) = 0 Then
            If (joy0 And &H04&) <> 0 Then v = v And Not &H01&
            If (joy0 And &H01&) <> 0 Then v = v And Not &H02&
            If (joy0 And &H10&) <> 0 Then v = v And Not &H04&
            If (joy1 And &H04&) <> 0 Then v = v And Not &H08&
            If (joy1 And &H01&) <> 0 Then v = v And Not &H10&
            If (joy1 And &H10&) <> 0 Then v = v And Not &H20&
        End If
        If (gPortA And &H02&) = 0 Then
            If (joy0 And &H02&) <> 0 Then v = v And Not &H01&
            If (joy0 And &H08&) <> 0 Then v = v And Not &H02&
            If (joy0 And &H20&) <> 0 Then v = v And Not &H04&
            If (joy1 And &H02&) <> 0 Then v = v And Not &H08&
            If (joy1 And &H08&) <> 0 Then v = v And Not &H10&
            If (joy1 And &H20&) <> 0 Then v = v And Not &H20&
        End If
        If (gPortA And &H04&) = 0 Then
            If InputReadKey(0) Then v = v And Not &H40&
            If InputReadKey(1) Then v = v And Not &H80&
        End If
        If (gPortA And &H08&) = 0 Then
            If InputReadKey(2) Then v = v And Not &H40&
            If InputReadKey(3) Then v = v And Not &H80&
        End If
        If (gPortA And &H10&) = 0 Then
            If InputReadKey(4) Then v = v And Not &H40&
            If InputReadKey(5) Then v = v And Not &H80&
        End If
        If (gPortA And &H20&) = 0 Then
            If InputReadKey(6) Then v = v And Not &H40&
            If InputReadKey(7) Then v = v And Not &H80&
        End If
        If (gPortA And &H40&) = 0 Then
            If InputReadKey(8) Then v = v And Not &H40&
            If InputReadKey(9) Then v = v And Not &H80&
        End If
        If (gPortA And &H80&) = 0 Then
            If InputReadKey(10) Then v = v And Not &H40&
            If InputReadKey(11) Then v = v And Not &H80&
        End If
        IOReadPort = v
    Case P_C
        IOReadPort = (gPortC And &H78&) Or &H82&
        If Not gPortPaused Then IOReadPort = IOReadPort Or 1
    End Select
End Function

'================================================
' CartExtension
'================================================
Public Function CartExtension(ByVal path As String) As String
    Dim p As Long
    Dim e As String
    p = InStrRev(path, ".")
    If p > 0 Then e = LCase$(Mid$(path, p + 1))
    CartExtension = e
End Function

'================================================
' BaseNameNoExt
'================================================
Public Function BaseNameNoExt(ByVal path As String) As String
    Dim p As Long
    Dim s As String
    s = path
    p = InStrRev(s, "\"): If p > 0 Then s = Mid$(s, p + 1)
    p = InStrRev(s, "."): If p > 0 Then s = Left$(s, p - 1)
    BaseNameNoExt = s
End Function

'================================================
' LoadCart
'================================================
Public Function LoadCart(ByVal path As String) As Boolean
    Dim data() As Byte
    Dim ext    As String
    Dim ok     As Boolean
    LoadCart = False
    CloseCart
    gLastError = ""
    If Len(Dir$(path)) = 0 Then gLastError = "Cartridge not found: " & path: Exit Function
    ext = CartExtension(path)
    If ext = "zip" Then
        ok = ReadCartFromZip(path, data, ext)
    ElseIf ext = "0" Then
        ok = ReadSplitCart(path, data)
    Else
        ok = ReadBinFile(path, data)
    End If
    If Not ok Then
        If gLastError = "" Then gLastError = "Cannot read cartridge: " & path
        Exit Function
    End If
    gCartPath = path
    gSavesDir = gAppDir & "\saves"
    If Not LoadCartImage(data, ext) Then Exit Function
    If Len(Dir$(gSavesDir, vbDirectory)) = 0 Then MkDir gSavesDir
    If gSramPresent Then LoadSramFile
    LoadCart = True
End Function

'================================================
' ReadSplitCart
'================================================
Private Function ReadSplitCart(ByVal path As String, ByRef data() As Byte) As Boolean
    Dim parts() As Byte
    Dim exts    As Variant
    Dim i       As Long
    Dim tot     As Long
    Dim base    As String
    Dim p       As String
    Dim n       As Long
    base = Left$(path, Len(path) - 1)
    ReadSplitCart = False
    For Each exts In Array("0", "1", "2", "3")
        p = base & CStr(exts)
        If Len(Dir$(p)) = 0 Then Exit For
        If Not ReadBinFile(p, parts) Then Exit Function
        n = UBound(parts) + 1
        If tot = 0 Then
            ReDim data(0 To n - 1)
            For i = 0 To n - 1: data(i) = parts(i): Next i
            tot = n
        Else
            ReDim Preserve data(0 To tot + n - 1)
            For i = 0 To n - 1: data(tot + i) = parts(i): Next i
            tot = tot + n
        End If
    Next exts
    ReadSplitCart = (tot > 0)
End Function

'================================================
' ReadCartFromZip
'================================================
Private Function ReadCartFromZip(ByVal zipPath As String, ByRef data() As Byte, ByRef ext As String) As Boolean
    Dim z       As CZipFile
    Dim i       As Long
    Dim nm      As String
    Dim low     As String
    Dim idx     As Long
    Dim want    As String
    Dim arch    As String
    Dim parts() As Byte
    Dim tot     As Long
    Dim n       As Long
    Dim k       As Long
    Dim j       As Long
    ReadCartFromZip = False
    Set z = New CZipFile
    If Not z.OpenFile(zipPath) Then
        gLastError = "ZIP error: " & z.LastError
        GoTo Cleanup
    End If
    arch = LCase$(BaseNameNoExt(zipPath))
    idx = -1
    For i = 0 To z.count - 1
        If Not z.EntryIsDirectory(i) Then
            nm = z.EntryName(i)
            low = LCase$(nm)
            If LCase$(BaseNameNoExt(low)) = arch Then
                If HasCartExt(low) Then idx = i: Exit For
            End If
        End If
    Next i
    If idx < 0 Then
        For i = 0 To z.count - 1
            If Not z.EntryIsDirectory(i) Then
                low = LCase$(z.EntryName(i))
                If CartExtension(low) = "cart" Then idx = i: Exit For
            End If
        Next i
    End If
    If idx < 0 Then
        For i = 0 To z.count - 1
            If Not z.EntryIsDirectory(i) Then
                low = LCase$(z.EntryName(i))
                If HasCartExt(low) Then idx = i: Exit For
            End If
        Next i
    End If
    If idx < 0 Then
        gLastError = "No SCV cartridge inside " & zipPath
        GoTo Cleanup
    End If
    nm = z.EntryName(idx)
    ext = CartExtension(nm)
    If ext = "0" Then
        want = Left$(nm, Len(nm) - 1)
        For k = 0 To 3
            j = z.Find(want & CStr(k))
            If j < 0 Then Exit For
            z.ExtractAt j, parts
            n = UBound(parts) + 1
            If tot = 0 Then
                ReDim data(0 To n - 1)
                For i = 0 To n - 1: data(i) = parts(i): Next i
            Else
                ReDim Preserve data(0 To tot + n - 1)
                For i = 0 To n - 1: data(tot + i) = parts(i): Next i
            End If
            tot = tot + n
        Next k
        ReadCartFromZip = (tot > 0)
    Else
        z.ExtractAt idx, data
        ReadCartFromZip = True
    End If
Cleanup:
    If Not z Is Nothing Then
        If z.IsOpen Then z.CloseArchive
        Set z = Nothing
    End If
End Function

'================================================
' HasCartExt
'================================================
Private Function HasCartExt(ByVal low As String) As Boolean
    Dim e As String
    e = CartExtension(low)
    HasCartExt = (e = "cart" Or e = "bin" Or e = "rom" Or e = "0")
End Function

'================================================
' ClearCartRam
'================================================
Private Sub ClearCartRam()
    Dim i As Long
    For i = 0 To CART_SIZE - 1: gCart(i) = &HFF&: Next i
    For i = 0 To SRAM_SIZE - 1: gSram(i) = 0: Next i
End Sub

'================================================
' LoadCartImage
'================================================
Public Function LoadCartImage(ByRef data() As Byte, ByVal ext As String) As Boolean
    Dim n   As Long
    Dim i   As Long
    Dim crc As Long
    LoadCartImage = False
    gLastError = ""
    n = UBound(data) + 1
#If RETROUI_SHELL Then
    gCartMd5 = RetroHash_MD5Hex(data)
#Else
    gCartMd5 = ""
#End If
    ClearCartRam
    gSramPresent = False
    gSramBattery = False
    gSramDirty = False
    If ext = "cart" Then
        If n < 32 Or Left$(BytesToText(data, 0, 6), 6) <> "EmuSCV" Then
            gLastError = "Unsupported .cart file (bad header)."
            Exit Function
        End If
        gLastError = "Native .cart files are not supported yet; use .bin/.rom/.zip."
        Exit Function
    End If
    Select Case n
    Case 8192&
        gCartType = CART_ROM32
        For i = 0 To 3
            CopyCartChunk data, 0, i * &H8000&, 8192&
        Next i
    Case 16384&
        gCartType = CART_ROM32
        For i = 0 To 3
            CopyCartChunk data, 0, i * &H8000&, 16384&
        Next i
    Case 32768&
        gCartType = CART_ROM32
        For i = 0 To 3
            CopyCartChunk data, 0, i * &H8000&, 32768&
        Next i
    Case 40960&
        gCartType = CART_40
        CopyCartChunk data, 0, 0, 32768&
        CopyCartChunk data, 0, &H8000&, 24576&
        CopyCartChunk data, &H8000&, &HE000&, 8192&
        CopyCartChunk data, 0, &H10000&, 32768&
        CopyCartChunk data, 0, &H18000&, 24576&
        CopyCartChunk data, &H8000&, &H1E000&, 8192&
    Case 65536&
        gCartType = CART_64
        CopyCartChunk data, 0, 0, 65536&
        CopyCartChunk data, 0, &H10000&, 65536&
    Case 131072&
        gCartType = CART_128
        CopyCartChunk data, 0, 0, 131072&
    Case Else
        If n < 32768 Then
            gCartType = CART_ROM32
            CopyCartChunk data, 0, 0, n
            For i = n To 32767: gCart(i) = &HFF&: Next i
            CopyCartChunk data, 0, 32768&, n
            For i = n To 32767: gCart(32768& + i) = &HFF&: Next i
        Else
            gLastError = "Unsupported cartridge size: " & n & " bytes."
            Exit Function
        End If
    End Select
    crc = Crc32Bytes(data, n)
    If n = 32768 Then
        Select Case crc
        Case -896115669, 1500615695, -867192755
            gCartType = CART_32RAM8
            gSramPresent = True
            gSramBattery = True
        Case -2080351156
            gCartType = CART_32RAM8
            gSramPresent = True
            gSramBattery = False
        End Select
    ElseIf n = 131072 Then
        If crc = -882274243 Then
            gCartType = CART_128RAM4
            gSramPresent = True
            gSramBattery = False
        End If
    End If
    gCartCrc = crc
    SyncMemoryMap
    gCartLoaded = True
    gSramFile = gSavesDir & "\" & SafeFileStem(BaseNameNoExt(gCartPath)) & ".sav"
    LoadCartImage = True
End Function

'================================================
' CopyCartChunk
'================================================
Private Sub CopyCartChunk(ByRef data() As Byte, ByVal srcOff As Long, ByVal dstOff As Long, ByVal count As Long)
    Dim i As Long
    Dim n As Long
    n = UBound(data) + 1
    For i = 0 To count - 1
        If srcOff + i <= n - 1 Then
            gCart(dstOff + i) = data(srcOff + i) And &HFF
        Else
            gCart(dstOff + i) = &HFF&
        End If
    Next i
End Sub

'================================================
' BytesToText
'================================================
Private Function BytesToText(ByRef data() As Byte, ByVal off As Long, ByVal count As Long) As String
    Dim i As Long
    Dim s As String
    For i = 0 To count - 1
        If off + i <= UBound(data) Then s = s & Chr$(data(off + i) And &HFF)
    Next i
    BytesToText = s
End Function

'================================================
' SafeFileStem
'================================================
Public Function SafeFileStem(ByVal s As String) As String
    Dim i As Long
    Dim c As String
    Dim r As String
    For i = 1 To Len(s)
        c = Mid$(s, i, 1)
        If InStr("\/:*?""<>|", c) > 0 Then c = "_"
        r = r & c
    Next i
    SafeFileStem = r
End Function

'================================================
' LoadSramFile
'================================================
Public Sub LoadSramFile()
    Dim b() As Byte
    Dim i   As Long
    Dim n   As Long
    If Not gSramPresent Then Exit Sub
    If Not ReadBinFile(gSramFile, b) Then Exit Sub
    n = UBound(b) + 1
    If n > SRAM_SIZE Then n = SRAM_SIZE
    For i = 0 To n - 1: gSram(i) = b(i) And &HFF: Next i
    gSramDirty = False
    SyncMemoryMap
End Sub

'================================================
' SaveSramFile
'================================================
Public Sub SaveSramFile()
    Dim b() As Byte
    Dim i   As Long
    If Not gSramPresent Or Not gSramDirty Or Not gSramBattery Then Exit Sub
    If Len(gSavesDir) = 0 Then Exit Sub
    If Len(Dir$(gSavesDir, vbDirectory)) = 0 Then MkDir gSavesDir
    ReDim b(0 To SRAM_SIZE - 1)
    For i = 0 To SRAM_SIZE - 1: b(i) = CByte(gSram(i) And &HFF): Next i
    If WriteBinFile(gSramFile, b) Then gSramDirty = False
End Sub

'================================================
' CloseCart
'================================================
Public Sub CloseCart()
    SaveSramFile
    gCartLoaded = False
    gCartPath = ""
    gCartMd5 = ""
    gCartType = CART_NONE
    SyncMemoryMap
    gSramPresent = False
    gSramDirty = False
End Sub

'================================================
' MachineReset
'================================================
Public Sub MachineReset()
    Dim i As Long
    Dim j As Long
    For i = 0 To VRAM_SIZE - 1: gVram(i) = 0: Next i
    For i = 0 To 15
        gVram(&H1000& + i * 32) = 0
        For j = 1 To 31
            gVram(&H1000& + i * 32 + j) = &HFF&
        Next j
    Next i
    For i = 0 To 127: gIntRam(i) = 0: Next i
    gPortA = &HFF&: gPortB = 0: gPortC = 0
    SyncMemoryMap
    gCPUPortC = 0: gPortPaused = False
    gFrameCount = 0
    gCpuTimeline = 0
    gFrameBase = 0
    gVblankIrq = False
    CpuReset
    VdpResetState
    SoundReset
End Sub

'================================================
' MachineInit
'================================================
Public Sub MachineInit()
    Init_op
    Init_op48
    Init_op4c
    Init_op4d
    Init_op60
    Init_op64
    Init_op70
    Init_op74
    VdpInitFont
    SoundInit
End Sub

'================================================
' MachineFrameRate
'================================================
Public Function MachineFrameRate() As Double
    If gMachine = MACHINE_YENO Then MachineFrameRate = 50# Else MachineFrameRate = 60#
End Function

'================================================
' InitLineTiming
'================================================
Private Sub InitLineTiming()
    Dim line                 As Long
    Dim i                    As Long
    Dim idx                  As Long
    Dim lineCycles(0 To 261) As Long
    For line = 0 To 261: lineCycles(line) = 254: Next line
    For i = 0 To 118
        idx = (262 * i) \ 119
        lineCycles(idx) = lineCycles(idx) + 1
    Next i
    gLineStart(0) = 0
    For line = 0 To 261
        gLineStart(line + 1) = gLineStart(line) + lineCycles(line)
    Next line
    gLineInit = True
End Sub

'================================================
' MachineRunFrame
'================================================
Public Sub MachineRunFrame()
    Dim used      As Long
    Dim nextLine  As Long
    Dim sndCycles As Long
    Dim k         As Long
    Dim raw       As Long
    Dim rel       As Long
    Dim sndAcc    As Long
    If Not gLineInit Then InitLineTiming
    rel = CLng(gCpuTimeline - gFrameBase)
    raw = gSndRawCount
    sndAcc = gSndAcc
    nextLine = 0
    Do
        Do While nextLine <= 261
            If rel < gLineStart(nextLine) Then Exit Do
            If nextLine = 239 Then
                gVblankIrq = True
                CpuWriteSignal SIG_UPD7801_INTF2, 1, 1
            ElseIf nextLine = 261 Then
                gVblankIrq = False
                CpuWriteSignal SIG_UPD7801_INTF2, 0, 1
            End If
            nextLine = nextLine + 1
        Loop
        If nextLine > 261 And rel >= 66667 Then Exit Do
        used = CpuStep()
        If used <= 0 Then used = 1
        rel = rel + used
        sndAcc = sndAcc + used * 3
        sndCycles = sndAcc \ 16
        If sndCycles > 0 Then
            sndAcc = sndAcc - sndCycles * 16
            If sndInReset Then
                For k = 1 To sndCycles
                    If raw <= 14000 Then
                        gSndRaw(raw) = 0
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
            Else
                SoundCpuCycles sndCycles, True, raw
            End If
        End If
    Loop
    gCpuTimeline = gFrameBase + rel
    gFrameBase = gFrameBase + 66667#
    gSndAcc = sndAcc
    gSndRawCount = raw
    VdpDrawScreen
    SoundMixFrame
    gFrameCount = gFrameCount + 1
End Sub
