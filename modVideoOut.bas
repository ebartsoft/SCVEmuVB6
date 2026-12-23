Attribute VB_Name = "modVideoOut"
Option Explicit

Private gDib(0 To SCR_W * SCR_H - 1) As Long

'================================================
' VideoBuildDib
'================================================
Public Sub VideoBuildDib()
    Dim i As Long
    For i = 0 To SCR_W * SCR_H - 1
        gDib(i) = gPalette(gFrame(i) And 15)
    Next i
End Sub

'================================================
' VideoDibPtr
'================================================
Public Function VideoDibPtr() As Long
    VideoDibPtr = VarPtr(gDib(0))
End Function
