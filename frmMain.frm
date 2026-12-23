VERSION 5.00
Begin VB.Form frmMain
   Caption         =   "SCVEmuVB6 - Epoch Super Cassette Vision Emulator"
   ClientHeight    =   6480
   ClientWidth     =   8640
   Icon            =   "frmMain.frx":0000
   KeyPreview      =   -1
   LinkTopic       =   "Form1"
   MouseIcon       =   "frmMain.frx":1CFA
   ScaleHeight     =   432
   ScaleMode       =   3
   ScaleWidth      =   576
End
Attribute VB_Name = "frmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'================================================
' Form_Load
'================================================
Private Sub Form_Load()
    WindowProcHook Me, False
End Sub

'================================================
' Form_Unload
'================================================
Private Sub Form_Unload(cancel As Integer)
    WindowProcHook Me, True
    RetroShell_FormUnload Me
End Sub

'================================================
' Form_Resize
'================================================
Private Sub Form_Resize()
    RetroShell_FormResize
End Sub

'================================================
' Form_MouseMove
'================================================
Private Sub Form_MouseMove(Button As Integer, shift As Integer, x As Single, y As Single)
    RetroShell_FormMouseMove x, y
End Sub

'================================================
' Form_MouseDown
'================================================
Private Sub Form_MouseDown(Button As Integer, shift As Integer, x As Single, y As Single)
    RetroShell_FormMouseDown
End Sub

'================================================
' Form_MouseUp
'================================================
Private Sub Form_MouseUp(Button As Integer, shift As Integer, x As Single, y As Single)
    RetroShell_FormMouseUp
End Sub

'================================================
' Form_QueryUnload
'================================================
Private Sub Form_QueryUnload(cancel As Integer, UnloadMode As Integer)
    RetroShell_FormQueryUnload Me, cancel
End Sub
