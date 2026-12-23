Attribute VB_Name = "modRetroUI"
Option Explicit

'
' O    O    O
'  \__/ \__/
'  /=||=||=\   oouuuunnnnnnnnmmmmmmmmmmmmmm\
' // ||_||             RetroUI VB6 v2.0.0   \
' \\ /\ #\     oouuuunnnnnnnnmmmmmmmmmmmmmmmm\
' /=(  \  )==>       by EBArtSoft@ + AI       \
'//  \O_\/         Copyright © 2006 - 2026     \
'\\  || ||        https://www.ebartsoft.com     \
' \==||=||==/  oouuuunnnnnnnnmmmmmmmmmmmmmmmmmmmm\
' ===========
'==== E.B ====
'
'=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!
'
'                            AI ASSISTANCE
'
'                  OpenCode - DeepSeek V4.1 Flash 1214
'
'=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!
'
' MIT License
'
' Permission is hereby granted, free of charge, to any person obtaining a copy
' of this software and associated documentation files (the "Software"), to deal
' in the Software without restriction, including without limitation the rights
' to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
' copies of the Software, and to permit persons to whom the Software is
' furnished to do so, subject to the following conditions:
'
' The above copyright notice and this permission notice shall be included in
' all copies or substantial portions of the Software.
'
' THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
' IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
' FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
' AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
' LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
' OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN
' THE SOFTWARE.
'

Public Const WAVE_MAPPER                As Long = -1
Public Const WHDR_DONE                  As Long = &H1
Public Const PROV_RSA_FULL              As Long = 1
Public Const CRYPT_VERIFYCONTEXT        As Long = &HF0000000
Public Const CALG_MD5                   As Long = &H8003&
Public Const HP_HASHVAL                 As Long = 2
Public Const QS_ALLINPUT                As Long = &H4FF&
Public Const PM_REMOVE                  As Long = &H1&
Public Const WAIT_INFINITE              As Long = -1
Public Const GWL_STYLE                  As Long = -16
Public Const GWL_EXSTYLE                As Long = -20
Public Const WS_CAPTION                 As Long = &HC00000
Public Const WS_THICKFRAME              As Long = &H40000
Public Const WS_MINIMIZEBOX             As Long = &H20000
Public Const WS_MAXIMIZEBOX             As Long = &H10000
Public Const WS_SYSMENU                 As Long = &H80000
Public Const WS_POPUP                   As Long = &H80000000
Public Const WS_EX_CLIENTEDGE           As Long = &H200
Public Const SWP_NOSIZE                 As Long = &H1
Public Const SWP_NOMOVE                 As Long = &H2
Public Const SWP_NOZORDER               As Long = &H4
Public Const SWP_NOACTIVATE             As Long = &H10
Public Const SWP_FRAMECHANGED           As Long = &H20
Public Const SWP_SHOWWINDOW             As Long = &H40
Public Const HWND_TOP                   As Long = 0
Public Const HWND_TOPMOST               As Long = -1
Public Const HWND_NOTOPMOST             As Long = -2
Public Const MONITOR_DEFAULTTONULL      As Long = 0
Public Const MONITOR_DEFAULTTONEAREST   As Long = 2
Public Const SW_HIDE                    As Long = 0
Public Const SW_SHOW                    As Long = 5
Public Const GDI_SRCCOPY                As Long = &HCC0020
Public Const GDI_BLACKNESS              As Long = &H42&
Public Const GDI_COLORONCOLOR           As Long = 3
Public Const GDI_HALFTONE               As Long = 4
Public Const OFN_NOCHANGEDIR            As Long = &H8&
Public Const OFN_PATHMUSTEXIST          As Long = &H800&
Public Const OFN_FILEMUSTEXIST          As Long = &H1000&
Public Const OFN_EXPLORER               As Long = &H80000
Public Const UI_VERSION                 As Long = 200
Public Const UI_VERSION_TEXT            As String = "2.0.0"
Public Const UI_W                       As Long = 320
Public Const UI_H                       As Long = 240
Public Const UI_PIXELS                  As Long = 76800
Public Const UI_MAX_PAGES               As Long = 12
Public Const UI_MAX_ITEMS               As Long = 48
Public Const UI_ACT_NONE                As Long = 0
Public Const UI_ACT_UP                  As Long = 1
Public Const UI_ACT_DOWN                As Long = 2
Public Const UI_ACT_LEFT                As Long = 3
Public Const UI_ACT_RIGHT               As Long = 4
Public Const UI_ACT_CONFIRM             As Long = 5
Public Const UI_ACT_BACK                As Long = 6
Public Const UI_ACT_TAB_PREV            As Long = 7
Public Const UI_ACT_TAB_NEXT            As Long = 8
Public Const UI_ACT_PAGE_UP             As Long = 9
Public Const UI_ACT_PAGE_DOWN           As Long = 10
Public Const UI_ACT_HOME                As Long = 11
Public Const UI_ACT_END                 As Long = 12
Public Const UI_ACT_COUNT               As Long = 13
Public Const UI_ITEM_ACTION             As Long = 0
Public Const UI_ITEM_TOGGLE             As Long = 1
Public Const UI_ITEM_CHOICE             As Long = 2
Public Const UI_ITEM_RANGE              As Long = 3
Public Const UI_ITEM_INFO               As Long = 4
Public Const UI_ITEM_KEY                As Long = 5
Public Const UI_ITEM_SEPARATOR          As Long = 6
Public Const UI_REQ_ACTIVATE            As Long = 1
Public Const UI_REQ_CHANGE              As Long = 2
Public Const UI_REQ_PAGE                As Long = 3
Public Const UI_ICON_PLAY               As Long = 0
Public Const UI_ICON_CAMERA             As Long = 3
Public Const UI_ICON_KEYPAD             As Long = 4
Public Const UI_ICON_MONITOR            As Long = 12
Public Const UI_ICON_INFO               As Long = 17
Public Const ICON_FILE_MAGIC            As Long = &H32495552
Public Const ICON_FILE_NAME             As String = "RetroUI.icons"
Public Const UI_HUD_TL                  As Long = 0
Public Const UI_HUD_TR                  As Long = 1
Public Const UI_HUD_BL                  As Long = 2
Public Const UI_HUD_BR                  As Long = 3
Public Const UI_HUD_CORNER_COUNT        As Long = 4
Public Const UI_HUD_MODE_COMPACT        As Long = 0
Public Const UI_HUD_MODE_DETAILED       As Long = 1
Public Const UI_HUD_MODE_CLEAR          As Long = 2
Public Const UI_HUD_MODE_COUNT          As Long = 3
Public Const UI_POINTER_NEVER           As Long = 0
Public Const UI_POINTER_IDLE            As Long = 1
Public Const UI_POINTER_ALWAYS          As Long = 2
Public Const UI_POINTER_COUNT           As Long = 3
Public Const UI_POINTER_IDLE_MS         As Long = 3000
Public Const UI_COL_OSD_KEY             As Long = &HFF00FF
Public Const UI_NOTIFY_INFO             As Long = 0
Public Const UI_NOTIFY_SUCCESS          As Long = 1
Public Const UI_NOTIFY_WARN             As Long = 2
Public Const UI_NOTIFY_ERROR            As Long = 3
Public Const UI_NOTIFY_SCREENSHOT       As Long = 4
Public Const UI_NOTIFY_KIND_COUNT       As Long = 5
Public Const UI_COL_BG                  As Long = &HB0B10
Public Const UI_COL_BG2                 As Long = &H17171F
Public Const UI_COL_PANEL               As Long = &H111118
Public Const UI_COL_CARD                As Long = &HC0C12
Public Const UI_COL_HEADER              As Long = &H101017
Public Const UI_COL_BORDER              As Long = &H2C2C3A
Public Const UI_COL_BORDER_HI           As Long = &H3A3A48
Public Const UI_COL_LINE                As Long = &H232330
Public Const UI_COL_ACCENT              As Long = &HFF7565
Public Const UI_COL_ACCENT2             As Long = &HFFB4A8
Public Const UI_COL_TEXT                As Long = &HD8D3DC
Public Const UI_COL_MUTED               As Long = &H8E8A9A
Public Const UI_COL_DIM                 As Long = &H625E70
Public Const UI_COL_SELECT              As Long = &H2E1D22
Public Const UI_COL_SELECT_EDGE         As Long = &H7A3B36
Public Const UI_COL_SHADOW              As Long = &H50507
Public Const UI_COL_WHITE               As Long = &HFFF4F0
Public Const UI_COL_GOOD                As Long = &H70E090
Public Const UI_COL_TAB_OFF             As Long = &H777286
Public Const UI_COL_TAB_ON              As Long = &HE7E1F4
Public Const UI_COL_TITLE               As Long = &HFF7565
Public Const UI_COL_HELP                As Long = &HD8B26E
Public Const UI_COL_ICON_OFF            As Long = &H8A8698
Public Const UI_COL_SWITCH_OFF          As Long = &H24242F
Public Const UI_COL_SWITCH_KNOB         As Long = &H7A7688
Public Const UI_HEADER_H                As Long = 26
Public Const UI_TAB_TOP_ON              As Long = 31
Public Const UI_TAB_TOP_OFF             As Long = 36
Public Const UI_TAB_BOTTOM              As Long = 53
Public Const UI_PANEL_X                 As Long = 5
Public Const UI_PANEL_Y                 As Long = 53
Public Const UI_PANEL_W                 As Long = 310
Public Const UI_PANEL_H                 As Long = 161
Public Const UI_PANEL_HEADER_Y          As Long = 62
Public Const UI_PANEL_LINE_Y            As Long = 74
Public Const UI_LIST_X                  As Long = 13
Public Const UI_LIST_Y                  As Long = 81
Public Const UI_LIST_W                  As Long = 294
Public Const UI_ROW_H                   As Long = 18
Public Const UI_VISIBLE_ROWS            As Long = 6
Public Const UI_HELP_X                  As Long = 14
Public Const UI_HELP_Y                  As Long = 224
Public Const UI_HELP_CHARS              As Long = 38
Public Const UI_OSD_MARGIN              As Long = 4
Public Const UI_HOT_PAUSE               As Long = 0
Public Const UI_HOT_STEP                As Long = 1
Public Const UI_HOT_RESET               As Long = 2
Public Const UI_HOT_QUICK_SAVE          As Long = 3
Public Const UI_HOT_QUICK_LOAD          As Long = 4
Public Const UI_HOT_MUTE                As Long = 5
Public Const UI_HOT_SCREENSHOT          As Long = 6
Public Const UI_HOT_VOL_DOWN            As Long = 7
Public Const UI_HOT_VOL_UP              As Long = 8
Public Const UI_HOT_INFO                As Long = 9
Public Const UI_HOT_MENU                As Long = 10
Public Const UI_HOT_FULLSCREEN          As Long = 11
Public Const UI_HOT_OPEN_MEDIA          As Long = 12
Public Const UI_HOT_COUNT               As Long = 13
Public Const UI_BIND_MAX_ACTIONS        As Long = 48
Public Const UI_PAD_UP                  As Long = &H1&
Public Const UI_PAD_DOWN                As Long = &H2&
Public Const UI_PAD_LEFT                As Long = &H4&
Public Const UI_PAD_RIGHT               As Long = &H8&
Public Const UI_PAD_FIRE1               As Long = &H10&
Public Const UI_PAD_FIRE2               As Long = &H20&
Public Const UI_PADCTL_UP               As Long = 1
Public Const UI_PADCTL_DOWN             As Long = 2
Public Const UI_PADCTL_LEFT             As Long = 3
Public Const UI_PADCTL_RIGHT            As Long = 4
Public Const UI_PADCTL_FIRE1            As Long = 5
Public Const UI_PADCTL_FIRE2            As Long = 6
Public Const UI_PADCTL_BTN_BASE         As Long = 32
Public Const UI_PADCTL_BTN_A            As Long = UI_PADCTL_BTN_BASE + 1
Public Const UI_PADCTL_BTN_B            As Long = UI_PADCTL_BTN_BASE + 2
Public Const UI_PADCTL_BTN_X            As Long = UI_PADCTL_BTN_BASE + 3
Public Const UI_PADCTL_BTN_Y            As Long = UI_PADCTL_BTN_BASE + 4
Public Const UI_PADCTL_BTN_L            As Long = UI_PADCTL_BTN_BASE + 5
Public Const UI_PADCTL_BTN_R            As Long = UI_PADCTL_BTN_BASE + 6
Public Const UI_PADCTL_BTN_SELECT       As Long = UI_PADCTL_BTN_BASE + 7
Public Const UI_PADCTL_BTN_START        As Long = UI_PADCTL_BTN_BASE + 8
#If RETROUI_SHELL Then
Public Const RETRO_SHELL_MAX_ACTIONS    As Long = 48
Public Const RETRO_SHELL_MAX_SLOTS      As Long = 5
Public Const RETRO_ROT_0                As Long = 0
Public Const RETRO_ROT_90               As Long = 1
Public Const RETRO_ROT_180              As Long = 2
Public Const RETRO_ROT_270              As Long = 3
Public Const RETRO_ROT_AUTO             As Long = -1
Public Const RETRO_ROTMODE_AUTO         As Long = &H1&
Public Const RETRO_ROTMODE_0            As Long = &H2&
Public Const RETRO_ROTMODE_90           As Long = &H4&
Public Const RETRO_ROTMODE_180          As Long = &H8&
Public Const RETRO_ROTMODE_270          As Long = &H10&
Public Const RETRO_INPUT_UP             As Long = 0
Public Const RETRO_INPUT_DOWN           As Long = 1
Public Const RETRO_INPUT_LEFT           As Long = 2
Public Const RETRO_INPUT_RIGHT          As Long = 3
Public Const RETRO_INPUT_BTN1           As Long = 4
Public Const RETRO_INPUT_BTN2           As Long = 5
Public Const RETRO_INPUT_BTN3           As Long = 6
Public Const RETRO_INPUT_BTN4           As Long = 7
Public Const RETRO_INPUT_START          As Long = 8
Public Const RETRO_INPUT_SELECT         As Long = 9
#End If
Private Const UI_REQ_MAX                As Long = 64
Private Const UI_REPEAT_DELAY           As Long = 350
Private Const UI_REPEAT_RATE            As Long = 65
Private Const UI_FOOTER_DELAY_MS        As Long = 3000
Private Const UI_FOOTER_HOLD_MS         As Long = 3000
Private Const UI_FOOTER_STEP_MS         As Long = 180
Private Const UI_HOTKEYS_LEGACY_DEFAULT As String = "113;114;115;116;117;118;123;189;187"
Private Const UI_PAD_JOY_FLAGS          As Long = &HC3&
Private Const UI_PAD_POV_CENTERED       As Long = 65535
#If RETROUI_SHELL Then
Private Const CFG_WINDOW                As String = "Window"
Private Const CFG_FULLSCREEN            As String = "Fullscreen"
Private Const CFG_TOPMOST               As String = "Topmost"
Private Const CFG_BILINEAR              As String = "Bilinear"
Private Const CFG_ROTATION              As String = "Rotation"
Private Const CFG_VOLUME                As String = "Volume"
Private Const CFG_MUTED                 As String = "Muted"
Private Const CFG_HUD                   As String = "Hud"
Private Const CFG_HUD_MODE              As String = "HudMode"
Private Const CFG_HUD_CORNER            As String = "HudCorner"
Private Const CFG_NOTIFY                As String = "Notifications"
Private Const CFG_POINTER               As String = "Pointer"
Private Const CFG_LB_R                  As String = "LetterboxR"
Private Const CFG_LB_G                  As String = "LetterboxG"
Private Const CFG_LB_B                  As String = "LetterboxB"
Private Const CFG_GAMEPAD               As String = "Gamepad"
Private Const CFG_FOCUS_PAUSE           As String = "FocusPause"
Private Const CFG_HOTKEYS               As String = "Hotkeys"
Private Const CFG_BINDINGS              As String = "InputBindings"
Private Const CFG_PAD_BINDINGS          As String = "PadBindings"
Private Const CFG_SLOT                  As String = "Slot"
Private Const UI_MENU_PAD_TAB_PREV_BTN  As Long = 5
Private Const UI_MENU_PAD_TAB_NEXT_BTN  As Long = 6
#End If

Public Enum WindowMessageConstants
    WM_ALL = -1
    WM_NULL = &H0
    WM_CREATE = &H1
    WM_DESTROY = &H2
    WM_MOVE = &H3
    WM_SIZE = &H5
    WM_ACTIVATE = &H6
    WM_SETFOCUS = &H7
    WM_KILLFOCUS = &H8
    WM_ENABLE = &HA
    WM_SETREDRAW = &HB
    WM_SETTEXT = &HC
    WM_GETTEXT = &HD
    WM_GETTEXTLENGTH = &HE
    WM_PAINT = &HF
    WM_CLOSE = &H10
    WM_QUERYENDSESSION = &H11
    WM_QUIT = &H12
    WM_QUERYOPEN = &H13
    WM_ERASEBKGND = &H14
    WM_SYSCOLORCHANGE = &H15
    WM_ENDSESSION = &H16
    WM_SHOWWINDOW = &H18
    WM_WININICHANGE = &H1A
    WM_SETTINGCHANGE = &H1A
    WM_DEVMODECHANGE = &H1B
    WM_ACTIVATEAPP = &H1C
    WM_FONTCHANGE = &H1D
    WM_TIMECHANGE = &H1E
    WM_CANCELMODE = &H1F
    WM_SETCURSOR = &H20
    WM_MOUSEACTIVATE = &H21
    WM_CHILDACTIVATE = &H22
    WM_QUEUESYNC = &H23
    WM_GETMINMAXINFO = &H24
    WM_PAINTICON = &H26
    WM_ICONERASEBKGND = &H27
    WM_NEXTDLGCTL = &H28
    WM_SPOOLERSTATUS = &H2A
    WM_DRAWITEM = &H2B
    WM_MEASUREITEM = &H2C
    WM_DELETEITEM = &H2D
    WM_VKEYTOITEM = &H2E
    WM_CHARTOITEM = &H2F
    WM_SETFONT = &H30
    WM_GETFONT = &H31
    WM_SETHOTKEY = &H32
    WM_GETHOTKEY = &H33
    WM_QUERYDRAGICON = &H37
    WM_COMPAREITEM = &H39
    WM_GETOBJECT = &H3D
    WM_COMPACTING = &H41
    WM_WINDOWPOSCHANGING = &H46
    WM_WINDOWPOSCHANGED = &H47
    WM_POWER = &H48
    WM_COPYDATA = &H4A
    WM_CANCELJOURNAL = &H4B
    WM_NOTIFY = &H4E
    WM_INPUTLANGCHANGEREQUEST = &H50
    WM_INPUTLANGCHANGE = &H51
    WM_TCARD = &H52
    WM_HELP = &H53
    WM_USERCHANGED = &H54
    WM_NOTIFYFORMAT = &H55
    WM_CONTEXTMENU = &H7B
    WM_STYLECHANGING = &H7C
    WM_STYLECHANGED = &H7D
    WM_DISPLAYCHANGE = &H7E
    WM_GETICON = &H7F
    WM_SETICON = &H80
    WM_NCCREATE = &H81
    WM_NCDESTROY = &H82
    WM_NCCALCSIZE = &H83
    WM_NCHITTEST = &H84
    WM_NCPAINT = &H85
    WM_NCACTIVATE = &H86
    WM_GETDLGCODE = &H87
    WM_SYNCPAINT = &H88
    WM_NCMOUSEMOVE = &HA0
    WM_NCLBUTTONDOWN = &HA1
    WM_NCLBUTTONUP = &HA2
    WM_NCLBUTTONDBLCLK = &HA3
    WM_NCRBUTTONDOWN = &HA4
    WM_NCRBUTTONUP = &HA5
    WM_NCRBUTTONDBLCLK = &HA6
    WM_NCMBUTTONDOWN = &HA7
    WM_NCMBUTTONUP = &HA8
    WM_NCMBUTTONDBLCLK = &HA9
    WM_KEYFIRST = &H100
    WM_KEYDOWN = &H100
    WM_KEYUP = &H101
    WM_CHAR = &H102
    WM_DEADCHAR = &H103
    WM_SYSKEYDOWN = &H104
    WM_SYSKEYUP = &H105
    WM_SYSCHAR = &H106
    WM_SYSDEADCHAR = &H107
    WM_KEYLAST = &H108
    WM_IME_STARTCOMPOSITION = &H10D
    WM_IME_ENDCOMPOSITION = &H10E
    WM_IME_COMPOSITION = &H10F
    WM_IME_KEYLAST = &H10F
    WM_INITDIALOG = &H110
    WM_COMMAND = &H111
    WM_SYSCOMMAND = &H112
    WM_TIMER = &H113
    WM_HSCROLL = &H114
    WM_VSCROLL = &H115
    WM_INITMENU = &H116
    WM_INITMENUPOPUP = &H117
    WM_MENUSELECT = &H11F
    WM_MENUCHAR = &H120
    WM_ENTERIDLE = &H121
    WM_MENURBUTTONUP = &H122
    WM_MENUDRAG = &H123
    WM_MENUGETOBJECT = &H124
    WM_UNINITMENUPOPUP = &H125
    WM_MENUCOMMAND = &H126
    WM_CTLCOLORMSGBOX = &H132
    WM_CTLCOLOREDIT = &H133
    WM_CTLCOLORLISTBOX = &H134
    WM_CTLCOLORBTN = &H135
    WM_CTLCOLORDLG = &H136
    WM_CTLCOLORSCROLLBAR = &H137
    WM_CTLCOLORSTATIC = &H138
    WM_MOUSEFIRST = &H200
    WM_MOUSEMOVE = &H200
    WM_lbuttondown = &H201
    WM_LBUTTONUP = &H202
    WM_LBUTTONDBLCLK = &H203
    WM_RBUTTONDOWN = &H204
    WM_RBUTTONUP = &H205
    WM_RBUTTONDBLCLK = &H206
    WM_MBUTTONDOWN = &H207
    WM_MBUTTONUP = &H208
    WM_MBUTTONDBLCLK = &H209
    WM_MOUSEWHEEL = &H20A
    WM_PARENTNOTIFY = &H210
    WM_ENTERMENULOOP = &H211
    WM_EXITMENULOOP = &H212
    WM_NEXTMENU = &H213
    WM_SIZING = &H214
    WM_CAPTURECHANGED = &H215
    WM_MOVING = &H216
    WM_DEVICECHANGE = &H219
    WM_MDICREATE = &H220
    WM_MDIDESTROY = &H221
    WM_MDIACTIVATE = &H222
    WM_MDIRESTORE = &H223
    WM_MDINEXT = &H224
    WM_MDIMAXIMIZE = &H225
    WM_MDITILE = &H226
    WM_MDICASCADE = &H227
    WM_MDIICONARRANGE = &H228
    WM_MDIGETACTIVE = &H229
    WM_MDISETMENU = &H230
    WM_ENTERSIZEMOVE = &H231
    WM_EXITSIZEMOVE = &H232
    WM_DROPFILES = &H233
    WM_MDIREFRESHMENU = &H234
    WM_IME_SETCONTEXT = &H281
    WM_IME_NOTIFY = &H282
    WM_IME_CONTROL = &H283
    WM_IME_COMPOSITIONFULL = &H284
    WM_IME_SELECT = &H285
    WM_IME_CHAR = &H286
    WM_IME_REQUEST = &H288
    WM_IME_KEYDOWN = &H290
    WM_IME_KEYUP = &H291
    WM_MOUSEHOVER = &H2A1
    WM_MOUSELEAVE = &H2A3
    WM_CUT = &H300
    WM_COPY = &H301
    WM_PASTE = &H302
    WM_CLEAR = &H303
    WM_UNDO = &H304
    WM_RENDERFORMAT = &H305
    WM_RENDERALLFORMATS = &H306
    WM_DESTROYCLIPBOARD = &H307
    WM_DRAWCLIPBOARD = &H308
    WM_PAINTCLIPBOARD = &H309
    WM_VSCROLLCLIPBOARD = &H30A
    WM_SIZECLIPBOARD = &H30B
    WM_ASKCBFORMATNAME = &H30C
    WM_CHANGECBCHAIN = &H30D
    WM_HSCROLLCLIPBOARD = &H30E
    WM_QUERYNEWPALETTE = &H30F
    WM_PALETTEISCHANGING = &H310
    WM_PALETTECHANGED = &H311
    WM_HOTKEY = &H312
    WM_PRINT = &H317
    WM_PRINTCLIENT = &H318
    WM_HANDHELDFIRST = &H358
    WM_HANDHELDLAST = &H35F
    WM_AFXFIRST = &H360
    WM_AFXLAST = &H37F
    WM_PENWINFIRST = &H380
    WM_PENWINLAST = &H38F
    WM_USER = &H400
    WM_APP = &H8000
End Enum

Public Type WAVEFORMATEX
    wFormatTag      As Integer
    nChannels       As Integer
    nSamplesPerSec  As Long
    nAvgBytesPerSec As Long
    nBlockAlign     As Integer
    wBitsPerSample  As Integer
    cbSize          As Integer
End Type

Public Type WAVEHDR
    lpData          As Long
    dwBufferLength  As Long
    dwBytesRecorded As Long
    dwUser          As Long
    dwFlags         As Long
    dwLoops         As Long
    lpNext          As Long
    reserved        As Long
End Type

Public Type RECT
    left   As Long
    top    As Long
    Right  As Long
    Bottom As Long
End Type

Public Type BITMAPINFOHEADER
    biSize          As Long
    biWidth         As Long
    biHeight        As Long
    biPlanes        As Integer
    biBitCount      As Integer
    biCompression   As Long
    biSizeImage     As Long
    biXPelsPerMeter As Long
    biYPelsPerMeter As Long
    biClrUsed       As Long
    biClrImportant  As Long
End Type

Public Type BITMAPINFO
    bmiHeader         As BITMAPINFOHEADER
    bmiColors(0 To 2) As Long
End Type

Public Type JOYINFOEX
    dwSize         As Long
    dwFlags        As Long
    dwXpos         As Long
    dwYpos         As Long
    dwZpos         As Long
    dwRpos         As Long
    dwUpos         As Long
    dwVpos         As Long
    dwButtons      As Long
    dwButtonNumber As Long
    dwPOV          As Long
    dwReserved1    As Long
    dwReserved2    As Long
End Type

Public Type OPENFILENAMEW
    lStructSize       As Long
    hwndOwner         As Long
    hInstance         As Long
    lpstrFilter       As Long
    lpstrCustomFilter As Long
    nMaxCustFilter    As Long
    nFilterIndex      As Long
    lpstrFile         As Long
    nMaxFile          As Long
    lpstrFileTitle    As Long
    nMaxFileTitle     As Long
    lpstrInitialDir   As Long
    lpstrTitle        As Long
    flags             As Long
    nFileOffset       As Integer
    nFileExtension    As Integer
    lpstrDefExt       As Long
    lCustData         As Long
    lpfnHook          As Long
    lpTemplateName    As Long
    pvReserved        As Long
    dwReserved        As Long
    FlagsEx           As Long
End Type

Public Type POINTAPI
    x As Long
    y As Long
End Type

Public Type msg
    hWnd    As Long
    message As Long
    wParam  As Long
    lParam  As Long
    time    As Long
    pt      As POINTAPI
End Type

Public Type WINDOWPLACEMENT
    length           As Long
    flags            As Long
    showCmd          As Long
    ptMinPosition    As POINTAPI
    ptMaxPosition    As POINTAPI
    rcNormalPosition As RECT
End Type

Public Type MONITORINFO
    cbSize    As Long
    rcMonitor As RECT
    rcWork    As RECT
    dwFlags   As Long
End Type

Public Type IconFileData
    Magic             As Long
    gUiIcon()         As Long
    gUiIconName()     As String
    gUiIconNameIcon() As Long
End Type

#If RETROUI_SHELL Then
Public Type RetroEmuInfo
    DeviceName             As String
    ScreenWidth            As Long
    ScreenHeight           As Long
    aspectW                As Long
    aspectH                As Long
    TargetFps              As Double
    DefaultVolume          As Long
    DefaultMuted           As Boolean
    SupportsRotation       As Boolean
    DefaultRotation        As Long
    SupportsState          As Boolean
    RotationModes          As Long
    AdapterHandlesRotation As Boolean
End Type
#End If

Public Declare Function waveOutOpen Lib "winmm" (ByRef lphwo As Long, ByVal uDeviceID As Long, ByRef lpFormat As WAVEFORMATEX, ByVal dwCallback As Long, ByVal dwInstance As Long, ByVal fdwOpen As Long) As Long
Public Declare Function waveOutClose Lib "winmm" (ByVal hwo As Long) As Long
Public Declare Function waveOutPrepareHeader Lib "winmm" (ByVal hwo As Long, ByRef lpWaveHdr As WAVEHDR, ByVal usize As Long) As Long
Public Declare Function waveOutUnprepareHeader Lib "winmm" (ByVal hwo As Long, ByRef lpWaveHdr As WAVEHDR, ByVal usize As Long) As Long
Public Declare Function waveOutWrite Lib "winmm" (ByVal hwo As Long, ByRef lpWaveHdr As WAVEHDR, ByVal usize As Long) As Long
Public Declare Function waveOutReset Lib "winmm" (ByVal hwo As Long) As Long
Public Declare Function CryptAcquireContextW Lib "advapi32" (ByRef phProv As Long, ByVal pszContainer As Long, ByVal pszProvider As Long, ByVal dwProvType As Long, ByVal dwFlags As Long) As Long
Public Declare Function CryptCreateHash Lib "advapi32" (ByVal hProv As Long, ByVal Algid As Long, ByVal hKey As Long, ByVal dwFlags As Long, ByRef phHash As Long) As Long
Public Declare Function CryptHashData Lib "advapi32" (ByVal hHash As Long, ByRef pbData As Any, ByVal dwDataLen As Long, ByVal dwFlags As Long) As Long
Public Declare Function CryptGetHashParam Lib "advapi32" (ByVal hHash As Long, ByVal dwParam As Long, ByRef pbData As Any, ByRef pdwDataLen As Long, ByVal dwFlags As Long) As Long
Public Declare Function CryptDestroyHash Lib "advapi32" (ByVal hHash As Long) As Long
Public Declare Function CryptReleaseContext Lib "advapi32" (ByVal hProv As Long, ByVal dwFlags As Long) As Long
Public Declare Function MsgWaitForMultipleObjects Lib "user32" (ByVal nCount As Long, ByVal pHandles As Long, ByVal fWaitAll As Long, ByVal dwMilliseconds As Long, ByVal dwWakeMask As Long) As Long
Public Declare Function MapVirtualKeyA Lib "user32" (ByVal uCode As Long, ByVal uMapType As Long) As Long
Public Declare Function PeekMessageA Lib "user32" (ByRef lpMsg As msg, ByVal hWnd As Long, ByVal wMsgFilterMin As Long, ByVal wMsgFilterMax As Long, ByVal wRemoveMsg As Long) As Long
Public Declare Function TranslateMessage Lib "user32" (ByRef lpMsg As msg) As Long
Public Declare Function DispatchMessageA Lib "user32" (ByRef lpMsg As msg) As Long
Public Declare Function GetWindowRect Lib "user32" (ByVal hWnd As Long, ByRef lpRect As RECT) As Long
Public Declare Function IsIconic Lib "user32" (ByVal hWnd As Long) As Long
Public Declare Function IsZoomed Lib "user32" (ByVal hWnd As Long) As Long
Public Declare Function MonitorFromRect Lib "user32" (ByRef lprc As RECT, ByVal dwFlags As Long) As Long
Public Declare Function GetWindowLongW Lib "user32" (ByVal hWnd As Long, ByVal nIndex As Long) As Long
Public Declare Function SetWindowLongW Lib "user32" (ByVal hWnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
Public Declare Function SetWindowPos Lib "user32" (ByVal hWnd As Long, ByVal hWndInsertAfter As Long, ByVal x As Long, ByVal y As Long, ByVal cx As Long, ByVal cy As Long, ByVal uFlags As Long) As Long
Public Declare Function GetWindowPlacement Lib "user32" (ByVal hWnd As Long, ByRef lpwndpl As WINDOWPLACEMENT) As Long
Public Declare Function SetWindowPlacement Lib "user32" (ByVal hWnd As Long, ByRef lpwndpl As WINDOWPLACEMENT) As Long
Public Declare Function ShowWindow Lib "user32" (ByVal hWnd As Long, ByVal nCmdShow As Long) As Long
Public Declare Function MonitorFromWindow Lib "user32" (ByVal hWnd As Long, ByVal dwFlags As Long) As Long
Public Declare Function GetMonitorInfoW Lib "user32" (ByVal hMonitor As Long, ByRef lpmi As MONITORINFO) As Long
Public Declare Function Win32FillRect Lib "user32" Alias "FillRect" (ByVal hdc As Long, ByRef lprc As RECT, ByVal hbr As Long) As Long
Public Declare Function CallWindowProc Lib "user32" Alias "CallWindowProcA" (ByVal lpPrevWndFunc As Long, ByVal phWnd As Long, ByVal msg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Public Declare Function DefWindowProc Lib "user32" Alias "DefWindowProcA" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Public Declare Function timeGetTime Lib "winmm" () As Long
Public Declare Function timeBeginPeriod Lib "winmm" (ByVal uPeriod As Long) As Long
Public Declare Function timeEndPeriod Lib "winmm" (ByVal uPeriod As Long) As Long
Public Declare Function joyGetPosEx Lib "winmm" (ByVal uJoyID As Long, ByRef pji As JOYINFOEX) As Long
Public Declare Function joyGetNumDevs Lib "winmm" () As Long
Public Declare Function StretchDIBits Lib "gdi32" (ByVal hdc As Long, ByVal xDest As Long, ByVal yDest As Long, ByVal wDest As Long, ByVal hDest As Long, ByVal xSrc As Long, ByVal ySrc As Long, ByVal wSrc As Long, ByVal hSrc As Long, ByRef lpBits As Any, ByRef lpbmi As BITMAPINFO, ByVal iUsage As Long, ByVal dwRop As Long) As Long
Public Declare Function PatBlt Lib "gdi32" (ByVal hdc As Long, ByVal x As Long, ByVal y As Long, ByVal w As Long, ByVal h As Long, ByVal dwRop As Long) As Long
Public Declare Function SetStretchBltMode Lib "gdi32" (ByVal hdc As Long, ByVal mode As Long) As Long
Public Declare Function SetBrushOrgEx Lib "gdi32" (ByVal hdc As Long, ByVal nx As Long, ByVal ny As Long, ByVal lppt As Long) As Long
Public Declare Function CreateCompatibleDC Lib "gdi32" (ByVal hdc As Long) As Long
Public Declare Function CreateCompatibleBitmap Lib "gdi32" (ByVal hdc As Long, ByVal nWidth As Long, ByVal nHeight As Long) As Long
Public Declare Function SelectObject Lib "gdi32" (ByVal hdc As Long, ByVal hObject As Long) As Long
Public Declare Function DeleteDC Lib "gdi32" (ByVal hdc As Long) As Long
Public Declare Function CreateSolidBrush Lib "gdi32" (ByVal crColor As Long) As Long
Public Declare Function DeleteObject Lib "gdi32" (ByVal hObject As Long) As Long
Public Declare Function TransparentBlt Lib "msimg32" (ByVal hdcDest As Long, ByVal xoriginDest As Long, ByVal yoriginDest As Long, ByVal wDest As Long, ByVal hDest As Long, ByVal hdcSrc As Long, ByVal xoriginSrc As Long, ByVal yoriginSrc As Long, ByVal wSrc As Long, ByVal hSrc As Long, ByVal crTransparent As Long) As Long
Public Declare Function GetOpenFileNameW Lib "comdlg32" (ByRef lpofn As OPENFILENAMEW) As Long
Public Declare Sub FillMemory Lib "Kernel32.dll" Alias "RtlFillMemory" (ByRef pDestination As Any, ByVal pLength As Long, ByVal pValue As Byte)
Public Declare Sub CopyMemory Lib "Kernel32.dll" Alias "RtlMoveMemory" (Destination As Any, Source As Any, ByVal length As Long)

Public gUiThemeReady                                             As Boolean
Public gUiIconsExternal                                          As Boolean
Public gUiPageCount                                              As Long
Public gUiPageKey(0 To 11)                                       As String
Public gUiPageTitle(0 To 11)                                     As String
Public gUiPageTab(0 To 11)                                       As String
Public gUiPageItems(0 To 11)                                     As Long
Public gUiItemKind(0 To 11, 0 To 47)                             As Long
Public gUiItemKey(0 To 11, 0 To 47)                              As String
Public gUiItemLabel(0 To 11, 0 To 47)                            As String
Public gUiItemValue(0 To 11, 0 To 47)                            As String
Public gUiItemHelp(0 To 11, 0 To 47)                             As String
Public gUiItemIcon(0 To 11, 0 To 47)                             As Long
Public gUiItemEnabled(0 To 11, 0 To 47)                          As Boolean
Public gUiOpen                                                   As Boolean
Public gUiPage                                                   As Long
Public gUiSel(0 To 11)                                           As Long
Public gUiScroll(0 To 11)                                        As Long
Public gUiTitle                                                  As String
Public gUiPix(0 To UI_PIXELS - 1)                                As Long
Public gUiBackdrop(0 To UI_PIXELS - 1)                           As Long
Public gUiHasBackdrop                                            As Boolean
Public gUiOsdPix(0 To UI_PIXELS - 1)                             As Long
Public gUiOsdRectX(0 To 1)                                       As Long
Public gUiOsdRectY(0 To 1)                                       As Long
Public gUiOsdRectW(0 To 1)                                       As Long
Public gUiOsdRectH(0 To 1)                                       As Long
Public gUiOsdRectTransparent(0 To 1)                             As Boolean
Public gUiOsdRectCount                                           As Long
Public gUiKeyState(0 To 255)                                     As Byte
Public gUiPadState(0 To 1)                                       As Long
Public gUiPadButtons(0 To 1)                                     As Long
Public gUiKeyBind(0 To 255)                                      As Byte
Public gUiPadBind(0 To 255)                                      As Long
#If RETROUI_SHELL Then
Public gRetroFrameW                                              As Long
Public gRetroFrameH                                              As Long
#End If
Private mMem(18)                                                 As Long
Private mForm                                                    As Form
Private mReqKind(0 To 63)                                        As Long
Private mReqPage(0 To 63)                                        As Long
Private mReqItem(0 To 63)                                        As Long
Private mReqDir(0 To 63)                                         As Long
Private mReqHead                                                 As Long
Private mReqTail                                                 As Long
Private mReqCount                                                As Long
Private mHeld(0 To 13)                                           As Boolean
Private mNextRepeat(0 To 13)                                     As Double
Private zUiCore_LastNow                                          As Long
Private mNotifyActive                                            As Boolean
Private mNotifyText                                              As String
Private mNotifyKind                                              As Long
Private mNotifyUntil                                             As Double
Private zUiCore_HudEnabled                                       As Boolean
Private zUiCore_HudCorner                                        As Long
Private zUiCore_HudMode                                          As Long
Private mHudLine(0 To 3)                                         As String
Private mCaptureActive                                           As Boolean
Private mCaptureLabel                                            As String
Private mCaptureCurrent                                          As String
Private mCapturePrompt                                           As String
Private mOsdHasContent                                           As Boolean
Private mOsdPrevX(0 To 1)                                        As Long
Private mOsdPrevY(0 To 1)                                        As Long
Private mOsdPrevW(0 To 1)                                        As Long
Private mOsdPrevH(0 To 1)                                        As Long
Private mOsdPrevCount                                            As Long
Private mFooterText                                              As String
Private mFooterStart                                             As Long
Private gUiBmi                                                   As BITMAPINFO
Private gUiOsdCropBmi                                            As BITMAPINFO
Private gUiOsdCrop(0 To UI_PIXELS - 1)                           As Long
Private gUiBmiReady                                              As Boolean
Private zUiPresenter_BackR                                       As Long
Private zUiPresenter_BackG                                       As Long
Private zUiPresenter_BackB                                       As Long
Private zUiPresenter_BackBrush                                   As Long
Private zUiPresenter_BackColorSet                                As Boolean
Private mActive                                                  As Boolean
Private zUiFullscreen_Hwnd                                       As Long
Private mSavedStyle                                              As Long
Private mSavedExStyle                                            As Long
Private mSavedPlacement                                          As WINDOWPLACEMENT
Private mHasSaved                                                As Boolean
Private zUiFullscreen_Topmost                                    As Boolean
Private mHotKey(0 To UI_HOT_COUNT - 1)                           As Long
Private mHotLoaded                                               As Boolean
Private mMenuKeyDown                                             As Boolean
Private mMenuHeldKey                                             As Long
Private zUiBindings_ActionCount                                  As Long
Private mBuilt                                                   As Boolean
Private zUiBindings_Default(0 To 255)                            As Byte
Private mWidth                                                   As Long
Private mHeight                                                  As Long
Private zUiVideo_AspectW                                         As Long
Private zUiVideo_AspectH                                         As Long
Private mBmi                                                     As BITMAPINFO
Private zUiVideo_Ready                                           As Boolean
Private zUiVideo_BackR                                           As Long
Private zUiVideo_BackG                                           As Long
Private zUiVideo_BackB                                           As Long
Private zUiVideo_BackBrush                                       As Long
Private zUiVideo_BackColorSet                                    As Boolean
Private mKeys()                                                  As String
Private mValues()                                                As String
Private zUiIni_Count                                             As Long
Private mInit                                                    As Boolean
Private zUiGamepad_Count                                         As Long
Private zUiGamepad_CountValid                                    As Boolean
Private zUiGamepad_Probed(0 To 1)                                As Boolean
Private zUiGamepad_Connected(0 To 1)                             As Boolean
Private zUiPointer_Form                                          As Object
Private mMode                                                    As Long
Private mHidden                                                  As Boolean
Private mActivityPending                                         As Boolean
Private mLastActivityMs                                          As Long
Private mInitialized                                             As Boolean
Private mApplyingPointer                                         As Boolean
Private mHasMousePos                                             As Boolean
Private mLastMouseX                                              As Single
Private mLastMouseY                                              As Single
#If RETROUI_SHELL Then
Private zRetroInput_ActionCount                                  As Long
Private mActionLabel(0 To RETRO_SHELL_MAX_ACTIONS - 1)           As String
Private mActionIcon(0 To RETRO_SHELL_MAX_ACTIONS - 1)            As Long
Private zRetroInput_DefaultKey(0 To RETRO_SHELL_MAX_ACTIONS - 1) As Byte
Private zRetroInput_DefaultPad(0 To RETRO_SHELL_MAX_ACTIONS - 1) As Long
Private zRetroInput_GamepadEnabled                               As Boolean
Private zRetroInput_PadSuppress(0 To 1)                          As Boolean
Private mFinalized                                               As Boolean
Private mLayoutChecked                                           As Boolean
Private mAzertyLayout                                            As Boolean
Private mPath                                                    As String
Private mLoaded                                                  As Boolean
Private mDirty                                                   As Boolean
Private zRetroVideo_AspectW                                      As Long
Private zRetroVideo_AspectH                                      As Long
Private zRetroVideo_Rotation                                     As Long
Private mPresentW                                                As Long
Private mRotPix()                                                As Long
Private mRotReady                                                As Boolean
Private mConfigured                                              As Boolean
Private zRetroShell_Form                                         As Form
Private zRetroShell_Hwnd                                         As Long
Private zRetroShell_Ready                                        As Boolean
Private mActivated                                               As Boolean
Private mRunning                                                 As Boolean
Private mQuit                                                    As Boolean
Private mExitRequested                                           As Boolean
Private mShutdownDone                                            As Boolean
Private mNextTick                                                As Double
Private zRetroShell_LastNow                                      As Long
Private mFps                                                     As Double
Private mFpsFrames                                               As Long
Private mFpsTime                                                 As Double
Private mStartFullscreen                                         As Boolean
Private mPointerReady                                            As Boolean
Private mInfo                                                    As RetroEmuInfo
Private mGameTitle                                               As String
Private mPaused                                                  As Boolean
Private mFocusPaused                                             As Boolean
Private mFocusPauseEnabled                                       As Boolean
Private mModalPaused                                             As Boolean
Private mAdapterPaused                                           As Boolean
Private mVolume                                                  As Long
Private mMuted                                                   As Boolean
Private mBilinear                                                As Boolean
Private zRetroShell_Topmost                                      As Boolean
Private zRetroShell_Rotation                                     As Long
Private zRetroShell_HudEnabled                                   As Boolean
Private zRetroShell_HudMode                                      As Long
Private zRetroShell_HudCorner                                    As Long
Private mNotifyEnabled                                           As Boolean
Private mPointerMode                                             As Long
Private mLetterboxR                                              As Long
Private mLetterboxG                                              As Long
Private mLetterboxB                                              As Long
Private zRetroShell_GamepadEnabled                               As Boolean
Private mSlot                                                    As Long
Private mSupportsRotation                                        As Boolean
Private mRotationModes                                           As Long
Private mAdapterHandlesRotation                                  As Boolean
Private zRetroShell_AutoRotation                                 As Long
Private mSupportsState                                           As Boolean
Private mCaptureKind                                             As Long
Private mCaptureAction                                           As Long
Private mCfgPath                                                 As String
Private mHasFrame                                                As Boolean
Private mMenuPadPrev                                             As Long
Private mMenuPadRawPrev                                          As Long
Private mCapPadNormPrev(0 To 1)                                  As Long
Private mCapPadRawPrev(0 To 1)                                   As Long
Private mMenuWasOpen                                             As Boolean
Private mPadPollNext                                             As Long
#End If

'================================================
' UiThemeInit
'================================================
Public Sub UiThemeInit()
    If gUiThemeReady Then Exit Sub
    UiFont_Init
    UiIcons_Init
    gUiIconsExternal = False
    UiIcons_TryLoadExternal
    gUiThemeReady = True
End Sub

'================================================
' UiIcons_LoadCatalogFile
'================================================
Public Function UiIcons_LoadCatalogFile(ByVal path As String) As Boolean
    Dim f         As Integer
    Dim data      As IconFileData
    Dim i         As Long
    Dim count     As Long
    Dim nameCount As Long
    Dim iconId    As Long
    On Error GoTo Fail
    If Len(path) = 0 Then Exit Function
    If Len(dir$(path)) = 0 Then Exit Function
    f = FreeFile
    Open path For Binary Access Read As #f
    Get #f, , data
    Close #f
    f = 0
    If data.Magic <> ICON_FILE_MAGIC Then Exit Function
    If LBound(data.gUiIcon, 1) <> 0 Or LBound(data.gUiIcon, 2) <> 0 Then Exit Function
    If UBound(data.gUiIcon, 2) <> 9 Then Exit Function
    count = UBound(data.gUiIcon, 1) + 1
    If count < 1 Or count > 1024 Then Exit Function
    If LBound(data.gUiIconName) <> 0 Then Exit Function
    nameCount = UBound(data.gUiIconName) + 1
    If nameCount < 1 Or nameCount > 1024 Then Exit Function
    If LBound(data.gUiIconNameIcon) <> 0 Then Exit Function
    If UBound(data.gUiIconNameIcon) <> nameCount - 1 Then Exit Function
    For i = 0 To nameCount - 1
        iconId = data.gUiIconNameIcon(i)
        If iconId < 0 Or iconId >= count Then Exit Function
    Next i
    gUiIcon = data.gUiIcon
    gUiIconName = data.gUiIconName
    gUiIconNameIcon = data.gUiIconNameIcon
    gUiIconCount = count
    gUiIconsExternal = True
    UiIcons_LoadCatalogFile = True
    Exit Function
Fail:
    On Error Resume Next
    If f <> 0 Then Close #f
    Err.Clear
    On Error GoTo 0
End Function

'================================================
' UiIcons_TryLoadExternal
'================================================
Public Function UiIcons_TryLoadExternal() As Boolean
    Dim p As String
    p = Trim$(Environ$("RETROUI_ICON_FILE"))
    If Len(p) > 0 Then
        If UiIcons_LoadCatalogFile(p) Then UiIcons_TryLoadExternal = True: Exit Function
    End If
    p = App.path & "\" & ICON_FILE_NAME
    If UiIcons_LoadCatalogFile(p) Then UiIcons_TryLoadExternal = True
End Function

'================================================
' UiIcons_Find
'================================================
Public Function UiIcons_Find(ByVal iconKey As String) As Long
    Dim i      As Long
    Dim ni     As Long
    Dim iconId As Long
    On Error GoTo Fail
    UiIcons_Find = -1
    If Len(iconKey) = 0 Or gUiIconCount < 1 Then Exit Function
    If LBound(gUiIconName) <> 0 Then Exit Function
    ni = UBound(gUiIconName)
    If LBound(gUiIconNameIcon) <> 0 Or UBound(gUiIconNameIcon) < ni Then Exit Function
    For i = 0 To ni
        If StrComp(gUiIconName(i), iconKey, vbTextCompare) = 0 Then
            iconId = gUiIconNameIcon(i)
            If iconId >= 0 And iconId < gUiIconCount Then UiIcons_Find = iconId
            Exit Function
        End If
    Next i
    Exit Function
Fail:
    UiIcons_Find = -1
End Function

'================================================
' UiIcons_Key
'================================================
Public Function UiIcons_Key(ByVal iconId As Long) As String
    Dim i         As Long
    Dim nameCount As Long
    On Error GoTo Fail
    If iconId < 0 Or iconId >= gUiIconCount Then Exit Function
    If LBound(gUiIconName) <> 0 Or LBound(gUiIconNameIcon) <> 0 Then Exit Function
    nameCount = UBound(gUiIconName) + 1
    If UBound(gUiIconNameIcon) + 1 < nameCount Then Exit Function
    For i = 0 To nameCount - 1
        If gUiIconNameIcon(i) = iconId Then
            UiIcons_Key = gUiIconName(i)
            Exit Function
        End If
    Next i
    Exit Function
Fail:
    UiIcons_Key = ""
End Function

'================================================
' UiIcons_AreExternal
'================================================
Public Function UiIcons_AreExternal() As Boolean
    UiIcons_AreExternal = gUiIconsExternal
End Function

'================================================
' UiUnsignedNow
'================================================
Private Function UiUnsignedNow(ByVal ms As Long) As Double
    If ms >= 0 Then
        UiUnsignedNow = CDbl(ms)
    Else
        UiUnsignedNow = CDbl(ms) + 4294967296#
    End If
End Function

'================================================
' Ui_Reset
'================================================
Public Sub Ui_Reset()
    Dim p As Long
    Dim i As Long
    gUiPageCount = 0
    gUiPage = 0
    gUiOpen = False
    gUiTitle = "Retro UI"
    For p = 0 To 11
        gUiPageKey(p) = ""
        gUiPageTitle(p) = ""
        gUiPageTab(p) = ""
        gUiPageItems(p) = 0
        gUiSel(p) = 0
        gUiScroll(p) = 0
        For i = 0 To 47
            gUiItemKind(p, i) = UI_ITEM_INFO
            gUiItemKey(p, i) = ""
            gUiItemLabel(p, i) = ""
            gUiItemValue(p, i) = ""
            gUiItemHelp(p, i) = ""
            gUiItemIcon(p, i) = -1
            gUiItemEnabled(p, i) = False
        Next i
    Next p
    mReqHead = 0: mReqTail = 0: mReqCount = 0
    For i = 0 To 13
        mHeld(i) = False
        mNextRepeat(i) = 0
    Next i
    mNotifyActive = False
    mNotifyText = ""
    mNotifyKind = UI_NOTIFY_INFO
    mNotifyUntil = 0
    Ui_HudReset
    zUiCore_LastNow = 0
    mCaptureActive = False
    mCaptureLabel = ""
    mCaptureCurrent = ""
    mCapturePrompt = ""
    gUiHasBackdrop = False
    Ui_ResetFooterScroll
    UiOsd_Reset
End Sub

'================================================
' Ui_NowMs
'================================================
Public Function Ui_NowMs() As Long
    Ui_NowMs = zUiCore_LastNow
End Function

'================================================
' Ui_SetTitle
'================================================
Public Sub Ui_SetTitle(ByVal title As String)
    gUiTitle = title
End Sub

'================================================
' Ui_AddPage
'================================================
Public Function Ui_AddPage(ByVal key As String, ByVal title As String, ByVal tabLabel As String) As Long
    Dim p As Long
    If gUiPageCount >= UI_MAX_PAGES Then Exit Function
    p = gUiPageCount
    gUiPageKey(p) = key
    gUiPageTitle(p) = title
    gUiPageTab(p) = tabLabel
    gUiPageItems(p) = 0
    gUiSel(p) = 0
    gUiScroll(p) = 0
    gUiPageCount = gUiPageCount + 1
    Ui_AddPage = p
End Function

'================================================
' Ui_AddItem
'================================================
Public Function Ui_AddItem(ByVal pageIdx As Long, ByVal kind As Long, ByVal key As String, ByVal label As String, ByVal value As String, ByVal help As String, ByVal iconId As Long, ByVal enabled As Boolean) As Long
    Dim i As Long
    If pageIdx < 0 Or pageIdx >= gUiPageCount Then Exit Function
    If kind < UI_ITEM_ACTION Or kind > UI_ITEM_SEPARATOR Then kind = UI_ITEM_INFO
    i = gUiPageItems(pageIdx)
    If i >= UI_MAX_ITEMS Then Exit Function
    gUiItemKind(pageIdx, i) = kind
    gUiItemKey(pageIdx, i) = key
    gUiItemLabel(pageIdx, i) = label
    gUiItemValue(pageIdx, i) = value
    gUiItemHelp(pageIdx, i) = help
    gUiItemIcon(pageIdx, i) = iconId
    If kind = UI_ITEM_SEPARATOR Then enabled = False
    gUiItemEnabled(pageIdx, i) = enabled
    gUiPageItems(pageIdx) = i + 1
    Ui_AddItem = i
End Function

'================================================
' Ui_FindPage
'================================================
Public Function Ui_FindPage(ByVal key As String) As Long
    Dim p As Long
    For p = 0 To gUiPageCount - 1
        If StrComp(gUiPageKey(p), key, vbTextCompare) = 0 Then Ui_FindPage = p: Exit Function
    Next p
    Ui_FindPage = -1
End Function

'================================================
' Ui_FindItem
'================================================
Public Function Ui_FindItem(ByVal pageIdx As Long, ByVal key As String) As Long
    Dim i As Long
    If pageIdx < 0 Or pageIdx >= gUiPageCount Then Ui_FindItem = -1: Exit Function
    For i = 0 To gUiPageItems(pageIdx) - 1
        If StrComp(gUiItemKey(pageIdx, i), key, vbTextCompare) = 0 Then Ui_FindItem = i: Exit Function
    Next i
    Ui_FindItem = -1
End Function

'================================================
' Ui_SetItemValue
'================================================
Public Sub Ui_SetItemValue(ByVal pageIdx As Long, ByVal itemIdx As Long, ByVal value As String)
    If pageIdx < 0 Or pageIdx >= gUiPageCount Then Exit Sub
    If itemIdx < 0 Or itemIdx >= gUiPageItems(pageIdx) Then Exit Sub
    gUiItemValue(pageIdx, itemIdx) = value
End Sub

'================================================
' Ui_SetItemEnabled
'================================================
Public Sub Ui_SetItemEnabled(ByVal pageIdx As Long, ByVal itemIdx As Long, ByVal enabled As Boolean)
    If pageIdx < 0 Or pageIdx >= gUiPageCount Then Exit Sub
    If itemIdx < 0 Or itemIdx >= gUiPageItems(pageIdx) Then Exit Sub
    If gUiItemKind(pageIdx, itemIdx) = UI_ITEM_SEPARATOR Then enabled = False
    gUiItemEnabled(pageIdx, itemIdx) = enabled
End Sub

'================================================
' Ui_GetPageIndex
'================================================
Public Function Ui_GetPageIndex() As Long
    Ui_GetPageIndex = gUiPage
End Function

'================================================
' Ui_GetItemKey
'================================================
Public Function Ui_GetItemKey(ByVal pageIdx As Long, ByVal itemIdx As Long) As String
    If pageIdx < 0 Or pageIdx >= gUiPageCount Then Exit Function
    If itemIdx < 0 Or itemIdx >= gUiPageItems(pageIdx) Then Exit Function
    Ui_GetItemKey = gUiItemKey(pageIdx, itemIdx)
End Function

'================================================
' Ui_IsOpen
'================================================
Public Function Ui_IsOpen() As Boolean
    Ui_IsOpen = gUiOpen
End Function

'================================================
' Ui_Open
'================================================
Public Sub Ui_Open()
    Dim i As Long
    If gUiOpen Then Exit Sub
    gUiOpen = True
    Ui_ResetFooterScroll
    mReqHead = 0: mReqTail = 0: mReqCount = 0
    For i = 0 To 13
        mHeld(i) = False
        mNextRepeat(i) = 0
    Next i
    If gUiPageCount > 0 Then
        If gUiPage < 0 Or gUiPage >= gUiPageCount Then gUiPage = 0
        Ui_NormalizePage gUiPage
    End If
End Sub

'================================================
' Ui_Close
'================================================
Public Sub Ui_Close()
    gUiOpen = False
    Ui_ResetFooterScroll
    Ui_EndKeyCapture
    Ui_ResetInput
End Sub

'================================================
' Ui_BeginKeyCapture
'================================================
Public Sub Ui_BeginKeyCapture(ByVal label As String, ByVal currentValue As String)
    Ui_ResetInput
    mCaptureActive = True
    mCaptureLabel = label
    mCaptureCurrent = currentValue
    mCapturePrompt = "Press a key"
End Sub

'================================================
' Ui_BeginActionCapture
'================================================
Public Sub Ui_BeginActionCapture(ByVal label As String, ByVal currentValue As String)
    Ui_ResetInput
    mCaptureActive = True
    mCaptureLabel = label
    mCaptureCurrent = currentValue
    mCapturePrompt = "Press a key or pad button"
End Sub

'================================================
' Ui_EndKeyCapture
'================================================
Public Sub Ui_EndKeyCapture()
    mCaptureActive = False
    mCaptureLabel = ""
    mCaptureCurrent = ""
    mCapturePrompt = ""
End Sub

'================================================
' Ui_IsCapturing
'================================================
Public Function Ui_IsCapturing() As Boolean
    Ui_IsCapturing = mCaptureActive
End Function

'================================================
' Ui_CapturePrompt
'================================================
Public Function Ui_CapturePrompt() As String
    If Len(mCapturePrompt) > 0 Then
        Ui_CapturePrompt = mCapturePrompt
    Else
        Ui_CapturePrompt = "Press a key"
    End If
End Function

'================================================
' Ui_CaptureLabel
'================================================
Public Function Ui_CaptureLabel() As String
    Ui_CaptureLabel = mCaptureLabel
End Function

'================================================
' Ui_CaptureCurrent
'================================================
Public Function Ui_CaptureCurrent() As String
    Ui_CaptureCurrent = mCaptureCurrent
End Function

'================================================
' Ui_ResetInput
'================================================
Public Sub Ui_ResetInput()
    Dim i As Long
    For i = 0 To 13
        mHeld(i) = False
        mNextRepeat(i) = 0
    Next i
End Sub

'================================================
' Ui_GotoPage
'================================================
Public Sub Ui_GotoPage(ByVal pageIdx As Long)
    If pageIdx < 0 Or pageIdx >= gUiPageCount Then Exit Sub
    gUiPage = pageIdx
    Ui_NormalizePage gUiPage
    Ui_PushRequest UI_REQ_PAGE, gUiPage, -1, gUiPage
End Sub

'================================================
' Ui_GotoPageByKey
'================================================
Public Sub Ui_GotoPageByKey(ByVal key As String)
    Dim p As Long
    p = Ui_FindPage(key)
    If p >= 0 Then Ui_GotoPage p
End Sub

'================================================
' Ui_Input
'================================================
Public Function Ui_Input(ByVal action As Long, ByVal pressed As Boolean, ByVal nowMs As Long) As Boolean
    zUiCore_LastNow = nowMs
    Ui_NotifyTick nowMs
    If action <= UI_ACT_NONE Or action >= UI_ACT_COUNT Then Exit Function
    If Not gUiOpen Then Exit Function
    If action = UI_ACT_TAB_PREV Or action = UI_ACT_TAB_NEXT Then
        If pressed Then Ui_ExecAction action
        Ui_Input = True
        Exit Function
    End If
    If Not pressed Then
        mHeld(action) = False
        Ui_Input = True
        Exit Function
    End If
    If mHeld(action) Then
        Ui_Input = True
        Exit Function
    End If
    mHeld(action) = True
    If Ui_Repeatable(action) Then mNextRepeat(action) = UiUnsignedNow(nowMs) + CDbl(UI_REPEAT_DELAY)
    Ui_ExecAction action
    Ui_Input = True
End Function

'================================================
' Ui_Tick
'================================================
Public Sub Ui_Tick(ByVal nowMs As Long)
    Dim a As Long
    zUiCore_LastNow = nowMs
    Ui_NotifyTick nowMs
    If Not gUiOpen Then Exit Sub
    For a = 1 To UI_ACT_COUNT - 1
        If mHeld(a) And Ui_Repeatable(a) Then
            If UiUnsignedNow(nowMs) >= mNextRepeat(a) Then
                mNextRepeat(a) = UiUnsignedNow(nowMs) + CDbl(UI_REPEAT_RATE)
                Ui_ExecAction a
            End If
        End If
    Next a
End Sub

'================================================
' Ui_Notify
'================================================
Public Sub Ui_Notify(ByVal msg As String, ByVal kind As Long, ByVal nowMs As Long, Optional ByVal durationMs As Long = 1800)
    zUiCore_LastNow = nowMs
    If Len(msg) = 0 Then Exit Sub
    mNotifyActive = True
    mNotifyText = msg
    If kind < 0 Or kind >= UI_NOTIFY_KIND_COUNT Then kind = UI_NOTIFY_INFO
    mNotifyKind = kind
    If durationMs < 200 Then durationMs = 200
    If durationMs > 3600000 Then durationMs = 3600000
    mNotifyUntil = UiUnsignedNow(nowMs) + CDbl(durationMs)
End Sub

'================================================
' Ui_NotifyClear
'================================================
Public Sub Ui_NotifyClear()
    mNotifyActive = False
    mNotifyText = ""
    mNotifyKind = UI_NOTIFY_INFO
    mNotifyUntil = 0
End Sub

'================================================
' Ui_NotifyTick
'================================================
Public Sub Ui_NotifyTick(ByVal nowMs As Long)
    zUiCore_LastNow = nowMs
    If mNotifyActive Then
        If UiUnsignedNow(nowMs) >= mNotifyUntil Then Ui_NotifyClear
    End If
End Sub

'================================================
' Ui_NotifyActive
'================================================
Public Function Ui_NotifyActive() As Boolean
    Ui_NotifyActive = mNotifyActive
End Function

'================================================
' Ui_NotifyText
'================================================
Public Function Ui_NotifyText() As String
    If Not mNotifyActive Then Exit Function
    Ui_NotifyText = mNotifyText
End Function

'================================================
' Ui_NotifyKind
'================================================
Public Function Ui_NotifyKind() As Long
    If Not mNotifyActive Then Exit Function
    Ui_NotifyKind = mNotifyKind
End Function

'================================================
' Ui_NotifyTimeLeft
'================================================
Public Function Ui_NotifyTimeLeft(ByVal nowMs As Long) As Long
    Dim left As Double
    Ui_NotifyTick nowMs
    If Not mNotifyActive Then Exit Function
    left = mNotifyUntil - UiUnsignedNow(nowMs)
    If left < 1# Then left = 1#
    If left > 2147483647# Then left = 2147483647#
    Ui_NotifyTimeLeft = CLng(left)
End Function

'================================================
' Ui_ToastText
'================================================
Public Function Ui_ToastText() As String
    Ui_NotifyTick zUiCore_LastNow
    Ui_ToastText = Ui_NotifyText()
End Function

'================================================
' Ui_HudReset
'================================================
Public Sub Ui_HudReset()
    zUiCore_HudEnabled = False
    zUiCore_HudCorner = UI_HUD_TL
    zUiCore_HudMode = UI_HUD_MODE_CLEAR
    mHudLine(0) = ""
    mHudLine(1) = ""
    mHudLine(2) = ""
    mHudLine(3) = ""
End Sub

'================================================
' Ui_HudSetEnabled
'================================================
Public Sub Ui_HudSetEnabled(ByVal enabled As Boolean)
    zUiCore_HudEnabled = enabled
End Sub

'================================================
' Ui_HudEnabled
'================================================
Public Function Ui_HudEnabled() As Boolean
    Ui_HudEnabled = zUiCore_HudEnabled
End Function

'================================================
' Ui_HudSetCorner
'================================================
Public Sub Ui_HudSetCorner(ByVal corner As Long)
    If corner < 0 Or corner >= UI_HUD_CORNER_COUNT Then corner = UI_HUD_TL
    zUiCore_HudCorner = corner
End Sub

'================================================
' Ui_HudCorner
'================================================
Public Function Ui_HudCorner() As Long
    Ui_HudCorner = zUiCore_HudCorner
End Function

'================================================
' Ui_HudSetMode
'================================================
Public Sub Ui_HudSetMode(ByVal mode As Long)
    If mode < 0 Or mode >= UI_HUD_MODE_COUNT Then mode = UI_HUD_MODE_CLEAR
    zUiCore_HudMode = mode
End Sub

'================================================
' Ui_HudMode
'================================================
Public Function Ui_HudMode() As Long
    Ui_HudMode = zUiCore_HudMode
End Function

'================================================
' Ui_HudClearLines
'================================================
Public Sub Ui_HudClearLines()
    Dim i As Long
    For i = 0 To 3: mHudLine(i) = "": Next i
End Sub

'================================================
' Ui_HudSetLine
'================================================
Public Sub Ui_HudSetLine(ByVal Index As Long, ByVal Text As String)
    If Index < 0 Or Index > 3 Then Exit Sub
    mHudLine(Index) = Text
End Sub

'================================================
' Ui_HudLine
'================================================
Public Function Ui_HudLine(ByVal Index As Long) As String
    If Index < 0 Or Index > 3 Then Exit Function
    Ui_HudLine = mHudLine(Index)
End Function

'================================================
' Ui_HudLineCount
'================================================
Public Function Ui_HudLineCount() As Long
    Dim i As Long
    Dim n As Long
    For i = 0 To 3
        If Len(mHudLine(i)) > 0 Then n = i + 1
    Next i
    Ui_HudLineCount = n
End Function

'================================================
' Ui_NextRequest
'================================================
Public Function Ui_NextRequest(ByRef reqKind As Long, ByRef pageIdx As Long, ByRef itemIdx As Long, ByRef direction As Long) As Boolean
    If mReqCount <= 0 Then Exit Function
    reqKind = mReqKind(mReqHead)
    pageIdx = mReqPage(mReqHead)
    itemIdx = mReqItem(mReqHead)
    direction = mReqDir(mReqHead)
    mReqHead = (mReqHead + 1) Mod UI_REQ_MAX
    mReqCount = mReqCount - 1
    Ui_NextRequest = True
End Function

'================================================
' Ui_Repeatable
'================================================
Private Function Ui_Repeatable(ByVal action As Long) As Boolean
    Select Case action
    Case UI_ACT_UP, UI_ACT_DOWN, UI_ACT_LEFT, UI_ACT_RIGHT
        Ui_Repeatable = True
    End Select
End Function

'================================================
' Ui_PushRequest
'================================================
Private Sub Ui_PushRequest(ByVal reqKind As Long, ByVal pageIdx As Long, ByVal itemIdx As Long, ByVal direction As Long)
    If mReqCount >= UI_REQ_MAX Then Exit Sub
    mReqKind(mReqTail) = reqKind
    mReqPage(mReqTail) = pageIdx
    mReqItem(mReqTail) = itemIdx
    mReqDir(mReqTail) = direction
    mReqTail = (mReqTail + 1) Mod UI_REQ_MAX
    mReqCount = mReqCount + 1
End Sub

'================================================
' Ui_ExecAction
'================================================
Private Sub Ui_ExecAction(ByVal action As Long)
    Dim p As Long
    Dim i As Long
    Dim k As Long
    If gUiPageCount <= 0 Then Exit Sub
    If gUiPage < 0 Or gUiPage >= gUiPageCount Then gUiPage = 0
    Select Case action
    Case UI_ACT_TAB_PREV
        Ui_ChangeTab -1
    Case UI_ACT_TAB_NEXT
        Ui_ChangeTab 1
    Case UI_ACT_UP
        Ui_MoveSel -1
    Case UI_ACT_DOWN
        Ui_MoveSel 1
    Case UI_ACT_PAGE_UP
        Ui_MoveSel -UI_VISIBLE_ROWS
    Case UI_ACT_PAGE_DOWN
        Ui_MoveSel UI_VISIBLE_ROWS
    Case UI_ACT_HOME
        Ui_SelectBound True
    Case UI_ACT_END
        Ui_SelectBound False
    Case UI_ACT_LEFT, UI_ACT_RIGHT
        p = gUiPage
        i = gUiSel(p)
        If i < 0 Or i >= gUiPageItems(p) Then Exit Sub
        If Not gUiItemEnabled(p, i) Then Exit Sub
        k = gUiItemKind(p, i)
        If k = UI_ITEM_TOGGLE Or k = UI_ITEM_CHOICE Or k = UI_ITEM_RANGE Then
            If action = UI_ACT_LEFT Then Ui_PushRequest UI_REQ_CHANGE, p, i, -1 Else Ui_PushRequest UI_REQ_CHANGE, p, i, 1
        End If
    Case UI_ACT_CONFIRM
        p = gUiPage
        i = gUiSel(p)
        If i < 0 Or i >= gUiPageItems(p) Then Exit Sub
        If gUiItemEnabled(p, i) Then
            If gUiItemKind(p, i) <> UI_ITEM_INFO And gUiItemKind(p, i) <> UI_ITEM_SEPARATOR Then Ui_PushRequest UI_REQ_ACTIVATE, p, i, 0
        End If
    Case UI_ACT_BACK
        Ui_Close
    End Select
End Sub

'================================================
' Ui_ChangeTab
'================================================
Private Sub Ui_ChangeTab(ByVal delta As Long)
    Dim n     As Long
    Dim p     As Long
    Dim tries As Long
    n = gUiPageCount
    If n <= 1 Then Exit Sub
    p = gUiPage
    If p < 0 Or p >= n Then p = 0
    For tries = 1 To n
        p = (p + delta + n) Mod n
        If gUiPageItems(p) > 0 Then
            gUiPage = p
            Ui_NormalizePage p
            Ui_PushRequest UI_REQ_PAGE, p, -1, p
            Exit Sub
        End If
    Next tries
End Sub

'================================================
' Ui_NormalizePage
'================================================
Private Sub Ui_NormalizePage(ByVal p As Long)
    Dim total As Long
    Dim i     As Long
    If p < 0 Or p >= gUiPageCount Then Exit Sub
    total = gUiPageItems(p)
    If total <= 0 Then
        gUiSel(p) = 0
        gUiScroll(p) = 0
        Exit Sub
    End If
    i = gUiSel(p)
    If i < 0 Or i >= total Then i = 0
    If Not gUiItemEnabled(p, i) Then
        i = Ui_FirstEnabledFrom(p, 0)
        If i < 0 Then i = 0
    End If
    gUiSel(p) = i
    Ui_EnsureVisible p
End Sub

'================================================
' Ui_FirstEnabledFrom
'================================================
Private Function Ui_FirstEnabledFrom(ByVal p As Long, ByVal startIdx As Long) As Long
    Dim i     As Long
    Dim total As Long
    total = gUiPageItems(p)
    For i = startIdx To total - 1
        If gUiItemEnabled(p, i) Then Ui_FirstEnabledFrom = i: Exit Function
    Next i
    Ui_FirstEnabledFrom = -1
End Function

'================================================
' Ui_MoveSel
'================================================
Private Sub Ui_MoveSel(ByVal delta As Long)
    Dim p     As Long
    Dim total As Long
    Dim idx   As Long
    Dim tries As Long
    p = gUiPage
    If p < 0 Or p >= gUiPageCount Then Exit Sub
    total = gUiPageItems(p)
    If total <= 0 Then Exit Sub
    idx = gUiSel(p)
    For tries = 1 To total
        idx = idx + delta
        If idx >= total Then
            Do While idx >= total: idx = idx - total: Loop
        End If
        If idx < 0 Then
            Do While idx < 0: idx = idx + total: Loop
        End If
        If gUiItemEnabled(p, idx) Then
            gUiSel(p) = idx
            Ui_EnsureVisible p
            Exit Sub
        End If
    Next tries
End Sub

'================================================
' Ui_SelectBound
'================================================
Private Sub Ui_SelectBound(ByVal first As Boolean)
    Dim p     As Long
    Dim total As Long
    Dim i     As Long
    p = gUiPage
    If p < 0 Or p >= gUiPageCount Then Exit Sub
    total = gUiPageItems(p)
    If total <= 0 Then Exit Sub
    If first Then
        For i = 0 To total - 1
            If gUiItemEnabled(p, i) Then gUiSel(p) = i: Ui_EnsureVisible p: Exit Sub
        Next i
    Else
        For i = total - 1 To 0 Step -1
            If gUiItemEnabled(p, i) Then gUiSel(p) = i: Ui_EnsureVisible p: Exit Sub
        Next i
    End If
End Sub

'================================================
' Ui_EnsureVisible
'================================================
Private Sub Ui_EnsureVisible(ByVal p As Long)
    Dim total As Long
    Dim s     As Long
    Dim sc    As Long
    Dim mx    As Long
    If p < 0 Or p >= gUiPageCount Then Exit Sub
    total = gUiPageItems(p)
    s = gUiSel(p)
    sc = gUiScroll(p)
    If s < sc Then sc = s
    If s >= sc + UI_VISIBLE_ROWS Then sc = s - UI_VISIBLE_ROWS + 1
    mx = total - UI_VISIBLE_ROWS
    If mx < 0 Then mx = 0
    If sc > mx Then sc = mx
    If sc < 0 Then sc = 0
    gUiScroll(p) = sc
End Sub

'================================================
' Ui_ResetFooterScroll
'================================================
Public Sub Ui_ResetFooterScroll()
    mFooterText = ""
    mFooterStart = 0
End Sub

'================================================
' Ui_Render
'================================================
Public Sub Ui_Render()
    Dim i As Long
    UiThemeInit
    If gUiHasBackdrop Then
        For i = 0 To UI_PIXELS - 1
            gUiPix(i) = gUiBackdrop(i)
        Next i
    Else
        UiDrawBackground
    End If
    UiDrawHeader
    UiDrawPanel
    UiDrawFooter
    UiDrawTabs
    If Ui_IsCapturing() Then UiDrawCaptureModal
End Sub

'================================================
' UiDrawBackground
'================================================
Private Sub UiDrawBackground()
    Dim x As Long
    Dim y As Long
    FillRect 0, 0, UI_W, UI_H, UI_COL_BG
    For y = 4 To UI_H - 1 Step 8
        For x = 4 To UI_W - 1 Step 8
            gUiPix(y * UI_W + x) = UI_COL_BG2
        Next x
    Next y
End Sub

'================================================
' UiDrawHeader
'================================================
Private Sub UiDrawHeader()
    Dim s     As String
    Dim iconY As Long
    Dim textY As Long
    FillRect 0, 0, UI_W, UI_HEADER_H, UI_COL_HEADER
    HLine 0, UI_HEADER_H - 1, UI_W, &H24242F
    iconY = (UI_HEADER_H - 10) \ 2
    textY = (UI_HEADER_H - 8) \ 2
    DrawIcon UI_ICON_MONITOR, 8, iconY, UI_COL_TITLE
    s = gUiTitle
    If Len(s) > (UI_W - 28) \ 8 Then s = left$(s, (UI_W - 28) \ 8)
    UiDrawText 20, textY, s, UI_COL_TITLE
End Sub

'================================================
' UiDrawPanel
'================================================
Private Sub UiDrawPanel()
    Dim p          As Long
    Dim total      As Long
    Dim sc         As Long
    Dim r          As Long
    Dim idx        As Long
    Dim slotY      As Long
    Dim selected   As Boolean
    Dim enabled    As Boolean
    Dim kind       As Long
    Dim iconId     As Long
    Dim label      As String
    Dim value      As String
    Dim valueRight As Long
    Dim labelX     As Long
    Dim labelMax   As Long
    Dim valueWidth As Long
    Dim colLabel   As Long
    Dim colValue   As Long
    Dim colIcon    As Long
    Dim x0         As Long
    Dim w0         As Long
    Dim selH       As Long
    Dim iconY      As Long
    Dim textY      As Long
    Dim trackY     As Long
    Dim trackH     As Long
    Dim thumbH     As Long
    Dim thumbY     As Long
    Dim maxScroll  As Long
    Dim pct        As Long
    Dim fillW      As Long
    Dim knobX      As Long
    Dim toggleX    As Long
    Dim sliderX    As Long
    Dim sliderW    As Long
    Dim scrollX    As Long
    Dim rightEdge  As Long
    FillRect UI_PANEL_X, UI_PANEL_Y, UI_PANEL_W, UI_PANEL_H, UI_COL_BORDER
    FillRect UI_PANEL_X + 1, UI_PANEL_Y + 1, UI_PANEL_W - 2, UI_PANEL_H - 2, UI_COL_PANEL
    FillRect 16, UI_PANEL_HEADER_Y, 3, 8, UI_COL_ACCENT
    If gUiPageCount > 0 And gUiPage >= 0 And gUiPage < gUiPageCount Then
        label = gUiPageTitle(gUiPage)
        If Len(label) > (UI_W - 36) \ 8 Then label = left$(label, (UI_W - 36) \ 8)
        UiDrawText 24, UI_PANEL_HEADER_Y, label, UI_COL_WHITE
    End If
    HLine UI_PANEL_X + 6, UI_PANEL_LINE_Y, UI_PANEL_W - 12, UI_COL_LINE
    p = gUiPage
    If p < 0 Or p >= gUiPageCount Then Exit Sub
    total = gUiPageItems(p)
    sc = gUiScroll(p)
    If total <= 0 Then
        UiDrawTextCentered UI_W \ 2, UI_PANEL_Y + UI_PANEL_H \ 2 - 4, "Empty", UI_COL_MUTED
        Exit Sub
    End If
    x0 = UI_LIST_X: w0 = UI_LIST_W
    rightEdge = UI_LIST_X + UI_LIST_W - 8
    toggleX = rightEdge - 24
    sliderX = 142: sliderW = 114
    scrollX = UI_LIST_X + UI_LIST_W
    selH = UI_ROW_H - 2
    iconY = (selH - 10) \ 2
    textY = (selH - 8) \ 2
    For r = 0 To UI_VISIBLE_ROWS - 1
        idx = sc + r
        If idx >= total Then Exit For
        slotY = UI_LIST_Y + r * UI_ROW_H
        selected = (idx = gUiSel(p))
        enabled = gUiItemEnabled(p, idx)
        kind = gUiItemKind(p, idx)
        If kind = UI_ITEM_SEPARATOR Then
            HLine x0 + 4, slotY + (selH \ 2), w0 - 8, UI_COL_LINE
        Else
        iconId = gUiItemIcon(p, idx)
        If selected Then
            RoundedRect x0, slotY, w0, selH, 3, UI_COL_SELECT, UI_COL_SELECT_EDGE
            FillRect x0, slotY + 3, 3, selH - 6, UI_COL_ACCENT
        End If
        If Not enabled Then
            colIcon = UI_COL_DIM
            colLabel = UI_COL_DIM
            colValue = UI_COL_DIM
        ElseIf selected Then
            colIcon = UI_COL_ACCENT
            colLabel = UI_COL_WHITE
            colValue = UI_COL_ACCENT2
        Else
            colIcon = UI_COL_ICON_OFF
            colLabel = UI_COL_TEXT
            If kind = UI_ITEM_INFO Then colValue = UI_COL_MUTED Else colValue = UI_COL_ACCENT2
        End If
        If iconId >= 0 Then DrawIcon iconId, 18, slotY + iconY, colIcon
        label = gUiItemLabel(p, idx)
        value = gUiItemValue(p, idx)
        labelX = 34
        If kind = UI_ITEM_TOGGLE And (StrComp(value, "ON", vbTextCompare) = 0 Or StrComp(value, "OFF", vbTextCompare) = 0) Then
            If Not enabled Then
                RoundedRect toggleX, slotY + iconY, 24, 10, 5, UI_COL_DIM, UI_COL_DIM
                RoundedRect toggleX + 2, slotY + iconY + 1, 8, 8, 4, UI_COL_PANEL, UI_COL_PANEL
            ElseIf StrComp(value, "ON", vbTextCompare) = 0 Then
                RoundedRect toggleX, slotY + iconY, 24, 10, 5, UI_COL_ACCENT, UI_COL_ACCENT
                RoundedRect toggleX + 12, slotY + iconY + 1, 8, 8, 4, UI_COL_WHITE, UI_COL_WHITE
            Else
                RoundedRect toggleX, slotY + iconY, 24, 10, 5, UI_COL_SWITCH_OFF, UI_COL_SWITCH_OFF
                RoundedRect toggleX + 2, slotY + iconY + 1, 8, 8, 4, UI_COL_SWITCH_KNOB, UI_COL_SWITCH_KNOB
            End If
            labelMax = (toggleX - 6 - labelX) \ 8
        ElseIf kind = UI_ITEM_RANGE Then
            If InStr(value, "%") > 0 Then
                pct = CLng(val(value))
                If pct < 0 Then pct = 0
                If pct > 100 Then pct = 100
            Else
                pct = CLng(val(value))
                If pct < 0 Then pct = 0
                If pct > 255 Then pct = 255
                pct = (pct * 100 + 127) \ 255
            End If
            RoundedRect sliderX, slotY + (selH - 4) \ 2, sliderW, 4, 2, UI_COL_SWITCH_OFF, UI_COL_SWITCH_OFF
            fillW = CLng(sliderW * pct / 100)
            If fillW > 2 Then
                If Not enabled Then
                    RoundedRect sliderX, slotY + (selH - 4) \ 2, fillW, 4, 2, UI_COL_DIM, UI_COL_DIM
                Else
                    RoundedRect sliderX, slotY + (selH - 4) \ 2, fillW, 4, 2, UI_COL_ACCENT, UI_COL_ACCENT
                End If
            End If
            knobX = sliderX + fillW - 4
            If knobX < sliderX Then knobX = sliderX
            If Not enabled Then
                RoundedRect knobX, slotY + (selH - 8) \ 2, 8, 8, 4, UI_COL_DIM, UI_COL_DIM
            Else
                RoundedRect knobX, slotY + (selH - 8) \ 2, 8, 8, 4, UI_COL_WHITE, UI_COL_WHITE
            End If
            If Len(value) > 6 Then value = left$(value, 6)
            UiDrawTextRight rightEdge, slotY + textY, value, colValue
            labelMax = (sliderX - 6 - labelX) \ 8
        Else
            If Len(value) > 0 Then
                valueWidth = Len(value) * 8
                valueRight = rightEdge
                labelMax = (valueRight - 6 - labelX - valueWidth) \ 8
                UiDrawTextRight valueRight, slotY + textY, value, colValue
            Else
                labelMax = (rightEdge - 6 - labelX) \ 8
            End If
        End If
        If labelMax < 0 Then labelMax = 0
        If Len(label) > labelMax Then label = left$(label, labelMax)
        If Len(label) > 0 Then UiDrawText labelX, slotY + textY, label, colLabel
        End If
    Next r
    If total > UI_VISIBLE_ROWS Then
        trackY = UI_LIST_Y
        trackH = UI_VISIBLE_ROWS * UI_ROW_H
        FillRect scrollX, trackY, 2, trackH, UI_COL_LINE
        thumbH = (UI_VISIBLE_ROWS * trackH) \ total
        If thumbH < 10 Then thumbH = 10
        maxScroll = total - UI_VISIBLE_ROWS
        If maxScroll < 1 Then maxScroll = 1
        thumbY = trackY + ((sc * (trackH - thumbH)) \ maxScroll)
        FillRect scrollX, thumbY, 2, thumbH, UI_COL_ACCENT
    End If
End Sub

'================================================
' UiDrawFooter
'================================================
Private Sub UiDrawFooter()
    Dim help      As String
    Dim col       As Long
    Dim p         As Long
    Dim i         As Long
    Dim maxOff    As Long
    Dim off       As Long
    Dim now       As Long
    Dim elapsed   As Long
    Dim d         As Double
    Dim scrollDur As Long
    Dim period    As Long
    Dim t         As Long
    p = gUiPage
    help = Ui_ToastText()
    If Len(help) > 0 Then
        col = UI_COL_ACCENT2
    Else
        If p >= 0 And p < gUiPageCount Then
            i = gUiSel(p)
            If i >= 0 And i < gUiPageItems(p) Then help = gUiItemHelp(p, i)
        End If
        col = UI_COL_HELP
    End If
    If Len(help) > UI_HELP_CHARS Then
        If help <> mFooterText Then
            mFooterText = help
            mFooterStart = Ui_NowMs()
        End If
        now = Ui_NowMs()
        d = CDbl(now) - CDbl(mFooterStart)
        If d < 0# Then
            mFooterStart = now
            elapsed = 0
        Else
            If d > 2147483647# Then d = 2147483647#
            elapsed = CLng(d)
        End If
        maxOff = Len(help) - UI_HELP_CHARS
        scrollDur = maxOff * UI_FOOTER_STEP_MS
        period = UI_FOOTER_DELAY_MS + scrollDur + UI_FOOTER_HOLD_MS
        If period < 1 Then period = 1
        t = elapsed Mod period
        If t < UI_FOOTER_DELAY_MS Then
            off = 0
        ElseIf t < UI_FOOTER_DELAY_MS + scrollDur Then
            off = (t - UI_FOOTER_DELAY_MS) \ UI_FOOTER_STEP_MS
        Else
            off = maxOff
        End If
        If off < 0 Then off = 0
        If off > maxOff Then off = maxOff
        help = Mid$(help, off + 1, UI_HELP_CHARS)
    ElseIf Len(mFooterText) > 0 Then
        Ui_ResetFooterScroll
    End If
    FillRect UI_HELP_X - 6, UI_HELP_Y + 4, 2, 2, UI_COL_ACCENT
    If Len(help) > 0 Then UiDrawText UI_HELP_X, UI_HELP_Y, help, col
End Sub

'================================================
' UiDrawTabs
'================================================
Private Sub UiDrawTabs()
    Dim count           As Long
    Dim active          As Long
    Dim p               As Long
    Dim widths(0 To 11) As Long
    Dim xpos(0 To 11)   As Long
    Dim lbl             As String
    Dim total           As Long
    Dim first           As Long
    Dim last            As Long
    Dim span            As Long
    Dim startX          As Long
    Dim x               As Long
    Dim w               As Long
    Dim tx              As Long
    Dim maxTabsW        As Long
    Dim maxSpan         As Long
    Dim tyOn            As Long
    Dim tyOff           As Long
    count = gUiPageCount
    If count <= 0 Then Exit Sub
    active = gUiPage
    If active < 0 Or active >= count Then active = 0
    maxTabsW = UI_W - 8
    maxSpan = UI_W - 8
    tyOn = UI_TAB_TOP_ON + (UI_TAB_BOTTOM - UI_TAB_TOP_ON + 1 - 8) \ 2
    tyOff = UI_TAB_TOP_OFF + (UI_TAB_BOTTOM - UI_TAB_TOP_OFF + 1 - 8) \ 2
    total = 0
    For p = 0 To count - 1
        lbl = gUiPageTab(p)
        If Len(lbl) > 6 Then lbl = left$(lbl, 6)
        widths(p) = Len(lbl) * 8 + 14
        If widths(p) < 30 Then widths(p) = 30
        total = total + widths(p)
    Next p
    total = total - (count - 1)
    If total > maxTabsW Then
        total = 0
        For p = 0 To count - 1
            lbl = gUiPageTab(p)
            If Len(lbl) > 6 Then lbl = left$(lbl, 6)
            widths(p) = Len(lbl) * 8 + 8
            If widths(p) < 28 Then widths(p) = 28
            total = total + widths(p)
        Next p
        total = total - (count - 1)
    End If
    first = 0: last = count - 1
    If total <= maxTabsW Then
        startX = (UI_W - total) \ 2
    Else
        first = active: last = active: span = widths(active)
        Do While first > 0
            If span + widths(first - 1) - 1 <= maxSpan Then
                first = first - 1
                span = span + widths(first) - 1
            Else
                Exit Do
            End If
        Loop
        Do While last < count - 1
            If span + widths(last + 1) - 1 <= maxSpan Then
                last = last + 1
                span = span + widths(last) - 1
            Else
                Exit Do
            End If
        Loop
        startX = 14
        If first > 0 Then UiDrawText 4, tyOff, "<", UI_COL_TAB_OFF
        If last < count - 1 Then UiDrawText UI_W - 12, tyOff, ">", UI_COL_TAB_OFF
    End If
    x = startX
    For p = first To last
        xpos(p) = x
        x = x + widths(p) - 1
    Next p
    For p = first To last
        If p <> active Then UiDrawTabShape xpos(p), widths(p), False
    Next p
    UiDrawTabShape xpos(active), widths(active), True
    For p = first To last
        lbl = gUiPageTab(p)
        If Len(lbl) > 6 Then lbl = left$(lbl, 6)
        x = xpos(p): w = widths(p)
        tx = x + (w - Len(lbl) * 8) \ 2
        If p = active Then
            UiDrawText tx, tyOn, lbl, UI_COL_TAB_ON
        Else
            UiDrawText tx, tyOff, lbl, UI_COL_TAB_OFF
        End If
    Next p
End Sub

'================================================
' UiDrawTabShape
'================================================
Private Sub UiDrawTabShape(ByVal x As Long, ByVal w As Long, ByVal active As Boolean)
    Dim top   As Long
    Dim bot   As Long
    Dim yy    As Long
    Dim ins   As Long
    Dim fillc As Long
    Dim bord  As Long
    If active Then top = UI_TAB_TOP_ON Else top = UI_TAB_TOP_OFF
    bot = UI_TAB_BOTTOM
    If active Then fillc = UI_COL_PANEL Else fillc = UI_COL_CARD
    If active Then bord = UI_COL_BORDER_HI Else bord = UI_COL_BORDER
    For yy = top To bot
        If yy = top Then
            ins = 2
        ElseIf yy = top + 1 Then
            ins = 1
        Else
            ins = 0
        End If
        FillRect x + ins, yy, w - 2 * ins, 1, fillc
    Next yy
    For yy = top To bot
        If yy = top Then
            ins = 2
            FillRect x + ins, yy, w - 2 * ins, 1, bord
        ElseIf yy = top + 1 Then
            FillRect x + 1, yy, 1, 1, bord
            FillRect x + w - 2, yy, 1, 1, bord
        Else
            FillRect x, yy, 1, 1, bord
            FillRect x + w - 1, yy, 1, 1, bord
        End If
    Next yy
    If Not active Then
        FillRect x, bot, w, 1, UI_COL_BORDER
    Else
        FillRect x + 1, bot, w - 2, 1, UI_COL_PANEL
    End If
End Sub

'================================================
' UiDrawCaptureModal
'================================================
Private Sub UiDrawCaptureModal()
    Dim i As Long
    Dim c As Long
    Dim r As Long
    Dim g As Long
    Dim b As Long
    Dim x As Long
    Dim y As Long
    Dim w As Long
    Dim h As Long
    For i = 0 To UI_PIXELS - 1
        c = gUiPix(i)
        r = ((c \ 65536) And &HFF&) \ 2
        g = ((c \ 256) And &HFF&) \ 2
        b = (c And &HFF&) \ 2
        gUiPix(i) = r * 65536 + g * 256 + b
    Next i
    w = 280: h = 104
    x = (UI_W - w) \ 2
    y = (UI_H - h) \ 2
    FillRect x + 2, y + 2, w, h, UI_COL_SHADOW
    FillRect x, y, w, h, UI_COL_ACCENT
    FillRect x + 1, y + 1, w - 2, h - 2, UI_COL_PANEL
    UiDrawTextCentered UI_W \ 2, y + 10, "Rebind control", UI_COL_WHITE
    HLine x + 10, y + 24, w - 20, UI_COL_LINE
    UiDrawTextCentered UI_W \ 2, y + 32, Ui_CaptureLabel(), UI_COL_TEXT
    UiDrawTextCentered UI_W \ 2, y + 48, "Current: " & Ui_CaptureCurrent(), UI_COL_MUTED
    UiDrawTextCentered UI_W \ 2, y + 66, Ui_CapturePrompt(), UI_COL_HELP
    UiDrawTextCentered UI_W \ 2, y + 82, "Esc to cancel", UI_COL_MUTED
End Sub

'================================================
' UiOsd_Reset
'================================================
Public Sub UiOsd_Reset()
    Dim i As Long
    For i = 0 To mOsdPrevCount - 1
        OsdFillRect mOsdPrevX(i) - 1, mOsdPrevY(i) - 1, mOsdPrevW(i) + 2, mOsdPrevH(i) + 2, UI_COL_OSD_KEY
    Next i
    mOsdPrevCount = 0
    gUiOsdRectCount = 0
    gUiOsdRectTransparent(0) = False
    gUiOsdRectTransparent(1) = False
    mOsdHasContent = False
End Sub

'================================================
' UiOsd_Render
'================================================
Public Sub UiOsd_Render()
    Dim i As Long
    UiOsd_Reset
    If gUiOpen Then Exit Sub
    If Not Ui_HudEnabled() And Not Ui_NotifyActive() Then Exit Sub
    UiThemeInit
    If Ui_HudEnabled() Then UiOsd_DrawHud
    If Ui_NotifyActive() Then UiOsd_DrawNotify
    mOsdHasContent = (gUiOsdRectCount > 0)
    mOsdPrevCount = gUiOsdRectCount
    If mOsdPrevCount > 2 Then mOsdPrevCount = 2
    For i = 0 To mOsdPrevCount - 1
        mOsdPrevX(i) = gUiOsdRectX(i)
        mOsdPrevY(i) = gUiOsdRectY(i)
        mOsdPrevW(i) = gUiOsdRectW(i)
        mOsdPrevH(i) = gUiOsdRectH(i)
    Next i
End Sub

'================================================
' UiOsd_HasContent
'================================================
Public Function UiOsd_HasContent() As Boolean
    UiOsd_HasContent = mOsdHasContent
End Function

'================================================
' UiOsd_DrawHud
'================================================
Private Sub UiOsd_DrawHud()
    Dim lines(0 To 3) As String
    Dim cnt           As Long
    Dim i             As Long
    Dim maxLen        As Long
    Dim w             As Long
    Dim h             As Long
    Dim x             As Long
    Dim y             As Long
    Dim corner        As Long
    Dim s             As String
    Dim maxChars      As Long
    Dim ty            As Long
    Dim mode          As Long
    cnt = Ui_HudLineCount()
    If cnt <= 0 Then Exit Sub
    mode = Ui_HudMode()
    If mode = UI_HUD_MODE_CLEAR Then
        s = Ui_HudLine(0)
        If Len(s) = 0 Then Exit Sub
        maxChars = (UI_W - 2 * UI_OSD_MARGIN - 1) \ 8
        If Len(s) > maxChars Then s = left$(s, maxChars)
        w = Len(s) * 8 + 1
        h = 9
        corner = Ui_HudCorner()
        If corner = UI_HUD_TR Or corner = UI_HUD_BR Then x = UI_W - w - UI_OSD_MARGIN Else x = UI_OSD_MARGIN
        If corner = UI_HUD_BL Or corner = UI_HUD_BR Then y = UI_H - h - UI_OSD_MARGIN Else y = UI_OSD_MARGIN
        OsdFillRect x, y, w + 1, h + 1, UI_COL_OSD_KEY
        OsdText x + 1, y + 1, s, &H0&
        OsdText x, y, s, UI_COL_WHITE
        OsdAddRect x, y, w, h, True
        Exit Sub
    End If
    If mode <> UI_HUD_MODE_DETAILED Then
        lines(0) = Ui_HudLine(0)
        cnt = 1
    Else
        For i = 0 To cnt - 1
            lines(i) = Ui_HudLine(i)
        Next i
    End If
    For i = 0 To cnt - 1
        If Len(lines(i)) > maxLen Then maxLen = Len(lines(i))
    Next i
    If maxLen > 48 Then maxLen = 48
    w = 5 + 10 + 4 + maxLen * 8 + 5
    If w > UI_W - 12 Then w = UI_W - 12
    h = 8 + cnt * 10
    corner = Ui_HudCorner()
    If corner = UI_HUD_TR Or corner = UI_HUD_BR Then x = UI_W - w - UI_OSD_MARGIN Else x = UI_OSD_MARGIN
    If corner = UI_HUD_BL Or corner = UI_HUD_BR Then y = UI_H - h - UI_OSD_MARGIN Else y = UI_OSD_MARGIN
    OsdFillRect x, y, w + 1, h + 1, UI_COL_OSD_KEY
    OsdDrawCard x, y, w, h, UI_COL_ACCENT
    OsdIcon UI_ICON_MONITOR, x + 5, y + 4, UI_COL_ACCENT
    maxChars = (w - 19 - 4) \ 8
    For i = 0 To cnt - 1
        s = lines(i)
        If Len(s) > maxChars Then s = left$(s, maxChars)
        ty = y + 4 + i * 10
        If i = 0 Then
            OsdText x + 19, ty, s, UI_COL_WHITE
        Else
            OsdText x + 19, ty, s, UI_COL_TEXT
        End If
    Next i
    OsdAddRect x, y, w, h, False
End Sub

'================================================
' UiOsd_DrawNotify
'================================================
Private Sub UiOsd_DrawNotify()
    Dim msg      As String
    Dim kind     As Long
    Dim maxChars As Long
    Dim w        As Long
    Dim h        As Long
    Dim x        As Long
    Dim y        As Long
    Dim iconId   As Long
    Dim accent   As Long
    msg = Ui_NotifyText()
    If Len(msg) = 0 Then Exit Sub
    kind = Ui_NotifyKind()
    If Ui_HudMode() = UI_HUD_MODE_CLEAR Then
        maxChars = (UI_W - 2 * UI_OSD_MARGIN - 1) \ 8
        If Len(msg) > maxChars Then msg = left$(msg, maxChars)
        w = Len(msg) * 8 + 1
        h = 9
        x = UI_W - w - UI_OSD_MARGIN
        y = UI_OSD_MARGIN
        If Ui_HudEnabled() And Ui_HudCorner() = UI_HUD_TR Then x = UI_OSD_MARGIN
        If x < UI_OSD_MARGIN Then x = UI_OSD_MARGIN
        OsdFillRect x, y, w + 1, h + 1, UI_COL_OSD_KEY
        OsdText x + 1, y + 1, msg, &H0&
        OsdText x, y, msg, UI_COL_WHITE
        OsdAddRect x, y, w, h, True
        Exit Sub
    End If
    maxChars = 48
    If Len(msg) > maxChars Then msg = left$(msg, maxChars)
    w = 5 + 10 + 4 + Len(msg) * 8 + 5
    If w > UI_W - 12 Then w = UI_W - 12
    h = 18
    x = UI_W - w - UI_OSD_MARGIN
    y = UI_OSD_MARGIN
    If Ui_HudEnabled() And Ui_HudCorner() = UI_HUD_TR Then x = UI_OSD_MARGIN
    If x < UI_OSD_MARGIN Then x = UI_OSD_MARGIN
    iconId = UI_ICON_INFO
    accent = UI_COL_ACCENT
    Select Case kind
    Case UI_NOTIFY_SUCCESS: accent = UI_COL_GOOD
    Case UI_NOTIFY_SCREENSHOT: iconId = UI_ICON_CAMERA: accent = UI_COL_ACCENT
    Case UI_NOTIFY_ERROR: accent = UI_COL_ACCENT
    Case UI_NOTIFY_WARN: accent = UI_COL_ACCENT2
    Case Else: accent = UI_COL_ACCENT2
    End Select
    OsdFillRect x, y, w + 1, h + 1, UI_COL_OSD_KEY
    OsdDrawCard x, y, w, h, accent
    OsdIcon iconId, x + 5, y + 4, accent
    maxChars = (w - 19 - 4) \ 8
    If Len(msg) > maxChars Then msg = left$(msg, maxChars)
    OsdText x + 19, y + 5, msg, UI_COL_WHITE
    OsdAddRect x, y, w, h, False
End Sub

'================================================
' OsdDrawCard
'================================================
Private Sub OsdDrawCard(ByVal x As Long, ByVal y As Long, ByVal w As Long, ByVal h As Long, ByVal accent As Long)
    OsdFillRect x + 1, y + 1, w, h, UI_COL_SHADOW
    OsdFillRect x, y, w, h, UI_COL_BORDER_HI
    OsdFillRect x + 1, y + 1, w - 2, h - 2, UI_COL_PANEL
    OsdFillRect x + 2, y + 2, 2, h - 4, accent
End Sub

'================================================
' OsdAddRect
'================================================
Private Sub OsdAddRect(ByVal x As Long, ByVal y As Long, ByVal w As Long, ByVal h As Long, ByVal transparent As Boolean)
    Dim idx As Long
    If gUiOsdRectCount >= 0 And gUiOsdRectCount <= 1 Then
        idx = gUiOsdRectCount
        gUiOsdRectX(idx) = x
        gUiOsdRectY(idx) = y
        gUiOsdRectW(idx) = w
        gUiOsdRectH(idx) = h
        gUiOsdRectTransparent(idx) = transparent
        gUiOsdRectCount = idx + 1
    End If
End Sub

'================================================
' OsdFillRect
'================================================
Private Sub OsdFillRect(ByVal x As Long, ByVal y As Long, ByVal w As Long, ByVal h As Long, ByVal col As Long)
    Dim x0   As Long
    Dim y0   As Long
    Dim x1   As Long
    Dim y1   As Long
    Dim xx   As Long
    Dim yy   As Long
    Dim base As Long
    If w <= 0 Or h <= 0 Then Exit Sub
    If x >= UI_W Or y >= UI_H Then Exit Sub
    If x <= -UI_W Or y <= -UI_H Then Exit Sub
    If x < 0 Then
        If w > UI_W - x Then w = UI_W - x
    Else
        If w > UI_W Then w = UI_W
    End If
    If y < 0 Then
        If h > UI_H - y Then h = UI_H - y
    Else
        If h > UI_H Then h = UI_H
    End If
    x0 = x: y0 = y: x1 = x + w - 1: y1 = y + h - 1
    If x0 < 0 Then x0 = 0
    If y0 < 0 Then y0 = 0
    If x1 >= UI_W Then x1 = UI_W - 1
    If y1 >= UI_H Then y1 = UI_H - 1
    If x0 > x1 Or y0 > y1 Then Exit Sub
    For yy = y0 To y1
        base = yy * UI_W
        For xx = x0 To x1
            gUiOsdPix(base + xx) = col
        Next xx
    Next yy
End Sub

'================================================
' OsdText
'================================================
Private Sub OsdText(ByVal x As Long, ByVal y As Long, ByVal s As String, ByVal col As Long)
    Dim n       As Long
    Dim ch      As Long
    Dim row     As Long
    Dim bits    As Long
    Dim m       As Long
    Dim cx      As Long
    Dim gx      As Long
    Dim cy      As Long
    Dim idx     As Long
    Dim chars() As Byte
    If Len(s) = 0 Then Exit Sub
    chars = s
    For n = 0 To UBound(chars) - 1 Step 2
        If chars(n + 1) <> 0 Then
            ch = 63
        Else
            ch = chars(n)
        End If
        If ch < 32 Or ch > 126 Then ch = 63
        cx = x + (n \ 2) * 8
        If cx >= -7 And cx < UI_W Then
            For row = 0 To 7
                bits = gUiFont((ch - 32) * 8 + row)
                If bits <> 0 Then
                    cy = y + row
                    If cy >= 0 And cy < UI_H Then
                        idx = cy * UI_W
                        m = 128
                        For gx = 0 To 7
                            If (bits And m) <> 0 Then
                                If cx + gx >= 0 And cx + gx < UI_W Then gUiOsdPix(idx + cx + gx) = col
                            End If
                            m = m \ 2
                        Next gx
                    End If
                End If
            Next row
        End If
    Next n
End Sub

'================================================
' OsdIcon
'================================================
Private Sub OsdIcon(ByVal iconId As Long, ByVal x As Long, ByVal y As Long, ByVal col As Long)
    Dim row  As Long
    Dim bits As Long
    Dim m    As Long
    Dim px   As Long
    Dim cy   As Long
    Dim idx  As Long
    If iconId < 0 Or iconId >= gUiIconCount Then Exit Sub
    For row = 0 To 9
        bits = gUiIcon(iconId, row)
        If bits <> 0 Then
            cy = y + row
            If cy >= 0 And cy < UI_H Then
                idx = cy * UI_W
                m = 512
                For px = 0 To 9
                    If (bits And m) <> 0 Then
                        If x + px >= 0 And x + px < UI_W Then gUiOsdPix(idx + x + px) = col
                    End If
                    m = m \ 2
                Next px
            End If
        End If
    Next row
End Sub

'================================================
' FillRect
'================================================
Public Sub FillRect(ByVal x As Long, ByVal y As Long, ByVal w As Long, ByVal h As Long, ByVal col As Long)
    Dim x0   As Long
    Dim y0   As Long
    Dim x1   As Long
    Dim y1   As Long
    Dim xx   As Long
    Dim yy   As Long
    Dim base As Long
    If w <= 0 Or h <= 0 Then Exit Sub
    If x >= UI_W Or y >= UI_H Then Exit Sub
    If x <= -UI_W Or y <= -UI_H Then Exit Sub
    If x < 0 Then
        If w > UI_W - x Then w = UI_W - x
    Else
        If w > UI_W Then w = UI_W
    End If
    If y < 0 Then
        If h > UI_H - y Then h = UI_H - y
    Else
        If h > UI_H Then h = UI_H
    End If
    x0 = x: y0 = y: x1 = x + w - 1: y1 = y + h - 1
    If x0 < 0 Then x0 = 0
    If y0 < 0 Then y0 = 0
    If x1 >= UI_W Then x1 = UI_W - 1
    If y1 >= UI_H Then y1 = UI_H - 1
    If x0 > x1 Or y0 > y1 Then Exit Sub
    For yy = y0 To y1
        base = yy * UI_W
        For xx = x0 To x1
            gUiPix(base + xx) = col
        Next xx
    Next yy
End Sub

'================================================
' HLine
'================================================
Public Sub HLine(ByVal x As Long, ByVal y As Long, ByVal w As Long, ByVal col As Long)
    FillRect x, y, w, 1, col
End Sub

'================================================
' RoundedRect
'================================================
Public Sub RoundedRect(ByVal x As Long, ByVal y As Long, ByVal w As Long, ByVal h As Long, ByVal radius As Long, ByVal fillCol As Long, ByVal borderCol As Long)
    Dim xx    As Long
    Dim yy    As Long
    Dim r     As Long
    Dim inset As Long
    Dim q     As Long
    Dim cx    As Long
    Dim cy    As Long
    Dim px    As Long
    Dim py    As Long
    Dim dist  As Double
    Dim d     As Double
    If w <= 0 Or h <= 0 Then Exit Sub
    If x >= UI_W Or y >= UI_H Then Exit Sub
    If x + w <= 0 Or y + h <= 0 Then Exit Sub
    If w > UI_W + UI_W Or h > UI_H + UI_H Then Exit Sub
    r = radius
    If r > w \ 2 Then r = w \ 2
    If r > h \ 2 Then r = h \ 2
    If r < 0 Then r = 0
    For yy = 0 To h - 1
        py = y + yy
        inset = 0
        If yy < r Then
            q = r - yy
            d = q - 0.5
            dist = r * r - d * d
            If dist < 0 Then dist = 0
            inset = r - CLng(Sqr(dist))
        ElseIf yy >= h - r Then
            q = yy - (h - r - 1)
            d = q - 0.5
            dist = r * r - d * d
            If dist < 0 Then dist = 0
            inset = r - CLng(Sqr(dist))
        End If
        For xx = 0 To w - 1
            If xx >= inset And xx < w - inset Then
                cx = -1: cy = -1
                If xx < r And yy < r Then
                    cx = r - 1 - xx: cy = r - 1 - yy
                ElseIf xx >= w - r And yy < r Then
                    cx = xx - (w - r): cy = r - 1 - yy
                ElseIf xx < r And yy >= h - r Then
                    cx = r - 1 - xx: cy = yy - (h - r)
                ElseIf xx >= w - r And yy >= h - r Then
                    cx = xx - (w - r): cy = yy - (h - r)
                End If
                If cx >= 0 And cy >= 0 Then
                    If cx * cx + cy * cy > r * r Then GoTo SkipPixel
                End If
                px = x + xx
                If px >= 0 And px < UI_W And py >= 0 And py < UI_H Then
                    If IsBorderPixel(xx, yy, w, h, r) Then
                        gUiPix(py * UI_W + px) = borderCol
                    Else
                        gUiPix(py * UI_W + px) = fillCol
                    End If
                End If
SkipPixel:
            End If
        Next xx
    Next yy
End Sub

'================================================
' IsBorderPixel
'================================================
Private Function IsBorderPixel(ByVal xx As Long, ByVal yy As Long, ByVal w As Long, ByVal h As Long, ByVal r As Long) As Boolean
    Dim cx As Long
    Dim cy As Long
    If xx = 0 Or yy = 0 Or xx = w - 1 Or yy = h - 1 Then IsBorderPixel = True: Exit Function
    If xx >= r And xx < w - r And (yy = 0 Or yy = h - 1) Then IsBorderPixel = True: Exit Function
    If xx < r And yy < r Then
        cx = r - 1 - xx: cy = r - 1 - yy
        If cx >= 0 And cy >= 0 And cx * cx + cy * cy >= r * r Then IsBorderPixel = True
    ElseIf xx >= w - r And yy < r Then
        cx = xx - (w - r): cy = r - 1 - yy
        If cx >= 0 And cy >= 0 And cx * cx + cy * cy >= r * r Then IsBorderPixel = True
    ElseIf xx < r And yy >= h - r Then
        cx = r - 1 - xx: cy = yy - (h - r)
        If cx >= 0 And cy >= 0 And cx * cx + cy * cy >= r * r Then IsBorderPixel = True
    ElseIf xx >= w - r And yy >= h - r Then
        cx = xx - (w - r): cy = yy - (h - r)
        If cx >= 0 And cy >= 0 And cx * cx + cy * cy >= r * r Then IsBorderPixel = True
    End If
End Function

'================================================
' UiDrawText
'================================================
Public Sub UiDrawText(ByVal x As Long, ByVal y As Long, ByVal s As String, ByVal col As Long)
    Dim n       As Long
    Dim ch      As Long
    Dim row     As Long
    Dim bits    As Long
    Dim m       As Long
    Dim cx      As Long
    Dim gx      As Long
    Dim cy      As Long
    Dim idx     As Long
    Dim chars() As Byte
    If Len(s) = 0 Then Exit Sub
    chars = s
    For n = 0 To UBound(chars) - 1 Step 2
        If chars(n + 1) <> 0 Then
            ch = 63
        Else
            ch = chars(n)
        End If
        If ch < 32 Or ch > 126 Then ch = 63
        cx = x + (n \ 2) * 8
        If cx >= -7 And cx < UI_W Then
            For row = 0 To 7
                bits = gUiFont((ch - 32) * 8 + row)
                If bits <> 0 Then
                    cy = y + row
                    If cy >= 0 And cy < UI_H Then
                        idx = cy * UI_W
                        m = 128
                        For gx = 0 To 7
                            If (bits And m) <> 0 Then
                                If cx + gx >= 0 And cx + gx < UI_W Then gUiPix(idx + cx + gx) = col
                            End If
                            m = m \ 2
                        Next gx
                    End If
                End If
            Next row
        End If
    Next n
End Sub

'================================================
' UiDrawTextRight
'================================================
Public Sub UiDrawTextRight(ByVal rightEdge As Long, ByVal y As Long, ByVal s As String, ByVal col As Long)
    If Len(s) = 0 Then Exit Sub
    UiDrawText rightEdge - Len(s) * 8, y, s, col
End Sub

'================================================
' UiDrawTextCentered
'================================================
Public Sub UiDrawTextCentered(ByVal centerX As Long, ByVal y As Long, ByVal s As String, ByVal col As Long)
    If Len(s) = 0 Then Exit Sub
    UiDrawText centerX - (Len(s) * 8) \ 2, y, s, col
End Sub

'================================================
' DrawIcon
'================================================
Public Sub DrawIcon(ByVal iconId As Long, ByVal x As Long, ByVal y As Long, ByVal col As Long)
    Dim row  As Long
    Dim bits As Long
    Dim m    As Long
    Dim px   As Long
    Dim cy   As Long
    Dim idx  As Long
    If iconId < 0 Or iconId >= gUiIconCount Then Exit Sub
    For row = 0 To 9
        bits = gUiIcon(iconId, row)
        If bits <> 0 Then
            cy = y + row
            If cy >= 0 And cy < UI_H Then
                idx = cy * UI_W
                m = 512
                For px = 0 To 9
                    If (bits And m) <> 0 Then
                        If x + px >= 0 And x + px < UI_W Then gUiPix(idx + x + px) = col
                    End If
                    m = m \ 2
                Next px
            End If
        End If
    Next row
End Sub

'================================================
' UiPresent_SetBackColor
'================================================
Public Sub UiPresent_SetBackColor(ByVal r As Long, ByVal g As Long, ByVal b As Long)
    If r < 0 Then r = 0
    If r > 255 Then r = 255
    If g < 0 Then g = 0
    If g > 255 Then g = 255
    If b < 0 Then b = 0
    If b > 255 Then b = 255
    If zUiPresenter_BackColorSet And r = zUiPresenter_BackR And g = zUiPresenter_BackG And b = zUiPresenter_BackB Then Exit Sub
    If zUiPresenter_BackBrush <> 0 Then
        DeleteObject zUiPresenter_BackBrush
        zUiPresenter_BackBrush = 0
    End If
    zUiPresenter_BackR = r: zUiPresenter_BackG = g: zUiPresenter_BackB = b
    zUiPresenter_BackColorSet = True
    If r <> 0 Or g <> 0 Or b <> 0 Then zUiPresenter_BackBrush = CreateSolidBrush(RGB(r, g, b))
End Sub

'================================================
' UiPresent_FillBack
'================================================
Private Sub UiPresent_FillBack(ByVal hdc As Long, ByVal w As Long, ByVal h As Long)
    Dim rc As RECT
    If hdc = 0 Or w <= 0 Or h <= 0 Then Exit Sub
    If zUiPresenter_BackR = 0 And zUiPresenter_BackG = 0 And zUiPresenter_BackB = 0 Then
        PatBlt hdc, 0, 0, w, h, GDI_BLACKNESS
    Else
        If zUiPresenter_BackBrush = 0 Then zUiPresenter_BackBrush = CreateSolidBrush(RGB(zUiPresenter_BackR, zUiPresenter_BackG, zUiPresenter_BackB))
        rc.left = 0: rc.top = 0: rc.Right = w: rc.Bottom = h
        Win32FillRect hdc, rc, zUiPresenter_BackBrush
    End If
End Sub

'================================================
' UiPresent_Init
'================================================
Public Sub UiPresent_Init()
    gUiBmi.bmiHeader.biSize = 40
    gUiBmi.bmiHeader.biWidth = UI_W
    gUiBmi.bmiHeader.biHeight = -UI_H
    gUiBmi.bmiHeader.biPlanes = 1
    gUiBmi.bmiHeader.biBitCount = 32
    gUiBmi.bmiHeader.biCompression = 0
    gUiBmi.bmiHeader.biSizeImage = UI_W * UI_H * 4
    gUiBmiReady = True
End Sub

'================================================
' UiPresent_Shutdown
'================================================
Public Sub UiPresent_Shutdown()
    If zUiPresenter_BackBrush <> 0 Then
        DeleteObject zUiPresenter_BackBrush
        zUiPresenter_BackBrush = 0
    End If
    zUiPresenter_BackR = 0: zUiPresenter_BackG = 0: zUiPresenter_BackB = 0
    zUiPresenter_BackColorSet = False
End Sub

'================================================
' UiPresent_DestRect
'================================================
Public Function UiPresent_DestRect(ByVal clientW As Long, ByVal clientH As Long, ByRef dx As Long, ByRef dy As Long, ByRef dw As Long, ByRef dh As Long) As Boolean
    If clientW < 8 Or clientH < 8 Then Exit Function
    If clientW * UI_H > clientH * UI_W Then
        dh = clientH
        dw = (clientH * UI_W) \ UI_H
    Else
        dw = clientW
        dh = (clientW * UI_H) \ UI_W
    End If
    If dw < 1 Then dw = 1
    If dh < 1 Then dh = 1
    dx = (clientW - dw) \ 2
    dy = (clientH - dh) \ 2
    UiPresent_DestRect = True
End Function

'================================================
' UiPresent_Paint
'================================================
Public Sub UiPresent_Paint(ByVal hdc As Long, ByVal clientW As Long, ByVal clientH As Long)
    Dim dx As Long
    Dim dy As Long
    Dim dw As Long
    Dim dh As Long
    If hdc = 0 Or clientW <= 0 Or clientH <= 0 Then Exit Sub
    If Not gUiBmiReady Then UiPresent_Init
    UiPresent_FillBack hdc, clientW, clientH
    If Not UiPresent_DestRect(clientW, clientH, dx, dy, dw, dh) Then Exit Sub
    SetStretchBltMode hdc, GDI_COLORONCOLOR
    StretchDIBits hdc, dx, dy, dw, dh, 0, 0, UI_W, UI_H, gUiPix(0), gUiBmi, 0, GDI_SRCCOPY
End Sub

'================================================
' UiPresent_PaintOsd
'================================================
Public Sub UiPresent_PaintOsd(ByVal hdc As Long, ByVal dx As Long, ByVal dy As Long, ByVal dw As Long, ByVal dh As Long)
    Dim i         As Long
    Dim rectCount As Long
    Dim sx        As Long
    Dim sy        As Long
    Dim sw        As Long
    Dim sh        As Long
    Dim ddx       As Long
    Dim ddy       As Long
    Dim ddw       As Long
    Dim ddh       As Long
    Dim gap       As Long
    Dim xx        As Long
    Dim yy        As Long
    Dim srcBase   As Long
    Dim dstBase   As Long
    If hdc = 0 Then Exit Sub
    If Not gUiBmiReady Then UiPresent_Init
    rectCount = gUiOsdRectCount
    If rectCount <= 0 Then Exit Sub
    If rectCount > 2 Then rectCount = 2
    If dw < 8 Or dh < 8 Then Exit Sub
    SetStretchBltMode hdc, GDI_COLORONCOLOR
    For i = 0 To rectCount - 1
        sx = gUiOsdRectX(i)
        sy = gUiOsdRectY(i)
        sw = gUiOsdRectW(i)
        sh = gUiOsdRectH(i)
        If sw > 0 And sh > 0 And sw <= UI_W And sh <= UI_H Then
            If sx < 0 Then sx = 0
            If sy < 0 Then sy = 0
            If sx + sw > UI_W Then sw = UI_W - sx
            If sy + sh > UI_H Then sh = UI_H - sy
            If sw > 0 And sh > 0 Then
                For yy = 0 To sh - 1
                    srcBase = (sy + yy) * UI_W + sx
                    dstBase = yy * sw
                    For xx = 0 To sw - 1
                        gUiOsdCrop(dstBase + xx) = gUiOsdPix(srcBase + xx)
                    Next xx
                Next yy
                gUiOsdCropBmi.bmiHeader.biSize = 40
                gUiOsdCropBmi.bmiHeader.biWidth = sw
                gUiOsdCropBmi.bmiHeader.biHeight = -sh
                gUiOsdCropBmi.bmiHeader.biPlanes = 1
                gUiOsdCropBmi.bmiHeader.biBitCount = 32
                gUiOsdCropBmi.bmiHeader.biCompression = 0
                gUiOsdCropBmi.bmiHeader.biSizeImage = sw * sh * 4
                ddw = (sw * dw) \ UI_W
                ddh = (sh * dw) \ UI_W
                If ddw < 1 Then ddw = 1
                If ddh < 1 Then ddh = 1
                If sx <= UI_W - (sx + sw) Then
                    ddx = dx + (sx * dw) \ UI_W
                Else
                    gap = UI_W - (sx + sw)
                    ddx = dx + dw - (gap * dw) \ UI_W - ddw
                End If
                If sy <= UI_H - (sy + sh) Then
                    ddy = dy + (sy * dw) \ UI_W
                Else
                    gap = UI_H - (sy + sh)
                    ddy = dy + dh - (gap * dw) \ UI_W - ddh
                End If
                If gUiOsdRectTransparent(i) Then
                    UiPresent_BlitTransparent hdc, ddx, ddy, ddw, ddh, sw, sh
                Else
                    StretchDIBits hdc, ddx, ddy, ddw, ddh, 0, 0, sw, sh, gUiOsdCrop(0), gUiOsdCropBmi, 0, GDI_SRCCOPY
                End If
            End If
        End If
    Next i
End Sub

'================================================
' UiPresent_BlitTransparent
'================================================
Private Sub UiPresent_BlitTransparent(ByVal hdc As Long, ByVal dx As Long, ByVal dy As Long, ByVal dw As Long, ByVal dh As Long, ByVal sw As Long, ByVal sh As Long)
    Dim memDC  As Long
    Dim bmp    As Long
    Dim oldBmp As Long
    memDC = CreateCompatibleDC(hdc)
    If memDC = 0 Then Exit Sub
    bmp = CreateCompatibleBitmap(hdc, sw, sh)
    If bmp = 0 Then
        DeleteDC memDC
        Exit Sub
    End If
    oldBmp = SelectObject(memDC, bmp)
    StretchDIBits memDC, 0, 0, sw, sh, 0, 0, sw, sh, gUiOsdCrop(0), gUiOsdCropBmi, 0, GDI_SRCCOPY
    SetStretchBltMode hdc, GDI_COLORONCOLOR
    TransparentBlt hdc, dx, dy, dw, dh, memDC, 0, 0, sw, sh, UI_COL_OSD_KEY
    SelectObject memDC, oldBmp
    DeleteObject bmp
    DeleteDC memDC
End Sub

#If DEBUG_MODE Then
#If RETROUI_SNAPSHOT Then
'================================================
' UiPresent_SaveOsdPpm
'================================================
Public Function UiPresent_SaveOsdPpm(ByVal path As String) As Boolean
    Dim f     As Long
    Dim x     As Long
    Dim y     As Long
    Dim i     As Long
    Dim c     As Long
    Dim row() As Byte
    If Len(path) = 0 Then Exit Function
    On Error GoTo Fail
    f = 0
    f = FreeFile
    Open path For Binary Access Write As #f
    Put #f, , "P6" & vbLf & CStr(UI_W) & " " & CStr(UI_H) & vbLf & "255" & vbLf
    ReDim row(0 To UI_W * 3 - 1)
    i = 0
    For y = 0 To UI_H - 1
        For x = 0 To UI_W - 1
            c = gUiOsdPix(i)
            If c = UI_COL_OSD_KEY Then c = 0
            row(x * 3) = CByte((c \ 65536) And &HFF&)
            row(x * 3 + 1) = CByte((c \ 256) And &HFF&)
            row(x * 3 + 2) = CByte(c And &HFF&)
            i = i + 1
        Next x
        Put #f, , row
    Next y
    Close #f
    UiPresent_SaveOsdPpm = True
    Exit Function
Fail:
    On Error Resume Next
    If f <> 0 Then Close #f
    On Error GoTo 0
    UiPresent_SaveOsdPpm = False
End Function

'================================================
' UiPresent_SavePpm
'================================================
Public Function UiPresent_SavePpm(ByVal path As String) As Boolean
    Dim f     As Long
    Dim x     As Long
    Dim y     As Long
    Dim i     As Long
    Dim c     As Long
    Dim row() As Byte
    If Len(path) = 0 Then Exit Function
    On Error GoTo Fail
    f = 0
    f = FreeFile
    Open path For Binary Access Write As #f
    Put #f, , "P6" & vbLf & CStr(UI_W) & " " & CStr(UI_H) & vbLf & "255" & vbLf
    ReDim row(0 To UI_W * 3 - 1)
    i = 0
    For y = 0 To UI_H - 1
        For x = 0 To UI_W - 1
            c = gUiPix(i)
            row(x * 3) = CByte((c \ 65536) And &HFF&)
            row(x * 3 + 1) = CByte((c \ 256) And &HFF&)
            row(x * 3 + 2) = CByte(c And &HFF&)
            i = i + 1
        Next x
        Put #f, , row
    Next y
    Close #f
    UiPresent_SavePpm = True
    Exit Function
Fail:
    On Error Resume Next
    If f <> 0 Then Close #f
    On Error GoTo 0
    UiPresent_SavePpm = False
End Function
#End If
#End If

'================================================
' UiFullscreen_Init
'================================================
Public Sub UiFullscreen_Init(ByVal hWnd As Long)
    If mActive Then UiFullscreen_Leave
    zUiFullscreen_Hwnd = hWnd
    mActive = False
    mHasSaved = False
    zUiFullscreen_Topmost = False
End Sub

'================================================
' UiFullscreen_IsActive
'================================================
Public Function UiFullscreen_IsActive() As Boolean
    UiFullscreen_IsActive = mActive
End Function

'================================================
' UiFullscreen_GetTopmost
'================================================
Public Function UiFullscreen_GetTopmost() As Boolean
    UiFullscreen_GetTopmost = zUiFullscreen_Topmost
End Function

'================================================
' UiFullscreen_SetTopmost
'================================================
Public Sub UiFullscreen_SetTopmost(ByVal enabled As Boolean)
    zUiFullscreen_Topmost = enabled
    If mActive And zUiFullscreen_Hwnd <> 0 Then
        If zUiFullscreen_Topmost Then
            SetWindowPos zUiFullscreen_Hwnd, HWND_TOPMOST, 0, 0, 0, 0, SWP_NOMOVE Or SWP_NOSIZE Or SWP_NOACTIVATE
        Else
            SetWindowPos zUiFullscreen_Hwnd, HWND_NOTOPMOST, 0, 0, 0, 0, SWP_NOMOVE Or SWP_NOSIZE Or SWP_NOACTIVATE
        End If
    End If
End Sub

'================================================
' UiFullscreen_Set
'================================================
Public Sub UiFullscreen_Set(ByVal hWnd As Long, ByVal enabled As Boolean)
    If hWnd = 0 Then
        If Not enabled And mActive Then UiFullscreen_Leave
        Exit Sub
    End If
    If mActive And zUiFullscreen_Hwnd <> hWnd Then UiFullscreen_Leave
    zUiFullscreen_Hwnd = hWnd
    If enabled Then
        UiFullscreen_Enter
    Else
        UiFullscreen_Leave
    End If
End Sub

'================================================
' UiFullscreen_Toggle
'================================================
Public Sub UiFullscreen_Toggle(ByVal hWnd As Long)
    If mActive Then
        UiFullscreen_Set hWnd, False
    Else
        UiFullscreen_Set hWnd, True
    End If
#If RETROUI_SHELL Then
    RetroNotify "Fullscreen " & OnOff(UiFullscreen_IsActive()), UI_NOTIFY_INFO
#End If
End Sub

'================================================
' UiFullscreen_HandleKey
'================================================
Public Function UiFullscreen_HandleKey(ByVal keyCode As Long, ByVal shift As Long) As Boolean
    If zUiFullscreen_Hwnd = 0 Then Exit Function
    If Ui_IsCapturing() Then Exit Function
    If UiHotkeys_IsFullscreenCombo(keyCode, shift) Then
        UiFullscreen_Toggle zUiFullscreen_Hwnd
        UiFullscreen_HandleKey = True
    End If
End Function

'================================================
' UiFullscreen_Shutdown
'================================================
Public Sub UiFullscreen_Shutdown(ByVal hWnd As Long)
    If hWnd <> 0 Then zUiFullscreen_Hwnd = hWnd
    If mActive Then UiFullscreen_Leave
    mActive = False
    mHasSaved = False
End Sub

'================================================
' UiFullscreen_Enter
'================================================
Private Sub UiFullscreen_Enter()
    Dim mi        As MONITORINFO
    Dim hMon      As Long
    Dim newStyle  As Long
    Dim newEx     As Long
    Dim afterHwnd As Long
    If mActive Then Exit Sub
    If zUiFullscreen_Hwnd = 0 Then Exit Sub
    mSavedStyle = GetWindowLongW(zUiFullscreen_Hwnd, GWL_STYLE)
    mSavedExStyle = GetWindowLongW(zUiFullscreen_Hwnd, GWL_EXSTYLE)
    mSavedPlacement.length = Len(mSavedPlacement)
    mHasSaved = (GetWindowPlacement(zUiFullscreen_Hwnd, mSavedPlacement) <> 0)
    mSavedPlacement.length = Len(mSavedPlacement)
    hMon = MonitorFromWindow(zUiFullscreen_Hwnd, MONITOR_DEFAULTTONEAREST)
    mi.cbSize = Len(mi)
    If hMon = 0 Or GetMonitorInfoW(hMon, mi) = 0 Then
        mi.rcMonitor.left = 0
        mi.rcMonitor.top = 0
        mi.rcMonitor.Right = Screen.width \ Screen.TwipsPerPixelX
        mi.rcMonitor.Bottom = Screen.height \ Screen.TwipsPerPixelY
    End If
    newStyle = mSavedStyle And Not (WS_CAPTION Or WS_THICKFRAME Or WS_MINIMIZEBOX Or WS_MAXIMIZEBOX Or WS_SYSMENU)
    newStyle = newStyle Or WS_POPUP
    newEx = mSavedExStyle And Not WS_EX_CLIENTEDGE
    SetWindowLongW zUiFullscreen_Hwnd, GWL_STYLE, newStyle
    SetWindowLongW zUiFullscreen_Hwnd, GWL_EXSTYLE, newEx
    If zUiFullscreen_Topmost Then afterHwnd = HWND_TOPMOST Else afterHwnd = HWND_TOP
    SetWindowPos zUiFullscreen_Hwnd, afterHwnd, mi.rcMonitor.left, mi.rcMonitor.top, mi.rcMonitor.Right - mi.rcMonitor.left, mi.rcMonitor.Bottom - mi.rcMonitor.top, SWP_FRAMECHANGED Or SWP_SHOWWINDOW
    mActive = True
End Sub

'================================================
' UiFullscreen_Leave
'================================================
Private Sub UiFullscreen_Leave()
    If Not mActive Then Exit Sub
    If zUiFullscreen_Hwnd <> 0 Then
        ShowWindow zUiFullscreen_Hwnd, SW_HIDE
        SetWindowLongW zUiFullscreen_Hwnd, GWL_STYLE, mSavedStyle
        SetWindowLongW zUiFullscreen_Hwnd, GWL_EXSTYLE, mSavedExStyle
        If mHasSaved Then
            mSavedPlacement.length = Len(mSavedPlacement)
            SetWindowPlacement zUiFullscreen_Hwnd, mSavedPlacement
        End If
        SetWindowPos zUiFullscreen_Hwnd, HWND_NOTOPMOST, 0, 0, 0, 0, SWP_NOMOVE Or SWP_NOSIZE Or SWP_FRAMECHANGED
        ShowWindow zUiFullscreen_Hwnd, SW_SHOW
    End If
    mActive = False
    mHasSaved = False
End Sub

'================================================
' EnsureHotkeys
'================================================
Private Sub EnsureHotkeys()
    If Not mHotLoaded Then UiHotkeys_Reset
End Sub

'================================================
' UiHotkeys_Reset
'================================================
Public Sub UiHotkeys_Reset()
    mHotKey(UI_HOT_PAUSE) = 113
    mHotKey(UI_HOT_STEP) = 114
    mHotKey(UI_HOT_RESET) = 115
    mHotKey(UI_HOT_QUICK_SAVE) = 116
    mHotKey(UI_HOT_QUICK_LOAD) = 117
    mHotKey(UI_HOT_MUTE) = 118
    mHotKey(UI_HOT_SCREENSHOT) = 123
    mHotKey(UI_HOT_VOL_DOWN) = 120
    mHotKey(UI_HOT_VOL_UP) = 119
    mHotKey(UI_HOT_INFO) = 112
    mHotKey(UI_HOT_MENU) = 27
    mHotKey(UI_HOT_FULLSCREEN) = 122
    mHotKey(UI_HOT_OPEN_MEDIA) = 121
    mHotLoaded = True
End Sub

'================================================
' UiHotkeys_ActionLabel
'================================================
Public Function UiHotkeys_ActionLabel(ByVal actionId As Long) As String
    Select Case actionId
    Case UI_HOT_PAUSE: UiHotkeys_ActionLabel = "Pause / Resume"
    Case UI_HOT_STEP: UiHotkeys_ActionLabel = "Step Frame"
    Case UI_HOT_RESET: UiHotkeys_ActionLabel = "Reset Emulator"
    Case UI_HOT_QUICK_SAVE: UiHotkeys_ActionLabel = "Quick Save"
    Case UI_HOT_QUICK_LOAD: UiHotkeys_ActionLabel = "Quick Load"
    Case UI_HOT_MUTE: UiHotkeys_ActionLabel = "Mute"
    Case UI_HOT_SCREENSHOT: UiHotkeys_ActionLabel = "Screenshot"
    Case UI_HOT_VOL_DOWN: UiHotkeys_ActionLabel = "Volume Down"
    Case UI_HOT_VOL_UP: UiHotkeys_ActionLabel = "Volume Up"
    Case UI_HOT_INFO: UiHotkeys_ActionLabel = "Toggle Info Overlay"
    Case UI_HOT_MENU: UiHotkeys_ActionLabel = "Menu"
    Case UI_HOT_FULLSCREEN: UiHotkeys_ActionLabel = "Fullscreen"
    Case UI_HOT_OPEN_MEDIA: UiHotkeys_ActionLabel = "Open Media"
    Case Else: UiHotkeys_ActionLabel = "System " & CStr(actionId)
    End Select
End Function

'================================================
' UiHotkeys_DisplayAction
'================================================
Public Function UiHotkeys_DisplayAction(ByVal displayIndex As Long) As Long
    Select Case displayIndex
    Case 0: UiHotkeys_DisplayAction = UI_HOT_MENU
    Case 1: UiHotkeys_DisplayAction = UI_HOT_INFO
    Case 2: UiHotkeys_DisplayAction = UI_HOT_PAUSE
    Case 3: UiHotkeys_DisplayAction = UI_HOT_STEP
    Case 4: UiHotkeys_DisplayAction = UI_HOT_RESET
    Case 5: UiHotkeys_DisplayAction = UI_HOT_QUICK_SAVE
    Case 6: UiHotkeys_DisplayAction = UI_HOT_QUICK_LOAD
    Case 7: UiHotkeys_DisplayAction = UI_HOT_MUTE
    Case 8: UiHotkeys_DisplayAction = UI_HOT_VOL_UP
    Case 9: UiHotkeys_DisplayAction = UI_HOT_VOL_DOWN
    Case 10: UiHotkeys_DisplayAction = UI_HOT_OPEN_MEDIA
    Case 11: UiHotkeys_DisplayAction = UI_HOT_FULLSCREEN
    Case 12: UiHotkeys_DisplayAction = UI_HOT_SCREENSHOT
    Case Else: UiHotkeys_DisplayAction = -1
    End Select
End Function

'================================================
' UiHotkeys_KeyName
'================================================
Public Function UiHotkeys_KeyName(ByVal keyCode As Long) As String
    UiHotkeys_KeyName = UiKeys_Name(keyCode)
End Function

'================================================
' UiHotkeys_KeyReserved
'================================================
Public Function UiHotkeys_KeyReserved(ByVal keyCode As Long) As Boolean
    Select Case keyCode
    Case 9, 13, 32, 33, 34, 35, 36, 37, 38, 39, 40
        UiHotkeys_KeyReserved = True
    End Select
End Function

'================================================
' UiHotkeys_IsFullscreenCombo
'================================================
Public Function UiHotkeys_IsFullscreenCombo(ByVal keyCode As Long, ByVal shift As Long) As Boolean
    If keyCode = 13 And (shift And 4) <> 0 Then UiHotkeys_IsFullscreenCombo = True
End Function

'================================================
' UiHotkeys_HandleQuitKey
'================================================
Public Function UiHotkeys_HandleQuitKey(ByVal keyCode As Long, ByVal shift As Long) As Boolean
    If keyCode = 115 And (shift And 4) <> 0 Then UiHotkeys_HandleQuitKey = True
End Function

'================================================
' UiHotkeys_GetKey
'================================================
Public Function UiHotkeys_GetKey(ByVal actionId As Long) As Long
    EnsureHotkeys
    If actionId < 0 Or actionId >= UI_HOT_COUNT Then Exit Function
    UiHotkeys_GetKey = mHotKey(actionId)
End Function

'================================================
' UiHotkeys_KeyInUse
'================================================
Public Function UiHotkeys_KeyInUse(ByVal keyCode As Long) As Boolean
    EnsureHotkeys
    If keyCode = 0 Then Exit Function
    Dim i As Long
    For i = 0 To UI_HOT_COUNT - 1
        If mHotKey(i) = keyCode Then UiHotkeys_KeyInUse = True: Exit Function
    Next i
End Function

'================================================
' UiHotkeys_ActionForKey
'================================================
Public Function UiHotkeys_ActionForKey(ByVal keyCode As Long) As Long
    EnsureHotkeys
    Dim i As Long
    UiHotkeys_ActionForKey = -1
    If keyCode = 0 Then Exit Function
    For i = 0 To UI_HOT_COUNT - 1
        If mHotKey(i) = keyCode Then UiHotkeys_ActionForKey = i: Exit Function
    Next i
End Function

'================================================
' UiHotkeys_ActionForKeyMod
'================================================
Public Function UiHotkeys_ActionForKeyMod(ByVal keyCode As Long, ByVal shift As Long) As Long
    UiHotkeys_ActionForKeyMod = -1
    If (shift And 4) <> 0 Or (shift And 2) <> 0 Then Exit Function
    UiHotkeys_ActionForKeyMod = UiHotkeys_ActionForKey(keyCode)
End Function

'================================================
' UiHotkeys_SetKey
'================================================
Public Sub UiHotkeys_SetKey(ByVal actionId As Long, ByVal keyCode As Long)
    Dim i As Long
    EnsureHotkeys
    If actionId < 0 Or actionId >= UI_HOT_COUNT Then Exit Sub
    If keyCode < 0 Or keyCode > 255 Then Exit Sub
    If keyCode <> 0 Then
        For i = 0 To UI_HOT_COUNT - 1
            If mHotKey(i) = keyCode Then mHotKey(i) = 0
        Next i
    End If
    mHotKey(actionId) = keyCode
End Sub

'================================================
' UiHotkeys_GetString
'================================================
Public Function UiHotkeys_GetString() As String
    EnsureHotkeys
    Dim i As Long
    Dim s As String
    For i = 0 To UI_HOT_COUNT - 1
        If i > 0 Then s = s & ";"
        s = s & CStr(mHotKey(i))
    Next i
    UiHotkeys_GetString = s
End Function

'================================================
' UiHotkeys_SetString
'================================================
Public Sub UiHotkeys_SetString(ByVal s As String)
    Dim parts() As String
    Dim i       As Long
    Dim j       As Long
    Dim d       As Double
    Dim n       As Long
    UiHotkeys_Reset
    If Len(s) = 0 Then Exit Sub
    If s = UI_HOTKEYS_LEGACY_DEFAULT Then Exit Sub
    parts = Split(s, ";")
    n = UBound(parts)
    For i = 0 To UI_HOT_COUNT - 1
        If i <= n Then
            d = val(parts(i))
            If d >= 0# And d <= 255# Then mHotKey(i) = CLng(d)
        End If
    Next i
    For i = 0 To UI_HOT_COUNT - 1
        If mHotKey(i) <> 0 Then
            For j = i + 1 To UI_HOT_COUNT - 1
                If mHotKey(j) = mHotKey(i) Then mHotKey(j) = 0
            Next j
        End If
    Next i
End Sub

'================================================
' UiKeys_Name
'================================================
Public Function UiKeys_Name(ByVal keyCode As Long) As String
    Select Case keyCode
    Case 0: UiKeys_Name = "(none)"
    Case 8: UiKeys_Name = "Backspace"
    Case 9: UiKeys_Name = "Tab"
    Case 13: UiKeys_Name = "Enter"
    Case 27: UiKeys_Name = "Esc"
    Case 32: UiKeys_Name = "Space"
    Case 33: UiKeys_Name = "Page Up"
    Case 34: UiKeys_Name = "Page Down"
    Case 35: UiKeys_Name = "End"
    Case 36: UiKeys_Name = "Home"
    Case 37: UiKeys_Name = "Left"
    Case 38: UiKeys_Name = "Up"
    Case 39: UiKeys_Name = "Right"
    Case 40: UiKeys_Name = "Down"
    Case 46: UiKeys_Name = "Delete"
    Case 48 To 57: UiKeys_Name = CStr(keyCode - 48)
    Case 65 To 90: UiKeys_Name = Chr$(keyCode)
    Case 96 To 105: UiKeys_Name = "Num " & CStr(keyCode - 96)
    Case 112 To 123: UiKeys_Name = "F" & CStr(keyCode - 111)
    Case 186: UiKeys_Name = ";"
    Case 187: UiKeys_Name = "="
    Case 188: UiKeys_Name = ","
    Case 189: UiKeys_Name = "-"
    Case 190: UiKeys_Name = "."
    Case 191: UiKeys_Name = "/"
    Case 192: UiKeys_Name = "`"
    Case 219: UiKeys_Name = "["
    Case 220: UiKeys_Name = "\"
    Case 221: UiKeys_Name = "]"
    Case 222: UiKeys_Name = "'"
    Case Else: UiKeys_Name = "Key " & CStr(keyCode)
    End Select
End Function

'================================================
' UiKeys_ReservedControl
'================================================
Public Function UiKeys_ReservedControl(ByVal keyCode As Long) As Boolean
    Select Case keyCode
    Case 9, 27
        UiKeys_ReservedControl = True
    End Select
End Function

'================================================
' UiKeys_MenuToggleEdge
'================================================
Public Function UiKeys_MenuToggleEdge(ByVal keyCode As Long) As Boolean
    If keyCode = 0 Then Exit Function
    If mMenuKeyDown Then Exit Function
    mMenuKeyDown = True
    mMenuHeldKey = keyCode
    UiKeys_MenuToggleEdge = True
End Function

'================================================
' UiKeys_MenuKeyUp
'================================================
Public Sub UiKeys_MenuKeyUp(ByVal keyCode As Long)
    If mMenuKeyDown And mMenuHeldKey = keyCode Then
        mMenuKeyDown = False
        mMenuHeldKey = 0
    End If
End Sub

'================================================
' UiKeys_ResetMenuKey
'================================================
Public Sub UiKeys_ResetMenuKey()
    mMenuKeyDown = False
    mMenuHeldKey = 0
End Sub

'================================================
' UiKeys_ActionForKey
'================================================
Public Function UiKeys_ActionForKey(ByVal keyCode As Long, ByVal shift As Long, ByRef action As Long) As Boolean
    action = UI_ACT_NONE
    Select Case keyCode
    Case 38: action = UI_ACT_UP
    Case 40: action = UI_ACT_DOWN
    Case 37: action = UI_ACT_LEFT
    Case 39: action = UI_ACT_RIGHT
    Case 13, 32: action = UI_ACT_CONFIRM
    Case 27: action = UI_ACT_BACK
    Case 9
        If (shift And 1) <> 0 Then action = UI_ACT_TAB_PREV Else action = UI_ACT_TAB_NEXT
    Case 33: action = UI_ACT_PAGE_UP
    Case 34: action = UI_ACT_PAGE_DOWN
    Case 36: action = UI_ACT_HOME
    Case 35: action = UI_ACT_END
    End Select
    UiKeys_ActionForKey = (action <> UI_ACT_NONE)
End Function

'================================================
' UiBindings_Init
'================================================
Public Sub UiBindings_Init(ByVal actionCount As Long)
    If actionCount < 0 Then actionCount = 0
    If actionCount > UI_BIND_MAX_ACTIONS Then actionCount = UI_BIND_MAX_ACTIONS
    zUiBindings_ActionCount = actionCount
    FillMemory gUiKeyBind(0), 256, 0
    FillMemory zUiBindings_Default(0), 256, 0
    mBuilt = True
End Sub

'================================================
' UiBindings_IsBuilt
'================================================
Public Function UiBindings_IsBuilt() As Boolean
    UiBindings_IsBuilt = mBuilt
End Function

'================================================
' UiBindings_AddDefault
'================================================
Public Sub UiBindings_AddDefault(ByVal actionId As Long, ByVal keyCode As Long)
    If Not mBuilt Then Exit Sub
    If actionId < 0 Or actionId >= zUiBindings_ActionCount Then Exit Sub
    If keyCode <= 0 Or keyCode > 255 Then Exit Sub
    If zUiBindings_Default(actionId) <> 0 Then Exit Sub
    zUiBindings_Default(actionId) = CByte(keyCode)
    gUiKeyBind(actionId) = CByte(keyCode)
End Sub

'================================================
' UiBindings_ResetDefaults
'================================================
Public Sub UiBindings_ResetDefaults()
    Dim a As Long
    If Not mBuilt Then Exit Sub
    For a = 0 To 255
        gUiKeyBind(a) = zUiBindings_Default(a)
    Next a
End Sub

'================================================
' UiBindings_BindAction
'================================================
Public Sub UiBindings_BindAction(ByVal actionId As Long, ByVal keyCode As Long)
    Dim a As Long
    If Not mBuilt Then Exit Sub
    If actionId < 0 Or actionId >= zUiBindings_ActionCount Then Exit Sub
    If keyCode <= 0 Or keyCode > 255 Then Exit Sub
    For a = 0 To zUiBindings_ActionCount - 1
        If gUiKeyBind(a) = keyCode Then gUiKeyBind(a) = 0
    Next a
    gUiKeyBind(actionId) = CByte(keyCode)
End Sub

'================================================
' UiBindings_RemoveKey
'================================================
Public Sub UiBindings_RemoveKey(ByVal keyCode As Long)
    Dim a As Long
    If Not mBuilt Then Exit Sub
    If keyCode <= 0 Or keyCode > 255 Then Exit Sub
    For a = 0 To zUiBindings_ActionCount - 1
        If gUiKeyBind(a) = keyCode Then gUiKeyBind(a) = 0
    Next a
End Sub

'================================================
' UiBindings_KeyInUse
'================================================
Public Function UiBindings_KeyInUse(ByVal keyCode As Long) As Boolean
    Dim a As Long
    If Not mBuilt Then Exit Function
    If keyCode <= 0 Or keyCode > 255 Then Exit Function
    For a = 0 To zUiBindings_ActionCount - 1
        If gUiKeyBind(a) = keyCode Then UiBindings_KeyInUse = True: Exit Function
    Next a
End Function

'================================================
' UiBindings_Display
'================================================
Public Function UiBindings_Display(ByVal actionId As Long) As String
    Dim keyCode As Long
    If Not mBuilt Then Exit Function
    If actionId < 0 Or actionId >= zUiBindings_ActionCount Then Exit Function
    keyCode = gUiKeyBind(actionId)
    If keyCode <> 0 Then
        UiBindings_Display = UiKeys_Name(keyCode)
    Else
        UiBindings_Display = "(none)"
    End If
End Function

'================================================
' UiBindings_GetString
'================================================
Public Function UiBindings_GetString() As String
    Dim a As Long
    Dim s As String
    If Not mBuilt Then Exit Function
    For a = 0 To zUiBindings_ActionCount - 1
        If a > 0 Then s = s & ";"
        If gUiKeyBind(a) <> 0 Then s = s & CStr(gUiKeyBind(a))
    Next a
    UiBindings_GetString = s
End Function

'================================================
' UiBindings_SetString
'================================================
Public Sub UiBindings_SetString(ByVal s As String, ByVal actionCount As Long)
    Dim parts() As String
    Dim keys()  As String
    Dim a       As Long
    Dim n       As Long
    Dim d       As Double
    Dim keyCode As Long
    If Not mBuilt Then Exit Sub
    If actionCount >= 0 And actionCount <= UI_BIND_MAX_ACTIONS Then zUiBindings_ActionCount = actionCount
    FillMemory gUiKeyBind(0), 256, 0
    If Len(s) = 0 Then Exit Sub
    parts = Split(s, ";")
    n = UBound(parts)
    For a = 0 To zUiBindings_ActionCount - 1
        If a <= n Then
            If Len(parts(a)) > 0 Then
                keys = Split(parts(a), ",")
                d = val(keys(0))
                If d > 0# And d <= 255# Then
                    keyCode = CLng(d)
                    If keyCode > 0 And keyCode <= 255 Then gUiKeyBind(a) = CByte(keyCode)
                End If
            End If
        End If
    Next a
End Sub

'================================================
' UiVideo_Init
'================================================
Public Sub UiVideo_Init(ByVal width As Long, ByVal height As Long, ByVal aspectW As Long, ByVal aspectH As Long)
    If width < 1 Then width = 1
    If height < 1 Then height = 1
    If aspectW < 1 Then aspectW = 4
    If aspectH < 1 Then aspectH = 3
    mWidth = width: mHeight = height
    zUiVideo_AspectW = aspectW: zUiVideo_AspectH = aspectH
    mBmi.bmiHeader.biSize = 40
    mBmi.bmiHeader.biWidth = width
    mBmi.bmiHeader.biHeight = -height
    mBmi.bmiHeader.biPlanes = 1
    mBmi.bmiHeader.biBitCount = 32
    mBmi.bmiHeader.biCompression = 0
    mBmi.bmiHeader.biSizeImage = width * height * 4
    zUiVideo_Ready = True
End Sub

'================================================
' UiVideo_Shutdown
'================================================
Public Sub UiVideo_Shutdown()
    If zUiVideo_BackBrush <> 0 Then
        DeleteObject zUiVideo_BackBrush
        zUiVideo_BackBrush = 0
    End If
    zUiVideo_BackR = 0: zUiVideo_BackG = 0: zUiVideo_BackB = 0
    zUiVideo_BackColorSet = False
    zUiVideo_Ready = False
End Sub

'================================================
' UiVideo_SetBackColor
'================================================
Public Sub UiVideo_SetBackColor(ByVal r As Long, ByVal g As Long, ByVal b As Long)
    If r < 0 Then r = 0
    If r > 255 Then r = 255
    If g < 0 Then g = 0
    If g > 255 Then g = 255
    If b < 0 Then b = 0
    If b > 255 Then b = 255
    If zUiVideo_BackColorSet And r = zUiVideo_BackR And g = zUiVideo_BackG And b = zUiVideo_BackB Then Exit Sub
    If zUiVideo_BackBrush <> 0 Then
        DeleteObject zUiVideo_BackBrush
        zUiVideo_BackBrush = 0
    End If
    zUiVideo_BackR = r: zUiVideo_BackG = g: zUiVideo_BackB = b
    zUiVideo_BackColorSet = True
    If r <> 0 Or g <> 0 Or b <> 0 Then zUiVideo_BackBrush = CreateSolidBrush(RGB(r, g, b))
End Sub

'================================================
' UiVideo_FillBack
'================================================
Private Sub UiVideo_FillBack(ByVal hdc As Long, ByVal w As Long, ByVal h As Long)
    Dim rc As RECT
    If zUiVideo_BackR = 0 And zUiVideo_BackG = 0 And zUiVideo_BackB = 0 Then
        PatBlt hdc, 0, 0, w, h, GDI_BLACKNESS
    Else
        If zUiVideo_BackBrush = 0 Then zUiVideo_BackBrush = CreateSolidBrush(RGB(zUiVideo_BackR, zUiVideo_BackG, zUiVideo_BackB))
        rc.left = 0: rc.top = 0: rc.Right = w: rc.Bottom = h
        Win32FillRect hdc, rc, zUiVideo_BackBrush
    End If
End Sub

'================================================
' UiVideo_DestRect
'================================================
Public Function UiVideo_DestRect(ByVal clientW As Long, ByVal clientH As Long, ByRef dx As Long, ByRef dy As Long, ByRef dw As Long, ByRef dh As Long) As Boolean
    If clientW < 8 Or clientH < 8 Then Exit Function
    If zUiVideo_AspectW < 1 Or zUiVideo_AspectH < 1 Then Exit Function
    If clientW * zUiVideo_AspectH > clientH * zUiVideo_AspectW Then
        dh = clientH
        dw = (clientH * zUiVideo_AspectW) \ zUiVideo_AspectH
    Else
        dw = clientW
        dh = (clientW * zUiVideo_AspectH) \ zUiVideo_AspectW
    End If
    If dw < 1 Then dw = 1
    If dh < 1 Then dh = 1
    dx = (clientW - dw) \ 2
    dy = (clientH - dh) \ 2
    UiVideo_DestRect = True
End Function

'================================================
' UiVideo_PaintPtr
'================================================
Public Sub UiVideo_PaintPtr(ByVal hdc As Long, ByVal clientW As Long, ByVal clientH As Long, ByVal dibPtr As Long, ByVal bilinear As Boolean)
    Dim dx As Long
    Dim dy As Long
    Dim dw As Long
    Dim dh As Long
    If Not zUiVideo_Ready Then Exit Sub
    If hdc = 0 Or clientW <= 0 Or clientH <= 0 Or dibPtr = 0 Then Exit Sub
    UiVideo_FillBack hdc, clientW, clientH
    If Not UiVideo_DestRect(clientW, clientH, dx, dy, dw, dh) Then Exit Sub
    If bilinear Then
        SetStretchBltMode hdc, GDI_HALFTONE
        SetBrushOrgEx hdc, 0, 0, 0
    Else
        SetStretchBltMode hdc, GDI_COLORONCOLOR
    End If
    StretchDIBits hdc, dx, dy, dw, dh, 0, 0, mWidth, mHeight, ByVal dibPtr, mBmi, 0, GDI_SRCCOPY
End Sub

'================================================
' UiVideo_SaveBmp
'================================================
Public Function UiVideo_SaveBmp(ByVal path As String, ByRef dib() As Long, ByVal width As Long, ByVal height As Long) As Boolean
    Dim f            As Long
    Dim x            As Long
    Dim y            As Long
    Dim c            As Long
    Dim pad          As Long
    Dim row()        As Byte
    Dim hdr(0 To 53) As Byte
    Dim n            As Long
    Dim r            As Long
    Dim g            As Long
    Dim b            As Long
    On Error GoTo Fail
    If Len(path) = 0 Then Exit Function
    If width < 1 Or height < 1 Then Exit Function
    If CDbl(width) * CDbl(height) > 100000000# Then Exit Function
    If CDbl(width) * 3# + 4# > 2147483647# Then Exit Function
    If UBound(dib) - LBound(dib) + 1 < width * height Then Exit Function
    pad = (4 - ((width * 3) Mod 4)) Mod 4
    n = height * (width * 3 + pad)
    PutU32B hdr, 0, &H4D42: PutU32B hdr, 2, 54 + n: PutU32B hdr, 10, 54
    PutU32B hdr, 14, 40: PutU32B hdr, 18, width: PutU32B hdr, 22, height
    PutU16B hdr, 26, 1: PutU16B hdr, 28, 24: PutU32B hdr, 34, n
    f = FreeFile
    Open path For Binary Access Write As #f
    Put #f, , hdr
    ReDim row(0 To width * 3 + pad - 1)
    For y = height - 1 To 0 Step -1
        For x = 0 To width - 1
            c = dib(y * width + x)
            r = (c \ 65536) And &HFF&
            g = (c \ 256) And &HFF&
            b = c And &HFF&
            row(x * 3) = CByte(b): row(x * 3 + 1) = CByte(g): row(x * 3 + 2) = CByte(r)
        Next x
        Put #f, , row
    Next y
    Close #f
    UiVideo_SaveBmp = True
    Exit Function
Fail:
    On Error Resume Next
    If f <> 0 Then Close #f
    On Error GoTo 0
    UiVideo_SaveBmp = False
End Function

'================================================
' UiVideo_SaveBmpPtr
'================================================
Public Function UiVideo_SaveBmpPtr(ByVal path As String, ByVal dibPtr As Long, ByVal width As Long, ByVal height As Long) As Boolean
    Dim f            As Long
    Dim x            As Long
    Dim y            As Long
    Dim c            As Long
    Dim pad          As Long
    Dim row()        As Byte
    Dim hdr(0 To 53) As Byte
    Dim n            As Long
    Dim r            As Long
    Dim g            As Long
    Dim b            As Long
    On Error GoTo Fail
    If Len(path) = 0 Then Exit Function
    If width < 1 Or height < 1 Or dibPtr = 0 Then Exit Function
    If CDbl(width) * CDbl(height) > 100000000# Then Exit Function
    If CDbl(width) * 3# + 4# > 2147483647# Then Exit Function
    pad = (4 - ((width * 3) Mod 4)) Mod 4
    n = height * (width * 3 + pad)
    PutU32B hdr, 0, &H4D42: PutU32B hdr, 2, 54 + n: PutU32B hdr, 10, 54
    PutU32B hdr, 14, 40: PutU32B hdr, 18, width: PutU32B hdr, 22, height
    PutU16B hdr, 26, 1: PutU16B hdr, 28, 24: PutU32B hdr, 34, n
    f = FreeFile
    Open path For Binary Access Write As #f
    Put #f, , hdr
    ReDim row(0 To width * 3 + pad - 1)
    For y = height - 1 To 0 Step -1
        For x = 0 To width - 1
            CopyMemory c, ByVal dibPtr + ((y * width + x) * 4), 4
            r = (c \ 65536) And &HFF&
            g = (c \ 256) And &HFF&
            b = c And &HFF&
            row(x * 3) = CByte(b): row(x * 3 + 1) = CByte(g): row(x * 3 + 2) = CByte(r)
        Next x
        Put #f, , row
    Next y
    Close #f
    UiVideo_SaveBmpPtr = True
    Exit Function
Fail:
    On Error Resume Next
    If f <> 0 Then Close #f
    On Error GoTo 0
    UiVideo_SaveBmpPtr = False
End Function

'================================================
' PutU16B
'================================================
Private Sub PutU16B(ByRef b() As Byte, ByVal off As Long, ByVal v As Long)
    b(off) = CByte(v And &HFF&): b(off + 1) = CByte((v \ 256) And &HFF&)
End Sub

'================================================
' PutU32B
'================================================
Private Sub PutU32B(ByRef b() As Byte, ByVal off As Long, ByVal v As Long)
    b(off) = CByte(v And &HFF&): b(off + 1) = CByte((v \ 256) And &HFF&)
    b(off + 2) = CByte((v \ 65536) And &HFF&)
    b(off + 3) = CByte(((v And &H7FFFFFFF) \ 16777216) And &HFF&)
End Sub

'================================================
' UiScreenshot_TakeDib
'================================================
Public Function UiScreenshot_TakeDib(ByVal baseDir As String, ByRef dib() As Long, ByVal width As Long, ByVal height As Long, ByRef outPath As String) As Boolean
    Dim d  As String
    Dim nm As String
    outPath = ""
    On Error GoTo Fail
    If Len(baseDir) = 0 Then Exit Function
    If Not UiSlots_EnsureDir(baseDir) Then Exit Function
    d = baseDir & "\screenshots"
    If Not UiSlots_EnsureDir(d) Then Exit Function
    nm = d & "\shot-" & Format$(now, "yyyymmdd-hhnnss") & ".bmp"
    If UiVideo_SaveBmp(nm, dib, width, height) Then
        outPath = nm
        UiScreenshot_TakeDib = True
    End If
    Exit Function
Fail:
    outPath = ""
    UiScreenshot_TakeDib = False
End Function

'================================================
' UiScreenshot_TakeDibPtr
'================================================
Public Function UiScreenshot_TakeDibPtr(ByVal baseDir As String, ByVal dibPtr As Long, ByVal width As Long, ByVal height As Long, ByRef outPath As String) As Boolean
    Dim d  As String
    Dim nm As String
    outPath = ""
    On Error GoTo Fail
    If Len(baseDir) = 0 Or dibPtr = 0 Then Exit Function
    If Not UiSlots_EnsureDir(baseDir) Then Exit Function
    d = baseDir & "\screenshots"
    If Not UiSlots_EnsureDir(d) Then Exit Function
    nm = d & "\shot-" & Format$(now, "yyyymmdd-hhnnss") & ".bmp"
    If UiVideo_SaveBmpPtr(nm, dibPtr, width, height) Then
        outPath = nm
        UiScreenshot_TakeDibPtr = True
    End If
    Exit Function
Fail:
    outPath = ""
    UiScreenshot_TakeDibPtr = False
End Function

'================================================
' InitArrays
'================================================
Private Sub InitArrays()
    zUiIni_Count = 0
    ReDim mKeys(0 To 31)
    ReDim mValues(0 To 31)
    mInit = True
End Sub

'================================================
' UiIni_Load
'================================================
Public Sub UiIni_Load(ByVal path As String)
    Dim f As Long
    Dim s As String
    Dim p As Long
    InitArrays
    If Len(path) = 0 Then Exit Sub
    f = 0
    On Error GoTo Done
    If Len(dir$(path)) = 0 Then Exit Sub
    f = FreeFile
    Open path For Input As #f
    Do While Not EOF(f)
        Line Input #f, s
        p = InStr(s, "=")
        If p > 1 Then
            If zUiIni_Count > UBound(mKeys) Then
                ReDim Preserve mKeys(0 To zUiIni_Count + 31)
                ReDim Preserve mValues(0 To zUiIni_Count + 31)
            End If
            mKeys(zUiIni_Count) = Trim$(left$(s, p - 1))
            mValues(zUiIni_Count) = Trim$(Mid$(s, p + 1))
            zUiIni_Count = zUiIni_Count + 1
        End If
    Loop
Done:
    On Error Resume Next
    If f <> 0 Then Close #f
    On Error GoTo 0
End Sub

'================================================
' UiIni_Get
'================================================
Public Function UiIni_Get(ByVal key As String, ByVal def As String) As String
    Dim i As Long
    If Not mInit Then InitArrays
    For i = 0 To zUiIni_Count - 1
        If StrComp(mKeys(i), key, vbTextCompare) = 0 Then UiIni_Get = mValues(i): Exit Function
    Next i
    UiIni_Get = def
End Function

'================================================
' UiIni_GetLong
'================================================
Public Function UiIni_GetLong(ByVal key As String, ByVal def As Long) As Long
    Dim s As String
    Dim d As Double
    On Error GoTo bad
    s = Trim$(UiIni_Get(key, ""))
    If Len(s) = 0 Then
        UiIni_GetLong = def
        Exit Function
    End If
    If Not IsNumeric(s) Then
        UiIni_GetLong = def
        Exit Function
    End If
    d = val(s)
    If d > 2147483647# Then
        UiIni_GetLong = 2147483647
    ElseIf d < -2147483648# Then
        UiIni_GetLong = -2147483648#
    Else
        UiIni_GetLong = CLng(d)
    End If
    Exit Function
bad:
    UiIni_GetLong = def
End Function

'================================================
' UiIni_GetBool
'================================================
Public Function UiIni_GetBool(ByVal key As String, ByVal def As Boolean) As Boolean
    Dim s As String
    s = LCase$(Trim$(UiIni_Get(key, "")))
    If s = "1" Or s = "true" Or s = "yes" Then
        UiIni_GetBool = True
    ElseIf s = "0" Or s = "false" Or s = "no" Then
        UiIni_GetBool = False
    Else
        UiIni_GetBool = def
    End If
End Function

'================================================
' UiIni_Set
'================================================
Public Sub UiIni_Set(ByVal key As String, ByVal value As String)
    Dim i As Long
    If Not mInit Then InitArrays
    If Len(key) = 0 Then Exit Sub
    If InStr(key, "=") > 0 Or InStr(key, vbCr) > 0 Or InStr(key, vbLf) > 0 Then Exit Sub
    value = Replace$(Replace$(value, vbCr, " "), vbLf, " ")
    For i = 0 To zUiIni_Count - 1
        If StrComp(mKeys(i), key, vbTextCompare) = 0 Then mValues(i) = value: Exit Sub
    Next i
    If zUiIni_Count > UBound(mKeys) Then
        ReDim Preserve mKeys(0 To zUiIni_Count + 31)
        ReDim Preserve mValues(0 To zUiIni_Count + 31)
    End If
    mKeys(zUiIni_Count) = key
    mValues(zUiIni_Count) = value
    zUiIni_Count = zUiIni_Count + 1
End Sub

'================================================
' UiIni_Save
'================================================
Public Sub UiIni_Save(ByVal path As String)
    Dim f As Long
    Dim i As Long
    If Not mInit Then InitArrays
    If Len(path) = 0 Then Exit Sub
    On Error GoTo Fail
    f = FreeFile
    Open path For Output As #f
    For i = 0 To zUiIni_Count - 1
        Print #f, mKeys(i) & "=" & mValues(i)
    Next i
    Close #f
    Exit Sub
Fail:
    On Error Resume Next
    If f <> 0 Then Close #f
    On Error GoTo 0
End Sub

'================================================
' UiFileDialog_Open
'================================================
Public Function UiFileDialog_Open(ByVal ownerHwnd As Long, ByVal startDir As String, ByVal title As String, ByVal filterPipes As String, ByVal defExt As String) As String
    Dim ofn     As OPENFILENAMEW
    Dim buf     As String
    Dim filter  As String
    Dim initDir As String
    Dim i       As Long
    Dim n       As Long
    Dim pos     As Long
    buf = String$(1024, vbNullChar)
    initDir = startDir
    If Len(initDir) > 0 Then
        If Not PathDirExists(initDir) Then initDir = ""
    End If
    filter = ""
    i = 1
    Do While i <= Len(filterPipes)
        pos = InStr(i, filterPipes, "|")
        If pos = 0 Then
            filter = filter & Mid$(filterPipes, i) & vbNullChar
            Exit Do
        End If
        filter = filter & Mid$(filterPipes, i, pos - i) & vbNullChar
        i = pos + 1
    Loop
    If Len(filter) = 0 Then filter = vbNullChar
    filter = filter & vbNullChar
    With ofn
        .lStructSize = Len(ofn)
        .hwndOwner = ownerHwnd
        .lpstrFilter = StrPtr(filter)
        .nFilterIndex = 1
        .lpstrFile = StrPtr(buf)
        .nMaxFile = Len(buf)
        .lpstrInitialDir = StrPtr(initDir)
        .lpstrTitle = StrPtr(title)
        .lpstrDefExt = StrPtr(defExt)
        .flags = OFN_EXPLORER Or OFN_FILEMUSTEXIST Or OFN_PATHMUSTEXIST Or OFN_NOCHANGEDIR
    End With
    If GetOpenFileNameW(ofn) = 0 Then
        UiFileDialog_Open = ""
        Exit Function
    End If
    n = InStr(1, buf, vbNullChar)
    If n <= 1 Then
        UiFileDialog_Open = ""
    Else
        UiFileDialog_Open = left$(buf, n - 1)
    End If
End Function

'================================================
' UiSlots_EnsureDir
'================================================
Public Function UiSlots_EnsureDir(ByVal folder As String) As Boolean
    Dim parent As String
    Dim p      As Long
    On Error GoTo Fail
    If Len(folder) = 0 Then Exit Function
    If Right$(folder, 1) = "\" Then
        If Len(folder) = 3 And Mid$(folder, 2, 1) = ":" Then
            UiSlots_EnsureDir = True
            Exit Function
        End If
        folder = left$(folder, Len(folder) - 1)
    End If
    If Len(dir$(folder, vbDirectory)) > 0 Then
        UiSlots_EnsureDir = True
        Exit Function
    End If
    p = InStrRev(folder, "\")
    If p > 1 Then
        parent = left$(folder, p - 1)
        If Len(parent) = 2 And Mid$(parent, 2, 1) = ":" Then
        Else
            If Not UiSlots_EnsureDir(parent) Then Exit Function
        End If
    End If
    MkDir folder
    UiSlots_EnsureDir = True
    Exit Function
Fail:
    UiSlots_EnsureDir = False
End Function

'================================================
' UiSlots_MakePath
'================================================
Public Function UiSlots_MakePath(ByVal baseDir As String, ByVal stem As String, ByVal ext As String) As String
    If Len(baseDir) = 0 Then Exit Function
    If Len(baseDir) > 3 And Right$(baseDir, 1) = "\" Then baseDir = left$(baseDir, Len(baseDir) - 1)
    UiSlots_EnsureDir baseDir
    UiSlots_MakePath = baseDir & "\" & stem & ext
End Function

'================================================
' UiGamepad_InvalidateCache
'================================================
Public Sub UiGamepad_InvalidateCache()
    zUiGamepad_CountValid = False
    zUiGamepad_Probed(0) = False
    zUiGamepad_Probed(1) = False
    zUiGamepad_Connected(0) = False
    zUiGamepad_Connected(1) = False
End Sub

'================================================
' UiGamepad_Count
'================================================
Public Function UiGamepad_Count() As Long
    If Not zUiGamepad_CountValid Then
        zUiGamepad_Count = joyGetNumDevs()
        If zUiGamepad_Count > 2 Then zUiGamepad_Count = 2
        If zUiGamepad_Count < 0 Then zUiGamepad_Count = 0
        zUiGamepad_CountValid = True
    End If
    UiGamepad_Count = zUiGamepad_Count
End Function

'================================================
' UiGamepad_IsProbed
'================================================
Public Function UiGamepad_IsProbed(ByVal padIndex As Long) As Boolean
    If padIndex < 0 Or padIndex > 1 Then Exit Function
    UiGamepad_IsProbed = zUiGamepad_Probed(padIndex)
End Function

'================================================
' UiGamepad_IsConnected
'================================================
Public Function UiGamepad_IsConnected(ByVal padIndex As Long) As Boolean
    If padIndex < 0 Or padIndex > 1 Then Exit Function
    UiGamepad_IsConnected = zUiGamepad_Probed(padIndex) And zUiGamepad_Connected(padIndex)
End Function

'================================================
' UiGamepad_ReadPad
'================================================
Public Function UiGamepad_ReadPad(ByVal padIndex As Long, ByRef mask As Long, ByRef buttons As Long) As Boolean
    Dim info As JOYINFOEX
    Dim rc   As Long
    Dim x    As Long
    Dim y    As Long
    Dim pov  As Long
    Dim btns As Long
    Dim m    As Long
    mask = 0: buttons = 0
    If padIndex < 0 Or padIndex > 1 Then Exit Function
    If UiGamepad_Count() <= padIndex Then
        zUiGamepad_Probed(padIndex) = True
        zUiGamepad_Connected(padIndex) = False
        Exit Function
    End If
    info.dwSize = Len(info)
    info.dwFlags = UI_PAD_JOY_FLAGS
    rc = joyGetPosEx(padIndex, info)
    zUiGamepad_Probed(padIndex) = True
    If rc <> 0 Then
        zUiGamepad_Connected(padIndex) = False
        Exit Function
    End If
    zUiGamepad_Connected(padIndex) = True
    buttons = info.dwButtons
    x = info.dwXpos: y = info.dwYpos: pov = info.dwPOV: btns = info.dwButtons
    If x < 12000 Then m = m Or UI_PAD_LEFT
    If x > 53000 Then m = m Or UI_PAD_RIGHT
    If y < 12000 Then m = m Or UI_PAD_UP
    If y > 53000 Then m = m Or UI_PAD_DOWN
    If pov <> UI_PAD_POV_CENTERED And (pov And &HFFFF&) <> UI_PAD_POV_CENTERED Then
        Select Case (pov \ 4500) And 7
        Case 0: m = m Or UI_PAD_UP
        Case 1: m = m Or UI_PAD_UP Or UI_PAD_RIGHT
        Case 2: m = m Or UI_PAD_RIGHT
        Case 3: m = m Or UI_PAD_DOWN Or UI_PAD_RIGHT
        Case 4: m = m Or UI_PAD_DOWN
        Case 5: m = m Or UI_PAD_DOWN Or UI_PAD_LEFT
        Case 6: m = m Or UI_PAD_LEFT
        Case 7: m = m Or UI_PAD_UP Or UI_PAD_LEFT
        End Select
    End If
    If (btns And 1) <> 0 Then m = m Or UI_PAD_FIRE1
    If (btns And 2) <> 0 Then m = m Or UI_PAD_FIRE2
    If (btns And 4) <> 0 Then m = m Or UI_PAD_FIRE1
    If (btns And 8) <> 0 Then m = m Or UI_PAD_FIRE2
    If (btns And 16) <> 0 Then m = m Or UI_PAD_FIRE1
    If (btns And 32) <> 0 Then m = m Or UI_PAD_FIRE2
    mask = m
    UiGamepad_ReadPad = True
End Function

'================================================
' UiGamepad_ReadMask
'================================================
Public Function UiGamepad_ReadMask(ByVal padIndex As Long) As Long
    Dim m As Long
    Dim b As Long
    If UiGamepad_ReadPad(padIndex, m, b) Then UiGamepad_ReadMask = m
End Function

'================================================
' UiGamepad_ReadButtons
'================================================
Public Function UiGamepad_ReadButtons(ByVal padIndex As Long) As Long
    Dim m As Long
    Dim b As Long
    If UiGamepad_ReadPad(padIndex, m, b) Then UiGamepad_ReadButtons = b
End Function

'================================================
' UiGamepad_ButtonBit
'================================================
Private Function UiGamepad_ButtonBit(ByVal buttons As Long, ByVal buttonNumber As Long) As Boolean
    If buttonNumber < 1 Or buttonNumber > 32 Then Exit Function
    Select Case buttonNumber
    Case 31
        UiGamepad_ButtonBit = ((buttons And &H40000000) <> 0)
    Case 32
        UiGamepad_ButtonBit = ((buttons And &H80000000) <> 0)
    Case Else
        UiGamepad_ButtonBit = ((buttons And CLng(2 ^ (buttonNumber - 1))) <> 0)
    End Select
End Function

'================================================
' UiGamepad_ControlBitMask
'================================================
Public Function UiGamepad_ControlBitMask(ByVal control As Long) As Long
    Select Case control
    Case UI_PADCTL_UP: UiGamepad_ControlBitMask = UI_PAD_UP
    Case UI_PADCTL_DOWN: UiGamepad_ControlBitMask = UI_PAD_DOWN
    Case UI_PADCTL_LEFT: UiGamepad_ControlBitMask = UI_PAD_LEFT
    Case UI_PADCTL_RIGHT: UiGamepad_ControlBitMask = UI_PAD_RIGHT
    Case UI_PADCTL_FIRE1: UiGamepad_ControlBitMask = UI_PAD_FIRE1
    Case UI_PADCTL_FIRE2: UiGamepad_ControlBitMask = UI_PAD_FIRE2
    End Select
End Function

'================================================
' UiGamepad_CodeValid
'================================================
Public Function UiGamepad_CodeValid(ByVal padCode As Long) As Boolean
    Dim pad As Long
    Dim ctl As Long
    If padCode <= 0 Then Exit Function
    pad = padCode \ 256
    ctl = padCode And 255
    If pad < 0 Or pad > 1 Then Exit Function
    If (ctl >= UI_PADCTL_UP And ctl <= UI_PADCTL_FIRE2) Or (ctl > UI_PADCTL_BTN_BASE And ctl <= UI_PADCTL_BTN_BASE + 32) Then
        UiGamepad_CodeValid = True
    End If
End Function

'================================================
' UiGamepad_MakeCode
'================================================
Public Function UiGamepad_MakeCode(ByVal padIndex As Long, ByVal control As Long) As Long
    If padIndex < 0 Or padIndex > 1 Then Exit Function
    If control < UI_PADCTL_UP Or control > UI_PADCTL_BTN_BASE + 32 Then Exit Function
    If control > UI_PADCTL_FIRE2 And control <= UI_PADCTL_BTN_BASE Then Exit Function
    UiGamepad_MakeCode = padIndex * 256 + control
End Function

'================================================
' UiGamepad_ControlDown
'================================================
Public Function UiGamepad_ControlDown(ByVal padCode As Long) As Boolean
    Dim pad As Long
    Dim ctl As Long
    If Not UiGamepad_CodeValid(padCode) Then Exit Function
    pad = padCode \ 256
    ctl = padCode And 255
    If ctl > UI_PADCTL_BTN_BASE Then
        UiGamepad_ControlDown = UiGamepad_ButtonBit(gUiPadButtons(pad), ctl - UI_PADCTL_BTN_BASE)
    Else
        UiGamepad_ControlDown = ((gUiPadState(pad) And UiGamepad_ControlBitMask(ctl)) <> 0)
    End If
End Function

'================================================
' UiGamepad_RawButtonName
'================================================
Private Function UiGamepad_RawButtonName(ByVal buttonNumber As Long) As String
    Select Case buttonNumber
    Case 1: UiGamepad_RawButtonName = "A"
    Case 2: UiGamepad_RawButtonName = "B"
    Case 3: UiGamepad_RawButtonName = "X"
    Case 4: UiGamepad_RawButtonName = "Y"
    Case 5: UiGamepad_RawButtonName = "L"
    Case 6: UiGamepad_RawButtonName = "R"
    Case 7: UiGamepad_RawButtonName = "Select"
    Case 8: UiGamepad_RawButtonName = "Start"
    Case Else: UiGamepad_RawButtonName = "Btn " & CStr(buttonNumber)
    End Select
End Function

'================================================
' UiGamepad_RawButtonShortName
'================================================
Private Function UiGamepad_RawButtonShortName(ByVal buttonNumber As Long) As String
    Select Case buttonNumber
    Case 1: UiGamepad_RawButtonShortName = "A"
    Case 2: UiGamepad_RawButtonShortName = "B"
    Case 3: UiGamepad_RawButtonShortName = "X"
    Case 4: UiGamepad_RawButtonShortName = "Y"
    Case 5: UiGamepad_RawButtonShortName = "L"
    Case 6: UiGamepad_RawButtonShortName = "R"
    Case 7: UiGamepad_RawButtonShortName = "Sel"
    Case 8: UiGamepad_RawButtonShortName = "Start"
    Case Else: UiGamepad_RawButtonShortName = "B" & CStr(buttonNumber)
    End Select
End Function

'================================================
' UiGamepad_CodeName
'================================================
Public Function UiGamepad_CodeName(ByVal padCode As Long) As String
    Dim pad As Long
    Dim ctl As Long
    Dim nm  As String
    If Not UiGamepad_CodeValid(padCode) Then Exit Function
    pad = padCode \ 256
    ctl = padCode And 255
    Select Case ctl
    Case UI_PADCTL_UP: nm = "Up"
    Case UI_PADCTL_DOWN: nm = "Down"
    Case UI_PADCTL_LEFT: nm = "Left"
    Case UI_PADCTL_RIGHT: nm = "Right"
    Case UI_PADCTL_FIRE1: nm = "Fire 1"
    Case UI_PADCTL_FIRE2: nm = "Fire 2"
    Case Else
        If ctl > UI_PADCTL_BTN_BASE Then nm = UiGamepad_RawButtonName(ctl - UI_PADCTL_BTN_BASE)
    End Select
    If Len(nm) > 0 Then UiGamepad_CodeName = "Pad " & CStr(pad) & " " & nm
End Function

'================================================
' UiGamepad_CodeShortName
'================================================
Public Function UiGamepad_CodeShortName(ByVal padCode As Long) As String
    Dim pad As Long
    Dim ctl As Long
    Dim nm  As String
    If Not UiGamepad_CodeValid(padCode) Then Exit Function
    pad = padCode \ 256
    ctl = padCode And 255
    Select Case ctl
    Case UI_PADCTL_UP: nm = "Up"
    Case UI_PADCTL_DOWN: nm = "Dn"
    Case UI_PADCTL_LEFT: nm = "Lt"
    Case UI_PADCTL_RIGHT: nm = "Rt"
    Case UI_PADCTL_FIRE1: nm = "F1"
    Case UI_PADCTL_FIRE2: nm = "F2"
    Case Else
        If ctl > UI_PADCTL_BTN_BASE Then nm = UiGamepad_RawButtonShortName(ctl - UI_PADCTL_BTN_BASE)
    End Select
    If Len(nm) > 0 Then UiGamepad_CodeShortName = "P" & CStr(pad) & " " & nm
End Function

'================================================
' UiWindow_FormatRect
'================================================
Public Function UiWindow_FormatRect(ByVal x As Long, ByVal y As Long, ByVal w As Long, ByVal h As Long) As String
    UiWindow_FormatRect = CStr(x) & "," & CStr(y) & "," & CStr(w) & "," & CStr(h)
End Function

'================================================
' UiWindow_ParseRect
'================================================
Public Function UiWindow_ParseRect(ByVal s As String, ByRef x As Long, ByRef y As Long, ByRef w As Long, ByRef h As Long) As Boolean
    Dim parts() As String
    Dim tx      As Long
    Dim ty      As Long
    Dim tw      As Long
    Dim th      As Long
    If Len(Trim$(s)) = 0 Then Exit Function
    parts = Split(s, ",")
    If UBound(parts) <> 3 Then Exit Function
    On Error GoTo Fail
    tx = CLng(Trim$(parts(0)))
    ty = CLng(Trim$(parts(1)))
    tw = CLng(Trim$(parts(2)))
    th = CLng(Trim$(parts(3)))
    If tw <= 0 Or th <= 0 Then Exit Function
    If tx < -1000000 Or tx > 1000000 Or ty < -1000000 Or ty > 1000000 Then Exit Function
    If tw > 1000000 Or th > 1000000 Then Exit Function
    x = tx: y = ty: w = tw: h = th
    UiWindow_ParseRect = True
    Exit Function
Fail:
    UiWindow_ParseRect = False
End Function

'================================================
' UiWindow_GetPlacementString
'================================================
Public Function UiWindow_GetPlacementString(ByVal hWnd As Long) As String
    Dim rc As RECT
    Dim w  As Long
    Dim h  As Long
    If hWnd = 0 Then Exit Function
    If IsIconic(hWnd) <> 0 Or IsZoomed(hWnd) <> 0 Then Exit Function
    If GetWindowRect(hWnd, rc) = 0 Then Exit Function
    w = rc.Right - rc.left
    h = rc.Bottom - rc.top
    If w <= 0 Or h <= 0 Then Exit Function
    UiWindow_GetPlacementString = UiWindow_FormatRect(rc.left, rc.top, w, h)
End Function

'================================================
' UiWindow_ApplyOrCenter
'================================================
Public Sub UiWindow_ApplyOrCenter(ByVal hWnd As Long, ByVal placement As String, ByVal minW As Long, ByVal minH As Long)
    Dim x       As Long
    Dim y       As Long
    Dim w       As Long
    Dim h       As Long
    Dim have    As Boolean
    Dim rc      As RECT
    Dim savedRc As RECT
    Dim mi      As MONITORINFO
    Dim hMon    As Long
    Dim monW    As Long
    Dim monH    As Long
    If hWnd = 0 Then Exit Sub
    If IsIconic(hWnd) <> 0 Or IsZoomed(hWnd) <> 0 Then Exit Sub
    If minW < 1 Then minW = 1
    If minH < 1 Then minH = 1
    have = UiWindow_ParseRect(placement, x, y, w, h)
    If have Then
        If w < minW Or h < minH Then have = False
    End If
    If have Then
        savedRc.left = x
        savedRc.top = y
        savedRc.Right = x + w
        savedRc.Bottom = y + h
        hMon = MonitorFromRect(savedRc, MONITOR_DEFAULTTONULL)
        If hMon = 0 Then have = False
    End If
    If have Then
        mi.cbSize = Len(mi)
        If GetMonitorInfoW(hMon, mi) = 0 Then have = False
    End If
    If have Then
        monW = mi.rcWork.Right - mi.rcWork.left
        monH = mi.rcWork.Bottom - mi.rcWork.top
        If w > monW Then w = monW
        If h > monH Then h = monH
        If x < mi.rcWork.left Then x = mi.rcWork.left
        If y < mi.rcWork.top Then y = mi.rcWork.top
        If x + w > mi.rcWork.Right Then x = mi.rcWork.Right - w
        If y + h > mi.rcWork.Bottom Then y = mi.rcWork.Bottom - h
        If x < mi.rcWork.left Then x = mi.rcWork.left
        If y < mi.rcWork.top Then y = mi.rcWork.top
        SetWindowPos hWnd, HWND_TOP, x, y, w, h, SWP_NOZORDER Or SWP_NOACTIVATE
        Exit Sub
    End If
    hMon = MonitorFromWindow(hWnd, MONITOR_DEFAULTTONEAREST)
    mi.cbSize = Len(mi)
    If hMon = 0 Or GetMonitorInfoW(hMon, mi) = 0 Then Exit Sub
    If GetWindowRect(hWnd, rc) = 0 Then Exit Sub
    w = rc.Right - rc.left
    h = rc.Bottom - rc.top
    If w < minW Then w = minW
    If h < minH Then h = minH
    monW = mi.rcWork.Right - mi.rcWork.left
    monH = mi.rcWork.Bottom - mi.rcWork.top
    If w > monW Then w = monW
    If h > monH Then h = monH
    x = mi.rcWork.left + (monW - w) \ 2
    y = mi.rcWork.top + (monH - h) \ 2
    SetWindowPos hWnd, HWND_TOP, x, y, w, h, SWP_NOZORDER Or SWP_NOACTIVATE
End Sub

'================================================
' UiPointer_Init
'================================================
Public Sub UiPointer_Init(ByVal targetForm As Object)
    Set zUiPointer_Form = targetForm
    mMode = UI_POINTER_IDLE
    mActivityPending = True
    mLastActivityMs = 0
    mInitialized = True
    mApplyingPointer = False
    mHasMousePos = False
    mHidden = True
    UiPointer_ApplyHidden False
End Sub

'================================================
' UiPointer_Shutdown
'================================================
Public Sub UiPointer_Shutdown()
    UiPointer_ApplyHidden False
    Set zUiPointer_Form = Nothing
    mInitialized = False
    mActivityPending = False
    mHasMousePos = False
End Sub

'================================================
' UiPointer_SetMode
'================================================
Public Sub UiPointer_SetMode(ByVal mode As Long)
    If mode < 0 Or mode >= UI_POINTER_COUNT Then mode = UI_POINTER_IDLE
    mMode = mode
    mActivityPending = True
    If mMode = UI_POINTER_ALWAYS Then
        UiPointer_ApplyHidden True
    Else
        UiPointer_ApplyHidden False
    End If
End Sub

'================================================
' UiPointer_GetMode
'================================================
Public Function UiPointer_GetMode() As Long
    UiPointer_GetMode = mMode
End Function

'================================================
' UiPointer_IsHidden
'================================================
Public Function UiPointer_IsHidden() As Boolean
    UiPointer_IsHidden = mHidden
End Function

'================================================
' UiPointer_Elapsed
'================================================
Private Function UiPointer_Elapsed(ByVal nowMs As Long, ByVal sinceMs As Long) As Double
    Dim d As Double
    d = CDbl(nowMs) - CDbl(sinceMs)
    If d < -2147483648# Then d = d + 4294967296#
    If d < 0# Then d = 0#
    UiPointer_Elapsed = d
End Function

'================================================
' UiPointer_MouseMove
'================================================
Public Sub UiPointer_MouseMove(ByVal x As Single, ByVal y As Single)
    If mHasMousePos Then
        If x = mLastMouseX And y = mLastMouseY Then Exit Sub
    End If
    mLastMouseX = x
    mLastMouseY = y
    mHasMousePos = True
    UiPointer_MouseActivity
End Sub

'================================================
' UiPointer_MouseDown
'================================================
Public Sub UiPointer_MouseDown()
    UiPointer_MouseActivity
End Sub

'================================================
' UiPointer_MouseUp
'================================================
Public Sub UiPointer_MouseUp()
    UiPointer_MouseActivity
End Sub

'================================================
' UiPointer_Tick
'================================================
Public Sub UiPointer_Tick(ByVal nowMs As Long)
    If Not mInitialized Then Exit Sub
    If mActivityPending Then
        mLastActivityMs = nowMs
        mActivityPending = False
    End If
    Select Case mMode
    Case UI_POINTER_NEVER
        UiPointer_ApplyHidden False
    Case UI_POINTER_ALWAYS
        UiPointer_ApplyHidden True
    Case Else
        If UiPointer_Elapsed(nowMs, mLastActivityMs) >= CDbl(UI_POINTER_IDLE_MS) Then
            UiPointer_ApplyHidden True
        Else
            UiPointer_ApplyHidden False
        End If
    End Select
End Sub

'================================================
' UiPointer_TimeLeft
'================================================
Public Function UiPointer_TimeLeft(ByVal nowMs As Long) As Long
    Dim left As Double
    If Not mInitialized Then Exit Function
    If mMode <> UI_POINTER_IDLE Or mHidden Or mActivityPending Then Exit Function
    left = CDbl(UI_POINTER_IDLE_MS) - UiPointer_Elapsed(nowMs, mLastActivityMs)
    If left > 0# Then
        If left > 2147483647# Then left = 2147483647#
        UiPointer_TimeLeft = CLng(left)
    End If
End Function

'================================================
' UiPointer_MouseActivity
'================================================
Private Sub UiPointer_MouseActivity()
    If Not mInitialized Then Exit Sub
    If mApplyingPointer Then Exit Sub
    mActivityPending = True
    If mMode = UI_POINTER_ALWAYS Then
        UiPointer_ApplyHidden True
    Else
        UiPointer_ApplyHidden False
    End If
End Sub

'================================================
' UiPointer_ApplyHidden
'================================================
Private Sub UiPointer_ApplyHidden(ByVal hide As Boolean)
    If hide = mHidden Then Exit Sub
    mHidden = hide
    If zUiPointer_Form Is Nothing Then Exit Sub
    On Error GoTo Fail
    mApplyingPointer = True
    If hide Then
        zUiPointer_Form.MousePointer = 99
    Else
        zUiPointer_Form.MousePointer = 0
    End If
    mApplyingPointer = False
    Exit Sub
Fail:
    mApplyingPointer = False
End Sub

#If RETROUI_SHELL Then
'================================================
' RetroInput_ResetRegistry
'================================================
Public Sub RetroInput_ResetRegistry()
    Dim i As Long
    zRetroInput_ActionCount = 0
    mFinalized = False
    For i = 0 To RETRO_SHELL_MAX_ACTIONS - 1
        mActionLabel(i) = ""
        mActionIcon(i) = -1
        zRetroInput_DefaultKey(i) = 0
        zRetroInput_DefaultPad(i) = 0
    Next i
    ClearKeyState
    gUiPadState(0) = 0
    gUiPadState(1) = 0
    gUiPadButtons(0) = 0
    gUiPadButtons(1) = 0
    UiGamepad_InvalidateCache
    mPadPollNext = 0
    For i = 0 To 255
        gUiPadBind(i) = 0
    Next i
    zRetroInput_PadSuppress(0) = False
    zRetroInput_PadSuppress(1) = False
End Sub

'================================================
' RetroInput_DefineActionAt
'================================================
Public Function RetroInput_DefineActionAt(ByVal actionId As Long, ByVal label As String, ByVal iconId As Long) As Long
    If actionId < 0 Or actionId >= RETRO_SHELL_MAX_ACTIONS Then RetroInput_DefineActionAt = -1: Exit Function
    mActionLabel(actionId) = label
    mActionIcon(actionId) = iconId
    zRetroInput_DefaultKey(actionId) = 0
    zRetroInput_DefaultPad(actionId) = 0
    If actionId >= zRetroInput_ActionCount Then zRetroInput_ActionCount = actionId + 1
    RetroInput_DefineActionAt = actionId
End Function

'================================================
' RetroInput_AddDefaultKey
'================================================
Public Sub RetroInput_AddDefaultKey(ByVal actionId As Long, ByVal keyCode As Long)
    If actionId < 0 Or actionId >= zRetroInput_ActionCount Then Exit Sub
    If keyCode <= 0 Or keyCode > 255 Then Exit Sub
    If zRetroInput_DefaultKey(actionId) <> 0 Then Exit Sub
    zRetroInput_DefaultKey(actionId) = CByte(keyCode)
End Sub

'================================================
' RetroInput_KeyboardIsAzerty
'================================================
Public Function RetroInput_KeyboardIsAzerty() As Boolean
    If Not mLayoutChecked Then
        mAzertyLayout = (MapVirtualKeyA(&H57&, 0&) = &H2C&)
        mLayoutChecked = True
    End If
    RetroInput_KeyboardIsAzerty = mAzertyLayout
End Function

'================================================
' RetroInput_DefaultKeyForLayout
'================================================
Public Function RetroInput_DefaultKeyForLayout(ByVal inputRole As Long, ByVal azerty As Boolean, Optional ByVal player As Long = 1) As Long
    If player <> 1 Then Exit Function
    Select Case inputRole
    Case RETRO_INPUT_UP: RetroInput_DefaultKeyForLayout = 38
    Case RETRO_INPUT_DOWN: RetroInput_DefaultKeyForLayout = 40
    Case RETRO_INPUT_LEFT: RetroInput_DefaultKeyForLayout = 37
    Case RETRO_INPUT_RIGHT: RetroInput_DefaultKeyForLayout = 39
    Case RETRO_INPUT_BTN1: RetroInput_DefaultKeyForLayout = 88
    Case RETRO_INPUT_BTN2: RetroInput_DefaultKeyForLayout = 67
    Case RETRO_INPUT_BTN3: RetroInput_DefaultKeyForLayout = 83
    Case RETRO_INPUT_BTN4: RetroInput_DefaultKeyForLayout = 68
    Case RETRO_INPUT_START: RetroInput_DefaultKeyForLayout = 13
    Case RETRO_INPUT_SELECT: RetroInput_DefaultKeyForLayout = 32
    End Select
End Function

'================================================
' RetroInput_DefaultKey
'================================================
Public Function RetroInput_DefaultKey(ByVal inputRole As Long, Optional ByVal player As Long = 1) As Long
    RetroInput_DefaultKey = RetroInput_DefaultKeyForLayout(inputRole, RetroInput_KeyboardIsAzerty(), player)
End Function

'================================================
' RetroInput_AddDefaultKeyForRole
'================================================
Public Sub RetroInput_AddDefaultKeyForRole(ByVal actionId As Long, ByVal inputRole As Long, Optional ByVal player As Long = 1)
    Dim keyCode As Long
    keyCode = RetroInput_DefaultKey(inputRole, player)
    If keyCode > 0 Then RetroInput_AddDefaultKey actionId, keyCode
End Sub

'================================================
' RetroInput_AddDefaultPad
'================================================
Public Sub RetroInput_AddDefaultPad(ByVal actionId As Long, ByVal padCode As Long)
    If actionId < 0 Or actionId >= zRetroInput_ActionCount Then Exit Sub
    If Not UiGamepad_CodeValid(padCode) Then Exit Sub
    If zRetroInput_DefaultPad(actionId) <> 0 Then Exit Sub
    zRetroInput_DefaultPad(actionId) = padCode
End Sub

'================================================
' RetroInput_FinalizeBindings
'================================================
Public Sub RetroInput_FinalizeBindings()
    Dim a As Long
    UiBindings_Init zRetroInput_ActionCount
    For a = 0 To 255
        gUiPadBind(a) = 0
    Next a
    For a = 0 To zRetroInput_ActionCount - 1
        If zRetroInput_DefaultKey(a) <> 0 Then UiBindings_AddDefault a, zRetroInput_DefaultKey(a)
        If zRetroInput_DefaultPad(a) <> 0 Then gUiPadBind(a) = zRetroInput_DefaultPad(a)
    Next a
    mFinalized = True
End Sub

'================================================
' RetroInput_IsReady
'================================================
Public Function RetroInput_IsReady() As Boolean
    RetroInput_IsReady = mFinalized
End Function

'================================================
' RetroInput_ActionCount
'================================================
Public Function RetroInput_ActionCount() As Long
    RetroInput_ActionCount = zRetroInput_ActionCount
End Function

'================================================
' RetroInput_ActionLabel
'================================================
Public Function RetroInput_ActionLabel(ByVal actionId As Long) As String
    If actionId >= 0 And actionId < zRetroInput_ActionCount Then RetroInput_ActionLabel = mActionLabel(actionId)
End Function

'================================================
' RetroInput_ActionIcon
'================================================
Public Function RetroInput_ActionIcon(ByVal actionId As Long) As Long
    If actionId >= 0 And actionId < zRetroInput_ActionCount Then
        RetroInput_ActionIcon = mActionIcon(actionId)
    Else
        RetroInput_ActionIcon = -1
    End If
End Function

'================================================
' RetroInput_Display
'================================================
Public Function RetroInput_Display(ByVal actionId As Long) As String
    If Not mFinalized Then Exit Function
    RetroInput_Display = UiBindings_Display(actionId)
End Function

'================================================
' RetroInput_GetBindingsString
'================================================
Public Function RetroInput_GetBindingsString() As String
    If Not mFinalized Then Exit Function
    RetroInput_GetBindingsString = UiBindings_GetString()
End Function

'================================================
' RetroInput_SetBindingsString
'================================================
Public Sub RetroInput_SetBindingsString(ByVal s As String)
    If Not mFinalized Then RetroInput_FinalizeBindings
    UiBindings_SetString s, zRetroInput_ActionCount
End Sub

'================================================
' RetroInput_PadDisplay
'================================================
Public Function RetroInput_PadDisplay(ByVal actionId As Long) As String
    Dim nm As String
    If actionId < 0 Or actionId >= zRetroInput_ActionCount Then Exit Function
    nm = UiGamepad_CodeName(gUiPadBind(actionId))
    If Len(nm) > 0 Then
        RetroInput_PadDisplay = nm
    Else
        RetroInput_PadDisplay = "(none)"
    End If
End Function

'================================================
' RetroInput_CombinedDisplay
'================================================
Public Function RetroInput_CombinedDisplay(ByVal actionId As Long) As String
    Dim ks As String
    Dim ps As String
    If actionId < 0 Or actionId >= zRetroInput_ActionCount Then Exit Function
    ks = RetroInput_Display(actionId)
    If Len(ks) = 0 Then ks = "(none)"
    If Not zRetroInput_GamepadEnabled Then
        RetroInput_CombinedDisplay = ks
        Exit Function
    End If
    ps = UiGamepad_CodeShortName(gUiPadBind(actionId))
    If Len(ps) = 0 Then ps = "(none)"
    RetroInput_CombinedDisplay = ks & " / " & ps
End Function

'================================================
' RetroInput_CombinedFullDisplay
'================================================
Public Function RetroInput_CombinedFullDisplay(ByVal actionId As Long) As String
    Dim ks As String
    Dim ps As String
    If actionId < 0 Or actionId >= zRetroInput_ActionCount Then Exit Function
    ks = RetroInput_Display(actionId)
    If Len(ks) = 0 Then ks = "(none)"
    If Not zRetroInput_GamepadEnabled Then
        RetroInput_CombinedFullDisplay = ks
        Exit Function
    End If
    ps = RetroInput_PadDisplay(actionId)
    If Len(ps) = 0 Then ps = "(none)"
    RetroInput_CombinedFullDisplay = ks & " / " & ps
End Function

'================================================
' RetroInput_GetPadBindingsString
'================================================
Public Function RetroInput_GetPadBindingsString() As String
    Dim a As Long
    Dim s As String
    If Not mFinalized Then Exit Function
    For a = 0 To zRetroInput_ActionCount - 1
        If a > 0 Then s = s & ";"
        If gUiPadBind(a) <> 0 Then s = s & CStr(gUiPadBind(a))
    Next a
    RetroInput_GetPadBindingsString = s
End Function

'================================================
' RetroInput_SetPadBindingsString
'================================================
Public Sub RetroInput_SetPadBindingsString(ByVal s As String)
    Dim parts() As String
    Dim a       As Long
    Dim n       As Long
    Dim d       As Double
    Dim padCode As Long
    If Not mFinalized Then Exit Sub
    For a = 0 To 255
        gUiPadBind(a) = 0
    Next a
    If Len(s) = 0 Then Exit Sub
    parts = Split(s, ";")
    n = UBound(parts)
    For a = 0 To zRetroInput_ActionCount - 1
        If a <= n Then
            If Len(parts(a)) > 0 Then
                d = val(parts(a))
                If d > 0# And d <= 512# Then
                    padCode = CLng(d)
                    If UiGamepad_CodeValid(padCode) Then gUiPadBind(a) = padCode
                End If
            End If
        End If
    Next a
End Sub

'================================================
' RetroInput_ResetDefaults
'================================================
Public Sub RetroInput_ResetDefaults()
    Dim a As Long
    If Not mFinalized Then Exit Sub
    UiBindings_ResetDefaults
    For a = 0 To 255
        gUiPadBind(a) = zRetroInput_DefaultPad(a)
    Next a
End Sub

'================================================
' RetroInput_BindKey
'================================================
Public Sub RetroInput_BindKey(ByVal actionId As Long, ByVal keyCode As Long)
    If Not mFinalized Then Exit Sub
    If actionId < 0 Or actionId >= zRetroInput_ActionCount Then Exit Sub
    If keyCode <= 0 Or keyCode > 255 Then Exit Sub
    UiBindings_BindAction actionId, keyCode
End Sub

'================================================
' RetroInput_BindPad
'================================================
Public Sub RetroInput_BindPad(ByVal actionId As Long, ByVal padCode As Long)
    Dim a As Long
    If Not mFinalized Then Exit Sub
    If actionId < 0 Or actionId >= zRetroInput_ActionCount Then Exit Sub
    If Not UiGamepad_CodeValid(padCode) Then Exit Sub
    For a = 0 To zRetroInput_ActionCount - 1
        If gUiPadBind(a) = padCode Then gUiPadBind(a) = 0
    Next a
    gUiPadBind(actionId) = padCode
End Sub

'================================================
' RetroInput_RemovePad
'================================================
Public Sub RetroInput_RemovePad(ByVal actionId As Long)
    If Not mFinalized Then Exit Sub
    If actionId < 0 Or actionId >= zRetroInput_ActionCount Then Exit Sub
    gUiPadBind(actionId) = 0
End Sub

'================================================
' RetroInput_PadInUse
'================================================
Public Function RetroInput_PadInUse(ByVal padCode As Long) As Boolean
    Dim a As Long
    If Not mFinalized Then Exit Function
    If Not UiGamepad_CodeValid(padCode) Then Exit Function
    For a = 0 To zRetroInput_ActionCount - 1
        If gUiPadBind(a) = padCode Then RetroInput_PadInUse = True: Exit Function
    Next a
End Function

'================================================
' RetroInput_RemoveKey
'================================================
Public Sub RetroInput_RemoveKey(ByVal keyCode As Long)
    If Not mFinalized Then Exit Sub
    If keyCode <= 0 Then Exit Sub
    UiBindings_RemoveKey keyCode
End Sub

'================================================
' RetroInput_KeyDown
'================================================
Public Sub RetroInput_KeyDown(ByVal keyCode As Long)
    If (keyCode > 0) And (keyCode <= 255) Then gUiKeyState(keyCode) = 1
End Sub

'================================================
' RetroInput_KeyUp
'================================================
Public Sub RetroInput_KeyUp(ByVal keyCode As Long)
    If (keyCode > 0) And (keyCode <= 255) Then gUiKeyState(keyCode) = 0
End Sub

'================================================
' ClearKeyState
'================================================
Public Sub ClearKeyState()
    FillMemory gUiKeyState(0), 256, 0
End Sub

'================================================
' RetroInput_ClearState
'================================================
Public Sub RetroInput_ClearState()
    ClearKeyState
    gUiPadState(0) = 0
    gUiPadState(1) = 0
    gUiPadButtons(0) = 0
    gUiPadButtons(1) = 0
    zRetroInput_PadSuppress(0) = False
    zRetroInput_PadSuppress(1) = False
End Sub

'================================================
' ApplyPadSuppression
'================================================
Private Sub ApplyPadSuppression(ByVal padIndex As Long)
    If Not zRetroInput_PadSuppress(padIndex) Then Exit Sub
    If gUiPadState(padIndex) <> 0 Or gUiPadButtons(padIndex) <> 0 Then
        gUiPadState(padIndex) = 0
        gUiPadButtons(padIndex) = 0
    Else
        zRetroInput_PadSuppress(padIndex) = False
    End If
End Sub

'================================================
' RetroInput_SuppressPadsUntilRelease
'================================================
Public Sub RetroInput_SuppressPadsUntilRelease()
    Dim p As Long
    For p = 0 To 1
        If gUiPadState(p) <> 0 Or gUiPadButtons(p) <> 0 Then
            zRetroInput_PadSuppress(p) = True
            gUiPadState(p) = 0
            gUiPadButtons(p) = 0
        End If
    Next p
End Sub

'================================================
' RetroInput_PadBound
'================================================
Private Function RetroInput_PadBound(ByVal padIndex As Long) As Boolean
    Dim a As Long
    For a = 0 To zRetroInput_ActionCount - 1
        If gUiPadBind(a) <> 0 Then
            If (gUiPadBind(a) \ 256) = padIndex Then RetroInput_PadBound = True: Exit Function
        End If
    Next a
End Function

'================================================
' RetroInput_PollOnePad
'================================================
Private Sub RetroInput_PollOnePad(ByVal padIndex As Long)
    Dim m As Long
    Dim b As Long
    If padIndex < 0 Or padIndex > 1 Then Exit Sub
    If UiGamepad_Count() <= padIndex Then
        gUiPadState(padIndex) = 0
        gUiPadButtons(padIndex) = 0
        Exit Sub
    End If
    If UiGamepad_IsProbed(padIndex) And Not UiGamepad_IsConnected(padIndex) Then
        gUiPadState(padIndex) = 0
        gUiPadButtons(padIndex) = 0
        Exit Sub
    End If
    If UiGamepad_ReadPad(padIndex, m, b) Then
        gUiPadState(padIndex) = m
        gUiPadButtons(padIndex) = b
    Else
        gUiPadState(padIndex) = 0
        gUiPadButtons(padIndex) = 0
    End If
End Sub

'================================================
' RetroInput_PollPads
'================================================
Public Sub RetroInput_PollPads()
    Dim i    As Long
    Dim p    As Long
    Dim want As Long
    If Not zRetroInput_GamepadEnabled Or Not mFinalized Then
        gUiPadState(0) = 0
        gUiPadState(1) = 0
        gUiPadButtons(0) = 0
        gUiPadButtons(1) = 0
        Exit Sub
    End If
    For p = 0 To 1
        If UiGamepad_Count() <= p Then
            gUiPadState(p) = 0
            gUiPadButtons(p) = 0
        ElseIf UiGamepad_IsProbed(p) And Not UiGamepad_IsConnected(p) Then
            gUiPadState(p) = 0
            gUiPadButtons(p) = 0
        End If
    Next p
    want = -1
    For i = 0 To 1
        p = (mPadPollNext + i) And 1
        If RetroInput_PadBound(p) And UiGamepad_Count() > p Then
            If Not UiGamepad_IsProbed(p) Or UiGamepad_IsConnected(p) Then
                want = p
                Exit For
            End If
        End If
    Next i
    If want >= 0 Then
        RetroInput_PollOnePad want
        mPadPollNext = 1 - want
    End If
    ApplyPadSuppression 0
    ApplyPadSuppression 1
End Sub

'================================================
' RetroInput_PollPadsMenu
'================================================
Public Sub RetroInput_PollPadsMenu()
    If Not zRetroInput_GamepadEnabled Or Not mFinalized Then Exit Sub
    RetroInput_PollOnePad 0
    mPadPollNext = 1
    ApplyPadSuppression 0
End Sub

'================================================
' RetroInput_PollPadsCapture
'================================================
Public Sub RetroInput_PollPadsCapture()
    Dim p As Long
    If Not zRetroInput_GamepadEnabled Or Not mFinalized Then Exit Sub
    For p = 0 To 1
        RetroInput_PollOnePad p
        ApplyPadSuppression p
    Next p
End Sub

'================================================
' RetroInput_SetGamepadEnabled
'================================================
Public Sub RetroInput_SetGamepadEnabled(ByVal enabled As Boolean)
    zRetroInput_GamepadEnabled = enabled
    If enabled Then
        UiGamepad_InvalidateCache
        mPadPollNext = 0
    Else
        gUiPadState(0) = 0
        gUiPadState(1) = 0
        gUiPadButtons(0) = 0
        gUiPadButtons(1) = 0
        zRetroInput_PadSuppress(0) = False
        zRetroInput_PadSuppress(1) = False
    End If
End Sub

'================================================
' RetroInput_IsGamepadEnabled
'================================================
Public Function RetroInput_IsGamepadEnabled() As Boolean
    RetroInput_IsGamepadEnabled = zRetroInput_GamepadEnabled
End Function

'================================================
' RetroInput_ActionDown
'================================================
Public Function RetroInput_ActionDown(ByVal actionId As Long) As Boolean
    If Not mFinalized Then Exit Function
    If actionId < 0 Or actionId >= zRetroInput_ActionCount Then Exit Function
    If gUiKeyState(gUiKeyBind(actionId)) <> 0 Then RetroInput_ActionDown = True: Exit Function
    If zRetroInput_GamepadEnabled And gUiPadBind(actionId) <> 0 Then
        If UiGamepad_ControlDown(gUiPadBind(actionId)) Then RetroInput_ActionDown = True
    End If
End Function

'================================================
' RetroMenu_Init
'================================================
Public Sub RetroMenu_Init(ByVal title As String)
    Ui_Reset
    Ui_SetTitle title
End Sub

'================================================
' RetroMenu_AddPage
'================================================
Public Function RetroMenu_AddPage(ByVal key As String, ByVal title As String, ByVal tabLabel As String) As Long
    RetroMenu_AddPage = Ui_AddPage(key, title, tabLabel)
End Function

'================================================
' RetroMenu_AddItem
'================================================
Public Function RetroMenu_AddItem(ByVal pageKey As String, ByVal kind As Long, ByVal key As String, ByVal label As String, ByVal value As String, ByVal help As String, ByVal iconId As Long) As Long
    Dim p As Long
    p = Ui_FindPage(pageKey)
    If p < 0 Then Exit Function
    RetroMenu_AddItem = Ui_AddItem(p, kind, key, label, value, help, iconId, True)
End Function

'================================================
' RetroMenu_FindPage
'================================================
Public Function RetroMenu_FindPage(ByVal pageKey As String) As Long
    RetroMenu_FindPage = Ui_FindPage(pageKey)
End Function

'================================================
' RetroMenu_SetValue
'================================================
Public Sub RetroMenu_SetValue(ByVal pageKey As String, ByVal itemKey As String, ByVal value As String)
    Dim p As Long
    Dim i As Long
    p = Ui_FindPage(pageKey)
    If p < 0 Then Exit Sub
    i = Ui_FindItem(p, itemKey)
    If i < 0 Then Exit Sub
    Ui_SetItemValue p, i, value
End Sub

'================================================
' RetroMenu_SetEnabledByKey
'================================================
Public Sub RetroMenu_SetEnabledByKey(ByVal pageKey As String, ByVal itemKey As String, ByVal enabled As Boolean)
    Dim p As Long
    Dim i As Long
    p = Ui_FindPage(pageKey)
    If p < 0 Then Exit Sub
    i = Ui_FindItem(p, itemKey)
    If i < 0 Then Exit Sub
    Ui_SetItemEnabled p, i, enabled
End Sub

'================================================
' RetroSettings_Init
'================================================
Public Sub RetroSettings_Init(ByVal path As String)
    mPath = path
    UiIni_Load mPath
    mLoaded = True
    mDirty = False
End Sub

'================================================
' RetroSettings_Commit
'================================================
Public Sub RetroSettings_Commit()
    If Not mLoaded Then Exit Sub
    If Len(mPath) = 0 Then Exit Sub
    UiIni_Save mPath
    mDirty = False
End Sub

'================================================
' RetroSettings_HasKey
'================================================
Public Function RetroSettings_HasKey(ByVal key As String) As Boolean
    If Len(key) = 0 Then Exit Function
    RetroSettings_HasKey = (UiIni_Get(key, vbNullChar) <> vbNullChar)
End Function

'================================================
' RetroSettings_GetString
'================================================
Public Function RetroSettings_GetString(ByVal key As String, ByVal def As String) As String
    RetroSettings_GetString = UiIni_Get(key, def)
End Function

'================================================
' RetroSettings_GetLong
'================================================
Public Function RetroSettings_GetLong(ByVal key As String, ByVal def As Long) As Long
    RetroSettings_GetLong = UiIni_GetLong(key, def)
End Function

'================================================
' RetroSettings_GetBool
'================================================
Public Function RetroSettings_GetBool(ByVal key As String, ByVal def As Boolean) As Boolean
    RetroSettings_GetBool = UiIni_GetBool(key, def)
End Function

'================================================
' RetroSettings_SetString
'================================================
Public Sub RetroSettings_SetString(ByVal key As String, ByVal value As String)
    UiIni_Set key, value
    mDirty = True
End Sub

'================================================
' RetroSettings_SetLong
'================================================
Public Sub RetroSettings_SetLong(ByVal key As String, ByVal value As Long)
    UiIni_Set key, CStr(value)
    mDirty = True
End Sub

'================================================
' RetroSettings_SetBool
'================================================
Public Sub RetroSettings_SetBool(ByVal key As String, ByVal value As Boolean)
    If value Then
        UiIni_Set key, "1"
    Else
        UiIni_Set key, "0"
    End If
    mDirty = True
End Sub

'================================================
' zRetroVideo_ApplyRotation
'================================================
Private Sub zRetroVideo_ApplyRotation()
    Dim outW As Long
    Dim outH As Long
    Dim aw   As Long
    Dim ah   As Long
    Dim i    As Long
    If Not mConfigured Then Exit Sub
    If gRetroFrameW < 1 Or gRetroFrameH < 1 Then Exit Sub
    If zRetroVideo_Rotation = RETRO_ROT_90 Or zRetroVideo_Rotation = RETRO_ROT_270 Then
        outW = gRetroFrameH
        outH = gRetroFrameW
        aw = zRetroVideo_AspectH
        ah = zRetroVideo_AspectW
    Else
        outW = gRetroFrameW
        outH = gRetroFrameH
        aw = zRetroVideo_AspectW
        ah = zRetroVideo_AspectH
    End If
    If outW < 1 Then outW = 1
    If outH < 1 Then outH = 1
    mPresentW = outW
    UiVideo_Init outW, outH, aw, ah
    If zRetroVideo_Rotation = RETRO_ROT_0 Then
        If mRotReady Then
            Erase mRotPix
            mRotReady = False
        End If
    Else
        If (Not mRotReady) Or UBound(mRotPix) <> outW * outH - 1 Then
            ReDim mRotPix(0 To outW * outH - 1)
            mRotReady = True
        Else
            For i = 0 To outW * outH - 1
                mRotPix(i) = 0
            Next i
        End If
    End If
End Sub

'================================================
' RetroVideo_Configure
'================================================
Public Sub RetroVideo_Configure(ByVal width As Long, ByVal height As Long, ByVal aspectW As Long, ByVal aspectH As Long)
    If width < 1 Then width = 1
    If height < 1 Then height = 1
    If aspectW < 1 Then aspectW = 4
    If aspectH < 1 Then aspectH = 3
    gRetroFrameW = width
    gRetroFrameH = height
    zRetroVideo_AspectW = aspectW
    zRetroVideo_AspectH = aspectH
    mConfigured = True
    zRetroVideo_ApplyRotation
End Sub

'================================================
' RetroVideo_SetRotation
'================================================
Public Sub RetroVideo_SetRotation(ByVal rotation As Long)
    rotation = rotation Mod 4
    If rotation < 0 Then rotation = rotation + 4
    If rotation = zRetroVideo_Rotation And mConfigured Then Exit Sub
    zRetroVideo_Rotation = rotation
    zRetroVideo_ApplyRotation
End Sub

'================================================
' RetroVideo_Width
'================================================
Public Function RetroVideo_Width() As Long
    RetroVideo_Width = gRetroFrameW
End Function

'================================================
' RetroVideo_Height
'================================================
Public Function RetroVideo_Height() As Long
    RetroVideo_Height = gRetroFrameH
End Function

'================================================
' RetroVideo_SetBackColor
'================================================
Public Sub RetroVideo_SetBackColor(ByVal r As Long, ByVal g As Long, ByVal b As Long)
    UiVideo_SetBackColor r, g, b
End Sub

'================================================
' BuildRotated
'================================================
Private Sub BuildRotated(ByVal dibPtr As Long)
    Dim x       As Long
    Dim y       As Long
    Dim c       As Long
    Dim srcBase As Long
    Dim dx      As Long
    Dim dy      As Long
    Dim outW    As Long
    outW = mPresentW
    For y = 0 To gRetroFrameH - 1
        srcBase = y * gRetroFrameW
        For x = 0 To gRetroFrameW - 1
            CopyMemory c, ByVal dibPtr + ((srcBase + x) * 4), 4
            Select Case zRetroVideo_Rotation
            Case RETRO_ROT_90
                dx = gRetroFrameH - 1 - y
                dy = x
            Case RETRO_ROT_180
                dx = gRetroFrameW - 1 - x
                dy = gRetroFrameH - 1 - y
            Case RETRO_ROT_270
                dx = y
                dy = gRetroFrameW - 1 - x
            Case Else
                dx = x
                dy = y
            End Select
            mRotPix(dy * outW + dx) = c
        Next x
    Next y
End Sub

'================================================
' RetroVideo_Present
'================================================
Public Sub RetroVideo_Present(ByVal hdc As Long, ByVal clientW As Long, ByVal clientH As Long, ByVal dibPtr As Long, ByVal bilinear As Boolean)
    If Not mConfigured Then Exit Sub
    If dibPtr = 0 Then Exit Sub
    If zRetroVideo_Rotation = RETRO_ROT_0 Then
        UiVideo_PaintPtr hdc, clientW, clientH, dibPtr, bilinear
    Else
        BuildRotated dibPtr
        UiVideo_PaintPtr hdc, clientW, clientH, VarPtr(mRotPix(0)), bilinear
    End If
End Sub

'================================================
' RetroVideo_DestRect
'================================================
Public Function RetroVideo_DestRect(ByVal clientW As Long, ByVal clientH As Long, ByRef dx As Long, ByRef dy As Long, ByRef dw As Long, ByRef dh As Long) As Boolean
    RetroVideo_DestRect = UiVideo_DestRect(clientW, clientH, dx, dy, dw, dh)
End Function

'================================================
' RetroVideo_PresentOsd
'================================================
Public Sub RetroVideo_PresentOsd(ByVal hdc As Long, ByVal dx As Long, ByVal dy As Long, ByVal dw As Long, ByVal dh As Long)
    UiPresent_PaintOsd hdc, dx, dy, dw, dh
End Sub

'================================================
' RetroVideo_SaveScreenshot
'================================================
Public Function RetroVideo_SaveScreenshot(ByVal baseDir As String, ByVal dibPtr As Long, ByRef outPath As String) As Boolean
    If Not mConfigured Then Exit Function
    RetroVideo_SaveScreenshot = UiScreenshot_TakeDibPtr(baseDir, dibPtr, gRetroFrameW, gRetroFrameH, outPath)
End Function

'================================================
' RetroVideo_Shutdown
'================================================
Public Sub RetroVideo_Shutdown()
    mConfigured = False
    mRotReady = False
    Erase mRotPix
    UiVideo_Shutdown
    UiPresent_Shutdown
End Sub

'================================================
' ClampLong
'================================================
Private Function ClampLong(ByVal v As Long, ByVal lo As Long, ByVal hi As Long) As Long
    If v < lo Then v = lo
    If v > hi Then v = hi
    ClampLong = v
End Function

'================================================
' UnsignedMs
'================================================
Private Function UnsignedMs(ByVal ms As Long) As Double
    If ms >= 0 Then
        UnsignedMs = CDbl(ms)
    Else
        UnsignedMs = CDbl(ms) + 4294967296#
    End If
End Function

'================================================
' RetroHash_MD5Hex
'================================================
Public Function RetroHash_MD5Hex(ByRef data() As Byte) As String
    Dim hProv           As Long
    Dim hHash           As Long
    Dim digest(0 To 15) As Byte
    Dim n               As Long
    Dim i               As Long
    Dim s               As String
    n = 0
    On Error Resume Next
    n = UBound(data) - LBound(data) + 1
    If Err.Number <> 0 Then n = 0: Err.Clear
    On Error GoTo 0
    If n < 0 Then n = 0
    If CryptAcquireContextW(hProv, 0&, 0&, PROV_RSA_FULL, CRYPT_VERIFYCONTEXT) = 0 Then
        hProv = 0
        GoTo Cleanup
    End If
    If CryptCreateHash(hProv, CALG_MD5, 0&, 0&, hHash) = 0 Then
        hHash = 0
        GoTo Cleanup
    End If
    If n > 0 Then
        If CryptHashData(hHash, data(LBound(data)), n, 0) = 0 Then GoTo Cleanup
    End If
    i = 16
    If CryptGetHashParam(hHash, HP_HASHVAL, digest(0), i, 0) = 0 Then GoTo Cleanup
    If i <> 16 Then GoTo Cleanup
    For i = 0 To 15
        s = s & Right$("0" & Hex$(digest(i)), 2)
    Next i
    RetroHash_MD5Hex = UCase$(s)
Cleanup:
    If hHash <> 0 Then CryptDestroyHash hHash
    If hProv <> 0 Then CryptReleaseContext hProv, 0
End Function

'================================================
' CopyTextToClipboard
'================================================
Private Function CopyTextToClipboard(ByVal Text As String) As Boolean
    On Error GoTo Fail
    Clipboard.Clear
    Clipboard.SetText Text
    CopyTextToClipboard = True
    Exit Function
Fail:
End Function

'================================================
' FormHasMouseIcon
'================================================
Private Function FormHasMouseIcon(ByVal frm As Form) As Boolean
    On Error GoTo Fail
    If Not frm.MouseIcon Is Nothing Then FormHasMouseIcon = True
    Exit Function
Fail:
End Function

'================================================
' TrySetFocus
'================================================
Private Function TrySetFocus(ByVal frm As Form) As Boolean
    On Error GoTo Fail
    frm.SetFocus
    TrySetFocus = True
    Exit Function
Fail:
End Function

'================================================
' UnloadShellForm
'================================================
Private Sub UnloadShellForm()
    On Error GoTo Done
    If Not zRetroShell_Form Is Nothing Then Unload zRetroShell_Form
Done:
End Sub

'================================================
' HideShellForm
'================================================
Private Sub HideShellForm()
    On Error GoTo Done
    If Not zRetroShell_Form Is Nothing Then zRetroShell_Form.Visible = False
Done:
End Sub

'================================================
' PathDirExists
'================================================
Private Function PathDirExists(ByVal path As String) As Boolean
    On Error GoTo Fail
    PathDirExists = (Len(dir$(path, vbDirectory)) > 0)
    Exit Function
Fail:
End Function

'================================================
' PumpMessages
'================================================
Private Sub PumpMessages()
    Dim msg As msg
    Do While PeekMessageA(msg, 0&, 0&, 0&, PM_REMOVE) <> 0
        TranslateMessage msg
        DispatchMessageA msg
    Loop
End Sub

'================================================
' OnOff
'================================================
Private Function OnOff(ByVal v As Boolean) As String
    If v Then OnOff = "On" Else OnOff = "Off"
End Function

'================================================
' HudModeText
'================================================
Private Function HudModeText(ByVal mode As Long) As String
    Select Case mode
    Case UI_HUD_MODE_DETAILED: HudModeText = "Detailed"
    Case UI_HUD_MODE_CLEAR: HudModeText = "Clear"
    Case Else: HudModeText = "Compact"
    End Select
End Function

'================================================
' HudCornerText
'================================================
Private Function HudCornerText(ByVal corner As Long) As String
    Select Case corner
    Case UI_HUD_TR: HudCornerText = "Top Right"
    Case UI_HUD_BL: HudCornerText = "Bottom Left"
    Case UI_HUD_BR: HudCornerText = "Bottom Right"
    Case Else: HudCornerText = "Top Left"
    End Select
End Function

'================================================
' PointerModeText
'================================================
Private Function PointerModeText(ByVal mode As Long) As String
    Select Case mode
    Case UI_POINTER_NEVER: PointerModeText = "Never"
    Case UI_POINTER_ALWAYS: PointerModeText = "Always"
    Case Else: PointerModeText = "Idle"
    End Select
End Function

'================================================
' RotationModeBit
'================================================
Private Function RotationModeBit(ByVal rotation As Long) As Long
    Select Case rotation
    Case RETRO_ROT_AUTO: RotationModeBit = RETRO_ROTMODE_AUTO
    Case RETRO_ROT_0: RotationModeBit = RETRO_ROTMODE_0
    Case RETRO_ROT_90: RotationModeBit = RETRO_ROTMODE_90
    Case RETRO_ROT_180: RotationModeBit = RETRO_ROTMODE_180
    Case RETRO_ROT_270: RotationModeBit = RETRO_ROTMODE_270
    End Select
End Function

'================================================
' RotationModeAllowed
'================================================
Private Function RotationModeAllowed(ByVal rotation As Long, ByVal modes As Long) As Boolean
    Dim b As Long
    b = RotationModeBit(rotation)
    If b = 0 Then Exit Function
    RotationModeAllowed = ((modes And b) <> 0)
End Function

'================================================
' NormalizeRotationModes
'================================================
Private Function NormalizeRotationModes(ByVal modes As Long) As Long
    Dim m As Long
    m = modes And (RETRO_ROTMODE_AUTO Or RETRO_ROTMODE_0 Or RETRO_ROTMODE_90 Or RETRO_ROTMODE_180 Or RETRO_ROTMODE_270)
    If m = 0 Then
        m = RETRO_ROTMODE_0 Or RETRO_ROTMODE_90 Or RETRO_ROTMODE_180 Or RETRO_ROTMODE_270
    End If
    NormalizeRotationModes = m
End Function

'================================================
' FirstRotationMode
'================================================
Private Function FirstRotationMode(ByVal modes As Long) As Long
    If RotationModeAllowed(RETRO_ROT_AUTO, modes) Then FirstRotationMode = RETRO_ROT_AUTO: Exit Function
    If RotationModeAllowed(RETRO_ROT_0, modes) Then FirstRotationMode = RETRO_ROT_0: Exit Function
    If RotationModeAllowed(RETRO_ROT_90, modes) Then FirstRotationMode = RETRO_ROT_90: Exit Function
    If RotationModeAllowed(RETRO_ROT_180, modes) Then FirstRotationMode = RETRO_ROT_180: Exit Function
    FirstRotationMode = RETRO_ROT_270
End Function

'================================================
' NormalizeRotation
'================================================
Private Function NormalizeRotation(ByVal rotation As Long, ByVal modes As Long) As Long
    If RotationModeAllowed(rotation, modes) Then
        NormalizeRotation = rotation
    Else
        NormalizeRotation = FirstRotationMode(modes)
    End If
End Function

'================================================
' NextRotationMode
'================================================
Private Function NextRotationMode(ByVal rotation As Long, ByVal dir As Long, ByVal modes As Long) As Long
    Dim order(0 To 4) As Long
    Dim i             As Long
    Dim idx           As Long
    Dim stepDir       As Long
    Dim n             As Long
    order(0) = RETRO_ROT_AUTO
    order(1) = RETRO_ROT_0
    order(2) = RETRO_ROT_90
    order(3) = RETRO_ROT_180
    order(4) = RETRO_ROT_270
    idx = -1
    For i = 0 To 4
        If order(i) = rotation Then idx = i: Exit For
    Next i
    If idx < 0 Then idx = 0
    If dir < 0 Then stepDir = -1 Else stepDir = 1
    For n = 1 To 5
        idx = idx + stepDir
        If idx < 0 Then idx = 4
        If idx > 4 Then idx = 0
        If RotationModeAllowed(order(idx), modes) Then
            NextRotationMode = order(idx)
            Exit Function
        End If
    Next n
    NextRotationMode = NormalizeRotation(rotation, modes)
End Function

'================================================
' RotationText
'================================================
Private Function RotationText(ByVal rotation As Long) As String
    Select Case rotation
    Case RETRO_ROT_AUTO: RotationText = "Auto"
    Case RETRO_ROT_90: RotationText = "90 deg"
    Case RETRO_ROT_180: RotationText = "180 deg"
    Case RETRO_ROT_270: RotationText = "270 deg"
    Case Else: RotationText = "0 deg"
    End Select
End Function

'================================================
' FileNameOf
'================================================
Private Function FileNameOf(ByVal path As String) As String
    Dim p As Long
    p = InStrRev(path, "\")
    If p > 0 Then
        FileNameOf = Mid$(path, p + 1)
    Else
        FileNameOf = path
    End If
End Function

'================================================
' HotkeyIcon
'================================================
Private Function HotkeyIcon(ByVal actionId As Long) As Long
    If actionId < 0 Or actionId > 9 Then
        HotkeyIcon = UiIcons_Find("ui.hot_0")
    Else
        HotkeyIcon = UiIcons_Find("ui.hot_" & CStr(actionId))
    End If
End Function

'================================================
' RetroShell_RequestExit
'================================================
Public Sub RetroShell_RequestExit()
    mExitRequested = True
    mQuit = True
    If Ui_IsOpen() Then Ui_Close
End Sub

'================================================
' RetroShell_TogglePause
'================================================
Public Sub RetroShell_TogglePause()
    mPaused = Not mPaused
    mNextTick = UnsignedMs(timeGetTime())
    SyncPauseState
    UpdateHudLines
    If Not Ui_IsOpen() Then RenderGameFrame
End Sub

'================================================
' RetroNotify
'================================================
Public Sub RetroNotify(ByVal Text As String, ByVal kind As Long)
    If Len(Text) = 0 Then Exit Sub
    If Not mNotifyEnabled Then Exit Sub
    Ui_Notify Text, kind, timeGetTime()
End Sub

'================================================
' ApplyAudio
'================================================
Private Sub ApplyAudio()
    EmuAdapter_SetAudio mVolume, mMuted
End Sub

'================================================
' ApplyBackColor
'================================================
Private Sub ApplyBackColor()
    mLetterboxR = ClampLong(mLetterboxR, 0, 255)
    mLetterboxG = ClampLong(mLetterboxG, 0, 255)
    mLetterboxB = ClampLong(mLetterboxB, 0, 255)
    RetroVideo_SetBackColor mLetterboxR, mLetterboxG, mLetterboxB
    UiPresent_SetBackColor mLetterboxR, mLetterboxG, mLetterboxB
End Sub

'================================================
' zRetroShell_ApplyRotation
'================================================
Private Sub zRetroShell_ApplyRotation()
    Dim effective As Long
    If Not mSupportsRotation Then
        zRetroShell_Rotation = RETRO_ROT_0
        RetroVideo_SetRotation RETRO_ROT_0
        Exit Sub
    End If
    zRetroShell_Rotation = NormalizeRotation(zRetroShell_Rotation, mRotationModes)
    If mAdapterHandlesRotation Then
        RetroVideo_SetRotation RETRO_ROT_0
    ElseIf zRetroShell_Rotation = RETRO_ROT_AUTO Then
        effective = zRetroShell_AutoRotation Mod 4
        If effective < 0 Then effective = effective + 4
        RetroVideo_SetRotation effective
    Else
        RetroVideo_SetRotation zRetroShell_Rotation
    End If
End Sub

'================================================
' RetroShell_GetRotationMode
'================================================
Public Function RetroShell_GetRotationMode() As Long
    RetroShell_GetRotationMode = zRetroShell_Rotation
End Function

'================================================
' RetroShell_SetRotationMode
'================================================
Public Function RetroShell_SetRotationMode(ByVal mode As Long) As Boolean
    If Not mSupportsRotation Then Exit Function
    If Not RotationModeAllowed(mode, mRotationModes) Then Exit Function
    zRetroShell_Rotation = mode
    zRetroShell_ApplyRotation
    If zRetroShell_Ready Then RetroShell_RefreshMenu
    RetroShell_SetRotationMode = True
End Function

'================================================
' RetroShell_SetAutoRotation
'================================================
Public Sub RetroShell_SetAutoRotation(ByVal rotation As Long)
    rotation = rotation Mod 4
    If rotation < 0 Then rotation = rotation + 4
    zRetroShell_AutoRotation = rotation
    If mSupportsRotation And Not mAdapterHandlesRotation Then
        If zRetroShell_Rotation = RETRO_ROT_AUTO Then RetroVideo_SetRotation zRetroShell_AutoRotation
    End If
End Sub

'================================================
' ApplyHud
'================================================
Private Sub ApplyHud()
    If zRetroShell_HudCorner < 0 Or zRetroShell_HudCorner >= UI_HUD_CORNER_COUNT Then zRetroShell_HudCorner = UI_HUD_TL
    If zRetroShell_HudMode < 0 Or zRetroShell_HudMode >= UI_HUD_MODE_COUNT Then zRetroShell_HudMode = UI_HUD_MODE_CLEAR
    Ui_HudSetEnabled zRetroShell_HudEnabled
    Ui_HudSetMode zRetroShell_HudMode
    Ui_HudSetCorner zRetroShell_HudCorner
    UpdateHudLines
End Sub

'================================================
' UpdateHudLines
'================================================
Private Sub UpdateHudLines()
    Dim status As String
    status = "FPS " & Format$(mFps, "0.0")
    Ui_HudClearLines
    Ui_HudSetLine 0, status
    If Len(mInfo.DeviceName) > 0 Then Ui_HudSetLine 1, mInfo.DeviceName
    If Len(mGameTitle) > 0 Then Ui_HudSetLine 2, mGameTitle
End Sub

'================================================
' SyncPauseState
'================================================
Private Sub SyncPauseState()
    Dim want As Boolean
    want = mPaused Or mFocusPaused Or Ui_IsOpen() Or mModalPaused
    If want <> mAdapterPaused Then
        mAdapterPaused = want
        EmuAdapter_SetPaused want
    End If
End Sub

'================================================
' ClearInputState
'================================================
Private Sub ClearInputState()
    RetroInput_ClearState
    Ui_ResetInput
    UiKeys_ResetMenuKey
    mMenuPadPrev = 0
    mMenuPadRawPrev = 0
    mCapPadNormPrev(0) = 0
    mCapPadNormPrev(1) = 0
    mCapPadRawPrev(0) = 0
    mCapPadRawPrev(1) = 0
End Sub

'================================================
' LoadShellSettings
'================================================
Private Sub LoadShellSettings()
    Dim s As String
    mCfgPath = App.path & "\" & App.EXEName & ".ini"
    RetroSettings_Init mCfgPath
    mVolume = ClampLong(RetroSettings_GetLong(CFG_VOLUME, mInfo.DefaultVolume), 0, 100)
    mMuted = RetroSettings_GetBool(CFG_MUTED, mInfo.DefaultMuted)
    mBilinear = RetroSettings_GetBool(CFG_BILINEAR, False)
    If RetroSettings_HasKey(CFG_TOPMOST) Then
        zRetroShell_Topmost = RetroSettings_GetBool(CFG_TOPMOST, False)
    Else
        zRetroShell_Topmost = RetroSettings_GetBool("FullscreenTopmost", False)
    End If
    zRetroShell_Rotation = RetroSettings_GetLong(CFG_ROTATION, mInfo.DefaultRotation)
    If Not RotationModeAllowed(zRetroShell_Rotation, mRotationModes) Then
        If RotationModeAllowed(mInfo.DefaultRotation, mRotationModes) Then
            zRetroShell_Rotation = mInfo.DefaultRotation
        Else
            zRetroShell_Rotation = FirstRotationMode(mRotationModes)
        End If
    End If
    If RetroSettings_HasKey(CFG_FULLSCREEN) Then
        mStartFullscreen = RetroSettings_GetBool(CFG_FULLSCREEN, False)
    Else
        mStartFullscreen = RetroSettings_GetBool("FullScreen", False)
    End If
    If RetroSettings_HasKey(CFG_HUD) Then
        zRetroShell_HudEnabled = RetroSettings_GetBool(CFG_HUD, False)
    Else
        zRetroShell_HudEnabled = RetroSettings_GetBool("UiHud", False)
    End If
    If RetroSettings_HasKey(CFG_HUD_MODE) Then
        zRetroShell_HudMode = ClampLong(RetroSettings_GetLong(CFG_HUD_MODE, UI_HUD_MODE_CLEAR), 0, UI_HUD_MODE_COUNT - 1)
    Else
        zRetroShell_HudMode = ClampLong(RetroSettings_GetLong("UiHudMode", UI_HUD_MODE_CLEAR), 0, UI_HUD_MODE_COUNT - 1)
    End If
    If RetroSettings_HasKey(CFG_HUD_CORNER) Then
        zRetroShell_HudCorner = ClampLong(RetroSettings_GetLong(CFG_HUD_CORNER, UI_HUD_TL), 0, UI_HUD_CORNER_COUNT - 1)
    Else
        zRetroShell_HudCorner = ClampLong(RetroSettings_GetLong("UiHudCorner", UI_HUD_TL), 0, UI_HUD_CORNER_COUNT - 1)
    End If
    If RetroSettings_HasKey(CFG_NOTIFY) Then
        mNotifyEnabled = RetroSettings_GetBool(CFG_NOTIFY, True)
    Else
        mNotifyEnabled = RetroSettings_GetBool("UiNotify", True)
    End If
    If RetroSettings_HasKey(CFG_POINTER) Then
        mPointerMode = ClampLong(RetroSettings_GetLong(CFG_POINTER, UI_POINTER_IDLE), 0, UI_POINTER_COUNT - 1)
    Else
        mPointerMode = ClampLong(RetroSettings_GetLong("UiPointer", UI_POINTER_IDLE), 0, UI_POINTER_COUNT - 1)
    End If
    mLetterboxR = ClampLong(RetroSettings_GetLong(CFG_LB_R, 0), 0, 255)
    mLetterboxG = ClampLong(RetroSettings_GetLong(CFG_LB_G, 0), 0, 255)
    mLetterboxB = ClampLong(RetroSettings_GetLong(CFG_LB_B, 0), 0, 255)
    zRetroShell_GamepadEnabled = RetroSettings_GetBool(CFG_GAMEPAD, False)
    If RetroSettings_HasKey(CFG_FOCUS_PAUSE) Then
        mFocusPauseEnabled = RetroSettings_GetBool(CFG_FOCUS_PAUSE, False)
    Else
        mFocusPauseEnabled = RetroSettings_GetBool("PauseOnFocusLoss", False)
    End If
    If RetroSettings_HasKey(CFG_SLOT) Then
        mSlot = ClampLong(RetroSettings_GetLong(CFG_SLOT, 1), 1, RETRO_SHELL_MAX_SLOTS)
    Else
        mSlot = ClampLong(RetroSettings_GetLong("UiSlot", 1), 1, RETRO_SHELL_MAX_SLOTS)
    End If
    If RetroSettings_HasKey(CFG_HOTKEYS) Then
        UiHotkeys_SetString RetroSettings_GetString(CFG_HOTKEYS, "")
    ElseIf RetroSettings_HasKey("UiKeys") Then
        UiHotkeys_SetString RetroSettings_GetString("UiKeys", "")
    Else
        UiHotkeys_Reset
    End If
    s = mCfgPath
End Sub

'================================================
' RetroShell_SaveSettings
'================================================
Public Sub RetroShell_SaveSettings()
    Dim placement As String
    If Not zRetroShell_Ready And Len(mCfgPath) = 0 Then Exit Sub
    If Len(mCfgPath) = 0 Then Exit Sub
    RetroSettings_SetLong CFG_VOLUME, mVolume
    RetroSettings_SetBool CFG_MUTED, mMuted
    RetroSettings_SetBool CFG_BILINEAR, mBilinear
    RetroSettings_SetBool CFG_TOPMOST, zRetroShell_Topmost
    RetroSettings_SetLong CFG_ROTATION, zRetroShell_Rotation
    RetroSettings_SetBool CFG_HUD, zRetroShell_HudEnabled
    RetroSettings_SetLong CFG_HUD_MODE, zRetroShell_HudMode
    RetroSettings_SetLong CFG_HUD_CORNER, zRetroShell_HudCorner
    RetroSettings_SetBool CFG_NOTIFY, mNotifyEnabled
    RetroSettings_SetLong CFG_POINTER, mPointerMode
    RetroSettings_SetLong CFG_LB_R, mLetterboxR
    RetroSettings_SetLong CFG_LB_G, mLetterboxG
    RetroSettings_SetLong CFG_LB_B, mLetterboxB
    RetroSettings_SetBool CFG_GAMEPAD, zRetroShell_GamepadEnabled
    RetroSettings_SetBool CFG_FOCUS_PAUSE, mFocusPauseEnabled
    RetroSettings_SetLong CFG_SLOT, mSlot
    RetroSettings_SetString CFG_HOTKEYS, UiHotkeys_GetString()
    If RetroInput_IsReady() Then RetroSettings_SetString CFG_BINDINGS, RetroInput_GetBindingsString()
    If RetroInput_IsReady() Then RetroSettings_SetString CFG_PAD_BINDINGS, RetroInput_GetPadBindingsString()
    If zRetroShell_Hwnd <> 0 Then
        RetroSettings_SetBool CFG_FULLSCREEN, UiFullscreen_IsActive()
        placement = UiWindow_GetPlacementString(zRetroShell_Hwnd)
        If Len(placement) > 0 Then RetroSettings_SetString CFG_WINDOW, placement
    End If
    RetroSettings_SetBool "UiHud", zRetroShell_HudEnabled
    RetroSettings_SetLong "UiHudMode", zRetroShell_HudMode
    RetroSettings_SetLong "UiHudCorner", zRetroShell_HudCorner
    RetroSettings_SetBool "UiNotify", mNotifyEnabled
    RetroSettings_SetLong "UiPointer", mPointerMode
    RetroSettings_SetString "UiKeys", UiHotkeys_GetString()
    If RetroInput_IsReady() Then RetroSettings_SetString "Bindings", RetroInput_GetBindingsString()
    RetroSettings_SetLong "UiSlot", mSlot
    RetroSettings_SetBool "PauseOnFocusLoss", mFocusPauseEnabled
    RetroSettings_SetBool "FullscreenTopmost", zRetroShell_Topmost
    RetroSettings_SetBool "FullScreen", UiFullscreen_IsActive()
    If Len(placement) > 0 Then RetroSettings_SetString "WindowRect", placement
    RetroSettings_Commit
End Sub

'================================================
' AddStandardItem
'================================================
Private Sub AddStandardItem(ByVal pageKey As String, ByVal kind As Long, ByVal key As String, ByVal label As String, ByVal value As String, ByVal help As String, ByVal iconId As Long)
    RetroMenu_AddItem pageKey, kind, key, label, value, help, iconId
End Sub

'================================================
' BuildStandardPages
'================================================
Private Sub BuildStandardPages()
    Dim p   As Long
    Dim i   As Long
    Dim act As Long
    Dim aid As Long
    RetroMenu_Init mInfo.DeviceName
    RetroMenu_AddPage "main", "Main Menu", "Main"
    AddStandardItem "main", UI_ITEM_ACTION, "resume", "Resume", "", "Return to the game", UiIcons_Find("main.resume")
    AddStandardItem "main", UI_ITEM_ACTION, "reset", "Reset", "", "Restart the emulated machine", UiIcons_Find("main.reset")
    AddStandardItem "main", UI_ITEM_ACTION, "open", "Open Media", "", "Load a game image or archive", UiIcons_Find("main.open")
    AddStandardItem "main", UI_ITEM_ACTION, "shot", "Screenshot", "", "Save a BMP screenshot of the game frame", UiIcons_Find("main.shot")
    AddStandardItem "main", UI_ITEM_ACTION, "exit", "Exit", "", "Close the emulator", UiIcons_Find("main.exit")
    RetroMenu_AddPage "state", "Save States", "State"
    AddStandardItem "state", UI_ITEM_CHOICE, "slot", "State Slot", "Slot " & CStr(mSlot), "Select save slot 1-5", UiIcons_Find("state.slot")
    AddStandardItem "state", UI_ITEM_ACTION, "save", "Save State", "", "Save to the selected slot", UiIcons_Find("state.save")
    AddStandardItem "state", UI_ITEM_ACTION, "load", "Load State", "", "Load from the selected slot", UiIcons_Find("state.load")
    RetroMenu_AddPage "video", "Video", "Video"
    AddStandardItem "video", UI_ITEM_TOGGLE, "fullscreen", "Fullscreen", "Off", "Toggle borderless fullscreen (Alt+Enter)", UiIcons_Find("video.fullscreen")
    AddStandardItem "video", UI_ITEM_TOGGLE, "full_topmost", "Always-on-Top", "Off", "Keep the fullscreen window above other windows", UiIcons_Find("video.full_topmost")
    AddStandardItem "video", UI_ITEM_TOGGLE, "bilinear", "Bilinear Filter", "Off", "Smooth the game image with bilinear filtering", UiIcons_Find("video.bilinear")
    If mSupportsRotation Then
        AddStandardItem "video", UI_ITEM_CHOICE, "rotation", "Rotation", RotationText(zRetroShell_Rotation), "Rotate the presented image clockwise, or Auto", UiIcons_Find("video.rotation")
    End If
    RetroMenu_AddPage "audio", "Audio", "Audio"
    AddStandardItem "audio", UI_ITEM_TOGGLE, "sound", "Sound", "On", "Mute or unmute emulator audio", UiIcons_Find("audio.sound")
    AddStandardItem "audio", UI_ITEM_RANGE, "volume", "Volume", CStr(mVolume) & "%", "Left/Right adjust volume by 5", UiIcons_Find("audio.volume")
    RetroMenu_AddPage "input", "Input", "Input"
    RetroMenu_AddPage "system", "System", "System"
    AddStandardItem "system", UI_ITEM_TOGGLE, "gamepad", "Gamepad", "Off", "Enable optional gamepads", UiIcons_Find("system.gamepad")
    AddStandardItem "system", UI_ITEM_TOGGLE, "focus_pause", "Pause On Focus Loss", "Off", "Pause emulation when the window loses focus", UiIcons_Find("system.focus_pause")
    AddStandardItem "system", UI_ITEM_CHOICE, "pointer", "Mouse Pointer", "Idle", "Never: always visible; idle: hides after 3s; always: hidden", UiIcons_Find("system.pointer")
    AddStandardItem "system", UI_ITEM_ACTION, "copy_hash", "Copy Media Hash", "", "Copy the MD5 hash of the loaded ROM to the clipboard", UiIcons_Find("system.copy_hash")
    RetroMenu_AddPage "ui", "RetroUI Settings", "UI"
    AddStandardItem "ui", UI_ITEM_TOGGLE, "hud", "Info Overlay", "Off", "Show the FPS/status badge over the game", UiIcons_Find("ui.hud")
    AddStandardItem "ui", UI_ITEM_CHOICE, "hud_mode", "Overlay Mode", "Clear", "Compact / Detailed / Clear", UiIcons_Find("ui.hud_mode")
    AddStandardItem "ui", UI_ITEM_CHOICE, "hud_corner", "Overlay Corner", "Top Left", "Where to place the RetroUI info badge", UiIcons_Find("ui.hud_corner")
    AddStandardItem "ui", UI_ITEM_TOGGLE, "notify", "Notifications", "On", "Show RetroUI notifications during gameplay", UiIcons_Find("ui.notify")
    AddStandardItem "ui", UI_ITEM_SEPARATOR, "sep_hotkeys", "", "", "", -1
    AddStandardItem "ui", UI_ITEM_RANGE, "lb_r", "Background R", CStr(mLetterboxR), "Red channel of the background", UiIcons_Find("ui.lb_r")
    AddStandardItem "ui", UI_ITEM_RANGE, "lb_g", "Background G", CStr(mLetterboxG), "Green channel of the background", UiIcons_Find("ui.lb_g")
    AddStandardItem "ui", UI_ITEM_RANGE, "lb_b", "Background B", CStr(mLetterboxB), "Blue channel of the background", UiIcons_Find("ui.lb_b")
    AddStandardItem "ui", UI_ITEM_SEPARATOR, "sep_hotkeys", "", "", "", -1
    For i = 0 To UI_HOT_COUNT - 1
        act = UiHotkeys_DisplayAction(i)
        If act >= 0 Then
            AddStandardItem "ui", UI_ITEM_KEY, "hot_" & CStr(act), UiHotkeys_ActionLabel(act), UiKeys_Name(UiHotkeys_GetKey(act)), "Press Confirm to rebind RetroUI hotkey", HotkeyIcon(act)
        End If
    Next i
    AddStandardItem "ui", UI_ITEM_SEPARATOR, "sep_reset_hotkeys", "", "", "", -1
    AddStandardItem "ui", UI_ITEM_ACTION, "hot_reset", "Reset Hotkeys", "", "Restore default RetroUI shortcuts", UiIcons_Find("ui.hot_reset")
    EmuAdapter_Register
    p = RetroMenu_FindPage("input")
    If p >= 0 Then
        For aid = 0 To RetroInput_ActionCount() - 1
            Ui_AddItem p, UI_ITEM_KEY, "bind_" & CStr(aid), RetroInput_ActionLabel(aid), "", "Press Confirm to rebind key or pad control", RetroInput_ActionIcon(aid), True
        Next aid
        Ui_AddItem p, UI_ITEM_ACTION, "reset_defaults", "Reset Defaults", "", "Restore default keyboard and pad bindings", UiIcons_Find("input.reset_defaults"), True
    End If
    RetroInput_FinalizeBindings
    If RetroSettings_HasKey(CFG_BINDINGS) Then
        RetroInput_SetBindingsString RetroSettings_GetString(CFG_BINDINGS, "")
    ElseIf RetroSettings_HasKey("Bindings") Then
        RetroInput_SetBindingsString RetroSettings_GetString("Bindings", "")
    End If
    If RetroSettings_HasKey(CFG_PAD_BINDINGS) Then
        RetroInput_SetPadBindingsString RetroSettings_GetString(CFG_PAD_BINDINGS, "")
    End If
    RetroInput_SetGamepadEnabled zRetroShell_GamepadEnabled
End Sub

'================================================
' RetroShell_RefreshMenu
'================================================
Private Sub RetroShell_RefreshMenu()
    Dim i        As Long
    Dim act      As Long
    Dim p        As Long
    Dim it       As Long
    Dim bindHelp As String
    If Not zRetroShell_Ready Then Exit Sub
    Ui_SetTitle mInfo.DeviceName
    RetroMenu_SetValue "main", "resume", vbNullString
    RetroMenu_SetValue "state", "slot", "Slot " & CStr(mSlot)
    RetroMenu_SetEnabledByKey "state", "slot", mSupportsState
    RetroMenu_SetEnabledByKey "state", "save", mSupportsState
    RetroMenu_SetEnabledByKey "state", "load", mSupportsState
    RetroMenu_SetValue "video", "fullscreen", OnOff(UiFullscreen_IsActive())
    RetroMenu_SetValue "video", "full_topmost", OnOff(zRetroShell_Topmost)
    RetroMenu_SetValue "video", "bilinear", OnOff(mBilinear)
    If mSupportsRotation Then RetroMenu_SetValue "video", "rotation", RotationText(zRetroShell_Rotation)
    RetroMenu_SetValue "audio", "sound", OnOff(Not mMuted)
    RetroMenu_SetValue "audio", "volume", CStr(mVolume) & "%"
    If zRetroInput_GamepadEnabled Then
        bindHelp = "Press Confirm to rebind key or pad control"
    Else
        bindHelp = "Press Confirm to rebind key"
    End If
    p = RetroMenu_FindPage("input")
    For i = 0 To RetroInput_ActionCount() - 1
        RetroMenu_SetValue "input", "bind_" & CStr(i), RetroInput_CombinedDisplay(i)
        If p >= 0 Then
            it = Ui_FindItem(p, "bind_" & CStr(i))
            If it >= 0 Then gUiItemHelp(p, it) = bindHelp
        End If
    Next i
    RetroMenu_SetValue "input", "reset_defaults", "Reset Defaults"
    RetroMenu_SetValue "system", "gamepad", OnOff(zRetroShell_GamepadEnabled)
    RetroMenu_SetValue "system", "focus_pause", OnOff(mFocusPauseEnabled)
    RetroMenu_SetValue "system", "pointer", PointerModeText(mPointerMode)
    RetroMenu_SetEnabledByKey "system", "copy_hash", Len(EmuAdapter_GetMediaHash()) = 32
    RetroMenu_SetValue "ui", "hud", OnOff(zRetroShell_HudEnabled)
    RetroMenu_SetValue "ui", "hud_mode", HudModeText(zRetroShell_HudMode)
    RetroMenu_SetValue "ui", "hud_corner", HudCornerText(zRetroShell_HudCorner)
    RetroMenu_SetValue "ui", "notify", OnOff(mNotifyEnabled)
    RetroMenu_SetValue "ui", "lb_r", CStr(mLetterboxR)
    RetroMenu_SetValue "ui", "lb_g", CStr(mLetterboxG)
    RetroMenu_SetValue "ui", "lb_b", CStr(mLetterboxB)
    For i = 0 To UI_HOT_COUNT - 1
        act = UiHotkeys_DisplayAction(i)
        If act >= 0 Then RetroMenu_SetValue "ui", "hot_" & CStr(act), UiKeys_Name(UiHotkeys_GetKey(act))
    Next i
    EmuAdapter_RefreshMenu
    ApplyHud
    ApplyBackColor
End Sub

'================================================
' MediaDialogTitle
'================================================
Private Function MediaDialogTitle() As String
    MediaDialogTitle = EmuAdapter_GetMediaDialogTitle()
    If Len(MediaDialogTitle) = 0 Then MediaDialogTitle = "Open Media"
End Function

'================================================
' MediaStartDir
'================================================
Private Function MediaStartDir() As String
    MediaStartDir = EmuAdapter_GetMediaStartDir()
    If Len(MediaStartDir) = 0 Then MediaStartDir = App.path
End Function

'================================================
' RetroShell_OpenMediaDialog
'================================================
Private Sub RetroShell_OpenMediaDialog()
    Dim path As String
    If mModalPaused Then Exit Sub
    mModalPaused = True
    SyncPauseState
    On Error GoTo Fail
    path = UiFileDialog_Open(zRetroShell_Hwnd, MediaStartDir(), MediaDialogTitle(), EmuAdapter_GetMediaFilter(), "")
    mModalPaused = False
    If Len(path) > 0 Then RetroShell_LoadMedia path
    mNextTick = UnsignedMs(timeGetTime())
    SyncPauseState
    Exit Sub
Fail:
    mModalPaused = False
    mNextTick = UnsignedMs(timeGetTime())
    SyncPauseState
    RetroNotify "Open media failed", UI_NOTIFY_ERROR
End Sub

'================================================
' RetroShell_SyncMenuPadPrev
'================================================
Private Sub RetroShell_SyncMenuPadPrev()
    mMenuPadPrev = gUiPadState(0) And &H3F&
    mMenuPadRawPrev = gUiPadButtons(0)
End Sub

'================================================
' RetroShell_SyncCapturePadPrev
'================================================
Private Sub RetroShell_SyncCapturePadPrev()
    Dim p As Long
    For p = 0 To 1
        mCapPadNormPrev(p) = gUiPadState(p) And &H3F&
        mCapPadRawPrev(p) = gUiPadButtons(p)
    Next p
End Sub

'================================================
' RetroShell_SetGamepadEnabled
'================================================
Private Sub RetroShell_SetGamepadEnabled(ByVal enabled As Boolean)
    zRetroShell_GamepadEnabled = enabled
    RetroInput_SetGamepadEnabled enabled
    If Not enabled Then RetroInput_ClearState
    RetroShell_SyncMenuPadPrev
    RetroShell_SyncCapturePadPrev
End Sub

'================================================
' RetroShell_PollMenuPad
'================================================
Private Sub RetroShell_PollMenuPad(ByVal nowMs As Long)
    Dim cur     As Long
    Dim raw     As Long
    Dim newBits As Long
    Dim relBits As Long
    Dim rawNew  As Long
    Dim rawRel  As Long
    If Not zRetroShell_Ready Or Not Ui_IsOpen() Then Exit Sub
    If Not zRetroInput_GamepadEnabled Then
        mMenuPadPrev = 0
        mMenuPadRawPrev = 0
        Exit Sub
    End If
    cur = gUiPadState(0) And &H3F&
    raw = gUiPadButtons(0)
    newBits = cur And (Not mMenuPadPrev)
    relBits = mMenuPadPrev And (Not cur)
    rawNew = raw And (Not mMenuPadRawPrev)
    rawRel = mMenuPadRawPrev And (Not raw)
    If (newBits And UI_PAD_UP) <> 0 Then Ui_Input UI_ACT_UP, True, nowMs
    If (relBits And UI_PAD_UP) <> 0 Then Ui_Input UI_ACT_UP, False, nowMs
    If (newBits And UI_PAD_DOWN) <> 0 Then Ui_Input UI_ACT_DOWN, True, nowMs
    If (relBits And UI_PAD_DOWN) <> 0 Then Ui_Input UI_ACT_DOWN, False, nowMs
    If (newBits And UI_PAD_LEFT) <> 0 Then Ui_Input UI_ACT_LEFT, True, nowMs
    If (relBits And UI_PAD_LEFT) <> 0 Then Ui_Input UI_ACT_LEFT, False, nowMs
    If (newBits And UI_PAD_RIGHT) <> 0 Then Ui_Input UI_ACT_RIGHT, True, nowMs
    If (relBits And UI_PAD_RIGHT) <> 0 Then Ui_Input UI_ACT_RIGHT, False, nowMs
    If (rawNew And 1) <> 0 Then Ui_Input UI_ACT_CONFIRM, True, nowMs
    If (rawRel And 1) <> 0 Then Ui_Input UI_ACT_CONFIRM, False, nowMs
    If (rawNew And 2) <> 0 Then Ui_Input UI_ACT_BACK, True, nowMs
    If (rawRel And 2) <> 0 Then Ui_Input UI_ACT_BACK, False, nowMs
    If UiGamepad_ButtonBit(rawNew, UI_MENU_PAD_TAB_PREV_BTN) Then
        Ui_Input UI_ACT_TAB_PREV, True, nowMs
        Ui_Input UI_ACT_TAB_PREV, False, nowMs
    End If
    If UiGamepad_ButtonBit(rawNew, UI_MENU_PAD_TAB_NEXT_BTN) Then
        Ui_Input UI_ACT_TAB_NEXT, True, nowMs
        Ui_Input UI_ACT_TAB_NEXT, False, nowMs
    End If
    mMenuPadPrev = cur
    mMenuPadRawPrev = raw
End Sub

'================================================
' RetroShell_PollPadCapture
'================================================
Private Sub RetroShell_PollPadCapture()
    Dim p       As Long
    Dim ctl     As Long
    Dim curNorm As Long
    Dim curRaw  As Long
    Dim newRaw  As Long
    Dim newNorm As Long
    Dim code    As Long
    If Not Ui_IsCapturing() Or mCaptureKind <> 1 Then Exit Sub
    If Not zRetroInput_GamepadEnabled Then
        mCapPadNormPrev(0) = 0: mCapPadNormPrev(1) = 0
        mCapPadRawPrev(0) = 0: mCapPadRawPrev(1) = 0
        Exit Sub
    End If
    For p = 0 To 1
        curNorm = gUiPadState(p) And &H3F&
        curRaw = gUiPadButtons(p)
        newRaw = curRaw And (Not mCapPadRawPrev(p))
        If newRaw <> 0 Then
            For ctl = 1 To 32
                If UiGamepad_ButtonBit(newRaw, ctl) Then
                    mCapPadNormPrev(p) = curNorm
                    mCapPadRawPrev(p) = curRaw
                    code = UiGamepad_MakeCode(p, UI_PADCTL_BTN_BASE + ctl)
                    RetroShell_ApplyPadCapture code
                    Exit Sub
                End If
            Next ctl
        End If
        newNorm = curNorm And (Not mCapPadNormPrev(p))
        If newNorm <> 0 Then
            For ctl = UI_PADCTL_UP To UI_PADCTL_FIRE2
                If (newNorm And UiGamepad_ControlBitMask(ctl)) <> 0 Then
                    mCapPadNormPrev(p) = curNorm
                    mCapPadRawPrev(p) = curRaw
                    code = UiGamepad_MakeCode(p, ctl)
                    RetroShell_ApplyPadCapture code
                    Exit Sub
                End If
            Next ctl
        End If
        mCapPadNormPrev(p) = curNorm
        mCapPadRawPrev(p) = curRaw
    Next p
End Sub

'================================================
' RetroShell_ApplyPadCapture
'================================================
Private Sub RetroShell_ApplyPadCapture(ByVal padCode As Long)
    Dim nm       As String
    Dim actionId As Long
    If Not zRetroInput_GamepadEnabled Or mCaptureKind <> 1 Then Exit Sub
    nm = UiGamepad_CodeName(padCode)
    If Len(nm) = 0 Then Exit Sub
    actionId = mCaptureAction
    RetroInput_BindPad actionId, padCode
    mCaptureKind = 0
    mCaptureAction = -1
    Ui_EndKeyCapture
    RetroNotify "Bound " & RetroInput_ActionLabel(actionId) & " to " & nm, UI_NOTIFY_SUCCESS
    RetroShell_SyncMenuPadPrev
    RetroInput_SuppressPadsUntilRelease
    RetroShell_SaveSettings
    RetroShell_RefreshMenu
End Sub

'================================================
' RetroShell_ApplyCapture
'================================================
Private Sub RetroShell_ApplyCapture(ByVal keyCode As Long)
    Dim nm As String
    Dim h  As Long
    nm = UiKeys_Name(keyCode)
    If mCaptureKind = 1 Then
        If keyCode <= 0 Or keyCode > 255 Then Exit Sub
        RetroInput_BindKey mCaptureAction, keyCode
        For h = 0 To UI_HOT_COUNT - 1
            If UiHotkeys_GetKey(h) = keyCode Then UiHotkeys_SetKey h, 0
        Next h
        RetroNotify "Bound " & RetroInput_ActionLabel(mCaptureAction) & " to " & nm, UI_NOTIFY_SUCCESS
    ElseIf mCaptureKind = 2 Then
        If UiHotkeys_KeyReserved(keyCode) Then
            RetroNotify "Key is reserved for menu navigation", UI_NOTIFY_WARN
        Else
            UiHotkeys_SetKey mCaptureAction, keyCode
            RetroInput_RemoveKey keyCode
            RetroNotify "Bound " & UiHotkeys_ActionLabel(mCaptureAction) & " to " & nm, UI_NOTIFY_SUCCESS
        End If
    End If
    mCaptureKind = 0
    mCaptureAction = -1
    RetroShell_SyncMenuPadPrev
    RetroShell_SaveSettings
End Sub

'================================================
' RetroShell_ApplyHotkey
'================================================
Private Sub RetroShell_ApplyHotkey(ByVal actionId As Long)
    Dim v As Long
    Select Case actionId
    Case UI_HOT_PAUSE
        RetroShell_TogglePause
        If mPaused Then RetroNotify "Paused", UI_NOTIFY_INFO Else RetroNotify "Resumed", UI_NOTIFY_INFO
    Case UI_HOT_STEP
        If mPaused Then
            RetroShell_StepFrame
            RenderGameFrame
            RetroNotify "Step frame", UI_NOTIFY_INFO
        End If
    Case UI_HOT_RESET
        EmuAdapter_Reset
        mHasFrame = False
        UpdateHudLines
        RetroNotify "Emulator reset", UI_NOTIFY_SUCCESS
    Case UI_HOT_QUICK_SAVE
        RetroShell_SaveState True
    Case UI_HOT_QUICK_LOAD
        RetroShell_LoadState True
    Case UI_HOT_MUTE
        mMuted = Not mMuted
        ApplyAudio
        If mMuted Then RetroNotify "Muted", UI_NOTIFY_INFO Else RetroNotify "Unmuted", UI_NOTIFY_INFO
    Case UI_HOT_SCREENSHOT
        RetroShell_TakeScreenshot
    Case UI_HOT_VOL_DOWN
        v = ClampLong(mVolume - 5, 0, 100)
        If v <> mVolume Then
            mVolume = v
            ApplyAudio
        End If
        RetroNotify "Volume " & CStr(mVolume) & "%", UI_NOTIFY_INFO
    Case UI_HOT_VOL_UP
        v = ClampLong(mVolume + 5, 0, 100)
        If v <> mVolume Then
            mVolume = v
            ApplyAudio
        End If
        RetroNotify "Volume " & CStr(mVolume) & "%", UI_NOTIFY_INFO
    Case UI_HOT_INFO
        zRetroShell_HudEnabled = Not zRetroShell_HudEnabled
        ApplyHud
        If zRetroShell_HudEnabled Then RetroNotify "Info overlay ON", UI_NOTIFY_INFO Else RetroNotify "Info overlay OFF", UI_NOTIFY_INFO
    Case UI_HOT_FULLSCREEN
        UiFullscreen_Toggle zRetroShell_Hwnd
    Case UI_HOT_OPEN_MEDIA
        RetroShell_OpenMediaDialog
    End Select
    RetroShell_SaveSettings
    If Ui_IsOpen() Then RetroShell_RefreshMenu
End Sub

'================================================
' StateDir
'================================================
Private Function StateDir() As String
    StateDir = App.path & "\states"
End Function

'================================================
' StatePath
'================================================
Private Function StatePath(ByVal quick As Boolean) As String
    If quick Then
        StatePath = StateDir() & "\quick.sav"
    Else
        StatePath = StateDir() & "\slot" & CStr(mSlot) & ".sav"
    End If
End Function

'================================================
' SaveBytes
'================================================
Private Function SaveBytes(ByVal path As String, ByRef data() As Byte) As Boolean
    Dim f As Integer
    On Error GoTo Fail
    f = FreeFile
    Open path For Binary Access Write As #f
    If UBound(data) >= LBound(data) Then Put #f, , data
    Close #f
    f = 0
    SaveBytes = True
    Exit Function
Fail:
    On Error Resume Next
    If f <> 0 Then Close #f
    Err.Clear
    On Error GoTo 0
    SaveBytes = False
End Function

'================================================
' LoadBytes
'================================================
Private Function LoadBytes(ByVal path As String, ByRef data() As Byte) As Boolean
    Dim f As Integer
    Dim n As Long
    On Error GoTo Fail
    If Len(dir$(path)) = 0 Then Exit Function
    f = FreeFile
    Open path For Binary Access Read As #f
    n = LOF(f)
    If n <= 0 Then
        Close #f
        Exit Function
    End If
    ReDim data(0 To n - 1)
    Get #f, , data
    Close #f
    f = 0
    LoadBytes = True
    Exit Function
Fail:
    On Error Resume Next
    If f <> 0 Then Close #f
    Err.Clear
    On Error GoTo 0
    LoadBytes = False
End Function

'================================================
' RetroShell_SaveState
'================================================
Private Sub RetroShell_SaveState(ByVal quick As Boolean)
    Dim data() As Byte
    Dim path   As String
    If Not mSupportsState Then
        RetroNotify "Save states are not supported", UI_NOTIFY_WARN
        Exit Sub
    End If
    If Not EmuAdapter_SaveState(data) Then
        RetroNotify "Save state failed", UI_NOTIFY_ERROR
        Exit Sub
    End If
    If Not UiSlots_EnsureDir(StateDir()) Then
        RetroNotify "Save state failed", UI_NOTIFY_ERROR
        Exit Sub
    End If
    path = StatePath(quick)
    If SaveBytes(path, data) Then
        If quick Then
            RetroNotify "Quick save slot 1", UI_NOTIFY_SUCCESS
        Else
            RetroNotify "Saved to slot " & CStr(mSlot), UI_NOTIFY_SUCCESS
        End If
    Else
        RetroNotify "Save state failed", UI_NOTIFY_ERROR
    End If
End Sub

'================================================
' RetroShell_LoadState
'================================================
Private Sub RetroShell_LoadState(ByVal quick As Boolean)
    Dim data() As Byte
    Dim path   As String
    If Not mSupportsState Then
        RetroNotify "Save states are not supported", UI_NOTIFY_WARN
        Exit Sub
    End If
    path = StatePath(quick)
    If Not LoadBytes(path, data) Then
        If quick Then RetroNotify "No quick save", UI_NOTIFY_WARN Else RetroNotify "Slot " & CStr(mSlot) & " is empty", UI_NOTIFY_WARN
        Exit Sub
    End If
    If EmuAdapter_LoadState(data) Then
        mHasFrame = False
        UpdateHudLines
        If quick Then
            RetroNotify "Quick load slot 1", UI_NOTIFY_SUCCESS
        Else
            RetroNotify "Loaded slot " & CStr(mSlot), UI_NOTIFY_SUCCESS
        End If
    Else
        RetroNotify "Load state failed", UI_NOTIFY_ERROR
    End If
End Sub

'================================================
' RetroShell_LoadMedia
'================================================
Private Function RetroShell_LoadMedia(ByVal path As String) As Boolean
    If Len(path) = 0 Then Exit Function
    If Not EmuAdapter_LoadMedia(path) Then
        RetroNotify "Load failed: " & EmuAdapter_GetLastError(), UI_NOTIFY_ERROR
        Exit Function
    End If
    mPaused = False
    mGameTitle = EmuAdapter_GetGameTitle()
    mHasFrame = False
    Ui_Close
    mNextTick = UnsignedMs(timeGetTime())
    SyncPauseState
    UpdateHudLines
    RetroNotify "Loaded " & FileNameOf(path), UI_NOTIFY_SUCCESS
    RetroShell_LoadMedia = True
End Function

'================================================
' RetroShell_TakeScreenshot
'================================================
Private Sub RetroShell_TakeScreenshot()
    Dim outPath As String
    Dim sw      As Long
    Dim sh      As Long
    Dim dibPtr  As Long
    dibPtr = EmuAdapter_GetFrameDib(sw, sh)
    If RetroVideo_SaveScreenshot(App.path, dibPtr, outPath) Then
        RetroNotify "Screenshot saved", UI_NOTIFY_SCREENSHOT
    Else
        RetroNotify "Screenshot failed", UI_NOTIFY_ERROR
    End If
End Sub

'================================================
' StepValue
'================================================
Private Function StepValue(ByVal current As Long, ByVal dir As Long, ByVal count As Long) As Long
    Dim v As Long
    If dir < 0 Then
        v = current - 1
    Else
        v = current + 1
    End If
    If v < 0 Then v = count - 1
    If v >= count Then v = 0
    StepValue = v
End Function

'================================================
' RetroShell_ProcessRequests
'================================================
Public Sub RetroShell_ProcessRequests()
    Dim req      As Long
    Dim pg       As Long
    Dim it       As Long
    Dim dir      As Long
    Dim key      As String
    Dim a        As Long
    Dim act      As Long
    Dim v        As Long
    Dim delta    As Long
    Dim handled  As Boolean
    Dim hashText As String
    Dim copyOK   As Boolean
    Do While Ui_NextRequest(req, pg, it, dir)
        key = LCase$(Ui_GetItemKey(pg, it))
        handled = False
        If req = UI_REQ_PAGE Then
            handled = True
        ElseIf req = UI_REQ_ACTIVATE Then
            If left$(key, 5) = "bind_" And Len(key) > 5 Then
                a = CLng(val(Mid$(key, 6)))
                If a >= 0 And a < RetroInput_ActionCount() Then
                    mCaptureKind = 1
                    mCaptureAction = a
                    UiGamepad_InvalidateCache
                    If zRetroInput_GamepadEnabled Then
                        Ui_BeginActionCapture RetroInput_ActionLabel(a), RetroInput_CombinedFullDisplay(a)
                        RetroShell_SyncCapturePadPrev
                    Else
                        Ui_BeginKeyCapture RetroInput_ActionLabel(a), RetroInput_CombinedFullDisplay(a)
                    End If
                End If
                handled = True
            ElseIf left$(key, 4) = "hot_" And Len(key) > 4 And IsNumeric(Mid$(key, 5)) Then
                act = CLng(val(Mid$(key, 5)))
                If act >= 0 And act < UI_HOT_COUNT Then
                    mCaptureKind = 2
                    mCaptureAction = act
                    Ui_BeginKeyCapture UiHotkeys_ActionLabel(act), UiKeys_Name(UiHotkeys_GetKey(act))
                End If
                handled = True
            Else
                Select Case key
                Case "resume"
                    Ui_Close
                    handled = True
                Case "reset"
                    EmuAdapter_Reset
                    mHasFrame = False
                    Ui_Close
                    UpdateHudLines
                    RetroNotify "Emulator reset", UI_NOTIFY_SUCCESS
                    handled = True
                Case "open"
                    RetroShell_OpenMediaDialog
                    handled = True
                Case "shot"
                    RetroShell_TakeScreenshot
                    handled = True
                Case "exit"
                    RetroShell_RequestExit
                    handled = True
                Case "save"
                    RetroShell_SaveState False
                    handled = True
                Case "load"
                    RetroShell_LoadState False
                    handled = True
                Case "fullscreen"
                    UiFullscreen_Toggle zRetroShell_Hwnd
                    handled = True
                Case "full_topmost"
                    zRetroShell_Topmost = Not zRetroShell_Topmost
                    UiFullscreen_SetTopmost zRetroShell_Topmost
                    RetroNotify OnOff(zRetroShell_Topmost), UI_NOTIFY_INFO
                    handled = True
                Case "bilinear"
                    mBilinear = Not mBilinear
                    handled = True
                Case "rotation"
                    zRetroShell_Rotation = NextRotationMode(zRetroShell_Rotation, 1, mRotationModes)
                    zRetroShell_ApplyRotation
                    handled = True
                Case "sound"
                    mMuted = Not mMuted
                    ApplyAudio
                    If mMuted Then RetroNotify "Muted", UI_NOTIFY_INFO Else RetroNotify "Unmuted", UI_NOTIFY_INFO
                    handled = True
                Case "volume"
                    delta = 5
                    If mVolume + delta > 100 Then v = 100 Else v = mVolume + delta
                    If v <> mVolume Then
                        mVolume = v
                        ApplyAudio
                    End If
                    RetroNotify "Volume " & CStr(mVolume) & "%", UI_NOTIFY_INFO
                    handled = True
                Case "reset_defaults"
                    RetroInput_ResetDefaults
                    RetroNotify "Default bindings restored", UI_NOTIFY_SUCCESS
                    handled = True
                Case "copy_hash"
                    hashText = EmuAdapter_GetMediaHash()
                    If Len(hashText) = 0 Then
                        RetroNotify "No media loaded", UI_NOTIFY_WARN
                    Else
                        copyOK = CopyTextToClipboard(hashText)
                        If copyOK Then
                            RetroNotify "MD5 copied to clipboard", UI_NOTIFY_SUCCESS
                        Else
                            RetroNotify "Clipboard copy failed", UI_NOTIFY_ERROR
                        End If
                    End If
                    handled = True
                Case "gamepad"
                    RetroShell_SetGamepadEnabled Not zRetroShell_GamepadEnabled
                    handled = True
                Case "focus_pause"
                    mFocusPauseEnabled = Not mFocusPauseEnabled
                    If Not mFocusPauseEnabled And mFocusPaused Then
                        mFocusPaused = False
                        mNextTick = UnsignedMs(timeGetTime())
                        SyncPauseState
                        UpdateHudLines
                    End If
                    handled = True
                Case "pointer"
                    mPointerMode = StepValue(mPointerMode, 1, UI_POINTER_COUNT)
                    If mPointerReady Then UiPointer_SetMode mPointerMode
                    handled = True
                Case "hud"
                    zRetroShell_HudEnabled = Not zRetroShell_HudEnabled
                    ApplyHud
                    handled = True
                Case "hud_mode"
                    zRetroShell_HudMode = StepValue(zRetroShell_HudMode, 1, UI_HUD_MODE_COUNT)
                    ApplyHud
                    handled = True
                Case "hud_corner"
                    zRetroShell_HudCorner = StepValue(zRetroShell_HudCorner, 1, UI_HUD_CORNER_COUNT)
                    ApplyHud
                    handled = True
                Case "notify"
                    mNotifyEnabled = Not mNotifyEnabled
                    handled = True
                Case "lb_r"
                    mLetterboxR = ClampLong(mLetterboxR + 8, 0, 255)
                    ApplyBackColor
                    handled = True
                Case "lb_g"
                    mLetterboxG = ClampLong(mLetterboxG + 8, 0, 255)
                    ApplyBackColor
                    handled = True
                Case "lb_b"
                    mLetterboxB = ClampLong(mLetterboxB + 8, 0, 255)
                    ApplyBackColor
                    handled = True
                Case "hot_reset"
                    UiHotkeys_Reset
                    RetroNotify "Hotkeys reset", UI_NOTIFY_SUCCESS
                    handled = True
                Case Else
                    handled = EmuAdapter_MenuAction(key)
                End Select
            End If
        ElseIf req = UI_REQ_CHANGE Then
            If key = "slot" Then
                mSlot = StepValue(mSlot - 1, dir, RETRO_SHELL_MAX_SLOTS) + 1
                handled = True
            ElseIf key = "volume" Then
                v = ClampLong(mVolume + dir * 5, 0, 100)
                If v <> mVolume Then
                    mVolume = v
                    ApplyAudio
                End If
                RetroNotify "Volume " & CStr(mVolume) & "%", UI_NOTIFY_INFO
                handled = True
            ElseIf key = "lb_r" Then
                mLetterboxR = ClampLong(mLetterboxR + dir * 8, 0, 255)
                ApplyBackColor
                handled = True
            ElseIf key = "lb_g" Then
                mLetterboxG = ClampLong(mLetterboxG + dir * 8, 0, 255)
                ApplyBackColor
                handled = True
            ElseIf key = "lb_b" Then
                mLetterboxB = ClampLong(mLetterboxB + dir * 8, 0, 255)
                ApplyBackColor
                handled = True
            ElseIf key = "hud_mode" Then
                zRetroShell_HudMode = StepValue(zRetroShell_HudMode, dir, UI_HUD_MODE_COUNT)
                ApplyHud
                handled = True
            ElseIf key = "hud_corner" Then
                zRetroShell_HudCorner = StepValue(zRetroShell_HudCorner, dir, UI_HUD_CORNER_COUNT)
                ApplyHud
                handled = True
            ElseIf key = "rotation" Then
                zRetroShell_Rotation = NextRotationMode(zRetroShell_Rotation, dir, mRotationModes)
                zRetroShell_ApplyRotation
                handled = True
            ElseIf key = "pointer" Then
                mPointerMode = StepValue(mPointerMode, dir, UI_POINTER_COUNT)
                If mPointerReady Then UiPointer_SetMode mPointerMode
                handled = True
            ElseIf key = "fullscreen" Then
                UiFullscreen_Toggle zRetroShell_Hwnd
                handled = True
            ElseIf key = "full_topmost" Then
                zRetroShell_Topmost = Not zRetroShell_Topmost
                UiFullscreen_SetTopmost zRetroShell_Topmost
                RetroNotify OnOff(zRetroShell_Topmost), UI_NOTIFY_INFO
                handled = True
            ElseIf key = "bilinear" Then
                mBilinear = Not mBilinear
                handled = True
            ElseIf key = "sound" Then
                mMuted = Not mMuted
                ApplyAudio
                If mMuted Then RetroNotify "Muted", UI_NOTIFY_INFO Else RetroNotify "Unmuted", UI_NOTIFY_INFO
                handled = True
            ElseIf key = "gamepad" Then
                RetroShell_SetGamepadEnabled Not zRetroShell_GamepadEnabled
                handled = True
            ElseIf key = "focus_pause" Then
                mFocusPauseEnabled = Not mFocusPauseEnabled
                If Not mFocusPauseEnabled And mFocusPaused Then
                    mFocusPaused = False
                    mNextTick = UnsignedMs(timeGetTime())
                    SyncPauseState
                    UpdateHudLines
                End If
                handled = True
            ElseIf key = "hud" Then
                zRetroShell_HudEnabled = Not zRetroShell_HudEnabled
                ApplyHud
                handled = True
            ElseIf key = "notify" Then
                mNotifyEnabled = Not mNotifyEnabled
                handled = True
            Else
                handled = EmuAdapter_MenuChange(key, dir)
            End If
        End If
    Loop
    SyncPauseState
    RetroShell_RefreshMenu
    RetroShell_SaveSettings
End Sub

'================================================
' RetroShell_CaptureBackdrop
'================================================
Private Sub RetroShell_CaptureBackdrop()
    Dim x      As Long
    Dim y      As Long
    Dim sx     As Long
    Dim sy     As Long
    Dim c      As Long
    Dim r      As Long
    Dim g      As Long
    Dim b      As Long
    Dim sw     As Long
    Dim sh     As Long
    Dim dibPtr As Long
    dibPtr = EmuAdapter_GetFrameDib(sw, sh)
    If dibPtr = 0 Or sw < 1 Or sh < 1 Then Exit Sub
    For y = 0 To UI_H - 1
        sy = (y * sh) \ UI_H
        If sy >= sh Then sy = sh - 1
        For x = 0 To UI_W - 1
            sx = (x * sw) \ UI_W
            If sx >= sw Then sx = sw - 1
            CopyMemory c, ByVal dibPtr + ((sy * sw + sx) * 4), 4
            r = ((c \ 65536) And 255) \ 2
            g = ((c \ 256) And 255) \ 2
            b = (c And 255) \ 2
            gUiBackdrop(y * UI_W + x) = r * 65536 + g * 256 + b
        Next x
    Next y
    gUiHasBackdrop = True
End Sub

'================================================
' RenderGameFrame
'================================================
Private Sub RenderGameFrame()
    Dim dx     As Long
    Dim dy     As Long
    Dim dw     As Long
    Dim dh     As Long
    Dim sw     As Long
    Dim sh     As Long
    Dim dibPtr As Long
    If zRetroShell_Form Is Nothing Then Exit Sub
    UiOsd_Render
    dibPtr = EmuAdapter_GetFrameDib(sw, sh)
    zRetroShell_Form.AutoRedraw = True
    zRetroShell_Form.PSet (0, 0), 0
    RetroVideo_Present zRetroShell_Form.hdc, zRetroShell_Form.ScaleWidth, zRetroShell_Form.ScaleHeight, dibPtr, mBilinear
    If UiOsd_HasContent() Then
        If RetroVideo_DestRect(zRetroShell_Form.ScaleWidth, zRetroShell_Form.ScaleHeight, dx, dy, dw, dh) Then
            RetroVideo_PresentOsd zRetroShell_Form.hdc, dx, dy, dw, dh
        End If
    End If
    zRetroShell_Form.AutoRedraw = False
End Sub

'================================================
' RenderMenuFrame
'================================================
Private Sub RenderMenuFrame()
    If zRetroShell_Form Is Nothing Then Exit Sub
    RetroShell_RefreshMenu
    Ui_Render
    zRetroShell_Form.AutoRedraw = True
    zRetroShell_Form.PSet (0, 0), 0
    UiPresent_Paint zRetroShell_Form.hdc, zRetroShell_Form.ScaleWidth, zRetroShell_Form.ScaleHeight
    zRetroShell_Form.AutoRedraw = False
End Sub

'================================================
' RenderCurrentView
'================================================
Private Sub RenderCurrentView()
    If Not zRetroShell_Ready Then Exit Sub
    If Ui_IsOpen() Then
        RenderMenuFrame
    Else
        RenderGameFrame
    End If
End Sub

'================================================
' RetroShell_StepFrame
'================================================
Private Sub RetroShell_StepFrame()
    Dim ok As Boolean
    If Not zRetroShell_Ready Then Exit Sub
    If RetroVideo_Width() < 1 Or RetroVideo_Height() < 1 Then Exit Sub
    ok = EmuAdapter_RunFrame()
    mHasFrame = ok
    If ok Then mGameTitle = EmuAdapter_GetGameTitle()
End Sub

'================================================
' RetroShell_FormLoad
'================================================
Public Sub RetroShell_FormLoad(ByVal frm As Form)
    Set zRetroShell_Form = frm
    zRetroShell_Hwnd = frm.hWnd
    frm.AutoRedraw = True
    zRetroShell_Ready = False
    mActivated = False
    mRunning = False
    mQuit = False
    mExitRequested = False
    mShutdownDone = False
    mPointerReady = False
    mHasFrame = False
    mPaused = False
    mFocusPaused = False
    mModalPaused = False
    mAdapterPaused = False
    mCaptureKind = 0
    mCaptureAction = -1
    mMenuPadPrev = 0
    mMenuPadRawPrev = 0
    mCapPadNormPrev(0) = 0
    mCapPadNormPrev(1) = 0
    mCapPadRawPrev(0) = 0
    mCapPadRawPrev(1) = 0
    mMenuWasOpen = False
    mPadPollNext = 0
    mFps = 0#
    mFpsFrames = 0
    mGameTitle = ""
    zRetroShell_LastNow = timeGetTime()
End Sub

'================================================
' RetroShell_InitShell
'================================================
Private Sub RetroShell_InitShell()
    Dim savedPlacement As String
    If zRetroShell_Ready Then Exit Sub
    If zRetroShell_Form Is Nothing Then Exit Sub
    UiThemeInit
    Ui_Reset
    Ui_NotifyClear
    Ui_HudReset
    gUiHasBackdrop = False
    Ui_ResetFooterScroll
    UiOsd_Reset
    On Error GoTo InitFail
    EmuAdapter_GetInfo mInfo
    If Len(mInfo.DeviceName) = 0 Then mInfo.DeviceName = "RetroUI"
    If mInfo.ScreenWidth < 1 Then mInfo.ScreenWidth = 256
    If mInfo.ScreenHeight < 1 Then mInfo.ScreenHeight = 240
    If mInfo.aspectW < 1 Then mInfo.aspectW = 4
    If mInfo.aspectH < 1 Then mInfo.aspectH = 3
    If mInfo.TargetFps <= 0# Then mInfo.TargetFps = 60#
    If mInfo.TargetFps < 1# Then mInfo.TargetFps = 1#
    If mInfo.TargetFps > 240# Then mInfo.TargetFps = 240#
    mInfo.DefaultVolume = ClampLong(mInfo.DefaultVolume, 0, 100)
    mSupportsRotation = mInfo.SupportsRotation
    mSupportsState = mInfo.SupportsState
    mRotationModes = NormalizeRotationModes(mInfo.RotationModes)
    If mSupportsRotation Then
        mAdapterHandlesRotation = mInfo.AdapterHandlesRotation
        mInfo.DefaultRotation = NormalizeRotation(mInfo.DefaultRotation, mRotationModes)
    Else
        mAdapterHandlesRotation = False
        mInfo.DefaultRotation = RETRO_ROT_0
    End If
    zRetroShell_AutoRotation = RETRO_ROT_0
    LoadShellSettings
    RetroVideo_Configure mInfo.ScreenWidth, mInfo.ScreenHeight, mInfo.aspectW, mInfo.aspectH
    zRetroShell_ApplyRotation
    ApplyBackColor
    UiPresent_Init
    UiPresent_SetBackColor mLetterboxR, mLetterboxG, mLetterboxB
    UiFullscreen_Init zRetroShell_Hwnd
    UiFullscreen_SetTopmost zRetroShell_Topmost
    If mPointerReady = False Then
        If FormHasMouseIcon(zRetroShell_Form) Then
            UiPointer_Init zRetroShell_Form
            mPointerReady = True
            UiPointer_SetMode mPointerMode
        End If
    End If
    EmuAdapter_Init
    If Len(EmuAdapter_GetLastError()) > 0 Then
        MsgBox EmuAdapter_GetLastError(), vbCritical, mInfo.DeviceName
        mQuit = True
        zRetroShell_Ready = False
        Exit Sub
    End If
    RetroInput_ResetRegistry
    BuildStandardPages
    ApplyAudio
    ApplyHud
    zRetroShell_Ready = True
    If RetroSettings_HasKey(CFG_WINDOW) Then
        savedPlacement = RetroSettings_GetString(CFG_WINDOW, "")
    Else
        savedPlacement = RetroSettings_GetString("WindowRect", "")
    End If
    UiWindow_ApplyOrCenter zRetroShell_Hwnd, savedPlacement, 320, 240
    mNextTick = UnsignedMs(timeGetTime())
    mFpsTime = mNextTick
    RetroShell_RefreshMenu
    UpdateHudLines
    RetroShell_FormActivate_NoEvent
    Exit Sub
InitFail:
    zRetroShell_Ready = False
    On Error Resume Next
    MsgBox "RetroUI shell init failed: " & Err.Description, vbCritical, "RetroUI"
End Sub

'================================================
' RetroShell_FormActivate_NoEvent
'================================================
Public Sub RetroShell_FormActivate_NoEvent()
    If Not zRetroShell_Ready Then Exit Sub
    mActivated = True
    mNextTick = UnsignedMs(timeGetTime())
    TrySetFocus zRetroShell_Form
    If mFocusPaused Then
        mFocusPaused = False
        SyncPauseState
    End If
    UpdateHudLines
    RenderCurrentView
End Sub

'================================================
' RetroShell_FormActivate
'================================================
Public Sub RetroShell_FormActivate(ByVal frm As Form)
    If Not zRetroShell_Ready Then Exit Sub
    mActivated = True
    mNextTick = UnsignedMs(timeGetTime())
    mFpsTime = mNextTick
    mFpsFrames = 0
    TrySetFocus frm
    If mFocusPaused Then
        mFocusPaused = False
        SyncPauseState
    End If
    UpdateHudLines
    RenderCurrentView
End Sub

'================================================
' RetroShell_FormDeactivate
'================================================
Public Sub RetroShell_FormDeactivate()
    If Not zRetroShell_Ready Then Exit Sub
    ClearInputState
    If mFocusPauseEnabled Then
        mFocusPaused = True
        SyncPauseState
        UpdateHudLines
    End If
End Sub

'================================================
' RetroShell_FormResize
'================================================
Public Sub RetroShell_FormResize()
    If Not zRetroShell_Ready Or Not mActivated Then Exit Sub
    RenderCurrentView
End Sub

'================================================
' RetroShell_FormMouseMove
'================================================
Public Sub RetroShell_FormMouseMove(ByVal x As Single, ByVal y As Single)
    If mPointerReady And zRetroShell_Ready Then UiPointer_MouseMove x, y
End Sub

'================================================
' RetroShell_FormMouseDown
'================================================
Public Sub RetroShell_FormMouseDown()
    If mPointerReady And zRetroShell_Ready Then UiPointer_MouseDown
End Sub

'================================================
' RetroShell_FormMouseUp
'================================================
Public Sub RetroShell_FormMouseUp()
    If mPointerReady And zRetroShell_Ready Then UiPointer_MouseUp
End Sub

'================================================
' RetroShell_FormQueryUnload
'================================================
Public Sub RetroShell_FormQueryUnload(ByVal frm As Form, ByRef cancel As Integer)
    mQuit = True
    mRunning = False
End Sub

'================================================
' RetroShell_FormUnload
'================================================
Public Sub RetroShell_FormUnload(ByVal frm As Form)
    mQuit = True
    RetroShell_Shutdown
End Sub

'================================================
' RetroShell_Shutdown
'================================================
Private Sub RetroShell_Shutdown()
    If mShutdownDone Then Exit Sub
    mShutdownDone = True
    If zRetroShell_Ready Then
        On Error Resume Next
        EmuAdapter_Shutdown
        Err.Clear
        On Error GoTo 0
    End If
    On Error Resume Next
    RetroShell_SaveSettings
    Err.Clear
    On Error GoTo 0
    If Ui_IsOpen() Then Ui_Close
    If mPointerReady Then
        On Error Resume Next
        UiPointer_Shutdown
        Err.Clear
        On Error GoTo 0
    End If
    If zRetroShell_Hwnd <> 0 Then
        On Error Resume Next
        UiFullscreen_Shutdown zRetroShell_Hwnd
        Err.Clear
        On Error GoTo 0
    End If
    On Error Resume Next
    RetroVideo_Shutdown
    Err.Clear
    On Error GoTo 0
    zRetroShell_Ready = False
    mRunning = False
    mActivated = False
    mPointerReady = False
    Set zRetroShell_Form = Nothing
End Sub

'================================================
' RetroShell_KeyDown
'================================================
Public Sub RetroShell_KeyDown(ByRef keyCode As Integer, ByVal shift As Integer)
    Dim key      As Long
    Dim shiftVal As Long
    Dim nowMs    As Long
    Dim action   As Long
    Dim hot      As Long
    If Not zRetroShell_Ready Then Exit Sub
    key = keyCode
    shiftVal = shift
    nowMs = timeGetTime()
    zRetroShell_LastNow = nowMs
    If UiHotkeys_HandleQuitKey(key, shiftVal) Then
        keyCode = 0
        RetroShell_RequestExit
        Exit Sub
    End If
    If UiFullscreen_HandleKey(key, shiftVal) Then
        keyCode = 0
        RenderCurrentView
        Exit Sub
    End If
    If Ui_IsCapturing() Then
        keyCode = 0
        If key = 27 Then
            Ui_EndKeyCapture
            mCaptureKind = 0
            mCaptureAction = -1
            RetroShell_SyncMenuPadPrev
        Else
            RetroShell_ApplyCapture key
            Ui_EndKeyCapture
        End If
        RetroShell_RefreshMenu
        RenderCurrentView
        Exit Sub
    End If
    hot = UiHotkeys_ActionForKeyMod(key, shiftVal)
    If key = 27 Or hot = UI_HOT_MENU Then
        If Not UiKeys_MenuToggleEdge(key) Then
            keyCode = 0
            Exit Sub
        End If
    End If
    If hot = UI_HOT_FULLSCREEN Then
        keyCode = 0
        UiFullscreen_Toggle zRetroShell_Hwnd
        RenderCurrentView
        Exit Sub
    End If
    If hot = UI_HOT_MENU Then
        keyCode = 0
        If Ui_IsOpen() Then
            Ui_Close
            mNextTick = UnsignedMs(timeGetTime())
            SyncPauseState
            RenderCurrentView
        Else
            RetroShell_CaptureBackdrop
            Ui_Open
            mMenuWasOpen = True
            UiGamepad_InvalidateCache
            RetroShell_SyncMenuPadPrev
            SyncPauseState
            RetroShell_RefreshMenu
            RenderMenuFrame
            TrySetFocus zRetroShell_Form
        End If
        Exit Sub
    End If
    If Ui_IsOpen() Then
        keyCode = 0
        If UiKeys_ActionForKey(key, shiftVal, action) Then
            Ui_Input action, True, nowMs
            RetroShell_ProcessRequests
            If mQuit Then Exit Sub
            If Not Ui_IsOpen() Then
                mNextTick = UnsignedMs(timeGetTime())
                SyncPauseState
            End If
            RenderCurrentView
        End If
        Exit Sub
    End If
    If hot >= 0 Then
        keyCode = 0
        RetroShell_ApplyHotkey hot
        RenderCurrentView
        Exit Sub
    End If
    RetroInput_KeyDown key
    keyCode = 0
End Sub

'================================================
' RetroShell_KeyUp
'================================================
Public Sub RetroShell_KeyUp(ByRef keyCode As Integer, ByVal shift As Integer)
    Dim key      As Long
    Dim shiftVal As Long
    Dim nowMs    As Long
    Dim action   As Long
    If Not zRetroShell_Ready Then Exit Sub
    key = keyCode
    shiftVal = shift
    nowMs = timeGetTime()
    zRetroShell_LastNow = nowMs
    UiKeys_MenuKeyUp key
    RetroInput_KeyUp key
    If Ui_IsOpen() Then
        If Not Ui_IsCapturing() Then
            If UiKeys_ActionForKey(key, shiftVal, action) Then
                Ui_Input action, False, nowMs
                RetroShell_ProcessRequests
                If Not mQuit Then RenderCurrentView
            End If
        End If
        keyCode = 0
        Exit Sub
    End If
    keyCode = 0
End Sub

'================================================
' RetroShell_Start
'================================================
Public Sub RetroShell_Start()
    RetroShell_FormLoad frmMain
    RetroShell_Run
    UnloadShellForm
End Sub

'================================================
' RetroShell_Run
'================================================
Public Sub RetroShell_Run()
    Dim nowMs   As Long
    Dim nowU    As Double
    Dim waitMs  As Long
    Dim ptrWait As Long
    Dim frameMs As Double
    Dim rate    As Double
    If mRunning Then Exit Sub
    If zRetroShell_Form Is Nothing Then Exit Sub
    mRunning = True
    On Error GoTo LoopFail
    RetroShell_InitShell
    zRetroShell_Form.Visible = True
    If Not zRetroShell_Ready Then
        mRunning = False
        Exit Sub
    End If
    If mStartFullscreen Then
        UiFullscreen_Set zRetroShell_Hwnd, True
        mStartFullscreen = False
    End If
    TrySetFocus zRetroShell_Form
    On Error GoTo LoopFail
    timeBeginPeriod 1
    mNextTick = UnsignedMs(timeGetTime())
    mFpsTime = mNextTick
    mFpsFrames = 0
    Do While Not mQuit
        PumpMessages
        If mQuit Then Exit Do
        If mMenuWasOpen And Not Ui_IsOpen() Then RetroInput_SuppressPadsUntilRelease
        mMenuWasOpen = Ui_IsOpen()
        nowMs = timeGetTime()
        zRetroShell_LastNow = nowMs
        nowU = UnsignedMs(nowMs)
        Ui_NotifyTick nowMs
        If mPointerReady Then UiPointer_Tick nowMs
        rate = EmuAdapter_GetTargetFps()
        If rate <= 0# Or rate > 240# Then rate = mInfo.TargetFps
        If rate <= 0# Then rate = 60#
        frameMs = 1000# / rate
        If Ui_IsOpen() Then
            If nowU >= mNextTick Then
                Ui_Tick nowMs
                If Ui_IsCapturing() Then
                    If mCaptureKind = 1 Then
                        RetroInput_PollPadsCapture
                        RetroShell_PollPadCapture
                    End If
                Else
                    RetroInput_PollPadsMenu
                    RetroShell_PollMenuPad nowMs
                End If
                RetroShell_ProcessRequests
                SyncPauseState
                If mQuit Then Exit Do
                If Ui_IsOpen() Then
                    RenderMenuFrame
                    mNextTick = mNextTick + frameMs
                    If mNextTick < nowU - 100# Then mNextTick = nowU
                Else
                    RenderCurrentView
                    mNextTick = nowU
                End If
            End If
        Else
            SyncPauseState
            If Not mPaused And Not mFocusPaused Then
                If nowU >= mNextTick Then
                    RetroInput_PollPads
                    RetroShell_StepFrame
                    RenderGameFrame
                    mFpsFrames = mFpsFrames + 1
                    mNextTick = mNextTick + frameMs
                    If mNextTick < nowU - 100# Then mNextTick = nowU
                End If
            Else
                mNextTick = nowU
            End If
        End If
        If mMenuWasOpen And Not Ui_IsOpen() Then
            RetroInput_SuppressPadsUntilRelease
            mMenuWasOpen = False
        End If
        nowU = UnsignedMs(timeGetTime())
        If nowU - mFpsTime >= 250# Then
            If mFpsTime > 0# Then
                mFps = CDbl(mFpsFrames) * 1000# / (nowU - mFpsTime)
            End If
            mFpsFrames = 0
            mFpsTime = nowU
            UpdateHudLines
            If (mPaused Or mFocusPaused) And Not Ui_IsOpen() Then RenderGameFrame
        End If
        If mQuit Then Exit Do
        nowMs = timeGetTime()
        nowU = UnsignedMs(nowMs)
        If (Not Ui_IsOpen()) And (mPaused Or mFocusPaused) Then
            waitMs = Ui_NotifyTimeLeft(nowMs)
            ptrWait = UiPointer_TimeLeft(nowMs)
            If ptrWait > 0 Then
                If waitMs <= 0 Then
                    waitMs = ptrWait
                ElseIf ptrWait < waitMs Then
                    waitMs = ptrWait
                End If
            End If
            If waitMs > 0 Then
                MsgWaitForMultipleObjects 0, 0&, 0, waitMs, QS_ALLINPUT
                If Not mQuit Then
                    If Not Ui_IsOpen() Then RenderCurrentView
                End If
            Else
                MsgWaitForMultipleObjects 0, 0&, 0, WAIT_INFINITE, QS_ALLINPUT
            End If
        ElseIf mNextTick > nowU Then
            waitMs = CLng(mNextTick - nowU)
            If waitMs < 1 Then waitMs = 1
            If waitMs > 50 Then waitMs = 50
            MsgWaitForMultipleObjects 0, 0&, 0, waitMs, QS_ALLINPUT
        End If
    Loop
    timeEndPeriod 1
    mRunning = False
    If mExitRequested Then
        mExitRequested = False
        UnloadShellForm
    End If
    Exit Sub
LoopFail:
    nowMs = Err.Number
    On Error GoTo 0
    timeEndPeriod 1
    mRunning = False
    HideShellForm
End Sub

#If DEBUG_MODE Then
'================================================
' RetroShell_DebugPadSelfTest
'================================================
Public Function RetroShell_DebugPadSelfTest(ByRef msg As String) As Boolean
    Dim oldReady   As Boolean
    Dim oldGamepad As Boolean
    On Error GoTo Fail
    oldReady = zRetroShell_Ready
    oldGamepad = RetroInput_IsGamepadEnabled()
    UiThemeInit
    Ui_Reset
    RetroMenu_Init "Pad Test"
    RetroMenu_AddPage "main", "Main", "Main"
    RetroMenu_AddItem "main", UI_ITEM_ACTION, "a", "A", "", "", -1
    RetroMenu_AddItem "main", UI_ITEM_ACTION, "b", "B", "", "", -1
    RetroMenu_AddPage "two", "Two", "Two"
    RetroMenu_AddItem "two", UI_ITEM_ACTION, "x", "X", "", "", -1
    zRetroShell_Ready = True
    Ui_Open
    RetroInput_ResetDefaults
    RetroShell_SyncMenuPadPrev
    RetroInput_SetGamepadEnabled False
    If RetroInput_CombinedDisplay(0) <> "Up" Then msg = "combined display off": GoTo Done
    If RetroInput_CombinedFullDisplay(0) <> "Up" Then msg = "combined full display off": GoTo Done
    gUiPadState(0) = UI_PAD_UP
    If RetroInput_ActionDown(0) Then msg = "pad action disabled": GoTo Done
    gUiPadState(0) = UI_PAD_DOWN
    RetroShell_PollMenuPad 1000
    If gUiSel(0) <> 0 Then msg = "pad menu disabled": GoTo Done
    gUiPadState(0) = 0
    RetroShell_PollMenuPad 1010
    mCaptureKind = 1
    mCaptureAction = 0
    Ui_BeginKeyCapture "A", RetroInput_CombinedFullDisplay(0)
    RetroShell_SyncCapturePadPrev
    gUiPadButtons(1) = 2
    RetroShell_PollPadCapture
    If Not Ui_IsCapturing() Or gUiPadBind(0) <> UiGamepad_MakeCode(0, UI_PADCTL_UP) Then msg = "pad capture disabled": GoTo Done
    gUiPadButtons(1) = 0
    Ui_EndKeyCapture
    mCaptureKind = 0
    mCaptureAction = -1
    RetroInput_SetGamepadEnabled True
    If RetroInput_CombinedDisplay(0) <> "Up / P0 Up" Then msg = "combined display on": GoTo Done
    If RetroInput_CombinedFullDisplay(0) <> "Up / Pad 0 Up" Then msg = "combined full display on": GoTo Done
    gUiPadState(0) = UI_PAD_UP
    If Not RetroInput_ActionDown(0) Then msg = "pad action enabled": GoTo Done
    gUiPadState(0) = 0
    RetroShell_SyncMenuPadPrev
    gUiPadState(0) = UI_PAD_DOWN
    RetroShell_PollMenuPad 1020
    If gUiSel(0) <> 1 Then msg = "pad menu down": GoTo Done
    gUiPadState(0) = 0
    RetroShell_PollMenuPad 1030
    gUiPadButtons(0) = 32
    RetroShell_PollMenuPad 1040
    If gUiPage <> 1 Then msg = "pad menu tab": GoTo Done
    gUiPadButtons(0) = 0
    RetroShell_PollMenuPad 1050
    RetroInput_ResetDefaults
    mCaptureKind = 1
    mCaptureAction = 0
    Ui_BeginActionCapture "A", RetroInput_CombinedFullDisplay(0)
    RetroShell_SyncCapturePadPrev
    gUiPadButtons(1) = 2
    RetroShell_PollPadCapture
    If gUiPadBind(0) <> UiGamepad_MakeCode(1, UI_PADCTL_BTN_BASE + 2) Then msg = "pad capture": GoTo Done
    If Ui_IsCapturing() Then msg = "pad capture end": GoTo Done
    gUiPadButtons(1) = 0
    RetroShell_PollPadCapture
    Ui_Input UI_ACT_BACK, True, 1060
    If Ui_IsOpen() Then msg = "pad menu back": GoTo Done
    RetroInput_ResetDefaults
    RetroShell_DebugPadSelfTest = True
Done:
    gUiPadState(0) = 0: gUiPadState(1) = 0
    gUiPadButtons(0) = 0: gUiPadButtons(1) = 0
    mCaptureKind = 0: mCaptureAction = -1
    Ui_EndKeyCapture
    Ui_Close
    RetroInput_SetGamepadEnabled oldGamepad
    RetroInput_ClearState
    zRetroShell_Ready = oldReady
    Exit Function
Fail:
    msg = "pad debug: " & Err.Description
    Resume Done
End Function

'================================================
' RetroShell_DebugRotationSelfTest
'================================================
Public Function RetroShell_DebugRotationSelfTest(ByRef msg As String) As Boolean
    Dim legacy As Long
    Dim lnx    As Long
    On Error GoTo Fail
    legacy = NormalizeRotationModes(0)
    If legacy <> (RETRO_ROTMODE_0 Or RETRO_ROTMODE_90 Or RETRO_ROTMODE_180 Or RETRO_ROTMODE_270) Then msg = "legacy rotation mask": Exit Function
    If RotationModeAllowed(RETRO_ROT_AUTO, legacy) Then msg = "legacy rotation has auto": Exit Function
    If Not RotationModeAllowed(RETRO_ROT_90, legacy) Then msg = "legacy rotation 90": Exit Function
    lnx = RETRO_ROTMODE_AUTO Or RETRO_ROTMODE_0 Or RETRO_ROTMODE_90 Or RETRO_ROTMODE_270
    If RotationModeAllowed(RETRO_ROT_180, lnx) Then msg = "auto mask has 180": Exit Function
    If Not RotationModeAllowed(RETRO_ROT_AUTO, lnx) Then msg = "auto mask missing auto": Exit Function
    If NextRotationMode(RETRO_ROT_AUTO, 1, lnx) <> RETRO_ROT_0 Then msg = "rotation auto next": Exit Function
    If NextRotationMode(RETRO_ROT_0, 1, lnx) <> RETRO_ROT_90 Then msg = "rotation 0 next": Exit Function
    If NextRotationMode(RETRO_ROT_90, 1, lnx) <> RETRO_ROT_270 Then msg = "rotation 90 next": Exit Function
    If NextRotationMode(RETRO_ROT_270, 1, lnx) <> RETRO_ROT_AUTO Then msg = "rotation 270 next": Exit Function
    If NextRotationMode(RETRO_ROT_AUTO, -1, lnx) <> RETRO_ROT_270 Then msg = "rotation auto prev": Exit Function
    If NextRotationMode(RETRO_ROT_0, 1, legacy) <> RETRO_ROT_90 Then msg = "legacy rotation next": Exit Function
    If NextRotationMode(RETRO_ROT_270, 1, legacy) <> RETRO_ROT_0 Then msg = "legacy rotation wrap": Exit Function
    If NormalizeRotation(RETRO_ROT_AUTO, legacy) <> RETRO_ROT_0 Then msg = "legacy normalize auto": Exit Function
    If RotationText(RETRO_ROT_AUTO) <> "Auto" Then msg = "rotation text auto": Exit Function
    If RotationText(RETRO_ROT_90) <> "90 deg" Then msg = "rotation text 90": Exit Function
    RetroShell_DebugRotationSelfTest = True
    Exit Function
Fail:
    msg = "rotation debug: " & Err.Description
End Function
#End If
#End If

#If RETROUI_SHELL Then
'================================================
' WindowProc
'================================================
Private Function WindowProc(ByVal pWnd As Long, ByVal pMsg As Long, ByVal pWParam As Long, ByVal pLParam As Long) As Long
    On Error GoTo xe
    If mMem(0) = 0 Then Exit Function
    Select Case pMsg
    Case WM_ACTIVATE
        If (pWParam And &HFFFF&) = 0 Then
            RetroShell_FormDeactivate
        Else
            RetroShell_FormActivate mForm
        End If
        WindowProc = CallWindowProc(mMem(0), pWnd, pMsg, pWParam, pLParam)
    Case WM_KEYDOWN
        RetroShell_KeyDown pWParam And &HFF&, 0
        WindowProc = DefWindowProc(pWnd, pMsg, pWParam, pLParam)
    Case WM_KEYUP
        RetroShell_KeyUp pWParam And &HFF&, 0
        WindowProc = DefWindowProc(pWnd, pMsg, pWParam, pLParam)
    Case WM_SYSKEYDOWN
        If (pLParam And &H20000000) <> 0 Then
            RetroShell_KeyDown pWParam And &HFF&, vbAltMask
        Else
            RetroShell_KeyDown pWParam And &HFF&, 0
        End If
        WindowProc = DefWindowProc(pWnd, pMsg, pWParam, pLParam)
    Case WM_SYSKEYUP
        If (pLParam And &H20000000) <> 0 Then
            RetroShell_KeyUp pWParam And &HFF&, vbAltMask
        Else
            RetroShell_KeyUp pWParam And &HFF&, 0
        End If
        WindowProc = DefWindowProc(pWnd, pMsg, pWParam, pLParam)
    Case WM_DEVICECHANGE
        UiGamepad_InvalidateCache
        WindowProc = CallWindowProc(mMem(0), pWnd, pMsg, pWParam, pLParam)
    Case Else
        WindowProc = CallWindowProc(mMem(0), pWnd, pMsg, pWParam, pLParam)
    End Select
Xi: Exit Function
xe:
    Resume Xi
End Function

'================================================
' WindowProcHook
'================================================
Public Sub WindowProcHook(ByRef pForm As Form, ByVal pTerminate As Boolean)
    Dim Mem As Long
    If pTerminate Then
        If ((mMem(1) = 0) Or (mMem(0) = 0)) Then Exit Sub
        SetWindowLongW mMem(1), (-4), mMem(0)
        mMem(0) = 0: mMem(1) = 0
        Exit Sub
    End If
    Set mForm = pForm
    Mem = AdrsOf(AddressOf WindowProc)
    mMem(1) = pForm.hWnd
    mMem(0) = SetWindowLongW(mMem(1), -4&, Mem)
End Sub

'================================================
' AdrsOf
'================================================
Private Function AdrsOf(ByVal v As Long) As Long
    AdrsOf = v
End Function
#End If
