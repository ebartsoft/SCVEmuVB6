# SCVEmuVB6

**Pure VB6** emulator for the **Epoch Super Cassette Vision** and its French **Yeno** release.

SCVEmuVB6 emulates the Super Cassette Vision hardware in Visual Basic 6 and wraps it in a modern in-game shell. It includes a VB6 port of the uPD7801G main CPU, the TV-1 video display processor and the low-level uPD1771C sound CPU, with remappable controls, save states, screenshots, fullscreen and gamepad support.

> **BIOS and game ROMs are not included.** Game images and console BIOS files are copyrighted material and must be supplied by the user from legally obtained dumps.

## Screenshots

| Test Display | RetroUI Menu |
|---|---|
| ![Test Display](screen1.png) | ![RetroUI Menu](screen2.png) |

| Fung Fu Road | Wheelie Racer |
|---|---|
| ![Fung Fu Road](screen3.png) | ![Wheelie Racer](screen4.png) |

## Features

- **Accurate SCV hardware emulation**
  - Yeno PAL 50 Hz and Epoch NTSC 60 Hz machine modes (Yeno is the default).
  - uPD7801G CPU core with interrupts, timers, ports and serial shifter.
  - TV-1 renderer with text, semi-graphic and block modes, 16-colour palette, 128 sprites, two-colour sprite pair selectors, shadow attributes, clipping and wrap.
  - Low-level uPD1771C sound CPU executing the original 1 KB sound ROM, with timers, interrupts, noise LFSRs, DAC output and `waveOut` playback.
  - Cartridge layouts for 8K, 16K, 32K, 40K (32K + 8K), 64K and 128K ROMs, plus battery/volatile extra RAM boards.

- **RetroUI in-game shell**
  - Seven-page menu: Main, State, Video, Audio, Input, System and UI.
  - Remappable keyboard and gamepad bindings for Player 1, Player 2 and the console keypad.
  - Five save slots, quick save/load, and auto-resume state on exit.
  - BMP screenshots, fullscreen, always-on-top, bilinear filtering and configurable background color.
  - Optional info overlay (FPS/status), on-screen notifications, mouse pointer auto-hide and window placement memory.
  - Copy Media Hash action: MD5 of the loaded, unzipped cartridge payload.

- **Gamepad support**
  - Two `winmm` gamepads, with cached slot detection, combined mask/button polling and re-probing on device change.
  - Standard Xbox button names: `A`, `B`, `X`, `Y`, `L`, `R`, `Select`, `Start`.

- **Diagnostics**
  - Included headless executable for scripted input, frame dumps, WAV export, save-state checks and hardware self-tests.

## Requirements

- Windows with the Visual Basic 6 runtime (`msvbvm60.dll`) to run the included executable.
- Microsoft Visual Basic 6.0 (SP6) to build from source.
- A supported SCV BIOS placed in `bios\upd7801g.s01` beside the executable (supported dump MD5: `635a978fd40db9a18ee44eff449fc126`).
- Your own legally obtained cartridge images. ZIP archives, raw ROMs and BIOS files are not distributed with this project.

Settings are stored in `SCVEmuVB6.ini` beside the executable. Save states and auto-resume data go to `saves\`; screenshots go to `screenshots\`.

## Running

```text
SCVEmuVB6.exe
SCVEmuVB6.exe "roms\game.zip"
SCVEmuVB6.exe /machine:epoch "roms\game.zip"
SCVEmuVB6.exe /noaudio /mute "roms\game.zip"
```

Command-line options:

- First non-option argument: cartridge image to load (`.bin`, `.rom`, or `.zip`).
- `/machine:yeno` or `/machine:epoch`: select PAL 50 Hz or NTSC 60 Hz.
- `/noaudio`: disable audio output.
- `/mute`: start muted.

The first launch opens a 576x432 (4:3) window. Closing the window saves an auto-resume state for the current cartridge. Use **Open Media** (default `F10`) or press **Esc** to open the in-game menu.

## Controls

### Keyboard

| Input | Player 1 | Player 2 |
|---|---|---|
| Joystick | Arrow keys | Unbound by default |
| Left fire | `X` | Unbound by default |
| Right fire | `C` | Unbound by default |
| Start (both fire + EN) | `Enter` | Unbound by default |
| Console keypad | Top-row `0`-`9`, `Backspace` = CL, `Enter` = EN | - |

Every action can be rebound on the **Input** page. Player 2 actions are registered but unbound by default.

### Gamepad

Gamepad support is **off by default**. Enable it from **System -> Gamepad**. Player 1 uses pad 0; Player 2 uses pad 1. Gamepads are read through `winmm` and use the standard Xbox 360 layout:

| Control | Pad 0 (Player 1) | Pad 1 (Player 2) |
|---|---|---|
| Directions | D-pad / left stick | D-pad / left stick |
| Left fire | `A`, `X` or `L` | `A`, `X` or `L` |
| Right fire | `B`, `Y` or `R` | `B`, `Y` or `R` |
| Start | `Start` | - |
| Keypad CL | `Select` | - |

`L` and `R` are also individually bindable. While the RetroUI menu is open and Gamepad is enabled, pad 0 navigates it: D-pad or left stick moves, `A` confirms, `B` goes back/closes, and `L`/`R` switch tabs.

### Hotkeys

| Key | Action |
|---|---|
| `Esc` | Open/close the in-game menu |
| `F1` | Toggle info overlay |
| `F2` | Pause / resume |
| `F3` | Single frame while paused |
| `F4` | Reset machine |
| `F5` / `F6` | Quick save / load slot 1 |
| `F7` | Mute / unmute |
| `F8` / `F9` | Volume up / down |
| `F10` | Open Media |
| `F11` | Toggle fullscreen |
| `F12` | Save BMP screenshot |
| `Alt+Enter` | Fullscreen fallback (fixed) |

F1-F12 hotkeys are remappable on the **UI** page. Gameplay hotkeys pause the emulator while the menu is open and the Open Media dialog is active.

In-game menu keys: `Up`/`Down` move, `Left`/`Right` change values or tabs, `Enter`/`Space` activate, `Tab`/`Shift+Tab` change page, `PgUp`/`PgDn`/`Home`/`End` scroll, `Esc` goes back or closes.

## Supported Cartridge Formats

- Raw `.bin` and `.rom` images.
- `.zip` archives (user-supplied); the loader selects the entry matching the archive name or the first valid cartridge entry.
- Split `.0` with `.1`-`.3` parts beside it, or stored inside a `.zip` archive.
- Native EmuSCV `.cart` files are not supported.
- Extra RAM boards are selected by cartridge CRC32 for the titles that require them.

## Building from Source

Requirements: Microsoft Visual Basic 6.0 with Service Pack 6.

1. Open `SCVEmuVB6.vbp` in the Visual Basic 6 IDE.
2. Choose **File -> Make SCVEmuVB6.exe** and save the executable.
3. Place a supported BIOS at `bios\upd7801g.s01` beside the executable.
4. Supply your own cartridge images and launch the emulator.

To build the headless diagnostic executable, open `SCVEmuVB6_headless.vbp` and choose **File -> Make SCVEmuVB6_headless.exe**.

The projects contain all required modules and form resources. No additional components or references need to be added.

## Project Layout

| File(s) | Purpose |
|---|---|
| `modCpuCore.bas`, `modCpuOps.bas`, `modCpuTables.bas` | NEC uPD7801G CPU core, opcode tables, interrupts, timer, ports and serial |
| `modMemory.bas` | Memory bus, I/O ports, cartridge banking, BIOS/ROM loading and frame timing |
| `modVideo.bas`, `modVideoOut.bas` | TV-1 background/sprite renderer and emulator-owned 32-bit frame DIB |
| `modSoundCpu.bas`, `modSound.bas`, `modAudioOut.bas` | uPD1771C sound CPU, mixer/resampler and `waveOut` playback |
| `modState.bas` | Versioned binary save states |
| `modInput.bas`, `modEmuAdapter.bas` | Input mapping and RetroUI emulator adapter |
| `modRetroUI.bas`, `modUiIcons.bas`, `modUiFontHex.bas` | RetroUI VB6 shell, menu, input bindings, video presentation and generated assets |
| `CZipFile.cls` | Pure VB6 ZIP reader |
| `frmMain.frm`, `modMain.bas` | Shell form and entry point |
| `modTestMain.bas`, `modUiHost.bas` | Headless diagnostic driver (not linked into the release build) |

## Credits

- **EBArtSoft@** - project author and VB6 implementation.
- **OpenCode + DeepSeek V4.1 Flash 1214** - AI development assistant for implementation, refactoring, testing and documentation.
- **Takeda Toshiya** - eSCV emulator, uPD7801 core and TV-1 models (GPL).
- **Maxime Marconato (MaaaX / EPOCH84)** - Libretro-EmuSCV, PAL/Yeno support and reference validation (GPL-3.0-or-later).
- **David Hunter** - MiSTer Super Cassette Vision `upd1771c.sv` / `scv.sv` RTL, ported to the VB6 uPD1771C sound core (GPL).
- **MAME / MiSTer Super Cassette Vision** documentation - hardware and cartridge wiring reference.
- **RetroUI VB6** - MIT-licensed UI shell by EBArtSoft@.

Super Cassette Vision, Yeno and all game titles are trademarks of their respective owners. This is an independent preservation/development project and is not affiliated with or endorsed by Epoch or Yeno.

## License

SCVEmuVB6 is distributed under the **GNU General Public License version 3 or later** (`GPL-3.0-or-later`). See [NOTICE.md](NOTICE.md) for attribution and reference details.

BIOS files and game ROMs are not part of this project and remain the property of their respective copyright owners.

<br/>

> [!IMPORTANT]
> Distributed VB6 executables may appear as viruses; simply let your antivirus software remove them and compile the project you need from Visual Studio. Never trust a .EXE from unknown source.
<br/>

> [!CAUTION]
> This project has not been tested over a sufficient period of time or number of game sessions to guarantee an authentic experience; nor was it designed for that purpose. It was created primarily for fun and quick, casual play. If, however, you notice an error, please report it.
<br/>

> [!NOTE]
> This is a fan/educational project, not an official release, and is not affiliated with or endorsed by rights holders. Enjoy.