# NOTICE

SCVEmuVB6 is a VB6 port and adaptation of the EPOCH / YENO Super Cassette Vision
emulation core from:

- **eSCV** - Copyright (C) 2006 Takeda Toshiya. GNU General Public License v2 or later.
- **Libretro-EmuSCV** - Copyright (C) 2019-2026 Maxime MARCONATO (MaaaX / EPOCH84),
  based on eSCV by Takeda Toshiya. GNU General Public License v3 or later.
- **MiSTer SuperCassetteVision** (`upd1771c.sv`, `scv.sv`) - Copyright (c) 2024
  David Hunter. GNU General Public License. The low-level uPD1771C sound CPU,
  timer/interrupt/DAC logic and SCV board wiring in `modSoundCpu.bas` are a
  functional VB6 port of this RTL.

Files in this project that are derived from the eSCV / Libretro-EmuSCV work include,
but are not limited to: `modCpuCore.bas`, `modCpuOps.bas`, `modCpuTables.bas`,
`modMemory.bas`, `modVideo.bas`. The combined work is distributed under the
**GNU General Public License version 3 or (at your option) any later version**; the full
licence text is in `COPYING.txt`.

Reference material consulted for hardware and cartridge details (not copied as code):

- MAME `src/mame/epoch/scv.cpp`, `src/devices/bus/scv/rom.h`, `src/devices/bus/scv/rom.cpp`
  (BSD-3-Clause), used for cross-checking cartridge bank wiring and hardware notes.
- MAME `src/devices/cpu/upd177x/upd177x.cpp`, `upd177xd.cpp` (BSD-3-Clause), consulted
  for uPD1771C instruction mnemonics and disassembly cross-checks.
- MiSTer SuperCassetteVision core documentation `doc/epochtv1.txt` and the uPD7800/7801
  RTL, used for TV-1 background and interrupt/port timing cross-checks.
- Super Cassette Vision technical specifications from public documentation and
  Wikipedia.

`CZipFile.cls` was reused from the workspace's NESEmuVB6 project.

Development-only reference builds (eSCV/Libretro-EmuSCV compiled with the workspace GCC
toolchain) were kept in the system temporary folder and are not part of this project or
its distributable output.

Super Cassette Vision, Yeno and all game titles are trademarks of their respective
owners. No BIOS or cartridge ROM data is distributed with this source tree.
