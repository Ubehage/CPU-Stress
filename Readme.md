# CPU-Stress Tool (1.5.4)

A small and portable CPU stress tool with full user-control over each logical processor.

## Screenshot
![A little overworked](./screenshot.png)

## Features
- Per-core CPU stress control (one process per logical core)
- Visual overview of all logical processors
- Click individual cores to start/stop stress
- One-click “Engage all cores”
- One-click global stop
- Optional live CPU load monitoring
- UI remains responsive even at 100% CPU load
- Automatic cleanup: all stress processes terminate when the main window closes
- Your own stress code: write a small assembly script in the built-in editor and run it instead of the
  built-in stress code
  
## Scripts
The "Script..." button opens an editor for your own stress code: a short piece of x86 assembly that every
stressed processor runs in a loop. Scripts are plain text files (`.ucs`).

Two rules keep a script from doing anything but load the CPU:
- **Registers and numbers only.** No memory access (`[...]`), no stack.
- **Straight on only.** No jumps, calls or interrupts. CPU-Stress adds the loop itself.

```
; Comments start with a semicolon.
ms 150                       ; how long one run lasts before CPU-Stress looks for a Stop (1 to 2000)

init:                        ; runs once: build your start values here
  mov eax, 0x3FC00000        ; 1.5 as a 32-bit float
  movd xmm0, eax
  pshufd xmm0, xmm0, 0
  movaps xmm1, xmm0

loop:                        ; runs again and again
  mulps xmm2, xmm0
  addps xmm3, xmm1
```

- Registers: `eax` `ecx` `edx` `ebx` `esi` `edi`, `xmm0`-`xmm7`, `ymm0`-`ymm7`, `st0`-`st7`
  (`cl` as a shift count). Numbers are decimal or hexadecimal with `0x`.
- Instructions: the register forms of the integer, bit-manipulation, x87, SSE to SSE4.2, AES, AVX, AVX2
  and FMA instructions. The editor tells you when it does not know an instruction or refuses one
  (for example `div`, which would stop the program on a division by zero), and when your CPU lacks
  what the script needs.
- "Check" looks for errors, "Use this script" runs it on all processors, "Use built-in" goes back to
  the built-in stress code. A high `ms` value makes Stop slower, because a processor cannot stop in the
  middle of a run.
- A script that ends up with zeros, infinities or NaN in its registers makes the CPU work less: give
  each register a sensible start value in the `init` section.
- **A different script per processor:** right-click a processor's bar and choose "Built-in", one of the
  loaded scripts or "Open script...". Bars that run a script get a small blue "S". Up to 16 scripts can
  be loaded at the same time. "Use this script" and "Use built-in" in the editor switch all processors
  at once.
  
## Safety notice
- This software intentionally generates sustained high CPU load.
- Prolonged use can cause thermal throttling, instability, or hardware damage.
- Use at your own risk.
- Recommended environments:
    - Test machines
    - Virtual machines
    - Systems with active thermal monitoring

## Recent changes:  
(1.5.4):  
- Fixed: on computers with more than 32 logical processors and several NUMA nodes, the bars of some processors showed no load.
  
(1.5.3):  
- Fixed: processors 33 and up were never used on computers with more than 32 logical processors.
- Fixed: a stress process could run on another processor than its own.
- Fixed: four common-controls constants had wrong values.
- A processor that can't be used gets a magenta edge for 2 seconds and a message in the status bar.
  
(1.5.2):  
- In the load graphs the newest reading has a fixed width of three columns; in wide bars it was much
  wider before.
- The text of a disabled "Engage All Cores" or "Stop all stressers" button is now light red or light
  green instead of teal.
  
(1.5.1):  
- The right-click menu of the processors now has the program's own dark look.
  
(1.5.0):  
- New: scripts. A built-in editor and assembler for your own stress code ("Script..." button), with
  open and save as `.ucs` files. See "Scripts" above.
- New: right-click a processor's bar to choose which script (or the built-in stress code) that
  processor runs.
  
(1.4.1):  
- New central mouse handling for the buttons, check boxes and the CPU view: a double-click now counts
  as two clicks (the second one was lost), and a control no longer stays highlighted when another
  window opens over it.
  
(1.4.0):  
- With Active Monitoring on, each logical processor shows a load history graph: one reading per pixel
  column, as many as fit in the bar, oldest on the left. The newest reading stands apart on the right in
  a brighter shade, with the percentage (outlined for readability) on top.
  
(1.3.1):  
- The CPU view now draws with the Windows GDI on an off-screen bitmap instead of VB's drawing methods
  (resizing is about 25% faster; the view looks the same).
  
(1.3.0):  
- Replaces the experimental 1.2.0; this version continues from 1.1.6.
- New stress loop for CPUs with AVX: only independent multiply/add operations on all four FP pipes.
  On a Ryzen 9 3950X it draws about 116 W against about 107 W for the previous loop, and reaches both
  current limits (TDC and EDC).
- Rewrote the SSE and x87 stress loops (the x87 loop no longer causes FPU stack faults).
- Detects FMA3 (shown as "FMA/YMM") and checks OSXSAVE before using XGETBV (could crash on some systems).
- Stress processes now react to stop/exit within about 0.3 s instead of 1.5-2 s.
- The CPU view groups the logical processors by physical core and CPU.
- Fixed: the last core's process slot was never cleared.
- Fixed: idle stress processes kept running if the main window was killed.
- Fixed: the update-interval box could crash the program (empty or very long values).
- Fixed: commands to stress processes could get lost when sent at the wrong moment.
  
(1.1.6):  
- Fixed a few bugs with hibernation awareness.
    
(1.1.5):  
- Added Hibernation awareness to all processes.

(1.1.4):  
- Small rewrite of startup-logic.

(1.1.3):  
- Added another stress-loop for YMM-registers.
  
(1.1.2):  
- Fixed a few small typos in CPUView.
- Fixed: CPUView could crash the program and IDE if you loaded more than one instance of the control.
- Fixed a small logical error when closing the main window.
  
(1.1.1):  
- Removed some accidental debugging code.
- Increased workload for stress-module.
  
(1.1):  
- Rewrote the stress-algorithm in assembly to generate much more heat on modern cpu's.
- Added detection of CPU-technologies, and wrote different stress-algorithms for older and newer cpu's.

## License
- MIT License. All code is free to use and modify.  

[![Ask DeepWiki](https://deepwiki.com/badge.svg)](https://deepwiki.com/Ubehage/CPU-Stress)