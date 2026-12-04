# CPU-Stress Tool (1.4.1)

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
  
## Safety notice
- This software intentionally generates sustained high CPU load.
- Prolonged use can cause thermal throttling, instability, or hardware damage.
- Use at your own risk.
- Recommended environments:
    - Test machines
    - Virtual machines
    - Systems with active thermal monitoring

## Recent changes:  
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