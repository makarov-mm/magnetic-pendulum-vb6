# Magnetic Pendulum Fractal (Visual Basic 6)

[![GitHub Sponsors](https://img.shields.io/github/sponsors/makarov-mm?style=flat&logo=github)](https://github.com/sponsors/makarov-mm)
[![License](https://img.shields.io/badge/license-MIT-blue)](LICENSE)
[![VB6](https://img.shields.io/badge/dialect-VB6-blue)](https://learn.microsoft.com/en-us/previous-versions/visualstudio/visual-basic-6/visual-basic-6.0-documentation)
![Windows](https://img.shields.io/badge/Windows-0078D6?logo=windows&logoColor=white)
[![LinkedIn](https://img.shields.io/badge/LinkedIn-0A66C2?logo=linkedin&logoColor=white)](https://www.linkedin.com/in/makarov-mm/)
[![Threads](https://img.shields.io/badge/Threads-000000?logo=threads&logoColor=white)](https://www.threads.net/@m.m.makarov)
[![Instagram](https://img.shields.io/badge/Instagram-E4405F?logo=instagram&logoColor=white)](https://www.instagram.com/m.m.makarov/)

A classic chaos experiment, written entirely in VB6 and rendered through raw GDI calls into a PictureBox.

A pendulum bob swings above a set of magnets arranged on a circle. It feels a spring pull toward the center, viscous friction, and an inverse-square attraction to each magnet, softened by the height of the bob above the table. For every pixel on screen the bob is released from rest at that point and the equations of motion are integrated with fixed-step RK4 until it settles onto one of the magnets. The pixel is colored by the capturing magnet, with brightness encoding how long the settling took.

The result is a fractal map of basins of attraction: near the center the basins are smooth, but the boundaries between them are chaotic down to arbitrarily fine scales. Two starting points a fraction of a pixel apart can end up on different magnets.

## Screenshot

![Screenshot](screenshot.png)

## Features

- Fixed-step RK4 integration of the damped driven pendulum
- 32 bpp DIB rendered scanline by scanline via StretchDIBits, so the image builds up live
- Adjustable magnet count (3 to 6), friction, and bob height
- Fast preview mode (half resolution, scaled up by GDI)
- Interactive mode: after rendering, click anywhere on the fractal to drop a bob there and watch its actual trajectory animate on top of the basin map

## Building

Open `MagneticPendulum.vbp` in Visual Basic 6.0 and press F5, or compile to a native EXE (File, Make MagneticPendulum.exe). For full-resolution renders a compiled EXE is strongly recommended: the inner loop runs RK4 for every pixel, and the p-code interpreter in the IDE is painfully slow, exactly as it was in 1998.

## Files

- `frmMain.frm` - UI, parameter controls, interactive trajectory drawing
- `CPendulumField.cls` - physics model and RK4 solver
- `modRender.bas` - GDI declarations and the fractal renderer
