# Retro3D

[![license MIT](https://img.shields.io/badge/license-MIT-blue)](LICENSE)
[![Visual Basic 6](https://img.shields.io/badge/Visual%20Basic-6-512BD4)](https://learn.microsoft.com/en-us/previous-versions/visualstudio/visual-basic-6/visual-basic-6.0-documentation)
![OpenGL 1.1](https://img.shields.io/badge/OpenGL-1.1-5586A4?logo=opengl&logoColor=white)
![Windows](https://img.shields.io/badge/Windows-0078D6)

[![GitHub Sponsors](https://img.shields.io/github/sponsors/makarov-mm?style=flat&logo=github)](https://github.com/sponsors/makarov-mm)
[![LinkedIn](https://img.shields.io/badge/LinkedIn-0A66C2?logo=linkedin&logoColor=white)](https://www.linkedin.com/in/makarov-mm/)
[![Threads](https://img.shields.io/badge/Threads-000000?logo=threads&logoColor=white)](https://www.threads.net/@m.m.makarov)
[![Instagram](https://img.shields.io/badge/Instagram-E4405F?logo=instagram&logoColor=white)](https://www.instagram.com/m.m.makarov/)

A small demoscene style program written in Visual Basic 6 that talks to OpenGL 1.1
directly through `Declare` statements. No wrappers, no ActiveX controls, no DirectX
type libraries: just `opengl32.dll`, `glu32.dll` and `gdi32.dll`.

## Screenshot

![Screenshot](screenshot.png)

## What it draws

* A Gouraud shaded torus with per vertex normals and a cycling HSV palette,
  submitted in immediate mode as a quad grid.
* A starfield of blended points travelling towards the camera.
* Linear fog that fades geometry into the background colour.
* A sine wave scroller built from a hand written 5x7 bitmap font, rendered as
  screen space quads under an orthographic projection.

## Controls

| Key | Action |
| --- | --- |
| `Space` | Toggle wireframe |
| `F` | Toggle fog |
| `S` | Toggle the starfield |
| `Esc` | Quit |

## Structure

| File | Purpose |
| --- | --- |
| `modGL.bas` | OpenGL 1.1 constants and `Declare` statements |
| `modWGL.bas` | Pixel format, rendering context, timing helpers |
| `modMath.bas` | `Vec3`, vector helpers, HSV to RGB |
| `modMain.bas` | Entry point |
| `frmMain.frm` | Window, GL state, render loop |
| `clsFont.cls` | 5x7 bitmap font |
| `clsTorus.cls` | Torus mesh generation and drawing |
| `clsStarfield.cls` | Starfield simulation and drawing |
| `clsScroller.cls` | Sine scroller |

## Notes on the implementation

* The rendering context is created on the form's own `hDC`, which means the form
  must not repaint itself. `AutoRedraw` is left off and the form never draws
  anything through the VB graphics methods.
* The render loop lives in `frmMain.RunLoop` and is driven from `Sub Main` after
  the form is shown. `DoEvents` keeps the message queue alive so keyboard input
  and window messages still arrive.
* Timing uses `QueryPerformanceCounter` rather than `Timer`, which only has a
  resolution of about 55 milliseconds on the platforms VB6 targeted.
* VB6 class modules cannot expose `Public Const`, so the glyph metrics in
  `clsFont` are published as read only properties instead.
* Arrays passed to `glLightfv` and friends are passed by reference through their
  first element, which is the standard VB6 idiom for a C pointer to an array.

## Building

Open `Retro3D.vbp` in Visual Basic 6, confirm that the startup object is
`Sub Main`, and press F5. For a compiled build, enable the native code compiler
under Project Properties, Compile, and switch off the array bounds and integer
overflow checks under Advanced Optimizations. Immediate mode makes a very large
number of small function calls per frame, so those checks are measurable here.

## License

MIT License

Copyright (c) 2026 Mykhailo Makarov

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
SOFTWARE.

## Support

If you found this project interesting or useful, you can [support my work on GitHub Sponsors](https://github.com/sponsors/makarov-mm).
