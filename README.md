# Retro3D

A small demoscene style program written in Visual Basic 6 that talks to OpenGL 1.1
directly through `Declare` statements. No wrappers, no ActiveX controls, no DirectX
type libraries: just `opengl32.dll`, `glu32.dll` and `gdi32.dll`.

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
