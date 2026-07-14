Attribute VB_Name = "modWGL"
Option Explicit

' Pixel format and rendering context management.

Public Type PIXELFORMATDESCRIPTOR
    nSize As Integer
    nVersion As Integer
    dwFlags As Long
    iPixelType As Byte
    cColorBits As Byte
    cRedBits As Byte
    cRedShift As Byte
    cGreenBits As Byte
    cGreenShift As Byte
    cBlueBits As Byte
    cBlueShift As Byte
    cAlphaBits As Byte
    cAlphaShift As Byte
    cAccumBits As Byte
    cAccumRedBits As Byte
    cAccumGreenBits As Byte
    cAccumBlueBits As Byte
    cAccumAlphaBits As Byte
    cDepthBits As Byte
    cStencilBits As Byte
    cAuxBuffers As Byte
    iLayerType As Byte
    bReserved As Byte
    dwLayerMask As Long
    dwVisibleMask As Long
    dwDamageMask As Long
End Type

Public Const PFD_DRAW_TO_WINDOW As Long = &H4
Public Const PFD_SUPPORT_OPENGL As Long = &H20
Public Const PFD_DOUBLEBUFFER As Long = &H1
Public Const PFD_TYPE_RGBA As Byte = 0
Public Const PFD_MAIN_PLANE As Byte = 0

Public Declare Function GetDC Lib "user32" (ByVal hWnd As Long) As Long
Public Declare Function ReleaseDC Lib "user32" (ByVal hWnd As Long, ByVal hDC As Long) As Long

Public Declare Function ChoosePixelFormat Lib "gdi32" (ByVal hDC As Long, ByRef pfd As PIXELFORMATDESCRIPTOR) As Long
Public Declare Function SetPixelFormat Lib "gdi32" (ByVal hDC As Long, ByVal iFormat As Long, ByRef pfd As PIXELFORMATDESCRIPTOR) As Long
Public Declare Function SwapBuffers Lib "gdi32" (ByVal hDC As Long) As Long

Public Declare Function wglCreateContext Lib "opengl32.dll" (ByVal hDC As Long) As Long
Public Declare Function wglMakeCurrent Lib "opengl32.dll" (ByVal hDC As Long, ByVal hRC As Long) As Long
Public Declare Function wglDeleteContext Lib "opengl32.dll" (ByVal hRC As Long) As Long

Public Declare Function QueryPerformanceCounter Lib "kernel32" (ByRef lpCount As Currency) As Long
Public Declare Function QueryPerformanceFrequency Lib "kernel32" (ByRef lpFreq As Currency) As Long
Public Declare Function GetAsyncKeyState Lib "user32" (ByVal vKey As Long) As Integer

Public Declare Function lstrlenA Lib "kernel32" (ByVal lpString As Long) As Long
Public Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByRef dst As Any, ByRef src As Any, ByVal length As Long)

Public g_hDC As Long
Public g_hRC As Long

' Creates a double buffered RGBA context with a 24 bit depth buffer
' on the device context of the given window handle.
Public Function GLCreateContext(ByVal hWnd As Long) As Boolean
    Dim pfd As PIXELFORMATDESCRIPTOR
    Dim iFormat As Long

    g_hDC = GetDC(hWnd)
    If g_hDC = 0 Then Exit Function

    pfd.nSize = Len(pfd)
    pfd.nVersion = 1
    pfd.dwFlags = PFD_DRAW_TO_WINDOW Or PFD_SUPPORT_OPENGL Or PFD_DOUBLEBUFFER
    pfd.iPixelType = PFD_TYPE_RGBA
    pfd.cColorBits = 32
    pfd.cDepthBits = 24
    pfd.iLayerType = PFD_MAIN_PLANE

    iFormat = ChoosePixelFormat(g_hDC, pfd)
    If iFormat = 0 Then Exit Function
    If SetPixelFormat(g_hDC, iFormat, pfd) = 0 Then Exit Function

    g_hRC = wglCreateContext(g_hDC)
    If g_hRC = 0 Then Exit Function

    If wglMakeCurrent(g_hDC, g_hRC) = 0 Then Exit Function

    GLCreateContext = True
End Function

Public Sub GLDestroyContext(ByVal hWnd As Long)
    wglMakeCurrent 0, 0
    If g_hRC <> 0 Then
        wglDeleteContext g_hRC
        g_hRC = 0
    End If
    If g_hDC <> 0 Then
        ReleaseDC hWnd, g_hDC
        g_hDC = 0
    End If
End Sub

' Converts the ANSI pointer returned by glGetString into a VB string.
Public Function GLString(ByVal name As Long) As String
    Dim p As Long
    Dim n As Long
    Dim buf() As Byte

    p = glGetString(name)
    If p = 0 Then Exit Function

    n = lstrlenA(p)
    If n = 0 Then Exit Function

    ReDim buf(0 To n - 1)
    CopyMemory buf(0), ByVal p, n
    GLString = StrConv(buf, vbUnicode)
End Function

' High resolution seconds since process start.
Public Function NowSeconds() As Double
    Static freq As Currency
    Static haveFreq As Boolean
    Dim c As Currency

    If Not haveFreq Then
        QueryPerformanceFrequency freq
        haveFreq = True
    End If

    If freq = 0 Then
        NowSeconds = Timer
    Else
        QueryPerformanceCounter c
        NowSeconds = CDbl(c) / CDbl(freq)
    End If
End Function
