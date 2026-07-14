VERSION 5.00
Begin VB.Form frmMain 
   BackColor       =   &H00000000&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Retro3D - VB6 + OpenGL 1.1"
   ClientHeight    =   7200
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   9600
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   7200
   ScaleWidth      =   9600
   StartUpPosition =   2  'CenterScreen
End
Attribute VB_Name = "frmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const SCROLL_TEXT As String = _
    "RETRO3D ... A VISUAL BASIC 6 DEMO TALKING TO OPENGL 1.1 THROUGH PLAIN DECLARE STATEMENTS ... " & _
    "IMMEDIATE MODE, GOURAUD SHADING, LINEAR FOG AND A SINE SCROLLER, JUST LIKE 1998 ... " & _
    "KEYS: SPACE TOGGLES WIREFRAME, F TOGGLES FOG, S TOGGLES THE STARFIELD, ESC QUITS ... " & _
    "GREETINGS TO EVERYONE STILL WRITING WIN32 BY HAND ...        "

Private m_Torus As clsTorus
Private m_Stars As clsStarfield
Private m_Scroll As clsScroller

Private m_Running As Boolean
Private m_Wireframe As Boolean
Private m_FogOn As Boolean
Private m_StarsOn As Boolean

Private m_Width As Long
Private m_Height As Long

Private m_Time As Double
Private m_LastTime As Double
Private m_Fps As Double
Private m_FpsAccum As Double
Private m_FpsFrames As Long

Private Sub Form_Load()
    m_Width = ScaleX(ScaleWidth, vbTwips, vbPixels)
    m_Height = ScaleY(ScaleHeight, vbTwips, vbPixels)

    If Not GLCreateContext(Me.hWnd) Then
        MsgBox "Failed to create an OpenGL rendering context.", vbCritical
        Unload Me
        Exit Sub
    End If

    InitScene
    InitGLState

    m_FogOn = True
    m_StarsOn = True
    m_Wireframe = False

    m_LastTime = NowSeconds()
    m_Running = True
End Sub

Private Sub InitScene()
    Set m_Torus = New clsTorus
    m_Torus.Build 2.2, 0.85, 64, 32

    Set m_Stars = New clsStarfield
    m_Stars.Build 320

    Set m_Scroll = New clsScroller
    m_Scroll.PixelSize = 4
    m_Scroll.BaseY = 60
    m_Scroll.SetText SCROLL_TEXT, CSng(m_Width)
End Sub

Private Sub InitGLState()
    Dim lightPos(0 To 3) As Single
    Dim lightDif(0 To 3) As Single
    Dim lightAmb(0 To 3) As Single
    Dim lightSpc(0 To 3) As Single
    Dim fogCol(0 To 3) As Single

    glClearColor 0.02, 0.02, 0.06, 1#
    glShadeModel GL_SMOOTH
    glEnable GL_DEPTH_TEST
    glDepthFunc GL_LEQUAL
    glEnable GL_CULL_FACE
    glCullFace GL_BACK
    glEnable GL_NORMALIZE
    glHint GL_PERSPECTIVE_CORRECTION_HINT, GL_NICEST

    ' A single directional light plus colour material so the per vertex
    ' colours of the torus feed the diffuse term.
    lightPos(0) = 0.4: lightPos(1) = 0.8: lightPos(2) = 1#: lightPos(3) = 0#
    lightDif(0) = 1#: lightDif(1) = 1#: lightDif(2) = 1#: lightDif(3) = 1#
    lightAmb(0) = 0.18: lightAmb(1) = 0.18: lightAmb(2) = 0.24: lightAmb(3) = 1#
    lightSpc(0) = 1#: lightSpc(1) = 1#: lightSpc(2) = 1#: lightSpc(3) = 1#

    glLightfv GL_LIGHT0, GL_POSITION, lightPos(0)
    glLightfv GL_LIGHT0, GL_DIFFUSE, lightDif(0)
    glLightfv GL_LIGHT0, GL_AMBIENT, lightAmb(0)
    glLightfv GL_LIGHT0, GL_SPECULAR, lightSpc(0)
    glEnable GL_LIGHT0
    glEnable GL_LIGHTING

    glEnable GL_COLOR_MATERIAL
    glColorMaterial GL_FRONT_AND_BACK, GL_AMBIENT_AND_DIFFUSE
    glMaterialfv GL_FRONT_AND_BACK, GL_SPECULAR, lightSpc(0)
    glMaterialf GL_FRONT_AND_BACK, GL_SHININESS, 48#

    fogCol(0) = 0.02: fogCol(1) = 0.02: fogCol(2) = 0.06: fogCol(3) = 1#
    glFogi GL_FOG_MODE, GL_LINEAR
    glFogfv GL_FOG_COLOR, fogCol(0)
    glFogf GL_FOG_START, 6#
    glFogf GL_FOG_END, 22#
    glEnable GL_FOG

    Resize3D
End Sub

Private Sub Resize3D()
    glViewport 0, 0, m_Width, m_Height
    glMatrixMode GL_PROJECTION
    glLoadIdentity
    gluPerspective 55#, CDbl(m_Width) / CDbl(m_Height), 0.1, 200#
    glMatrixMode GL_MODELVIEW
    glLoadIdentity
End Sub

' Called from modMain once the form is visible.
Public Sub RunLoop()
    Dim t As Double
    Dim dt As Single

    Do While m_Running
        t = NowSeconds()
        dt = CSng(t - m_LastTime)
        m_LastTime = t

        ' Guard against a stall, for instance while the window is dragged.
        If dt > 0.1 Then dt = 0.1
        m_Time = m_Time + dt

        UpdateFps dt
        UpdateScene dt
        RenderScene

        SwapBuffers g_hDC
        DoEvents
    Loop

    GLDestroyContext Me.hWnd
    Unload Me
End Sub

Private Sub UpdateFps(ByVal dt As Single)
    m_FpsAccum = m_FpsAccum + dt
    m_FpsFrames = m_FpsFrames + 1

    If m_FpsAccum >= 0.5 Then
        m_Fps = m_FpsFrames / m_FpsAccum
        m_FpsAccum = 0
        m_FpsFrames = 0
        Me.Caption = "Retro3D - VB6 + OpenGL 1.1 - " & Format$(m_Fps, "0.0") & " fps - " & _
                     m_Torus.QuadCount & " quads"
    End If
End Sub

Private Sub UpdateScene(ByVal dt As Single)
    If m_StarsOn Then m_Stars.Update dt
    m_Scroll.Update dt, CSng(m_Width)
End Sub

Private Sub RenderScene()
    Dim hue As Single
    Dim camZ As Single

    hue = CSng(m_Time * 0.08 - Int(m_Time * 0.08))

    glClear GL_COLOR_BUFFER_BIT Or GL_DEPTH_BUFFER_BIT

    ' The overlay and starfield restore fog when they finish, so the user
    ' toggle is re-applied at the top of every frame.
    If m_FogOn Then
        glEnable GL_FOG
    Else
        glDisable GL_FOG
    End If

    glMatrixMode GL_MODELVIEW
    glLoadIdentity

    ' The camera breathes slightly back and forth.
    camZ = -9# + CSng(Sin(m_Time * 0.45)) * 1.6

    If m_StarsOn Then
        glPushMatrix
        m_Stars.Draw
        glPopMatrix
    End If

    glTranslatef 0#, 0#, camZ

    If m_Wireframe Then
        glPolygonMode GL_FRONT_AND_BACK, GL_LINE
        glDisable GL_CULL_FACE
    Else
        glPolygonMode GL_FRONT_AND_BACK, GL_FILL
        glEnable GL_CULL_FACE
    End If

    glRotatef CSng(m_Time * 23#), 1#, 0#, 0#
    glRotatef CSng(m_Time * 37#), 0#, 1#, 0#
    glRotatef CSng(m_Time * 11#), 0#, 0#, 1#

    m_Torus.Draw hue

    glPolygonMode GL_FRONT_AND_BACK, GL_FILL
    glEnable GL_CULL_FACE

    DrawOverlay hue
End Sub

' Switches to a pixel sized orthographic projection for the scroller.
Private Sub DrawOverlay(ByVal hue As Single)
    glMatrixMode GL_PROJECTION
    glPushMatrix
    glLoadIdentity
    glOrtho 0#, CDbl(m_Width), 0#, CDbl(m_Height), -1#, 1#

    glMatrixMode GL_MODELVIEW
    glPushMatrix
    glLoadIdentity

    m_Scroll.Draw CSng(m_Width), hue

    glPopMatrix
    glMatrixMode GL_PROJECTION
    glPopMatrix
    glMatrixMode GL_MODELVIEW
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    Select Case KeyCode
        Case vbKeyEscape
            m_Running = False

        Case vbKeySpace
            m_Wireframe = Not m_Wireframe

        Case vbKeyF
            m_FogOn = Not m_FogOn
            If m_FogOn Then
                glEnable GL_FOG
            Else
                glDisable GL_FOG
            End If

        Case vbKeyS
            m_StarsOn = Not m_StarsOn
    End Select
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    If m_Running Then
        ' Let the render loop shut everything down in order.
        m_Running = False
        Cancel = 1
    End If
End Sub
