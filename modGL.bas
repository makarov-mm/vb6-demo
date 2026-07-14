Attribute VB_Name = "modGL"
Option Explicit

' OpenGL 1.1 constants used by this demo.

Public Const GL_FALSE As Long = 0
Public Const GL_TRUE As Long = 1

Public Const GL_POINTS As Long = &H0
Public Const GL_LINES As Long = &H1
Public Const GL_TRIANGLES As Long = &H4
Public Const GL_QUADS As Long = &H7

Public Const GL_DEPTH_BUFFER_BIT As Long = &H100
Public Const GL_COLOR_BUFFER_BIT As Long = &H4000

Public Const GL_DEPTH_TEST As Long = &HB71
Public Const GL_CULL_FACE As Long = &HB44
Public Const GL_LIGHTING As Long = &HB50
Public Const GL_LIGHT0 As Long = &H4000
Public Const GL_LIGHT1 As Long = &H4001
Public Const GL_NORMALIZE As Long = &HBA1
Public Const GL_BLEND As Long = &HBE2
Public Const GL_FOG As Long = &HB60
Public Const GL_COLOR_MATERIAL As Long = &HB57
Public Const GL_POINT_SMOOTH As Long = &HB10
Public Const GL_LINE_SMOOTH As Long = &HB20

Public Const GL_LESS As Long = &H201
Public Const GL_LEQUAL As Long = &H203

Public Const GL_SRC_ALPHA As Long = &H302
Public Const GL_ONE As Long = &H1
Public Const GL_ONE_MINUS_SRC_ALPHA As Long = &H303

Public Const GL_SMOOTH As Long = &H1D01
Public Const GL_FLAT As Long = &H1D00

Public Const GL_MODELVIEW As Long = &H1700
Public Const GL_PROJECTION As Long = &H1701

Public Const GL_AMBIENT As Long = &H1200
Public Const GL_DIFFUSE As Long = &H1201
Public Const GL_SPECULAR As Long = &H1202
Public Const GL_POSITION As Long = &H1203
Public Const GL_SHININESS As Long = &H1601
Public Const GL_EMISSION As Long = &H1600
Public Const GL_AMBIENT_AND_DIFFUSE As Long = &H1602

Public Const GL_FRONT As Long = &H404
Public Const GL_BACK As Long = &H405
Public Const GL_FRONT_AND_BACK As Long = &H408
Public Const GL_LINE As Long = &H1B01
Public Const GL_FILL As Long = &H1B02

Public Const GL_FOG_MODE As Long = &HB65
Public Const GL_FOG_DENSITY As Long = &HB62
Public Const GL_FOG_START As Long = &HB63
Public Const GL_FOG_END As Long = &HB64
Public Const GL_FOG_COLOR As Long = &HB66
Public Const GL_LINEAR As Long = &H2601
Public Const GL_EXP2 As Long = &H801

Public Const GL_PERSPECTIVE_CORRECTION_HINT As Long = &HC50
Public Const GL_POINT_SMOOTH_HINT As Long = &HC51
Public Const GL_NICEST As Long = &H1102

Public Const GL_VENDOR As Long = &H1F00
Public Const GL_RENDERER As Long = &H1F01
Public Const GL_VERSION As Long = &H1F02

' Core OpenGL entry points.

Public Declare Sub glClearColor Lib "opengl32.dll" (ByVal r As Single, ByVal g As Single, ByVal b As Single, ByVal a As Single)
Public Declare Sub glClear Lib "opengl32.dll" (ByVal mask As Long)
Public Declare Sub glEnable Lib "opengl32.dll" (ByVal cap As Long)
Public Declare Sub glDisable Lib "opengl32.dll" (ByVal cap As Long)
Public Declare Sub glDepthFunc Lib "opengl32.dll" (ByVal func As Long)
Public Declare Sub glBlendFunc Lib "opengl32.dll" (ByVal sfactor As Long, ByVal dfactor As Long)
Public Declare Sub glShadeModel Lib "opengl32.dll" (ByVal mode As Long)
Public Declare Sub glHint Lib "opengl32.dll" (ByVal target As Long, ByVal mode As Long)
Public Declare Sub glViewport Lib "opengl32.dll" (ByVal x As Long, ByVal y As Long, ByVal w As Long, ByVal h As Long)

Public Declare Sub glMatrixMode Lib "opengl32.dll" (ByVal mode As Long)
Public Declare Sub glLoadIdentity Lib "opengl32.dll" ()
Public Declare Sub glPushMatrix Lib "opengl32.dll" ()
Public Declare Sub glPopMatrix Lib "opengl32.dll" ()
Public Declare Sub glTranslatef Lib "opengl32.dll" (ByVal x As Single, ByVal y As Single, ByVal z As Single)
Public Declare Sub glRotatef Lib "opengl32.dll" (ByVal angle As Single, ByVal x As Single, ByVal y As Single, ByVal z As Single)
Public Declare Sub glScalef Lib "opengl32.dll" (ByVal x As Single, ByVal y As Single, ByVal z As Single)
Public Declare Sub glOrtho Lib "opengl32.dll" (ByVal l As Double, ByVal r As Double, ByVal b As Double, ByVal t As Double, ByVal zn As Double, ByVal zf As Double)
Public Declare Sub glFrustum Lib "opengl32.dll" (ByVal l As Double, ByVal r As Double, ByVal b As Double, ByVal t As Double, ByVal zn As Double, ByVal zf As Double)

Public Declare Sub glBegin Lib "opengl32.dll" (ByVal mode As Long)
Public Declare Sub glEnd Lib "opengl32.dll" ()
Public Declare Sub glVertex2f Lib "opengl32.dll" (ByVal x As Single, ByVal y As Single)
Public Declare Sub glVertex3f Lib "opengl32.dll" (ByVal x As Single, ByVal y As Single, ByVal z As Single)
Public Declare Sub glNormal3f Lib "opengl32.dll" (ByVal x As Single, ByVal y As Single, ByVal z As Single)
Public Declare Sub glColor3f Lib "opengl32.dll" (ByVal r As Single, ByVal g As Single, ByVal b As Single)
Public Declare Sub glColor4f Lib "opengl32.dll" (ByVal r As Single, ByVal g As Single, ByVal b As Single, ByVal a As Single)

Public Declare Sub glPointSize Lib "opengl32.dll" (ByVal size As Single)
Public Declare Sub glLineWidth Lib "opengl32.dll" (ByVal width As Single)
Public Declare Sub glPolygonMode Lib "opengl32.dll" (ByVal face As Long, ByVal mode As Long)
Public Declare Sub glCullFace Lib "opengl32.dll" (ByVal mode As Long)

Public Declare Sub glLightfv Lib "opengl32.dll" (ByVal light As Long, ByVal pname As Long, ByRef params As Single)
Public Declare Sub glLightf Lib "opengl32.dll" (ByVal light As Long, ByVal pname As Long, ByVal param As Single)
Public Declare Sub glMaterialfv Lib "opengl32.dll" (ByVal face As Long, ByVal pname As Long, ByRef params As Single)
Public Declare Sub glMaterialf Lib "opengl32.dll" (ByVal face As Long, ByVal pname As Long, ByVal param As Single)
Public Declare Sub glColorMaterial Lib "opengl32.dll" (ByVal face As Long, ByVal mode As Long)

Public Declare Sub glFogi Lib "opengl32.dll" (ByVal pname As Long, ByVal param As Long)
Public Declare Sub glFogf Lib "opengl32.dll" (ByVal pname As Long, ByVal param As Single)
Public Declare Sub glFogfv Lib "opengl32.dll" (ByVal pname As Long, ByRef params As Single)

Public Declare Sub glFlush Lib "opengl32.dll" ()
Public Declare Sub glFinish Lib "opengl32.dll" ()
Public Declare Function glGetString Lib "opengl32.dll" (ByVal name As Long) As Long

' GLU helpers.

Public Declare Sub gluPerspective Lib "glu32.dll" (ByVal fovy As Double, ByVal aspect As Double, ByVal zNear As Double, ByVal zFar As Double)
Public Declare Sub gluLookAt Lib "glu32.dll" (ByVal ex As Double, ByVal ey As Double, ByVal ez As Double, ByVal cx As Double, ByVal cy As Double, ByVal cz As Double, ByVal ux As Double, ByVal uy As Double, ByVal uz As Double)
