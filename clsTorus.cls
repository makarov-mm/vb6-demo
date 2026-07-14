VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsTorus"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Torus built once at startup and drawn in immediate mode as a quad
' grid. Positions and normals are cached so the per frame cost is the
' glVertex3f and glNormal3f calls only.

Private m_Rings As Long
Private m_Sides As Long
Private m_Pos() As Vec3
Private m_Nrm() As Vec3
Private m_Ready As Boolean

Public Sub Build(ByVal majorRadius As Single, ByVal minorRadius As Single, _
                 ByVal rings As Long, ByVal sides As Long)
    Dim i As Long, j As Long
    Dim u As Double, v As Double
    Dim cu As Double, su As Double
    Dim cv As Double, sv As Double
    Dim idx As Long

    m_Rings = rings
    m_Sides = sides

    ReDim m_Pos(0 To (rings + 1) * (sides + 1) - 1)
    ReDim m_Nrm(0 To (rings + 1) * (sides + 1) - 1)

    For i = 0 To rings
        u = TWO_PI * i / rings
        cu = Cos(u)
        su = Sin(u)

        For j = 0 To sides
            v = TWO_PI * j / sides
            cv = Cos(v)
            sv = Sin(v)

            idx = i * (sides + 1) + j

            m_Pos(idx).x = CSng((majorRadius + minorRadius * cv) * cu)
            m_Pos(idx).y = CSng((majorRadius + minorRadius * cv) * su)
            m_Pos(idx).z = CSng(minorRadius * sv)

            m_Nrm(idx).x = CSng(cv * cu)
            m_Nrm(idx).y = CSng(cv * su)
            m_Nrm(idx).z = CSng(sv)
        Next j
    Next i

    m_Ready = True
End Sub

' Draws the torus. The colour is modulated along the major angle so the
' palette cycling of the demo shows up on the surface.
Public Sub Draw(ByVal hueOffset As Single)
    Dim i As Long, j As Long
    Dim a As Long, b As Long, c As Long, d As Long
    Dim r As Single, g As Single, bl As Single

    If Not m_Ready Then Exit Sub

    glBegin GL_QUADS

    For i = 0 To m_Rings - 1
        HSVtoRGB hueOffset + CSng(i) / CSng(m_Rings), 0.75, 1#, r, g, bl
        glColor3f r, g, bl

        For j = 0 To m_Sides - 1
            a = i * (m_Sides + 1) + j
            b = (i + 1) * (m_Sides + 1) + j
            c = (i + 1) * (m_Sides + 1) + (j + 1)
            d = i * (m_Sides + 1) + (j + 1)

            glNormal3f m_Nrm(a).x, m_Nrm(a).y, m_Nrm(a).z
            glVertex3f m_Pos(a).x, m_Pos(a).y, m_Pos(a).z

            glNormal3f m_Nrm(b).x, m_Nrm(b).y, m_Nrm(b).z
            glVertex3f m_Pos(b).x, m_Pos(b).y, m_Pos(b).z

            glNormal3f m_Nrm(c).x, m_Nrm(c).y, m_Nrm(c).z
            glVertex3f m_Pos(c).x, m_Pos(c).y, m_Pos(c).z

            glNormal3f m_Nrm(d).x, m_Nrm(d).y, m_Nrm(d).z
            glVertex3f m_Pos(d).x, m_Pos(d).y, m_Pos(d).z
        Next j
    Next i

    glEnd
End Sub

Public Property Get QuadCount() As Long
    QuadCount = m_Rings * m_Sides
End Property
