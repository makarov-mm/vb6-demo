VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsStarfield"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Stars fly towards the camera along the negative Z axis and wrap around
' once they pass it. Points are drawn unlit with a size that grows as the
' star gets closer.

Private Const NEAR_Z As Single = -1#
Private Const FAR_Z As Single = -60#

Private m_Count As Long
Private m_Pos() As Vec3
Private m_Speed() As Single
Private m_Ready As Boolean

Public Sub Build(ByVal count As Long)
    Dim i As Long

    m_Count = count
    ReDim m_Pos(0 To count - 1)
    ReDim m_Speed(0 To count - 1)

    For i = 0 To count - 1
        Respawn i
        ' Spread the initial depth so the field is populated from frame one.
        m_Pos(i).z = FAR_Z + (NEAR_Z - FAR_Z) * Hash01(i * 7 + 3)
    Next i

    m_Ready = True
End Sub

Private Sub Respawn(ByVal i As Long)
    m_Pos(i).x = (Hash01(i * 3 + 1) - 0.5) * 60#
    m_Pos(i).y = (Hash01(i * 5 + 2) - 0.5) * 40#
    m_Pos(i).z = FAR_Z
    m_Speed(i) = 6# + Hash01(i * 11 + 5) * 14#
End Sub

Public Sub Update(ByVal dt As Single)
    Dim i As Long

    If Not m_Ready Then Exit Sub

    For i = 0 To m_Count - 1
        m_Pos(i).z = m_Pos(i).z + m_Speed(i) * dt
        If m_Pos(i).z > NEAR_Z Then Respawn i
    Next i
End Sub

Public Sub Draw()
    Dim i As Long
    Dim t As Single
    Dim b As Single

    If Not m_Ready Then Exit Sub

    glDisable GL_LIGHTING
    glDisable GL_FOG
    glEnable GL_BLEND
    glBlendFunc GL_SRC_ALPHA, GL_ONE
    glEnable GL_POINT_SMOOTH

    For i = 0 To m_Count - 1
        ' t is zero at the far plane and one right in front of the camera.
        t = (m_Pos(i).z - FAR_Z) / (NEAR_Z - FAR_Z)
        b = 0.15 + 0.85 * t

        glPointSize 1# + 2.5 * t
        glBegin GL_POINTS
        glColor4f b, b, b * 1.15, b
        glVertex3f m_Pos(i).x, m_Pos(i).y, m_Pos(i).z
        glEnd
    Next i

    glDisable GL_POINT_SMOOTH
    glDisable GL_BLEND
    glEnable GL_FOG
    glEnable GL_LIGHTING
End Sub
