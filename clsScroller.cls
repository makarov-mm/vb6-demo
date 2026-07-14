VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsScroller"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' The obligatory sine scroller. Every set pixel of the 5x7 font becomes a
' screen space quad whose vertical position follows a travelling sine wave.

Private m_Font As clsFont
Private m_Text As String
Private m_Offset As Single
Private m_Speed As Single
Private m_Phase As Single
Private m_PixelSize As Single
Private m_Amplitude As Single
Private m_BaseY As Single
Private m_TotalWidth As Single

Private Sub Class_Initialize()
    Set m_Font = New clsFont
    m_Speed = 90#
    m_PixelSize = 4#
    m_Amplitude = 26#
    m_BaseY = 70#
End Sub

Public Sub SetText(ByVal text As String, ByVal screenWidth As Single)
    m_Text = UCase$(text)
    ' Six columns per glyph, five for the glyph and one for spacing.
    m_TotalWidth = Len(m_Text) * 6# * m_PixelSize
    m_Offset = screenWidth
End Sub

Public Property Let PixelSize(ByVal value As Single)
    m_PixelSize = value
End Property

Public Property Let BaseY(ByVal value As Single)
    m_BaseY = value
End Property

Public Sub Update(ByVal dt As Single, ByVal screenWidth As Single)
    m_Offset = m_Offset - m_Speed * dt
    If m_Offset < -m_TotalWidth Then m_Offset = screenWidth

    m_Phase = m_Phase + dt * 2.4
    If m_Phase > TWO_PI Then m_Phase = m_Phase - CSng(TWO_PI)
End Sub

' Expects an orthographic projection in pixel units to be active.
Public Sub Draw(ByVal screenWidth As Single, ByVal hueOffset As Single)
    Dim iChar As Long
    Dim col As Long, row As Long
    Dim ch As String
    Dim glyphX As Single
    Dim px As Single, py As Single
    Dim wave As Single
    Dim r As Single, g As Single, b As Single

    If Len(m_Text) = 0 Then Exit Sub

    glDisable GL_LIGHTING
    glDisable GL_FOG
    glDisable GL_DEPTH_TEST

    glBegin GL_QUADS

    For iChar = 1 To Len(m_Text)
        glyphX = m_Offset + (iChar - 1) * 6# * m_PixelSize

        ' Skip glyphs that are completely off screen.
        If glyphX > -6# * m_PixelSize And glyphX < screenWidth Then
            ch = Mid$(m_Text, iChar, 1)

            For col = 0 To m_Font.Width - 1
                px = glyphX + col * m_PixelSize
                wave = CSng(Sin(m_Phase + px * 0.018)) * m_Amplitude

                HSVtoRGB hueOffset + px * 0.0012, 0.6, 1#, r, g, b
                glColor3f r, g, b

                For row = 0 To m_Font.Height - 1
                    If m_Font.Pixel(ch, col, row) Then
                        py = m_BaseY + wave + (m_Font.Height - 1 - row) * m_PixelSize

                        glVertex2f px, py
                        glVertex2f px + m_PixelSize - 1#, py
                        glVertex2f px + m_PixelSize - 1#, py + m_PixelSize - 1#
                        glVertex2f px, py + m_PixelSize - 1#
                    End If
                Next row
            Next col
        End If
    Next iChar

    glEnd

    glEnable GL_DEPTH_TEST
    glEnable GL_FOG
    glEnable GL_LIGHTING
End Sub
