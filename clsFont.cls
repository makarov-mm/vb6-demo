VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsFont"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Classic 5x7 bitmap font. Each glyph is stored as seven rows of five
' bits, row 0 being the top row. Only the characters needed by the
' demo scroller are defined.

' VB6 does not allow Public Const inside a class module, so the glyph
' metrics are exposed through read only properties.
Private Const GLYPH_WIDTH As Long = 5
Private Const GLYPH_HEIGHT As Long = 7

Private m_Glyphs(0 To 127, 0 To GLYPH_HEIGHT - 1) As Long
Private m_Defined(0 To 127) As Boolean

Private Sub Class_Initialize()
    BuildFont
End Sub

Public Property Get Width() As Long
    Width = GLYPH_WIDTH
End Property

Public Property Get Height() As Long
    Height = GLYPH_HEIGHT
End Property

' Returns True when the pixel at the given column and row is set.
Public Function Pixel(ByVal ch As String, ByVal col As Long, ByVal row As Long) As Boolean
    Dim code As Long

    code = Asc(UCase$(Left$(ch, 1)))
    If code < 0 Or code > 127 Then Exit Function
    If Not m_Defined(code) Then Exit Function
    If col < 0 Or col >= GLYPH_WIDTH Then Exit Function
    If row < 0 Or row >= GLYPH_HEIGHT Then Exit Function

    Pixel = ((m_Glyphs(code, row) And (2 ^ (GLYPH_WIDTH - 1 - col))) <> 0)
End Function

Public Function IsDefined(ByVal ch As String) As Boolean
    Dim code As Long
    code = Asc(UCase$(Left$(ch, 1)))
    If code < 0 Or code > 127 Then Exit Function
    IsDefined = m_Defined(code)
End Function

Private Sub AddGlyph(ByVal ch As String, ByVal r0 As String, ByVal r1 As String, ByVal r2 As String, _
                     ByVal r3 As String, ByVal r4 As String, ByVal r5 As String, ByVal r6 As String)
    Dim code As Long
    code = Asc(ch)
    m_Glyphs(code, 0) = RowBits(r0)
    m_Glyphs(code, 1) = RowBits(r1)
    m_Glyphs(code, 2) = RowBits(r2)
    m_Glyphs(code, 3) = RowBits(r3)
    m_Glyphs(code, 4) = RowBits(r4)
    m_Glyphs(code, 5) = RowBits(r5)
    m_Glyphs(code, 6) = RowBits(r6)
    m_Defined(code) = True
End Sub

' Converts a row pattern such as "#...#" into a bit mask.
Private Function RowBits(ByVal pattern As String) As Long
    Dim i As Long
    Dim bits As Long

    For i = 1 To GLYPH_WIDTH
        bits = bits * 2
        If Mid$(pattern, i, 1) = "#" Then bits = bits Or 1
    Next i

    RowBits = bits
End Function

Private Sub BuildFont()
    AddGlyph " ", ".....", ".....", ".....", ".....", ".....", ".....", "....."
    AddGlyph "A", ".###.", "#...#", "#...#", "#####", "#...#", "#...#", "#...#"
    AddGlyph "B", "####.", "#...#", "####.", "#...#", "#...#", "#...#", "####."
    AddGlyph "C", ".###.", "#...#", "#....", "#....", "#....", "#...#", ".###."
    AddGlyph "D", "####.", "#...#", "#...#", "#...#", "#...#", "#...#", "####."
    AddGlyph "E", "#####", "#....", "#....", "####.", "#....", "#....", "#####"
    AddGlyph "F", "#####", "#....", "#....", "####.", "#....", "#....", "#...."
    AddGlyph "G", ".###.", "#...#", "#....", "#.###", "#...#", "#...#", ".###."
    AddGlyph "H", "#...#", "#...#", "#...#", "#####", "#...#", "#...#", "#...#"
    AddGlyph "I", ".###.", "..#..", "..#..", "..#..", "..#..", "..#..", ".###."
    AddGlyph "J", "..###", "...#.", "...#.", "...#.", "...#.", "#..#.", ".##.."
    AddGlyph "K", "#...#", "#..#.", "#.#..", "##...", "#.#..", "#..#.", "#...#"
    AddGlyph "L", "#....", "#....", "#....", "#....", "#....", "#....", "#####"
    AddGlyph "M", "#...#", "##.##", "#.#.#", "#.#.#", "#...#", "#...#", "#...#"
    AddGlyph "N", "#...#", "##..#", "##..#", "#.#.#", "#..##", "#..##", "#...#"
    AddGlyph "O", ".###.", "#...#", "#...#", "#...#", "#...#", "#...#", ".###."
    AddGlyph "P", "####.", "#...#", "#...#", "####.", "#....", "#....", "#...."
    AddGlyph "Q", ".###.", "#...#", "#...#", "#...#", "#.#.#", "#..#.", ".##.#"
    AddGlyph "R", "####.", "#...#", "#...#", "####.", "#.#..", "#..#.", "#...#"
    AddGlyph "S", ".####", "#....", "#....", ".###.", "....#", "....#", "####."
    AddGlyph "T", "#####", "..#..", "..#..", "..#..", "..#..", "..#..", "..#.."
    AddGlyph "U", "#...#", "#...#", "#...#", "#...#", "#...#", "#...#", ".###."
    AddGlyph "V", "#...#", "#...#", "#...#", "#...#", "#...#", ".#.#.", "..#.."
    AddGlyph "W", "#...#", "#...#", "#...#", "#.#.#", "#.#.#", "##.##", "#...#"
    AddGlyph "X", "#...#", "#...#", ".#.#.", "..#..", ".#.#.", "#...#", "#...#"
    AddGlyph "Y", "#...#", "#...#", ".#.#.", "..#..", "..#..", "..#..", "..#.."
    AddGlyph "Z", "#####", "....#", "...#.", "..#..", ".#...", "#....", "#####"

    AddGlyph "0", ".###.", "#...#", "#..##", "#.#.#", "##..#", "#...#", ".###."
    AddGlyph "1", "..#..", ".##..", "..#..", "..#..", "..#..", "..#..", ".###."
    AddGlyph "2", ".###.", "#...#", "....#", "...#.", "..#..", ".#...", "#####"
    AddGlyph "3", "#####", "...#.", "..#..", "...#.", "....#", "#...#", ".###."
    AddGlyph "4", "...#.", "..##.", ".#.#.", "#..#.", "#####", "...#.", "...#."
    AddGlyph "5", "#####", "#....", "####.", "....#", "....#", "#...#", ".###."
    AddGlyph "6", "..##.", ".#...", "#....", "####.", "#...#", "#...#", ".###."
    AddGlyph "7", "#####", "....#", "...#.", "..#..", ".#...", ".#...", ".#..."
    AddGlyph "8", ".###.", "#...#", "#...#", ".###.", "#...#", "#...#", ".###."
    AddGlyph "9", ".###.", "#...#", "#...#", ".####", "....#", "...#.", ".##.."

    AddGlyph ".", ".....", ".....", ".....", ".....", ".....", ".##..", ".##.."
    AddGlyph ",", ".....", ".....", ".....", ".....", ".##..", ".##..", ".#..."
    AddGlyph "!", "..#..", "..#..", "..#..", "..#..", "..#..", ".....", "..#.."
    AddGlyph "?", ".###.", "#...#", "....#", "...#.", "..#..", ".....", "..#.."
    AddGlyph "-", ".....", ".....", ".....", "#####", ".....", ".....", "....."
    AddGlyph "+", ".....", "..#..", "..#..", "#####", "..#..", "..#..", "....."
    AddGlyph "*", ".....", "#.#.#", ".###.", "#####", ".###.", "#.#.#", "....."
    AddGlyph "/", "....#", "...#.", "...#.", "..#..", ".#...", ".#...", "#...."
    AddGlyph ":", ".....", ".##..", ".##..", ".....", ".##..", ".##..", "....."
    AddGlyph "(", "...#.", "..#..", ".#...", ".#...", ".#...", "..#..", "...#."
    AddGlyph ")", ".#...", "..#..", "...#.", "...#.", "...#.", "..#..", ".#..."
End Sub
