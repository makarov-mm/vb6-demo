Attribute VB_Name = "modMath"
Option Explicit

Public Const PI As Double = 3.14159265358979
Public Const TWO_PI As Double = 6.28318530717959
Public Const DEG_TO_RAD As Double = PI / 180#

Public Type Vec3
    x As Single
    y As Single
    z As Single
End Type

Public Function MakeVec3(ByVal x As Single, ByVal y As Single, ByVal z As Single) As Vec3
    MakeVec3.x = x
    MakeVec3.y = y
    MakeVec3.z = z
End Function

Public Function Vec3Add(ByRef a As Vec3, ByRef b As Vec3) As Vec3
    Vec3Add.x = a.x + b.x
    Vec3Add.y = a.y + b.y
    Vec3Add.z = a.z + b.z
End Function

Public Function Vec3Sub(ByRef a As Vec3, ByRef b As Vec3) As Vec3
    Vec3Sub.x = a.x - b.x
    Vec3Sub.y = a.y - b.y
    Vec3Sub.z = a.z - b.z
End Function

Public Function Vec3Scale(ByRef a As Vec3, ByVal s As Single) As Vec3
    Vec3Scale.x = a.x * s
    Vec3Scale.y = a.y * s
    Vec3Scale.z = a.z * s
End Function

Public Function Vec3Dot(ByRef a As Vec3, ByRef b As Vec3) As Single
    Vec3Dot = a.x * b.x + a.y * b.y + a.z * b.z
End Function

Public Function Vec3Cross(ByRef a As Vec3, ByRef b As Vec3) As Vec3
    Vec3Cross.x = a.y * b.z - a.z * b.y
    Vec3Cross.y = a.z * b.x - a.x * b.z
    Vec3Cross.z = a.x * b.y - a.y * b.x
End Function

Public Function Vec3Length(ByRef a As Vec3) As Single
    Vec3Length = Sqr(a.x * a.x + a.y * a.y + a.z * a.z)
End Function

Public Function Vec3Normalize(ByRef a As Vec3) As Vec3
    Dim L As Single
    L = Vec3Length(a)
    If L > 0.000001 Then
        Vec3Normalize.x = a.x / L
        Vec3Normalize.y = a.y / L
        Vec3Normalize.z = a.z / L
    End If
End Function

' Smooth pseudo random value in the range 0 to 1 driven by an integer seed.
Public Function Hash01(ByVal seed As Long) As Single
    Dim n As Double
    n = Sin(CDbl(seed) * 12.9898) * 43758.5453
    Hash01 = CSng(n - Int(n))
End Function

' HSV to RGB, used by the palette cycling in the demo.
Public Sub HSVtoRGB(ByVal h As Single, ByVal s As Single, ByVal v As Single, _
                    ByRef r As Single, ByRef g As Single, ByRef b As Single)
    Dim i As Long
    Dim f As Single
    Dim p As Single, q As Single, t As Single

    h = h - Int(h)
    h = h * 6#
    i = Int(h)
    f = h - i
    p = v * (1# - s)
    q = v * (1# - s * f)
    t = v * (1# - s * (1# - f))

    Select Case i
        Case 0: r = v: g = t: b = p
        Case 1: r = q: g = v: b = p
        Case 2: r = p: g = v: b = t
        Case 3: r = p: g = q: b = v
        Case 4: r = t: g = p: b = v
        Case Else: r = v: g = p: b = q
    End Select
End Sub
