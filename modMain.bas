Attribute VB_Name = "modMain"
Option Explicit

' Entry point. The form is shown modeless and then hands control over to
' its own render loop, which is the usual pattern for a real time VB6
' application. Set modMain as the startup object in the project
' properties.

Public Sub Main()
    Load frmMain
    frmMain.Show
    frmMain.RunLoop
End Sub
