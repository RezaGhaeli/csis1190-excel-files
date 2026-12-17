Attribute VB_Name = "LanMacros"
' LAN Night Planner - Chapter e12 lab solution macros

Sub ClearSignups()
'
' ClearSignups Macro
' Empties the sign-up list for the next LAN night.
'
' Keyboard Shortcut: Ctrl+Shift+L
'
    Range("A5:C20").Select
    Selection.ClearContents
    Range("A5").Select
End Sub

Function PIZZAS(players As Double, slicesEach As Double) As Double
' Whole pizzas needed: 8 slices per pizza, always round up.
    PIZZAS = Application.WorksheetFunction.RoundUp(players * slicesEach / 8, 0)
End Function
