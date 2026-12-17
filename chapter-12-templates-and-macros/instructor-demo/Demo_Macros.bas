Attribute VB_Name = "TripMacros"
' Sea-to-Sky Road Trip Planner - Chapter e12 demo macros

Sub ClearPacking()
' Clears the Packed? column for a new trip.
' Keyboard Shortcut: Ctrl+Shift+P
    Range("C5:C16").Select
    Selection.ClearContents
    Range("C5").Select
End Sub

Sub FocusMode()
    ActiveWindow.DisplayGridlines = False
    ActiveWindow.DisplayHeadings = False
    ActiveWindow.Zoom = 130
End Sub

Sub TripCheck()
' Pops up the cost per person and the verdict.
    Dim perPerson As Double
    perPerson = Worksheets("Trip Planner").Range("C14").Value
    If perPerson < 350 Then
        MsgBox "Road trip is ON! About $" & Format(perPerson, "#,##0") & " each.", vbInformation, "Trip Check"
    Else
        MsgBox "That's $" & Format(perPerson, "#,##0") & " each. Add a friend or pick the Hybrid!", vbExclamation, "Trip Check"
    End If
End Sub

Sub ProtectTrip()
    Worksheets("Trip Planner").Protect Password:="sky"
End Sub

Sub UnprotectTrip()
' Change "sky" to "wrong" to show a run-time error, then click Debug.
    Worksheets("Trip Planner").Unprotect Password:="sky"
End Sub

Function FUELCOST(km As Double, litresPer100 As Double, pricePerLitre As Double) As Double
' Fuel cost for a drive: km x (L per 100 km) / 100 x price per litre.
    FUELCOST = km * litresPer100 / 100 * pricePerLitre
End Function
