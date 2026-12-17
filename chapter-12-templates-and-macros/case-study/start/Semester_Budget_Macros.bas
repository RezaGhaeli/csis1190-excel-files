Attribute VB_Name = "BudgetMacros"
' Semester Survival Budget - Chapter e12 solution macros
' Import: Visual Basic Editor > File > Import File... then pick this .bas file.

Sub NewWeek()
'
' NewWeek Macro
' Clears last week's spending so the log is ready for a new week.
'
' Keyboard Shortcut: Ctrl+Shift+N
'
    Range("A5:D14").Select
    Selection.ClearContents
    Range("A5").Select
End Sub

Sub FocusMode()
' Hides gridlines and headings and zooms in, for a clean "app" look.
    ActiveWindow.DisplayGridlines = False
    ActiveWindow.DisplayHeadings = False
    ActiveWindow.Zoom = 130
End Sub

Sub NormalMode()
' Puts the window back the way Excel normally looks.
    ActiveWindow.DisplayGridlines = True
    ActiveWindow.DisplayHeadings = True
    ActiveWindow.Zoom = 100
End Sub

Sub BudgetCheck()
' Reads the Money left cell and gives a friendly verdict.
    Dim moneyLeft As Double
    moneyLeft = Range("MoneyLeft").Value
    If moneyLeft < 0 Then
        MsgBox "Uh-oh! You are $" & Format(-moneyLeft, "#,##0") & " over budget. Try a dial!", vbExclamation, "Budget Check"
    Else
        MsgBox "Nice! You have $" & Format(moneyLeft, "#,##0") & " left for the semester.", vbInformation, "Budget Check"
    End If
End Sub

Sub ProtectBudget()
' Locks the Budget sheet. Yellow (unlocked) cells and the dials still work.
    Worksheets("Budget").Protect Password:="cedar"
End Sub

Sub UnprotectBudget()
' Unlocks the Budget sheet.
    Worksheets("Budget").Unprotect Password:="cedar"
End Sub

Function LATTEFACTOR(cupsPerWeek As Double, price As Double, years As Double) As Double
' What a coffee habit costs over a number of years (52 weeks a year).
    LATTEFACTOR = cupsPerWeek * price * 52 * years
End Function
