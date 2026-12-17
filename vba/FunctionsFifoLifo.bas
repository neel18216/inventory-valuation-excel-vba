Attribute VB_Name = "FunctionsFifoLifo"
Option Explicit
' FIFO and LIFO value of the inventory left at the end of the month.
' The lots are on the Transactions sheet, rows 7 to 500, in date order.
' Column C = Product ID, column E = Quantity, column F = Unit Cost.

Const FIRST_ROW As Integer = 7
Const LAST_ROW As Integer = 500

' FIFO: oldest units are sold first, so the units left are the NEWEST lots.
' Start at the bottom of the table and move up.
Function EndValueFIFO(productID As String, endUnits As Double) As Double
    Application.Volatile
    Dim ws As Worksheet
    Dim r As Integer
    Dim unitsLeft As Double
    Dim takeUnits As Double
    Dim total As Double

    Set ws = ThisWorkbook.Worksheets("Transactions")
    unitsLeft = endUnits
    total = 0

    For r = LAST_ROW To FIRST_ROW Step -1
        If ws.Range("C" & r).Value = productID And unitsLeft > 0 Then
            If ws.Range("E" & r).Value < unitsLeft Then
                takeUnits = ws.Range("E" & r).Value
            Else
                takeUnits = unitsLeft
            End If
            total = total + takeUnits * ws.Range("F" & r).Value
            unitsLeft = unitsLeft - takeUnits
        End If
    Next r

    EndValueFIFO = total
End Function

' LIFO: newest units are sold first, so the units left are the OLDEST lots.
' Start at the top of the table and move down.
Function EndValueLIFO(productID As String, endUnits As Double) As Double
    Application.Volatile
    Dim ws As Worksheet
    Dim r As Integer
    Dim unitsLeft As Double
    Dim takeUnits As Double
    Dim total As Double

    Set ws = ThisWorkbook.Worksheets("Transactions")
    unitsLeft = endUnits
    total = 0

    For r = FIRST_ROW To LAST_ROW
        If ws.Range("C" & r).Value = productID And unitsLeft > 0 Then
            If ws.Range("E" & r).Value < unitsLeft Then
                takeUnits = ws.Range("E" & r).Value
            Else
                takeUnits = unitsLeft
            End If
            total = total + takeUnits * ws.Range("F" & r).Value
            unitsLeft = unitsLeft - takeUnits
        End If
    Next r

    EndValueLIFO = total
End Function
