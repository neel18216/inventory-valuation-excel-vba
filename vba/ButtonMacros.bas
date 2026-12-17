Attribute VB_Name = "ButtonMacros"
Option Explicit
' Button macros. New purchases and sales are entered with InputBox.

Const SHEET As String = "Transactions"

Sub StartHere()
    Worksheets("Report").Activate
End Sub

Sub GoHome()
    Worksheets("Home").Activate
End Sub

Sub GoTransactions()
    Worksheets(SHEET).Activate
End Sub

' Add Transaction button: Yes = purchase, No = sale.

Sub AddTransaction()
    
    Dim ans As Integer
    
    ans = MsgBox(Prompt:="Is this a PURCHASE?" & vbNewLine & "Yes = purchase, No = sale", _
                 Buttons:=vbYesNoCancel, Title:="Add Transaction")
    
    If ans = vbYes Then
        AddPurchase
    
    ElseIf ans = vbNo Then
        AddSale
    
    End If
End Sub


' Adds a new lot to the bottom of the lots table (columns A to L).
Sub AddPurchase()
    Dim ws As Worksheet
    Dim r As Integer
    Dim productID As String

    productID = UCase(InputBox(Prompt:="Product ID (P1 to P5):", Title:="Add Purchase"))  'productID is uppercase so used UCase, if lowercase input is given then it is automatically switched to Uppercase.
    
    If WorksheetFunction.CountIf(Range("ProductIDs"), productID) = 0 Then
        MsgBox "That product ID does not exist."
        
        
        Exit Sub
    End If

    Set ws = Worksheets(SHEET)
    r = WorksheetFunction.CountA(ws.Range("A7:A500")) + 7   ' next empty row, used +7 because the data starts at row 7
    ws.Unprotect
    ws.Range("A" & r - 1 & ":L" & r - 1).Copy Destination:=ws.Range("A" & r)   ' Copies formulas to new transactions being added
    ws.Range("C" & r).Value = productID                                                 ' gives product id to new row being added
    ws.Range("A" & r).Value = UCase(InputBox("New lot ID (e.g. L104):", "Add Purchase"))
    ws.Range("B" & r).Value = CDate(InputBox("Date (m/d/yyyy):", "Add Purchase", "10/31/2026"))
    ws.Range("D" & r).Value = InputBox("Purchase or Production:", "Add Purchase", "Purchase")
    ws.Range("E" & r).Value = CDbl(InputBox("Quantity:", "Add Purchase"))       'used CDbl to stop if input is non numeric data and to convert string to double.
    ws.Range("F" & r).Value = CDbl(InputBox("Unit cost ($):", "Add Purchase")) 'used CDbl to stop if input is non numeric data and to convert string to double.
    ws.Protect
    MsgBox "Purchase added."
    

End Sub

' Adds a new sale to the bottom of the sales table (columns N to T).
Sub AddSale()
    
    Dim ws As Worksheet
    Dim r As Integer
    Dim lotID As String
    Dim qty As Double

    lotID = UCase(InputBox(Prompt:="Lot ID the units came from (e.g. L101):", Title:="Add Sale"))  'lot IDs are uppercase so used UCase function
    qty = CDbl(InputBox("Quantity sold:", "Add Sale"))                  'used CDbl to stop if input is non numeric data and to convert string to double.
    
    If qty > WorksheetFunction.SumIf(Range("LotIDs"), lotID, Range("LotUnitsLeft")) Then   'checks the units left in that lot
        MsgBox "Not enough units left in lot " & lotID & "."
        
        Exit Sub
    End If

    Set ws = Worksheets(SHEET)
    r = WorksheetFunction.CountA(ws.Range("N7:N500")) + 7   ' next empty row, used +7 because the data starts at row 7
    ws.Unprotect
    ws.Range("N" & r - 1 & ":T" & r - 1).Copy Destination:=ws.Range("N" & r)   ' Copies formulas to new transactions being added
    ws.Range("O" & r).Value = lotID                                             ' gives lot id to new row being added
    ws.Range("P" & r).Value = qty                                               ' gives quantity sold to new row being added
    ws.Range("N" & r).Value = CDate(InputBox("Date (m/d/yyyy):", "Add Sale", "10/31/2026"))
    ws.Range("Q" & r).Value = CDbl(InputBox("Sale price per unit ($):", "Add Sale"))   'used CDbl to stop if input is non numeric data and to convert string to double.
    ws.Protect
    MsgBox "Sale added."

End Sub
