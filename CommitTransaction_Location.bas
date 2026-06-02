Attribute VB_Name = "BinCardMacro"
Option Explicit

' ================================================================
'  CommitTransaction — BinCard Macro
'  American & Efird (Bangladesh) Ltd.
'
'  Changes vs previous version:
'  - Reads Location from C11 (which reads _LotLookup col G)
'  - Writes Location to Simulation Database col M
'  - Updates _LotLookup col G (Location stays fixed for a lot;
'    only Balance and Voucher update on each transaction)
'  - All existing lot location assignments are preserved
' ================================================================

Sub CommitTransaction()

    Dim wsTE As Worksheet
    Dim wsDB As Worksheet
    Dim wsLL As Worksheet

    Set wsTE = ThisWorkbook.Sheets("Transaction Entry")
    Set wsDB = ThisWorkbook.Sheets("Simulation Database")
    Set wsLL = ThisWorkbook.Sheets("_LotLookup")

    ' ---- READ FROM TRANSACTION ENTRY ----
    Dim lotNo      As Variant
    Dim tkt        As String
    Dim pkgSize    As String
    Dim supplier   As String
    Dim location   As String
    Dim txType     As String
    Dim qty        As Double
    Dim txDate     As String
    Dim openBal    As Double
    Dim received   As Double
    Dim issued     As Double
    Dim newBal     As Double
    Dim newVoucher As Long

    lotNo    = wsTE.Range("C5").Value
    tkt      = CStr(wsTE.Range("C6").Value)
    pkgSize  = CStr(wsTE.Range("C7").Value)
    supplier = CStr(wsTE.Range("C8").Value)
    location = CStr(wsTE.Range("C11").Value)   ' Location from _LotLookup via VLOOKUP
    txType   = CStr(wsTE.Range("C14").Value)

    If IsNumeric(wsTE.Range("C15").Value) Then
        qty = CDbl(wsTE.Range("C15").Value)
    End If

    txDate = CStr(wsTE.Range("C16").Value)

    If IsNumeric(wsTE.Range("C20").Value) Then openBal  = CDbl(wsTE.Range("C20").Value)
    If IsNumeric(wsTE.Range("C21").Value) Then received = CDbl(wsTE.Range("C21").Value)
    If IsNumeric(wsTE.Range("C22").Value) Then issued   = CDbl(wsTE.Range("C22").Value)

    If Not IsNumeric(wsTE.Range("C23").Value) Then
        MsgBox "New Balance could not be calculated. Check Lot Number and Quantity.", _
               vbExclamation, "Calculation Error"
        Exit Sub
    End If
    newBal = CDbl(wsTE.Range("C23").Value)

    If Not IsNumeric(wsTE.Range("C24").Value) Then
        MsgBox "Voucher number could not be calculated. Check cell C10.", _
               vbExclamation, "Voucher Error"
        Exit Sub
    End If
    newVoucher = CLng(wsTE.Range("C24").Value)

    ' Clean up location value
    location = Trim(location)
    If location = Chr(8212) Or location = "" Or location = "—" Then location = "A"
    location = UCase(Left(location, 1))
    If location <> "A" And location <> "B" And location <> "C" And location <> "D" Then
        location = "A"
    End If

    ' ---- VALIDATION ----
    If IsEmpty(lotNo) Or CStr(lotNo) = "" Then
        MsgBox "Please enter a Lot Number in cell C5.", vbExclamation, "Missing Lot Number"
        wsTE.Range("C5").Select: Exit Sub
    End If

    If tkt = "Lot not found" Or tkt = "" Then
        If MsgBox("Lot " & lotNo & " is not in the database." & vbNewLine & _
                  "Create as a new lot?", vbYesNo + vbQuestion, "New Lot") = vbNo Then
            wsTE.Range("C5").Select: Exit Sub
        End If
    End If

    If qty <= 0 Then
        MsgBox "Please enter a Quantity greater than zero in C15.", vbExclamation, "Invalid Quantity"
        wsTE.Range("C15").Select: Exit Sub
    End If

    If txDate = "" Or txDate = "False" Then
        MsgBox "Please enter a Transaction Date in C16.", vbExclamation, "Missing Date"
        wsTE.Range("C16").Select: Exit Sub
    End If

    ' ---- CONFIRM ----
    Dim msg As String
    msg = "Confirm Transaction:" & vbNewLine & vbNewLine & _
          "  Lot No       : " & CLng(lotNo) & vbNewLine & _
          "  Location     : " & location & vbNewLine & _
          "  Type         : " & txType & vbNewLine & _
          "  Quantity     : " & Format(qty, "0.00") & vbNewLine & _
          "  Date         : " & txDate & vbNewLine & _
          "  Opening Bal  : " & Format(openBal, "0.00") & vbNewLine & _
          "  Received (+) : " & Format(received, "0.00") & vbNewLine & _
          "  Issued  (-)  : " & Format(issued, "0.00") & vbNewLine & _
          "  New Balance  : " & Format(newBal, "0.00") & vbNewLine & _
          "  New Voucher  : " & newVoucher & vbNewLine & vbNewLine & _
          "YES to commit to Simulation Database."

    If MsgBox(msg, vbYesNo + vbQuestion, "Confirm Transaction") = vbNo Then Exit Sub

    ' ---- FIND LAST DATA ROW ----
    Dim lastDBRow As Long
    Dim r As Long
    lastDBRow = 3
    For r = wsDB.Rows.Count To 4 Step -1
        If wsDB.Cells(r, 1).Value <> "" Then
            lastDBRow = r: Exit For
        End If
    Next r

    ' ---- BOX REFERENCE ----
    Dim boxSeq As Long: boxSeq = 0
    For r = 4 To lastDBRow
        If wsDB.Cells(r, 1).Value = lotNo Then boxSeq = boxSeq + 1
    Next r
    boxSeq = boxSeq + 1
    Dim boxNo As String
    boxNo = "BX-" & CStr(CLng(lotNo)) & "-" & Format(boxSeq, "000")

    ' ---- WRITE TO SIMULATION DATABASE ----
    Dim newRow As Long: newRow = lastDBRow + 1

    wsDB.Rows(lastDBRow).Copy
    wsDB.Cells(newRow, 1).PasteSpecial xlPasteFormats
    Application.CutCopyMode = False

    wsDB.Cells(newRow, 1).Value  = CLng(lotNo)    ' A: Lot No
    wsDB.Cells(newRow, 2).Value  = tkt            ' B: TKT
    wsDB.Cells(newRow, 3).Value  = pkgSize        ' C: Package Size
    wsDB.Cells(newRow, 4).Value  = supplier       ' D: Supplier
    wsDB.Cells(newRow, 5).Value  = boxNo          ' E: Box No
    wsDB.Cells(newRow, 6).Value  = txDate         ' F: Date
    wsDB.Cells(newRow, 7).Value  = newVoucher     ' G: Voucher No
    wsDB.Cells(newRow, 8).Value  = txType         ' H: Transaction Type
    wsDB.Cells(newRow, 9).Value  = received       ' I: Received
    wsDB.Cells(newRow, 10).Value = issued         ' J: Issued
    wsDB.Cells(newRow, 11).Value = newBal         ' K: Balance
    wsDB.Cells(newRow, 12).Value = openBal        ' L: Opening Balance
    wsDB.Cells(newRow, 13).Value = location       ' M: Location (NEW)

    ' ---- UPDATE _LOTLOOKUP ----
    Dim lastLLRow As Long
    lastLLRow = wsLL.Cells(wsLL.Rows.Count, 1).End(xlUp).Row

    Dim llFound As Boolean: llFound = False
    For r = 2 To lastLLRow
        If wsLL.Cells(r, 1).Value = lotNo Then
            wsLL.Cells(r, 5).Value = newBal       ' E: Balance (update)
            wsLL.Cells(r, 6).Value = newVoucher   ' F: LastVoucher (update)
            ' G: Location — only set if empty, never overwrite existing
            If wsLL.Cells(r, 7).Value = "" Then
                wsLL.Cells(r, 7).Value = location
            End If
            llFound = True: Exit For
        End If
    Next r

    ' New lot not in _LotLookup — add full row
    If Not llFound Then
        Dim nLL As Long: nLL = lastLLRow + 1
        wsLL.Cells(nLL, 1).Value = CLng(lotNo)   ' A: Lot
        wsLL.Cells(nLL, 2).Value = tkt           ' B: TKT
        wsLL.Cells(nLL, 3).Value = pkgSize       ' C: Package Size
        wsLL.Cells(nLL, 4).Value = supplier      ' D: Supplier
        wsLL.Cells(nLL, 5).Value = newBal        ' E: Balance
        wsLL.Cells(nLL, 6).Value = newVoucher    ' F: LastVoucher
        wsLL.Cells(nLL, 7).Value = location      ' G: Location (NEW)
    End If

    ' ---- CLEAR INPUTS FOR NEXT ENTRY ----
    wsTE.Range("C15").ClearContents
    wsTE.Range("C16").Value = Format(Now(), "DD/MM/YYYY")
    Application.Calculate

    ' ---- SUCCESS ----
    MsgBox "Transaction committed successfully!" & vbNewLine & vbNewLine & _
           "  Voucher No  : " & newVoucher & vbNewLine & _
           "  Box Ref     : " & boxNo & vbNewLine & _
           "  Location    : " & location & vbNewLine & _
           "  New Balance : " & Format(newBal, "0.00") & vbNewLine & vbNewLine & _
           "Simulation Database and _LotLookup updated." & vbNewLine & _
           "Press Ctrl+S to save!", vbInformation, "Committed"

    wsTE.Range("C5").Select

End Sub
