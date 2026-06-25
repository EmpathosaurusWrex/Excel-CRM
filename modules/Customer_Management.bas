' =============================================
' MODULE: Customer_Management
' Handles customers, invoices, and payments
' =============================================

Option Explicit

Public Const CUSTOMER_SHEET = "Customers"
Public Const INVOICE_SHEET = "Invoices"
Public Const PAYMENT_SHEET = "Payments"
Public Const DAYS_AHEAD = 7
Public Const EMAIL_SUBJECT = "Payment Reminder"

' Column constants for Customers sheet
Public Const COL_CUST_NAME = 1
Public Const COL_CUST_EMAIL = 2

' Column constants for Invoices sheet
Public Const COL_INV_NUM = 1
Public Const COL_INV_CUST = 2
Public Const COL_INV_DUE = 3
Public Const COL_INV_AMT = 4
Public Const COL_INV_STATUS = 5
Public Const COL_INV_DESC = 6
Public Const COL_INV_CREATED = 7
Public Const COL_INV_PAID_DATE = 8

' Column constants for Payments sheet
Public Const COL_PAY_DATE = 1
Public Const COL_PAY_INV_NUM = 2
Public Const COL_PAY_CUST = 3
Public Const COL_PAY_AMT = 4

' Checks whether a worksheet exists in ThisWorkbook
Public Function WorksheetExists(sheetName As String) As Boolean
    Dim sh As Worksheet
    On Error Resume Next
    Set sh = ThisWorkbook.Worksheets(sheetName)
    WorksheetExists = Not sh Is Nothing
    On Error GoTo 0
End Function

Public Function GetCustomerEmail(customerName As String) As String
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim i As Long
    customerName = Trim$(customerName)

    If customerName = "" Then Exit Function
    If Not WorksheetExists(CUSTOMER_SHEET) Then Exit Function

    Set ws = ThisWorkbook.Sheets(CUSTOMER_SHEET)
    lastRow = ws.Cells(ws.Rows.Count, COL_CUST_NAME).End(xlUp).Row

    If lastRow < 2 Then Exit Function

    For i = 2 To lastRow
        If StrComp(Trim$(CStr(ws.Cells(i, COL_CUST_NAME).Value)), customerName, vbTextCompare) = 0 Then
            GetCustomerEmail = CStr(ws.Cells(i, COL_CUST_EMAIL).Value)
            Exit Function
        End If
    Next i

    GetCustomerEmail = ""
End Function

Public Sub GenerateInvoice()
    Dim customerName As String
    Dim amount As Double
    Dim description As String
    Dim dueDateStr As String
    Dim dueDate As Date
    Dim newInvoiceNum As Long

    If Not WorksheetExists(INVOICE_SHEET) Or Not WorksheetExists(CUSTOMER_SHEET) Then
        MsgBox "Required sheets not found.", vbExclamation
        Exit Sub
    End If

    customerName = Trim$(InputBox("Enter customer name:", "Generate Invoice"))
    If customerName = "" Then Exit Sub

    amount = Val(InputBox("Enter invoice amount:", "Generate Invoice"))
    If amount <= 0 Then
        MsgBox "Amount must be greater than zero.", vbExclamation
        Exit Sub
    End If

    description = Trim$(InputBox("Enter description:", "Generate Invoice"))
    dueDateStr = Trim$(InputBox("Enter due date (YYYY-MM-DD):", "Generate Invoice", Format$(Date + 30, "yyyy-mm-dd")))

    If Not IsDate(dueDateStr) Then
        MsgBox "Invalid date", vbExclamation
        Exit Sub
    End If

    dueDate = CDate(dueDateStr)

    newInvoiceNum = GetNextInvoiceNumber()

    AddInvoiceRecord newInvoiceNum, customerName, dueDate, amount, description
    AddJournalEntry "Accounts Receivable", amount, 0, "Invoice #" & newInvoiceNum & " - " & customerName
    AddJournalEntry "Revenue", 0, amount, "Invoice #" & newInvoiceNum & " - " & customerName

    MsgBox "Invoice #" & newInvoiceNum & " created for " & customerName, vbInformation
End Sub

Private Function GetNextInvoiceNumber() As Long
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim rng As Range
    Dim m As Variant

    If Not WorksheetExists(INVOICE_SHEET) Then
        GetNextInvoiceNumber = 1001
        Exit Function
    End If

    Set ws = ThisWorkbook.Sheets(INVOICE_SHEET)
    lastRow = ws.Cells(ws.Rows.Count, COL_INV_NUM).End(xlUp).Row

    If lastRow < 2 Then
        GetNextInvoiceNumber = 1001
        Exit Function
    End If

    On Error Resume Next
    Set rng = ws.Range(ws.Cells(2, COL_INV_NUM), ws.Cells(lastRow, COL_INV_NUM))
    m = Application.Max(rng)
    On Error GoTo 0

    If IsError(m) Or m = 0 Then
        GetNextInvoiceNumber = 1001
    Else
        GetNextInvoiceNumber = CLng(m) + 1
    End If
End Function

Private Sub AddInvoiceRecord(invoiceNum As Long, customerName As String, _
                             dueDate As Date, amount As Double, description As String)
    Dim ws As Worksheet
    Dim lastRow As Long

    Set ws = ThisWorkbook.Sheets(INVOICE_SHEET)
    lastRow = ws.Cells(ws.Rows.Count, COL_INV_NUM).End(xlUp).Row + 1

    ws.Cells(lastRow, COL_INV_NUM).Value = invoiceNum
    ws.Cells(lastRow, COL_INV_CUST).Value = customerName
    ws.Cells(lastRow, COL_INV_DUE).Value = dueDate
    ws.Cells(lastRow, COL_INV_AMT).Value = amount
    ws.Cells(lastRow, COL_INV_STATUS).Value = "Unpaid"
    ws.Cells(lastRow, COL_INV_DESC).Value = description
    ws.Cells(lastRow, COL_INV_CREATED).Value = Date
End Sub

Public Sub RecordPayment()
    Dim invoiceNum As Long
    Dim amount As Double
    Dim paymentDateStr As String
    Dim paymentDate As Date
    Dim foundRow As Long

    If Not WorksheetExists(INVOICE_SHEET) Or Not WorksheetExists(PAYMENT_SHEET) Then
        MsgBox "Required sheets not found.", vbExclamation
        Exit Sub
    End If

    invoiceNum = CLng(Val(InputBox("Enter invoice number:", "Record Payment")))
    If invoiceNum = 0 Then Exit Sub

    amount = Val(InputBox("Enter payment amount:", "Record Payment"))
    If amount <= 0 Then
        MsgBox "Amount must be greater than zero.", vbExclamation
        Exit Sub
    End If

    paymentDateStr = Trim$(InputBox("Enter payment date:", "Record Payment", Format$(Date, "yyyy-mm-dd")))
    If Not IsDate(paymentDateStr) Then
        paymentDate = Date
    Else
        paymentDate = CDate(paymentDateStr)
    End If

    foundRow = FindInvoiceRow(invoiceNum)

    If foundRow = 0 Then
        MsgBox "Invoice #" & invoiceNum & " not found.", vbExclamation
        Exit Sub
    End If

    MarkInvoicePaid foundRow, paymentDate
    AddPaymentRecord paymentDate, invoiceNum, amount
    AddJournalEntry "Cash", amount, 0, "Payment received for invoice #" & invoiceNum
    AddJournalEntry "Accounts Receivable", 0, amount, "Payment received for invoice #" & invoiceNum

    MsgBox "Payment recorded for invoice #" & invoiceNum, vbInformation
End Sub

Private Function FindInvoiceRow(invoiceNum As Long) As Long
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim matchRes As Variant

    If Not WorksheetExists(INVOICE_SHEET) Then Exit Function

    Set ws = ThisWorkbook.Sheets(INVOICE_SHEET)
    lastRow = ws.Cells(ws.Rows.Count, COL_INV_NUM).End(xlUp).Row
    If lastRow < 2 Then
        FindInvoiceRow = 0
        Exit Function
    End If

    matchRes = Application.Match(invoiceNum, ws.Range(ws.Cells(2, COL_INV_NUM), ws.Cells(lastRow, COL_INV_NUM)), 0)
    If IsError(matchRes) Then
        FindInvoiceRow = 0
    Else
        FindInvoiceRow = 1 + CLng(matchRes) ' offset because range starts at row 2
    End If
End Function

Private Sub MarkInvoicePaid(rowNum As Long, paymentDate As Date)
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets(INVOICE_SHEET)
    ws.Cells(rowNum, COL_INV_STATUS).Value = "Paid"
    ws.Cells(rowNum, COL_INV_PAID_DATE).Value = paymentDate
End Sub

Private Sub AddPaymentRecord(paymentDate As Date, invoiceNum As Long, amount As Double)
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim customerName As String

    Set ws = ThisWorkbook.Sheets(PAYMENT_SHEET)
    lastRow = ws.Cells(ws.Rows.Count, COL_PAY_DATE).End(xlUp).Row + 1

    customerName = GetCustomerByInvoice(invoiceNum)

    ws.Cells(lastRow, COL_PAY_DATE).Value = paymentDate
    ws.Cells(lastRow, COL_PAY_INV_NUM).Value = invoiceNum
    ws.Cells(lastRow, COL_PAY_CUST).Value = customerName
    ws.Cells(lastRow, COL_PAY_AMT).Value = amount
End Sub

Private Function GetCustomerByInvoice(invoiceNum As Long) As String
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim matchRes As Variant
    Dim actualRow As Long

    If Not WorksheetExists(INVOICE_SHEET) Then Exit Function

    Set ws = ThisWorkbook.Sheets(INVOICE_SHEET)
    lastRow = ws.Cells(ws.Rows.Count, COL_INV_NUM).End(xlUp).Row
    If lastRow < 2 Then
        GetCustomerByInvoice = ""
        Exit Function
    End If

    matchRes = Application.Match(invoiceNum, ws.Range(ws.Cells(2, COL_INV_NUM), ws.Cells(lastRow, COL_INV_NUM)), 0)
    If IsError(matchRes) Then
        GetCustomerByInvoice = ""
    Else
        actualRow = 1 + CLng(matchRes) ' range starts at row 2
        GetCustomerByInvoice = CStr(ws.Cells(actualRow, COL_INV_CUST).Value)
    End If
End Function

' Placeholder for journal entries — replace with real implementation
Private Sub AddJournalEntry(account As String, debit As Double, credit As Double, memo As String)
    Debug.Print "Journal: "; account; " Debit:"; debit; " Credit:"; credit; " Memo:"; memo
End Sub
