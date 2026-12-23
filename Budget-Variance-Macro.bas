Attribute VB_Name = "BudgetVariance"
Option Explicit

' Budget Variance Report - demo macro (fictional data)
' Refreshes the Summary sheet, highlights over-budget departments
' and exports the report to PDF in one click.

Public Sub RunBudgetReport()
    Dim ws As Worksheet, lastRow As Long, r As Long
    Dim overCount As Long, msg As String

    Application.ScreenUpdating = False
    Set ws = ThisWorkbook.Worksheets("Summary")

    ' 1. Ask for the last closed month and validate it
    Dim m As Variant
    m = InputBox("Last closed month (1-12):", "Budget report", ws.Range("B3").Value)
    If m = "" Then GoTo CleanExit
    If Not IsNumeric(m) Then MsgBox "Please enter a number.", vbExclamation: GoTo CleanExit
    If m < 1 Or m > 12 Then MsgBox "Month must be between 1 and 12.", vbExclamation: GoTo CleanExit
    ws.Range("B3").Value = CLng(m)

    ' 2. Recalculate everything
    Application.CalculateFull

    ' 3. Flag departments over budget
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row - 1   ' exclude TOTAL row
    For r = 6 To lastRow
        If ws.Cells(r, 6).Value = "OVER BUDGET" Then
            overCount = overCount + 1
            msg = msg & "- " & ws.Cells(r, 1).Value & " (" & Format(ws.Cells(r, 5).Value, "0.0%") & ")" & vbCrLf
        End If
    Next r

    ' 4. Export the Summary sheet to PDF next to the workbook
    Dim pdfPath As String
    pdfPath = ThisWorkbook.Path & Application.PathSeparator & _
              "Budget_Report_M" & Format(CLng(m), "00") & ".pdf"
    ws.ExportAsFixedFormat Type:=xlTypePDF, Filename:=pdfPath, Quality:=xlQualityStandard

    ' 5. Show a short result
    If overCount = 0 Then
        MsgBox "No department is over budget." & vbCrLf & "PDF saved: " & pdfPath, vbInformation
    Else
        MsgBox overCount & " department(s) over budget:" & vbCrLf & msg & vbCrLf & "PDF saved: " & pdfPath, vbExclamation
    End If

CleanExit:
    Application.ScreenUpdating = True
End Sub
