# Usage Examples

This document provides practical examples for using the Chart Export to PowerPoint VBA module.

## Table of Contents
- [Basic Usage](#basic-usage)
- [Advanced Usage](#advanced-usage)
- [Customization Examples](#customization-examples)
- [Integration Examples](#integration-examples)
- [Troubleshooting Examples](#troubleshooting-examples)

---

## Basic Usage

### Example 1: Export All Charts from Active Sheet

```vba
Sub ExampleBasicExport()
    ' Simply call the main export function
    ' It will export all charts from the active worksheet
    Call ExportChartsToPowerPoint
End Sub
```

**What it does:**
- Creates new PowerPoint presentation
- Exports each chart from active sheet to a separate slide
- Shows completion message with statistics

### Example 2: Export Charts from Specific Sheet

```vba
Sub ExportFromSpecificSheet()
    ' Activate the desired sheet first
    Worksheets("Sales Data").Activate
    
    ' Then call the export function
    Call ExportChartsToPowerPoint
End Sub
```

---

## Advanced Usage

### Example 3: Export Charts from Multiple Sheets

```vba
Sub ExportChartsFromMultipleSheets()
    Dim ws As Worksheet
    Dim sheetNames As Variant
    Dim i As Long
    
    ' Define which sheets to export from
    sheetNames = Array("Q1 Summary", "Q2 Summary", "Q3 Summary", "Q4 Summary")
    
    For i = LBound(sheetNames) To UBound(sheetNames)
        ' Check if sheet exists
        On Error Resume Next
        Set ws = ThisWorkbook.Worksheets(sheetNames(i))
        On Error GoTo 0
        
        If Not ws Is Nothing Then
            ws.Activate
            Call ExportChartsToPowerPoint
            Set ws = Nothing
        End If
    Next i
    
    MsgBox "Export complete from all sheets!", vbInformation
End Sub
```

### Example 4: Export Only Specific Charts

```vba
Sub ExportSpecificCharts()
    Dim ws As Worksheet
    Dim cht As ChartObject
    Dim chartNames As Variant
    Dim i As Long
    
    Set ws = ActiveSheet
    
    ' Define which charts to export
    chartNames = Array("Chart 1", "Chart 3", "Chart 5")
    
    ' Temporarily hide other charts
    For Each cht In ws.ChartObjects
        cht.Visible = False
    Next cht
    
    ' Show only the charts we want to export
    For i = LBound(chartNames) To UBound(chartNames)
        On Error Resume Next
        ws.ChartObjects(chartNames(i)).Visible = True
        On Error GoTo 0
    Next i
    
    ' Export visible charts
    Call ExportChartsToPowerPoint
    
    ' Restore visibility of all charts
    For Each cht In ws.ChartObjects
        cht.Visible = True
    Next cht
    
    Set ws = Nothing
End Sub
```

### Example 5: Export with Custom Error Handling

```vba
Sub ExportWithCustomErrorHandling()
    On Error GoTo CustomErrorHandler
    
    ' Validate before export
    If ActiveSheet.ChartObjects.Count = 0 Then
        MsgBox "No charts found on active sheet!", vbExclamation
        Exit Sub
    End If
    
    ' Check if PowerPoint is available
    Dim pptApp As Object
    On Error Resume Next
    Set pptApp = CreateObject("PowerPoint.Application")
    If pptApp Is Nothing Then
        MsgBox "PowerPoint is not available on this system!", vbCritical
        Exit Sub
    End If
    pptApp.Quit
    Set pptApp = Nothing
    On Error GoTo CustomErrorHandler
    
    ' Proceed with export
    Call ExportChartsToPowerPoint
    
    Exit Sub
    
CustomErrorHandler:
    MsgBox "Error occurred: " & Err.Description & vbCrLf & _
           "Error Number: " & Err.Number, vbCritical, "Export Error"
    
    ' Log to file
    Dim fso As Object
    Dim logFile As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set logFile = fso.OpenTextFile(ThisWorkbook.Path & "\export_errors.log", 8, True)
    logFile.WriteLine Now & " - Error " & Err.Number & ": " & Err.Description
    logFile.Close
    Set logFile = Nothing
    Set fso = Nothing
End Sub
```

---

## Customization Examples

### Example 6: Modified Constants for Faster Operation

```vba
' Add this at the top of the ChartExportToPowerPoint module
' to make exports faster (but less robust)

Private Const MAX_CLIPBOARD_RETRIES As Long = 3  ' Reduced from 5
Private Const INITIAL_CLIPBOARD_WAIT_MS As Long = 50  ' Reduced from 100
Private Const MAX_CLIPBOARD_WAIT_MS As Long = 1000  ' Reduced from 2000
```

### Example 7: Modified Constants for More Reliable Operation

```vba
' Add this at the top of the ChartExportToPowerPoint module
' for maximum reliability in slow/busy systems

Private Const MAX_CLIPBOARD_RETRIES As Long = 10  ' Increased from 5
Private Const INITIAL_CLIPBOARD_WAIT_MS As Long = 200  ' Increased from 100
Private Const MAX_CLIPBOARD_WAIT_MS As Long = 5000  ' Increased from 2000
```

### Example 8: Custom Margins and Spacing

```vba
' Modify these constants for different layout preferences

Private Const DEFAULT_TOP_MARGIN As Double = 150  ' More space at top
Private Const DEFAULT_LEFT_MARGIN As Double = 100  ' More space on sides
Private Const TITLE_BOTTOM_MARGIN As Double = 40  ' More space below title
```

---

## Integration Examples

### Example 9: Add to Excel Ribbon

```vba
' Add this to your workbook's ThisWorkbook module

Private Sub Workbook_Open()
    ' Add custom ribbon button on workbook open
    Call AddExportButton
End Sub

Private Sub AddExportButton()
    On Error Resume Next
    
    ' This is a simplified example
    ' For full ribbon customization, use Ribbon XML
    
    Application.OnKey "^+E", "ExportChartsToPowerPoint"  ' Ctrl+Shift+E
    
    MsgBox "Export Charts shortcut installed: Ctrl+Shift+E", vbInformation
End Sub
```

### Example 10: Scheduled Export

```vba
Sub ScheduledExport()
    ' This sub can be called by Windows Task Scheduler
    ' or triggered at specific times
    
    Dim wb As Workbook
    Dim filePath As String
    
    ' Open the workbook
    filePath = "C:\Reports\SalesCharts.xlsx"
    Set wb = Workbooks.Open(filePath)
    
    ' Activate chart sheet
    wb.Worksheets("Dashboard").Activate
    
    ' Export charts
    Call ExportChartsToPowerPoint
    
    ' Save and close
    wb.Close SaveChanges:=False
    
    ' Optionally save the PowerPoint with specific name
    ' (Add code to save PPT presentation)
End Sub
```

### Example 11: Export and Email

```vba
Sub ExportAndEmail()
    Dim pptPath As String
    Dim outlookApp As Object
    Dim outlookMail As Object
    
    ' Export charts
    Call ExportChartsToPowerPoint
    
    ' Save PowerPoint presentation
    pptPath = ThisWorkbook.Path & "\ChartExport_" & Format(Now, "yyyy-mm-dd") & ".pptx"
    
    ' Get PowerPoint and save
    On Error Resume Next
    Dim pptApp As Object
    Set pptApp = GetObject(, "PowerPoint.Application")
    If Not pptApp Is Nothing Then
        pptApp.ActivePresentation.SaveAs pptPath
    End If
    
    ' Create email
    Set outlookApp = CreateObject("Outlook.Application")
    Set outlookMail = outlookApp.CreateItem(0)
    
    With outlookMail
        .To = "manager@company.com"
        .Subject = "Chart Export - " & Format(Now, "yyyy-mm-dd")
        .Body = "Please find attached the chart export for today."
        .Attachments.Add pptPath
        .Display  ' Use .Send to send automatically
    End With
    
    ' Cleanup
    Set outlookMail = Nothing
    Set outlookApp = Nothing
    Set pptApp = Nothing
    
    MsgBox "Charts exported and email prepared!", vbInformation
End Sub
```

---

## Troubleshooting Examples

### Example 12: Debug Export Issues

```vba
Sub DebugExport()
    ' Enable immediate window (Ctrl+G) before running this
    
    Debug.Print "=== Export Debug Session Started ==="
    Debug.Print "Time: " & Now
    Debug.Print "Active Sheet: " & ActiveSheet.Name
    Debug.Print "Chart Count: " & ActiveSheet.ChartObjects.Count
    
    ' List all charts
    Dim cht As ChartObject
    Dim i As Long
    i = 1
    For Each cht In ActiveSheet.ChartObjects
        Debug.Print "Chart " & i & ": " & cht.Name
        Debug.Print "  Size: " & cht.Width & " x " & cht.Height
        Debug.Print "  Has Title: " & cht.Chart.HasTitle
        If cht.Chart.HasTitle Then
            Debug.Print "  Title: " & cht.Chart.ChartTitle.Text
        End If
        i = i + 1
    Next cht
    
    ' Now run export with full logging
    Call ExportChartsToPowerPoint
    
    Debug.Print "=== Export Debug Session Ended ==="
End Sub
```

### Example 13: Test Clipboard Operations

```vba
Sub TestClipboardOperations()
    Dim cht As Chart
    
    If ActiveSheet.ChartObjects.Count = 0 Then
        MsgBox "No charts to test!", vbExclamation
        Exit Sub
    End If
    
    Set cht = ActiveSheet.ChartObjects(1).Chart
    
    Debug.Print "Testing clipboard operations..."
    
    ' Test copy
    If CopyChartPictureSafe(cht) Then
        Debug.Print "✓ Clipboard copy successful"
    Else
        Debug.Print "✗ Clipboard copy failed"
    End If
    
    ' Test clipboard state
    If IsClipboardPopulated() Then
        Debug.Print "✓ Clipboard contains data"
    Else
        Debug.Print "✗ Clipboard is empty"
    End If
    
    Set cht = Nothing
End Sub
```

### Example 14: Validate Charts Before Export

```vba
Sub ValidateChartsBeforeExport()
    Dim ws As Worksheet
    Dim cht As ChartObject
    Dim issues As String
    Dim issueCount As Long
    
    Set ws = ActiveSheet
    issues = ""
    issueCount = 0
    
    ' Check each chart
    For Each cht In ws.ChartObjects
        ' Check if chart has data
        On Error Resume Next
        If cht.Chart.SeriesCollection.Count = 0 Then
            issues = issues & "- " & cht.Name & ": No data series" & vbCrLf
            issueCount = issueCount + 1
        End If
        
        ' Check if chart is too small
        If cht.Width < 100 Or cht.Height < 100 Then
            issues = issues & "- " & cht.Name & ": Very small (may not export well)" & vbCrLf
            issueCount = issueCount + 1
        End If
        
        ' Check if chart is too large
        If cht.Width > 1000 Or cht.Height > 800 Then
            issues = issues & "- " & cht.Name & ": Very large (will be scaled)" & vbCrLf
            issueCount = issueCount + 1
        End If
        
        On Error GoTo 0
    Next cht
    
    ' Report findings
    If issueCount = 0 Then
        MsgBox "All charts validated successfully!" & vbCrLf & _
               "Ready to export.", vbInformation
        Call ExportChartsToPowerPoint
    Else
        Dim response As VbMsgBoxResult
        response = MsgBox("Found " & issueCount & " potential issues:" & vbCrLf & vbCrLf & _
                         issues & vbCrLf & _
                         "Proceed with export anyway?", _
                         vbQuestion + vbYesNo, "Validation Issues")
        
        If response = vbYes Then
            Call ExportChartsToPowerPoint
        End If
    End If
    
    Set ws = Nothing
End Sub
```

### Example 15: Performance Testing

```vba
Sub TestExportPerformance()
    Dim startTime As Double
    Dim endTime As Double
    Dim chartCount As Long
    Dim timePerChart As Double
    
    chartCount = ActiveSheet.ChartObjects.Count
    
    If chartCount = 0 Then
        MsgBox "No charts to test!", vbExclamation
        Exit Sub
    End If
    
    startTime = Timer
    
    ' Run export
    Call ExportChartsToPowerPoint
    
    endTime = Timer
    timePerChart = (endTime - startTime) / chartCount
    
    ' Report performance
    Debug.Print "=== Performance Report ==="
    Debug.Print "Total Charts: " & chartCount
    Debug.Print "Total Time: " & Format(endTime - startTime, "0.00") & " seconds"
    Debug.Print "Time per Chart: " & Format(timePerChart, "0.00") & " seconds"
    Debug.Print "Charts per Second: " & Format(1 / timePerChart, "0.00")
    
    MsgBox "Performance Test Complete!" & vbCrLf & vbCrLf & _
           "Total Time: " & Format(endTime - startTime, "0.00") & " seconds" & vbCrLf & _
           "Time per Chart: " & Format(timePerChart, "0.00") & " seconds", _
           vbInformation
End Sub
```

---

## Tips and Best Practices

### 1. Before Running Export
- Save your Excel workbook
- Close other applications using clipboard (if possible)
- Ensure charts are properly formatted
- Check that PowerPoint is installed

### 2. During Export
- Don't use clipboard in other applications
- Don't minimize or switch applications frequently
- Let the macro complete without interruption

### 3. After Export
- Review the PowerPoint presentation
- Check the Immediate Window (Ctrl+G) for any warnings
- Verify all charts exported correctly

### 4. For Best Results
- Use consistent chart sizes in Excel
- Add titles to charts for better organization
- Keep chart data series to reasonable amounts
- Test with a few charts before bulk export

### 5. Troubleshooting
- Check Immediate Window (Ctrl+G) for detailed logs
- Run debug examples above to diagnose issues
- Adjust constants if experiencing timing issues
- Ensure PowerPoint is properly installed and licensed

---

## Common Scenarios

### Scenario 1: Daily Report Generation
Use Example 10 (Scheduled Export) with Windows Task Scheduler to automatically generate daily reports.

### Scenario 2: Ad-hoc Presentations
Use Example 1 (Basic Export) with a keyboard shortcut (Example 9) for quick presentations.

### Scenario 3: Multi-sheet Reporting
Use Example 3 (Multiple Sheets) to consolidate charts from various worksheets into one presentation.

### Scenario 4: Selective Export
Use Example 4 (Specific Charts) when you only want to export certain key charts.

### Scenario 5: Automated Distribution
Use Example 11 (Export and Email) to automatically distribute reports to stakeholders.

---

## Need Help?

1. **Check the Logs**: View Immediate Window (Ctrl+G in VBA Editor)
2. **Run Debug Examples**: Use Examples 12-14 above
3. **Review README.md**: Comprehensive documentation available
4. **Check CHANGELOG.md**: See what issues have been fixed

## Additional Resources

- **README.md**: Complete feature documentation
- **CHANGELOG.md**: Version history and fixes
- **ChartExportToPowerPoint.bas**: Source code with inline comments
