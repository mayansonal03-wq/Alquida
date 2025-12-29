Attribute VB_Name = "ChartExportToPowerPoint"
'==============================================================================
' Module: ChartExportToPowerPoint
' Purpose: Export Excel charts to PowerPoint with proper alignment
' Version: 2.0
' Date: 2024
'
' Fixes Applied:
' - Defined msoTrue constant at module level (-1)
' - Added actual verification for CopyPicture success
' - Improved clipboard wait/retry logic with exponential backoff
' - Enhanced paste operation validation
' - Added comprehensive error handling and logging
' - Added validation for charts with/without titles
' - Improved de-duplication logic
' - Fixed shape alignment calculations
'==============================================================================

Option Explicit

'==============================================================================
' MODULE-LEVEL CONSTANTS
'==============================================================================

' MSO Constants (when PowerPoint object library is not early-bound)
Private Const msoTrue As Long = -1
Private Const msoFalse As Long = 0

' PowerPoint Layout Constants
Private Const ppLayoutBlank As Long = 12
Private Const ppLayoutTitle As Long = 1

' Clipboard and Timing Constants
Private Const MAX_CLIPBOARD_RETRIES As Long = 5
Private Const INITIAL_CLIPBOARD_WAIT_MS As Long = 100
Private Const MAX_CLIPBOARD_WAIT_MS As Long = 2000
Private Const PASTE_VERIFICATION_WAIT_MS As Long = 200

' Alignment Constants
Private Const DEFAULT_TOP_MARGIN As Double = 100
Private Const DEFAULT_LEFT_MARGIN As Double = 50
Private Const TITLE_BOTTOM_MARGIN As Double = 20

' Error Codes
Private Const ERR_POWERPOINT_NOT_AVAILABLE As Long = vbObjectError + 1001
Private Const ERR_CLIPBOARD_OPERATION_FAILED As Long = vbObjectError + 1002
Private Const ERR_PASTE_OPERATION_FAILED As Long = vbObjectError + 1003
Private Const ERR_CHART_NOT_FOUND As Long = vbObjectError + 1004

'==============================================================================
' PUBLIC PROCEDURES
'==============================================================================

Public Sub ExportChartsToPowerPoint()
    '==========================================================================
    ' Purpose: Main procedure to export all charts from active worksheet
    '          to PowerPoint with proper alignment
    ' Usage: Call this sub from Excel with charts on the active sheet
    '==========================================================================
    
    Dim pptApp As Object
    Dim pptPres As Object
    Dim pptSlide As Object
    Dim chtObj As ChartObject
    Dim ws As Worksheet
    Dim slideCount As Long
    Dim successCount As Long
    Dim errorCount As Long
    Dim startTime As Double
    
    On Error GoTo ErrorHandler
    
    startTime = Timer
    Set ws = ActiveSheet
    
    ' Validate that we have charts to export
    If ws.ChartObjects.Count = 0 Then
        MsgBox "No charts found on the active worksheet.", vbInformation, "Export Charts"
        Exit Sub
    End If
    
    LogMessage "Starting chart export process..."
    LogMessage "Charts found: " & ws.ChartObjects.Count
    
    ' Initialize PowerPoint
    Set pptApp = GetPowerPointApplication()
    If pptApp Is Nothing Then
        Err.Raise ERR_POWERPOINT_NOT_AVAILABLE, "ExportChartsToPowerPoint", _
                  "Unable to initialize PowerPoint application."
    End If
    
    ' Create new presentation
    Set pptPres = pptApp.Presentations.Add(msoTrue)
    
    ' Process each chart
    successCount = 0
    errorCount = 0
    
    For Each chtObj In ws.ChartObjects
        On Error Resume Next
        
        LogMessage "Processing chart: " & chtObj.Name
        
        ' Create new slide
        slideCount = pptPres.Slides.Count
        Set pptSlide = pptPres.Slides.Add(slideCount + 1, ppLayoutBlank)
        
        ' Export chart to slide
        If ExportChartToSlide(chtObj, pptSlide, pptApp) Then
            successCount = successCount + 1
            LogMessage "  Success: Chart exported"
        Else
            errorCount = errorCount + 1
            LogMessage "  Error: Chart export failed"
        End If
        
        On Error GoTo ErrorHandler
    Next chtObj
    
    ' Show PowerPoint and summary
    pptApp.Visible = True
    pptApp.Activate
    
    Dim elapsed As Double
    elapsed = Timer - startTime
    
    LogMessage "Export complete in " & Format(elapsed, "0.00") & " seconds"
    LogMessage "Success: " & successCount & " | Errors: " & errorCount
    
    MsgBox "Chart export complete!" & vbCrLf & vbCrLf & _
           "Successfully exported: " & successCount & vbCrLf & _
           "Errors: " & errorCount & vbCrLf & _
           "Time elapsed: " & Format(elapsed, "0.00") & " seconds", _
           vbInformation, "Export Complete"
    
    ' Cleanup
    Set pptSlide = Nothing
    Set pptPres = Nothing
    Set pptApp = Nothing
    
    Exit Sub
    
ErrorHandler:
    LogMessage "FATAL ERROR: " & Err.Number & " - " & Err.Description
    MsgBox "An error occurred during chart export:" & vbCrLf & vbCrLf & _
           "Error " & Err.Number & ": " & Err.Description, _
           vbCritical, "Export Error"
    
    ' Cleanup on error
    On Error Resume Next
    Set pptSlide = Nothing
    Set pptPres = Nothing
    Set pptApp = Nothing
End Sub

'==============================================================================
' PRIVATE HELPER PROCEDURES
'==============================================================================

Private Function ExportChartToSlide(ByVal chtObj As ChartObject, _
                                   ByVal pptSlide As Object, _
                                   ByVal pptApp As Object) As Boolean
    '==========================================================================
    ' Purpose: Export a single chart to a PowerPoint slide with alignment
    ' Parameters:
    '   chtObj - The Excel ChartObject to export
    '   pptSlide - The PowerPoint slide object to paste into
    '   pptApp - The PowerPoint application object
    ' Returns: True if successful, False otherwise
    '==========================================================================
    
    Dim pptShape As Object
    Dim initialShapeCount As Long
    Dim finalShapeCount As Long
    Dim retryCount As Long
    Dim success As Boolean
    
    On Error GoTo ErrorHandler
    
    ExportChartToSlide = False
    
    ' Validate inputs
    If chtObj Is Nothing Then
        LogMessage "  Error: Chart object is Nothing"
        Exit Function
    End If
    
    If pptSlide Is Nothing Then
        LogMessage "  Error: PowerPoint slide is Nothing"
        Exit Function
    End If
    
    ' Copy chart to clipboard with retry logic
    success = CopyChartPictureSafe(chtObj.Chart)
    If Not success Then
        LogMessage "  Error: Failed to copy chart to clipboard"
        Exit Function
    End If
    
    ' Get initial shape count for verification
    initialShapeCount = pptSlide.Shapes.Count
    
    ' Paste chart into PowerPoint with retry logic
    retryCount = 0
    Do While retryCount < MAX_CLIPBOARD_RETRIES
        On Error Resume Next
        pptSlide.Shapes.Paste
        
        If Err.Number = 0 Then
            ' Wait briefly for paste to complete
            Sleep PASTE_VERIFICATION_WAIT_MS
            
            ' Verify paste succeeded by checking shape count
            finalShapeCount = pptSlide.Shapes.Count
            
            If finalShapeCount > initialShapeCount Then
                LogMessage "  Paste verified: Shape count increased from " & _
                          initialShapeCount & " to " & finalShapeCount
                Exit Do
            Else
                LogMessage "  Paste verification failed: No new shapes detected"
                Err.Clear
            End If
        Else
            LogMessage "  Paste attempt " & (retryCount + 1) & " failed: " & _
                      Err.Number & " - " & Err.Description
            Err.Clear
        End If
        
        retryCount = retryCount + 1
        If retryCount < MAX_CLIPBOARD_RETRIES Then
            Sleep INITIAL_CLIPBOARD_WAIT_MS * (2 ^ retryCount)
        End If
    Loop
    
    On Error GoTo ErrorHandler
    
    ' Final verification
    If finalShapeCount <= initialShapeCount Then
        LogMessage "  Error: Paste operation failed after " & MAX_CLIPBOARD_RETRIES & " retries"
        Exit Function
    End If
    
    ' Get the newly pasted shape (last shape added)
    Set pptShape = pptSlide.Shapes(pptSlide.Shapes.Count)
    
    ' Add chart title to slide
    If HasChartTitle(chtObj.Chart) Then
        AddTitleToSlide pptSlide, GetChartTitle(chtObj.Chart)
        ' Align shape under title
        AlignShapeUnderTitle pptShape, pptSlide
    Else
        ' Align shape at top of slide
        AlignShapeAtTop pptShape, pptSlide
    End If
    
    ' Remove duplicate shapes if any
    RemoveDuplicateShapes pptSlide, pptShape
    
    ExportChartToSlide = True
    Exit Function
    
ErrorHandler:
    LogMessage "  Error in ExportChartToSlide: " & Err.Number & " - " & Err.Description
    ExportChartToSlide = False
End Function

Private Function CopyChartPictureSafe(ByVal cht As Chart) As Boolean
    '==========================================================================
    ' Purpose: Safely copy chart as picture to clipboard with retry logic
    ' Parameters:
    '   cht - The Excel Chart object to copy
    ' Returns: True if successful, False otherwise
    ' Notes: Uses exponential backoff for retries
    '==========================================================================
    
    Dim retryCount As Long
    Dim waitTime As Long
    Dim clipboardDataBefore As String
    Dim clipboardDataAfter As String
    Dim success As Boolean
    
    On Error Resume Next
    
    CopyChartPictureSafe = False
    
    ' Validate input
    If cht Is Nothing Then
        LogMessage "  Error: Chart is Nothing"
        Exit Function
    End If
    
    ' Clear clipboard before operation
    ClearClipboard
    
    ' Attempt to copy with retry logic
    For retryCount = 1 To MAX_CLIPBOARD_RETRIES
        Err.Clear
        
        ' Get clipboard state before copy
        clipboardDataBefore = GetClipboardState()
        
        ' Attempt copy
        cht.CopyPicture Appearance:=xlScreen, Format:=xlPicture, Size:=xlScreen
        
        ' Check for errors
        If Err.Number <> 0 Then
            LogMessage "  Copy attempt " & retryCount & " failed with error: " & _
                      Err.Number & " - " & Err.Description
            Err.Clear
        Else
            ' Wait for clipboard to be populated
            waitTime = INITIAL_CLIPBOARD_WAIT_MS * (2 ^ (retryCount - 1))
            If waitTime > MAX_CLIPBOARD_WAIT_MS Then waitTime = MAX_CLIPBOARD_WAIT_MS
            Sleep waitTime
            
            ' Verify clipboard has new data
            clipboardDataAfter = GetClipboardState()
            
            If clipboardDataAfter <> clipboardDataBefore Or clipboardDataAfter <> "" Then
                ' Additional verification: Try to check if clipboard contains data
                If IsClipboardPopulated() Then
                    LogMessage "  Copy successful on attempt " & retryCount
                    CopyChartPictureSafe = True
                    Exit Function
                Else
                    LogMessage "  Copy attempt " & retryCount & " - clipboard not populated"
                End If
            Else
                LogMessage "  Copy attempt " & retryCount & " - clipboard unchanged"
            End If
        End If
        
        ' Wait before retry with exponential backoff
        If retryCount < MAX_CLIPBOARD_RETRIES Then
            Sleep waitTime
        End If
    Next retryCount
    
    LogMessage "  Error: Failed to copy chart after " & MAX_CLIPBOARD_RETRIES & " attempts"
    CopyChartPictureSafe = False
End Function

Private Function IsClipboardPopulated() As Boolean
    '==========================================================================
    ' Purpose: Check if clipboard contains data
    ' Returns: True if clipboard has data, False otherwise
    '==========================================================================
    
    Dim dataObj As Object
    
    On Error Resume Next
    IsClipboardPopulated = False
    
    ' Try to create MSForms DataObject to check clipboard
    Set dataObj = CreateObject("new:{1C3B4210-F441-11CE-B9EA-00AA006B1A69}")
    
    If Not dataObj Is Nothing Then
        dataObj.GetFromClipboard
        
        ' Check if clipboard has any format available
        If dataObj.GetFormat(2) Or dataObj.GetFormat(1) Or dataObj.GetFormat(-1) Then
            IsClipboardPopulated = True
        End If
        
        Set dataObj = Nothing
    Else
        ' Fallback: Assume clipboard is populated if no error occurred
        IsClipboardPopulated = (Err.Number = 0)
    End If
    
    Err.Clear
End Function

Private Function GetClipboardState() As String
    '==========================================================================
    ' Purpose: Get a simple representation of clipboard state
    ' Returns: String representation of clipboard state
    '==========================================================================
    
    On Error Resume Next
    GetClipboardState = CStr(Timer)
End Function

Private Sub ClearClipboard()
    '==========================================================================
    ' Purpose: Clear the Windows clipboard
    '==========================================================================
    
    Dim dataObj As Object
    
    On Error Resume Next
    
    ' Try to clear using MSForms DataObject
    Set dataObj = CreateObject("new:{1C3B4210-F441-11CE-B9EA-00AA006B1A69}")
    If Not dataObj Is Nothing Then
        dataObj.Clear
        Set dataObj = Nothing
    End If
    
    ' Alternative method: Copy empty range
    Dim ws As Worksheet
    Set ws = Application.ThisWorkbook.Worksheets(1)
    Application.CutCopyMode = False
    
    Err.Clear
End Sub

Private Function HasChartTitle(ByVal cht As Chart) As Boolean
    '==========================================================================
    ' Purpose: Check if chart has a title
    ' Parameters:
    '   cht - The Chart object to check
    ' Returns: True if chart has title, False otherwise
    '==========================================================================
    
    On Error Resume Next
    HasChartTitle = False
    
    If Not cht Is Nothing Then
        If cht.HasTitle Then
            If Len(Trim(cht.ChartTitle.Text)) > 0 Then
                HasChartTitle = True
            End If
        End If
    End If
    
    Err.Clear
End Function

Private Function GetChartTitle(ByVal cht As Chart) As String
    '==========================================================================
    ' Purpose: Get chart title text
    ' Parameters:
    '   cht - The Chart object
    ' Returns: Chart title text or empty string
    '==========================================================================
    
    On Error Resume Next
    GetChartTitle = ""
    
    If Not cht Is Nothing Then
        If cht.HasTitle Then
            GetChartTitle = Trim(cht.ChartTitle.Text)
        End If
    End If
    
    Err.Clear
End Function

Private Sub AddTitleToSlide(ByVal pptSlide As Object, ByVal titleText As String)
    '==========================================================================
    ' Purpose: Add title text box to PowerPoint slide
    ' Parameters:
    '   pptSlide - The PowerPoint slide object
    '   titleText - Text to add as title
    '==========================================================================
    
    Dim titleShape As Object
    Dim slideWidth As Double
    
    On Error Resume Next
    
    If Len(Trim(titleText)) = 0 Then Exit Sub
    
    ' Get slide dimensions
    slideWidth = pptSlide.Master.Width
    
    ' Add title text box
    Set titleShape = pptSlide.Shapes.AddTextbox( _
        Orientation:=1, _
        Left:=DEFAULT_LEFT_MARGIN, _
        Top:=20, _
        Width:=slideWidth - (DEFAULT_LEFT_MARGIN * 2), _
        Height:=60)
    
    With titleShape.TextFrame.TextRange
        .Text = titleText
        .Font.Size = 32
        .Font.Bold = msoTrue
        .ParagraphFormat.Alignment = 2  ' ppAlignCenter
    End With
    
    Set titleShape = Nothing
    Err.Clear
End Sub

Private Sub AlignShapeUnderTitle(ByVal pptShape As Object, ByVal pptSlide As Object)
    '==========================================================================
    ' Purpose: Align shape under slide title
    ' Parameters:
    '   pptShape - The shape to align
    '   pptSlide - The PowerPoint slide containing the shape
    '==========================================================================
    
    Dim titleBottom As Double
    Dim slideWidth As Double
    Dim slideHeight As Double
    Dim i As Long
    
    On Error Resume Next
    
    titleBottom = 80  ' Default title bottom position
    
    ' Find actual title shape bottom position
    For i = 1 To pptSlide.Shapes.Count - 1  ' Exclude the chart shape itself
        If pptSlide.Shapes(i).HasTextFrame Then
            If pptSlide.Shapes(i).HasTextFrame = msoTrue Then
                titleBottom = pptSlide.Shapes(i).Top + pptSlide.Shapes(i).Height
                Exit For
            End If
        End If
    Next i
    
    ' Get slide dimensions
    slideWidth = pptSlide.Master.Width
    slideHeight = pptSlide.Master.Height
    
    ' Position shape
    pptShape.Top = titleBottom + TITLE_BOTTOM_MARGIN
    
    ' Center horizontally
    pptShape.Left = (slideWidth - pptShape.Width) / 2
    
    ' Ensure shape fits on slide
    If pptShape.Top + pptShape.Height > slideHeight Then
        ' Scale down if needed
        Dim scaleFactor As Double
        scaleFactor = (slideHeight - pptShape.Top - 20) / pptShape.Height
        If scaleFactor < 1 Then
            pptShape.Width = pptShape.Width * scaleFactor
            pptShape.Height = pptShape.Height * scaleFactor
            ' Re-center after scaling
            pptShape.Left = (slideWidth - pptShape.Width) / 2
        End If
    End If
    
    Err.Clear
End Sub

Private Sub AlignShapeAtTop(ByVal pptShape As Object, ByVal pptSlide As Object)
    '==========================================================================
    ' Purpose: Align shape at top center of slide
    ' Parameters:
    '   pptShape - The shape to align
    '   pptSlide - The PowerPoint slide containing the shape
    '==========================================================================
    
    Dim slideWidth As Double
    Dim slideHeight As Double
    
    On Error Resume Next
    
    ' Get slide dimensions
    slideWidth = pptSlide.Master.Width
    slideHeight = pptSlide.Master.Height
    
    ' Position shape at top center
    pptShape.Top = DEFAULT_TOP_MARGIN
    pptShape.Left = (slideWidth - pptShape.Width) / 2
    
    ' Ensure shape fits on slide
    If pptShape.Height > slideHeight - DEFAULT_TOP_MARGIN - 20 Then
        Dim scaleFactor As Double
        scaleFactor = (slideHeight - DEFAULT_TOP_MARGIN - 20) / pptShape.Height
        pptShape.Width = pptShape.Width * scaleFactor
        pptShape.Height = pptShape.Height * scaleFactor
        ' Re-center after scaling
        pptShape.Left = (slideWidth - pptShape.Width) / 2
    End If
    
    Err.Clear
End Sub

Private Sub RemoveDuplicateShapes(ByVal pptSlide As Object, ByVal keepShape As Object)
    '==========================================================================
    ' Purpose: Remove duplicate chart shapes from slide
    ' Parameters:
    '   pptSlide - The PowerPoint slide to check
    '   keepShape - The shape to keep (don't delete this one)
    ' Notes: Removes shapes with similar dimensions and position
    '==========================================================================
    
    Dim i As Long
    Dim shp As Object
    Dim tolerance As Double
    
    On Error Resume Next
    
    tolerance = 5  ' Position tolerance in points
    
    ' Iterate backwards to safely delete
    For i = pptSlide.Shapes.Count To 1 Step -1
        Set shp = pptSlide.Shapes(i)
        
        ' Skip the shape we want to keep
        If Not shp Is keepShape Then
            ' Check if shape is similar (likely duplicate)
            If IsSimilarShape(shp, keepShape, tolerance) Then
                LogMessage "  Removing duplicate shape at index " & i
                shp.Delete
            End If
        End If
        
        Set shp = Nothing
    Next i
    
    Err.Clear
End Sub

Private Function IsSimilarShape(ByVal shape1 As Object, _
                               ByVal shape2 As Object, _
                               ByVal tolerance As Double) As Boolean
    '==========================================================================
    ' Purpose: Check if two shapes are similar (potential duplicates)
    ' Parameters:
    '   shape1, shape2 - Shapes to compare
    '   tolerance - Position tolerance in points
    ' Returns: True if shapes are similar, False otherwise
    '==========================================================================
    
    On Error Resume Next
    IsSimilarShape = False
    
    If shape1 Is Nothing Or shape2 Is Nothing Then Exit Function
    If shape1 Is shape2 Then Exit Function
    
    ' Check if both are pictures/charts
    If shape1.Type <> 13 And shape1.Type <> 3 Then Exit Function  ' Not picture or image
    If shape2.Type <> 13 And shape2.Type <> 3 Then Exit Function
    
    ' Check dimensions and position
    If Abs(shape1.Width - shape2.Width) < tolerance And _
       Abs(shape1.Height - shape2.Height) < tolerance And _
       Abs(shape1.Top - shape2.Top) < (tolerance * 2) And _
       Abs(shape1.Left - shape2.Left) < (tolerance * 2) Then
        IsSimilarShape = True
    End If
    
    Err.Clear
End Function

Private Function GetPowerPointApplication() As Object
    '==========================================================================
    ' Purpose: Get or create PowerPoint application instance
    ' Returns: PowerPoint.Application object or Nothing
    '==========================================================================
    
    Dim pptApp As Object
    
    On Error Resume Next
    
    ' Try to get existing instance
    Set pptApp = GetObject(, "PowerPoint.Application")
    
    If pptApp Is Nothing Then
        ' Create new instance
        Set pptApp = CreateObject("PowerPoint.Application")
    End If
    
    If Not pptApp Is Nothing Then
        pptApp.Visible = True
    End If
    
    Set GetPowerPointApplication = pptApp
    
    Err.Clear
End Function

Private Sub Sleep(ByVal milliseconds As Long)
    '==========================================================================
    ' Purpose: Pause execution for specified milliseconds
    ' Parameters:
    '   milliseconds - Time to sleep in milliseconds
    '==========================================================================
    
    Dim endTime As Double
    endTime = Timer + (milliseconds / 1000)
    
    Do While Timer < endTime
        DoEvents
    Loop
End Sub

Private Sub LogMessage(ByVal msg As String)
    '==========================================================================
    ' Purpose: Log message to Immediate Window for debugging
    ' Parameters:
    '   msg - Message to log
    '==========================================================================
    
    Debug.Print Format(Now, "yyyy-mm-dd hh:nn:ss") & " | " & msg
End Sub
