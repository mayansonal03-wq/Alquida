# Configuration Guide

This document explains all configurable constants in the Chart Export to PowerPoint VBA module and how to adjust them for your specific needs.

## Overview

The module uses module-level constants for configuration. To change these values, edit them at the top of the `ChartExportToPowerPoint.bas` file.

---

## MSO Constants

These constants are required for PowerPoint object library compatibility.

```vba
Private Const msoTrue As Long = -1
Private Const msoFalse As Long = 0
```

**Do not modify these values** - they are PowerPoint API standards.

---

## PowerPoint Layout Constants

```vba
Private Const ppLayoutBlank As Long = 12
Private Const ppLayoutTitle As Long = 1
```

### Options:
- `ppLayoutBlank = 12` - Blank slide layout (current default)
- `ppLayoutTitle = 1` - Title slide layout
- Other values: See [PowerPoint PpSlideLayout Enumeration](https://docs.microsoft.com/en-us/office/vba/api/powerpoint.ppsslidelayout)

**When to change:**
- Use `ppLayoutTitle` if you want PowerPoint's built-in title placeholder
- Use different layouts for custom templates

---

## Clipboard and Timing Constants

### Maximum Retry Attempts

```vba
Private Const MAX_CLIPBOARD_RETRIES As Long = 5
```

**Purpose:** Number of times to retry clipboard operations before giving up

**Default:** 5

**Recommendations:**
- **Fast systems with low clipboard contention:** 3
- **Standard systems:** 5 (default)
- **Slow systems or high clipboard usage:** 7-10
- **Testing/debugging:** 2-3

**Trade-offs:**
- Higher values = More reliable, but slower on failures
- Lower values = Faster failures, but less reliable

### Initial Clipboard Wait Time

```vba
Private Const INITIAL_CLIPBOARD_WAIT_MS As Long = 100
```

**Purpose:** Initial wait time (in milliseconds) after clipboard operations

**Default:** 100ms

**Recommendations:**
- **Fast modern systems:** 50ms
- **Standard systems:** 100ms (default)
- **Slow systems:** 200ms
- **Virtual machines or remote desktop:** 200-300ms

**Trade-offs:**
- Lower values = Faster exports, but may miss clipboard data
- Higher values = Slower exports, but more reliable

### Maximum Clipboard Wait Time

```vba
Private Const MAX_CLIPBOARD_WAIT_MS As Long = 2000
```

**Purpose:** Maximum wait time (in milliseconds) for clipboard operations

**Default:** 2000ms (2 seconds)

**Note:** Due to exponential backoff, this is only reached on later retries

**Recommendations:**
- **Fast systems:** 1000ms
- **Standard systems:** 2000ms (default)
- **Slow systems:** 5000ms

### Paste Verification Wait Time

```vba
Private Const PASTE_VERIFICATION_WAIT_MS As Long = 200
```

**Purpose:** Time to wait after paste operation before verifying success

**Default:** 200ms

**Recommendations:**
- **Fast systems:** 100ms
- **Standard systems:** 200ms (default)
- **Slow systems:** 300-500ms

---

## Layout and Alignment Constants

### Default Top Margin

```vba
Private Const DEFAULT_TOP_MARGIN As Double = 100
```

**Purpose:** Top margin (in points) for charts without titles

**Default:** 100pt

**Recommendations:**
- **Minimal spacing:** 50pt
- **Standard spacing:** 100pt (default)
- **Generous spacing:** 150-200pt

**Note:** PowerPoint default slide size is 720pt wide × 540pt tall

### Default Left Margin

```vba
Private Const DEFAULT_LEFT_MARGIN As Double = 50
```

**Purpose:** Left margin (in points) for slide content

**Default:** 50pt

**Recommendations:**
- **Edge-to-edge:** 20pt
- **Standard spacing:** 50pt (default)
- **Generous spacing:** 75-100pt

### Title Bottom Margin

```vba
Private Const TITLE_BOTTOM_MARGIN As Double = 20
```

**Purpose:** Spacing (in points) between title and chart

**Default:** 20pt

**Recommendations:**
- **Tight spacing:** 10pt
- **Standard spacing:** 20pt (default)
- **Loose spacing:** 30-40pt

---

## Error Codes

Custom error codes for the module:

```vba
Private Const ERR_POWERPOINT_NOT_AVAILABLE As Long = vbObjectError + 1001
Private Const ERR_CLIPBOARD_OPERATION_FAILED As Long = vbObjectError + 1002
Private Const ERR_PASTE_OPERATION_FAILED As Long = vbObjectError + 1003
Private Const ERR_CHART_NOT_FOUND As Long = vbObjectError + 1004
```

**Do not modify these** unless you have custom error handling requirements.

---

## Configuration Presets

### Preset 1: Fast & Reliable (Recommended for Most Users)

```vba
' Clipboard Settings
Private Const MAX_CLIPBOARD_RETRIES As Long = 5
Private Const INITIAL_CLIPBOARD_WAIT_MS As Long = 100
Private Const MAX_CLIPBOARD_WAIT_MS As Long = 2000
Private Const PASTE_VERIFICATION_WAIT_MS As Long = 200

' Layout Settings
Private Const DEFAULT_TOP_MARGIN As Double = 100
Private Const DEFAULT_LEFT_MARGIN As Double = 50
Private Const TITLE_BOTTOM_MARGIN As Double = 20
```

**Use when:**
- Standard desktop or laptop
- Typical Excel/PowerPoint usage
- Occasional chart exports
- Good balance of speed and reliability

### Preset 2: Maximum Reliability (Slow Systems / High Contention)

```vba
' Clipboard Settings
Private Const MAX_CLIPBOARD_RETRIES As Long = 10
Private Const INITIAL_CLIPBOARD_WAIT_MS As Long = 200
Private Const MAX_CLIPBOARD_WAIT_MS As Long = 5000
Private Const PASTE_VERIFICATION_WAIT_MS As Long = 500

' Layout Settings
Private Const DEFAULT_TOP_MARGIN As Double = 100
Private Const DEFAULT_LEFT_MARGIN As Double = 50
Private Const TITLE_BOTTOM_MARGIN As Double = 20
```

**Use when:**
- Slow or old computers
- Virtual machines / remote desktop
- High clipboard usage (other apps)
- Network drives
- Reliability more important than speed

### Preset 3: Maximum Speed (Fast Systems / Low Contention)

```vba
' Clipboard Settings
Private Const MAX_CLIPBOARD_RETRIES As Long = 3
Private Const INITIAL_CLIPBOARD_WAIT_MS As Long = 50
Private Const MAX_CLIPBOARD_WAIT_MS As Long = 1000
Private Const PASTE_VERIFICATION_WAIT_MS As Long = 100

' Layout Settings
Private Const DEFAULT_TOP_MARGIN As Double = 100
Private Const DEFAULT_LEFT_MARGIN As Double = 50
Private Const TITLE_BOTTOM_MARGIN As Double = 20
```

**Use when:**
- Modern fast computer
- SSD storage
- Low clipboard contention
- Batch processing many charts
- Speed more important than occasional failures

### Preset 4: Tight Layout (More Charts Per Slide)

```vba
' Clipboard Settings (standard)
Private Const MAX_CLIPBOARD_RETRIES As Long = 5
Private Const INITIAL_CLIPBOARD_WAIT_MS As Long = 100
Private Const MAX_CLIPBOARD_WAIT_MS As Long = 2000
Private Const PASTE_VERIFICATION_WAIT_MS As Long = 200

' Layout Settings (tight spacing)
Private Const DEFAULT_TOP_MARGIN As Double = 50
Private Const DEFAULT_LEFT_MARGIN As Double = 30
Private Const TITLE_BOTTOM_MARGIN As Double = 10
```

**Use when:**
- Want maximum chart area on slide
- Minimal whitespace preferred
- Charts are well-labeled
- Professional/formal presentations

### Preset 5: Spacious Layout (Executive Presentations)

```vba
' Clipboard Settings (standard)
Private Const MAX_CLIPBOARD_RETRIES As Long = 5
Private Const INITIAL_CLIPBOARD_WAIT_MS As Long = 100
Private Const MAX_CLIPBOARD_WAIT_MS As Long = 2000
Private Const PASTE_VERIFICATION_WAIT_MS As Long = 200

' Layout Settings (generous spacing)
Private Const DEFAULT_TOP_MARGIN As Double = 150
Private Const DEFAULT_LEFT_MARGIN As Double = 100
Private Const TITLE_BOTTOM_MARGIN As Double = 40
```

**Use when:**
- Executive presentations
- Need lots of whitespace
- Large projector screens
- Focus on key charts only

---

## Advanced Configuration

### Exponential Backoff Calculation

The module uses exponential backoff for retries:

```vba
waitTime = INITIAL_CLIPBOARD_WAIT_MS * (2 ^ (retryCount - 1))
If waitTime > MAX_CLIPBOARD_WAIT_MS Then waitTime = MAX_CLIPBOARD_WAIT_MS
```

**Example with default settings:**
- Retry 1: 100ms
- Retry 2: 200ms
- Retry 3: 400ms
- Retry 4: 800ms
- Retry 5: 1600ms
- Retry 6+: 2000ms (capped)

### Duplicate Detection Tolerance

In the `IsSimilarShape` function:

```vba
tolerance = 5  ' Position tolerance in points
```

**Purpose:** How close shapes must be to be considered duplicates

**To change:** Edit the value in the `RemoveDuplicateShapes` function

**Recommendations:**
- **Strict matching:** 2-3pt
- **Standard matching:** 5pt (current)
- **Loose matching:** 10pt

---

## Environment-Specific Recommendations

### Remote Desktop / Citrix / VDI

```vba
Private Const MAX_CLIPBOARD_RETRIES As Long = 10
Private Const INITIAL_CLIPBOARD_WAIT_MS As Long = 300
Private Const MAX_CLIPBOARD_WAIT_MS As Long = 5000
```

**Reason:** Network latency affects clipboard operations

### Windows Virtual Machine

```vba
Private Const MAX_CLIPBOARD_RETRIES As Long = 7
Private Const INITIAL_CLIPBOARD_WAIT_MS As Long = 200
Private Const MAX_CLIPBOARD_WAIT_MS As Long = 3000
```

**Reason:** VM clipboard passthrough can be slow

### Mac with Parallels/VMware

```vba
Private Const MAX_CLIPBOARD_RETRIES As Long = 8
Private Const INITIAL_CLIPBOARD_WAIT_MS As Long = 250
Private Const MAX_CLIPBOARD_WAIT_MS As Long = 4000
```

**Reason:** Cross-platform clipboard sync needs extra time

### Network Drive Storage

```vba
Private Const MAX_CLIPBOARD_RETRIES As Long = 7
Private Const INITIAL_CLIPBOARD_WAIT_MS As Long = 150
```

**Reason:** File I/O may be slower

### Excel Online / Office 365 Web

**Note:** This VBA module requires desktop Excel and PowerPoint. It will not work in web versions.

---

## Testing Your Configuration

After changing constants, test with this procedure:

```vba
Sub TestConfiguration()
    Dim startTime As Double
    Dim endTime As Double
    
    If ActiveSheet.ChartObjects.Count = 0 Then
        MsgBox "Add some test charts first!", vbExclamation
        Exit Sub
    End If
    
    startTime = Timer
    Call ExportChartsToPowerPoint
    endTime = Timer
    
    Debug.Print "Configuration Test Results:"
    Debug.Print "  Total Time: " & Format(endTime - startTime, "0.00") & "s"
    Debug.Print "  Per Chart: " & Format((endTime - startTime) / ActiveSheet.ChartObjects.Count, "0.00") & "s"
    Debug.Print "  Charts/Sec: " & Format(ActiveSheet.ChartObjects.Count / (endTime - startTime), "0.00")
End Sub
```

---

## Troubleshooting Configuration Issues

### Problem: Exports are too slow

**Solution:** Try Preset 3 (Maximum Speed)

**Alternative:** Reduce retry count and wait times:
```vba
Private Const MAX_CLIPBOARD_RETRIES As Long = 3
Private Const INITIAL_CLIPBOARD_WAIT_MS As Long = 50
```

### Problem: Clipboard operations frequently fail

**Solution:** Try Preset 2 (Maximum Reliability)

**Alternative:** Increase retry count and wait times:
```vba
Private Const MAX_CLIPBOARD_RETRIES As Long = 10
Private Const INITIAL_CLIPBOARD_WAIT_MS As Long = 200
```

### Problem: Charts don't fit on slides

**Solution:** Use tighter margins:
```vba
Private Const DEFAULT_TOP_MARGIN As Double = 50
Private Const DEFAULT_LEFT_MARGIN As Double = 30
```

**Note:** Charts auto-scale if they don't fit, but this gives more room

### Problem: Too much whitespace on slides

**Solution:** See Preset 4 (Tight Layout)

### Problem: Paste verification fails

**Solution:** Increase verification wait time:
```vba
Private Const PASTE_VERIFICATION_WAIT_MS As Long = 500
```

---

## Performance vs Reliability Trade-off

```
Fast ←-------------------|-------------------→ Reliable
     (May fail)          |            (Slower)

Preset 3                 Preset 1              Preset 2
```

**Choose based on your needs:**
- **Preset 3**: Speed critical, can handle occasional failures
- **Preset 1**: Good balance (recommended default)
- **Preset 2**: Reliability critical, time is not important

---

## Best Practices

1. **Start with defaults** - Test with Preset 1 first
2. **Adjust gradually** - Change one setting at a time
3. **Test thoroughly** - Use multiple test workbooks
4. **Document changes** - Add comments explaining why you changed values
5. **Monitor logs** - Check Immediate Window (Ctrl+G) for timing information

---

## Questions?

- Check README.md for feature documentation
- Check USAGE_EXAMPLES.md for code examples
- Enable logging (Immediate Window - Ctrl+G) to diagnose issues
