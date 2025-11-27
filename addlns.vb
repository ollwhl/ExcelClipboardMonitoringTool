' ======== ADJUSTABLE PARAMETERS ========
Private CHECK_INTERVAL As Double
Private ROWS_TO_SKIP As Long
Private IMAGE_SCALE As Double  ' Image scale ratio (0.1 to 2.0)

' Default values
Private Const DEFAULT_CHECK_INTERVAL As Double = 0.5
Private Const DEFAULT_ROWS_TO_SKIP As Long = 3
Private Const DEFAULT_IMAGE_SCALE As Double = 0.75  ' 100% original size
' ========================================

' Windows API declarations
Private Declare PtrSafe Function GetClipboardSequenceNumber Lib "user32" () As Long

' Global variables
Private lastSeqNum As Long
Private isMonitoring As Boolean
Private isPasting As Boolean  ' Flag to prevent duplicate paste

' Initialize default values
Private Sub InitializeSettings()
    If CHECK_INTERVAL = 0 Then CHECK_INTERVAL = DEFAULT_CHECK_INTERVAL
    If ROWS_TO_SKIP = 0 Then ROWS_TO_SKIP = DEFAULT_ROWS_TO_SKIP
    If IMAGE_SCALE = 0 Then IMAGE_SCALE = DEFAULT_IMAGE_SCALE
End Sub

' Start monitoring button method
Sub StartClipboardMonitor()
    ' Initialize settings if not set
    InitializeSettings
    
    ' Ensure we're working with the active workbook (not the add-in)
    If ActiveWorkbook Is Nothing Then
        MsgBox "Please open a workbook first!", vbExclamation
        Exit Sub
    End If
    
    ' Get initial clipboard sequence number
    lastSeqNum = GetClipboardSequenceNumber()
    
    ' Set monitoring flag and reset pasting flag
    isMonitoring = True
    isPasting = False
    
    MsgBox "Clipboard monitoring started!" & vbCrLf & "Current position: " & Application.ActiveCell.Address & vbCrLf & vbCrLf & "Check Interval:" & CHECK_INTERVAL & vbCrLf & "Rows To skip:" & ROWS_TO_SKIP & vbCrLf & "Image Scale:" & IMAGE_SCALE & vbCrLf & vbCrLf & "Copy images to clipboard for auto-paste." & vbCrLf & "Click 'Stop Monitor' to end.", vbInformation
    
    ' Start detection loop
    CheckClipboard
End Sub

' Stop monitoring button method
Sub StopClipboardMonitor()
    isMonitoring = False
    MsgBox "Clipboard monitoring stopped!", vbInformation
End Sub

' Check clipboard changes
Private Sub CheckClipboard()
    Dim currentSeqNum As Long
    Dim newSeqNum As Long
    
    Do While isMonitoring
        ' Get current clipboard sequence number
        currentSeqNum = GetClipboardSequenceNumber()
        
        ' If sequence number changed and not currently pasting
        If currentSeqNum <> lastSeqNum And Not isPasting Then
            ' Wait a moment to let clipboard stabilize (prevents double detection)
            Application.Wait (Now + TimeSerial(0, 0, 0.1))
            
            ' Check again if sequence number is stable
            newSeqNum = GetClipboardSequenceNumber()
            
            ' Only paste if sequence number is still the same (clipboard stabilized)
            If newSeqNum = currentSeqNum Then
                lastSeqNum = currentSeqNum
                
                ' Set pasting flag to prevent duplicate
                isPasting = True
                
                ' Try to paste image
                PasteImageAndMove
                
                ' Clear pasting flag
                isPasting = False
                
                ' Update sequence number after paste
                lastSeqNum = GetClipboardSequenceNumber()
            End If
        End If
        
        ' Yield CPU time to avoid high usage
        DoEvents
        Application.Wait (Now + TimeSerial(0, 0, CHECK_INTERVAL))
    Loop
End Sub

' Paste image and move cursor
Private Sub PasteImageAndMove()
    Dim pic As Picture
    Dim ws As Worksheet
    Dim currentCell As Range
    Dim startRow As Long
    Dim currentRow As Long
    Dim rowHeight As Double
    Dim imageHeight As Double
    Dim rowsOccupied As Long
    
    On Error Resume Next
    
    ' Get the active worksheet
    Set ws = Application.ActiveSheet
    If ws Is Nothing Then Exit Sub
    
    ' Get current cursor position (fresh each time)
    Set currentCell = Application.ActiveCell
    startRow = currentCell.Row
    
    ' Paste as Picture
    Set pic = ws.Pictures.Paste
    
    ' If paste failed (no image in clipboard), exit silently
    If pic Is Nothing Then Exit Sub
    
    On Error GoTo 0
    
    ' Position and scale the picture
    With pic
        .Top = currentCell.Top
        .Left = currentCell.Left
        
        ' Apply scale ratio (maintain aspect ratio)
        .Width = .Width * IMAGE_SCALE
        .Height = .Height * IMAGE_SCALE
        
        imageHeight = .Height
    End With
    
    ' Calculate rows occupied by image
    rowHeight = 0
    currentRow = startRow
    
    Do While rowHeight < imageHeight
        rowHeight = rowHeight + ws.Rows(currentRow).Height
        currentRow = currentRow + 1
    Loop
    
    rowsOccupied = currentRow - startRow
    
    ' Move cursor to below image + skip rows
    ws.Cells(startRow + rowsOccupied + ROWS_TO_SKIP, currentCell.Column).Select
End Sub

' Settings configuration
Sub ConfigureSettings()
    Dim inputInterval As String
    Dim inputRows As String
    Dim inputScale As String
    Dim newInterval As Double
    Dim newRows As Long
    Dim newScale As Double
    
    On Error GoTo ErrorHandler
    
    ' Initialize settings if not set
    InitializeSettings
    
    ' Stop monitoring if currently running
    If isMonitoring Then
        MsgBox "Please stop monitoring before changing settings.", vbExclamation
        Exit Sub
    End If
    
    ' 1. Check Interval
    inputInterval = InputBox("Enter clipboard check interval (seconds):" & vbCrLf & vbCrLf & _
                            "Recommended: 0.2 - 1.0" & vbCrLf & _
                            "Faster = more responsive, but uses more CPU" & vbCrLf & _
                            "Slower = less CPU usage, but delayed response", _
                            "Check Interval", CHECK_INTERVAL)
    
    If inputInterval = "" Then Exit Sub
    
    If IsNumeric(inputInterval) Then
        newInterval = CDbl(inputInterval)
        If newInterval >= 0.1 And newInterval <= 5 Then
            CHECK_INTERVAL = newInterval
        Else
            MsgBox "Invalid interval! Please enter a value between 0.1 and 5 seconds.", vbExclamation
            Exit Sub
        End If
    Else
        MsgBox "Invalid input! Please enter a numeric value.", vbExclamation
        Exit Sub
    End If
    
    ' 2. Rows to Skip
    inputRows = InputBox("Enter rows to skip below each image:" & vbCrLf & vbCrLf & _
                        "0 = No space between images" & vbCrLf & _
                        "1-5 = Small to large spacing", _
                        "Rows to Skip", ROWS_TO_SKIP)
    
    If inputRows = "" Then
        MsgBox "Settings updated!" & vbCrLf & vbCrLf & _
               "Check Interval: " & CHECK_INTERVAL & " seconds" & vbCrLf & _
               "Rows to Skip: " & ROWS_TO_SKIP & vbCrLf & _
               "Image Scale: " & (IMAGE_SCALE * 100) & "%", vbInformation
        Exit Sub
    End If
    
    If IsNumeric(inputRows) Then
        newRows = CLng(inputRows)
        If newRows >= 0 And newRows <= 20 Then
            ROWS_TO_SKIP = newRows
        Else
            MsgBox "Invalid value! Please enter a value between 0 and 20.", vbExclamation
            Exit Sub
        End If
    Else
        MsgBox "Invalid input! Please enter a numeric value.", vbExclamation
        Exit Sub
    End If
    
    ' 3. Image Scale
    inputScale = InputBox("Enter image scale ratio:" & vbCrLf & vbCrLf & _
                         "0.5 = 50% (half size)" & vbCrLf & _
                         "1.0 = 100% (original size)" & vbCrLf & _
                         "1.5 = 150% (1.5x larger)" & vbCrLf & _
                         "2.0 = 200% (double size)" & vbCrLf & vbCrLf & _
                         "Aspect ratio is always maintained", _
                         "Image Scale", IMAGE_SCALE)
    
    If inputScale = "" Then
        MsgBox "Settings updated!" & vbCrLf & vbCrLf & _
               "Check Interval: " & CHECK_INTERVAL & " seconds" & vbCrLf & _
               "Rows to Skip: " & ROWS_TO_SKIP & vbCrLf & _
               "Image Scale: " & (IMAGE_SCALE * 100) & "%", vbInformation
        Exit Sub
    End If
    
    If IsNumeric(inputScale) Then
        newScale = CDbl(inputScale)
        If newScale >= 0.1 And newScale <= 5 Then
            IMAGE_SCALE = newScale
        Else
            MsgBox "Invalid scale! Please enter a value between 0.1 and 5.", vbExclamation
            Exit Sub
        End If
    Else
        MsgBox "Invalid input! Please enter a numeric value.", vbExclamation
        Exit Sub
    End If
    
    ' Confirm settings
    MsgBox "Settings updated successfully!" & vbCrLf & vbCrLf & _
           "Check Interval: " & CHECK_INTERVAL & " seconds" & vbCrLf & _
           "Rows to Skip: " & ROWS_TO_SKIP & vbCrLf & _
           "Image Scale: " & (IMAGE_SCALE * 100) & "%", vbInformation
    
    Exit Sub
    
ErrorHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description & vbCrLf & vbCrLf & _
           "Please try again or restart Excel if the problem persists.", vbExclamation
End Sub

