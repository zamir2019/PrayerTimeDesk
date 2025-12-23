'Attribute VB_Name = "mMain1"
Option Explicit

' ============================================================================
' Module: mMain1
' Purpose: Prayer Times Dashboard - Main VBA Module
' Description: Manages the retrieval and display of Islamic prayer times
'              from monthly worksheets to a central Dashboard.
'
' Worksheet Structure:
'   - Sheet 1: Dashboard (displays current date/time and prayer times)
'   - Sheets 2-13: Jan through Dec (contain prayer time data)
'
' Month Sheet Data Structure:
'   - Row 1: English headers
'   - Row 2: Urdu headers
'   - Row 3+: Prayer time data (one row per day)
'   - Columns A-G: Esha, Maghrib, Asar, Zohar, Zawal, Sun rising, Subah Sadiq
'   - Column H: Date (day number)
'
' Dashboard Cell Mapping:
'   - D4-D9: Date/time components (Day, Month, Year, Hour, Minute, Second)
'   - E12-E18: Prayer times (Subah Sadiq at top, Esha at bottom)
' ============================================================================

' Module-level variables for date/time components
Dim dt As Date
Dim d As Integer
Dim m As Integer
Dim y As Integer
Dim h As Integer
Dim min As Integer
Dim s As Integer

' Constants for Dashboard cell addresses
Const DASHBOARD_DAY_CELL As String = "D4"
Const DASHBOARD_MONTH_CELL As String = "D5"
Const DASHBOARD_YEAR_CELL As String = "D6"
Const DASHBOARD_HOUR_CELL As String = "D7"
Const DASHBOARD_MINUTE_CELL As String = "D8"
Const DASHBOARD_SECOND_CELL As String = "D9"
Const DASHBOARD_DATETIME_CELL As String = "E11"  ' Full datetime display
Const DASHBOARD_PRAYER_COLUMN As Integer = 5  ' Column E
Const DASHBOARD_PRAYER_START_ROW As Integer = 12
Const DASHBOARD_PRAYER_END_ROW As Integer = 18

' Constants for Month Sheet structure
Const MONTH_SHEET_HEADER_ROWS As Integer = 2
Const MONTH_SHEET_INDEX_OFFSET As Integer = 1  ' Dashboard is at index 1
Const DASHBOARD_SHEET_INDEX As Integer = 1
Const PRAYER_TIME_COLUMNS As Integer = 7

' ============================================================================
' Function: GetCurrentDateTime
' Purpose: Extract current date and time components and update module variables
' Returns: Nothing (updates module-level variables)
' ============================================================================
Sub GetCurrentDateTime()
    dt = Now()
    d = Day(dt)
    m = Month(dt)
    y = Year(dt)
    h = Hour(dt)
    min = Minute(dt)
    s = Second(dt)
End Sub

' ============================================================================
' Function: GetPrayerTimesForDate
' Purpose: Retrieve prayer times from the appropriate month sheet for a given date
' Parameters:
'   monthNumber - The month number (1-12)
'   dayNumber - The day of the month (1-31)
' Returns: Array of 7 prayer time values (Variant array)
' ============================================================================
Function GetPrayerTimesForDate(monthNumber As Integer, dayNumber As Integer) As Variant
    On Error GoTo ErrorHandler
    
    Dim ws As Worksheet
    Dim prayerTimes(1 To 7) As Variant
    Dim i As Integer
    Dim sheetIndex As Integer
    Dim dataRow As Integer
    
    ' Validate month number
    If monthNumber < 1 Or monthNumber > 12 Then
        Err.Raise vbObjectError + 1, "GetPrayerTimesForDate", "Invalid month number: " & monthNumber
    End If
    
    ' Validate day number
    If dayNumber < 1 Or dayNumber > 31 Then
        Err.Raise vbObjectError + 2, "GetPrayerTimesForDate", "Invalid day number: " & dayNumber
    End If
    
    ' Calculate sheet index and data row
    sheetIndex = monthNumber + MONTH_SHEET_INDEX_OFFSET
    dataRow = dayNumber + MONTH_SHEET_HEADER_ROWS
    
    ' Validate sheet exists
    If sheetIndex > ActiveWorkbook.Worksheets.Count Then
        Err.Raise vbObjectError + 3, "GetPrayerTimesForDate", "Month sheet not found for month: " & monthNumber
    End If
    
    ' Get reference to the month sheet
    Set ws = ActiveWorkbook.Worksheets(sheetIndex)
    
    ' Read prayer times from columns A to G (7 columns)
    ' Use .Text property to preserve the original text format (e.g., "6-37")
    ' instead of .Value which converts to decimal time values
    For i = 1 To PRAYER_TIME_COLUMNS
        If IsEmpty(ws.Cells(dataRow, i).Value) Then
            Err.Raise vbObjectError + 4, "GetPrayerTimesForDate", "Empty prayer time data at row " & dataRow & ", column " & i
        End If
        prayerTimes(i) = ws.Cells(dataRow, i).Text
    Next i
    
    GetPrayerTimesForDate = prayerTimes
    Exit Function
    
ErrorHandler:
    MsgBox "Error in GetPrayerTimesForDate: " & Err.Description & vbCrLf & _
           "Error Number: " & Err.Number, vbCritical, "Prayer Times Error"
    Err.Raise Err.Number, Err.Source, Err.Description
End Function

' ============================================================================
' Function: UpdateDashboard
' Purpose: Update the Dashboard worksheet with date/time and prayer times
' Parameters:
'   prayerTimes - Array of 7 prayer time values
' Returns: Nothing
' ============================================================================
Sub UpdateDashboard(prayerTimes As Variant)
    On Error GoTo ErrorHandler
    
    Dim ws As Worksheet
    Dim i As Integer
    Dim rowOffset As Integer
    
    ' Validate Dashboard sheet exists
    If DASHBOARD_SHEET_INDEX > ActiveWorkbook.Worksheets.Count Then
        Err.Raise vbObjectError + 5, "UpdateDashboard", "Dashboard sheet not found"
    End If
    
    ' Get reference to Dashboard sheet
    Set ws = ActiveWorkbook.Worksheets(DASHBOARD_SHEET_INDEX)
    
    ' Update date/time components
    ws.Range(DASHBOARD_DAY_CELL).Value = d
    ws.Range(DASHBOARD_MONTH_CELL).Value = m
    ws.Range(DASHBOARD_YEAR_CELL).Value = y
    ws.Range(DASHBOARD_HOUR_CELL).Value = h
    ws.Range(DASHBOARD_MINUTE_CELL).Value = min
    ws.Range(DASHBOARD_SECOND_CELL).Value = s
    
    ' Update full datetime in E11 with custom format: "28 October, 2025 18:25:26"
    Dim formattedDateTime As String
    formattedDateTime = d & " " & Format(dt, "mmmm") & ", " & y & " " & Format(dt, "HH:mm:ss")
    ws.Range(DASHBOARD_DATETIME_CELL).Value = formattedDateTime
    
    ' Update prayer times in reverse order (row 18 to 12)
    ' Prayer times array: 1=Esha, 2=Maghrib, 3=Asar, 4=Zohar, 5=Zawal, 6=Sun rising, 7=Subah Sadiq
    ' Dashboard display: Row 12=Subah Sadiq (top), Row 18=Esha (bottom)
    rowOffset = DASHBOARD_PRAYER_END_ROW - DASHBOARD_PRAYER_START_ROW
    For i = 1 To PRAYER_TIME_COLUMNS
        ws.Cells(rowOffset + DASHBOARD_PRAYER_START_ROW, DASHBOARD_PRAYER_COLUMN).Value = prayerTimes(i)
        rowOffset = rowOffset - 1
    Next i
    
    Exit Sub
    
ErrorHandler:
    MsgBox "Error in UpdateDashboard: " & Err.Description & vbCrLf & _
           "Error Number: " & Err.Number, vbCritical, "Prayer Times Error"
    Err.Raise Err.Number, Err.Source, Err.Description
End Sub

' ============================================================================
' Sub: dShow
' Purpose: Main entry point - retrieves current date/time and displays prayer times
' Called by: Show button on Dashboard
' ============================================================================
Sub dShow()
    On Error GoTo ErrorHandler
    
    Dim prayerTimes As Variant
    
    ' Step 1: Get current date and time
    GetCurrentDateTime
    
    ' Step 2: Retrieve prayer times for today
    prayerTimes = GetPrayerTimesForDate(m, d)
    
    ' Step 3: Update the Dashboard with date/time and prayer times
    UpdateDashboard prayerTimes
    
    Exit Sub
    
ErrorHandler:
    MsgBox "Error in dShow: " & Err.Description & vbCrLf & _
           "Error Number: " & Err.Number, vbCritical, "Prayer Times Error"
End Sub