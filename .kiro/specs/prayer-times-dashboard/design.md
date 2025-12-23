# Design Document

## Overview

The Prayer Times Dashboard is a VBA-based Excel application that provides a user-friendly interface for displaying Islamic prayer times. The system architecture follows a simple data retrieval pattern where a central Dashboard worksheet acts as the presentation layer, while 12 monthly worksheets serve as the data layer. The design emphasizes simplicity and reliability for daily use.

## Architecture

### High-Level Architecture

```
┌─────────────────┐
│   Dashboard     │ ← User Interface (Sheet 1)
│   (Sheet 1)     │
└────────┬────────┘
         │
         │ Show Button Click
         ▼
┌─────────────────┐
│  dShow()        │ ← Main Controller Function
│  VBA Module     │
└────────┬────────┘
         │
         │ 1. Get Current Date/Time
         │ 2. Calculate Sheet Index
         │ 3. Read Prayer Times
         │ 4. Update Dashboard
         ▼
┌─────────────────────────────────────┐
│  Month Sheets (Sheets 2-13)        │ ← Data Layer
│  Jan, Feb, Mar, ..., Dec            │
└─────────────────────────────────────┘
```

### Component Interaction Flow

1. User clicks "Show" button on Dashboard
2. `dShow()` function executes
3. System datetime is captured and parsed
4. Month sheet is identified using month number
5. Prayer times are read from the appropriate row
6. Dashboard is updated with current date/time and prayer times

## Components and Interfaces

### 1. Dashboard Worksheet (Presentation Layer)

**Purpose**: Display current date/time and today's prayer times

**Layout**:
- Cells D4-D9: Date/time components (Day, Month, Year, Hour, Minute, Second)
- Cells E12-E18: Seven prayer times (displayed in reverse order)
- Show Button: Triggers the `dShow()` macro

**Interface Contract**:
- Input: None (user button click)
- Output: Visual display of date/time and prayer times
- Cell Mapping:
  - D4: Day
  - D5: Month
  - D6: Year
  - D7: Hour
  - D8: Minute
  - D9: Second
  - E12-E18: Prayer times (Subah Sadiq to Esha)

### 2. Month Worksheets (Data Layer)

**Purpose**: Store prayer time data for each month

**Structure**:
- Row 1: English column headers
- Row 2: Urdu column headers
- Row 3+: Prayer time data (one row per day)

**Column Layout**:
- Column A: Esha
- Column B: Maghrib
- Column C: Asar
- Column D: Zohar
- Column E: Zawal
- Column F: Sun rising
- Column G: Subah Sadiq
- Column H: Date (day number)

**Interface Contract**:
- Input: Day number (1-31)
- Output: Seven prayer time strings
- Data Format: Time strings in "H-MM" format (e.g., "6-37")
- Row Calculation: `day_number + 2` (accounting for 2 header rows)

### 3. dShow() Function (Controller)

**Purpose**: Orchestrate data retrieval and dashboard update

**Algorithm**:
```
1. Capture current datetime using Now()
2. Extract components: Day(), Month(), Year(), Hour(), Minute(), Second()
3. Calculate target sheet index: month + 1
4. Loop through worksheets to find matching index
5. Read 7 prayer time values from columns G to A (reverse order)
6. Store values in array val(1 to 7)
7. Switch to Dashboard worksheet
8. Write date/time components to D4-D9
9. Write prayer times to E12-E18 (using reverse loop)
10. Display confirmation messages
```

**Input**: None (triggered by button click)

**Output**: 
- Updated Dashboard cells
- Message boxes for user feedback

**Dependencies**:
- Excel VBA DateTime functions
- Worksheet object model
- Range/Cells object model

## Data Models

### DateTime Model

```vb
' Module-level variables
Dim dt As String      ' Full datetime string
Dim d As String       ' Day (1-31)
Dim m As String       ' Month (1-12)
Dim y As String       ' Year (4 digits)
Dim h As String       ' Hour (0-23)
Dim min As String     ' Minute (0-59)
Dim s As String       ' Second (0-59)
```

### Prayer Times Model

```vb
' Array structure for prayer times
Dim val(1 To 7) As Variant

' Mapping:
' val(1) = Esha (Column A)
' val(2) = Maghrib (Column B)
' val(3) = Asar (Column C)
' val(4) = Zohar (Column D)
' val(5) = Zawal (Column E)
' val(6) = Sun rising (Column F)
' val(7) = Subah Sadiq (Column G)
```

### Worksheet Index Model

```
Sheet Index | Worksheet Name | Month Number
------------|----------------|-------------
1           | Dashboard      | N/A
2           | Jan            | 1
3           | Feb            | 2
4           | Mar            | 3
5           | Apr            | 4
6           | May            | 5
7           | Jun            | 6
8           | Jul            | 7
9           | Aug            | 8
10          | Sep            | 9
11          | Oct            | 10
12          | Nov            | 11
13          | Dec            | 12

Formula: sheet_index = month_number + 1
```

## Error Handling

### Current State
The existing implementation has minimal error handling and relies on Excel's default error behavior.

### Recommended Improvements

1. **Invalid Date Handling**
   - Validate that the day number exists in the target month
   - Handle edge cases for months with fewer than 31 days
   - Provide user-friendly error messages

2. **Worksheet Validation**
   - Verify that all 12 month sheets exist before execution
   - Check that worksheet names match expected values
   - Validate sheet structure (correct number of rows/columns)

3. **Data Validation**
   - Verify that prayer time cells contain valid data
   - Handle empty or malformed time values
   - Ensure data types are correct before assignment

4. **Error Recovery**
   - Implement `On Error Resume Next` with explicit error checking
   - Provide rollback mechanism if dashboard update fails
   - Log errors for debugging purposes

### Proposed Error Handling Pattern

```vb
On Error GoTo ErrorHandler

' Main function logic here

Exit Sub

ErrorHandler:
    MsgBox "Error: " & Err.Description & vbCrLf & _
           "Error Number: " & Err.Number, _
           vbCritical, "Prayer Times Error"
    ' Optional: Log error details
    ' Optional: Restore previous state
End Sub
```

## Testing Strategy

### Unit Testing Approach

Since VBA doesn't have built-in unit testing frameworks, testing will be manual and scenario-based.

**Test Scenarios**:

1. **Normal Operation Tests**
   - Test on the 1st day of each month
   - Test on the last day of each month (28th, 30th, 31st)
   - Test on the 15th of each month (mid-month)
   - Verify all 7 prayer times display correctly

2. **Edge Case Tests**
   - Test on February 29th (leap year)
   - Test on February 28th (non-leap year)
   - Test on months with 30 days (April, June, September, November)
   - Test on months with 31 days

3. **Data Integrity Tests**
   - Verify correct month sheet is accessed
   - Verify correct row is read based on day number
   - Verify prayer times match source data
   - Verify date/time components are accurate

4. **UI Tests**
   - Verify Dashboard displays all values in correct cells
   - Verify time format is preserved
   - Verify button functionality
   - Verify message boxes appear as expected

### Integration Testing

**Test Cases**:
1. Full workflow test: Click Show button and verify complete data flow
2. Cross-month test: Test on last day of month, then first day of next month
3. Year transition test: Test on December 31st and January 1st
4. Multiple execution test: Click Show button multiple times in succession

### Performance Considerations

**Current Performance Issues**:
- Multiple message boxes slow down execution
- Inefficient looping through all worksheets
- Unnecessary worksheet activation

**Optimization Opportunities**:
- Direct worksheet access using index instead of looping
- Remove or make message boxes optional (debug mode)
- Avoid activating/selecting worksheets (use direct references)
- Reduce variable conversions

### Code Quality Improvements

**Recommended Refactoring**:

1. **Modularization**
   - Separate datetime extraction into its own function
   - Create dedicated function for reading prayer times
   - Create dedicated function for updating dashboard
   - Extract worksheet lookup logic

2. **Variable Declarations**
   - Fix variable declaration (currently all declared as String due to VBA syntax)
   - Use appropriate data types (Integer for day/month, Date for datetime)
   - Use constants for magic numbers (row offsets, column indices)

3. **Code Clarity**
   - Remove commented-out code
   - Remove unused functions (WorksheetList2)
   - Add meaningful comments
   - Use descriptive variable names
   - Remove debug message boxes or make them conditional

4. **Maintainability**
   - Use named ranges instead of hardcoded cell references
   - Create constants for cell addresses
   - Document the cell mapping in comments
   - Add function headers with purpose and parameters

## Design Decisions and Rationales

### Decision 1: Reverse Order Prayer Time Storage
**Rationale**: The current implementation reads prayer times from columns G to A (reverse) and writes them to Dashboard rows 12 to 18. This appears to be intentional to match the visual layout preference where Subah Sadiq (earliest prayer) appears at the top.

### Decision 2: Module-Level Variables
**Rationale**: DateTime components are stored as module-level variables for easy access across functions. While this works, it creates tight coupling. Consider passing as parameters in refactored version.

### Decision 3: Worksheet Index Calculation
**Rationale**: Using `month + 1` formula assumes Dashboard is always at index 1 and months are in order. This is fragile but simple. Consider using worksheet names instead for robustness.

### Decision 4: Message Box Feedback
**Rationale**: Multiple message boxes provide debugging information but significantly impact user experience. Should be made optional or removed in production version.

### Decision 5: String-Based Time Storage
**Rationale**: Prayer times are stored as strings ("6-37") rather than Excel time values. This is appropriate since these are not standard Excel times and need custom formatting.
