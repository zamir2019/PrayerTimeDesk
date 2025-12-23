# Implementation Plan

- [x] 1. Refactor variable declarations and add constants



  - Fix the variable declaration syntax where all variables are currently declared as String type
  - Declare datetime components with appropriate types (Integer for day/month/year/hour/minute/second)
  - Create module-level constants for cell addresses (dashboard date cells, prayer time cells)
  - Create constants for row/column offsets (header rows = 2, dashboard sheet index = 1)
  - _Requirements: 4.1, 4.2, 4.3_

- [x] 2. Create helper function for datetime extraction


  - Extract the datetime parsing logic from dShow() into a separate function GetCurrentDateTime()
  - Function should return a custom Type or Dictionary containing day, month, year, hour, minute, second
  - Update module-level variables with the extracted values
  - Remove redundant datetime string conversions
  - _Requirements: 1.1, 1.2_

- [x] 3. Create function to retrieve prayer times from month sheet


  - Implement GetPrayerTimesForDate(monthNumber As Integer, dayNumber As Integer) As Variant function
  - Use direct worksheet access via index (monthNumber + 1) instead of looping through all worksheets
  - Read prayer times from the calculated row (dayNumber + 2) and columns A through G
  - Return array of 7 prayer time values
  - Avoid activating or selecting worksheets (use direct Range references)
  - _Requirements: 2.1, 2.2, 2.3, 2.4, 4.1, 4.2_

- [x] 4. Create function to update dashboard display


  - Implement UpdateDashboard(dateComponents As Variant, prayerTimes As Variant) function
  - Write date/time components to cells D4-D9 using the constants defined in task 1
  - Write prayer times to cells E12-E18 in the correct order
  - Use direct cell references without activating the Dashboard sheet
  - _Requirements: 1.3, 3.1, 3.2, 3.3, 3.4, 3.5_

- [x] 5. Add error handling to all functions


  - Implement On Error GoTo ErrorHandler pattern in dShow() main function
  - Add validation to check if month sheet exists before accessing
  - Add validation to ensure day number is valid for the given month
  - Add validation to check if prayer time cells contain data
  - Create user-friendly error messages for common failure scenarios
  - Add error handler that displays error description and number to the user
  - _Requirements: 1.1, 2.1, 2.2, 2.3_

- [x] 6. Refactor dShow() to use new helper functions


  - Replace inline datetime extraction with call to GetCurrentDateTime()
  - Replace worksheet looping and data reading with call to GetPrayerTimesForDate()
  - Replace dashboard update logic with call to UpdateDashboard()
  - Remove or make conditional all debug message boxes (MsgBox statements)
  - Simplify main function to orchestrate the helper functions
  - _Requirements: 1.1, 1.2, 1.3, 1.4, 1.5, 2.5, 5.1, 5.2, 5.3, 5.4_

- [x] 7. Remove dead code and improve code documentation


  - Remove the unused WorksheetList2() function
  - Remove all commented-out code blocks
  - Add function header comments describing purpose, parameters, and return values
  - Add inline comments explaining the cell mapping and data flow
  - Document the worksheet structure assumptions in comments
  - _Requirements: 4.1, 4.2, 4.3, 4.4, 4.5_

- [x] 8. Optimize performance by eliminating unnecessary operations



  - Remove all worksheet Select and Activate calls (use direct references)
  - Remove the loop that searches for Dashboard sheet (use direct index 1)
  - Eliminate redundant string conversions (CStr calls where not needed)
  - Remove the tag1 and tag2 boolean flags (no longer needed with refactored code)
  - _Requirements: 2.1, 2.5_

- [ ]* 9. Create test scenarios documentation
  - Document test cases for normal operation (1st, 15th, last day of each month)
  - Document edge case tests (Feb 28/29, months with 30/31 days)
  - Document expected results for each test scenario
  - Create a simple test log template for manual testing
  - _Requirements: 1.1, 1.2, 1.3, 1.4, 1.5, 2.1, 2.2, 2.3, 2.4, 2.5, 3.1, 3.2, 3.3, 3.4, 3.5_

- [ ]* 10. Add optional debug mode for troubleshooting
  - Create a module-level constant DEBUG_MODE (set to False by default)
  - Wrap all MsgBox statements in If DEBUG_MODE Then conditions
  - Add optional logging to Immediate window using Debug.Print
  - Document how to enable debug mode in code comments
  - _Requirements: 5.1, 5.2, 5.3, 5.4, 5.5_
