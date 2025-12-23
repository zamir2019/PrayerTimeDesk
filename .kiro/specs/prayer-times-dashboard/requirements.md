# Requirements Document

## Introduction

The Prayer Times Dashboard is an Excel-based application that displays Islamic prayer times for the current date. The system maintains prayer time data for all 12 months in separate worksheets and provides a centralized dashboard that automatically retrieves and displays the prayer times for today's date when the user presses a "Show" button.

## Glossary

- **Dashboard**: The main worksheet (Sheet 1) that displays current date/time and today's prayer times
- **Month Sheets**: Twelve worksheets (Jan through Dec) containing prayer time data for each day of the respective month
- **Prayer Times**: Seven daily Islamic prayer times - Esha, Maghrib, Asar, Zohar, Zawal, Sun rising, and Subah Sadiq
- **Show Function**: The VBA macro (dShow) that retrieves current date/time and displays corresponding prayer times
- **Date Components**: Day, Month, Year, Hour, Minute, and Second values extracted from system datetime

## Requirements

### Requirement 1

**User Story:** As a user, I want to press a "Show" button on the Dashboard to see today's prayer times, so that I can quickly know the current prayer schedule without manually searching through monthly sheets.

#### Acceptance Criteria

1. WHEN the user presses the Show button, THE Show Function SHALL retrieve the current system date and time
2. WHEN the user presses the Show button, THE Show Function SHALL extract day, month, year, hour, minute, and second components from the current datetime
3. WHEN the user presses the Show button, THE Dashboard SHALL display the extracted date and time components in cells D4 through D9
4. WHEN the current datetime is retrieved, THE Show Function SHALL identify the corresponding Month Sheet based on the current month number
5. WHEN the Month Sheet is identified, THE Show Function SHALL retrieve all seven prayer times for the current day from that sheet

### Requirement 2

**User Story:** As a user, I want the Dashboard to automatically display prayer times from the correct month and day, so that I always see accurate information without manual intervention.

#### Acceptance Criteria

1. THE Show Function SHALL map the current month number (1-12) to the corresponding Month Sheet (Jan-Dec) using the sheet index formula (month + 1)
2. WHEN accessing a Month Sheet, THE Show Function SHALL locate the prayer time data row using the current day number plus an offset of 2
3. THE Show Function SHALL read seven prayer time values from columns A through G (Esha, Maghrib, Asar, Zohar, Zawal, Sun rising, Subah Sadiq) in the identified row
4. THE Show Function SHALL store the retrieved prayer times in a temporary array for transfer to the Dashboard
5. WHEN prayer times are retrieved, THE Show Function SHALL navigate back to the Dashboard worksheet

### Requirement 3

**User Story:** As a user, I want the prayer times displayed in a consistent format on the Dashboard, so that I can easily read and understand the schedule.

#### Acceptance Criteria

1. THE Show Function SHALL write the seven prayer time values to Dashboard cells E18 through E12 in reverse order (column 1 to 7 maps to rows 18 to 12)
2. THE Dashboard SHALL display prayer times in column E starting from row 12 through row 18
3. THE Dashboard SHALL maintain the prayer time labels in a fixed position for consistent user experience
4. WHEN displaying prayer times, THE Show Function SHALL convert all values to string format to ensure proper display
5. THE Dashboard SHALL preserve the time format (H-MM) as stored in the Month Sheets

### Requirement 4

**User Story:** As a developer maintaining the system, I want the Month Sheets to follow a consistent data structure, so that the Show Function can reliably retrieve prayer times for any month.

#### Acceptance Criteria

1. EVERY Month Sheet SHALL contain prayer time data starting from row 3 (row 1 for English headers, row 2 for Urdu headers, row 3+ for data)
2. EVERY Month Sheet SHALL store prayer times in seven columns (A through G) in the order: Esha, Maghrib, Asar, Zohar, Zawal, Sun rising, Subah Sadiq
3. EVERY Month Sheet SHALL store the date (day number) in column H
4. EVERY Month Sheet SHALL contain exactly as many data rows as there are days in that month (28-31 rows)
5. THE Month Sheets SHALL be positioned at worksheet indices 2 through 13 (Dashboard at index 1, Jan at index 2, Dec at index 13)

### Requirement 5

**User Story:** As a user, I want to receive feedback during the data retrieval process, so that I know the system is working correctly.

#### Acceptance Criteria

1. WHEN the Show Function identifies the correct Month Sheet, THE Show Function SHALL display a message box showing the sheet name
2. WHEN the Show Function retrieves each prayer time value, THE Show Function SHALL display a message box showing the retrieved value
3. WHEN the Show Function completes data transfer to the Dashboard, THE Show Function SHALL display a message box showing the Dashboard sheet name
4. THE Show Function SHALL provide visual confirmation at each major step of the data retrieval process
5. IF an error occurs during execution, THE Show Function SHALL allow Excel's default error handling to notify the user
