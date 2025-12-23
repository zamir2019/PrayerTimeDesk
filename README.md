# Prayer Times Dashboard

A Microsoft Excel VBA application that displays Islamic prayer times on a centralized dashboard, automatically retrieving data from monthly worksheets based on the current date.

## Overview

This Excel workbook provides a dynamic prayer times dashboard that:
- Displays current date and time
- Shows all seven daily prayer times for the current date
- Automatically retrieves prayer time data from monthly worksheets
- Updates in real-time when the "Show" button is clicked

## Features

- **Real-time Display**: Shows current date, time, and prayer times
- **Monthly Data Organization**: Prayer times stored in separate worksheets for each month
- **Automatic Date Detection**: Automatically finds today's prayer times
- **Bilingual Headers**: Supports both English and Urdu headers in monthly sheets
- **Error Handling**: Comprehensive error handling with user-friendly messages

## Worksheet Structure

### Dashboard (Sheet 1)
- **Date/Time Display**: Cells D4-D9 show day, month, year, hour, minute, second
- **Full DateTime**: Cell E11 displays formatted date and time
- **Prayer Times**: Cells E12-E18 display the seven prayer times in order:
  - E12: Subah Sadiq (Dawn)
  - E13: Sun Rising
  - E14: Zawal
  - E15: Zohar (Noon)
  - E16: Asar (Afternoon)
  - E17: Maghrib (Sunset)
  - E18: Esha (Night)

### Monthly Sheets (Sheets 2-13)
- **Jan through Dec**: One sheet per month
- **Row 1**: English headers
- **Row 2**: Urdu headers  
- **Row 3+**: Daily prayer time data
- **Columns A-G**: Prayer times (Esha, Maghrib, Asar, Zohar, Zawal, Sun rising, Subah Sadiq)
- **Column H**: Date (day number)

## Usage

1. Open the Excel workbook (`Doc1.xlsm`)
2. Navigate to the Dashboard sheet
3. Click the "Show" button to update with current prayer times
4. The dashboard will automatically display today's prayer times

## Technical Details

### VBA Module: mMain1
- **Main Function**: `dShow()` - Entry point triggered by the Show button
- **Date/Time Handling**: `GetCurrentDateTime()` - Extracts current date/time components
- **Data Retrieval**: `GetPrayerTimesForDate()` - Fetches prayer times from monthly sheets
- **Display Update**: `UpdateDashboard()` - Updates dashboard with current data

### Error Handling
The application includes comprehensive error handling for:
- Invalid date ranges
- Missing worksheet data
- Empty prayer time cells
- Sheet access errors

## File Structure

```
├── Doc1.xlsm           # Main Excel workbook with prayer times data
├── mMain1.bas          # VBA module source code
├── DashboardView.PNG   # Screenshot of the dashboard interface
└── README.md           # This documentation file
```

## Requirements

- Microsoft Excel with VBA support enabled
- Macro security settings configured to allow VBA execution

## Installation

1. Download the `Doc1.xlsm` file
2. Open in Microsoft Excel
3. Enable macros when prompted
4. The dashboard is ready to use

## Data Format

Prayer times in monthly sheets should be formatted as text (e.g., "6-37" for 6:37 AM) to preserve the original display format.

## Contributing

When adding or modifying prayer time data:
1. Ensure monthly sheets follow the established structure
2. Maintain both English and Urdu headers
3. Use consistent time formatting across all sheets
4. Test the dashboard after making changes

## License

This project is provided as-is for Islamic community use.