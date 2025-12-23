# Contributing to Prayer Times Dashboard

Thank you for your interest in contributing to the Prayer Times Dashboard project! This document provides guidelines for contributing to this Islamic prayer times application.

## How to Contribute

### Reporting Issues
- Use the GitHub Issues tab to report bugs or suggest features
- Provide clear descriptions of the problem or enhancement
- Include steps to reproduce any bugs
- Mention your Excel version and operating system

### Code Contributions

#### VBA Code Guidelines
- Follow the existing code structure and naming conventions
- Add comprehensive comments for new functions
- Include error handling for all new functionality
- Test thoroughly with different date ranges and edge cases

#### Data Contributions
- Ensure prayer time accuracy for your location
- Follow the established worksheet structure
- Maintain both English and Urdu headers
- Use consistent time formatting (e.g., "6-37" format)

### Pull Request Process

1. Fork the repository
2. Create a feature branch (`git checkout -b feature/prayer-times-enhancement`)
3. Make your changes
4. Test the Excel workbook thoroughly
5. Commit your changes (`git commit -m 'Add prayer times for new location'`)
6. Push to the branch (`git push origin feature/prayer-times-enhancement`)
7. Open a Pull Request

### Code Standards

#### VBA Coding Standards
- Use `Option Explicit` at the top of all modules
- Declare all variables with appropriate data types
- Use meaningful variable and function names
- Include function headers with purpose, parameters, and return values
- Handle errors gracefully with user-friendly messages

#### Documentation Standards
- Update README.md for any new features
- Add entries to CHANGELOG.md for all changes
- Include inline comments for complex logic
- Document any new worksheet structures or cell mappings

### Testing Guidelines

Before submitting contributions:
1. Test with current date and various historical dates
2. Verify all monthly sheets work correctly
3. Check error handling with invalid inputs
4. Ensure the dashboard updates properly
5. Test with different Excel versions if possible

### Islamic Guidelines

When contributing prayer time data:
- Ensure times are calculated according to proper Islamic methods
- Verify accuracy with local Islamic authorities when possible
- Respect the religious significance of accurate prayer times
- Consider different calculation methods for different regions

### Community Guidelines

- Be respectful and constructive in all interactions
- Help others learn VBA and Excel development
- Share knowledge about Islamic prayer time calculations
- Maintain the spiritual purpose of this application

## Development Setup

1. Clone the repository
2. Open `Doc1.xlsm` in Microsoft Excel
3. Enable macros and VBA development
4. Access the VBA editor (Alt+F11) to view/edit code
5. Test changes using the Dashboard interface

## Questions?

Feel free to open an issue for any questions about contributing to this project. We appreciate your help in making this tool better for the Islamic community.