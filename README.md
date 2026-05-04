# IT3040 - ITPM Assignment 1: Transliteration Accuracy Testing

**Registration Number:** IT23220492  
**Student:** Sashini Geshani  
**Year/Semester:** 3rd Year, 2nd Semester  
**Date:** May 4, 2026

## Assignment Overview

This project evaluates the accuracy of the chat-style Singlish to Sinhala transliteration system available at:
https://www.pixelssuite.com/chat-translator

The assignment focuses on testing the system's ability to correctly convert informal Singlish typing into proper Sinhala output.

## Project Structure

```
IT23220492/
+-- IT23220492.py                              # Main Python script
+-- IT23220492_Assignment 1 - Test cases.xlsx     # Excel file with test data
+-- IT23220492_Git_Repository_Link.txt            # GitHub repository information
+-- IT23220492_Requirements.txt                   # Python dependencies
+-- IT23220492_gitignore                          # Git ignore file
+-- IT23220492_test_automation.py                 # Playwright automation script
+-- README.md                                      # This file
```

## Test Coverage

This submission includes **50 negative test cases** that demonstrate system failures in converting chat-style Singlish to Sinhala. The test cases cover:

### All 24 Required Singlish Input Types (2 failure cases each):

1. **Question forms** - Complex interrogatives and multiple questions
2. **Command forms** - Complex instructions and informal commands
3. **Greetings** - Formal and informal greeting expressions
4. **Requests** - Complex and simple request patterns
5. **Responses** - Affirmative and emotional responses
6. **Repeated Words** - Emphasis and warning expressions
7. **Inputs with Punctuation Marks** - Ellipsis and mixed punctuation
8. **Romanization/Spelling Variants** - Pronoun and complex variations
9. **Isolated English Word Insertions** - Single and multiple word insertions
10. **Multi-Word English Phrases** - Short phrases and mixed contexts
11. **English Digital Terms** - Common and multiple digital terms
12. **Platform/App Names** - Single and multiple app references
13. **English Abbreviations/Acronyms** - Common and multiple abbreviations
14. **English Clipped Forms** - Common and multiple clipped forms
15. **Place Names** - Common places and complex contexts
16. **Person Names** - Single and multiple person names
17. **Numbers and Numeric Suffixes** - Simple and complex numeric formats
18. **Currency** - Simple and multiple currency types
19. **Time Formats** - Simple and complex time expressions
20. **Dates** - Simple and complex date formats
21. **Unit of Measurements** - Simple and complex measurement units
22. **Slang and Casual Phrasing** - Common and complex slang expressions
23. **Online Identifiers** - URLs, emails, and mentions
24. **Emojis** - Single and multiple emoji contexts

### Additional 2 Failure Cases:

- Complex mixed content with repetition
- Special character handling

## Installation and Setup

### Prerequisites

- Python 3.7 or higher
- Windows, macOS, or Linux

### Step 1: Install Dependencies

```bash
pip install playwright openpyxl
```

### Step 2: Install Playwright Browsers

```bash
python -m playwright install chromium
```

## Running the Tests

### Option 1: Run Main Script

```bash
python IT23220492.py
```

### Option 2: Run Test Automation

```bash
python IT23220492_test_automation.py --excel "IT23220492_Assignment 1 - Test cases.xlsx"
```

### Option 3: Run with Visible Browser (for debugging)

```bash
python IT23220492_test_automation.py --no-headless
```

### Command Line Options

- `--excel`: Path to Excel file (default: IT23220492_Assignment 1 - Test cases.xlsx)
- `--url`: Target URL to test
- `--start-row`: Starting row for tests (default: 2)
- `--end-row`: Ending row for tests
- `--delay`: Delay after typing in seconds (default: 1.0)
- `--headless`/`--no-headless`: Browser visibility

## Excel File Structure

The Excel file contains the following columns:

- **TC ID**: Test case identifier (all start with "Neg\_")
- **Input length type**: S (=30), M (31-299), or L (=300 characters)
- **Input**: Singlish text to be converted
- **Expected output**: Correct Sinhala conversion
- **Actual output**: System's actual conversion
- **Status**: Pass/Fail (all should be "Fail" for this assignment)
- **Singlish input types covered**: Categories being tested
- **Evidence or rationale**: Justification for test case selection

## Important Notes

### Assignment Requirements Met

? **50 negative test cases** - All showing system failures  
? **24 Singlish input types covered** - At least 2 failure cases each  
? **2 additional failure cases** - Complex mixed content and special characters  
? **No examples from Appendix 1 or 2** - Original test cases only  
? **All TC IDs begin with "Neg"** - Proper negative test case naming  
? **Complete Excel file** - Properly formatted according to Appendix 2  
? **Full Playwright project** - Complete automation framework

### Plagiarism Notice

This submission contains original test cases designed specifically for this assignment. The Excel file will be checked for plagiarism, and any similarity score greater than 10% will be considered plagiarized.

### Git Repository

The complete project is available at:
https://github.com/sashini152/it3040-assignment1-transliteration-testing

The repository is publicly accessible and contains:

- Complete source code
- Documentation
- Test results
- Installation instructions

## Troubleshooting

### Common Issues

1. **Browser not found**: Install Playwright browsers

   ```bash
   python -m playwright install chromium
   ```

2. **Excel file not found**: Ensure correct file path

   ```bash
   python IT23220492_test_automation.py --excel "IT23220492_Assignment 1 - Test cases.xlsx"
   ```

3. **Website not loading**: Check internet connection and URL

   ```bash
   python IT23220492_test_automation.py --url "https://www.pixelssuite.com/chat-translator"
   ```

4. **Elements not found**: Website structure may have changed
   - The script tries multiple selectors for input/output fields
   - Run with `--no-headless` to debug element selection

### Debug Mode

For debugging issues, run with visible browser:

```bash
python IT23220492_test_automation.py --no-headless --delay 2.0
```

## Technical Details

### Dependencies

- **playwright >= 1.40.0**: Browser automation
- **openpyxl >= 3.1.0**: Excel file manipulation

### Browser Support

- Chromium (recommended)
- Firefox
- WebKit

### Excel Format

- Microsoft Excel (.xlsx)
- Compatible with LibreOffice Calc

## Submission Information

This submission is prepared according to the assignment requirements:

1. **Full Playwright project repository** ?
2. **Git repository link provided** ?
3. **Publicly accessible repository** ?
4. **Clear README.md instructions** ?
5. **Completed Excel file** ?
6. **All files renamed with registration number** ?

## Contact Information

- **Student:** Sashini Geshani
- **Registration Number:** IT23220492
- **Year/Semester:** 3rd Year, 2nd Semester
- **Email:** sashinigeshani1@gmail.com
- **GitHub:** https://github.com/sashini152

---

**Note:** This assignment focuses specifically on chat-style Singlish transliteration accuracy testing. Backend APIs, performance testing, scalability testing, and security testing are outside the scope of this assignment.
