# Excel VBA – Automated Certificate Generator

## Project Overview

This project automates the generation of individual PDF certificates using Excel VBA and Microsoft Word.

The solution reads candidate information from an Excel spreadsheet, replaces predefined placeholders in a Word certificate template, and generates a separate PDF certificate for each candidate.

The PDF files are automatically named using the Candidate ID.

## Project Objectives

- Automate certificate generation for multiple candidates.
- Reduce repetitive manual work.
- Minimize errors when entering candidate information.
- Generate individual PDF certificates.
- Save all generated certificates in a user selected folder.

## Technologies Used

- Microsoft Excel
- Excel VBA (Visual Basic for Applications)
- Microsoft Word
- PDF Export Automation
- File and Folder Selection Dialogs

## Input Data Structure

The Excel workbook contains the following columns:

| Column | Field |
| A | Candidate ID |
| B | Candidate Name |
| C | Date |
| D | Certificate ID |

## Word Certificate Template

The Word document contains three predefined placeholders:

- `<<CANDIDATE NAME>>`
- `<<DATE>>`
- `<<CERTIFICATE ID>>`

The VBA macro replaces these placeholders with the corresponding candidate information.

## How It Works

1. Run the VBA macro from Excel.
2. Select the Word certificate template.
3. Select the destination folder for PDF files.
4. The macro reads candidate information from Excel.
5. The macro replaces the placeholders in the Word template.
6. A separate PDF certificate is generated for each candidate.
7. Each PDF is saved using the Candidate ID.

## Sample Output

Generated PDF filenames:

- `1_Certificate.pdf`
- `2_Certificate.pdf`
- `3_Certificate.pdf`

## How to Run the Project

1. Download or clone this repository.
2. Open the Excel macro-enabled workbook, or import the `.bas` module into an Excel workbook.
3. Ensure Microsoft Word is installed.
4. Open the VBA editor using `ALT + F11`.
5. Import `Generate_Certificates.bas` if necessary.
6. Run `Generate_Candidate_Certificates`.
7. Select the Word template and destination folder.
8. Check the generated PDF certificates.

## Requirements

- Windows operating system
- Microsoft Excel with VBA support
- Microsoft Word installed
- Macro execution enabled

## Learning Outcomes

This project demonstrates practical skills in:

- Excel VBA programming
- Microsoft Office automation
- Word document manipulation
- Dynamic data replacement
- PDF generation
- File handling and automation
- Process improvement

## Author

Created as a practical automation project to demonstrate Excel VBA and Microsoft Office automation skills.
