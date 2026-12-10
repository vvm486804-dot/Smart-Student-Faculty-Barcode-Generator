STUDENT & FACULTY BARCODE SYSTEM — SETUP GUIDE
================================================

FEATURES
- Imports student and faculty records from Excel (.xlsx/.xls) or CSV.
- Supports student departments/branches: CSE, IS, AIML and EC.
- Supports faculty records using Faculty ID, Staff ID or Employee ID.
- Assigns each person a unique code: STU-<ID> for students and FAC-<ID> for faculty.
- Generates Code 128 barcodes that encode ONLY the unique code (no repeated USN text under the bars).
- Generates and downloads individual or all barcodes in a ZIP.
- Scans using a USB barcode scanner or device camera and displays all imported details.

IMPORT FILE FORMAT
------------------
For students, include a column named USN and a Branch/Department column.
Use CSE, IS, AIML or EC in the Branch column as appropriate.

For faculty, include a Faculty ID, Staff ID or Employee ID column.
A Person Type column with the value Faculty is recommended.
For student rows, set Person Type to Student if you include that column.

Useful optional columns: Name, Section, Semester, Year, Email ID, Phone,
Designation and Department. All columns are retained and shown after scanning.
The included student_template.xlsx has example Student Template and Faculty Template sheets.

1. INSTALL PYTHON
Install Python 3.10 or newer from https://www.python.org/downloads/
During Windows installation, tick "Add Python to PATH".

2. OPEN THIS FOLDER IN VS CODE
Open Terminal in the project folder and run:

    py -m venv venv
    venv\Scripts\activate
    pip install -r requirements.txt

3. START THE APPLICATION
    py app.py

Open http://127.0.0.1:5000 in your browser.

4. IMPORT RECORDS
- Choose the student or faculty Excel/CSV file.
- Click Import / Update Records.
- Existing IDs are updated rather than duplicated.
- Student records are classified as Student; faculty records as Faculty.
  Add a Person Type column to your file for reliable classification.

5. GENERATE AND DOWNLOAD BARCODES
- Enter a USN, Faculty ID or generated unique code in the Generate section.
- The page displays the unique code once and the barcode image contains only bars.
- Download the PNG, or use Download all student & faculty barcodes (ZIP).

6. SCANNING
- Click the scan input and scan the barcode using a USB scanner, or use the camera scanner.
- The scanned unique code retrieves the corresponding student/faculty record.

DATABASE NOTE
- Existing student records are preserved. On first run, the app adds unique-code and
  person-type fields to the existing database and assigns STU- codes to old records.
- Keep students.db backed up to retain records and scan history.
- This app runs locally. For use across multiple computers, deploy to a secure server
  and configure access controls and HTTPS.


EXCEL IMPORT (STUDENTS + FACULTY)
--------------------------------
Use project_teams_with_gmail_demo_ids.xlsx. It contains two worksheets:
1. Students - the supplied student data and the original columns:
   USN, Name, Section, Branch, Year, Email ID.
2. Faculty - fill one row per faculty member using:
   Faculty ID, Name, Department, Designation, Email ID.

Upload this single workbook using the Excel upload option in the website.
The application reads BOTH worksheets. Student unique codes are generated as
STU-<USN>, and faculty unique codes as FAC-<Faculty ID>. Each person receives
one barcode based on that unique code. Faculty rows are intentionally blank
because no faculty records were supplied.
