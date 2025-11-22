# HR Document Generator

A Streamlit application that helps HR teams automatically generate documents from templates by filling in employee and company details.

## Features

- 📄 **Three Template Options**: Employment Agreement, Internship Agreement, and Probationary Agreement
- ✏️ **Easy Form Filling**: User-friendly interface to input all required details
- 🔄 **Automatic Placeholder Replacement**: Automatically replaces placeholders in templates with provided information
- 📥 **Instant Download**: Generate and download customized documents instantly
- 👀 **Template Preview**: Preview template structure before filling

## Installation

1. Install the required dependencies:
```bash
pip install -r requirements.txt
```

## Usage

1. Run the Streamlit app:
```bash
streamlit run app.py
```

2. The app will open in your default web browser (usually at `http://localhost:8501`)

3. Select a template from the sidebar

4. Fill in the required information:
   - Employee Information (Name, ID, Position, Department, etc.)
   - Company Information (Name, Address, Date)
   - Template-specific fields (varies by template)

5. Click "Generate Document" to create your customized document

6. Download the generated document using the download button

## Template Files

Make sure the following template files are in the same directory as `app.py`:
- `Employement agreement Final.docx`
- `Internship agreement form.docx`
- `Probationary Agreement.docx`

## Placeholder Format

The app supports multiple placeholder formats in your templates:
- `{Field Name}` (e.g., `{Employee Name}`)
- `{FIELD_NAME}` (e.g., `{EMPLOYEE_NAME}`)
- `[Field Name]` (e.g., `[Employee Name]`)

If your templates use different placeholder formats, you may need to adjust the `replacements` dictionary in `app.py`.

## Requirements

- Python 3.7+
- streamlit
- python-docx

