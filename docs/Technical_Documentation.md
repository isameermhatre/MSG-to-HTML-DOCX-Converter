# MSG Converter – Technical Documentation

## 1. Project Overview

MSG Converter is a Python-based application designed to process Microsoft Outlook `.msg` files and generate HTML and DOCX documents.

The application also includes language identification and file organization functionality.

## 2. Programming Language

- Python

## 3. Python Libraries

The project uses the following third-party libraries:

| Library | Purpose |
|---|---|
| extract-msg | Extracts information from Outlook MSG files. |
| langdetect | Helps identify the language of text. |
| python-docx | Creates DOCX documents. |
| PyInstaller | Packages the Python application into a Windows executable. |

Note: PyInstaller is used for packaging and may not be required to run the Python script.

## 4. Standard Python Modules

The application may also use built-in Python modules for tasks such as:

- File and folder management.
- Text processing.
- Regular expressions.
- CSV report generation.
- HTML parsing.
- Date and time operations.

## 5. File Processing Workflow

The intended processing workflow is:

1. Read the input MSG files.
2. Extract email content.
3. Identify the target language where possible.
4. Organize files into the appropriate language folders.
5. Place unidentified files in `Manual_Sort`.
6. Generate HTML and DOCX output files.
7. Record processing results where reporting is implemented.

The exact processing sequence depends on the final Python implementation.

## 6. Locale Handling

The application must preserve regional language distinctions.

Examples:

- `es-ES` – Spanish (Spain)
- `es-419` – Spanish (Latin America)
- `zh-CN` – Chinese (Simplified)
- `zh-TW` – Chinese (Traditional)

These locale folders must remain separate.

## 7. Manual Sorting

Files that cannot be confidently identified should be kept in the `Manual_Sort` folder rather than being automatically assigned to `en-US`.

## 8. Windows Executable Packaging

PyInstaller can be used to package the Python script into a standalone executable.

Build command:

`python -m PyInstaller --clean --onefile --name MSG_Converter MSG_Converter.py`

The generated executable is normally available in:

`dist/MSG_Converter.exe`

## 9. Project Maintenance

Recommended maintenance practices:

- Keep Python dependencies documented in `requirements.txt`.
- Record important changes in `CHANGELOG.md`.
- Update the README whenever project functionality changes.
- Test the Python script after making code changes.
- Test the generated executable before distributing it.
- Avoid committing confidential email files or customer information to GitHub.

## 10. Version Control

GitHub is used to maintain the project source code and documentation.

Project documentation includes:

- `README.md`
- `CHANGELOG.md`
- `requirements.txt`
- `.gitignore`
- `Installation_Guide.md`
- `User_Guide.md`
- `Technical_Documentation.md`
- `Troubleshooting.md`