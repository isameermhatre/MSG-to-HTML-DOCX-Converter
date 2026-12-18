# MSG Converter – User Guide

## 1. Overview

MSG Converter is a Python-based utility designed to process Microsoft Outlook `.msg` email files and generate HTML and DOCX documents.

It also supports organizing email files into language-specific folders, depending on the language identification and sorting logic implemented in the application.

## 2. Before You Start

Ensure that:

- MSG Converter is installed or the standalone executable is available.
- Your input `.msg` files are accessible.
- You have permission to process the email files.
- The required output location is available.

## 3. Running MSG Converter

### Option A: Using the Python Script

1. Open the project folder.
2. Open Command Prompt in that folder.
3. Run the following command:

   `python MSG_Converter.py`

4. Follow the instructions displayed by the application.

### Option B: Using the Windows Executable

1. Open the folder containing `MSG_Converter.exe`.
2. Double-click the executable.
3. Follow the instructions displayed by the application.

## 4. Language-Based File Organization

The application is designed to organize files into their respective language folders based on its language identification and sorting logic.

Important locale distinctions must be maintained:

| Locale | Description |
|---|---|
| es-ES | Spanish – Spain |
| es-419 | Spanish – Latin America |
| zh-CN | Chinese – Simplified |
| zh-TW | Chinese – Traditional |

These locale folders must remain separate and must not be merged.

## 5. Manual Sorting

Files that cannot be confidently assigned to a supported language should be placed in the `Manual_Sort` folder.

Review these files manually and move them to the correct language folder when their language is confirmed.

Unsorted files should not be automatically placed in `en-US`.

## 6. Generated Files

The converter is intended to generate:

- HTML files
- DOCX files

The actual output folders and file naming conventions depend on the application configuration.

## 7. Important Recommendations

- Keep the original MSG files until the conversion results have been checked.
- Review generated HTML and DOCX files for formatting and content accuracy.
- Check language-folder assignments before delivering files.
- Pay special attention to regional locale distinctions.
- Review the `Manual_Sort` folder separately.
- Do not upload confidential email files or customer data to the GitHub repository.

## 8. Troubleshooting

If the application does not run or a file is not converted:

1. Check that the input file is a valid Outlook MSG file.
2. Confirm that the required dependencies are installed when running the Python script.
3. Check whether the file was placed in `Manual_Sort`.
4. Review any error messages displayed by the application.
5. Refer to `Troubleshooting.md` for additional help.

## 9. Documentation

For more information, refer to:

- `Installation_Guide.md` – Installation and setup.
- `Technical_Documentation.md` – Application structure and technical details.
- `Troubleshooting.md` – Common issues and solutions.
- `CHANGELOG.md` – Project updates and changes.