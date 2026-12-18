# MSG Converter – Troubleshooting Guide

## 1. Overview

This guide explains how to identify and resolve common issues while using MSG Converter.

## 2. Python Is Not Recognized

**Problem:** Command Prompt displays an error saying Python is not recognized.

**Solution:**
1. Check whether Python is installed.
2. Open Command Prompt.
3. Run `python --version`.
4. If Python is installed but not recognized, check your Python PATH configuration.

## 3. Missing Python Libraries

**Problem:** The application displays an error about a missing module.

**Solution:**
1. Open Command Prompt in the project folder.
2. Run:

   `python -m pip install -r requirements.txt`

3. Run the application again.

## 4. MSG File Cannot Be Processed

**Problem:** An MSG file fails during processing.

**Possible reasons:**
- The file is damaged or incomplete.
- The file is not a valid Outlook MSG file.
- The application cannot access the file.

**Solution:**
1. Check whether the original MSG file opens correctly.
2. Make sure the file is accessible.
3. Try processing another MSG file.
4. Review any error message displayed by the application.

## 5. File Placed in Manual_Sort

**Problem:** A file is placed in the `Manual_Sort` folder.

**Possible reason:**

The application could not confidently identify the target language.

**Solution:**
1. Open the `Manual_Sort` folder.
2. Review the file content.
3. Identify the correct language and locale.
4. Move the file to the appropriate language folder after verification.

Unidentified files should not be automatically assigned to `en-US`.

## 6. Incorrect Language Folder

**Problem:** A file is placed in an unexpected language folder.

**Solution:**
1. Check the language of the email content.
2. Verify the correct locale.
3. Review the language identification result.
4. Correct the folder assignment manually when necessary.

Remember to keep regional locales separate, such as `es-ES` and `es-419`, or `zh-CN` and `zh-TW`.

## 7. HTML or DOCX File Not Generated

**Problem:** The expected output file is missing.

**Solution:**
1. Check whether the input MSG file was processed successfully.
2. Review any application error messages.
3. Check the configured output location.
4. Confirm that the application has permission to create files in that location.

## 8. Windows Executable Does Not Start

**Problem:** `MSG_Converter.exe` does not open.

**Solution:**
1. Check whether the executable was generated successfully.
2. Try running it from Command Prompt to view any error messages.
3. Check whether your organization's security software has blocked it.
4. Contact your IT team if a security restriction is involved.

Do not disable company security controls to run the application.

## 9. Reporting or Log Issues

If the application supports reports or logs, check the generated files for processing errors.

Keep a copy of relevant error messages when reporting an issue.

## 10. Further Support

When reporting a problem, provide:

- The error message.
- The type of input file.
- The affected language folder.
- The steps taken before the issue occurred.

Do not share confidential email content or customer information when reporting issues.