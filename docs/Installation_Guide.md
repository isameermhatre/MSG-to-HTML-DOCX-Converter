# MSG Converter – Installation Guide

## 1. Overview

This guide explains how to set up and run MSG Converter using Python or the standalone Windows executable.

## 2. System Requirements

- Operating System: Windows 10 or Windows 11
- Python: 3.x (tested with Python 3.13.14)
- Internet connection for initial dependency installation
- Microsoft Outlook MSG files for processing

## 3. Python Installation

1. Install Python.
2. Verify the installation using:

   `python --version`

3. Install the required dependencies:

   `python -m pip install -r requirements.txt`

## 4. Running the Python Script

1. Open the project folder.
2. Open Command Prompt in the project folder.
3. Execute:

   `python MSG_Converter.py`

## 5. Building the Windows Executable

Install PyInstaller:

`python -m pip install pyinstaller`

Verify installation:

`python -m PyInstaller --version`

Build the executable:

`python -m PyInstaller --clean --onefile --name MSG_Converter MSG_Converter.py`

## 6. Executable Location

After a successful build, the executable will be available at:

`dist/MSG_Converter.exe`

## 7. Important Notes

- Keep the required input and configuration files accessible.
- Test the executable before distributing it.
- Do not include confidential email data in the GitHub repository.
- Company security policies may apply to executable files.

## 8. Tested Environment

- Python: 3.13.14
- PyInstaller: 6.22.3
- Platform: Windows

