
import argparse
import html
import re
import sys
from pathlib import Path
from datetime import datetime

import extract_msg
from docx import Document


# ============================================================
# SETTINGS
# ============================================================

# Existing HTML/DOCX files will not be overwritten.
# If a filename already exists, the script creates (2), (3), etc.
OVERWRITE_EXISTING = False

# Folders to exclude from automatic processing.
EXCLUDED_FOLDERS = {"manual_sort"}


# ============================================================
# GENERAL HELPERS
# ============================================================

def decode_html(content):
    """Decode Outlook HTML content safely."""

    if content is None:
        return ""

    if isinstance(content, str):
        return content

    if isinstance(content, (bytes, bytearray)):
        for encoding in ("utf-8-sig", "utf-8", "cp1252"):
            try:
                return content.decode(encoding)
            except UnicodeDecodeError:
                continue

        return content.decode("utf-8", errors="replace")

    return str(content)


def safe_filename(subject):
    """Create a Windows-compatible filename."""

    filename = re.sub(r'[\\/:*?"<>|]', "_", str(subject or ""))

    filename = filename.strip().rstrip(".")

    if not filename:
        filename = "No subject available"

    reserved = {
        "CON", "PRN", "AUX", "NUL",
        *(f"COM{i}" for i in range(1, 10)),
        *(f"LPT{i}" for i in range(1, 10))
    }

    if filename.split(".")[0].upper() in reserved:
        filename = "_" + filename

    # Avoid excessively long filenames.
    return filename[:150].rstrip(" .")


def get_unique_output_path(folder, filename):
    """Return a path that does not overwrite an existing file."""

    original = Path(filename)

    if OVERWRITE_EXISTING:
        return folder / filename

    candidate = folder / filename

    if not candidate.exists():
        return candidate

    counter = 2

    while True:
        new_name = f"{original.stem} ({counter}){original.suffix}"
        candidate = folder / new_name

        if not candidate.exists():
            return candidate

        counter += 1


def format_sent_date(sent_date):
    """Format Outlook sent date."""

    if not sent_date:
        return ""

    if isinstance(sent_date, datetime):
        return sent_date.strftime("%A, %B %d, %Y %I:%M %p")

    return str(sent_date)


# ============================================================
# EMAIL METADATA
# ============================================================

def get_email_metadata(message):
    """Extract Outlook email header information."""

    return {
        "From": str(getattr(message, "sender", "") or ""),
        "Sent": format_sent_date(getattr(message, "date", "")),
        "To": str(getattr(message, "to", "") or ""),
        "Subject": str(getattr(message, "subject", "") or "")
    }


def create_email_header(metadata):
    """Generate Outlook-style email metadata HTML."""

    rows = []

    for label, value in metadata.items():
        safe_value = html.escape(str(value or ""))

        rows.append(f"""
        <tr>
            <td style="
                font-family: Arial, sans-serif;
                font-size: 13px;
                font-weight: bold;
                padding: 2px 10px 2px 5px;
                white-space: nowrap;
                vertical-align: top;
            ">{html.escape(label)}:</td>

            <td style="
                font-family: Arial, sans-serif;
                font-size: 13px;
                padding: 2px 5px;
                vertical-align: top;
                word-break: break-word;
            ">{safe_value}</td>
        </tr>
        """)

    return f"""
    <table cellpadding="0" cellspacing="0"
           style="
               width: 100%;
               border-collapse: collapse;
               margin-bottom: 25px;
               font-family: Arial, sans-serif;
           ">
        {''.join(rows)}
    </table>
    """


# ============================================================
# HTML GENERATION
# ============================================================

def add_header_to_html(content, metadata):
    """Insert the metadata header before the original email body."""

    header = create_email_header(metadata)

    if not content:
        content = "<p>No HTML email body found.</p>"

    # Existing HTML document with a body tag.
    body_match = re.search(
        r"<body\b[^>]*>",
        content,
        flags=re.IGNORECASE
    )

    if body_match:
        position = body_match.end()

        return (
            content[:position]
            + "\n"
            + header
            + "\n"
            + content[position:]
        )

    # Full HTML document without a body tag.
    html_match = re.search(
        r"<html\b[^>]*>",
        content,
        flags=re.IGNORECASE
    )

    if html_match:
        head_end = re.search(
            r"</head\s*>",
            content,
            flags=re.IGNORECASE
        )

        if head_end:
            position = head_end.end()

            content = (
                content[:position]
                + "\n<body>\n"
                + header
                + "\n"
                + content[position:]
            )
        else:
            position = html_match.end()

            content = (
                content[:position]
                + "\n<body>\n"
                + header
                + "\n"
                + content[position:]
            )

        # Add a closing body tag if one is missing.
        if not re.search(r"</body\s*>", content, re.IGNORECASE):
            html_end = re.search(
                r"</html\s*>",
                content,
                flags=re.IGNORECASE
            )

            if html_end:
                position = html_end.start()
                content = content[:position] + "\n</body>\n" + content[position:]
            else:
                content += "\n</body>"

        return content

    # HTML fragment: wrap it in a complete HTML document.
    return f"""<!DOCTYPE html>
<html>
<head>
<meta charset="UTF-8">
<title>Email</title>
</head>
<body>
{header}
{content}
</body>
</html>"""


def create_html(content, metadata, output_path):
    """Create HTML with metadata and original email body."""

    final_html = add_header_to_html(content, metadata)

    output_path.write_text(
        final_html,
        encoding="utf-8"
    )


# ============================================================
# DOCX GENERATION
# ============================================================

def create_docx(subject, output_path):
    """Create DOCX containing only the email subject."""

    document = Document()

    document.add_paragraph(
        subject or "No subject available"
    )

    document.save(output_path)


# ============================================================
# MSG PROCESSING
# ============================================================

def process_msg(msg_path):
    """Convert one MSG file into HTML and DOCX."""

    message = None

    try:
        print(f"\nProcessing: {msg_path.name}")

        message = extract_msg.Message(str(msg_path))

        subject = str(
            getattr(message, "subject", "") or "No subject available"
        )

        metadata = get_email_metadata(message)

        # Extract original HTML body.
        body_html = decode_html(
            getattr(message, "htmlBody", None)
        )

        # Fallback to plain text if HTML is unavailable.
        if not body_html:
            plain_body = str(
                getattr(message, "body", "") or ""
            )

            body_html = (
                "<pre>"
                + html.escape(plain_body)
                + "</pre>"
            )

        # HTML filename is based on the original MSG filename.
        html_filename = msg_path.stem + ".html"

        html_path = get_unique_output_path(
            msg_path.parent,
            html_filename
        )

        create_html(
            body_html,
            metadata,
            html_path
        )

        # DOCX filename is based on the email subject.
        docx_filename = safe_filename(subject) + ".docx"

        docx_path = get_unique_output_path(
            msg_path.parent,
            docx_filename
        )

        create_docx(
            subject,
            docx_path
        )

        print(f"HTML created: {html_path.name}")
        print(f"DOCX created: {docx_path.name}")

        return True

    except Exception as error:
        print(f"ERROR processing {msg_path.name}: {error}")
        return False

    finally:
        if message is not None:
            try:
                message.close()
            except Exception:
                pass


# ============================================================
# LANGUAGE FOLDER DISCOVERY
# ============================================================

def find_language_folders(root_folder):
    """
    If the selected folder itself contains MSG files,
    process it as one folder.

    Otherwise, process its immediate subfolders containing MSG files.
    """

    direct_msg_files = [
        file for file in root_folder.iterdir()
        if file.is_file() and file.suffix.lower() == ".msg"
    ]

    if direct_msg_files:
        return [root_folder]

    language_folders = []

    for folder in sorted(
        root_folder.iterdir(),
        key=lambda path: path.name.lower()
    ):
        if not folder.is_dir():
            continue

        if folder.name.lower() in EXCLUDED_FOLDERS:
            print(f"Skipping excluded folder: {folder.name}")
            continue

        has_msg_files = any(
            file.is_file() and file.suffix.lower() == ".msg"
            for file in folder.iterdir()
        )

        if has_msg_files:
            language_folders.append(folder)

    return language_folders


# ============================================================
# MAIN
# ============================================================

def main():

    parser = argparse.ArgumentParser(
        description="Convert MSG files into HTML and DOCX across language folders."
    )

    parser.add_argument(
        "folder",
        nargs="?",
        default=".",
        help="Parent folder containing language folders, or one language folder."
    )

    args = parser.parse_args()

    root_folder = Path(
        args.folder
    ).expanduser().resolve()

    if not root_folder.exists() or not root_folder.is_dir():
        print(f"Invalid folder: {root_folder}")
        sys.exit(1)

    language_folders = find_language_folders(root_folder)

    if not language_folders:
        print("No language folders containing MSG files were found.")
        return

    print("\nOUTLOOK MSG CONVERTER - VERSION 4")
    print("=" * 55)
    print(f"Root folder: {root_folder}")
    print(f"Language folders found: {len(language_folders)}")
    print(f"Overwrite existing files: {OVERWRITE_EXISTING}")
    print("=" * 55)

    total_files = 0
    total_success = 0
    total_failed = 0

    for language_folder in language_folders:

        msg_files = sorted(
            [
                file for file in language_folder.iterdir()
                if file.is_file() and file.suffix.lower() == ".msg"
            ],
            key=lambda path: path.name.lower()
        )

        if not msg_files:
            continue

        print(f"\n\nLANGUAGE FOLDER: {language_folder.name}")
        print("-" * 55)
        print(f"MSG files found: {len(msg_files)}")

        folder_success = 0
        folder_failed = 0

        for msg_file in msg_files:

            if process_msg(msg_file):
                folder_success += 1
            else:
                folder_failed += 1

        total_files += len(msg_files)
        total_success += folder_success
        total_failed += folder_failed

        print(f"\nFolder summary: {language_folder.name}")
        print(f"Successful: {folder_success}")
        print(f"Failed: {folder_failed}")

    print("\n\nFINAL CONVERSION SUMMARY")
    print("=" * 55)
    print(f"Language folders processed: {len(language_folders)}")
    print(f"Total MSG files: {total_files}")
    print(f"Successful conversions: {total_success}")
    print(f"Failed conversions: {total_failed}")
    print("=" * 55)

    print("\nConversion completed.")


if __name__ == "__main__":
    main()
