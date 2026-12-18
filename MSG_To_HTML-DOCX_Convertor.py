
import argparse
import html
import re
import shutil
import sys
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox

import extract_msg
from docx import Document
from langdetect import detect_langs, DetectorFactory
from langdetect.lang_detect_exception import LangDetectException


# ============================================================
# SETTINGS
# ============================================================

MANUAL_SORT_FOLDER = "Manual_Sort"

MINIMUM_TEXT_LENGTH = 40
MINIMUM_CONFIDENCE = 0.80
MINIMUM_CONFIDENCE_GAP = 0.15

OVERWRITE_EXISTING = False

DetectorFactory.seed = 0


# ============================================================
# LANGUAGE TO LOCALE MAPPING
# ============================================================

LANGUAGE_TO_LOCALE = {
    "af": "af-ZA",
    "ar": "ar-SA",
    "bg": "bg-BG",
    "bn": "bn-BD",
    "ca": "ca-ES",
    "cs": "cs-CZ",
    "da": "da-DK",
    "de": "de-DE",
    "el": "el-GR",
    "en": "en-US",
    "et": "et-EE",
    "fi": "fi-FI",
    "fil": "fil-PH",
    "fr": "fr-FR",
    "ga": "ga-IE",
    "he": "he-IL",
    "hi": "hi-IN",
    "hr": "hr-HR",
    "hu": "hu-HU",
    "id": "id-ID",
    "is": "is-IS",
    "it": "it-IT",
    "ja": "ja-JP",
    "ko": "ko-KR",
    "lt": "lt-LT",
    "lv": "lv-LV",
    "mk": "mk-MK",
    "ml": "ml-IN",
    "mr": "mr-IN",
    "ms": "ms-MY",
    "mt": "mt-MT",
    "nl": "nl-NL",
    "no": "nb-NO",
    "pl": "pl-PL",
    "pt": "pt-BR",
    "ro": "ro-RO",
    "ru": "ru-RU",
    "sk": "sk-SK",
    "sl": "sl-SI",
    "sq": "sq-AL",
    "sv": "sv-SE",
    "sw": "sw-KE",
    "ta": "ta-IN",
    "te": "te-IN",
    "th": "th-TH",
    "tr": "tr-TR",
    "uk": "uk-UA",
    "ur": "ur-PK",
    "vi": "vi-VN",
    "zh-cn": "zh-CN",
    "zh-tw": "zh-TW",
    "zh-hans": "zh-CN",
    "zh-hant": "zh-TW",
}


# ============================================================
# LANGUAGE NAMES
# ============================================================

LANGUAGE_NAMES = {
    "af": "Afrikaans",
    "ar": "Arabic",
    "bg": "Bulgarian",
    "bn": "Bengali",
    "ca": "Catalan",
    "cs": "Czech",
    "da": "Danish",
    "de": "German",
    "el": "Greek",
    "en": "English",
    "et": "Estonian",
    "fi": "Finnish",
    "fil": "Filipino",
    "fr": "French",
    "ga": "Irish",
    "he": "Hebrew",
    "hi": "Hindi",
    "hr": "Croatian",
    "hu": "Hungarian",
    "id": "Indonesian",
    "is": "Icelandic",
    "it": "Italian",
    "ja": "Japanese",
    "ko": "Korean",
    "lt": "Lithuanian",
    "lv": "Latvian",
    "mk": "Macedonian",
    "ml": "Malayalam",
    "mr": "Marathi",
    "ms": "Malay",
    "mt": "Maltese",
    "nl": "Dutch",
    "no": "Norwegian",
    "pl": "Polish",
    "pt": "Portuguese-Brazil",
    "ro": "Romanian",
    "ru": "Russian",
    "sk": "Slovak",
    "sl": "Slovenian",
    "sq": "Albanian",
    "sv": "Swedish",
    "sw": "Swahili",
    "ta": "Tamil",
    "te": "Telugu",
    "th": "Thai",
    "tr": "Turkish",
    "uk": "Ukrainian",
    "ur": "Urdu",
    "vi": "Vietnamese",
    "zh-cn": "Chinese Simplified",
    "zh-tw": "Chinese Traditional",
    "zh-hans": "Chinese Simplified",
    "zh-hant": "Chinese Traditional",
}


# ============================================================
# GENERAL HELPERS
# ============================================================

def decode_content(content):

    if content is None:
        return ""

    if isinstance(content, str):
        return content

    if isinstance(content, bytes):

        for encoding in ("utf-8-sig", "utf-8", "cp1252"):
            try:
                return content.decode(encoding)
            except UnicodeDecodeError:
                continue

        return content.decode("utf-8", errors="replace")

    return str(content)


def safe_filename(filename):

    filename = str(filename or "Untitled")

    filename = re.sub(r'[<>:"/\\|?*]', "_", filename)
    filename = re.sub(r"\s+", " ", filename)
    filename = filename.strip(" .")

    if not filename:
        filename = "Untitled"

    reserved_names = {
        "CON", "PRN", "AUX", "NUL",
        *(f"COM{i}" for i in range(1, 10)),
        *(f"LPT{i}" for i in range(1, 10)),
    }

    if filename.upper() in reserved_names:
        filename = "_" + filename

    return filename[:150]


def get_unique_base_path(folder, filename):

    folder = Path(folder)
    filename = safe_filename(filename)

    base_path = folder / filename

    if OVERWRITE_EXISTING:
        return base_path

    counter = 2

    while any(
        base_path.with_suffix(extension).exists()
        for extension in (".msg", ".html", ".docx")
    ):
        base_path = folder / f"{filename} ({counter})"
        counter += 1

    return base_path


# ============================================================
# LANGUAGE DETECTION
# ============================================================

def detect_email_language(subject, plain_body, html_body):

    subject = decode_content(subject)
    plain_body = decode_content(plain_body)
    html_body = decode_content(html_body)

    if plain_body.strip():
        body_for_detection = plain_body
    else:
        body_for_detection = re.sub(
            r"<[^>]+>",
            " ",
            html_body
        )

    combined_text = f"{subject}\n{body_for_detection}"

    combined_text = re.sub(
        r"https?://\S+|www\.\S+",
        " ",
        combined_text
    )

    combined_text = re.sub(
        r"\s+",
        " ",
        combined_text
    ).strip()

    if len(combined_text) < MINIMUM_TEXT_LENGTH:
        return None, None, 0.0, "Not enough text for detection"

    try:

        predictions = detect_langs(combined_text)

        if not predictions:
            return None, None, 0.0, "No language detected"

        best = predictions[0]

        language_code = best.lang.lower()
        confidence = float(best.prob)

        second_confidence = (
            float(predictions[1].prob)
            if len(predictions) > 1
            else 0.0
        )

        confidence_gap = confidence - second_confidence

        if confidence < MINIMUM_CONFIDENCE:
            return (
                language_code,
                LANGUAGE_NAMES.get(language_code, language_code),
                confidence,
                "Low detection confidence"
            )

        if confidence_gap < MINIMUM_CONFIDENCE_GAP:
            return (
                language_code,
                LANGUAGE_NAMES.get(language_code, language_code),
                confidence,
                "Multiple possible languages"
            )

        if language_code not in LANGUAGE_TO_LOCALE:
            return (
                language_code,
                LANGUAGE_NAMES.get(language_code, language_code),
                confidence,
                "No regional locale mapping available"
            )

        if LANGUAGE_TO_LOCALE[language_code] is None:
            return (
                language_code,
                LANGUAGE_NAMES.get(language_code, language_code),
                confidence,
                "Regional locale is uncertain"
            )

        return (
            language_code,
            LANGUAGE_NAMES.get(language_code, language_code),
            confidence,
            None
        )

    except LangDetectException:
        return None, None, 0.0, "Language detection failed"

    except Exception as error:
        return None, None, 0.0, str(error)


# ============================================================
# HTML CONVERSION
# ============================================================

def create_html(metadata, html_body, plain_body, output_path):

    html_body = decode_content(html_body)
    plain_body = decode_content(plain_body)

    if html_body.strip():

        output_path.write_text(
            html_body,
            encoding="utf-8"
        )

    else:

        fallback_html = (
            "<pre>"
            + html.escape(plain_body)
            + "</pre>"
        )

        output_path.write_text(
            fallback_html,
            encoding="utf-8"
        )


# ============================================================
# DOCX CONVERSION
# ============================================================

def create_docx(subject, output_path):

    document = Document()

    document.add_paragraph(
        decode_content(subject).strip()
    )

    document.save(output_path)


# ============================================================
# PROCESS ONE MSG FILE
# ============================================================

def process_msg(msg_path, input_folder):

    msg = None
    html_path = None
    docx_path = None

    try:

        print(f"\nProcessing: {msg_path.name}")

        msg = extract_msg.Message(str(msg_path))

        subject = decode_content(
            getattr(msg, "subject", "")
        ).strip()

        plain_body = decode_content(
            getattr(msg, "body", "")
        )

        html_body = decode_content(
            getattr(msg, "htmlBody", "")
        )

        language_code, language_name, confidence, reason = (
            detect_email_language(
                subject,
                plain_body,
                html_body
            )
        )

        if language_code and not reason:

            locale = LANGUAGE_TO_LOCALE[language_code]
            destination_folder = input_folder / locale

            print(
                f"Detected: {language_name} ({locale}) "
                f"| Confidence: {confidence:.2%}"
            )

        else:

            destination_folder = (
                input_folder / MANUAL_SORT_FOLDER
            )

            print(
                f"Manual sorting required: "
                f"{reason or 'Language not identified'}"
            )

        destination_folder.mkdir(
            parents=True,
            exist_ok=True
        )

        base_path = get_unique_base_path(
            destination_folder,
            msg_path.stem
        )

        html_path = base_path.with_suffix(".html")
        docx_path = base_path.with_suffix(".docx")
        msg_destination = base_path.with_suffix(".msg")

        create_html(
            None,
            html_body,
            plain_body,
            html_path
        )

        create_docx(
            subject,
            docx_path
        )

        msg.close()
        msg = None

        shutil.move(
            str(msg_path),
            str(msg_destination)
        )

        print("HTML created successfully.")
        print("DOCX created successfully.")
        print("Status: SUCCESS")

        return True

    except Exception as error:

        print(f"[ERROR] {msg_path.name}")
        print(f"        {error}")
        print("        Original MSG was not intentionally deleted.")

        if msg is not None:
            try:
                msg.close()
            except Exception:
                pass

        for output_file in (html_path, docx_path):

            if output_file and output_file.exists():
                try:
                    output_file.unlink()
                except Exception:
                    pass

        return False


# ============================================================
# MAIN PROGRAM WITH FOLDER SELECTION WINDOW
# ============================================================

def main():

    root = tk.Tk()
    root.withdraw()

    try:

        parser = argparse.ArgumentParser(
            description="MSG Language Sorter and Converter"
        )

        parser.add_argument(
            "input_folder",
            nargs="?",
            help="Folder containing MSG files."
        )

        args = parser.parse_args()

        
        # If a folder path is supplied, use it.
        # Otherwise, open the folder-selection window.

        if args.input_folder:

            selected_folder = args.input_folder

        else:

            selected_folder = filedialog.askdirectory(
                title="Select Folder Containing MSG Emails",
                mustexist=True
            )

            if not selected_folder:
                messagebox.showinfo(
                    "MSG Converter",
                    "No folder selected. Conversion cancelled."
                )
                return

        # Clean and validate the selected folder path.
        selected_folder = str(selected_folder).strip().strip('"')
        input_folder = Path(selected_folder)

        if not input_folder.is_dir():

            messagebox.showerror(
                "MSG Converter - Folder Error",
                f"The selected folder could not be accessed:\n\n"
                f"{str(input_folder)!r}\n\n"
                "Please select the folder containing your MSG files."
            )
            return

        # Find MSG files directly inside the selected folder.
        msg_files = sorted(
            (
                file for file in input_folder.iterdir()
                if file.is_file()
                and file.suffix.lower() == ".msg"
            ),
            key=lambda file: file.name.lower()
        )

        if not msg_files:

            messagebox.showinfo(
                "MSG Converter",
                "No MSG files were found in the selected folder."
            )
            return

        print("=" * 55)
        print("OUTLOOK MSG LANGUAGE SORTER AND CONVERTER")
        print("=" * 55)

        print(f"Input folder: {input_folder}")
        print(f"MSG files found: {len(msg_files)}")

        successful = 0
        failed = 0


        for msg_path in msg_files:

            result = process_msg(
                msg_path,
                input_folder
            )

            if result:
                successful += 1
            else:
                failed += 1

        summary = (
            f"Conversion completed!\n\n"
            f"Total MSG files: {len(msg_files)}\n"
            f"Successful: {successful}\n"
            f"Failed: {failed}\n\n"
            f"Output location:\n{input_folder}"
        )

        if failed == 0:

            messagebox.showinfo(
                "MSG Converter - Completed",
                summary
            )

        else:

            messagebox.showwarning(
                "MSG Converter - Completed with Errors",
                summary
            )

    except Exception as error:

        messagebox.showerror(
            "MSG Converter - Error",
            f"An unexpected error occurred:\n\n{error}"
        )

    finally:

        root.destroy()


# ============================================================
# PROGRAM ENTRY POINT
# ============================================================

if __name__ == "__main__":
    main()
