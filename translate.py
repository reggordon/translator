

#!/usr/bin/env python3
# USAGE: Make this file executable with 'chmod +x translate.py' and run with './translate.py'


import os
import uuid
import sys
import time
import csv
import threading
import pandas as pd
from deep_translator import GoogleTranslator, LibreTranslator
from tqdm import tqdm
from langdetect import detect, LangDetectException
import difflib
import openpyxl
from openpyxl.styles import PatternFill



# List all Excel files in the current directory
def list_excel_files():
    return [f for f in os.listdir('.') if f.endswith('.xlsx')]


# Prompt user to select a file from a list
def choose_file(files, prompt):
    print(f"\n{prompt}")
    for idx, f in enumerate(files):
        print(f"  [{idx+1}] {f}")
    while True:
        choice = input("Enter number: ")
        if choice.isdigit() and 1 <= int(choice) <= len(files):
            return files[int(choice)-1]
        print("Invalid choice. Try again.")


# Prompt user to select translation backend
def choose_backend():
    print("\nChoose translation backend:")
    print("  [1] GoogleTranslator")
    print("  [2] LibreTranslator")
    print("  [3] Try Google, fallback to Libre")
    while True:
        choice = input("Enter number: ")
        if choice in ['1', '2', '3']:
            return choice
        print("Invalid choice. Try again.")


def main():
    # Prompt for source language code
    default_source_lang = "en"
    source_lang = input(f"Enter source language code for the first column (default: {default_source_lang}): ").strip()
    if not source_lang:
        source_lang = default_source_lang
    print("\n=== Translation Script ===")
    excel_files = list_excel_files()
    if not excel_files:
        print("No .xlsx files found in current directory.")
        sys.exit(1)

    # Import mapping from language_mapping.py
    try:
        from language_mapping import LANGUAGE_MAPPING
    except ImportError:
        LANGUAGE_MAPPING = {}



    input_file = choose_file(excel_files, "Select input Excel file:")
    # Suggest default output name based on input
    base_name = os.path.splitext(os.path.basename(input_file))[0]
    default_output = f"{base_name}_translated.xlsx"
    output_file = input(f"Enter output Excel filename (default: {default_output}): ").strip()
    if not output_file:
        output_file = default_output
    if not output_file.lower().endswith('.xlsx'):
        output_file += '.xlsx'
    # Prompt before overwriting
    if os.path.exists(output_file):
        confirm = input(f"Output file '{output_file}' already exists. Overwrite? (y/n): ").strip().lower()
        if confirm != 'y':
            print("Aborting.")
            sys.exit(0)

    # Requirements check (minimal)
    try:
        import pandas, openpyxl, deep_translator, tqdm
    except ImportError as e:
        print(f"Missing required package: {e.name}. Please install all dependencies with 'pip install -r requirements.txt'.")
        sys.exit(1)

    # Ask user for terms to ignore (comma-separated, case-insensitive)
    ignore_terms_input = input("Enter comma-separated terms to ignore (leave blank for none): ").strip()
    if ignore_terms_input:
        ignore_terms = [t.strip() for t in ignore_terms_input.split(",") if t.strip()]
    else:
        ignore_terms = []

    import re


    df = pd.read_excel(input_file, dtype=str)

    # Detect [BOLD] rows and build a list of (main_row_idx, bold_word) pairs
    bold_pairs = []
    rows_to_translate = []
    i = 0
    while i < len(df):
        cell_val = str(df.iloc[i, 0]) if pd.notna(df.iloc[i, 0]) else ""
        if cell_val.strip().startswith("[BOLD]"):
            # This is a [BOLD] row, pair with previous row
            if i > 0:
                bold_words = [w.strip() for w in cell_val.strip()[6:].split(",") if w.strip()]
                bold_pairs.append((i-1, bold_words, i))
            i += 1
        else:
            rows_to_translate.append(i)
            i += 1

    # Warn if first column is empty
    if df.shape[1] == 0 or df.iloc[:,0].isnull().all() or (df.iloc[:,0].astype(str).str.strip() == '').all():
        print("Warning: The first column (source text) is empty. Please check your input file.")
        sys.exit(1)

    # Ensure all columns are of type 'object' to avoid dtype issues when assigning strings
    for col in df.columns:
        df[col] = df[col].astype('object')



    # Validate columns: support codes, mapped names, or a mix
    col_headers = [str(col).strip() for col in df.columns[1:]]
    try:
        google_dict = GoogleTranslator().get_supported_languages(as_dict=True)
        google_codes = set(google_dict.values())
    except Exception:
        google_codes = set()
    try:
        libre_dict = LibreTranslator().get_supported_languages(as_dict=True)
        libre_codes = set(libre_dict.values())
    except Exception:
        libre_codes = set()
    supported_codes = google_codes | libre_codes

    valid_columns = []  # List of (col_name, target_code)
    skipped_codes = []
    for col in col_headers:
        if not col:
            skipped_codes.append("<empty header>")
        elif col in LANGUAGE_MAPPING:
            # Use mapped value as target code
            valid_columns.append((col, LANGUAGE_MAPPING[col]))
        elif col in supported_codes or len(col) == 2:
            valid_columns.append((col, col))
        else:
            skipped_codes.append(col)
    if skipped_codes:
        print(f"Warning: Skipping unsupported or empty language columns: {', '.join(map(str, skipped_codes))}")

    # Prepare exclusion report for summary
    exclusion_report = ""
    if skipped_codes:
        exclusion_report = f"Excluded columns (unsupported or empty): {', '.join(map(str, skipped_codes))}"

    # Check for empty language columns and alert the user
    empty_lang_cols = []
    for col, _ in valid_columns:
        # Always include the column, even if empty, and ensure it is filled by translation
        if df[col].isnull().all() or (df[col].astype(str).str.strip() == '').all():
            empty_lang_cols.append(col)
            # Fill the column with empty strings to ensure it is present and will be filled
            df[col] = ""
    if empty_lang_cols:
        print(f"Note: The following language columns are completely empty and will be filled by translation: {', '.join(map(str, empty_lang_cols))}")


    backend_choice = choose_backend()

    failed_translations = []
    # rows_to_translate now only includes main text rows (not [BOLD] rows)

    success_count = 0
    skip_count = 0
    fail_count = 0
    suspect_translations = []



    # Preprocess input for clarity: clean whitespace, remove unnecessary punctuation, standardize casing
    import string
    def preprocess_text(text):
        # Remove extra whitespace
        text = ' '.join(str(text).split())
        # Remove unnecessary punctuation except for basic sentence structure
        allowed_punct = set('.!?,-:;')
        text = ''.join(ch for ch in text if ch.isalnum() or ch.isspace() or ch in allowed_punct or ch in '<>')
        # Standardize casing (capitalize first letter, rest lower)
        if text:
            text = text[0].upper() + text[1:]
        return text
    # Ignore terms logic: do not translate terms in ignore_terms, insert as-is
    def ignore_terms_in_text(text, ignore_terms):
        # Also preserve anything inside angle brackets as ignore terms
        import re
        markers = {}
        # Find all <...> patterns and replace each with a unique marker as encountered
        angle_matches = list(re.finditer(r'<[^<>]+>', text))
        temp_text = text
        angle_markers = {}
        for i, match in enumerate(angle_matches):
            orig = match.group(0)
            marker = f"ΞΞΞANGLEBRACKET{i}ΞΞΞ"
            temp_text = temp_text.replace(orig, marker, 1)
            angle_markers[marker] = orig
        # Now handle ignore_terms (excluding angle brackets already handled)
        non_angle_ignores = [t for t in ignore_terms if not (t.startswith('<') and t.endswith('>'))]
        sorted_terms = sorted(non_angle_ignores, key=len, reverse=True)
        markers = dict(angle_markers)
        for idx, term in enumerate(sorted_terms):
            pattern = re.compile(re.escape(term), re.IGNORECASE)
            marker = f"ΞΞΞIGNOREDTERM{idx}ΞΞΞ"
            temp_text, n = pattern.subn(marker, temp_text)
            if n > 0:
                markers[marker] = term
        return temp_text, markers

    def restore_ignore_terms(text, markers):
        import re
        # Sort markers by length descending to avoid partial replacements
        for marker, term in sorted(markers.items(), key=lambda x: -len(x[0])):
            # Use re.escape to match the exact marker string
            pattern = re.compile(re.escape(marker))
            text = pattern.sub(term, text)
        return text

    # (Bold/placeholder logic removed; only ignore terms logic remains)

    # Helper: run translation with timeout
    def translate_with_timeout(func, args=(), timeout=15):
        result = {}
        def wrapper():
            try:
                result['value'] = func(*args)
            except Exception as e:
                result['error'] = e
        thread = threading.Thread(target=wrapper)
        thread.start()
        thread.join(timeout)
        if thread.is_alive():
            return None, TimeoutError('Translation timed out')
        return result.get('value'), result.get('error')


    try:
        # Store context-aware bold translations for output
        context_bold_rows = []
        # Loop over actual columns in df (excluding the source column)
        for col_name, target_code in valid_columns:
            lang_code = col_name
            col_idx = df.columns.get_loc(col_name)
            print(f"Translating column: {col_name} (using code: {target_code})")
            for row_idx in rows_to_translate:
                english_text = str(df.iat[row_idx, 0]).strip()
                # Replace ignore terms with markers
                text_for_translation, ignore_markers = ignore_terms_in_text(english_text, ignore_terms)
                prepped_text = preprocess_text(text_for_translation)
                # Always translate and overwrite, regardless of current cell contents
                try:
                    translated = None
                    backend = ""
                    max_attempts = 3
                    attempt = 0
                    error = None
                    while attempt < max_attempts:
                        if backend_choice == '1':
                            translated, error = translate_with_timeout(
                                GoogleTranslator(source=source_lang, target=target_code).translate,
                                (prepped_text,), 15)
                            backend = "Google"
                        elif backend_choice == '2':
                            translated, error = translate_with_timeout(
                                LibreTranslator(source=source_lang, target=target_code).translate,
                                (prepped_text,), 15)
                            backend = "Libre"
                        else:
                            translated, error = translate_with_timeout(
                                GoogleTranslator(source=source_lang, target=target_code).translate,
                                (prepped_text,), 15)
                            backend = "Google"
                            if error:
                                translated, error = translate_with_timeout(
                                    LibreTranslator(source=source_lang, target=target_code).translate,
                                    (prepped_text,), 15)
                                backend = "Libre"
                        if not error:
                            break
                        attempt += 1
                        time.sleep(0.5)
                    if error:
                        raise error
                    translated_str = str(translated)
                    # Restore ignore terms
                    translated_str = restore_ignore_terms(translated_str, ignore_markers)
                    df.iat[row_idx, col_idx] = translated_str
                    success_count += 1

                    # Context-aware [BOLD] handling
                    for (main_idx, bold_words, bold_row_idx) in bold_pairs:
                        if main_idx == row_idx:
                            bold_translations = []
                            for bold_word in bold_words:
                                # Check if bold_word is in main text
                                if bold_word not in english_text:
                                    print(f"[WARN] [BOLD] word '{bold_word}' not found in main text at row {row_idx+2}")
                                # Try to find translation of bold_word in translated_str
                                try:
                                    bold_translated, _ = translate_with_timeout(
                                        GoogleTranslator(source=source_lang, target=target_code).translate,
                                        (bold_word,), 15)
                                except Exception:
                                    bold_translated = ""
                                found_in_sentence = False
                                if bold_translated and bold_translated in translated_str:
                                    found_in_sentence = True
                                    bold_translations.append(f"{bold_word} → {bold_translated} (in sentence)")
                                else:
                                    import difflib
                                    matches = difflib.get_close_matches(bold_translated, translated_str.split(), n=1, cutoff=0.7)
                                    if matches:
                                        found_in_sentence = True
                                        bold_translations.append(f"{bold_word} → {matches[0]} (fuzzy match)")
                                    else:
                                        bold_translations.append(f"{bold_word} → {bold_translated} (not found)")
                            context_bold_rows.append({
                                "Row": row_idx+2,
                                "Language": lang_code,
                                "Source": english_text,
                                "Bold Words & Translations": "; ".join(bold_translations)
                            })

                    try:
                        back_translated, bt_error = translate_with_timeout(
                            GoogleTranslator(source=target_code, target=source_lang).translate,
                            (translated_str,), 15)
                        if bt_error:
                            back_translated = ""
                        similarity = difflib.SequenceMatcher(None, english_text, back_translated).ratio() if back_translated else 0.0
                        try:
                            detected_lang = detect(translated_str)
                        except LangDetectException:
                            detected_lang = "unknown"
                        # Technical document: more forgiving criteria
                        if similarity < 0.7 or (
                            detected_lang not in [target_code, lang_code, "unknown", "en"]
                        ):
                            suspect_translations.append({
                                "row": row_idx,
                                "english_text": english_text,
                                "language_code": lang_code,
                                "short_code": target_code,
                                "translated_text": translated_str,
                                "back_translated": back_translated,
                                "similarity": similarity,
                                "detected_lang": detected_lang
                            })
                    except Exception:
                        pass

                except Exception as e:
                    failed_translations.append({
                        "row": row_idx,
                        "english_text": english_text,
                        "language_code": lang_code,
                        "short_code": target_code,
                        "error": str(e)
                    })
                    df.iat[row_idx, col_idx] = ""
                    backend = "FAILED"
                    fail_count += 1
                time.sleep(0.3)
            print(f"Finished translating column: {lang_code}")
    except KeyboardInterrupt:
        print("\nTranslation interrupted by user.")
        print(f"Rows translated: {success_count}, Failed: {fail_count}, Skipped: {skip_count}")
        sys.exit(1)

    # Save main results and suspects to separate sheets in the same Excel file
    import openpyxl
    from pandas import ExcelWriter

    # Ensure output file is created even if there are no translations

    with ExcelWriter(output_file, engine="openpyxl") as writer:
        # Only keep the source and valid language columns in the output (including duplicates)
        # Output columns should always match input headers, never auto-corrected or mapped
        output_cols = list(df.columns)
        # Insert [BOLD] rows as new rows in the main sheet after each main row (always)
        new_rows = []
        for idx in range(df.shape[0]):
            # If this is a [BOLD] row, insert the bold row only (do not add extra row above)
            is_bold_row = False
            for (main_idx, bold_words, bold_row_idx) in bold_pairs:
                if bold_row_idx == idx:
                    # Build a new row for bold words, keep '[BOLD]' in the source column for clarity
                    phrase = df.iloc[idx, 0].strip()
                    if not phrase.startswith('[BOLD]'):
                        phrase = '[BOLD] ' + phrase
                    bold_row = pd.Series([phrase], index=[df.columns[0]])
                    for col_name, target_code in valid_columns:
                        translated_bolds = []
                        for bold_word in bold_words:
                            try:
                                bold_translated, _ = translate_with_timeout(
                                    GoogleTranslator(source=source_lang, target=target_code).translate,
                                    (bold_word,), 15)
                            except Exception:
                                bold_translated = ""
                            if not bold_translated or str(bold_translated).strip() == "":
                                # Italicize if not translated
                                translated_bolds.append(f"*{bold_word}*")
                            else:
                                translated_bolds.append(str(bold_translated))
                        bold_row[col_name] = ", ".join(translated_bolds)
                    new_rows.append(bold_row)
                    is_bold_row = True
                    break
            if not is_bold_row:
                new_rows.append(df.iloc[idx])
        # Rebuild DataFrame
        df_with_bold = pd.DataFrame(new_rows, columns=df.columns)
        if df_with_bold.shape[0] == 0:
            empty_df = pd.DataFrame(columns=output_cols)
            empty_df.to_excel(writer, index=False, sheet_name="Translations")
        else:
            df_with_bold[output_cols].to_excel(writer, index=False, sheet_name="Translations")
        if suspect_translations:
            suspects_df = pd.DataFrame(suspect_translations)
            suspects_df.to_excel(writer, index=False, sheet_name="SuspectTranslations")

    # --- Apply real bold and italic formatting in Excel for markdown bold (**...**) and italics (*...*) ---
    import re
    from openpyxl.styles import Font
    wb = openpyxl.load_workbook(output_file)
    for sheet_name in ["Translations", "SuspectTranslations"]:
        if sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            for row in ws.iter_rows(min_row=2):  # skip header
                for cell in row:
                    if cell.value and isinstance(cell.value, str):
                        # Bold formatting
                        if "**" in cell.value:
                            matches = list(re.finditer(r"\*\*([^*]+)\*\*", cell.value))
                            if matches:
                                new_val = re.sub(r"\*\*([^*]+)\*\*", r"\1", cell.value)
                                cell.value = new_val
                                cell.font = Font(bold=True)
                        # Italic formatting for ignored terms
                        if "*" in cell.value:
                            matches = list(re.finditer(r"\*([^*]+)\*", cell.value))
                            if matches:
                                new_val = re.sub(r"\*([^*]+)\*", r"\1", cell.value)
                                cell.value = new_val
                                cell.font = Font(italic=True)
    wb.save(output_file)

    # (No longer highlighting suspect translations in the main Translations sheet)

    # Still save failures to CSV for easy review
    if failed_translations:
        with open("failed_translations_log.csv", mode="w", newline="", encoding="utf-8") as log_file:
            writer = csv.DictWriter(
                log_file,
                fieldnames=["row", "english_text", "language_code", "short_code", "error"]
            )
            writer.writeheader()
            writer.writerows(failed_translations)


    print(f"\n✅ Translations complete. Results saved to '{output_file}'.")
    print(f"Summary:")
    print(f"  Successful translations: {success_count}")
    print(f"  Skipped cells (already translated): {skip_count}")
    print(f"  Failed translations: {fail_count}")
    print(f"  Suspect translations (review): {len(suspect_translations)}")
    if failed_translations:
        print(f"⚠️ {len(failed_translations)} failures logged to 'failed_translations_log.csv'")
        print("First 3 failed translations:")
        for fail in failed_translations[:3]:
            print(f"  Row {fail['row']+1}, Language: {fail['language_code']}, Error: {fail['error']}")
    if suspect_translations:
        print(f"⚠️ {len(suspect_translations)} suspect translations are included as a sheet in the output Excel file.")

    # Save summary report to file
    summary_report = [
        f"Translations complete. Results saved to '{output_file}'.",
        "Summary:",
        f"  Successful translations: {success_count}",
        f"  Skipped cells (already translated): {skip_count}",
        f"  Failed translations: {fail_count}",
        f"  Suspect translations (review): {len(suspect_translations)}"
    ]
    if exclusion_report:
        summary_report.append("")
        summary_report.append(exclusion_report)
    if failed_translations:
        summary_report.append(f"{len(failed_translations)} failures logged to 'failed_translations_log.csv'")
        for fail in failed_translations[:3]:
            summary_report.append(f"  Row {fail['row']+1}, Language: {fail['language_code']}, Error: {fail['error']}")
    if suspect_translations:
        summary_report.append(f"{len(suspect_translations)} suspect translations are included as a sheet ('SuspectTranslations') in the output Excel file.")
    with open("translation_summary_report.txt", "w", encoding="utf-8") as summary_file:
        summary_file.write("\n".join(summary_report))


if __name__ == "__main__":
    main()

# --- Utility: Detect and print bold cells in Translations sheet ---
def print_bold_cells_in_excel(filename):
    import openpyxl
    wb = openpyxl.load_workbook(filename)
    if "Translations" not in wb.sheetnames:
        print("No 'Translations' sheet found.")
        return
    ws = wb["Translations"]
    print(f"Bold cells in '{filename}' (Translations sheet):")
    for row in ws.iter_rows(min_row=2):  # skip header
        for cell in row:
            if cell.font and cell.font.bold:
                print(f"  Cell {cell.coordinate}: {cell.value}")
