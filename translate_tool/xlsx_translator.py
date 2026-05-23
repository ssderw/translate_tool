import openpyxl
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter
from copy import copy
from deepseek_client import translate_batch


def _has_chinese(text):
    return any('一' <= c <= '鿿' for c in text)


def _has_latin_or_digit(text):
    return any(('A' <= c <= 'Z' or 'a' <= c <= 'z' or '0' <= c <= '9') for c in text)


def _get_cell_font(cell, has_cn, has_en):
    """Build appropriate font for a cell based on character types.
    Any English letters or digits -> Times New Roman.
    Pure Chinese only -> 宋体."""
    orig_font = cell.font
    if has_en:
        name = 'Times New Roman'
    else:
        name = '宋体'

    new_font = Font(
        name=name,
        size=orig_font.size,
        bold=orig_font.bold,
        italic=orig_font.italic,
        underline=orig_font.underline,
        color=orig_font.color,
    )
    return new_font


def _collect_cells(ws):
    """Collect all translatable cells from a worksheet."""
    entries = []
    for row in ws.iter_rows():
        for cell in row:
            if cell.value and isinstance(cell.value, str):
                text = str(cell.value).strip()
                if text and not text.isdigit() and any(c.isalpha() for c in text):
                    entries.append({
                        'cell': cell,
                        'text': text,
                    })
    return entries


def translate_xlsx(input_path, direction, progress_callback=None):
    """
    Translate an Excel document.

    Args:
        input_path: Path to .xlsx file
        direction: 'zh2en' or 'en2zh'
        progress_callback: Optional callback(stage, current, total)

    Returns:
        Path to the output file
    """
    wb = openpyxl.load_workbook(input_path)

    # Collect all translatable cells across all sheets
    if progress_callback:
        progress_callback("collecting", 0, 0)

    all_entries = []
    for ws in wb.worksheets:
        entries = _collect_cells(ws)
        all_entries.extend(entries)

    if not all_entries:
        import os
        base, ext = os.path.splitext(input_path)
        output_path = base + "译" + ext
        wb.save(output_path)
        return output_path

    # Deduplicate texts
    texts = [e['text'] for e in all_entries]
    unique_texts = list(dict.fromkeys(texts))

    if progress_callback:
        progress_callback("translating", 0, len(unique_texts))

    def api_progress(completed, total):
        if progress_callback:
            progress_callback("translating", completed, total)

    translated_unique = translate_batch(unique_texts, direction, progress_callback=api_progress)

    # Verify translations
    if progress_callback:
        progress_callback("verifying", 0, len(unique_texts))

    from deepseek_client import verify_translation
    for i, (orig, trans) in enumerate(zip(unique_texts, translated_unique)):
        is_clean, issues = verify_translation(trans, direction)

        if progress_callback and i % 20 == 0:
            progress_callback("verifying", i, len(unique_texts))

    if progress_callback:
        progress_callback("verifying", len(unique_texts), len(unique_texts))

    translation_map = {}
    for orig, trans in zip(unique_texts, translated_unique):
        translation_map[orig] = trans

    # Apply translations to cells
    if progress_callback:
        progress_callback("applying", 0, len(all_entries))

    for i, entry in enumerate(all_entries):
        original_text = entry['text']
        cell = entry['cell']

        if original_text in translation_map:
            translated = translation_map[original_text]
            cell.value = translated

            has_cn = _has_chinese(translated)
            has_en = _has_latin_or_digit(translated)
            cell.font = _get_cell_font(cell, has_cn, has_en)

        if progress_callback and i % 50 == 0:
            progress_callback("applying", i, len(all_entries))

    if progress_callback:
        progress_callback("applying", len(all_entries), len(all_entries))

    # Save
    import os
    base, ext = os.path.splitext(input_path)
    output_path = base + "译" + ext
    wb.save(output_path)

    if progress_callback:
        progress_callback("done", 1, 1)

    return output_path
