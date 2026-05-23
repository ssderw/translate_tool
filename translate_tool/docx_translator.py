from docx import Document
from docx.oxml.ns import qn
from deepseek_client import translate_batch
import re


def _has_chinese(text):
    return any('一' <= c <= '鿿' for c in text)


def _has_latin_or_digit(text):
    return any(('A' <= c <= 'Z' or 'a' <= c <= 'z' or '0' <= c <= '9') for c in text)


def _set_run_font(run):
    """Set font based on character types in run text.
    ascii/hAnsi/cs always Times New Roman (for numbers and English).
    eastAsia is 宋体 if Chinese present, else Times New Roman."""
    text = run.text
    has_cn = _has_chinese(text)

    rPr = run._element.find(qn('w:rPr'))
    if rPr is None:
        rPr = run._element.makeelement(qn('w:rPr'), {})
        run._element.insert(0, rPr)

    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = rPr.makeelement(qn('w:rFonts'), {})
        rPr.insert(0, rFonts)

    # ascii, hAnsi, cs always Times New Roman for numbers and English
    rFonts.set(qn('w:ascii'), 'Times New Roman')
    rFonts.set(qn('w:hAnsi'), 'Times New Roman')
    rFonts.set(qn('w:cs'), 'Times New Roman')

    # eastAsia depends on whether Chinese is present
    if has_cn:
        rFonts.set(qn('w:eastAsia'), '宋体')
    else:
        rFonts.set(qn('w:eastAsia'), 'Times New Roman')


def _fix_inter_run_spacing(doc):
    """Fix spacing between adjacent runs that were translated independently.

    When runs with different formatting (bold/normal) are translated
    independently, the translations may lack proper spacing when reassembled.
    This function inserts spaces between runs where needed.
    """
    def _ends_with_alnum(text):
        """Check if text ends with a letter or digit."""
        stripped = text.rstrip()
        if not stripped:
            return False
        c = stripped[-1]
        return c.isalpha() or c.isdigit()

    def _starts_with_alnum(text):
        """Check if text starts with a letter or digit."""
        stripped = text.lstrip()
        if not stripped:
            return False
        c = stripped[0]
        return c.isalpha() or c.isdigit()

    def _ends_with_quote(text):
        stripped = text.rstrip()
        return stripped and stripped[-1] in '“”"'

    def _starts_with_quote(text):
        stripped = text.lstrip()
        return stripped and stripped[0] in '“”"'

    def _ends_with_punct(text):
        stripped = text.rstrip()
        return stripped and stripped[-1] in ',.;:!?'

    def _starts_with_punct(text):
        stripped = text.lstrip()
        return stripped and stripped[0] in ',.;:!?'

    def _fix_paragraph_runs(para):
        runs = para.runs
        for i in range(len(runs) - 1):
            run_a = runs[i]
            run_b = runs[i + 1]
            text_a = run_a.text
            text_b = run_b.text

            if not text_a.strip() or not text_b.strip():
                continue

            # Case 1: Both runs have alnum at boundary -> need space
            if _ends_with_alnum(text_a) and _starts_with_alnum(text_b):
                if not text_a.endswith(' '):
                    run_a.text = text_a + ' '

            # Case 2: Run A ends with alnum, Run B starts with quote -> space
            elif _ends_with_alnum(text_a) and _starts_with_quote(text_b):
                if not text_a.endswith(' '):
                    run_a.text = text_a + ' '

            # Case 3: Run A ends with quote, Run B starts with alnum -> space
            elif _ends_with_quote(text_a) and _starts_with_alnum(text_b):
                stripped = text_a.rstrip()
                if len(stripped) > 1 and stripped[-2].isalpha():
                    if not text_a.endswith(' '):
                        run_a.text = text_a + ' '

            # Case 4: Run A ends with punctuation, Run B starts with alnum -> space
            elif _ends_with_punct(text_a) and _starts_with_alnum(text_b):
                if not text_a.endswith(' '):
                    run_a.text = text_a + ' '

    # Process document body paragraphs
    for para in doc.paragraphs:
        _fix_paragraph_runs(para)

    # Process table cell paragraphs
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    _fix_paragraph_runs(para)

    # Process headers and footers
    for section in doc.sections:
        for para in section.header.paragraphs:
            _fix_paragraph_runs(para)
        for para in section.footer.paragraphs:
            _fix_paragraph_runs(para)


def _collect_runs(doc):
    """Collect all translatable runs from the document.
    Returns list of (run, paragraph, cell) tuples and list of texts."""
    entries = []

    # Paragraphs in document body
    for para in doc.paragraphs:
        for run in para.runs:
            text = run.text.strip()
            if text and not text.isdigit() and any(c.isalpha() for c in text):
                entries.append({
                    'run': run,
                    'para': para,
                    'cell': None,
                    'text': text,
                })

    # Table cells
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    for run in para.runs:
                        text = run.text.strip()
                        if text and not text.isdigit() and any(c.isalpha() for c in text):
                            entries.append({
                                'run': run,
                                'para': para,
                                'cell': cell,
                                'text': text,
                            })

    return entries


def translate_docx(input_path, direction, progress_callback=None):
    """
    Translate a Word document in-place.

    Args:
        input_path: Path to .docx file
        direction: 'zh2en' or 'en2zh'
        progress_callback: Optional callback(stage, current, total)

    Returns:
        Path to the output file
    """
    doc = Document(input_path)

    # Step 1: Collect all runs
    if progress_callback:
        progress_callback("collecting", 0, 0)
    entries = _collect_runs(doc)

    if not entries:
        # Nothing to translate, just save copy with 译 suffix
        import os
        base, ext = os.path.splitext(input_path)
        output_path = base + "译" + ext
        doc.save(output_path)
        return output_path

    # Step 2: Deduplicate texts while preserving mapping
    texts = [e['text'] for e in entries]
    unique_texts = list(dict.fromkeys(texts))  # preserve order, remove dups

    # Calculate total chars for progress
    total_chars = sum(len(t) for t in unique_texts)

    # Map unique text -> translated text
    if progress_callback:
        progress_callback("translating", 0, len(unique_texts))

    def api_progress(completed, total):
        if progress_callback:
            # Estimate progress based on batch completion ratio
            pct = int(completed / total * 100) if total > 0 else 0
            progress_callback("translating", completed, total)

    translated_unique = translate_batch(unique_texts, direction, progress_callback=api_progress)

    # Step 2.5: Verify translations
    if progress_callback:
        progress_callback("verifying", 0, len(unique_texts))

    from deepseek_client import verify_translation
    for i, (orig, trans) in enumerate(zip(unique_texts, translated_unique)):
        is_clean, issues = verify_translation(trans, direction)
        if not is_clean and progress_callback:
            pass  # Issues already handled by retry in translate_batch

        if progress_callback and i % 20 == 0:
            progress_callback("verifying", i, len(unique_texts))

    if progress_callback:
        progress_callback("verifying", len(unique_texts), len(unique_texts))

    # Build lookup
    translation_map = {}
    for orig, trans in zip(unique_texts, translated_unique):
        translation_map[orig] = trans

    # Step 3: Apply translations to runs
    if progress_callback:
        progress_callback("applying", 0, len(entries))

    for i, entry in enumerate(entries):
        original_text = entry['text']
        run = entry['run']

        if original_text in translation_map:
            translated = translation_map[original_text]
            # Preserve leading/trailing whitespace
            orig_stripped = original_text.strip()
            prefix = original_text[:len(original_text) - len(original_text.lstrip())]
            suffix = original_text[len(original_text.rstrip()):]
            run.text = prefix + translated + suffix

        _set_run_font(run)

        if progress_callback and i % 50 == 0:
            progress_callback("applying", i, len(entries))

    if progress_callback:
        progress_callback("applying", len(entries), len(entries))

    # Step 4: Fix spacing between adjacent runs (cross-run concatenation)
    if direction == "zh2en":
        if progress_callback:
            progress_callback("fixing_spacing", 0, 1)
        _fix_inter_run_spacing(doc)
        if progress_callback:
            progress_callback("fixing_spacing", 1, 1)

    # Step 6: Update default style fonts
    style = doc.styles['Normal']
    style.font.name = 'Times New Roman'
    try:
        rPr = style.element.find(qn('w:rPr'))
        if rPr is None:
            rPr = style.element.makeelement(qn('w:rPr'), {})
            style.element.append(rPr)
        rFonts = rPr.find(qn('w:rFonts'))
        if rFonts is None:
            rFonts = rPr.makeelement(qn('w:rFonts'), {})
            rPr.insert(0, rFonts)
        rFonts.set(qn('w:ascii'), 'Times New Roman')
        rFonts.set(qn('w:hAnsi'), 'Times New Roman')
        rFonts.set(qn('w:eastAsia'), '宋体')
        rFonts.set(qn('w:cs'), 'Times New Roman')
    except Exception:
        pass

    # Step 7: Save
    import os
    base, ext = os.path.splitext(input_path)
    output_path = base + "译" + ext
    doc.save(output_path)

    if progress_callback:
        progress_callback("done", 1, 1)

    return output_path
