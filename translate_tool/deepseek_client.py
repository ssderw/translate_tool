import requests
import time
import re
import json
import os

_CONFIG_PATH = os.path.join(os.path.dirname(__file__), "config.json")
with open(_CONFIG_PATH, "r", encoding="utf-8") as _f:
    _config = json.load(_f)

API_BASE = _config["api_base"]
API_KEY = _config["api_key"]
MODEL = _config.get("model", "deepseek-v4-flash")

SEPARATOR = "|||"

SYSTEM_PROMPTS = {
    "zh2en": (
        "You are a professional translator. Translate the following Chinese text to English. "
        "Return ONLY the translated text, one line per input item, separated by the delimiter '|||'. "
        "Preserve numbers, dates, and proper nouns exactly as they appear. "
        "Use half-width English punctuation (.,;:!?) in your translation. "
        "Add a space after each punctuation mark. "
        "Do NOT add any explanations, notes, or extra text."
    ),
    "en2zh": (
        "你是一名专业翻译。将以下英文翻译成中文。"
        "每行返回一条翻译结果，用分隔符'|||'隔开。"
        "保留数字、日期和专有名词原样。"
        "翻译中使用中文全角标点符号（，。；：！？）。"
        "不要添加任何解释、注释或额外文字。"
    ),
}

# Punctuation conversion tables
ZH_TO_EN_PUNCT = {
    '，': ',', '。': '.', '；': ';', '：': ':', '！': '!', '？': '?',
    '（': '(', '）': ')', '“': '"', '”': '"', '‘': "'", '’': "'",
    '、': ',', '《': '<', '》': '>', '【': '[', '】': ']',
    '－': '-', '．': '.',
}

EN_TO_ZH_PUNCT = {
    ',': '，', '.': '。', ';': '；', ':': '：', '!': '！', '?': '？',
    '(': '（', ')': '）', '<': '《', '>': '》', '[': '【', ']': '】',
}

# Punctuation that should have a space added after them in zh2en
PUNCT_NEEDS_SPACE = set(',.;:!?')

MAX_CHARS_PER_ITEM = 2000
MAX_ITEMS_PER_BATCH = 20
MAX_CHARS_PER_BATCH = 3000


def _count_chars(text):
    return len(text)


def _has_chinese(text):
    return any('一' <= c <= '鿿' for c in text)


def _split_long_text(text, max_chars=MAX_CHARS_PER_ITEM):
    """Split a single long text at sentence boundaries."""
    if len(text) <= max_chars:
        return [text]

    # Try splitting by paragraph first
    paragraphs = text.split('\n')
    chunks = []
    for para in paragraphs:
        if len(para) <= max_chars:
            if para.strip():
                chunks.append(para)
            continue

        # Split by sentence boundaries
        sentences = re.split(r'(?<=[。！？.!?\n])\s*', para)
        current = ""
        for sent in sentences:
            if not sent.strip():
                continue
            if len(current) + len(sent) <= max_chars:
                current += sent
            else:
                if current.strip():
                    chunks.append(current)
                current = sent
        if current.strip():
            chunks.append(current)

    return chunks if chunks else [text]


def _split_into_batches(texts):
    """Split text list into batches respecting size limits."""
    batches = []
    current_batch = []
    current_chars = 0

    for text in texts:
        # If a single text is too long, flag it for special handling
        if len(text) > MAX_CHARS_PER_ITEM:
            # Add current batch if not empty
            if current_batch:
                batches.append(current_batch)
                current_batch = []
                current_chars = 0
            # Add this long text as its own batch with sub-pieces
            sub_pieces = _split_long_text(text)
            batches.append([text])  # Keep original; split handled in _call_api
            continue

        # Check if adding this text would exceed batch limits
        if (len(current_batch) >= MAX_ITEMS_PER_BATCH or
                current_chars + len(text) > MAX_CHARS_PER_BATCH):
            batches.append(current_batch)
            current_batch = []
            current_chars = 0

        current_batch.append(text)
        current_chars += len(text)

    if current_batch:
        batches.append(current_batch)

    return batches


def _call_api_batch(batch_texts, direction):
    """Call DeepSeek API for a single batch of texts. Returns translated list."""
    system_prompt = SYSTEM_PROMPTS[direction]

    # Prepare input: join texts with separator
    user_input = f"\n{SEPARATOR}\n".join(batch_texts)
    user_input = f"Translate each of the following items separated by '{SEPARATOR}'. Return exactly one translation per line, separated by '{SEPARATOR}':\n\n{user_input}"

    headers = {
        "Content-Type": "application/json",
        "Authorization": f"Bearer {API_KEY}",
    }

    payload = {
        "model": MODEL,
        "max_tokens": 4096,
        "system": system_prompt,
        "messages": [
            {"role": "user", "content": user_input}
        ],
        "temperature": 0.3,
        "thinking": {"type": "disabled"},
    }

    # Retry logic: max 3 retries with exponential backoff
    last_error = None
    for attempt in range(3):
        try:
            resp = requests.post(
                f"{API_BASE}/messages",
                headers=headers,
                json=payload,
                timeout=120
            )
            if resp.status_code == 200:
                data = resp.json()
                # Find the text content (skip thinking blocks)
                text_blocks = [b for b in data["content"] if b.get("type") == "text"]
                if not text_blocks:
                    raise RuntimeError("No text content in API response")
                content = text_blocks[0]["text"]

                # Parse response by separator
                results = content.split(SEPARATOR)
                results = [r.strip() for r in results]

                # Ensure result count matches input count
                if len(results) != len(batch_texts):
                    # Try to fix: if more results, truncate; if fewer, pad with originals
                    if len(results) < len(batch_texts):
                        results.extend(batch_texts[len(results):])
                    else:
                        results = results[:len(batch_texts)]

                return results
            else:
                last_error = f"HTTP {resp.status_code}: {resp.text[:200]}"
        except requests.exceptions.Timeout:
            last_error = "Request timeout"
        except requests.exceptions.ConnectionError:
            last_error = "Connection error"
        except Exception as e:
            last_error = str(e)

        if attempt < 2:
            wait = 2 ** attempt  # 1s, 2s
            time.sleep(wait)

    raise RuntimeError(f"API call failed after 3 retries: {last_error}")


def normalize_punctuation(text, direction):
    """Normalize punctuation after translation.

    zh2en: full-width Chinese punct -> half-width English punct + space after
    en2zh: half-width English punct -> full-width Chinese punct
    """
    if direction == "zh2en":
        result = []
        for i, c in enumerate(text):
            if c in ZH_TO_EN_PUNCT:
                result.append(ZH_TO_EN_PUNCT[c])
            else:
                result.append(c)
        text = ''.join(result)

        # Add space after punctuation marks if not already followed by space
        result = []
        for i, c in enumerate(text):
            result.append(c)
            if c in PUNCT_NEEDS_SPACE:
                # Skip decimal points (period between two digits)
                if c == '.' and i > 0 and i + 1 < len(text) and text[i - 1].isdigit() and text[i + 1].isdigit():
                    pass
                # Check if next char is already a space
                elif i + 1 < len(text) and text[i + 1] != ' ':
                    result.append(' ')
        return ''.join(result)

    elif direction == "en2zh":
        result = []
        for c in text:
            if c in EN_TO_ZH_PUNCT:
                result.append(EN_TO_ZH_PUNCT[c])
            else:
                result.append(c)
        return ''.join(result)

    return text


def fix_word_spacing(text):
    """Fix concatenated words in English text by inserting missing spaces.

    Detects patterns like:
    - camelCase boundaries: HelloWorld -> Hello World
    - digit+letter: 2023report -> 2023 report
    - letter+digit: report2023 -> report 2023
    - quote boundaries: Hello"World -> Hello "World, "HelloWorld -> "Hello World

    Avoids breaking: ordinals (1st, 2nd), decimals (3.14), version numbers (v2.0),
    English contractions (don't, it's, we're, etc.).
    """
    # Contraction suffixes starting from apostrophe
    APOS_CONTRACTIONS = ("'s", "'re", "'ve", "'ll", "'d", "'m", "'em")

    def _is_contraction(text, apos_pos):
        """Check if apostrophe at apos_pos is part of a contraction."""
        # n't: letter before apostrophe is 'n'
        if apos_pos > 0 and apos_pos + 1 < len(text):
            if text[apos_pos - 1:apos_pos + 2].lower() == "n't":
                return True
        # 's, 're, 've, 'll, 'd, 'm, 'em: start at apostrophe
        for contr in APOS_CONTRACTIONS:
            end = apos_pos + len(contr)
            if end <= len(text) and text[apos_pos:end].lower() == contr:
                return True
        return False

    result = []
    i = 0
    while i < len(text):
        result.append(text[i])

        if i + 1 < len(text):
            curr = text[i]
            nxt = text[i + 1]

            # lowercase followed by uppercase: insert space (camelCase)
            if curr.islower() and nxt.isupper():
                result.append(' ')
            # digit followed by letter (but not ordinals like 1st, 2nd, 3rd)
            elif curr.isdigit() and nxt.isalpha():
                if i + 2 < len(text) and nxt.lower() in ('s', 'n', 'r') and text[i + 2].lower() in ('t', 'd', 'h'):
                    pass
                elif curr == '.' and i > 0 and text[i - 1].isdigit():
                    pass
                else:
                    is_version = False
                    j = i
                    while j > 0 and (text[j - 1].isdigit() or text[j - 1] == '.'):
                        j -= 1
                    if j > 0 and text[j - 1].lower() == 'v':
                        is_version = True
                    if not is_version:
                        result.append(' ')
            # letter followed by digit (but not in ordinals or version numbers)
            elif curr.isalpha() and nxt.isdigit():
                is_version = False
                if curr.lower() == 'v':
                    is_version = True
                else:
                    j = i
                    while j > 0 and (text[j - 1].isdigit() or text[j - 1] == '.'):
                        j -= 1
                    if j > 0 and text[j - 1].lower() == 'v':
                        is_version = True
                if not is_version:
                    result.append(' ')
            # double-quote between two letters: insert space BEFORE the quote
            # e.g. Hello\"World -> Hello \"World
            elif curr.isalpha() and nxt in '""':
                if i + 2 < len(text) and text[i + 2].isalpha():
                    result.append(' ')
            # apostrophe between two letters: if NOT a contraction, insert space
            # e.g. Hello'World -> Hello 'World (not a contraction)
            elif curr.isalpha() and nxt == "'" and not _is_contraction(text, i + 1):
                if i + 2 < len(text) and text[i + 2].isalpha():
                    result.append(' ')

        i += 1

    return ''.join(result)


def verify_translation(text, direction):
    """Check if translation appears complete.

    Returns (is_clean, issues_list).
    - zh2en: flags remaining Chinese characters
    - en2zh: flags suspicious English word clusters (3+ consecutive English words)
    """
    issues = []

    if direction == "zh2en":
        # Check for remaining Chinese characters
        chinese_chars = [c for c in text if '一' <= c <= '鿿']
        if chinese_chars:
            issues.append(f"残留中文字符: {chinese_chars[:20]}")

    elif direction == "en2zh":
        # Check for notable English word clusters
        words = text.split()
        eng_words = [w for w in words if all('A' <= c <= 'Z' or 'a' <= c <= 'z' for c in w) and len(w) > 1]
        if len(eng_words) >= 3:
            # Check if consecutive
            consec_count = 0
            max_consec = 0
            for w in words:
                if w in eng_words:
                    consec_count += 1
                    max_consec = max(max_consec, consec_count)
                else:
                    consec_count = 0
            if max_consec >= 3:
                issues.append(f"连续英文字词: {eng_words[:10]}")

    return len(issues) == 0, issues


def translate_batch(texts, direction, progress_callback=None):
    """
    Main translation method. Handles chunking automatically.

    Args:
        texts: List of text strings to translate
        direction: 'zh2en' or 'en2zh'
        progress_callback: Optional callback(completed, total) for progress

    Returns:
        List of translated strings, same length and order as input
    """
    if not texts:
        return []

    # Filter out empty/skip texts and remember positions
    non_empty = []
    empty_positions = []
    for i, t in enumerate(texts):
        stripped = t.strip()
        if not stripped or stripped.isdigit() or not any(c.isalpha() for c in stripped):
            empty_positions.append(i)
            non_empty.append(None)
        else:
            non_empty.append(t)

    # Get indices of texts that actually need translation
    translate_indices = [i for i, t in enumerate(non_empty) if t is not None]
    translate_texts = [non_empty[i] for i in translate_indices]

    if not translate_texts:
        return texts[:]  # Nothing to translate

    # Handle long texts: split them
    expanded_texts = []
    expanded_map = []  # Maps expanded_idx -> original_idx
    for orig_idx, text in zip(translate_indices, translate_texts):
        if len(text) > MAX_CHARS_PER_ITEM:
            sub_pieces = _split_long_text(text)
            for piece in sub_pieces:
                expanded_texts.append(piece)
                expanded_map.append(orig_idx)
        else:
            expanded_texts.append(text)
            expanded_map.append(orig_idx)

    # Split into batches
    batches = _split_into_batches(expanded_texts)

    # Translate each batch
    all_results = {}
    total_batches = len(batches)
    for bi, batch in enumerate(batches):
        if progress_callback:
            progress_callback(bi, total_batches)

        batch_results = _call_api_batch(batch, direction)

        for j, result in enumerate(batch_results):
            expanded_idx = sum(len(b) for b in batches[:bi]) + j
            if expanded_idx < len(expanded_map):
                orig_idx = expanded_map[expanded_idx]
                if orig_idx in all_results:
                    all_results[orig_idx] += result
                else:
                    all_results[orig_idx] = result

    if progress_callback:
        progress_callback(total_batches, total_batches)

    # Post-process: normalize punctuation, fix spacing, verify
    for idx in all_results:
        text = all_results[idx]
        text = normalize_punctuation(text, direction)
        if direction == "zh2en":
            text = fix_word_spacing(text)
        all_results[idx] = text

    # Verify translations and retry failed ones
    retry_indices = []  # list of original indices that need retry
    for idx in all_results:
        is_clean, issues = verify_translation(all_results[idx], direction)
        if not is_clean:
            retry_indices.append(idx)

    for orig_idx in retry_indices:
        original = texts[orig_idx]
        if not original:
            continue
        try:
            retry_result = _call_api_batch([original], direction)
            if retry_result:
                fixed = retry_result[0]
                fixed = normalize_punctuation(fixed, direction)
                if direction == "zh2en":
                    fixed = fix_word_spacing(fixed)
                all_results[orig_idx] = fixed
        except Exception:
            pass  # Keep the original translation on retry failure

    # Build final result list
    result = []
    for i in range(len(texts)):
        if i in empty_positions:
            result.append(texts[i])
        elif i in all_results:
            result.append(all_results[i])
        else:
            result.append(texts[i])

    return result
