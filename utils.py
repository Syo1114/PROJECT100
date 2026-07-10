from datetime import datetime
import unicodedata

from config import APP_DIR, OUTPUT_DIR, TEMPLATE_CANDIDATES

_ASCII_TRANSLATION = str.maketrans(
    {chr(code): chr(code - 0xFEE0) for code in range(0xFF01, 0xFF5F)}
)

_KANA_TO_HALF = {}
for code in range(0xFF61, 0xFFA0):
    half = chr(code)
    full = unicodedata.normalize("NFKC", half)
    if len(full) == 1:
        _KANA_TO_HALF[full] = half

for base_code in range(0xFF66, 0xFF9E):
    base = chr(base_code)
    for mark in ("ﾞ", "ﾟ"):
        full = unicodedata.normalize("NFKC", base + mark)
        if len(full) == 1:
            _KANA_TO_HALF[full] = base + mark


def to_halfwidth_text(value):
    text = str(value or "").translate(_ASCII_TRANSLATION)
    return "".join(_KANA_TO_HALF.get(char, char) for char in text)


def find_template_file():
    for name in TEMPLATE_CANDIDATES:
        path = APP_DIR / name
        if path.exists():
            return path
    return None


def to_float(value):
    try:
        text = str(value).replace(",", "").strip()
        return float(text) if text else 0.0
    except (TypeError, ValueError):
        return 0.0


def yen(value):
    return f"{int(round(value)):,}"


def estimate_no():
    prefix = datetime.now().strftime("%y%m")
    numbers = []

    for file_path in OUTPUT_DIR.glob(f"{prefix}*.xlsx"):
        try:
            numbers.append(int(file_path.name[4:8]))
        except (ValueError, IndexError):
            continue

    next_number = max(numbers) + 1 if numbers else 1
    return f"{prefix}{next_number:04d}"


def clean_filename(text):
    result = text.strip()
    for ch in '<>:"/\\|?*':
        result = result.replace(ch, "_")
    return result or "無題"
