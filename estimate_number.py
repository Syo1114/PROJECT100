from pathlib import Path
import json
from datetime import date

DATA_DIR = Path("data")
NUMBER_FILE = DATA_DIR / "number.json"


def get_next_estimate_no() -> str:
    DATA_DIR.mkdir(exist_ok=True)

    today = date.today()
    prefix = today.strftime("%y%m")

    if NUMBER_FILE.exists():
        with open(NUMBER_FILE, "r", encoding="utf-8") as f:
            data = json.load(f)
    else:
        data = {}

    last_no = data.get(prefix, 0)
    next_no = last_no + 1

    data[prefix] = next_no

    with open(NUMBER_FILE, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)

    return f"{prefix}{next_no:04d}"