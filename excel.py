from pathlib import Path
from shutil import copyfile
from openpyxl import load_workbook
from openpyxl.drawing.image import Image
from PIL import Image as PILImage, ImageDraw, ImageFont
from datetime import date


TEMPLATE_PATH = Path("template.xlsx")
OUTPUT_DIR = Path("output")
STAMP_DIR = Path("data/stamps")


STAFF_STAMP_TEXT = {
    "将平": "大石\n将平",
    "大石猪": "大石\n猪一郎",
    "波多野": "波多野",
    "萩野谷": "萩野谷",
    "勇介": "勇介",
}


def safe_set(ws, cell_address: str, value):
    for merged_range in ws.merged_cells.ranges:
        if cell_address in merged_range:
            top_left_cell = merged_range.start_cell.coordinate
            ws[top_left_cell] = value
            return ws[top_left_cell]

    ws[cell_address] = value
    return ws[cell_address]


def japanese_date(today: date) -> str:
    reiwa_year = today.year - 2018
    return f"令和{reiwa_year}年{today.month}月{today.day}日"


def create_stamp_image(staff_name: str) -> Path:
    STAMP_DIR.mkdir(parents=True, exist_ok=True)

    stamp_text = STAFF_STAMP_TEXT.get(staff_name, staff_name)
    stamp_path = STAMP_DIR / f"{staff_name}.png"

    size = 80
    img = PILImage.new("RGBA", (size, size), (255, 255, 255, 0))
    draw = ImageDraw.Draw(img)

    red = (255, 0, 0, 255)

    # 赤丸
    draw.ellipse((6, 6, size - 6, size - 6), outline=red, width=4)

    try:
        font = ImageFont.truetype("C:/Windows/Fonts/msgothic.ttc", 22)
    except:
        font = ImageFont.load_default()

    lines = stamp_text.split("\n")

    y = 18 if len(lines) == 2 else 28

    for line in lines:
        bbox = draw.textbbox((0, 0), line, font=font)
        text_width = bbox[2] - bbox[0]
        x = (size - text_width) / 2
        draw.text((x, y), line, fill=red, font=font)
        y += 24

    img.save(stamp_path)
    return stamp_path


def set_staff_stamp(ws, staff_name: str):
    stamp_path = create_stamp_image(staff_name)

    img = Image(str(stamp_path))

    # AI12～AJ13に収まるくらい
    img.width = 50
    img.height = 50

    # 担当者印欄
    ws.add_image(img, "AI12")


def export_estimate_to_excel(data: dict) -> Path:
    OUTPUT_DIR.mkdir(exist_ok=True)

    estimate_no = data["estimate_no"]
    project_name = data["project_name"]

    output_path = OUTPUT_DIR / f"{estimate_no} {project_name}.xlsx"

    copyfile(TEMPLATE_PATH, output_path)

    wb = load_workbook(output_path)
    ws = wb["書式"]

    # 発行日
    safe_set(ws, "AK2", japanese_date(date.today()))

    # 見積番号
    safe_set(ws, "AN3", data["estimate_no"])

    # 提出先：御中は自動で付けない
    safe_set(ws, "C3", data["client_name"])

    # 工事件名
    safe_set(ws, "G5", data["project_name"])

    # 現場住所
    safe_set(ws, "H9", data["site_address"])

    # 担当印
    set_staff_stamp(ws, data["staff_name"])

    wb.save(output_path)
    wb.close()

    return output_path