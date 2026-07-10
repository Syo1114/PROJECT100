from openpyxl.cell.cell import MergedCell


def top_left_cell(ws, address):
    cell = ws[address]

    if not isinstance(cell, MergedCell):
        return cell

    for merged_range in ws.merged_cells.ranges:
        if cell.coordinate in merged_range:
            return ws.cell(merged_range.min_row, merged_range.min_col)

    raise ValueError(f"{address} の結合セル範囲が見つかりません。")


def write_value(ws, address, value):
    top_left_cell(ws, address).value = value


def clear_value(ws, address):
    top_left_cell(ws, address).value = None


def pick_sheet(workbook):
    if "書式" in workbook.sheetnames:
        return workbook["書式"]
    if "見積書" in workbook.sheetnames:
        return workbook["見積書"]
    return workbook.active
