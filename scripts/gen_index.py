"""
Generate Excel directory index with outline grouping and hyperlinks.
Usage: python gen_index.py <folder_path> [--output index.xlsx]
"""
import os, sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

def gen_index(folder, output=None):
    folder = os.path.abspath(folder)
    if output is None:
        output = os.path.join(folder, "文档目录索引.xlsx")

    wb = Workbook()
    ws = wb.active
    ws.title = "文档目录索引"

    # --- Styles ---
    hdr_font = Font(name="黑体", size=12, bold=True, color="FFFFFF")
    hdr_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    folder_l1_font = Font(name="黑体", size=11, bold=True, color="1F4E79")
    folder_l2_font = Font(name="宋体", size=10.5, bold=True, color="2E75B6")
    file_font = Font(name="宋体", size=10, color="0563C1", underline="single")
    path_font = Font(name="宋体", size=9, color="999999")
    even_fill = PatternFill(start_color="F2F6FC", end_color="F2F6FC", fill_type="solid")
    thin_border = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9"),
    )

    # --- Headers ---
    ws.append(["序号", "名称", "路径"])
    for ci in range(1, 4):
        cell = ws.cell(row=1, column=ci)
        cell.font = hdr_font
        cell.fill = hdr_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin_border
    ws.row_dimensions[1].height = 24
    ws.column_dimensions["A"].width = 6
    ws.column_dimensions["B"].width = 50
    ws.column_dimensions["C"].width = 55

    # --- Collect all entries with level ---
    entries = []  # (level, type, name, path)
    for root, dirs, filenames in os.walk(folder):
        dirs[:] = sorted([d for d in dirs if not d.startswith('.')])
        filenames = sorted([f for f in filenames if not f.startswith('~') and not f.startswith('.')])

        rel = os.path.relpath(root, folder)
        level = 0 if rel == '.' else rel.count(os.sep) + 1

        if level == 0:
            entries.append((0, "folder", os.path.basename(folder), folder))
        elif root != folder:
            entries.append((level, "folder", os.path.basename(root), root))

        for f in filenames:
            entries.append((level + 1, "file", f, os.path.join(root, f)))

    # --- Write rows with outline grouping ---
    seq = 0
    level_starts = {}  # level -> row where last folder at this level started

    for entry in entries:
        level, etype, name, path = entry
        if level == 0:
            continue

        seq += 1
        row_idx = seq + 1  # row 1 is header

        # Determine indent and outline level
        indent = "    " * (level - 1) if level > 1 else ""
        outline_level = min(level, 8)  # Excel max outline level is 8

        # --- Col A: 序号 ---
        cell_a = ws.cell(row=row_idx, column=1, value=seq)
        cell_a.font = Font(name="宋体", size=10)
        cell_a.alignment = Alignment(horizontal="center", vertical="center")
        cell_a.border = thin_border

        # --- Col B: 名称 (with hyperlink) ---
        display = (indent + name) if etype == "folder" else (indent + "  " + name)
        cell_b = ws.cell(row=row_idx, column=2, value=display)
        file_url = "file:///" + path.replace("\\", "/")
        cell_b.hyperlink = file_url
        if etype == "folder":
            cell_b.font = folder_l1_font if level == 1 else folder_l2_font
        else:
            cell_b.font = file_font
        cell_b.alignment = Alignment(vertical="center")
        cell_b.border = thin_border

        # --- Col C: 路径 ---
        rel_path = path[len(folder):].lstrip(os.sep).lstrip("/")
        cell_c = ws.cell(row=row_idx, column=3, value=rel_path)
        cell_c.font = path_font
        cell_c.alignment = Alignment(vertical="center")
        cell_c.border = thin_border

        # --- Row height and outline ---
        ws.row_dimensions[row_idx].height = 20
        if outline_level > 1:
            ws.row_dimensions[row_idx].outline_level = outline_level - 1

        # --- Even row shading ---
        if row_idx % 2 == 0:
            for ci in range(1, 4):
                ws.cell(row=row_idx, column=ci).fill = even_fill

    # --- Freeze & filter ---
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:C{seq+1}"

    # --- Enable outline grouping (collapse by default on level 1) ---
    ws.sheet_properties.outlinePr.summaryBelow = True
    ws.sheet_properties.outlinePr.summaryRight = False

    wb.save(output)
    return output, seq

if __name__ == "__main__":
    import argparse
    p = argparse.ArgumentParser()
    p.add_argument("folder", help="Folder path")
    p.add_argument("--output", "-o", help="Output xlsx path")
    args = p.parse_args()
    path, count = gen_index(args.folder, args.output)
    print(f"Saved: {path} ({count} entries)")
