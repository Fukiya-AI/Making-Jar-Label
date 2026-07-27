"""ジャーラベルの抽出と詰め直し。

元のExcelは1シート＝1得意先（幼稚園）で、印刷範囲(print_area)が
「2行×3列」のラベル枠を3列グループ×8行=24個並べたグリッドになっている。
実際に値が入っている枠だけを取り出し、シート順を保ったまま新しい印刷用シートに
詰め直す（シートが変わるごとに1行分の空きを挟む）。
"""

import io
from copy import copy

import openpyxl
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter, range_boundaries
from openpyxl.worksheet.pagebreak import Break

BLOCK_ROWS = 2
BLOCK_COLS = 3
GRID_ROWS = 8
GRID_COLS = 3
LABELS_PER_PAGE = GRID_ROWS * GRID_COLS

COL_WIDTHS = [18.5703125, 2.42578125, 12.140625]
ROW_HEIGHTS = [38.45, 56.45]

GRID_START_ROW = 1
GRID_START_COL = 1  # 列A

# 市販のラベル紙の余白に合わせた印刷設定（元シートと同一の値）
PAGE_MARGINS = {"left": 0.24, "right": 0.2, "top": 0.51, "bottom": 0.51, "header": 0.0, "footer": 0.0}


def extract_labels(wb_values) -> list[dict]:
    """data_only=Trueで開いたワークブックから、値が入っているラベル枠だけを順番通りに取り出す。"""
    labels = []
    for ws in wb_values.worksheets:
        if not ws.print_area:
            continue
        for area in ws.print_area.split(","):
            rng = area.split("!")[-1].replace("$", "")
            min_col, min_row, max_col, max_row = range_boundaries(rng)
            for r0 in range(min_row, max_row + 1, BLOCK_ROWS):
                for c0 in range(min_col, max_col + 1, BLOCK_COLS):
                    name_cell = ws.cell(row=r0, column=c0)
                    name = name_cell.value
                    if name is None:
                        continue
                    fill = copy(name_cell.fill) if name_cell.fill and name_cell.fill.patternType else None
                    labels.append({
                        "source_sheet": ws.title,
                        "name": name,
                        "class_name": ws.cell(row=r0, column=c0 + 1).value,
                        "qty": ws.cell(row=r0 + 1, column=c0).value,
                        "unit": ws.cell(row=r0 + 1, column=c0 + 1).value,
                        "meal": ws.cell(row=r0 + 1, column=c0 + 2).value,
                        "fill": fill,
                    })
    return labels


def _new_sheet(wb):
    ws = wb.create_sheet("印刷用", 0)

    col = GRID_START_COL
    for _ in range(GRID_COLS):
        for width in COL_WIDTHS:
            ws.column_dimensions[get_column_letter(col)].width = width
            col += 1

    ws.page_setup.orientation = "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    for attr, value in PAGE_MARGINS.items():
        setattr(ws.page_margins, attr, value)
    return ws


def _ensure_row_heights(ws, last_set_row, up_to_row):
    """last_set_rowの次から up_to_row まで、行の高さをパターン通りに埋める。

    得意先の切れ目で空けた1行分の隙間（ラベルが書き込まれない行）も、
    ラベル用紙の位置ずれを防ぐためパターン通りの高さにする必要がある。
    """
    for row in range(last_set_row + 1, up_to_row + 1):
        offset = (row - GRID_START_ROW) % BLOCK_ROWS
        ws.row_dimensions[row].height = ROW_HEIGHTS[offset]
    return max(last_set_row, up_to_row)


def _write_label(ws, label, row0, col0):
    fill = label.get("fill")

    name_cell = ws.cell(row=row0, column=col0, value=label["name"])
    name_cell.font = Font(name="メイリオ", size=16, bold=True)
    name_cell.alignment = Alignment(horizontal="left", vertical="center")

    class_cell = ws.cell(row=row0, column=col0 + 1, value=label["class_name"])
    class_cell.font = Font(name="メイリオ", size=16, bold=True)
    class_cell.alignment = Alignment(horizontal="left", vertical="center")
    ws.merge_cells(start_row=row0, start_column=col0 + 1, end_row=row0, end_column=col0 + 2)

    qty_cell = ws.cell(row=row0 + 1, column=col0, value=label["qty"])
    qty_cell.font = Font(name="メイリオ", size=36, bold=True)
    qty_cell.alignment = Alignment(horizontal="right", vertical="center")

    unit_cell = ws.cell(row=row0 + 1, column=col0 + 1, value=label["unit"])
    unit_cell.font = Font(name="メイリオ", size=10, bold=True)
    unit_cell.alignment = Alignment(horizontal="center", vertical="center")

    meal_cell = ws.cell(row=row0 + 1, column=col0 + 2, value=label["meal"])
    meal_cell.font = Font(name="メイリオ", size=12, bold=False)
    meal_cell.alignment = Alignment(horizontal="center", vertical="center")

    if fill:
        for cell in (name_cell, class_cell, qty_cell, unit_cell, meal_cell):
            cell.fill = fill


def _advance_to_row_start(slot):
    remainder = slot % GRID_COLS
    if remainder != 0:
        slot += GRID_COLS - remainder
    return slot


def _group_by_sheet(labels):
    """同じsource_sheet（得意先）が連続する塊ごとにまとめる。抽出順はシート単位なので必ず連続する。"""
    groups = []
    for label in labels:
        if groups and groups[-1][0]["source_sheet"] == label["source_sheet"]:
            groups[-1].append(label)
        else:
            groups.append([label])
    return groups


def pack_labels(wb, labels: list[dict]) -> list[dict]:
    """labelsを1枚の新規シートに詰め直す（wbを直接変更する）。

    24枠（3列×8行）ごとにページ区切り（改ページ）を挿入し、印刷時は元と同じ
    A4 1ページ=24枠のレイアウトになる。UI表示用に詰め先ページ情報を付けて返す。

    同じ得意先（シート）がページをまたがらないよう、得意先の切れ目では
    「次の行頭+1行空け」た位置からその得意先の全件が今のページに収まるかを
    確認し、収まらなければ次のページの先頭から詰め直す。ただし得意先1件だけで
    1ページ（24枠）を超えるボリュームの場合は、新しいページから始めても
    どのみち次ページにまたがってしまうため例外として許容する。
    """
    packed = []
    ws = _new_sheet(wb)
    slot_in_page = 0
    page_no = 1
    last_row_set = GRID_START_ROW - 1
    max_row_in_grid = -1

    groups = _group_by_sheet(labels)

    for group_index, group in enumerate(groups):
        if group_index > 0:
            aligned_slot = _advance_to_row_start(slot_in_page) + GRID_COLS
            if aligned_slot + len(group) <= LABELS_PER_PAGE:
                slot_in_page = aligned_slot
            else:
                slot_in_page = LABELS_PER_PAGE

        for label in group:
            if slot_in_page >= LABELS_PER_PAGE:
                new_page_row_in_grid = page_no * GRID_ROWS
                new_page_row0 = GRID_START_ROW + new_page_row_in_grid * BLOCK_ROWS
                ws.row_breaks.append(Break(id=new_page_row0 - 1))
                page_no += 1
                slot_in_page = 0

            row_in_grid_in_page, col_in_grid = divmod(slot_in_page, GRID_COLS)
            row_in_grid = (page_no - 1) * GRID_ROWS + row_in_grid_in_page
            row0 = GRID_START_ROW + row_in_grid * BLOCK_ROWS
            col0 = GRID_START_COL + col_in_grid * BLOCK_COLS

            last_row_set = _ensure_row_heights(ws, last_row_set, row0 + BLOCK_ROWS - 1)
            _write_label(ws, label, row0, col0)

            packed.append({
                **label,
                "page": page_no,
                "row": row_in_grid_in_page + 1,
                "col": col_in_grid + 1,
            })
            max_row_in_grid = max(max_row_in_grid, row_in_grid)
            slot_in_page += 1

    if max_row_in_grid >= 0:
        last_row = GRID_START_ROW + max_row_in_grid * BLOCK_ROWS + BLOCK_ROWS - 1
        first_col = get_column_letter(GRID_START_COL)
        last_col = get_column_letter(GRID_START_COL + GRID_COLS * BLOCK_COLS - 1)
        ws.print_area = f"{first_col}{GRID_START_ROW}:{last_col}{last_row}"

    return packed


def build_workbook(file_obj):
    """アップロードされたファイルからラベルを抽出し、詰め直した印刷用シートを追加したワークブックを返す。

    戻り値: (変換後のワークブックのバイト列, 詰め直したラベル一覧)
    """
    file_obj.seek(0)
    wb_values = openpyxl.load_workbook(file_obj, data_only=True)
    labels = extract_labels(wb_values)

    file_obj.seek(0)
    wb = openpyxl.load_workbook(file_obj)
    packed = pack_labels(wb, labels)

    # 元シートが軒並みタブ選択状態のまま保存されており、開くと全シートが
    # 選択（グループ化）されてしまうため、印刷用シートだけを選択状態にする。
    for ws in wb.worksheets:
        ws.sheet_view.tabSelected = False
    wb["印刷用"].sheet_view.tabSelected = True
    wb.active = wb.sheetnames.index("印刷用")

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue(), packed
