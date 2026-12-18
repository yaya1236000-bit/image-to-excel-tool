"""Tạo file Excel (.xlsx) hoàn toàn trên RAM (io.BytesIO) bằng openpyxl.

Tuân thủ:
- Font Arial chuyên nghiệp, định dạng chuẩn chữ/số/năm/phần trăm.
- Khoảng cách dòng rõ ràng giữa từng khối, từng ảnh, từng nhóm bố cục.
- Hỗ trợ ô gộp (merged cells), gộp ảnh cùng bố cục, cột Nguồn ảnh.
- Chữ ký thương hiệu cuối mỗi sheet: "Xuất từ Image To Excel Tool - by Đỗ Thế Khải".
"""

from __future__ import annotations

import io
import re
from typing import Any

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from extractor import group_similar_layouts

# Khoảng cách chuẩn (số dòng trống)
BLOCK_GAP_ROWS = 2          # 1-2 dòng trống giữa các khối trong cùng 1 ảnh
IMAGE_GAP_ROWS = 3          # 2-3 dòng trống giữa các ảnh trong chế độ 1 sheet
MERGED_IMAGE_GAP_ROWS = 1   # 1 dòng trống ngăn cách nhẹ giữa dữ liệu từng ảnh khi gộp cùng bố cục
GROUP_GAP_ROWS = 3          # 3 dòng trống giữa các nhóm ảnh khác bố cục
FOOTER_GAP_ROWS = 2         # 2 dòng trống trước dòng thương hiệu cuối mỗi sheet

BRAND_FOOTER_TEXT = "Xuất từ Image To Excel Tool - by Đỗ Thế Khải"

# Styles chuẩn (Arial)
FONT_FAMILY = "Arial"
THIN_SIDE = Side(style="thin", color="CBD5E1")
CELL_BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)

FONT_IMAGE_BANNER = Font(name=FONT_FAMILY, size=11, bold=True, color="0F766E")
FILL_IMAGE_BANNER = PatternFill(start_color="E6F4F1", end_color="E6F4F1", fill_type="solid")

FONT_BLOCK_TITLE = Font(name=FONT_FAMILY, size=11, bold=True, color="0F172A")
FONT_HEADER_PRIMARY = Font(name=FONT_FAMILY, size=12, bold=True, color="0F172A")
FONT_HEADER_SUB = Font(name=FONT_FAMILY, size=10, bold=False, color="334155")
FONT_NOTE = Font(name=FONT_FAMILY, size=10, italic=True, color="475569")

FONT_TABLE_HEADER = Font(name=FONT_FAMILY, size=10, bold=True, color="0F172A")
FILL_TABLE_HEADER = PatternFill(start_color="E8F1FA", end_color="E8F1FA", fill_type="solid")
FONT_TABLE_CELL = Font(name=FONT_FAMILY, size=10, bold=False, color="111827")
FONT_SOURCE_CELL = Font(name=FONT_FAMILY, size=10, bold=False, color="334155")

FONT_BRAND_FOOTER = Font(name=FONT_FAMILY, size=9, italic=True, color="6B7280")

ALIGN_LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)
ALIGN_RIGHT = Alignment(horizontal="right", vertical="center", wrap_text=True)
ALIGN_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)


def sanitize_sheet_name(name: str, used_names: set[str]) -> str:
    """Chuyển tên file thành tên sheet hợp lệ của Excel (<= 31 ký tự, không trùng)."""
    base = re.sub(r"\.[^.]+$", "", str(name or "Sheet")).strip()
    base = re.sub(r"[\\/*?:\[\]]", "_", base)
    base = re.sub(r"\s+", " ", base).strip() or "Sheet"
    base = base[:31]

    candidate = base
    counter = 2
    while candidate.lower() in used_names:
        suffix = f"_{counter}"
        candidate = f"{base[: 31 - len(suffix)]}{suffix}"
        counter += 1

    used_names.add(candidate.lower())
    return candidate


def parse_cell_value(raw: Any) -> tuple[Any, str | None, Alignment]:
    """Chuẩn hóa giá trị ô sang kiểu số/phần trăm/chuỗi phù hợp chuẩn xlsx."""
    if raw is None:
        return "", None, ALIGN_LEFT
    if isinstance(raw, (int, float)) and not isinstance(raw, bool):
        fmt = "#,##0" if isinstance(raw, int) else "#,##0.##"
        return raw, fmt, ALIGN_RIGHT

    text = str(raw).strip()
    if not text:
        return "", None, ALIGN_LEFT

    compact = re.sub(r"\s+", "", text)

    # Giữ mã có số 0 đứng đầu (VD: 0912345678, 001) hoặc năm 4 chữ số (1900-2099) dạng text
    if re.fullmatch(r"0\d+", compact):
        return text, "@", ALIGN_LEFT
    if re.fullmatch(r"(19|20)\d{2}", compact):
        return text, "@", ALIGN_CENTER

    # Phần trăm (VD: 15%, 12.5%, 12,5%)
    pct_match = re.fullmatch(r"(-?\d+(?:[.,]\d+)?)%", compact)
    if pct_match:
        num = float(pct_match.group(1).replace(",", ".")) / 100.0
        return num, "0.0%", ALIGN_RIGHT

    # Số nguyên thuần (tránh nhầm số quá dài như CCCD/mã đơn >= 12 chữ số)
    if re.fullmatch(r"-?\d{1,11}", compact):
        return int(compact), "#,##0", ALIGN_RIGHT

    # Số thập phân chuẩn dấu chấm (VD: 1250.5)
    if re.fullmatch(r"-?\d+\.\d{1,4}", compact) and not re.fullmatch(r"-?\d{1,3}\.\d{3}", compact):
        return float(compact), "#,##0.##", ALIGN_RIGHT

    # Định dạng hàng nghìn dấu chấm kiểu Việt Nam (VD: 1.850.000 hoặc 1.850.000,5)
    if re.fullmatch(r"-?\d{1,3}(?:\.\d{3})+(?:,\d+)?", compact):
        normalized = compact.replace(".", "").replace(",", ".")
        if "." in normalized:
            return float(normalized), "#,##0.##", ALIGN_RIGHT
        return int(normalized), "#,##0", ALIGN_RIGHT

    # Định dạng hàng nghìn dấu phẩy kiểu quốc tế (VD: 1,850,000 hoặc 1,850,000.50)
    if re.fullmatch(r"-?\d{1,3}(?:,\d{3})+(?:\.\d+)?", compact):
        normalized = compact.replace(",", "")
        if "." in normalized:
            return float(normalized), "#,##0.##", ALIGN_RIGHT
        return int(normalized), "#,##0", ALIGN_RIGHT

    return text, None, ALIGN_LEFT


def _write_banner_row(ws: Worksheet, row_idx: int, text: str, span_cols: int = 1) -> int:
    """Ghi 1 dòng tiêu đề banner nổi bật (tên file ảnh hoặc tên nhóm bố cục)."""
    cell = ws.cell(row=row_idx, column=1, value=text)
    cell.font = FONT_IMAGE_BANNER
    cell.fill = FILL_IMAGE_BANNER
    cell.alignment = ALIGN_LEFT
    ws.row_dimensions[row_idx].height = 24

    if span_cols > 1:
        for c in range(2, span_cols + 1):
            ws.cell(row=row_idx, column=c).fill = FILL_IMAGE_BANNER
        ws.merge_cells(start_row=row_idx, start_column=1, end_row=row_idx, end_column=span_cols)

    return row_idx + 1


def _write_text_block(ws: Worksheet, start_row: int, block: dict[str, Any]) -> int:
    """Ghi khối header hoặc note (không đóng khung bảng)."""
    r = start_row
    btype = block.get("type", "note")
    title = str(block.get("title") or "").strip()
    lines = [str(ln).strip() for ln in (block.get("lines") or []) if str(ln).strip()]

    if title and btype == "note":
        c = ws.cell(row=r, column=1, value=title)
        c.font = FONT_BLOCK_TITLE
        c.alignment = ALIGN_LEFT
        ws.row_dimensions[r].height = 20
        r += 1

    for idx, line in enumerate(lines):
        c = ws.cell(row=r, column=1, value=line)
        if btype == "header":
            c.font = FONT_HEADER_PRIMARY if idx == 0 else FONT_HEADER_SUB
            ws.row_dimensions[r].height = 22 if idx == 0 else 19
        else:
            c.font = FONT_NOTE
            ws.row_dimensions[r].height = 19
        c.alignment = ALIGN_LEFT
        r += 1

    return r


def _apply_table_merges(
    ws: Worksheet,
    table_start_row: int,
    col_offset: int,
    merges: list[dict[str, int]],
    total_rows: int,
    total_cols: int,
) -> None:
    """Áp dụng các ô gộp hợp lệ cho bảng, giữ nguyên giá trị ở ô neo góc trên-trái."""
    for m in merges or []:
        r = m.get("row", -1)
        c = m.get("col", -1)
        rs = m.get("rowspan", 1)
        cs = m.get("colspan", 1)
        if rs <= 1 and cs <= 1:
            continue
        if r < 0 or c < 0 or r + rs > total_rows or c + cs > total_cols:
            continue

        start_r = table_start_row + r
        end_r = start_r + rs - 1
        start_c = 1 + col_offset + c
        end_c = start_c + cs - 1

        # Xóa giá trị các ô phụ trước khi gộp (tránh xung đột openpyxl)
        for rr in range(start_r, end_r + 1):
            for cc in range(start_c, end_c + 1):
                if rr == start_r and cc == start_c:
                    continue
                ws.cell(row=rr, column=cc).value = None
                ws.cell(row=rr, column=cc).border = CELL_BORDER

        ws.merge_cells(start_row=start_r, start_column=start_c, end_row=end_r, end_column=end_c)


def _write_table_block(
    ws: Worksheet,
    start_row: int,
    block: dict[str, Any],
    width_tracker: dict[int, int],
) -> int:
    """Ghi 1 khối bảng có định dạng tiêu đề, kẻ viền, kiểu số/chữ và ô gộp."""
    r = start_row
    title = str(block.get("title") or "").strip()
    headers = list(block.get("headers") or [])
    rows = [list(row) for row in (block.get("rows") or [])]
    merges = list(block.get("merges") or [])

    if title:
        c = ws.cell(row=r, column=1, value=title)
        c.font = FONT_BLOCK_TITLE
        c.alignment = ALIGN_LEFT
        ws.row_dimensions[r].height = 20
        r += 1

    table_start_row = r
    max_cols = max([len(headers), *[len(row) for row in rows]], default=0)
    if max_cols == 0:
        return r

    # Dòng tiêu đề bảng
    if headers:
        ws.row_dimensions[r].height = 24
        for c_idx in range(max_cols):
            val = headers[c_idx] if c_idx < len(headers) else ""
            cell = ws.cell(row=r, column=c_idx + 1, value=val)
            cell.font = FONT_TABLE_HEADER
            cell.fill = FILL_TABLE_HEADER
            cell.border = CELL_BORDER
            cell.alignment = ALIGN_CENTER
            width_tracker[c_idx + 1] = max(width_tracker.get(c_idx + 1, 10), len(str(val)) + 4)
        r += 1

    # Các dòng dữ liệu
    for row_vals in rows:
        ws.row_dimensions[r].height = 20
        for c_idx in range(max_cols):
            raw_val = row_vals[c_idx] if c_idx < len(row_vals) else ""
            parsed, num_fmt, align = parse_cell_value(raw_val)
            cell = ws.cell(row=r, column=c_idx + 1, value=parsed)
            cell.font = FONT_TABLE_CELL
            cell.border = CELL_BORDER
            cell.alignment = align
            if num_fmt:
                cell.number_format = num_fmt
            display_len = max((len(part) for part in str(raw_val).splitlines()), default=0)
            width_tracker[c_idx + 1] = max(width_tracker.get(c_idx + 1, 10), display_len + 3)
        r += 1

    total_rows = (1 if headers else 0) + len(rows)
    _apply_table_merges(ws, table_start_row, 0, merges, total_rows, max_cols)
    return r


def _write_blocks_for_image(
    ws: Worksheet,
    start_row: int,
    blocks: list[dict[str, Any]],
    width_tracker: dict[int, int],
) -> int:
    """Ghi tất cả các khối của 1 ảnh, chừa BLOCK_GAP_ROWS (2 dòng trống) giữa từng khối."""
    r = start_row
    for b_idx, blk in enumerate(blocks):
        if b_idx > 0:
            r += BLOCK_GAP_ROWS
        if blk.get("type") == "table":
            r = _write_table_block(ws, r, blk, width_tracker)
        else:
            r = _write_text_block(ws, r, blk)
    return r


def _write_merged_group(
    ws: Worksheet,
    start_row: int,
    group: dict[str, Any],
    include_source_col: bool,
    width_tracker: dict[int, int],
) -> int:
    """Ghi 1 nhóm các ảnh có cùng bố cục vào 1 bảng thống nhất.

    - Không lặp lại dòng tiêu đề cột.
    - Tùy chọn thêm cột 'Nguồn ảnh' ở cột đầu tiên.
    - Chừa MERGED_IMAGE_GAP_ROWS (1 dòng trống) ngăn cách nhẹ giữa dữ liệu từng ảnh.
    """
    r = start_row
    entries = group["items"]
    headers = list(group["headers"])

    # Nếu nhóm chỉ có 1 ảnh hoặc không phải bảng chuẩn để gộp, ghi đầy đủ các khối của ảnh đó
    if not group["is_mergeable"] or len(entries) == 1:
        entry = entries[0]
        item = entry["item"]
        max_cols = _estimate_item_cols(item)
        if len(entries) == 1:
            r = _write_banner_row(ws, r, f"Ảnh: {item['filename']}", span_cols=max(max_cols, 2))
            r += 1
        return _write_blocks_for_image(ws, r, item.get("blocks") or [], width_tracker)

    # Nhóm có >= 2 ảnh cùng bố cục bảng
    final_headers = (["Nguồn ảnh"] + headers) if include_source_col else headers
    col_offset = 1 if include_source_col else 0
    total_cols = len(final_headers)

    filenames = [e["item"]["filename"] for e in entries]
    r = _write_banner_row(
        ws,
        r,
        f"Nhóm bố cục {group['group_id']} ({len(entries)} ảnh: {', '.join(filenames)})",
        span_cols=max(total_cols, 2),
    )
    r += 1

    # Ghi 1 dòng tiêu đề thống nhất duy nhất
    ws.row_dimensions[r].height = 24
    for c_idx, h_val in enumerate(final_headers):
        cell = ws.cell(row=r, column=c_idx + 1, value=h_val)
        cell.font = FONT_TABLE_HEADER
        cell.fill = FILL_TABLE_HEADER
        cell.border = CELL_BORDER
        cell.alignment = ALIGN_CENTER
        width_tracker[c_idx + 1] = max(width_tracker.get(c_idx + 1, 10), len(str(h_val)) + 4)
    r += 1

    extra_blocks_by_image: list[tuple[str, list[dict[str, Any]]]] = []

    for e_idx, entry in enumerate(entries):
        if e_idx > 0:
            # Chừa 1 dòng trống ngăn cách nhẹ giữa dữ liệu của từng ảnh
            ws.row_dimensions[r].height = 12
            r += MERGED_IMAGE_GAP_ROWS

        item = entry["item"]
        fname = item["filename"]
        blocks = item.get("blocks") or []
        p_idx = entry["primary_table_idx"]
        primary_tbl = blocks[p_idx]

        rows = [list(row) for row in (primary_tbl.get("rows") or [])]
        raw_merges = list(primary_tbl.get("merges") or [])
        has_header = bool(primary_tbl.get("headers"))

        img_data_start_row = r
        for row_vals in rows:
            ws.row_dimensions[r].height = 20
            if include_source_col:
                src_cell = ws.cell(row=r, column=1, value=fname)
                src_cell.font = FONT_SOURCE_CELL
                src_cell.border = CELL_BORDER
                src_cell.alignment = ALIGN_LEFT
                width_tracker[1] = max(width_tracker.get(1, 14), len(fname) + 3)

            for c_idx in range(len(headers)):
                raw_val = row_vals[c_idx] if c_idx < len(row_vals) else ""
                parsed, num_fmt, align = parse_cell_value(raw_val)
                cell = ws.cell(row=r, column=c_idx + 1 + col_offset, value=parsed)
                cell.font = FONT_TABLE_CELL
                cell.border = CELL_BORDER
                cell.alignment = align
                if num_fmt:
                    cell.number_format = num_fmt
                display_len = max((len(part) for part in str(raw_val).splitlines()), default=0)
                width_tracker[c_idx + 1 + col_offset] = max(
                    width_tracker.get(c_idx + 1 + col_offset, 10), display_len + 3
                )
            r += 1

        # Áp dụng ô gộp thuộc vùng dữ liệu của ảnh này (dịch chỉ số hàng/cột tương ứng)
        data_merges = []
        for m in raw_merges:
            mr = m.get("row", -1)
            if has_header:
                if mr == 0:
                    continue
                mr = mr - 1
            data_merges.append(
                {
                    "row": mr,
                    "col": m.get("col", 0),
                    "rowspan": m.get("rowspan", 1),
                    "colspan": m.get("colspan", 1),
                }
            )
        _apply_table_merges(ws, img_data_start_row, col_offset, data_merges, len(rows), len(headers))

        # Thu thập các khối phụ (header/note/bảng phụ) nếu có để không làm mất thông tin
        extras = [b for idx, b in enumerate(blocks) if idx != p_idx]
        if extras:
            extra_blocks_by_image.append((fname, extras))

    # Ghi các khối thông tin bổ sung / ghi chú bên dưới bảng gộp (cách 2 dòng trống)
    for fname, extras in extra_blocks_by_image:
        r += BLOCK_GAP_ROWS
        c = ws.cell(row=r, column=1, value=f"Thông tin bổ sung — {fname}")
        c.font = FONT_BLOCK_TITLE
        c.alignment = ALIGN_LEFT
        ws.row_dimensions[r].height = 20
        r += 1
        r = _write_blocks_for_image(ws, r, extras, width_tracker)

    return r


def _estimate_item_cols(item: dict[str, Any]) -> int:
    max_cols = 1
    for blk in item.get("blocks") or []:
        if blk.get("type") == "table":
            c = max(
                len(blk.get("headers") or []),
                max((len(r) for r in (blk.get("rows") or [])), default=0),
            )
            max_cols = max(max_cols, c)
    return max_cols


def _append_brand_footer(ws: Worksheet, next_row: int) -> int:
    """Chừa đúng FOOTER_GAP_ROWS (2 dòng trống) rồi ghi chữ ký thương hiệu cuối sheet."""
    footer_row = next_row + FOOTER_GAP_ROWS
    cell = ws.cell(row=footer_row, column=1, value=BRAND_FOOTER_TEXT)
    cell.font = FONT_BRAND_FOOTER
    cell.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[footer_row].height = 18
    return footer_row


def _finalize_sheet_layout(ws: Worksheet, width_tracker: dict[int, int]) -> None:
    """Căn chỉnh độ rộng cột tự động và bật gridlines."""
    ws.views.sheetView[0].showGridLines = True
    if not width_tracker:
        ws.column_dimensions["A"].width = 45
        return

    for col_idx, raw_w in width_tracker.items():
        col_letter = get_column_letter(col_idx)
        ws.column_dimensions[col_letter].width = max(10, min(raw_w, 48))


def build_excel_bytes(
    items: list[dict[str, Any]],
    export_mode: str = "single_sheet",
    merge_same_layout: bool = False,
    include_source_col: bool = True,
) -> bytes:
    """Xuất workbook Excel hoàn chỉnh ra bytes trên RAM.

    Args:
        items: Danh sách [{"filename": str, "blocks": list[dict]}].
        export_mode: "single_sheet" (Tất cả vào 1 sheet) hoặc "per_image" (Mỗi ảnh 1 sheet riêng).
        merge_same_layout: True để tự động gộp các ảnh cùng bố cục vào chung 1 bảng.
        include_source_col: True để thêm cột 'Nguồn ảnh' khi gộp các ảnh cùng bố cục.
    """
    if not items:
        raise ValueError("Chưa có dữ liệu ảnh nào để xuất Excel.")

    wb = Workbook()
    # Xóa sheet trống mặc định sau khi tạo các sheet thật
    default_ws = wb.active
    used_sheet_names: set[str] = set()

    if merge_same_layout:
        groups = group_similar_layouts(items)

        if export_mode == "per_image":
            # Khi chọn nhiều sheet + bật gộp: mỗi nhóm cùng bố cục 1 sheet riêng
            for grp in groups:
                if len(grp["items"]) == 1:
                    raw_name = grp["items"][0]["item"]["filename"]
                else:
                    raw_name = f"Nhom_{grp['group_id']}_{len(grp['items'])}anh"
                sheet_name = sanitize_sheet_name(raw_name, used_sheet_names)
                ws = wb.create_sheet(title=sheet_name)
                width_tracker: dict[int, int] = {}
                next_row = _write_merged_group(ws, 1, grp, include_source_col, width_tracker)
                _append_brand_footer(ws, next_row)
                _finalize_sheet_layout(ws, width_tracker)
        else:
            # Tất cả vào 1 sheet: nhóm cùng bố cục gộp chung 1 bảng, khác bố cục cách 3 dòng trống
            sheet_name = sanitize_sheet_name("TongHop", used_sheet_names)
            ws = wb.create_sheet(title=sheet_name)
            width_tracker = {}
            next_row = 1
            for g_idx, grp in enumerate(groups):
                if g_idx > 0:
                    next_row += GROUP_GAP_ROWS
                next_row = _write_merged_group(ws, next_row, grp, include_source_col, width_tracker)
            _append_brand_footer(ws, next_row)
            _finalize_sheet_layout(ws, width_tracker)
    else:
        if export_mode == "per_image":
            for item in items:
                sheet_name = sanitize_sheet_name(item["filename"], used_sheet_names)
                ws = wb.create_sheet(title=sheet_name)
                width_tracker = {}
                next_row = _write_blocks_for_image(ws, 1, item.get("blocks") or [], width_tracker)
                _append_brand_footer(ws, next_row)
                _finalize_sheet_layout(ws, width_tracker)
        else:
            sheet_name = sanitize_sheet_name("KetQua", used_sheet_names)
            ws = wb.create_sheet(title=sheet_name)
            width_tracker = {}
            next_row = 1
            for i_idx, item in enumerate(items):
                if i_idx > 0:
                    next_row += IMAGE_GAP_ROWS
                if len(items) > 1:
                    span = max(_estimate_item_cols(item), 2)
                    next_row = _write_banner_row(ws, next_row, f"Ảnh: {item['filename']}", span_cols=span)
                    next_row += 1
                next_row = _write_blocks_for_image(ws, next_row, item.get("blocks") or [], width_tracker)
            _append_brand_footer(ws, next_row)
            _finalize_sheet_layout(ws, width_tracker)

    wb.remove(default_ws)

    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer.getvalue()
