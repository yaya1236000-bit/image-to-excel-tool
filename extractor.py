"""Trích xuất bố cục trực quan từ ảnh bằng Gemini Vision và phân nhóm ảnh cùng bố cục."""

from __future__ import annotations

import json
import re
import unicodedata
from difflib import SequenceMatcher
from typing import Any

from google import genai
from google.genai import types

DEFAULT_MODEL = "gemini-3.8-flash"
AVAILABLE_MODELS = [
    ("gemini-3.8-flash", "Gemini 3.8 Flash (Chuẩn & Thông minh)"),
    ("gemini-3.1-flash-lite", "Gemini 3.1 Flash-Lite (Nhẹ & Nhanh)"),
]

EXTRACTION_PROMPT = """Bạn là chuyên gia số hóa tài liệu và bảng biểu sang Excel.
Hãy phân tích toàn bộ bố cục trực quan của ảnh theo đúng thứ tự từ trên xuống dưới thành từng KHỐI (blocks) riêng biệt:
- Khối tiêu đề / thông tin đầu trang (type = "header")
- Khối bảng dữ liệu chính và các bảng phụ nếu có (type = "table")
- Khối ghi chú / tổng kết / chữ ký cuối ảnh (type = "note")

YÊU CẦU NGHIÊM NGẶT:
1. Chỉ trả về JSON hợp lệ theo schema sau, không kèm markdown hay giải thích:
{
  "blocks": [
    {
      "type": "header",
      "title": "Thông tin đầu trang",
      "lines": ["Dòng 1", "Dòng 2"]
    },
    {
      "type": "table",
      "title": "Tên bảng (hoặc để rỗng nếu không có)",
      "headers": ["Cột 1", "Cột 2", "Cột 3"],
      "rows": [
        ["Giá trị 1", "Giá trị 2", "Giá trị 3"]
      ],
      "merges": [
        {"row": 0, "col": 0, "rowspan": 1, "colspan": 2}
      ]
    },
    {
      "type": "note",
      "title": "Ghi chú",
      "lines": ["Nội dung ghi chú..."]
    }
  ]
}
2. Giữ nguyên dấu tiếng Việt, chính tả, đơn vị và số liệu như trên ảnh.
3. Trong mỗi khối "table", mọi hàng trong "rows" phải có số phần tử bằng đúng độ dài "headers" (dùng "" cho ô trống).
4. Nếu bảng có ô gộp (merged cells), ghi vào mảng "merges" với chỉ số 0-based: row=0 là hàng headers (nếu có headers), row=1 trở đi là hàng trong rows; chỉ ghi các ô có rowspan > 1 hoặc colspan > 1. Nếu không có ô gộp, trả "merges": [].
5. Không gộp dính tiêu đề đầu trang hoặc ghi chú cuối trang vào bên trong các dòng của bảng dữ liệu.
"""


def _strip_accents(text: str) -> str:
    nfkd = unicodedata.normalize("NFKD", text)
    return "".join(ch for ch in nfkd if not unicodedata.combining(ch))


def normalize_header_text(text: str) -> str:
    cleaned = _strip_accents(str(text or "").strip().lower())
    cleaned = re.sub(r"[^a-z0-9\s]", " ", cleaned)
    return re.sub(r"\s+", " ", cleaned).strip()


def _sanitize_merges(
    merges: Any, total_rows: int, total_cols: int
) -> list[dict[str, int]]:
    """Lọc danh sách ô gộp hợp lệ, không vượt biên và không chồng lấn."""
    if not isinstance(merges, list) or total_rows <= 0 or total_cols <= 0:
        return []

    occupied: set[tuple[int, int]] = set()
    valid: list[dict[str, int]] = []

    for m in merges:
        if not isinstance(m, dict):
            continue
        try:
            r = int(m.get("row", -1))
            c = int(m.get("col", -1))
            rs = int(m.get("rowspan", 1))
            cs = int(m.get("colspan", 1))
        except (TypeError, ValueError):
            continue

        if rs <= 1 and cs <= 1:
            continue
        if r < 0 or c < 0 or r + rs > total_rows or c + cs > total_cols:
            continue

        cells = {(rr, cc) for rr in range(r, r + rs) for cc in range(c, c + cs)}
        if cells & occupied:
            continue
        occupied |= cells
        valid.append({"row": r, "col": c, "rowspan": rs, "colspan": cs})

    return valid


def normalize_blocks(raw_payload: dict[str, Any]) -> list[dict[str, Any]]:
    """Chuẩn hóa cấu trúc blocks trả về từ AI để đảm bảo an toàn khi hiển thị và xuất Excel."""
    raw_blocks = raw_payload.get("blocks", []) if isinstance(raw_payload, dict) else []
    normalized: list[dict[str, Any]] = []

    for blk in raw_blocks:
        if not isinstance(blk, dict):
            continue
        btype = str(blk.get("type", "note")).strip().lower()
        title = str(blk.get("title", "") or "").strip()

        if btype == "table":
            raw_headers = blk.get("headers") or []
            raw_rows = blk.get("rows") or []

            headers = [str(h if h is not None else "").strip() for h in raw_headers] if isinstance(raw_headers, list) else []
            rows: list[list[str]] = []
            if isinstance(raw_rows, list):
                for row in raw_rows:
                    if isinstance(row, list):
                        rows.append([str(v if v is not None else "").strip() for v in row])
                    elif row is not None:
                        rows.append([str(row).strip()])

            max_cols = max([len(headers), *[len(r) for r in rows]], default=0)
            if max_cols == 0:
                continue

            if headers:
                headers = headers + [""] * (max_cols - len(headers))
            rows = [r + [""] * (max_cols - len(r)) for r in rows]

            total_rows = (1 if headers else 0) + len(rows)
            merges = _sanitize_merges(blk.get("merges"), total_rows, max_cols)

            normalized.append(
                {
                    "type": "table",
                    "title": title,
                    "headers": headers,
                    "rows": rows,
                    "merges": merges,
                }
            )
        else:
            norm_type = "header" if btype == "header" else "note"
            raw_lines = blk.get("lines") or []
            if isinstance(raw_lines, str):
                lines = [ln.strip() for ln in raw_lines.splitlines() if ln.strip()]
            elif isinstance(raw_lines, list):
                lines = [str(ln).strip() for ln in raw_lines if ln is not None and str(ln).strip()]
            else:
                lines = []

            if not lines and title:
                lines = [title]
                title = ""
            if lines:
                normalized.append(
                    {
                        "type": norm_type,
                        "title": title,
                        "lines": lines,
                    }
                )

    return normalized


def parse_json_response(raw_text: str) -> dict[str, Any]:
    text = (raw_text or "").strip()
    if text.startswith("```"):
        text = re.sub(r"^```(?:json)?\s*", "", text)
        text = re.sub(r"\s*```$", "", text)
    try:
        return json.loads(text)
    except json.JSONDecodeError:
        match = re.search(r"\{[\s\S]*\}", text)
        if not match:
            raise ValueError("AI không trả về dữ liệu JSON hợp lệ.")
        return json.loads(match.group(0))


def extract_image_layout(
    image_bytes: bytes,
    mime_type: str,
    api_key: str,
    model: str = DEFAULT_MODEL,
) -> list[dict[str, Any]]:
    """Gọi Gemini API trên RAM để trích xuất các khối bố cục từ ảnh."""
    if not api_key or not api_key.strip():
        raise ValueError("Thiếu Gemini API Key. Hãy cấu hình trong Secrets, .env hoặc nhập trên thanh bên.")

    client = genai.Client(api_key=api_key.strip())
    response = client.models.generate_content(
        model=model,
        contents=[
            types.Part.from_text(text=EXTRACTION_PROMPT),
            types.Part.from_bytes(data=image_bytes, mime_type=mime_type or "image/png"),
        ],
        config=types.GenerateContentConfig(
            temperature=0.1,
            response_mime_type="application/json",
        ),
    )

    raw_text = getattr(response, "text", None) or ""
    if not raw_text.strip():
        raise ValueError("Gemini API không trả về nội dung cho ảnh này.")

    payload = parse_json_response(raw_text)
    blocks = normalize_blocks(payload)
    if not blocks:
        raise ValueError("Không trích xuất được nội dung nào từ ảnh.")
    return blocks


def get_primary_table_index(blocks: list[dict[str, Any]]) -> int | None:
    """Tìm chỉ số bảng chính (bảng có nhiều ô dữ liệu nhất) trong danh sách blocks."""
    best_idx: int | None = None
    best_score = -1
    for idx, blk in enumerate(blocks):
        if blk.get("type") != "table":
            continue
        col_count = len(blk.get("headers") or (blk.get("rows")[0] if blk.get("rows") else []))
        row_count = len(blk.get("rows") or [])
        score = col_count * max(row_count, 1)
        if score > best_score:
            best_score = score
            best_idx = idx
    return best_idx


def _headers_are_similar(h1: list[str], h2: list[str]) -> bool:
    if len(h1) != len(h2) or not h1:
        return False

    norm1 = [normalize_header_text(x) for x in h1]
    norm2 = [normalize_header_text(x) for x in h2]
    if norm1 == norm2:
        return True

    # Nếu cả hai đều không có tiêu đề chữ, không tự ý gộp mù
    if not any(norm1) or not any(norm2):
        return False

    matched = 0
    for a, b in zip(norm1, norm2):
        if a == b:
            matched += 1
        elif a and b and SequenceMatcher(None, a, b).ratio() >= 0.78:
            matched += 1

    return (matched / len(norm1)) >= 0.75


def group_similar_layouts(items: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Phân nhóm các ảnh đã trích xuất dựa theo cấu trúc tiêu đề/cột của bảng chính.

    Mỗi item đầu vào có dạng: {"filename": str, "blocks": list[dict]}.
    """
    groups: list[dict[str, Any]] = []

    for item in items:
        blocks = item.get("blocks") or []
        primary_idx = get_primary_table_index(blocks)

        if primary_idx is None:
            groups.append(
                {
                    "group_id": len(groups) + 1,
                    "is_mergeable": False,
                    "headers": [],
                    "layout_label": f"Nội dung tự do ({item.get('filename', '')})",
                    "items": [{"item": item, "primary_table_idx": None}],
                }
            )
            continue

        primary_tbl = blocks[primary_idx]
        headers = primary_tbl.get("headers") or []
        if not any(str(h).strip() for h in headers):
            # Không có dòng tiêu đề rõ ràng -> tách nhóm riêng để tránh gộp nhầm
            groups.append(
                {
                    "group_id": len(groups) + 1,
                    "is_mergeable": False,
                    "headers": headers,
                    "layout_label": f"Bảng không tiêu đề ({item.get('filename', '')})",
                    "items": [{"item": item, "primary_table_idx": primary_idx}],
                }
            )
            continue

        placed = False
        for grp in groups:
            if grp["is_mergeable"] and _headers_are_similar(grp["headers"], headers):
                grp["items"].append({"item": item, "primary_table_idx": primary_idx})
                placed = True
                break

        if not placed:
            preview_cols = " | ".join(h for h in headers[:5] if h)
            if len(headers) > 5:
                preview_cols += f" | ... ({len(headers)} cột)"
            groups.append(
                {
                    "group_id": len(groups) + 1,
                    "is_mergeable": True,
                    "headers": list(headers),
                    "layout_label": preview_cols or f"Bảng {len(headers)} cột",
                    "items": [{"item": item, "primary_table_idx": primary_idx}],
                }
            )

    return groups
