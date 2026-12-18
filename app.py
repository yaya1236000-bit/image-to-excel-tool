"""Image To Excel Tool — by Đỗ Thế Khải.

Ứng dụng Streamlit chuyển ảnh bảng biểu/hóa đơn thành file Excel (.xlsx)
bám sát bố cục gốc, hỗ trợ gộp nhiều ảnh cùng bố cục, xử lý 100% trên RAM.
"""

from __future__ import annotations

import copy
import io
import os
from datetime import datetime
from typing import Any

import pandas as pd
import streamlit as st
from dotenv import load_dotenv
from PIL import Image

from excel_builder import build_excel_bytes
from extractor import (
    AVAILABLE_MODELS,
    DEFAULT_MODEL,
    extract_image_layout,
    group_similar_layouts,
)

# Nạp biến môi trường từ .env khi chạy cục bộ (không lỗi nếu thiếu file)
load_dotenv()

st.set_page_config(
    page_title="Image To Excel Tool — by Đỗ Thế Khải",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

# CSS tối giản, gọn đẹp cho cả PC và điện thoại
st.markdown(
    """
    <style>
      .app-title {
        font-size: 1.9rem;
        font-weight: 700;
        color: #0F172A;
        margin-bottom: 0.1rem;
        line-height: 1.2;
      }
      .app-brand {
        font-size: 0.95rem;
        font-weight: 600;
        color: #0F766E;
        margin-bottom: 0.6rem;
      }
      .app-desc {
        font-size: 0.92rem;
        color: #475569;
        margin-bottom: 1.1rem;
      }
      .sidebar-brand {
        margin-top: 1.2rem;
        padding-top: 0.75rem;
        border-top: 1px solid #E2E8F0;
        font-size: 0.85rem;
        font-weight: 600;
        color: #0F766E;
        text-align: center;
      }
      .app-footer {
        margin-top: 2.5rem;
        padding: 1rem 0 0.5rem 0;
        border-top: 1px solid #E2E8F0;
        text-align: center;
        font-size: 0.85rem;
        color: #64748B;
      }
      .app-footer strong {
        color: #0F766E;
      }
      @media (max-width: 768px) {
        .app-title { font-size: 1.45rem; }
      }
    </style>
    """,
    unsafe_allow_html=True,
)


def resolve_api_key() -> tuple[str, str]:
    """Đọc GEMINI_API_KEY theo thứ tự: st.secrets -> env/.env -> input tạm sidebar."""
    # 1. Streamlit Cloud Secrets
    try:
        secret_key = st.secrets.get("GEMINI_API_KEY", "")
        if secret_key and str(secret_key).strip():
            return str(secret_key).strip(), "secrets"
    except Exception:
        pass

    # 2. Biến môi trường hoặc file .env (local)
    env_key = os.getenv("GEMINI_API_KEY", "").strip()
    if env_key:
        return env_key, "env"

    # 3. Ô nhập tạm trên sidebar
    manual_key = st.session_state.get("manual_gemini_api_key", "").strip()
    if manual_key:
        return manual_key, "manual"

    return "", "none"


def _make_unique_columns(headers: list[str], col_count: int) -> list[str]:
    """Tạo tên cột duy nhất cho DataFrame hiển thị trong st.data_editor."""
    raw = list(headers) if headers else [f"Cột {i + 1}" for i in range(col_count)]
    if len(raw) < col_count:
        raw += [f"Cột {i + 1}" for i in range(len(raw), col_count)]

    seen: dict[str, int] = {}
    unique_cols: list[str] = []
    for idx, col in enumerate(raw):
        base = str(col).strip() or f"Cột {idx + 1}"
        count = seen.get(base, 0) + 1
        seen[base] = count
        unique_cols.append(base if count == 1 else f"{base} ({count})")
    return unique_cols


def _build_demo_items() -> list[dict[str, Any]]:
    """Dữ liệu mẫu 3 ảnh (2 ảnh cùng bố cục hóa đơn + 1 ảnh tổng kết khác bố cục) để thử nghiệm nhanh."""
    return [
        {
            "filename": "hoa_don_thang_11.png",
            "image_bytes": None,
            "blocks": [
                {
                    "type": "header",
                    "title": "Thông tin đầu trang",
                    "lines": ["CÔNG TY TNHH THIẾT BỊ SỐ", "BẢNG KÊ BÁN HÀNG THÁNG 11/2026"],
                },
                {
                    "type": "table",
                    "title": "Chi tiết đơn hàng",
                    "headers": ["STT", "Sản phẩm", "Số lượng", "Đơn giá", "Thành tiền"],
                    "rows": [
                        ["1", "Bàn phím cơ Keychron", "2", "1.850.000", "3.700.000"],
                        ["2", "Chuột Logitech MX3", "1", "2.100.000", "2.100.000"],
                    ],
                    "merges": [],
                },
                {
                    "type": "note",
                    "title": "Ghi chú",
                    "lines": ["Giá trên đã bao gồm thuế VAT 10%."],
                },
            ],
        },
        {
            "filename": "hoa_don_thang_12.png",
            "image_bytes": None,
            "blocks": [
                {
                    "type": "header",
                    "title": "Thông tin đầu trang",
                    "lines": ["CÔNG TY TNHH THIẾT BỊ SỐ", "BẢNG KÊ BÁN HÀNG THÁNG 12/2026"],
                },
                {
                    "type": "table",
                    "title": "Chi tiết đơn hàng",
                    "headers": ["STT", "Sản phẩm", "Số lượng", "Đơn giá", "Thành tiền"],
                    "rows": [
                        ["1", "Màn hình Dell 27 inch", "1", "6.400.000", "6.400.000"],
                        ["2", "Tai nghe Sony WH1000", "3", "4.500.000", "13.500.000"],
                    ],
                    "merges": [],
                },
            ],
        },
        {
            "filename": "ghi_chu_nhan_su.png",
            "image_bytes": None,
            "blocks": [
                {
                    "type": "header",
                    "title": "Tiêu đề",
                    "lines": ["DANH SÁCH PHỤ TRÁCH KIỂM KÊ"],
                },
                {
                    "type": "table",
                    "title": "",
                    "headers": ["Họ tên", "Bộ phận", "SĐT"],
                    "rows": [
                        ["Nguyễn Văn A", "Kế toán", "0912345678"],
                        ["Trần Thị B", "Kho vận", "0987654321"],
                    ],
                    "merges": [],
                },
            ],
        },
    ]


def _render_sidebar() -> dict[str, Any]:
    with st.sidebar:
        st.header("⚙️ Cấu hình")

        api_key, source = resolve_api_key()
        if source == "secrets":
            st.success("API Key: Đang dùng từ Streamlit Secrets")
        elif source == "env":
            st.success("API Key: Đang dùng từ .env / môi trường")
        else:
            st.text_input(
                "Gemini API Key (nhập tạm)",
                type="password",
                key="manual_gemini_api_key",
                placeholder="AIzaSy...",
                help="Key chỉ lưu tạm trong phiên hiện tại, không ghi xuống ổ đĩa.",
            )
            api_key, source = resolve_api_key()

        model_ids = [m[0] for m in AVAILABLE_MODELS]
        model_labels = {m[0]: m[1] for m in AVAILABLE_MODELS}
        selected_model = st.selectbox(
            "Model AI Vision",
            options=model_ids,
            index=model_ids.index(DEFAULT_MODEL),
            format_func=lambda m: model_labels[m],
        )

        st.divider()
        st.subheader("📑 Tùy chọn xuất Excel")

        export_choice = st.radio(
            "Chế độ sắp xếp sheet (khi tải nhiều ảnh)",
            options=["Tất cả vào 1 sheet", "Mỗi ảnh 1 sheet riêng"],
            index=0,
        )
        export_mode = "single_sheet" if export_choice == "Tất cả vào 1 sheet" else "per_image"

        merge_same_layout = st.toggle(
            "Gộp các ảnh cùng bố cục",
            value=False,
            help="Tự động nhận diện các ảnh có cấu trúc bảng/tiêu đề giống nhau để gộp vào 1 bảng thống nhất.",
        )

        include_source_col = True
        if merge_same_layout:
            include_source_col = st.checkbox(
                "Thêm cột 'Nguồn ảnh' để đối chiếu",
                value=True,
            )

        st.markdown('<div class="sidebar-brand">by Đỗ Thế Khải</div>', unsafe_allow_html=True)

    return {
        "api_key": api_key,
        "model": selected_model,
        "export_mode": export_mode,
        "merge_same_layout": merge_same_layout,
        "include_source_col": include_source_col,
    }


def _render_editable_results(items: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Hiển thị xem trước & cho phép sửa tay trực tiếp từng khối/bảng trước khi tải Excel."""
    edited_items: list[dict[str, Any]] = []

    tab_labels = [f"🖼️ {it['filename']}" for it in items]
    tabs = st.tabs(tab_labels)

    for i_idx, (tab, item) in enumerate(zip(tabs, items)):
        with tab:
            if item.get("image_bytes"):
                with st.expander("Xem ảnh gốc", expanded=False):
                    try:
                        img = Image.open(io.BytesIO(item["image_bytes"]))
                        st.image(img, use_container_width=True)
                    except Exception:
                        st.caption("Không thể hiển thị xem trước ảnh.")

            updated_blocks: list[dict[str, Any]] = []
            blocks = item.get("blocks") or []

            for b_idx, blk in enumerate(blocks):
                btype = blk.get("type", "note")
                title = blk.get("title", "")

                if btype == "table":
                    label = f"📋 Bảng {b_idx + 1}" + (f": {title}" if title else "")
                    st.markdown(f"**{label}**")
                    headers = list(blk.get("headers") or [])
                    rows = [list(r) for r in (blk.get("rows") or [])]
                    max_cols = max([len(headers), *[len(r) for r in rows]], default=1)
                    col_names = _make_unique_columns(headers, max_cols)

                    normalized_rows = [r + [""] * (max_cols - len(r)) for r in rows]
                    df = pd.DataFrame(normalized_rows, columns=col_names)

                    edited_df = st.data_editor(
                        df,
                        key=f"tbl_editor_{i_idx}_{b_idx}",
                        num_rows="dynamic",
                        use_container_width=True,
                        hide_index=True,
                    )

                    new_rows = [
                        ["" if pd.isna(v) else str(v) for v in row]
                        for row in edited_df.values.tolist()
                    ]
                    updated_blocks.append(
                        {
                            "type": "table",
                            "title": title,
                            "headers": headers if headers else col_names,
                            "rows": new_rows,
                            "merges": copy.deepcopy(blk.get("merges") or []),
                        }
                    )
                else:
                    badge = "🏷️ Đầu trang / Tiêu đề" if btype == "header" else "📝 Ghi chú / Văn bản"
                    if title:
                        badge += f" — {title}"
                    raw_text = "\n".join(blk.get("lines") or [])
                    edited_text = st.text_area(
                        badge,
                        value=raw_text,
                        height=max(72, min(180, 32 * max(len(blk.get("lines") or []), 2))),
                        key=f"txt_editor_{i_idx}_{b_idx}",
                    )
                    new_lines = [ln.strip() for ln in edited_text.splitlines() if ln.strip()]
                    if new_lines:
                        updated_blocks.append(
                            {
                                "type": btype,
                                "title": title,
                                "lines": new_lines,
                            }
                        )

            edited_items.append(
                {
                    "filename": item["filename"],
                    "blocks": updated_blocks,
                }
            )

    return edited_items


def main() -> None:
    cfg = _render_sidebar()

    # Header chính + thương hiệu
    st.markdown('<div class="app-title">📊 Image To Excel Tool</div>', unsafe_allow_html=True)
    st.markdown('<div class="app-brand">by Đỗ Thế Khải</div>', unsafe_allow_html=True)
    st.markdown(
        '<div class="app-desc">Trích xuất ảnh bảng biểu, hóa đơn sang Excel bám sát bố cục gốc, hỗ trợ gộp nhiều ảnh cùng bố cục và chỉnh sửa trực tiếp trước khi tải.</div>',
        unsafe_allow_html=True,
    )

    if "extracted_items" not in st.session_state:
        st.session_state["extracted_items"] = []

    uploaded_files = st.file_uploader(
        "Tải lên 1 hoặc nhiều ảnh (PNG, JPG, WEBP, BMP)",
        type=["png", "jpg", "jpeg", "webp", "bmp"],
        accept_multiple_files=True,
    )

    col_act1, col_act2, col_act3 = st.columns([2, 2, 1])
    with col_act1:
        btn_extract = st.button(
            "🚀 Trích xuất dữ liệu từ ảnh",
            type="primary",
            use_container_width=True,
            disabled=not uploaded_files,
        )
    with col_act2:
        btn_demo = st.button(
            "🧪 Dùng thử dữ liệu mẫu (3 ảnh)",
            use_container_width=True,
            help="Tạo nhanh dữ liệu mẫu để kiểm tra tính năng gộp bố cục, sửa bảng và tải Excel mà không cần API Key.",
        )
    with col_act3:
        btn_clear = st.button(
            "🗑️ Xóa kết quả",
            use_container_width=True,
            disabled=not st.session_state["extracted_items"],
        )

    if btn_clear:
        st.session_state["extracted_items"] = []
        st.rerun()

    if btn_demo:
        st.session_state["extracted_items"] = _build_demo_items()
        st.success("Đã nạp dữ liệu mẫu (2 ảnh hóa đơn cùng bố cục + 1 ảnh danh sách nhân sự).")

    if btn_extract and uploaded_files:
        if not cfg["api_key"]:
            st.error("Chưa có Gemini API Key. Hãy cấu hình trong Secrets / .env hoặc nhập tạm ở thanh bên trái.")
        else:
            results: list[dict[str, Any]] = []
            progress = st.progress(0, text="Đang bắt đầu trích xuất...")
            total = len(uploaded_files)
            errors: list[str] = []

            for idx, uf in enumerate(uploaded_files):
                progress.progress(
                    int((idx / total) * 100),
                    text=f"Đang phân tích ảnh {idx + 1}/{total}: {uf.name}...",
                )
                raw_bytes = uf.getvalue()
                mime = uf.type or "image/png"
                try:
                    blocks = extract_image_layout(
                        image_bytes=raw_bytes,
                        mime_type=mime,
                        api_key=cfg["api_key"],
                        model=cfg["model"],
                    )
                    results.append(
                        {
                            "filename": uf.name,
                            "image_bytes": raw_bytes,
                            "blocks": blocks,
                        }
                    )
                except Exception as exc:
                    errors.append(f"**{uf.name}**: {exc}")

            progress.progress(100, text="Hoàn tất trích xuất!")
            if results:
                st.session_state["extracted_items"] = results
                st.success(f"Đã trích xuất thành công {len(results)}/{total} ảnh.")
            for err in errors:
                st.error(err)

    items = st.session_state.get("extracted_items") or []

    if items:
        st.divider()
        st.subheader("✏️ Xem trước & chỉnh sửa trước khi tải Excel")

        edited_items = _render_editable_results(items)

        # Hiển thị tóm tắt phân nhóm bố cục khi bật chế độ gộp
        if cfg["merge_same_layout"]:
            groups = group_similar_layouts(edited_items)
            with st.container(border=True):
                st.markdown(f"**🔗 Phân nhóm bố cục tự động ({len(groups)} nhóm):**")
                for grp in groups:
                    names = ", ".join(e["item"]["filename"] for e in grp["items"])
                    st.markdown(
                        f"- **Nhóm {grp['group_id']}** ({len(grp['items'])} ảnh — `{grp['layout_label']}`): {names}"
                    )

        # Tạo file Excel trên RAM và hiển thị nút tải
        try:
            excel_bytes = build_excel_bytes(
                edited_items,
                export_mode=cfg["export_mode"],
                merge_same_layout=cfg["merge_same_layout"],
                include_source_col=cfg["include_source_col"],
            )
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            out_name = f"ImageToExcel_{timestamp}.xlsx"
            st.download_button(
                label="⬇️ Tải file Excel (.xlsx)",
                data=excel_bytes,
                file_name=out_name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                use_container_width=True,
            )
        except Exception as exc:
            st.error(f"Không thể tạo file Excel: {exc}")

    # Footer cuối trang
    st.markdown(
        '<div class="app-footer">Image To Excel Tool • <strong>by Đỗ Thế Khải</strong></div>',
        unsafe_allow_html=True,
    )


if __name__ == "__main__":
    main()
