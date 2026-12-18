# Image To Excel Tool — by Đỗ Thế Khải

Ứng dụng web **Streamlit** chuyển đổi ảnh bảng biểu, hóa đơn, báo cáo (một hoặc nhiều ảnh) thành file Excel (`.xlsx`) bám sát bố cục gốc, định dạng chuyên nghiệp, xử lý hoàn toàn trên RAM và sẵn sàng chạy online trên **Streamlit Community Cloud**.

## Tính năng nổi bật
- **Phân tích bố cục đa khối:** Tự động tách tiêu đề / thông tin đầu trang -> bảng dữ liệu chính -> bảng phụ / ghi chú cuối ảnh, giữ đúng cấu trúc hàng/cột (kể cả ô gộp) và chừa khoảng trống rõ ràng giữa từng phần.
- **Gộp các ảnh cùng bố cục:** Tự động so sánh cấu trúc tiêu đề/cột giữa nhiều ảnh để gom nhóm và gộp thành 1 bảng thống nhất (không lặp tiêu đề cột, tùy chọn thêm cột `Nguồn ảnh`, chừa 1 dòng trống giữa dữ liệu từng ảnh).
- **Chế độ xuất linh hoạt:** Xuất **Tất cả vào 1 sheet** (cách nhau 3 dòng trống + tiêu đề tên ảnh) hoặc **Mỗi ảnh 1 sheet riêng**.
- **Xem trước & sửa trực tiếp:** Chỉnh sửa từng ô bảng trên giao diện trước khi bấm tải file `.xlsx`.
- **Thương hiệu:** Gắn dấu ấn **by Đỗ Thế Khải** trên giao diện và dòng chữ ký in nghiêng ở cuối mỗi sheet Excel.

## Chạy cục bộ (Local)
```powershell
pip install -r requirements.txt
streamlit run app.py
```

Tạo file `.env` (không commit lên GitHub) để dùng sẵn API Key khi chạy local:
```env
GEMINI_API_KEY=AIzaSy...
```

## Deploy lên Streamlit Community Cloud
1. Đẩy mã nguồn lên GitHub (`.gitignore` đã tự động chặn `.env` và `.streamlit/secrets.toml`).
2. Vào [share.streamlit.io](https://share.streamlit.io/) -> **New app** -> chọn repo và file chính `app.py`.
3. Trong mục **Settings -> Secrets**, thêm:
   ```toml
   GEMINI_API_KEY = "AIzaSy..."
   ```
4. Người dùng mở link sẽ dùng ngay mà không cần tự nhập API Key.
