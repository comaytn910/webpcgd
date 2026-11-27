# Flask PCGD – XMC 2026

Tra cứu 33 biểu, KPI, bảng chi tiết theo xã, báo cáo đối soát và tải Excel.
Tìm kiếm không phân biệt dấu, phân trang 50 dòng. Không dùng Streamlit/pandas.

## Chạy trên Windows

Nhấp đúp `CHAY_THU_WEBAPP_CUC_BO.bat`, truy cập http://localhost:8502.
Hoặc cài `pip install -r requirements.txt`,
sau đó `python app.py` (Waitress). Web đọc trực tiếp Excel, không cần database.

## Cập nhật dịch vụ Render đang có

Đưa nội dung thư mục `webapp/` hoặc `webapp_light/` lên repository, gồm
`app.py`, `viewer.py`, `excel_tables.py`, `templates/`, `static/`,
`outputs/`, requirements và cấu hình. Không chỉ thay riêng app.py.

Trong Render → Settings:

- Build Command: `pip install -r requirements.txt`
- Start Command: `gunicorn app:app --bind 0.0.0.0:$PORT --workers 1 --threads 4 --timeout 120`
- Health Check Path: `/healthz`
- Root Directory: thư mục chứa app.py; để trống nếu nội dung webapp ở gốc repo.

Chọn Manual Deploy → Deploy latest commit. Với dịch vụ mới có thể dùng Blueprint
`render.yaml`. Chỉ cần các Excel kết quả và hai JSON hiện có trong `outputs/`.

## Phạm vi dữ liệu

Bản đầy đủ có 33 Excel chi tiết; bản nhẹ đọc các bảng cấp tỉnh từ Sổ cái Master.
Bản nhẹ không có chi tiết từng xã/sổ trẻ nếu thiếu các Excel tương ứng.
Web mở Excel ở chế độ chỉ đọc, không tính lại hoặc sửa Excel gốc.
Giữ tối đa hai bảng trong bộ nhớ để chuyển trang nhanh. Khi tệp Excel thay đổi,
khóa cache đổi theo thời gian sửa và dung lượng; không lưu dữ liệu cache ra ổ đĩa.
Thời gian hiển thị là thời điểm tổng hợp đã lưu, không kiểm tra dữ liệu nguồn trên cloud.

Flask giảm chi phí xử lý mỗi lần xem. Nó không loại bỏ thời gian đánh thức nếu
gói hosting cho dịch vụ ngủ. Các số đo cục bộ không phải số đo tốc độ Render.

Bản Streamlit trước khi chuyển nằm tại `backups/before_flask_20261114/` trong dự án gốc.
