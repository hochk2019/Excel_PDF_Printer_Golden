# Changelog

## V4.2 (2026-12-07)
- Thiết kế lại giao diện theo phong cách tối giản hiện đại (`taste-skill`, Light theme), bề mặt phân tầng bằng sắc độ, bật High-DPI cho Windows.
- Tối ưu hiệu năng: tái sử dụng phiên COM `Excel.Application` / `Word.Application` xuyên suốt lô in, đồng bộ cập nhật UI an toàn qua luồng chính.
- Thêm **In 2 mặt (Duplex)**: tự kiểm tra máy in hỗ trợ Duplex (`DC_DUPLEX`), hỗ trợ 1 mặt / lật cạnh dài / lật cạnh ngắn và tự khôi phục cấu hình máy in gốc.
- Thêm **Số bản in (Copies)** (1–99) và **Độ trễ giữa lệnh in** (0–10s) giúp giữ đúng thứ tự khi in qua máy in mạng.
- Hỗ trợ từ khóa chọn trang **`all`** (tất cả), **`odd`** (trang lẻ), **`even`** (trang chẵn) bên cạnh danh sách trang (`1,3,5-7`).
- Thêm **Hướng giấy** (Theo file gốc / Dọc / Ngang) và tùy chọn **Co vừa 1 trang ngang** cho Excel (`FitToPagesWide = 1`).
- Thêm **Xuất PDF trực tiếp (`ExportAsFixedFormat`)** nhanh không cần máy in ảo, kèm chế độ **Gộp 1 PDF tổng** cho toàn bộ lô file.
- Nâng cấp danh sách file sang bảng chi tiết có tích chọn từng file, thêm file lẻ ngoài thư mục, và nhấp đúp/chuột phải để **Xem trước nhanh**.

## V4.1 (2026-02-10)
- Đổi tên ứng dụng và tên file phát hành thành “Excel & PDF Print V4.1- Golden Logistics”.
- Thay icon ứng dụng sang bộ icon mới hiện đại (app_icon_v41).
- Tạo icon hiện đại mới (app_icon_v41_modern) và dùng cho .exe + cửa sổ chạy.
- Nâng cấp giao diện: bố cục rõ ràng, màu sắc thống nhất, tăng khả năng thao tác.
- Chuẩn hóa tiếng Việt có dấu cho nhãn và thông báo chính.
- Thêm tìm nhanh và sắp xếp danh sách file.
- Thêm bộ cấu hình nhanh (lưu/áp dụng/xóa preset).
- Thêm kiểm tra trang PDF/Excel và chạy lại các file lỗi.
- Thêm mở nhanh thư mục PDF và thư mục log.
- Tô màu nhật ký theo mức độ ([OK]/[WARN]/[ERR]).
- Thêm tooltip hướng dẫn và hiệu ứng hover/click cho nút.
- Bổ sung viền nút + focus ring khi dùng Tab.
- Tách module: `app_utils.py`, `print_handlers.py`, `ui_builder.py`, `app_actions.py`, `ui_effects.py`.
- Bổ sung test cho các module mới.
- Cập nhật tiêu đề ứng dụng kèm phiên bản.
- Designer: Hoc HK.
