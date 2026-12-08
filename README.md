# Excel & PDF Printer Golden - Công cụ In ấn & Xuất PDF Chuyên Dụng

Ứng dụng được thiết kế tối ưu cho quy trình vận hành kho và xử lý văn bản số lượng lớn tại Golden Logistics. Hỗ trợ in ấn hàng loạt file Excel, Word, PDF và xuất PDF chuyên nghiệp với các tùy chọn linh hoạt.

## Tính năng nổi bật

- **In/Xuất theo trang thông minh:** Hỗ trợ số trang linh hoạt (`1,3,5-7`) và từ khóa nhanh (`all`, `odd`, `even`).
- **In 2 mặt (Duplex), Ghép nhiều trang/mặt (N-up) & Số bản in:** Tự kiểm tra máy in hỗ trợ in 2 mặt (lật như sách / lật như lịch), hỗ trợ ghép **1, 2, 4, 6, 9 trang trên 1 mặt giấy** (kết hợp được với in 2 mặt), tùy chỉnh số bản in (Copies) và độ trễ giữa các file khi in qua mạng.
- **Xử lý Sheet & Khổ/Hướng giấy:** Chọn in *Sheet đầu* hoặc *Tất cả các Sheet* trong Excel, tự động chỉnh khổ giấy A4/A5, hướng Dọc/Ngang, và tùy chọn **Co vừa 1 trang ngang** cho Excel.
- **Xuất & Gộp PDF tốc độ cao:** Hỗ trợ xuất PDF trực tiếp (`ExportAsFixedFormat`) không cần máy in ảo, tách trang, gộp từng file hoặc **Gộp 1 PDF tổng** cho cả lô.
- **Quản lý nguồn & chọn file linh hoạt:** Thêm thư mục hoặc từng file lẻ, lọc theo tên/ngày/định dạng, tích chọn từng file cần xử lý và nhấp đúp để xem trước.
- **Tiện ích khác:** Lưu/áp dụng cấu hình nhanh (Preset), kiểm tra trang trước khi in, tạm dừng/hủy/chạy lại file lỗi, ghi log CSV chi tiết.

## Thông tin phiên bản

- **Phiên bản:** V4.2
- **Tác giả:** Hoc HK
- **Yêu cầu hệ thống:** Windows 10/11, Python 3.x (nếu chạy từ source), Microsoft Office (để xử lý Word/Excel).

## Cài đặt (Dành cho Developer)

1. Clone repository:
   ```bash
   git clone https://github.com/hochk2019/Excel_PDF_Printer_Golden.git
   ```
2. Cài đặt thư viện phụ thuộc:
   ```bash
   pip install -r requirements.txt
   ```
   *(Lưu ý: Cần cài đặt thêm `pywin32`, `pypdf`, `tkinter` nếu chưa có)*

## Hướng dẫn sử dụng
Xem chi tiết tại file `README_HDSD.txt` đi kèm hoặc menu hướng dẫn trong ứng dụng.