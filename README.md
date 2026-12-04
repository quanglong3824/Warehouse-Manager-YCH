# YCH Warehouse Manager

Ứng dụng web tĩnh để xem và tra cứu báo cáo Locator tồn kho.

## Tính năng

- Nạp báo cáo Locator từ file Excel (`.xlsx`, `.xls`, `.xlsb`, `.csv`) hoặc Markdown (`.md`, `.txt`), hay tải báo cáo mẫu trong thư mục `data/`.
- Thống kê tổng bản ghi, vị trí lưu trữ, pallet và số lượng khả dụng.
- Tìm kiếm toàn bộ dữ liệu hoặc theo trường cụ thể; lọc theo kho và loại vị trí.
- Sắp xếp bảng theo cột, phân trang với lựa chọn 25/50/100 dòng.
- Xuất kết quả lọc sang CSV có hỗ trợ tiếng Việt; tải Markdown chuyển đổi từ Excel.
- Giao diện tiếng Việt, responsive trên thiết bị di động. Dữ liệu được xử lý trong trình duyệt và không gửi lên máy chủ.

## Chạy ứng dụng

Do ứng dụng sử dụng JavaScript module và tải báo cáo mẫu bằng `fetch`, hãy chạy qua một web server tĩnh thay vì mở trực tiếp `index.html`. Ví dụ:

```bash
python -m http.server 8000
```

Sau đó mở `http://localhost:8000`.

Thư viện SheetJS được tải từ CDN để đọc file Excel; khi nhập Excel cần có kết nối Internet.
