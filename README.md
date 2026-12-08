# YCH Warehouse Manager

Ứng dụng web tĩnh để xem và tra cứu báo cáo Locator tồn kho.

## Tính năng

- Nạp báo cáo Locator từ file Excel (`.xlsx`, `.xls`, `.xlsb`, `.csv`) hoặc Markdown (`.md`, `.txt`), hay tải báo cáo mẫu trong thư mục `data/`.
- Thống kê tổng bản ghi, vị trí lưu trữ, pallet và số lượng khả dụng.
- Tìm kiếm toàn bộ dữ liệu hoặc theo trường cụ thể; lọc theo kho và loại vị trí.
- Sắp xếp bảng theo cột, phân trang với lựa chọn 25/50/100 dòng.
- Xuất kết quả lọc sang CSV có hỗ trợ tiếng Việt; tải Markdown chuyển đổi từ Excel.
- Giao diện tiếng Việt, responsive trên thiết bị di động. Dữ liệu được xử lý trong trình duyệt và không gửi lên máy chủ.

## Excel nhiều sheet và Allocated

Ứng dụng đọc các sheet trong cùng workbook và hiển thị kết quả nhận diện từng sheet:

- `StdLocatorReport`: nguồn tồn kho và Pallet ID.
- `StdLocatorSoftAllocationReport`: lấy `Soft Allocated Qty` làm số lượng **Allocated** của line. Ghép theo kho, location, SKU, lot, trạng thái, owner và vendor; không cộng lặp số này cho từng pallet. Sheet Allocated là nguồn chính khi có mặt, không cộng thêm vào cột Allocated cũ của báo cáo tồn kho.
- `StdLocatorPalletStagingReport`: nhận diện và giữ lại khi tải Markdown. Chưa dùng sheet này để suy ra số lượng đã pick vì chưa xác nhận ý nghĩa nghiệp vụ.

Ở chế độ **Gom theo location**, cột **PLT đặt trước (quy đổi)** = Allocated / số lượng trên một pallet, chỉ tính khi line có Pallet ID riêng biệt và lượng hàng mỗi pallet đồng nhất. Đây là số pallet tương đương, không xác định Pallet ID nào được đặt trước. Chế độ chi tiết giữ dữ liệu tồn kho gốc; Allocated hiển thị “Theo line”. Bộ lọc Allocated giúp tìm các line có đặt trước.

`Resv Qty` được hiển thị riêng và không được coi là Scan Pick. Khi thiếu dữ liệu pick, web hiển thị “Chưa có dữ liệu”; gợi ý hạ bù chỉ được tính khi có đủ thông tin. Các dòng nghiệp vụ không ghép được duy nhất sẽ được thông báo sau khi nhập.

Markdown tải từ Excel giữ cả dữ liệu tồn kho, nghiệp vụ và tên sheet, để nhập lại vẫn giữ được Allocated. Markdown mẫu cũ chỉ có tồn kho nên không cung cấp số liệu Allocated/pick.

## Chạy ứng dụng

Do ứng dụng sử dụng JavaScript module và tải báo cáo mẫu bằng `fetch`, hãy chạy qua một web server tĩnh thay vì mở trực tiếp `index.html`. Ví dụ:

```bash
python -m http.server 8000
```

Sau đó mở `http://localhost:8000`.

Thư viện SheetJS được tải từ CDN để đọc file Excel; khi nhập Excel cần có kết nối Internet.

## Kiểm tra

Chạy các kiểm tra bằng Node.js có hỗ trợ ES module:

```bash
node --test tests/*.test.mjs
```

Để kiểm tra thêm file Excel thật, đặt `SHEETJS_PATH` trỏ tới bản SheetJS `xlsx@0.18.5` cục bộ, rồi chạy cùng lệnh trên. Nếu không có thư viện hoặc workbook mẫu, kiểm tra tích hợp tương ứng sẽ được bỏ qua.
