# MRP V08 Lite

Ứng dụng Streamlit tra cứu file MRP `.xlsb` theo giao diện bảng giống Excel. Bản Lite bỏ toàn bộ biểu đồ và dashboard lớn để dễ kiểm tra từng code, từng vendor và tải nhanh hơn.

## Chức năng

### Tra code

Nhập một mã bất kỳ để xem:

- Thông tin CHECK.
- Vendor Main từ `CHECK!AC`.
- Vendor Backup từ `CHECK!AD`.
- Buyer, tồn kho, WIP, PO, Open PO.
- Nhu cầu và số dư 21 tuần dưới dạng bảng ngang giống Excel.
- PO và Delivery.
- BOM cha đang dùng code và SO backlog liên quan được tải bằng một nút riêng để phần tra CHECK/PO phản hồi nhanh.

### Tra vendor

- Mặc định chỉ Buyer `V08`.
- Một vendor được dò đồng thời trong cột Main và Backup.
- Có thể chỉ xem mã thiếu.
- 21 cột số dư tuần được ẩn mặc định để bảng gọn; bật khi cần.
- Xuất kết quả ra Excel.

### Nhập BOM

- Copy hai cột `Mã thành phẩm` và `Số lượng` từ Excel rồi paste.
- Bung BOM và đối chiếu với CHECK.
- Mặc định lọc Buyer V08.
- Lọc Vendor Main/Backup.
- Cảnh báo thiếu ngay, thiếu trong kỳ MRP, vừa đủ hoặc đủ.

## Chạy trên máy

Cài Python 3.11 hoặc 3.12, sau đó mở:

```text
CAI_DAT_VA_CHAY.bat
```

Những lần sau mở:

```text
CHAY_LOCAL.bat
```

Có thể đặt file MRP cạnh `app.py` và đổi tên thành `MRP.xlsb`, hoặc tải file bằng giao diện.

## Đưa lên GitHub và Streamlit Cloud

1. Tạo repository mới trên GitHub.
2. Upload toàn bộ mã nguồn, không upload file MRP thật.
3. Trên Streamlit Community Cloud, chọn repository và file chạy `app.py`.
4. Khi ứng dụng mở, người dùng tự tải file `.xlsb` lên.

## Đưa lên web online

Bạn có thể deploy nhanh theo một trong hai cách sau:

### Cách 1: Streamlit Community Cloud

1. Push source code lên GitHub.
2. Vào Streamlit Community Cloud và tạo app mới từ repository đó.
3. Chọn file chạy là `app.py`.
4. Deploy xong là có link web public ngay.

### Cách 2: Render bằng Docker

1. Push source code lên GitHub.
2. Tạo Web Service mới trên Render và chọn deploy từ repository.
3. Render sẽ dùng `Dockerfile` ở thư mục gốc.
4. Sau khi build xong, Render cấp cho bạn một URL public.

Repo này đã có sẵn `Dockerfile`, `requirements.txt` và cấu hình Streamlit, nên không cần sửa code để chạy online.

## Bảo mật

`.gitignore` đã chặn các loại file Excel và CSV. Không xóa các dòng này nếu repository là public.

## File chính

- `app.py`: giao diện bảng.
- `mrp_core.py`: đọc và xử lý MRP.
- `.streamlit/config.toml`: giao diện và giới hạn upload.
- `requirements.txt`: thư viện.

## Giấy phép

MIT License.
