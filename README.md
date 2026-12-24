# Smart Math

Ứng dụng Windows 64-bit để chuẩn hóa đề Toán tiếng Việt từ DOC, DOCX và PDF. Smart Math nhận diện nội dung trên máy, cho phép đối chiếu các vị trí dễ nhầm và xuất DOCX hoặc PDF.

![Giao diện duyệt công thức của Smart Math](docs/giao-dien.png)

## Chạy bản 0.9

1. Trong **Releases**, tải `SmartMath-0.9-Windows-x64.zip` cùng tệp checksum nếu cần đối chiếu.
2. Giải nén toàn bộ vào một đường dẫn ngắn, chẳng hạn `C:\SmartMath`. Giữ thư mục `app` cạnh `SmartMath.exe`.
3. Mở `SmartMath.exe` và chọn **Thử đề mẫu**. Chuyển bộ lọc sang **Cần duyệt**.
4. Ở câu 18, đối chiếu ảnh gốc và nhập `\sqrt{x+1}` nếu OCR đọc nhầm số 1. Chọn **Giữ nguyên** cho hai cụm mơ hồ ở câu 19.
5. Xuất Word và PDF, sau đó bấm **Mở kết quả**. Tệp gốc được giữ riêng.

Gói chạy chứa môi trường Python, Writer và mô hình nhận diện ngoại tuyến. Gói mã nguồn tự động của GitHub không chứa các thành phần này.

## Khả năng chỉnh sửa

DOCX chứa đối tượng OLE `Equation.DSMT4` với dữ liệu MTEF 5 và ảnh xem trước. PDF dùng để in. Muốn chỉnh sửa bằng cách nhấp đúp, máy nhận cần Word Desktop và MathType Desktop tương thích. Hai sản phẩm này cần được cài và cấp phép riêng.

**Giới hạn kiểm thử** — Đã đọc lại dữ liệu nhúng trong ba đề mẫu sau khi duyệt và thử một đề 300 đối tượng. Chưa kiểm chứng thao tác mở, sửa, lưu bằng MathType thật hay tab Word trên các phiên bản Office. Bản scan mẫu dùng văn bản sạch của cùng đề ở bước duyệt. Với tài liệu mới, cần kiểm tra dấu âm, số mũ, phân số, căn, bố cục và hình vẽ.

## Tài liệu và ví dụ

- [Hướng dẫn thao tác](Huong-dan.html) · Mở bản HTML đã tải về để đọc trong trình duyệt.
- [Đặc tả và phiếu kiểm thử](Ke-hoach-SmartMath.pdf)
- [Đề đầu vào](Mau-kiem-thu/) · [Kết quả đã duyệt](Ket-qua-mau/)
- [Thành phần và nguồn tham khảo](Thanh-phan.txt)

## Phát triển trên Windows

Dùng Windows x64 có .NET Framework 4.8 và trình biên dịch C# của Framework. Clone repo rồi chép riêng ba thư mục `app/runtime`, `app/office`, `app/ocr` từ bản phát hành tương ứng vào cùng vị trí trong bản clone. Danh sách các gói Python được lưu ở [dev/requirements.txt](dev/requirements.txt). Dùng PowerShell tại thư mục gốc.

```powershell
.\src\build.ps1
.\app\runtime\python.exe -B -X utf8 tests\ui.py
.\app\runtime\python.exe -B -X utf8 tests\worker.py
.\app\runtime\python.exe -B -X utf8 tests\acceptance.py
```

Bộ kiểm thử tạo tệp trong `tests` và `Ket-qua-mau`. Lệnh `src/package.py` chạy bằng Python nhúng đóng gói ứng dụng. Đóng gói trên bản làm việc sạch, kiểm tra riêng thư mục dữ liệu trước khi chia sẻ. Không đưa đề thi thật, thông tin đăng nhập hoặc nhật ký cá nhân vào repo.

Tab Word là tùy chọn. Đóng Word rồi chạy `TabWord.exe` để cài hoặc gỡ cho tài khoản Windows hiện tại. Không cần đăng ký tab để chạy ứng dụng độc lập.
