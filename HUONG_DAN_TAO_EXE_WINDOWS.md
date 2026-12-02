# Tạo bản V15 MOS 365 dạng EXE trên Windows

1. Dùng máy Windows có Python 3 và Microsoft Word + Excel desktop. Mở thư mục đã giải nén gói V15 của Trung tâm.
2. Bảo đảm `auth_config.json` chứa địa chỉ HTTPS LearnNest của Trung tâm. Không phát tệp cấu hình này cho sinh viên.
3. Nhấp đúp `TAO_EXE_WINDOWS.bat`; công cụ cài thư viện cần thiết và chạy PyInstaller một tệp (`--onefile --windowed`).
4. Sau khi chạy thành công, kiểm tra `dist/MOS_TTTH_VHU.exe`. Đây là tệp để học viên nhấp đúp chạy, nhưng phải kiểm tra trực tiếp trên máy không cài Python trước khi phổ biến.
5. Tài nguyên bài tập và URL máy chủ được đóng trong EXE, **không phải mã hóa không thể trích xuất**. Quản trị quyền học viên tại LearnNest.

**Chưa có EXE Windows được biên dịch trong bản ZIP.** Xác thực máy chủ, Windows Defender, Microsoft Office COM, tài nguyên và điểm chấm phải được kiểm nghiệm trên máy Trung tâm.

V15 chỉ triển khai Word 365/Excel 365. PowerPoint được ẩn và không kèm ngân hàng đề.
