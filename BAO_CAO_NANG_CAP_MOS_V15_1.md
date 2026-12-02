# MOS – TRUNG TÂM TIN HỌC VHU | V15.1
**02/12/2026 – Bản sửa lỗi kỹ thuật, chưa nghiệm thu chính thức.**

## 1. Đối chiếu yêu cầu và minh chứng
- Xem lại trực tiếp các khung hình trong 3 video Word 365 Practice 1 (Project 1, 4, 5). Project 1 ở khoảng 00:30–00:45 có Header Integral (thanh màu cam) và thao tác Different First Page. Project 4 khoảng 00:15–00:30 áp dụng Lines (Stylish), khoảng 03:15–04:15 thao tác đến vị trí Where to find us và chọn ảnh Map. Project 5 khoảng 04:00 thao tác nhận xét cần Resolve.
- Xem lại 3 ảnh do giảng viên cung cấp: Word P1/P4/T1 Lines (Stylish), P2/P7/T1 Centered và P3/P1/T1 Lines (Simple). Dùng báo cáo đối chiếu video/24 ảnh lưu trong dự án V14.2 cho những câu còn lại; không tuyên bố đã xem lại toàn bộ 35 video và 24 ảnh ở lượt này.
- Ảnh/video thể hiện kết quả và thao tác, không chứa XML của bài làm; vì vậy không thay thế tệp đáp án thật do Word/Excel lưu.

## 2. Sửa bộ chấm theo từng Task
| Task | Sửa lỗi |
|---|---|
| W365_B1_P1_T1 | Đọc Different First Page (kể cả giá trị 0), Header mặc định, liên kết header từng section, trang đầu trống; nhận diện tên mẫu hoặc đối chiếu cấu trúc với Building Blocks cài sẵn của Office. Nếu không có mẫu để xác minh thì giữ REVIEW. |
| W365_B1_P5_T5 | Nhận diện đúng comment có nội dung “Should universities pay attention to other aspects?” tại Evaluate and Supervise the Program, tìm paraId trong commentsExtended.xml, kiểm tra cờ done. Xóa comment không phải resolve. |
| W365_B1_P4_T1, W365_B2_P7_T1, W365_B3_P1_T1 | Tạo bản sao riêng từ đề gốc; gọi Word ApplyQuickStyleSet2 với tên Lines (Stylish), Centered, Lines (Simple); so sánh thuộc tính style đã thay đổi. Cần chạy Word Windows để kiểm chứng đối chiếu này. |
| W365_B1_P4_T5, W365_B3_P6_T3 | Kiểm tra quan hệ drawing/ảnh, vị trí yêu cầu và ảnh gốc; nếu Word mã hóa lại JPEG, so sánh tỷ lệ và pixel ảnh bằng Pillow. |
| W365_B2_P3_T4, W365_B2_P5_T5 | Kiểm tra tệp GLB gốc nhúng đúng vùng yêu cầu, In Line with Text. |
| W365_B2_P4_T4 | Nhận diện đoạn bên dưới ảnh theo nội dung gốc; kiểm tra Intense Emphasis ở các run có chữ. |
| W365_B3_P2_T3/T4 | Kiểm tra star8, kích thước, căn góc trên trái và văn bản Star. |
| W365_B3_P5_T3/T5/T6 | Kiểm tra thứ tự nút SmartArt, trường trang bìa Banded, Facet Even Page và cờ First Page. Mẫu chính xác còn phụ thuộc tài nguyên Word cài đặt. |
| W365_B3_P6_T6 | Kiểm tra Fill White, Outline Accent 2 và Hard Shadow Accent 2 trên tiêu đề đích. |
| W365_B2_P1_T1, W365_B2_P2_T1 | Kiểm tra Memo.txt/MeetingPlan.dotx trong thư mục lượt học, HoTro/Documents hoặc tệp Save As đang mở, đối chiếu nội dung và định dạng. Không lấy tệp cũ bất kỳ ở Documents. |
| X365_B1_P1_T2, X365_B2_P4_T4 | Kiểm tra ColumnWidth qua Excel COM khi có; XML là phương án dự phòng. |
| X365_B3_P6_T2 | Kiểm tra Table1 co từ A3:J33 về A3:I33 và Table2 dịch từ L3:M8 về K3:L8 khi xóa cột J. |
| W365_B2_P4_T1, X365_B1_P4_T4 | Hai đề gốc đã có sẵn kết quả yêu cầu. Chỉ reset page border/table style trên bản làm việc mới; 38 master giữ nguyên. |
| W365_B3_P3_T4 | Nếu kiểu ảnh chưa đổi, xác định chưa đạt; nếu đã đổi nhưng không có mẫu Word thực tế Relaxed Perspective, White, không đoán đúng/sai. |

## 3. Lỗi dữ liệu nguồn cần sửa
**Excel Practice 2 – Project 4 – Task 3 (X365_B2_P4_T3).** Báo cáo đối chiếu video yêu cầu LEFT lấy 3 ký tự đầu từ Package Code và cột ID của bảng thứ hai. Trong tệp nguồn hiện tại X365_B2_P4.xlsx, Vacation chỉ có bảng A3:B22, tiêu đề Country và Resort Name; không có ID hoặc Package Code. Không tự tạo mã gói hoặc sửa câu hỏi. Cần tệp đề Excel Project 4 đúng. Task này vẫn REVIEW.

## 4. Kết quả chạy kiểm thử
- Đã chạy toàn bộ 188 Task trên bản sao làm việc mới, sau khi chuẩn bị trạng thái bắt đầu: **187 FAIL, 1 REVIEW, 0 PASS, 0 ERROR**. 38 tệp master đúng SHA-256. Đề master nguyên bản: 184 FAIL, 4 REVIEW (3 master đã có sẵn đáp án, 1 lỗi dữ liệu).
- Kiểm thử V15.1: Resolve đúng/không resolve/nhầm comment; Header fixture tên mẫu + First Page, tắt First Page, mẫu khác; Map đúng ảnh đúng chỗ, sai chỗ, sai ảnh, JPEG mã hóa lại; đối chiếu style set bằng dữ liệu mô phỏng; reset 2 thuộc tính sẵn có. Các assertion đều đạt.
- Chạy lại KIEM_THU_V15.py và KIEM_THU_MAU_OOXML.py: đạt, gồm Tight, thứ tự Task, cấu trúc 6 bộ thi thử, điểm 700/1000, 50 phút, một số phép kiểm tra Word/Excel.
- Kiểm thử trên tệp đã làm thật bằng Office 365 Windows: **chưa thực hiện**. Header và Style Set chưa được xác nhận bằng tệp thật; kiểm thử Header là XML có metadata mẫu, không phải tài liệu Insert > Header > Integral do Word tạo.
- 187 trạng thái FAIL trên đề chưa làm không có nghĩa 187 đáp án đúng đều chắc chắn PASS. Một số preset Word/SmartArt/Picture Style hoặc kết quả không đủ bằng chứng vẫn có thể REVIEW. Không thay REVIEW bằng FAIL hàng loạt; không tuyên bố đã nghiệm thu 188/188.
- Bản chấm thử nội bộ, chưa dùng để chốt điểm sinh viên. Cần kiểm tra đúng/sai từng Task với tệp đã lưu từ Office 365. Có thể dùng NGHIEM_THU_WINDOWS.bat theo hướng dẫn trong gói.

## 5. Cài đặt
Giải nén vào thư mục mới; chạy CAI_DAT_WINDOWS.bat để cập nhật Pillow (so sánh ảnh); chạy BAT_DAU_TIENG_VIET.bat. Giữ nguyên LearnNest, thứ tự Task, gợi ý đã rút gọn, chế độ thi thử 50 phút và ngưỡng 700/1000. ZIP không có EXE đã biên dịch. Không phân phối mã nguồn/QA cho sinh viên.

Đối chiếu toàn bộ 188 Task: DOI_CHIEU_188_TASK_V15_1.csv. Kiểm thử: py -3 qa\KIEM_THU_V15_1.py.
