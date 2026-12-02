# MOS VHU V15.2 — Sửa Header Integral và rà soát bộ chấm
02/12/2026 | Bản kiểm thử kỹ thuật, chưa nghiệm thu chấm chính thức.

## Minh chứng
4 ảnh mới: ảnh 2 bật Different First Page; ảnh 3 báo không đọc được mẫu Integral; ảnh 4 trang 1 không có Header, trang 2 có thanh màu cam rộng và Document Title căn phải. Ảnh 1 đang mở gallery Footer, không dùng riêng ảnh này để xác nhận tên Header. Hình cuối phù hợp yêu cầu. Chưa có DOCX đã thao tác thật để đọc XML.

## Thay đổi
- Tìm Building Blocks ở thư mục Office; nhận mã gallery hdr, coverPg bên cạnh tên chữ; so sánh cấu trúc bên trong khi Word đổi wrapper và style ID.
- Integral: nhận diện dự phòng từ Header mặc định, thanh Accent 2 (theme gốc D55816), độ rộng, Document Title căn phải, chữ trắng, không có Author/Page/Date; kiểm tra Different First Page và trang đầu trống độc lập. Đây là tiêu chí dựa trên đặc trưng hình ảnh, chưa phải fingerprint được nghiệm thu trên mọi phiên bản Word.
- Bổ sung đối chiếu QuickStyles DOTX cài sẵn cho Lines (Stylish), Lines (Simple), Centered khi COM không tạo được mẫu; không chấm đạt chỉ vì styles thay đổi.
- Giãn dòng 1.4: đọc cả định dạng trực tiếp, style, basedOn, docDefaults; kiểm tra lineRule auto.
- Công cụ KIEM_TRA_FILE_DAP_AN.bat: chọn bài Word/Excel đã lưu, kiểm tra các Task của Project và xuất JSON; không sửa bài làm.
- Giữ nguyên 38 nguồn (SHA-256), 188 câu hỏi, LearnNest, thứ tự Task, gợi ý, thi thử 50 phút, 700/1000.

## Kết quả kiểm thử
- 8 kịch bản Header XML mô phỏng: đúng bố cục không tên Integral PASS; tắt Different First Page, có Header trang đầu hoặc thiếu Header FAIL; màu sai, căn trái, thanh hẹp, thêm Author không được PASS (REVIEW khi không đủ mẫu Office xác thực).
- Giãn dòng kế thừa Multiple 1.4 PASS, Exactly cùng trị số XML FAIL. QuickStyles mô phỏng: đúng PASS, sai/thiếu thuộc tính không PASS.
- Bản làm việc mới: 187 FAIL, 1 REVIEW (X365_B2_P4_T3), 0 PASS, 0 ERROR trên 188 Task chưa làm. Đề master nguyên bản: 184 FAIL, 4 REVIEW. 38 nguồn đúng hash.
- Chạy hồi quy V15.1, V15 và mẫu OOXML: đạt. Không có Office Windows trong môi trường kiểm thử; chưa thử các phương thức COM trên máy thật.

## Những trường hợp còn cần xác minh
188/188 Task có quy tắc tạm thời. DOI_CHIEU_188_TASK_V15_2.csv ghi trạng thái đề chưa làm, không phải nghiệm thu đáp án đúng. RA_SOAT_NHANH_REVIEW_188_TASK_V15_2.csv ghi nhánh có thể REVIEW trong mã đang sử dụng: 133 Task có ít nhất một nhánh riêng được tìm thấy bằng rà mã tĩnh (không phải 133 câu chấm sai hoặc thiếu đáp án). Các nhánh gồm thiếu đối tượng, thiếu mẫu Office, định dạng chưa đủ căn cứ. Rà mã tĩnh không chứng minh bao phủ mọi đường chạy.

Ưu tiên nghiệm thu Integral, Facet (Even Page), Banded, 3 Style Set, Relaxed Perspective White, SmartArt và hiệu ứng đặc thù. X365_B2_P4_T3 cần tệp nguồn đúng có Package Code và ID. Không biến REVIEW thành FAIL/PASS hàng loạt; chưa loại bỏ hoàn toàn REVIEW.

## Xác nhận trường hợp Integral thực tế
Ctrl+S và gửi W365_B1_P1.docx đã thao tác trong Documents/MOS_TTTH_VHU/BaiLam/[lượt học], không gửi tệp sources gốc. Có thể dùng KIEM_TRA_FILE_DAP_AN.bat để tạo báo cáo kèm tệp. Cần nghiệm thu đáp án thật trước khi phát hành chính thức.
