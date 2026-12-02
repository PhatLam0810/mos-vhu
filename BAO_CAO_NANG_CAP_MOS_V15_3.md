# BÁO CÁO NÂNG CẤP MOS VHU V15.3
Ngày 02/12/2026 — Bản kiểm thử nội bộ, chưa phê duyệt thi chính thức.

## Phạm vi và căn cứ
8 tệp Word/Excel đã thao tác thực tế do giảng viên cung cấp. Mỗi tệp chỉ dùng cho đúng Task ghi ở tên; không dùng để chấm các Task khác. Trích đặc trưng định dạng và công thức, không đưa toàn bộ đáp án vào gói phần mềm. Giữ nguyên 38 tệp master, 188 câu hỏi, LearnNest và cấu hình thi thử 50 phút/1.000 điểm/đạt từ 700 điểm.

## Sửa lỗi
| Task | Cải tiến |
|---|---|
| W365_B1_P1_T1 | Header Integral: bảng một hàng hai ô, Accent 2, title bên phải, Different First Page; giữ đường dự phòng V15.2 cho cấu trúc khác. |
| W365_B1_P4_T1 | Lines (Stylish): đối chiếu 93 thuộc tính style khác biệt với master. |
| W365_B2_P7_T1 | Centered: 84 thuộc tính. |
| W365_B3_P1_T1 | Lines (Simple): 142 thuộc tính. |
| W365_B3_P3_T4 | Relaxed Perspective, White: kiểm tra đúng ảnh và viền, bóng, hình học, camera 3D, vật liệu. |
| W365_B3_P5_T5 | Banded: đối chiếu 3 hình DrawingML, title, company và không còn company address. |
| W365_B3_P5_T6 | Facet (Even Page): đối chiếu hình DrawingML thực tế; chấp nhận Header mặc định khi Word không bật odd/even, vẫn kiểm tra Different First Page và trang đầu trống. |
| X365_B2_P4_T3 | Đính chính: đề nguồn có bảng thứ hai, B25=Package Code và E25=ID. Chấm đúng 5 công thức E26:E30, LEFT/MID tương đương có tham chiếu đúng từng dòng, hỗ trợ shared formula. Không sửa master. |

## Kết quả chạy kiểm thử
- 8/8 file đáp án thực tế: PASS đúng Task được chỉ định.
- 8/8 đề gốc tương ứng: FAIL.
- 11/11 biến thể sai mô phỏng: FAIL, bao gồm bỏ Different First Page, khôi phục style gốc, đổi camera, sai title, đổi màu bố cục, công thức lấy 2 ký tự, nhập tĩnh, cố định hàng sai.
- 188/188 Task trên bản làm việc đã chuẩn bị nhưng chưa thao tác: FAIL, không PASS/REVIEW/ERROR.
- 38/38 SHA-256 master đúng. Kiểm định trực tiếp master: 185 FAIL, 3 REVIEW vì thuộc tính đáp án đã tồn tại trước khi tạo bản làm việc.
- Kiểm thử hồi quy Tight và cấu trúc/chấm điểm 6 bộ thi thử (không GUI).

## Giới hạn nghiệm thu
Đây là kiểm thử bộ chấm trên tệp Office do giảng viên cung cấp và các biến thể XML mô phỏng, chưa phải kiểm thử toàn bộ phần mềm trên Windows. 180 Task còn lại chưa được xác nhận bằng đáp án thực tế riêng Task trong đợt này. Các quy tắc khác vẫn có thể trả REVIEW nếu thiếu bằng chứng, và các phiên bản Office khác có thể lưu mẫu định dạng theo cách khác. Không ép REVIEW thành FAIL/PASS; không tuyên bố chấm chính xác 100% toàn bộ ngân hàng. EXE chưa biên dịch, LearnNest và COM chưa được kiểm thử trực tiếp ở đợt này.
