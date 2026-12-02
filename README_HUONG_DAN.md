# MOS – Trung tâm Tin học VHU V15.3 | Word + Excel 365

**BẢN KIỂM THỬ NỘI BỘ V15.3 – 8 đáp án thực tế đã được bộ chấm nhận đúng.**

- 8 file giảng viên gửi ngày 02/12/2026 chỉ dùng cho đúng Task ghi trong tên file. Gói này chứa đặc trưng kỹ thuật đã trích xuất, không chứa 8 file đáp án đầy đủ.
- 8/8 đáp án thực tế PASS; 8/8 đề gốc tương ứng FAIL; 11/11 tình huống sai mô phỏng FAIL.
- 188/188 Task trên bản làm việc chưa thao tác FAIL; 0 REVIEW, 0 ERROR. Tệp master chưa chuẩn bị có 185 FAIL, 3 REVIEW vì đã có thuộc tính đáp án (cơ chế chuẩn bị bản làm việc vẫn giữ nguyên). 38 tệp master giữ nguyên SHA-256.
- Đã sửa Vacation: B25/E25 là tiêu đề, E26:E30 dùng LEFT, kể cả shared formula. Không thay đổi đề gốc.
- Vẫn còn điều kiện REVIEW ở các quy tắc khác; chưa kiểm chứng đầy đủ 180 Task còn lại bằng đáp án Office thực tế trong V15.3. Chưa kiểm thử giao diện/COM trên Windows hay biên dịch EXE. So sánh định dạng lấy từ một phiên bản Office có thể cần mở rộng nếu bản Office khác lưu thuộc tính khác.
- Chạy `BAT_DAU_TIENG_VIET.bat` như trước. Chạy `KIEM_TRA_FILE_DAP_AN.bat` để kiểm tra đúng Task trong tên file (hoặc nhập mã Project và số Task). Tùy chọn ALL chỉ dùng khi muốn kiểm tra cả Project.
- Kiểm thử lại: `python qa/KIEM_THU_V15_3.py "<thư mục chứa 8 file giảng viên>"`. Các báo cáo và script kiểm thử V15.2 trở về trước là lịch sử, không phản ánh trạng thái hiện tại.

Xem `BAO_CAO_NANG_CAP_MOS_V15_3.md`, `NGHIEM_THU_8_TASK_V15_3.csv`, `KIEM_THU_SAI_V15_3.csv` và `DOI_CHIEU_188_TASK_V15_3.csv`.

---

# MOS – Trung tâm Tin học VHU V15.2 | Word + Excel 365

**BẢN KIỂM THỬ NỘI BỘ V15.2.** Sửa nhận diện Header Integral theo 4 ảnh mới: đọc mã gallery Word, đối chiếu mẫu Office và nhận diện bố cục đặc trưng khi không có tên mẫu. Bổ sung đường đối chiếu QuickStyles và giãn dòng kế thừa. Xem `BAO_CAO_NANG_CAP_MOS_V15_2.md`, `DOI_CHIEU_188_TASK_V15_2.csv`, `RA_SOAT_NHANH_REVIEW_188_TASK_V15_2.csv`. Chưa nghiệm thu trên Office Windows; còn lỗi dữ liệu Vacation và các nhánh REVIEW có điều kiện. Chạy `KIEM_TRA_FILE_DAP_AN.bat` để kiểm tra tệp Word/Excel thực tế đã lưu. Các nội dung bên dưới là lịch sử.

---

# MOS – Trung tâm Tin học VHU V15.0 | Word + Excel 365

**BẢN KIỂM THỬ NỘI BỘ.** Xem [Báo cáo nâng cấp V15](BAO_CAO_NANG_CAP_V15.md) để biết đầy đủ các thay đổi về gợi ý, Tight, thứ tự Task và điểm thi thử 50 phút. V15 giữ 38 Project / 188 Task, 6 Practice. Tệp master bất biến; riêng bản làm việc W365_B1_P1 được đặt ảnh mục tiêu về Square trước khi mở để sinh viên thực hành Tight. Các phần sau là hồ sơ kỹ thuật lịch sử V14.2; nếu có khác biệt, áp dụng báo cáo V15.

---

# MOS – Trung tâm Tin học VHU V14.2 | MOS 365 Word + Excel

**V14.2 là bản kiểm thử kỹ thuật; chưa phải bản chấm thi chính thức.** Đã nhập 24 ảnh minh chứng và thêm bộ kiểm tra theo đối tượng cho 24 Task; không sử dụng ảnh chụp như một điểm số trực tiếp.

**TRẠNG THÁI: BẢN KIỂM THỬ / NGHIỆM THU NỘI BỘ. CHƯA PHÁT HÀNH ĐỂ CHẤM CHÍNH THỨC CHO SINH VIÊN.**

## Bản kiểm thử V14.2 — kết quả cập nhật ngày 02/12/2026

- Bộ đề mới giữ nguyên: **3 Practice Word 365 + 3 Practice Excel 365**, **38 Project / 188 Task**. PowerPoint không hiển thị.
- Đã bổ sung hoặc thay thế **25 tiêu chí chấm máy có đối tượng cụ thể** (trong đó 18 Task trước đó thiếu quy tắc). Bản V14.2 đã **bổ sung tiêu chí kiểm tra riêng cho 24 Task còn thiếu**. Tổng cộng 188 Task đều được định tuyến đến một phép kiểm tra hoặc quy trình xác minh; **điều này KHÔNG có nghĩa cả 188 Task chấm tự động Đạt/Chưa đạt chính xác**.
- Đã kiểm tra lại 35 video phân theo Project (17 Word, 18 Excel) ở mức tệp và **70 khung hình mẫu**; riêng bằng chứng Word Practice 1 – Project 1 – Task 2 đối chiếu rõ ở **02:09**. Các video không nằm trong ZIP vì quá lớn và không được dùng để chấm thay cho tệp Word/Excel đã lưu.
- **188/188 đề gốc chưa làm không bị chấm Đạt**. Riêng V14.2 đã thử 7 kịch bản đúng mô phỏng (PASS) và 4 kịch bản sai mô phỏng (không PASS). Đây là phép thử trên cấu trúc OOXML mô phỏng, **không phải kiểm thử end-to-end trên Microsoft 365 Windows**.
- **KHÔNG phát bản kiểm thử này để chốt điểm sinh viên.** Muốn phát hành chính thức, giảng viên phải cung cấp tệp giải thật được lưu bằng Office 365 và tệp cố ý làm sai cho từng Task, kiểm thử hai chiều bằng `NGHIEM_THU_WINDOWS.bat`.
- Xem `BAO_CAO_NANG_CAP_V14_2.md`, `BAO_CAO_KIEM_DINH_V14_2.json`, `DOI_CHIEU_24_TASK_V14_2.csv`, `DOI_CHIEU_188_TASK_V14_2.csv`.


## 1. Dữ liệu đề mới

Phiên bản V14.2 nhập **hoàn toàn lại** ngân hàng đề từ **sáu tệp ZIP Word/Excel mới** do Trung tâm gửi và đối chiếu cấu trúc thư mục Drive mới ngày 02/12/2026. Không dùng lại nội dung bộ đề, gợi ý hoặc khóa chấm điểm V12/V13. PowerPoint **bị loại khỏi danh mục môn học và không có trong gói nguồn V14**.

| Môn | Practice | Project | Task |
|---|---:|---:|---:|
| Word 365 | 3 | 19 | 91 |
| Excel 365 | 3 | 19 | 97 |
| Tổng cộng | 6 | 38 | 188 |

Mọi tệp đề gốc giữ nguyên byte; đối chiếu SHA-256 ở `moslab/catalog.json` và `BAO_CAO_KIEM_DINH_V14.json`. Tệp câu hỏi gốc nằm ở `question_docs/`; dữ liệu hiển thị được cập nhật trong `moslab/catalog.json`. Tài nguyên bổ trợ từ các tệp ZIP được giữ ở `support/<PACK>/`. Mỗi lần bắt đầu hoặc khôi phục bài dùng tệp sao mới, không dùng lại bài đã sửa. Excel Practice 1 – Project 5 **không có Task 2**: phần mềm giữ số nguồn Task 1, 3, 4, 5.

### Các điều chỉnh đã được Trung tâm xác nhận

- Word Practice 1, P2-T1: trên/dưới **1.2 inch**, trái/phải **0.7 inch** (tiếng Việt là chuẩn).
- Word Practice 2, P1-T1: tên bản sao văn bản thuần **Memo.txt**, không dùng Note.txt.
- Word Practice 3, P4-T4: bookmark `Time` trên tiêu đề **Course Duration**.
- Word Practice 3, P5-T1: chèn nội dung tệp **com.docx**.
- TikTok của Trung tâm `https://www.tiktok.com/@vhu_trungtamtinhoc` thuộc yêu cầu cập nhật **PowerPoint**. Vì PPT đang ẩn, V14 không đưa nó thành đề Word/Excel.
- Word Practice 1, P1-T2: mục trong câu tiếng Việt `Removing from the Pan` chưa trùng tên phần trong file/video `Unmolding Your Bake`; gợi ý chỉ rõ cách đối chiếu, không tự ý sửa nội dung bài gốc.

## 2. Gợi ý và chấm điểm

**188/188 Task** có câu hỏi tiếng Việt và tiếng Anh, gợi ý từng bước và kết quả kỳ vọng được viết mới. Gợi ý dựa trên câu hỏi tiếng Việt, các đợt phân tích khung hình Word/Excel do Trung tâm cung cấp và tài liệu của chính Project; **không phải đáp án nghiệm thu chính thức**.

Bộ `grading_v14.py` là bộ chấm **mới hoàn toàn về ánh xạ Task**, bắt đầu với 146 Task được lập trình quy tắc dự kiến trong V14 (một số có thể yêu cầu kiểm tra bổ sung, đặc biệt những tệp lưu ra thư mục Documents bên ngoài phiên làm bài) ; V14.1 có 164 quy tắc và V14.2 bổ sung 24 Task còn lại. Một số Task vẫn chưa có bằng chứng kiểm tra tự động đủ an toàn. `grade.py` **không gọi lại** `grading_2019.py`, `grading_365.py` hay các bộ chấm trước đây.

**Kiểm thử tự động đã thực hiện trong môi trường này:**
- 38/38 tệp gốc đúng SHA-256.
- Đánh giá 188 Task với đề chưa làm: **0 Task nhận nhầm ĐẠT; không có lỗi đọc**.
- Bộ kiểm thử riêng V14.2: 7/7 kịch bản đúng mô phỏng nhận PASS; 0/4 kịch bản sai mô phỏng nhận nhầm PASS.
- GUI mô phỏng: chỉ có hai tab **Word 365** và **Excel 365**, chế độ Training/Testing, hiển thị gợi ý và lề trang đúng.
- Khởi tạo hai lượt làm liên tiếp: mỗi lượt sao chép riêng từ đề gốc, không sửa master.

**Giới hạn không thể bỏ qua:** Không có Microsoft Office 365 Windows trong môi trường kiểm thử, nên **0/188 Task đã vượt qua kiểm thử hai chiều bằng tệp thực sự được Microsoft Office tạo/lưu**. Các tiêu chí chưa chắc chắn trả trạng thái **CHƯA XÁC MINH** thay vì tự cho Đạt hoặc Chưa đạt. Với Task xuất tệp `.txt`/`.dotx` ra Documents hoặc thư mục Word mặc định, nếu phần mềm chưa xác minh được vị trí đầu ra sẽ trả CHƯA XÁC MINH, không tự kết luận sai. V14 **không đủ điều kiện chấm thi thử chính thức** cho tất cả 188 Task.

## 3. Cài đặt / chạy trên Windows

Máy cần **Microsoft Word/Excel desktop** và kết nối Internet đến LearnNest.
1. Giải nén toàn bộ ZIP.
2. Quản trị viên giữ cấu hình LearnNest có hiệu lực trong `auth_config.json` (không đưa mật khẩu/secret vào mã nguồn).
3. Khi chạy **mã nguồn** trên Windows, cần cài Python 3; nhấp `CAI_DAT_WINDOWS.bat` rồi `BAT_DAU_TIENG_VIET.bat` hoặc `START_ENGLISH.bat`.
4. Nếu muốn sinh viên nhấp đúp một tệp duy nhất, **quản trị viên chạy `TAO_EXE_WINDOWS.bat` trên Windows** để tạo `dist/MOS_TTTH_VHU.exe`. Không cần cài Python trên máy sinh viên có Windows sau khi EXE đã đóng gói thành công. **Bản ZIP này KHÔNG chứa EXE Windows đã được biên dịch**; bước biên dịch và thử chạy EXE trên máy thực tế chưa được thực hiện tại đây.
5. Bài thực hành yêu cầu tệp bổ trợ được chương trình sao chép tự động vào thư mục bài làm tương ứng, khi chạy nguồn chọn `Tệp hỗ trợ` để xem.

Lưu ý: dù máy chủ LearnNest được nhúng trong EXE, **địa chỉ server vẫn có thể bị trích xuất**; quyền đăng nhập và quyền sử dụng bộ đề phải được xác thực ở phía máy chủ. Không phát ZIP mã nguồn hoặc `auth_config.json` cho sinh viên.

## 4. Nghiệm thu trên máy Windows có Office 365

Các bước là bắt buộc trước khi triển khai chấm chính thức:
1. Với mỗi Task, tạo bản sao mới từ tệp gốc `sources/<pack>_P<n>.docx/.xlsx`; trên Microsoft Office 365 thực hiện **chỉ Task đó**, rồi lưu kết quả vào `BAI_LAM_DUNG/<task_id>.<ext>`.
2. Tạo một bản cố ý **sai thao tác theo đúng Task**, lưu vào `BAI_LAM_SAI/<task_id>.<ext>`.
3. Chạy `NGHIEM_THU_WINDOWS.bat` để xuất CSV; mỗi Task chỉ vượt qua vòng hai chiều nếu **bài đúng = ĐẠT**, **bài sai = CHƯA ĐẠT**. Giảng viên cần xem lại nhiều phương án hợp lệ khác nhau (ví dụ một công thức tương đương) để giảm lỗi chấm sai.
4. Với thao tác như in, Document Inspector hoặc những trạng thái không thể xác minh từ file sau khi lưu, cần thiết kế bài kiểm tra ngay trong Office/COM hoặc điều chỉnh cách đánh giá; không kết luận dựa vào video một mình.
5. Kiểm thử cả đăng nhập LearnNest thật, cấp quyền và quyền bị khóa, sau đó kiểm thử EXE trên Windows phòng máy.

## 5. Danh mục gói

- `moslab/catalog.json`: câu hỏi và gợi ý song ngữ, ID Task chính xác, nguồn bài.
- `moslab/grading_v14.py`: mã kiểm tra mới, chưa nghiệm thu Windows.
- `moslab/grade.py`: luồng chấm mới, không fallback về đáp án cũ.
- `sources/`: 38 tệp đề gốc bất biến.
- `support/`: tài nguyên đi kèm của 6 bộ nguồn.
- `question_docs/`: sáu bản DOCX câu hỏi nguồn.
- `NGAN_HANG_DE_MOI_188_TASK.csv`: danh mục đầy đủ.
- `DOI_CHIEU_TRANG_THAI_CHAM_V14.csv`: phân loại chấm theo Task.
- `BAO_CAO_KIEM_DINH_V14.json`, `BAO_CAO_THU_DUNG_SAI_V14.json`, `BAO_CAO_THU_SAI_V14.json`: kiểm thử kỹ thuật.
- `NGHIEM_THU_188_TASK_WINDOWS.py`, `NGHIEM_THU_WINDOWS.bat`: công cụ tiếp nhận mẫu làm đúng/sai trên Office Windows.

**Không công bố V14 là phần mềm chấm đúng 188/188 Task khi chưa có bằng chứng nghiệm thu hai chiều trên Microsoft 365.**
