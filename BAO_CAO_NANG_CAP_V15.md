# MOS – Trung tâm Tin học VHU V15.0
**Bản kiểm thử nội bộ ngày 02/12/2026 – tiếp nối V14.2.**

## Nội dung sửa theo yêu cầu
1. Rà soát 188 Task song ngữ; loại bỏ 496 dòng hướng dẫn chung, rút gọn nội dung lặp và bỏ các mốc/video trong hướng dẫn hiển thị. Bỏ nút video, liên kết video theo Task/Project. Tài liệu minh chứng lịch sử dành cho QA vẫn giữ trong gói nguồn.
2. Lỗi Word Practice 1 – Project 1 – Task 6: đề nguồn có Picture 7 trong mục Unmolding Your Bake sẵn `wrapTight`; bộ chấm cũ so sánh số đối tượng Tight tăng lên nên thao tác Tight đúng vẫn FAIL. V15 kiểm tra trực tiếp đối tượng ảnh dựa trên ảnh nhúng và định danh, không đếm đối tượng toàn tài liệu. Khi tạo/reset lượt thực hành mới, chỉ đặt Picture 7 thành Square trong **bản làm việc** để sinh viên phải thực hiện Tight. 38 tệp gốc không đổi SHA-256. Bài làm cũ đã có đúng Tight được chấm ĐẠT nếu xác định được ảnh. Cải thiện tương tự tiêu chí Square của Word Practice 1 – Project 5 – Task 4.
3. Cửa sổ gợi ý từng bước, gợi ý kết quả, kiểm tra Task, xem kết quả dùng một cửa sổ chung; đổi Task/Project hoặc mở gợi ý khác sẽ đóng cửa sổ trước. Gợi ý kết quả là mô tả tiêu chí cần đạt, không thêm video hay ảnh mới.
4. Task luôn sắp xếp theo số gốc tăng dần; mặc định Project cũng không trộn. Nếu bật tùy chọn trộn, chỉ trộn Project. Excel Practice 1 – Project 5 thiếu Task 2 trong ngân hàng đề nguồn, nên giữ Task 1, 3, 4, 5 để không nhầm đáp án.
5. Thi thử chọn một trong 6 bộ Practice hoàn chỉnh theo môn, không trộn Word/Excel hoặc chọn rời các Task phụ thuộc chung tệp. Mỗi bộ đã đáp ứng 5–8 Project, 1–7 Task/Project, 25–35 Task. Đồng hồ đếm ngược chung 50 phút, không đặt lại khi đổi Project. Không hiển thị gợi ý/chấm riêng trong lúc thi. Hết giờ chốt Project hiện tại, các Project chưa thực hiện nhận 0 điểm, không mở Project mới. Kết quả toàn bài hiện sau nộp/hết giờ, lưu `exam_summary.json` và `session.json`. Có thể kết thúc thi sớm.

## Phân bổ điểm
Mọi Task có trọng số bằng nhau: 1000/N. Điểm toàn bài = phần nguyên của 1000 × số Task đạt / tổng Task được giao (không cộng điểm 1000 từng Project). Ngưỡng đạt: 700/1000. Khi có REVIEW hoặc ERROR, hiển thị khoảng điểm tối thiểu–tối đa; không tự coi câu chưa xác minh là sai/đúng. Kết luận đạt nếu điểm tối thiểu >=700, chưa đạt nếu điểm tối đa <700, còn lại cần xác minh. Task chưa mở do kết thúc sớm/hết giờ tính 0. Đây là cách phân bổ nội bộ theo yêu cầu, không phải thuật toán trọng số chính thức của MOS.

| Bộ thi | Project | Task | Số Task đúng tối thiểu nếu tất cả đã xác minh |
|---|---:|---:|---:|
| Word Practice 1 | 6 | 29 | 21 |
| Word Practice 2 | 7 | 28 | 20 |
| Word Practice 3 | 6 | 34 | 24 |
| Excel Practice 1 | 6 | 34 | 24 |
| Excel Practice 2 | 6 | 30 | 21 |
| Excel Practice 3 | 7 | 33 | 24 |

## Kiểm thử đã chạy
- 38/38 tệp nguồn đúng SHA-256; 188 Task trên tệp master: 165 FAIL, 23 REVIEW, 0 PASS, 0 ERROR. Riêng P1/T6 master đã có Tight, nên trả REVIEW khi kiểm tra master; bản làm việc đã chuẩn bị trả FAIL trước thao tác.
- 4/4 kịch bản Tight: ban đầu Square FAIL; đổi nhầm Picture 5 thành Tight FAIL; đúng Picture 7 Tight PASS; đổi lại Square FAIL. Thử bằng XML, không phải kết quả do Office Windows tạo.
- 6/6 Practice đúng cấu trúc, điểm 0/1000, ngưỡng đạt, dưới ngưỡng và trường hợp cần xác minh.
- GUI Tk mô phỏng: đóng cửa sổ cũ khi đổi Task; mở kết quả mới; nộp Project tiếp theo; tự kết thúc giữa bài khi hết giờ, ghi nhận Project chưa làm; lưu kết quả và về trang chủ.
- Bộ kiểm thử OOXML V14.1 đã chạy lại thành công.
- Gói không chứa EXE đã biên dịch. Chưa thử trực tiếp Microsoft 365 Windows, đăng nhập thực tế hay nhận kết quả trên LearnNest. Giữ API LearnNest cũ; điểm tổng hợp mới lưu cục bộ. Cần kiểm tra máy chủ nếu muốn đồng bộ thêm tổng điểm.
- Không khẳng định 188 Task đã nghiệm thu. Cần kiểm tra lỗi người dùng gặp trực tiếp trên Word Windows và các Task khác bằng tệp bài làm thật.

## Chạy thử
`CAI_DAT_WINDOWS.bat` (nếu chưa cài thư viện), sau đó `BAT_DAU_TIENG_VIET.bat`.
Kiểm tra ngân hàng: `KIEM_TRA_BO_DE.bat`. Kiểm tra hồi quy: `py -3 qa\KIEM_THU_V15.py --gui` (GUI mô phỏng, không cần tài khoản thật).
Đóng gói EXE trên Windows: `TAO_EXE_WINDOWS.bat`. Không phát mã nguồn và tài liệu QA cho sinh viên.
