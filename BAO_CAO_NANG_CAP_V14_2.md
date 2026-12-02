# BÁO CÁO NÂNG CẤP MOS – TRUNG TÂM TIN HỌC VHU V14.2

**Ngày:** 02/12/2026 | **Loại:** Bản kiểm thử kỹ thuật, chưa phê duyệt chấm thi.

## Những thay đổi
- Giữ đúng bộ đề MOS 365 mới: 19 Project Word (91 Task), 19 Project Excel (97 Task); **không hiển thị PowerPoint**.
- Đã tiếp nhận và đối chiếu **24 ảnh giảng viên cung cấp** tương ứng 24 Task thiếu quy tắc ở V14.1.
- Cài `moslab/grading_v14_2.py` và nối vào `moslab/grading_v14.py` trước các quy tắc V14.1 để kiểm tra đích danh những Task này.
- Viết lại hướng dẫn song ngữ của 24 Task; câu hỏi gốc tiếng Việt, nội dung Excel và Word gốc không thay đổi.
- Không thay đổi cơ chế đăng nhập LearnNest và tạo bản sao đề gốc khi bắt đầu lượt học.

## Kết quả kiểm thử hiện tại
- Đối chiếu toàn bộ 188 đề gốc: **{'FAIL': 166, 'REVIEW': 22}**, không có đề gốc được nhận nhầm PASS.
- Thử file đúng bằng XML tổng hợp: **7** kịch bản nhận PASS.
- Thử file sai có chủ đích: **4** kịch bản không bị nhận PASS.
- Tệp bài thực tế được thao tác và lưu bằng Word/Excel 365 Windows: **0**.
- Tình trạng: **CHƯA PHÊ DUYỆT** để dùng kết quả thi thử chính thức.

## Bốn Task vừa nhận ảnh cuối
1. **W365_B1_P6_T4:** Bắt buộc Horizontal Scroll chứa đúng “Don't forget your calculator!”, kiểu Square; vị trí giữa dưới trang 2. Mã kiểm tra hình, chữ và wrap.
2. **W365_B1_P6_T5:** Viền của ảnh trang 1 Blue, Accent 1, Darker 25%; chấm OOXML theme accent1 + lumMod 75000 khi có thể xác định chính xác.
3. **X365_B1_P4_T6:** Biểu đồ Summary dùng Colorful Palette 2; chấm `xl/charts/colors*.xml` với `colorStyle id=11`. Đối chiếu dựa trên enum màu Office (EPPlus) và cờ màu biểu đồ Microsoft.
4. **X365_B2_P6_T1:** Bản đề gốc có A2 trống, B2 “Downtown”, C2 “Hillside Park”. Ảnh giáo viên cho thấy sau xử lý A2=Downtown, B2=Hillside Park, A3:A7 còn các nhãn và dữ liệu các cột dịch sang trái không mất bản ghi. Chấm đối chiếu *toàn bộ giá trị* A2:G7 với đề gốc, không chỉ thấy ô đã gộp.

## Các giới hạn phải tiếp tục nghiệm thu
- **Style Set** (Lines Stylish, Lines Simple, Centered), **Artistic Effects**, kiểu ảnh/SmartArt, và một số hiệu ứng chỉ có tên preset trong giao diện Word; ảnh chưa cung cấp tất cả mã OOXML định danh. Không tự gán PASS nếu thiếu bằng chứng.
- Không sử dụng tệp “đáp án giáo viên” tùy ý trên máy sinh viên để tránh gian lận. Cần chữ ký hoặc kiểm tra phía server nếu xây bộ đáp án chuẩn.
- Bản phát hành này là **source + launcher Windows**. Tệp `MOS_TTTH_VHU.exe` cần được biên dịch và thử trên Windows có Microsoft 365.

## Tệp kiểm thử và đối chiếu
- `DOI_CHIEU_24_TASK_V14_2.csv`: 24 Task, hướng dẫn, trạng thái.
- `DOI_CHIEU_188_TASK_V14_2.csv`: toàn bộ ngân hàng 188 Task.
- `BAO_CAO_KIEM_DINH_V14_2.json`: số liệu và từng test.
- `qa/fixtures_v14_2/`: các file tổng hợp để thử quy tắc; **không phải đáp án thật**.
- `KIEM_TRA_V14.py`: kiểm tra câu hỏi, đề gốc, tính toàn vẹn và không chấm nhầm đề gốc.
