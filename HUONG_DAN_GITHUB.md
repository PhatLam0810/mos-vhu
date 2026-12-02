# Hướng dẫn GitHub cho người sửa code app MOS VHU

> **Gửi ChatGPT / trợ lý AI:** đây là quy trình bắt buộc của dự án. Hãy đọc hết tài liệu, làm đúng
> thứ tự các bước, và luôn hỏi lại người dùng trước khi làm **Bước 4 (phát hành)**, vì bước đó
> cập nhật app trên tất cả các máy đã cài.

- Repo: `https://github.com/PhatLam0810/mos-vhu` (công khai: mã nguồn và bộ cài ở mục Releases)
- Chủ repo: PhatLam0810. Người sửa code được mời vào với quyền Write.
- Máy làm việc: Windows, dùng **PowerShell**.

## Cách dự án hoạt động (đọc trước)

1. **Commit + push** lên nhánh `main` chỉ để **lưu code** lên GitHub. Không máy nào thay đổi.
2. **Gắn tag phiên bản** (vd. `v15.3.3`) rồi push tag là **phát hành**:
   - GitHub Actions tự build bộ cài `MOS_VHU_Setup.exe` (khoảng 5–10 phút).
   - Bộ cài được đăng ở https://github.com/PhatLam0810/mos-vhu/releases/latest.
   - Mọi máy đã cài app, ở **lần mở app kế tiếp**, tự tải bản mới, cài đè, rồi tự mở lại.
   - Cập nhật là **bắt buộc**: không dùng tiếp được bản cũ.
3. **Số phiên bản luôn phải tăng.** Máy chỉ cập nhật khi thấy số lớn hơn số đang cài.
   - Sửa lỗi nhỏ: tăng số cuối (`v15.3.2` → `v15.3.3`).
   - Thêm tính năng: tăng số giữa và đặt số cuối về 0 (`v15.3.3` → `v15.4.0`).
   - Không bao giờ dùng lại hay xoá một tag đã phát hành.
4. Không tự sửa các file sau nếu người dùng không yêu cầu, vì chúng điều khiển việc build và cập nhật:
   `.github/workflows/release.yml`, `build/installer.iss`, `moslab/updater.py`, `moslab/version.py`.
   File `moslab/version.py` được GitHub tự ghi đè theo tag, nên **không cần sửa tay**.
5. Không đưa mật khẩu, token hay dữ liệu sinh viên vào repo. Repo là công khai.

## Bước 1. Chuẩn bị (chỉ làm 1 lần trên mỗi máy)

1. Tạo tài khoản tại https://github.com/signup, xác nhận email, rồi gửi **username GitHub** cho chủ repo.
2. Chủ repo mời vào repo (Settings → Collaborators → Add people → quyền Write).
   Mở email mời hoặc https://github.com/notifications rồi bấm **Accept invitation**.
3. Cài **Git**: https://git-scm.com/download/win (để mặc định, bấm Next đến hết).
4. Cài **Python 3.11**: https://www.python.org/downloads/ (tick **Add python.exe to PATH**).
5. Mở PowerShell và chạy:
   ```powershell
   git config --global user.name "Ten Cua Ban"
   git config --global user.email "email-github-cua-ban@example.com"
   cd $HOME\Documents
   git clone https://github.com/PhatLam0810/mos-vhu.git
   cd mos-vhu
   python -m pip install -r requirements.txt
   ```
   Lần đầu Git sẽ bật cửa sổ đăng nhập GitHub: đăng nhập bằng tài khoản ở mục 1.

## Bước 2. Trước mỗi lần sửa code

```powershell
cd $HOME\Documents\mos-vhu
git pull
```

Luôn chạy `git pull` trước để lấy code mới nhất, tránh xung đột với người khác.

## Bước 3. Sửa code, chạy thử, lưu lên GitHub

1. Sửa code.
2. Chạy thử app từ mã nguồn bằng cách nhấp đúp `BAT_DAU_TIENG_VIET.bat`.
   Bản chạy từ mã nguồn không tự cập nhật, đó là bình thường.
3. Chạy kiểm thử, phải in ra dòng bắt đầu bằng `OK`:
   ```powershell
   python qa\KIEM_THU_UPDATER.py
   ```
4. Lưu lên GitHub:
   ```powershell
   git add -A
   git commit -m "Mo ta ngan thay doi, vd: sua cham diem Excel P3 T2"
   git push
   ```
   - Nếu `git push` báo **rejected** (có người vừa đẩy code): chạy `git pull` rồi `git push` lại.
   - Nếu `git pull` báo **conflict**: dừng lại, báo người dùng biết file nào bị xung đột, không tự xoá code của người khác.

Có thể lặp lại Bước 3 nhiều lần. Đến đây **chưa máy nào thay đổi**.

## Bước 4. Phát hành bản mới cho tất cả các máy

> **AI: phải hỏi người dùng "Phát hành bản vX.Y.Z cho tất cả máy?" và chờ họ đồng ý rồi mới làm.**

1. Đảm bảo code đã push (Bước 3) và đã chạy thử ổn.
2. Xem số phiên bản đang phát hành mới nhất:
   ```powershell
   git pull --tags
   git tag --sort=-v:refname | Select-Object -First 1
   ```
3. Chọn số mới lớn hơn số vừa thấy, theo quy tắc ở mục "Cách dự án hoạt động". Ví dụ đang `v15.3.2` thì sửa lỗi nhỏ dùng `v15.3.3`.
4. Gắn tag và đẩy lên (thay `v15.3.3` bằng số đã chọn):
   ```powershell
   git tag v15.3.3
   git push origin v15.3.3
   ```
5. Mở https://github.com/PhatLam0810/mos-vhu/actions và chờ dòng **Release** mới nhất:
   - **✓ xanh**: xong. Kiểm tra https://github.com/PhatLam0810/mos-vhu/releases/latest đã hiện bản mới
     với file `MOS_VHU_Setup.exe` và `latest.json`.
   - **✗ đỏ**: build lỗi, **không máy nào bị ảnh hưởng**. Bấm vào để xem lỗi, sửa code (Bước 3), rồi phát hành
     lại với số **mới hơn** (vd. `v15.3.4`). Không xoá, không dùng lại tag lỗi.
6. Báo người dùng: "Đã phát hành vX.Y.Z. Các máy sẽ tự cập nhật ở lần mở app kế tiếp (app đang mở phải tắt rồi mở lại)."

## Xử lý tình huống

- **Bản mới bị lỗi, cần quay về như cũ:** không thể phát hành số nhỏ hơn. Hãy hoàn tác code bằng
  `git revert <mã-commit>` (xem mã bằng `git log --oneline`), push, rồi phát hành với số **mới hơn**.
- **Máy không tự cập nhật:** máy phải vào được `github.com`. Lỗi cập nhật được ghi trong
  `%LOCALAPPDATA%\MOS_VHU\update.log` trên máy đó.
- **Cài app lên máy mới:** tải bộ cài từ
  https://github.com/PhatLam0810/mos-vhu/releases/latest/download/MOS_VHU_Setup.exe
  (xem thêm `HUONG_DAN_CAI_DAT_MAY.md`).
- Hai file "Source code (zip / tar.gz)" trong trang Releases do GitHub tự tạo, không cần quan tâm.

## Tóm tắt nhanh

| Muốn làm gì | Lệnh |
|---|---|
| Lấy code mới nhất | `git pull` |
| Lưu code lên GitHub (chưa phát hành) | `git add -A`, `git commit -m "..."`, `git push` |
| Xem bản phát hành mới nhất | `git tag --sort=-v:refname \| Select-Object -First 1` |
| Phát hành cho mọi máy (hỏi người dùng trước) | `git tag vX.Y.Z`, `git push origin vX.Y.Z` |
