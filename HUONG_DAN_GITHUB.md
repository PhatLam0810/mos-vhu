# Hướng dẫn GitHub cho người sửa code app MOS VHU

> Tài liệu này viết để dán cho ChatGPT/AI hỗ trợ đọc và làm theo từng bước.
> Repo mã nguồn: `https://github.com/PhatLam0810/mos-vhu` (riêng tư).
> Repo phát hành: `https://github.com/PhatLam0810/mos-vhu-releases` (công khai, chỉ chứa bộ cài).

## Nguyên tắc quan trọng

- Push code lên nhánh `main` **không** làm thay đổi 100 máy. Chỉ khi **gắn tag phiên bản** (vd. `v15.4.0`) thì GitHub mới build bộ cài và mọi máy tự cập nhật ở lần mở app kế tiếp. Cập nhật là **bắt buộc**: bản cũ không dùng tiếp được.
- Số phiên bản phải **luôn tăng** (15.3.0 → 15.3.1 → 15.4.0 …). Máy chỉ cập nhật khi thấy số lớn hơn số đang cài.
- Không đưa mật khẩu, token hay dữ liệu sinh viên vào repo.

## 1. Tạo tài khoản và nhận quyền (làm 1 lần)

1. Vào https://github.com/signup, tạo tài khoản bằng email của bạn, xác nhận email.
2. Gửi **tên tài khoản GitHub** (username) cho chủ repo (anh Phát).
3. Chủ repo mời bạn: repo `mos-vhu` → **Settings → Collaborators → Add people** → nhập username → quyền **Write**.
4. Mở email mời (hoặc https://github.com/notifications) → **Accept invitation**.

## 2. Cài công cụ (làm 1 lần, máy Windows)

1. Cài Git: https://git-scm.com/download/win (để mặc định, bấm Next đến hết).
2. Cài Python 3.11: https://www.python.org/downloads/ (tick **Add python.exe to PATH**).
3. Mở **PowerShell**, cấu hình tên hiển thị khi commit:
   ```powershell
   git config --global user.name "Ten Cua Ban"
   git config --global user.email "email-github-cua-ban@example.com"
   ```
4. Tải code về (lần đầu sẽ bật cửa sổ đăng nhập GitHub, đăng nhập bằng tài khoản ở bước 1):
   ```powershell
   cd $HOME\Documents
   git clone https://github.com/PhatLam0810/mos-vhu.git
   cd mos-vhu
   python -m pip install -r requirements.txt
   ```
5. Chạy thử app từ mã nguồn: nhấp đúp `BAT_DAU_TIENG_VIET.bat` (bản chạy từ mã nguồn không tự cập nhật).

## 3. Mỗi lần sửa code

```powershell
cd $HOME\Documents\mos-vhu
git pull                      # lấy code mới nhất trước khi sửa
# ... sửa code, chạy thử ...
python qa\KIEM_THU_UPDATER.py # phải in "OK"
git add -A
git commit -m "Mo ta ngan thay doi, vd: sua cham diem Excel P3 T2"
git push
```

Nếu `git push` báo bị từ chối (rejected) vì có người khác vừa đẩy code: chạy `git pull` rồi `git push` lại.

## 4. Phát hành bản mới cho 100 máy

Chỉ làm khi đã chạy thử kỹ bản trên máy mình.

```powershell
cd $HOME\Documents\mos-vhu
git pull
git tag v15.4.0               # đổi thành số lớn hơn bản đang phát hành
git push origin v15.4.0
```

Sau đó mở https://github.com/PhatLam0810/mos-vhu/actions và chờ dòng **Release** có dấu ✓ xanh (khoảng 5–10 phút).
Xong thì bản mới nằm ở https://github.com/PhatLam0810/mos-vhu-releases/releases/latest.
Mỗi máy sẽ tự tải và cài bản mới ở lần mở app kế tiếp.

- Dấu ✗ đỏ: bấm vào để xem lỗi, sửa code, rồi phát hành bằng một số phiên bản **mới hơn** (vd. `v15.4.1`).
- Muốn quay về bản cũ: sửa code về như cũ (`git revert ...`), rồi phát hành bằng số **mới hơn**. Không thể phát hành số nhỏ hơn.
- Xem phiên bản mới nhất đã phát hành: `git tag --sort=-v:refname | Select-Object -First 1`.

## 5. Cấu trúc liên quan đến cập nhật (không cần sửa)

- `moslab/version.py`: số phiên bản, được ghi đè tự động theo tag khi build.
- `moslab/updater.py`: mỗi lần mở app, đọc `latest.json` của bản phát hành mới nhất, tải bộ cài, kiểm tra SHA256, cài im lặng rồi tự mở lại app.
- `build/installer.iss`: bộ cài Windows (Inno Setup), cho chọn thư mục cài và tạo biểu tượng Desktop.
- `.github/workflows/release.yml`: GitHub tự build và phát hành khi có tag `v*.*.*`.
