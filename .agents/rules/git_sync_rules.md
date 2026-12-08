---
description: Auto Git Sync & Memory Protocol for zOfit QS Pro
always_on: true
---

# Git Sync & Continuity Rules for zOfit QS Pro

## Khi Bắt Đầu Phiên Làm Việc (Mọi Máy Tính)
1. Khi người dùng yêu cầu tiếp tục dự án hoặc đọc `memory.md`:
   - Nếu chưa clone: `git clone https://github.com/magicxlll/zOfit.git .`
   - Nếu đã có thư mục git: kiểm tra Drift Guard (`git branch --show-current`, `git status --short`, `git rev-list --left-right --count origin/main...HEAD`) và `git pull origin main` để kéo code mới nhất.
   - Đọc `memory.md` để nắm Snapshot hiện tại, bài học kỹ thuật và nhật ký phiên trước; xem thêm `docs/LESSONS_LEARNED.md` và `docs/ARCHITECTURE_DECISIONS.md`.
   - Khi cần tra cứu chuẩn chung hệ sinh thái zApp hoặc bài học dùng chung, chạy `zapp-brain query "<từ khóa>" --budget 1500` (không đọc tràn lan vault `$HOME/.zapp-brain`).

## Tự Động Sao Lưu & Học Ngược Sau Mỗi Phiên Debug / Phát Triển
1. Chạy unit tests: `dotnet test engine/zOfit.Engine.Tests/zOfit.Engine.Tests.csproj`.
2. Cập nhật `memory.md` (mục 2 & mục 6) và `tasks/todo.md`.
3. Ghi bài học mới vào `docs/LESSONS_LEARNED.md` (gắn `[GLOBAL:security|uiux|audio|git|standard]` nếu dùng chung nhiều app) và/hoặc `docs/ARCHITECTURE_DECISIONS.md`, rồi đồng bộ về `$HOME/.zapp-brain/05-Apps-Knowledge/zofit/` qua `scripts/sync_to_brain.sh` (hoặc `zapp-brain learn --app zofit --promote-global ...` cho bài học dùng chung).
4. Tự động commit và push:
   ```powershell
   git status
   git add .
   git commit -m "<type>(<scope>): <mô tả>"
   git push origin main
   ```
5. Báo cáo trạng thái `Git Sync:` và `Brain Sync:` cho người dùng.

## Lưu Ý Về Git & File Lớn
- Không commit các file build nặng > 100MB (`dist/setup/zOfit_QS_Pro_Setup.exe`, `zofit-engine.exe`, `bin/`, `obj/`).
- Duy trì VBA Pure-ASCII và 100% công thức Excel sống.
