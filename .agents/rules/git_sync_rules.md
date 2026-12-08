---
description: Auto Git Sync & Memory Protocol for zOfit QS Pro
always_on: true
---

# Git Sync & Continuity Rules for zOfit QS Pro

## Khi Bắt Đầu Phiên Làm Việc (Mọi Máy Tính)
1. Khi người dùng yêu cầu tiếp tục dự án hoặc đọc `PROJECT_MEMORY.md` / `memory.md`:
   - Nếu chưa clone: `git clone https://github.com/magicxlll/zOfit.git .`
   - Nếu đã có thư mục git: kiểm tra Drift Guard (`git branch --show-current`, `git status --short`, `git rev-list --left-right --count origin/main...HEAD`) và `git pull origin main` để kéo code mới nhất.
   - Đọc trọn bộ `PROJECT_MEMORY.md` (Tầng 1, `<= 32 KB / 320 dòng`), xem thêm `memory.md` / `docs/LESSONS_LEARNED.md` / `docs/ARCHITECTURE_DECISIONS.md` khi cần.
   - Trước khi grep/đọc nhiều file nguồn, chạy `graphify query "<câu hỏi>" --budget 1500`; khi cần tra cứu chuẩn chung hệ sinh thái zApp, chạy `zapp-brain query "<từ khóa>" --budget 1500`.

## Tự Động Sao Lưu & Học Ngược Sau Mỗi Phiên Debug / Phát Triển
1. Chạy unit tests: `dotnet test engine/zOfit.Engine.Tests/zOfit.Engine.Tests.csproj` và `python scripts/check_memory_health.py`.
2. Cập nhật `PROJECT_MEMORY.md`, `memory.md` (mục 2 & mục 6) và `tasks/todo.md`.
3. Cập nhật đồ thị Graphify (`bash scripts/update_knowledge_graph.sh --incremental` hoặc `& "C:\Program Files\Git\bin\bash.exe" scripts/update_knowledge_graph.sh --incremental` trên PowerShell).
4. Ghi bài học mới vào `docs/LESSONS_LEARNED.md` (gắn `[GLOBAL:security|uiux|audio|git|standard]` nếu dùng chung nhiều app) và/hoặc `docs/ARCHITECTURE_DECISIONS.md`, rồi đồng bộ về `$HOME/.zapp-brain/05-Apps-Knowledge/zofit/` qua `scripts/sync_to_brain.sh` (hoặc `zapp-brain learn --app zofit --promote-global ...` cho bài học dùng chung).
5. Tự động commit và push:
   ```powershell
   git status
   git add .
   git commit -m "<type>(<scope>): <mô tả>"
   git push origin main
   ```
6. Báo cáo trạng thái `Git Sync:` và `Brain Sync:` cho người dùng.

## Lưu Ý Về Git & File Lớn
- Không commit các file build nặng > 100MB (`dist/setup/zOfit_QS_Pro_Setup.exe`, `zofit-engine.exe`, `bin/`, `obj/`) hoặc `graphify-out/`.
- Duy trì VBA Pure-ASCII và 100% công thức Excel sống.
