# zOfit QS Pro — Quy Tắc Điều Hành AI Agent (GEMINI.md)

> Thuộc hệ sinh thái **zApp** (`zofit`) · Stack: `dotnet8-excel-vba` (`.NET 8 WinForms` + Pure-ASCII VBA `.xlam` + AutoCAD MCP TCP 9877)  
> Kho tri thức trung tâm: `$HOME/.zapp-brain` (`INDEX_MOC.md`) · Túi tri thức riêng: `05-Apps-Knowledge/zofit/`

Tài liệu này là quy tắc bất biến dành cho mọi AI Agent (Antigravity, Gemini, Claude, Codex, Cursor...) khi làm việc với dự án **zOfit QS Pro**.

---

## 1. QUY TẮC BẮT ĐẦU PHIÊN (Session Initialization, Drift Guard & Đồng Bộ Đa Máy)

Khi người dùng yêu cầu: **"Đọc file memory dự án và tiếp tục phát triển dự án"** (hoặc `"đọc memory dự án và ..."` trên bất kỳ máy tính nào):

1. **Kiểm tra Drift Guard và Cập nhật Git Repository Mới Nhất**:
   - Nếu thư mục hiện tại chưa có kho Git:
     ```powershell
     git clone https://github.com/magicxlll/zOfit.git .
     ```
   - Nếu đã có kho Git:
     ```powershell
     git fetch origin
     git branch --show-current
     git status --short
     git rev-list --left-right --count origin/main...HEAD
     git pull origin main
     ```
     Đảm bảo luôn làm việc trên nhánh `main` và có mã nguồn mới nhất từ `https://github.com/magicxlll/zOfit.git`.

2. **Nạp Ngữ Cảnh Dự Án Theo Chuẩn Bộ Nhớ 3 Tầng**:
   - Đọc **100% `PROJECT_MEMORY.md`** (Tầng 1 Working Memory `<= 32 KB / 320 dòng`, nắm ngay kiến trúc, phiên bản, 5 BƯỚC trượt gần nhất & 8 bài học nóng; đối chiếu `memory.md` nếu cần).
   - Đọc `tasks/todo.md` để xác định các task đang chờ triển khai.
   - Đọc sâu Tầng 2 (`docs/LESSONS_LEARNED.md`, `docs/ARCHITECTURE_DECISIONS.md`, `docs/project_memory_full.md`, `docs/PROJECT_HANDOVER_AND_DEBUG_GUIDE.md`) và `docs/spec.md` khi cần đối chiếu nghiệp vụ QS / BIM / CAD / Rebar.

---

## 2. TRA CỨU TRI THỨC TIẾT KIỆM TOKEN (`graphify` + `zapp-brain`)

- **Mã nguồn nội bộ (`graphify`):** Trước khi grep/đọc hàng loạt file nguồn, truy vấn đồ thị AST của dự án (`graphify-out/graph.json`):
  ```sh
  graphify query "<câu hỏi kỹ thuật>" --budget 1500
  ```
- **Tri thức hệ sinh thái (`zapp-brain`):** **KHÔNG** đọc tràn lan các file thô trong `$HOME/.zapp-brain`. Khi cần tra cứu chuẩn chung hệ sinh thái, bài học dùng chung hoặc case của `zofit`, luôn chạy:
  ```sh
  zapp-brain query "<từ khóa>" --budget 1500
  ```
- Chỉ đọc chi tiết 1 ghi chú nguyên tử khi kết quả query trỏ đúng tới file cần xem:
  ```sh
  zapp-brain read <slug>
  ```

---

## 3. KIẾN TRÚC BỘ NHỚ 3 TẦNG & CẢNH BÁO NGỮ CẢNH PHIÊN

- **Tầng 0 (`AGENTS.md` / `GEMINI.md`)**: Chỉ thị bất biến (`AGENTS.md <= 18 KB / 200 dòng`).
- **Tầng 1 (`PROJECT_MEMORY.md`)**: `<= 32 KB / 320 dòng`, tối đa **5 `BƯỚC`** ở Mục III và **15 bài học nóng** ở Mục IV; chi tiết cũ xoay vòng về `docs/project_memory_full.md` & `docs/LESSONS_LEARNED.md` (giữ `memory.md` đồng bộ tương thích ngược).
- **Cảnh báo Ngữ cảnh Phiên**: Chạm **Ngưỡng Vàng (`~120k–150k tokens`)** nhắc chạy `/compact`; chạm **Ngưỡng Đỏ (`~200k–250k tokens`)** chốt `PROJECT_MEMORY.md` + `docs/LESSONS_LEARNED.md` + Graphify + `sync_to_brain.sh` + `git push` rồi đề xuất phiên mới sạch.

---

## 4. QUY TẮC TỰ ĐỘNG HỌC NGƯỢC & SAO LƯU SAU MỖI PHIÊN DEBUG / PHÁT TRIỂN

Sau mỗi phiên debug, sửa lỗi, hoàn thành một tính năng, hoặc trước khi kết thúc phiên:

1. **Xác Minh Chất Lượng (Verification Gate)**:
   - Chạy kiểm thử tự động của Engine:
     ```powershell
     dotnet test engine/zOfit.Engine.Tests/zOfit.Engine.Tests.csproj
     ```
   - Chạy kiểm định sức khỏe Bộ nhớ 3 Tầng:
     ```powershell
     python scripts/check_memory_health.py
     ```
   - Cập nhật lại đồ thị Graphify (`graphify-out/` được `.gitignore` bỏ qua):
     - Git Bash / macOS / Linux: `bash scripts/update_knowledge_graph.sh --incremental`
     - Windows PowerShell: `& "C:\Program Files\Git\bin\bash.exe" scripts/update_knowledge_graph.sh --incremental`
   - Nếu có thay đổi ở mã nguồn VBA hoặc Engine cần phát hành: Chạy `build/build_release.ps1` để kiểm tra E2E COM.
   - Mọi unit test & `check_memory_health.py` phải **PASS 100% (0 errors)** trước khi commit.

2. **Cập Nhật Bộ Nhớ Dự Án & Đồng Bộ Về `zapp-brain`**:
   - Cập nhật `PROJECT_MEMORY.md`, `memory.md` (Mục 2 & Mục 6) và đánh dấu `[x]` trong `tasks/todo.md`.
   - Ghi nhận RCA + quy tắc phòng tránh mới vào `docs/LESSONS_LEARNED.md` theo định dạng `N. **Tiêu đề:** ...`:
     - Nếu bài học dùng chung được cho các app khác trong hệ sinh thái zApp, gắn nhãn **`[GLOBAL:security|uiux|audio|git|standard]`** trong tiêu đề để tự thăng hạng về `04-Lessons-Learned/`.
     - Nếu bài học chỉ đặc thù cho `zOfit` (Excel/VBA/AutoCAD), **không** gắn `[GLOBAL]` để giữ gọn trong `05-Apps-Knowledge/zofit/zofit-LESSONS.md`.
   - Nếu có ADR hoặc case kiến trúc mới, ghi vào `docs/ARCHITECTURE_DECISIONS.md` (`## ADR-NN:` hoặc `### Case: ...`).
   - Chạy đồng bộ về `$HOME/.zapp-brain/05-Apps-Knowledge/zofit/` (không đụng Git hooks hay pipeline build hiện tại):
     - Trên Git Bash / macOS / Linux: `bash scripts/sync_to_brain.sh`
     - Trên Windows PowerShell (tránh `bash` trỏ nhầm vào WSL): `& "C:\Program Files\Git\bin\bash.exe" scripts/sync_to_brain.sh` hoặc `zapp-brain harvest --app zofit --from-dir . --lessons-file docs/LESSONS_LEARNED.md --preserve-profile --push`
   - Hoặc ghi nhanh 1 bài học đơn lẻ kèm thăng hạng toàn cục:
     ```sh
     zapp-brain learn --app zofit --category <security|uiux|audio|git|standard> --promote-global --title "<Tiêu đề>" --summary "<Tóm tắt RCA & cách phòng tránh>"
     ```

3. **Tự Động Commit & Push Lên GitHub**:
   - Thực hiện lệnh:
     ```powershell
     git status
     git add .
     git commit -m "<type>(<scope>): <tóm tắt ngắn gọn thay đổi>"
     git push origin main
     ```
   - Báo cáo rõ ràng commit hash, trạng thái `Git Sync:` và `Brain Sync:` cho người dùng.

---

## 5. CÁC NGUYÊN TẮC KỸ THUẬT BẤT DI BẤT DỊCH (Technical Invariants)

1. **100% Công Thức Excel Sống (Pure Excel Formula Output)**:
   - Toàn bộ bảng tính chi tiết và bảng thống kê thép phải dùng 100% công thức Excel sống tương thích Excel 2007–365.
   - Tuyệt đối không dùng hàm mới (`LET`, `LAMBDA`, `XLOOKUP`, `IFS`) hoặc VBA UDF trong ô kết quả gửi cho CĐT/Sếp.
   - Tuyệt đối không xuất "số chết".

2. **Mã Nguồn VBA Thuần ASCII (Pure ASCII)**:
   - Tất cả các file `.bas`, `.cls`, `.txt` trong `src/vba/` chỉ chứa ký tự mã ASCII $\le 127$.
   - Chuỗi tiếng Việt có dấu phải mã hóa qua hàm `DecodeUtf8(Chr(...))` hoặc Unicode Escape.

3. **AutoCAD MCP Live Integration**:
   - Toàn bộ logic quét bảng CAD, nhận diện tọa độ, dịch mã TCVN3 sang Unicode, bóc tách tiết diện và bố trí thép được xử lý 100% bằng code C# .NET 8 cục bộ qua cổng TCP 9877.
   - Hoàn toàn độc lập, không yêu cầu kết nối mạng, không gửi dữ liệu ra ngoài, và không phụ thuộc dịch vụ AI đám mây.

4. **Bảo Vệ Kích Thước File Git**:
   - Tuyệt đối không commit file nhị phân lớn $> 100\text{ MB}$ (file bộ cài `dist/setup/zOfit_QS_Pro_Setup.exe`, `zofit-engine.exe`, thư mục `bin/`, `obj/`, `.vs/`) hoặc `graphify-out/`.
   - Luôn duy trì file `.gitignore` chuẩn hóa.

5. **Zero-PII & Không Phá Hooks / Build Pipeline**:
   - Tuyệt đối không commit token (`ghp_`, `github_pat_`, `gho_`), private key hay đường dẫn tuyệt đối máy dev vào repo hoặc `zapp-brain`.
   - Không chạy `zapp-init` ghi đè dự án hiện hữu và không làm hỏng `.git/hooks/` hay `build/` scripts.
