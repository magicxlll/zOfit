# 🧠 BỘ NHỚ NÓNG DỰ ÁN (WORKING MEMORY): zOfit QS Pro

> **Dự án**: `zofit` (`dotnet8-excel-vba`) | **Nhánh chính**: `main` | **Phiên bản**: `v3.2.0` (`2026-12-08`)  
> **Cấu hình zApp**: `UI=custom` | `Security=s1` | `Infra=local-installer` | **Brain**: `$HOME/.zapp-brain/05-Apps-Knowledge/zofit/`  
> **Kiến trúc Bộ nhớ 3 Tầng**: Tầng 0 [`AGENTS.md`](AGENTS.md) · Tầng 1 tệp này (`<= 32 KB / 320 dòng`) · Tầng 2 [`docs/LESSONS_LEARNED.md`](docs/LESSONS_LEARNED.md), [`docs/project_memory_full.md`](docs/project_memory_full.md), [`docs/PROJECT_HANDOVER_AND_DEBUG_GUIDE.md`](docs/PROJECT_HANDOVER_AND_DEBUG_GUIDE.md).

---

## I. 📋 QUY TẮC & CẤU HÌNH ĐÃ CHỐT

1. **4 Nguyên tắc Bất biến của Sản phẩm**:
   - **Chỉ làm việc trong Microsoft Excel** (Tab Ribbon `zOfit QS Pro`), không tạo phần mềm tách biệt.
   - **Kiến trúc Lai + 1-Click Installer**: Add-in `.xlam` mỏng + Engine `.NET 8 WinForms` (`zofit-engine.exe`) + `zOfit_QS_Pro_Setup.exe`.
   - **Đầu ra 100% công thức Excel sống (2007–365)**: Cấm `LET`/`LAMBDA`/`XLOOKUP`/`IFS`, cấm UDF, cấm xuất số chết.
   - **Thực dụng**: Giữ ô kích thước mở tương thích `Linkcad`; `SyncEngine` bám `ElementID` bảo toàn 100% dòng `MANUAL`.
2. **Ràng buộc Kỹ thuật & Bảo mật**:
   - **VBA Pure ASCII** (`byte <= 127` ở `src/vba/`); **AutoCAD MCP Offline 100%** cục bộ qua TCP `9877` (0% Cloud/AI).
   - **Giới hạn Git & Zero-PII**: Không commit file `> 100 MB` (`dist/setup/`, `dist/engine/`, `bin/`, `obj/`) và `graphify-out/`; tuyệt đối không để token hay đường dẫn user cục bộ trong repo hoặc `zapp-brain`. Không phá `.git/hooks/` hay `build/` scripts.
3. **Kỷ luật Memory & Ngữ cảnh Phiên**:
   - Kiểm tra tự động bằng `python scripts/check_memory_health.py` (`<= 32 KB / 320 dòng`, tối đa **5 BƯỚC** ở Mục III, tối đa **15 bài học nóng** ở Mục IV).
   - **Ngưỡng Vàng (`~120k–150k tokens`)**: Nhắc chạy `/compact`. **Ngưỡng Đỏ (`~200k–250k tokens`)**: Chốt Memory + Graphify + `sync_to_brain.sh` + `git push` rồi chuyển phiên sạch.

---

## II. 🏛️ KIẾN TRÚC HIỆN TẠI

- **Luồng nghiệp vụ chuẩn**: `AutoCAD (TCP 9877 MCP / Linkcad / Raw Dump)` → `QS_Spec` (`SPEC_*`) + `QS_Data` + `QS_RebarConfig` → `zOfit_QS_Pro.xlam` (18 module VBA Pure-ASCII + `customUI14.xml`) ↔ JSON File IPC (`%TEMP%\zofit_ipc\`, `InvariantCulture`) ↔ `zofit-engine.exe` (`.NET 8 WinForms`) → Sinh thuần công thức sống (`<Building>_Detail`, `TKT_<Building>`, `TH_Thep_ToanCT`, `Finishing_Detail`, `Civil_Detail`, Map-Link BOQ).
- **Modules chính trong Engine (`engine/zOfit.Engine/`)**: `RcDetailGenerator`, `RebarBbsGenerator`, `BarShapeCatalog`, `FinishingEngine`, `InfraEngine`, `SyncEngine`, `CadTextParser`, `AutoCadMcpClient`, `Tcvn3Converter`, `CadBeamSectionParser`, `RebarEditorForm`, `RebarParamCalculator`, `StructuralDiagramRenderer`.
- **Phân phối & Tri thức**: Bộ cài `dist/setup/zOfit_QS_Pro_Setup.exe` (`137.04 MB`, biên dịch qua `build/build_release.ps1`); đồ thị mã nguồn `graphify-out/` (`scripts/update_knowledge_graph.sh`); kho tri thức hệ sinh thái `$HOME/.zapp-brain/05-Apps-Knowledge/zofit/` (`scripts/sync_to_brain.sh`).

---

## III. 🎯 5 BƯỚC PHÁT TRIỂN GẦN NHẤT (CHẾ ĐỘ CỬA SỔ TRƯỢT)

### 🎯 BƯỚC 6: Bảng Vẽ & Nhập Thép Trực Quan `RebarEditorForm` v3.1 (2026-11-20)
- Xây dựng `RebarEditorForm` + `StructuralDiagramRenderer` + `RebarParamCalculator` (GDI+ mặt bằng/mặt cắt 6 nhóm cấu kiện, tô sáng thanh chọn, nạp/sửa không giới hạn từ menu chuột phải `QS_Data` & `QS_RebarConfig`) + tài liệu `docs/HUONG_DAN_QS_REBARCONFIG.md`.
- Xử lý bẫy `STARTUPINFO.wShowWindow = SW_HIDE` bằng `ShowWindow(Handle, 5)`; `dotnet test` 19/19 PASS, UIAutomation xác nhận Form `1240x770`.

### 🎯 BƯỚC 7: AutoCAD MCP Live Integration & Dầm Đa Lớp v3.2 (2026-11-21)
- Xây dựng `AutoCadMcpClient` (TCP `9877` offline 100%), `Tcvn3Converter`, `CadBeamSectionParser` (ngưỡng dòng `50`, bỏ fallback quét mù, chuẩn hóa `T1/B1` `D07`, gia cường `D06`, đai ngoài `D39`, C-tie `D24` đa nhánh, thép giá/bên `D01`), `StructuralDiagramRenderer` 3 vùng, nút Ribbon `btnScanCadBeam`.
- `dotnet test` 22/22 PASS, quét live AutoCAD 6 dầm (`1MBX1`..`1MBX9`), `build_release.ps1` PASS 100%, thiết lập Git repo & rules ban đầu.

### 🎯 BƯỚC 8: Gắn Nối An Toàn vào `zapp-brain` Ecosystem Vault (2026-12-08)
- Cài `graphifyy` + đồng bộ `$HOME/.zapp-brain` (vá tương thích Windows `msvcrt`/UTF-8 cho CLI `zapp-brain`), đăng ký `05-Apps-Knowledge/zofit/`.
- Khởi tạo `docs/LESSONS_LEARNED.md` (8 bài học) & `docs/ARCHITECTURE_DECISIONS.md` (5 ADR + Case MCP v3.2.0), cập nhật `AGENTS.md`/`GEMINI.md`/`.agents/rules/git_sync_rules.md`, tạo `scripts/sync_to_brain.sh` (LF, `100755`) & `.gitattributes`, harvest thành công sang `zapp-brain` (`02d8ee5`).

### 🎯 BƯỚC 9: Chuẩn Hóa Bộ Nhớ 3 Tầng zApp & Đồ Thị Tri Thức Graphify (2026-12-08)
- Hoàn thiện Bộ nhớ 3 Tầng chuẩn zApp: tạo `PROJECT_MEMORY.md`, `docs/project_memory_full.md`, `docs/PROJECT_HANDOVER_AND_DEBUG_GUIDE.md`, `scripts/check_memory_health.py` (giữ `memory.md` đồng bộ tương thích ngược).
- Thiết lập Graphify (`.graphifyignore`, `scripts/update_knowledge_graph.sh`, gitignore `graphify-out/`), dựng đồ thị AST mã nguồn C#/Python/PS1/Docs và tích hợp quy trình kiểm tra tự động cuối phiên.

### 🎯 BƯỚC 10: Lập Spec & Implementation Plan Nền Tảng + Lộ Trình `v3.3`–`v4.0` (2026-12-08)
- Kiểm toán codebase phát hiện 5 điểm nghẽn nền tảng (đường dẫn cứng trong `build/*.ps1`, lệch phiên bản `2.1`/`2.1.0`, thiếu `CONSTRAINTS.md`, `AutoCadMcpClient` nuốt lỗi im lặng, tài liệu chưa khớp `v3.2`).
- Ban hành [`docs/SPEC_V3_3_TO_V4_ROADMAP.md`](docs/SPEC_V3_3_TO_V4_ROADMAP.md) và [`tasks/plan_v3_3_to_v4.md`](tasks/plan_v3_3_to_v4.md) (4 Waves / 21 Tasks: Wave 7 ổn định nền tảng đi trước, Wave 8 MCP mở rộng, Wave 9 Code Signing & `MANUAL` toolkit, Wave 10 opt-in OTA + `ZAPP-ACT v2.0`), chờ Chủ dự án duyệt trước khi code Wave 7.

| Giai đoạn trước | Phiên bản | Tóm tắt (chi tiết ở `docs/project_memory_full.md`) |
| :--- | :---: | :--- |
| **BƯỚC 1** (S01, 2026-11-19) | v1.0 | `QS_Settings`, 1.559 vật liệu, `TKT Pro` 5.000 dòng, 41 BMP, Light Mode, Coupler, Cắt 1D |
| **BƯỚC 2** (S02, 2026-11-19) | v2.0 | Đặc tả `docs/spec.md`, `.NET 8` Engine (15/15 xUnit PASS), 8 VBA modules, `Setup.exe` |
| **BƯỚC 3** (S03, 2026-11-20) | v2.1 | Fix 4 lỗi COM/VBA/Installer, Module Hoàn thiện + Hạ tầng, Golden BHFLEX 21/21 Tasks PASS |
| **BƯỚC 4** (S04, 2026-11-20) | v2.2 | BT Lót riêng từng cấu kiện (`QS_Data!P:Q`) + Master-Detail `QS_RebarConfig` (18/18 PASS) |
| **BƯỚC 5** (S05, 2026-11-20) | v3.0 | Bảng thép 3 vùng 39 cột `QS_RebarConfig` + Block `SUBTOTAL(9)` + map 1-1 sang `TKT_*` |

---

## IV. 💡 BÀI HỌC KINH NGHIỆM NÓNG (TỐI ĐA 15 MỤC)

> Toàn văn RCA & quy chuẩn tại [`docs/LESSONS_LEARNED.md`](docs/LESSONS_LEARNED.md) · Bài học dùng chung hệ sinh thái tra qua `zapp-brain query "<từ khóa>" --budget 1500`.

1. **VBA Pure ASCII (`byte <= 127` & `SetFormCaptionU`)**: Mọi `.bas`/`.cls`/`.txt` trong `src/vba/` chỉ dùng ký tự ASCII `<= 127`; chuỗi tiếng Việt dùng `DecodeUtf8(Chr(...))`/Unicode escape và caption UserForm dùng `SetFormCaptionU`.
2. **Giới hạn độ dài dòng VBA (~1023 ký tự)**: Dòng code vượt ~1023 ký tự làm VBE hỏng ngầm khi `SaveAs` và báo `Document not saved.`; luôn tách `s = s & ...` thành nhiều dòng ngắn.
3. **Build `.xlam` khi đang cài trong `%APPDATA%`**: Phải đóng mọi workbook `*zOfit*` trước khi `Workbooks.Open`/`SaveAs`, build qua `_build_<guid>.xlam` rồi mới `Move-Item`.
4. **VBA JSON Parser & `Scripting.Dictionary` Case Sensitivity**: Luôn đặt `dict.CompareMode = vbTextCompare` và dùng `Sub ParseValueInto(ByRef outVal)` + `Set outVal = Nothing` để tránh lỗi `424 Object required`.
5. **Cấm gọi `MsgBoxU` trong `ErrHandler` khi `showMsg = False`**: Excel COM chạy ẩn sẽ treo vĩnh viễn nếu `ErrHandler` bật hộp thoại.
6. **Excel Ribbon XML (`customUI14.xml`)**: Bên trong `<menu>` bắt buộc dùng `<menuSeparator />` và escape `&lt;` / `&gt;` để tránh invalid OOXML làm ẩn cả tab Ribbon.
7. **Registry `OPEN` & PowerShell `WinExe`**: Registry `HKCU\...\Excel\Options` `OPEN*` dùng `"zOfit_QS_Pro.xlam"` + Trusted Location `%APPDATA%\Microsoft\AddIns\`; gọi `.exe` `WinExe` trong PowerShell phải dùng `Start-Process -Wait -PassThru` để lấy đúng `ExitCode`.
8. **Locale dấu phẩy thập phân (`DecimalSeparator = ,`)**: Mọi JSON qua Engine bắt buộc dùng `CultureInfo.InvariantCulture` (C#) và `Replace(..., ",", ".")` (VBA); công thức COM dùng chuẩn US-English.

---

## V. 🚀 LỘ TRÌNH & CỔNG CHẤT LƯỢNG TIẾP THEO

- **Trạng thái hiện tại**: Toàn bộ lộ trình **Wave 1–6 (36/36 tasks)** và **`ECO-01..02`** đã **HOÀN THÀNH 100%** (`v3.2.0`, `dotnet test` 22/22 PASS).
- **Lộ trình Tiếp theo (`v3.3.0` → `v4.0.0`, Đang chờ Chủ dự án duyệt trước khi triển khai Wave 7)**:
  - **Đặc tả & Kế hoạch chi tiết:** [`docs/SPEC_V3_3_TO_V4_ROADMAP.md`](docs/SPEC_V3_3_TO_V4_ROADMAP.md) · [`tasks/plan_v3_3_to_v4.md`](tasks/plan_v3_3_to_v4.md) · [`tasks/todo.md`](tasks/todo.md).
  - **Wave 7 (`v3.3.0`, Prerequisite Gate `W7-T01..06`):** Version SSOT (`VERSION` + `Directory.Build.props`), portable `build/*.ps1`, ban hành `CONSTRAINTS.md` + `build/verify_all.ps1`, gia cố `AutoCadMcpClient` + `>= 35` xUnit tests, đồng bộ `docs/spec.md` & `docs/HUONG_DAN_QS_REBARCONFIG.md`.
  - **Wave 8 (`v3.4.0`, `W8-T01..07`):** Mở rộng AutoCAD MCP cho Cột, Móng, Vách/Sàn & Đo hình học trực tiếp (`LWPOLYLINE`/`HATCH`/`DIMENSION`/`INSERT`).
  - **Wave 9 (`v3.5.0`, `W9-T01..04`):** Authenticode Code Signing, `release-manifest.json` + `.sha256`, test `install_addin.bat` & bộ công cụ ranh giới `MANUAL` `DxRxC`.
  - **Wave 10 (`v4.0.0`, Opt-In, `W10-T01..04`):** OTA 2 kênh fail-closed & `ZAPP-ACT v2.0` (`app_id=zofit`, mặc định `OfflineOnly`).
- **Cổng kiểm tra bắt buộc cuối mỗi phiên**: `dotnet test engine/zOfit.Engine.Tests/zOfit.Engine.Tests.csproj` → `python scripts/check_memory_health.py` → refresh Graphify (`scripts/update_knowledge_graph.sh --incremental`) → `scripts/sync_to_brain.sh` → `git commit & push`.

---

## VI. 📂 BẢNG TRA CỨU TÀI LIỆU

| Tài liệu | Vai trò | Đường dẫn |
| :--- | :--- | :--- |
| **Chỉ thị Bất biến** | Tầng 0 — Luật dự án & Brain protocol | [`AGENTS.md`](AGENTS.md) |
| **Chỉ thị Gemini / Antigravity** | Bản tiếng Việt tương ứng `AGENTS.md` | [`GEMINI.md`](GEMINI.md) |
| **Tóm tắt Legacy** | Bộ nhớ cũ giữ tương thích ngược | [`memory.md`](memory.md) |
| **Kho Bài học** | Tầng 2 — Toàn văn RCA (sync sang `zapp-brain`) | [`docs/LESSONS_LEARNED.md`](docs/LESSONS_LEARNED.md) |
| **Quyết định Kiến trúc** | ADR & Case tham chiếu (sync sang `zapp-brain`) | [`docs/ARCHITECTURE_DECISIONS.md`](docs/ARCHITECTURE_DECISIONS.md) |
| **Lịch sử Đầy đủ** | Tầng 2 — Toàn bộ các bước v1.0 → hiện tại | [`docs/project_memory_full.md`](docs/project_memory_full.md) |
| **Sổ tay Bàn giao** | Lệnh debug, test, build & release | [`docs/PROJECT_HANDOVER_AND_DEBUG_GUIDE.md`](docs/PROJECT_HANDOVER_AND_DEBUG_GUIDE.md) |
| **Đặc tả & Kế hoạch** | Spec v1–2, Roadmap v3.3–v4 & Task tracker | [`docs/spec.md`](docs/spec.md) · [`docs/SPEC_V3_3_TO_V4_ROADMAP.md`](docs/SPEC_V3_3_TO_V4_ROADMAP.md) · [`tasks/plan.md`](tasks/plan.md) · [`tasks/plan_v3_3_to_v4.md`](tasks/plan_v3_3_to_v4.md) · [`tasks/todo.md`](tasks/todo.md) |
| **Hướng dẫn Thép v3.0** | Tài liệu người dùng `QS_RebarConfig` | [`docs/HUONG_DAN_QS_REBARCONFIG.md`](docs/HUONG_DAN_QS_REBARCONFIG.md) |
