# 🧠 BỘ NHỚ NÓNG DỰ ÁN (WORKING MEMORY): zOfit QS Pro

> **Dự án**: `zofit` (`dotnet8-excel-vba`) | **Nhánh chính**: `main` | **Phiên bản**: `v4.1.0` (`2026-12-08`)  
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

### 🎯 BƯỚC 11: Wave 7 Foundation Stabilization `v3.3.0` (`CP-7` Passed, 2026-12-08)
- Thiết lập `VERSION` (`3.3.0`) + `Directory.Build.props` đồng bộ vào `Engine`, `Installer`, `modVersion` VBA; xóa 100% đường dẫn cứng khỏi `build/*.ps1` và `install_addin.bat`.
- Ban hành [`CONSTRAINTS.md`](CONSTRAINTS.md) + `build/verify_all.ps1`; gia cố `AutoCadMcpClient` (bỏ `catch {}` im lặng) + mở rộng xUnit lên 39 tests PASS; đồng bộ `docs/spec.md` & `docs/HUONG_DAN_QS_REBARCONFIG.md`.

### 🎯 BƯỚC 12: Wave 8 AutoCAD MCP Expansion `v3.4.0` (`CP-8` Passed, 2026-12-08)
- Mở rộng `AutoCadMcpClient` đủ 5 RPC TCP `9877`, tách `CadTableGridExtractor` dùng chung + triển khai 4 module mới: `CadColumnScheduleParser`, `CadFootingScheduleParser`, `CadWallSlabParser`, `CadGeometryTakeoffService` (52/52 xUnit PASS).
- Nâng cấp `customUI14.xml` + `modRibbon.bas` + `modCadParser.bas` thành menu `Quét CAD (MCP)` 5 chế độ (Pure-ASCII VBA) và cập nhật `docs/HUONG_DAN_QS_REBARCONFIG.md`.

### 🎯 BƯỚC 13: Wave 9 Trusted Packaging & MANUAL DxRxC Toolkit `v3.5.0` (`CP-9` Passed, 2026-12-08)
- Tạo `build/sign_artifacts.ps1` (Authenticode SHA-256 + RFC3161, `-RequireSigning` fail-closed), tích hợp `release-manifest.json` + `.sha256` vào `build/build_release.ps1` và kiểm thử `install_addin.bat` (`build/test_install_bat.ps1`).
- Ban hành [`docs/HUONG_DAN_MANUAL_DXRXC.md`](docs/HUONG_DAN_MANUAL_DXRXC.md), thêm sub-menu Ribbon `Mẫu MANUAL (DxRxC)` + `InsertManualDxRxCTemplate` trong `modQsGenerator.bas` (Pure-ASCII) và mở rộng `SyncEngineTests` (53/53 xUnit PASS).

### 🎯 BƯỚC 14: Wave 10 Dual-Profile OTA & ZAPP-ACT v2.0 Opt-In `v4.0.0` (`CP-10` Passed, 2026-12-08)
- Tạo `ZofitDistributionConfig` (`OfflineOnly` mặc định 0 mạng vs. `CommercialOptIn`), `UpdateCheckService` fail-closed (HTTPS allowlist, SHA-256 64-hex, Anti-Loop), `build/publish_ota_manifest.ps1` tách 2 kênh và nút Ribbon `btnCheckUpdate`.
- Triển khai `ZappActivationClient` (`ZAPP-ACT v2.0`: Windows CNG ECDSA P-256, DPAPI `crypt32.dll`, `DerToP1363` 64-byte, offline lease `<= 36h`, voucher) + `ActivationForm`, kiểm chứng song song 2 profile đạt `63/63` xUnit PASS.

### 🎯 BƯỚC 15: `zOfit` Independent CAD Host (2021–2027+) & Unified MCP `v4.1.0` (`v5.0 M1–M2`, 2026-12-08)
- Hoàn thành nghiên cứu Clean-Room ([`RESEARCH_ZOFIT_INDEPENDENT_MCP_V5.md`](docs/RESEARCH_ZOFIT_INDEPENDENT_MCP_V5.md)) + cài `craft-anything` & `rea`; xây dựng `zOfit.Cad.Core` (`net48;net8.0;net10.0`), `zOfit.CadHost.Acad` (`.bundle` AutoCAD 2021–2027+ cổng `9879`), `zOfit.McpServer` (`11` MCP tools, Reflection `get_api_docs`).
- Nâng cấp `zOfit.Engine` (`--serve 9878`, smart port `9879 -> 9877`, `CustomXmlTraceStore`, `visual_audit_cad`, `tcvn_check`), `StructuralCheckKernel` (`D01..D41`, TCVN 5574:2018), đóng gói `dist/bundle/zOfit.CadHost.bundle` & `71/71` tests PASS.

| Giai đoạn trước | Phiên bản | Tóm tắt (chi tiết ở `docs/project_memory_full.md`) |
| :--- | :---: | :--- |
| **BƯỚC 1** (S01, 2026-11-19) | v1.0 | `QS_Settings`, 1.559 vật liệu, `TKT Pro` 5.000 dòng, 41 BMP, Light Mode, Coupler, Cắt 1D |
| **BƯỚC 2** (S02, 2026-11-19) | v2.0 | Đặc tả `docs/spec.md`, `.NET 8` Engine (15/15 xUnit PASS), 8 VBA modules, `Setup.exe` |
| **BƯỚC 3** (S03, 2026-11-20) | v2.1 | Fix 4 lỗi COM/VBA/Installer, Module Hoàn thiện + Hạ tầng, Golden BHFLEX 21/21 Tasks PASS |
| **BƯỚC 4** (S04, 2026-11-20) | v2.2 | BT Lót riêng từng cấu kiện (`QS_Data!P:Q`) + Master-Detail `QS_RebarConfig` (18/18 PASS) |
| **BƯỚC 5** (S05, 2026-11-20) | v3.0 | Bảng thép 3 vùng 39 cột `QS_RebarConfig` + Block `SUBTOTAL(9)` + map 1-1 sang `TKT_*` |
| **BƯỚC 6** (S06, 2026-11-20) | v3.1 | `RebarEditorForm` GDI+ đồ họa 6 nhóm cấu kiện, `ShowWindow(SW_SHOW)` (19/19 PASS) |
| **BƯỚC 7** (S07–S08, 2026-11-21) | v3.2 | AutoCAD MCP Live Dầm (TCP 9877, TCVN3, 3-zone diagram, `dotnet test` 22/22 PASS) |
| **BƯỚC 8** (S09, 2026-12-08) | v3.2 | Gắn nối an toàn vào `$HOME/.zapp-brain`, khởi tạo `LESSONS_LEARNED.md` & `sync_to_brain.sh` |
| **BƯỚC 9** (S10, 2026-12-08) | v3.2 | Chuẩn hóa Bộ nhớ 3 Tầng (`PROJECT_MEMORY.md`, `check_memory_health.py`) & Graphify AST |
| **BƯỚC 10** (S11, 2026-12-08) | v3.2 | Kiểm toán nền tảng & ban hành `SPEC_V3_3_TO_V4_ROADMAP.md` + `plan_v3_3_to_v4.md` |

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
9. **`Tcvn3Converter` guard `LooksLikeTcvn3`**: Luôn kiểm tra `LooksLikeTcvn3` trước khi dịch bảng mã byte TCVN3 để tránh hỏng chữ hoa Unicode Latin-1 (`É`/`Ê`/`Ý`), đồng thời giữ nguyên `'Ø'` trước chữ số.
10. **Parser bảng CAD & `MANUAL` `SectionKey`**: Regex thép CAD phải yêu cầu tiền tố đường kính tường minh, chỉ chạy `DetectColumnAnchors` khi `grp.Count >= 2`, và dùng đúng `SectionKey` của `RcDetailGenerator` (`SOIL_EXC`, `CONC_SUB`, `CONC_SUP`, `CONC_MISC`).

---

## V. 🚀 LỘ TRÌNH & CỔNG CHẤT LƯỢNG TIẾP THEO

- **Trạng thái hiện tại**: **Nền tảng Độc lập `v4.1.0` (`v5.0 M1–M2`) ĐÃ HOÀN THÀNH** (`zOfit.CadHost.bundle` AutoCAD `2021–2027+` cổng `9879`, `zOfit.McpServer` 11 MCP tools, `StructuralCheckKernel`, `CustomXmlTraceStore`, `71/71` tests PASS). Sẵn sàng mở tiếp **M3–M6** (vẽ chi tiết Beam/Slab/Foundation/Stair/Notes & đóng gói hợp nhất).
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
