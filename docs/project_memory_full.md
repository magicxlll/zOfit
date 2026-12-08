# 📜 LỊCH SỬ PHÁT TRIỂN ĐẦY ĐỦ: zOfit QS Pro (`zofit`)

> **Tầng 2 (Kho Lịch Sử Không Giới Hạn)**: Lưu chi tiết đầy đủ toàn bộ các bước phát triển của **zOfit QS Pro** từ `v1.0` Baseline đến hiện tại (kể cả các bước đã xoay vòng ra khỏi cửa sổ trượt 5 BƯỚC của `PROJECT_MEMORY.md`). Tuyệt đối không tạo bản sao tệp này tại thư mục gốc dự án.

---

## Mốc BƯỚC 1–4 (`v1.0` → `v2.2.0`, 2026-11-19 .. 2026-11-20)

### BƯỚC 1 (`S01`, `2026-11-19`) — v1.0 Baseline (`Phase 1 & Phase 2`)
- Xây dựng `QS_Settings`, danh mục 1.559 quy cách vật liệu (`catalog_materials.csv`), bảng `TKT Pro` 5.000 dòng, 41 hình dạng thép BMP (`D01.bmp..D41.bmp`), Light Mode (0-Shape), Live Preview, tự động chuyển Coupler và bài toán cắt tối ưu 1D (`11.7m`/`12m`).
- Kết quả: `zOfit_QS_Pro.xlam` v1.0 PASS.

### BƯỚC 2 (`S02`, `2026-11-19`) — Wave 1 Architecture & Hybrid Foundation (`v2.0`)
- Phân tích 7 file Spec trong `Spec & form/` & file thực tế `BOM_BHFLEX_CONSTRUCTION_Sub building 49-50 & Civil_VIETPH_261119.xlsx`.
- Tạo `docs/spec.md`, `tasks/plan.md`, `tasks/todo.md`, `memory.md`.
- Triển khai `.NET 8` Engine (`zOfit.Engine`, `15/15` xUnit PASS), 8 VBA modules v2.1, `frmBoqLinker`, `zOfit.Installer`, và pipeline `build/build_xlam.ps1`.

### BƯỚC 3 (`S03`, `2026-11-19..20`) — Wave 1 & Wave 2 Full Release (`v2.1.0`, 21/21 Tasks)
- Debug triệt để 4 lỗi COM/VBA/Installer:
  1. Giới hạn độ dài dòng VBA >1023 ký tự gây `Document not saved.`.
  2. VBA JSON Parser `Set` + `CompareMode = vbTextCompare` & `ParseValueInto(ByRef outVal)`.
  3. `ErrHandler` modal hang khi chạy COM ẩn (`showMsg=False`).
  4. Nén single-file `.exe` (`219MB -> 102.16MB`) & Registry `OPEN` `"zOfit_QS_Pro.xlam"`.
- Hoàn thiện Wave 2: Module Hoàn thiện (`QS_DoorWin` + `QS_Rooms` → `Finishing_Detail`) và Module Hạ tầng (`QS_Infra` ← `QS_CAD_Parsed` → `Civil_Detail`).
- Kết quả: `dotnet test` + `test_xlam.ps1` + `test_v2_e2e.ps1` + `test_golden_bhflex.ps1` + UIAutomation trên Excel thật PASS 100%.

### BƯỚC 4 (`S04`, `2026-11-20`) — Wave 3: Lean Concrete Override & Master-Detail Rebar (`v2.2.0`)
- Thiết lập BT Lót riêng theo từng loại cấu kiện (`SPEC_Lean_Ftg/Beam/Slab/Tank_Thk & _Ext`) + ghi đè từng cấu kiện trên `QS_Data!P:Q`.
- Xây dựng kiến trúc Master-Detail `QS_Data` (19 cột `A:S`) ↔ `QS_RebarConfig` (16 cột `A:P`) hỗ trợ Dầm, Sàn, Vách, Cột (`SPEC_Col_StaggerOffset`), đai thông minh + chèn thanh `CUSTOM` + nút `frmBarShape` 41 hình thép trực quan ngay trên `QS_RebarConfig`.
- Sửa ưu tiên `FindEngineExecutable()` dùng bản cạnh `.xlam` trước `%LOCALAPPDATA%`.
- Kết quả: `dotnet test` 18/18 PASS, `test_xlam` + `test_v2_e2e` (16 sheets, 0 lỗi) + `test_golden_bhflex` + `Setup.exe` (`102.18 MB`) PASS 100%.

---

## Mốc BƯỚC 5–9 (`v3.0` → `v3.2.0` + Ecosystem, 2026-11-20 .. 2026-12-08)

### BƯỚC 5 (`S05`, `2026-11-20`) — Wave 4: Transparent Parametric BBS `QS_RebarConfig` v3.0
- Thiết kế lại toàn diện bảng thép `QS_RebarConfig` v3.0 theo tinh hoa `AAA_BOQ_CAL RC WORK_2026_V2.xlsx`:
  1. Bố cục 3 vùng 39 cột `A..AM`: Vùng A link sống từ `QS_Data`, Vùng B tham số tường minh (`BarDir`, `DistDir`, `HookL <50 => xD`, `Bv`, `HookR`, `@1/@2`, `SL.m`, `L.m`, `±Pb`, `±Lth`), Vùng C công thức Excel 2007–365 live ngay trên dòng (`Left..Mid..Right`, `QT'Y bar`, `Lbar`, `Lap`, `Sum Len`, `Density`, `Rebar kg`), chia Block cấu kiện + `SUBTOTAL(9)` từng Block & `AL2`.
  2. Ánh xạ 1-1 toàn bộ 41 dáng thép `D01..D41` sang `TKT_*`.
  3. Sửa bẫy VBA `Dim grpCol As New Collection` trong vòng lặp + mở rộng menu chèn nhanh.
- Kết quả: `dotnet test` 18/18 PASS, `test_v2_e2e` (`PC1_Blk=231.94kg`, `GBX1=7`, `C1=5 Stagger=600mm`, `Custom D17 Lbar=1800mm`) + `test_golden_bhflex` + `Setup.exe` (`102.19 MB`) PASS 100%.

### BƯỚC 6 (`S06`, `2026-11-20`) — Wave 5: Visual Structural Diagram Editor (`v3.1`)
- Xây dựng `RebarEditorForm` + `StructuralDiagramRenderer` + `RebarParamCalculator` trong `zOfit.Engine` + tài liệu `docs/HUONG_DAN_QS_REBARCONFIG.md`.
- Tích hợp menu Chuột phải `QS_Data` & `QS_RebarConfig` và nút Ribbon `Nhập Thép (Hình vẽ)`, ghi/cập nhật Block không giới hạn (`ReplaceOrAppendElementBlock`).
- Xử lý bẫy `STARTUPINFO.wShowWindow = SW_HIDE` bằng `ShowWindow(Handle, 5 /*SW_SHOW*/)` trên `RebarEditorForm.Load` + giữ `<OutputType>Exe</OutputType>`.
- Kết quả: `dotnet test` 19/19 PASS, UIAutomation `-WindowStyle Hidden` xác nhận Form `1240x770` + `test_xlam` + `test_v2_e2e` + `test_golden_bhflex` + `Setup.exe` (`137.02 MB`) PASS 100%.

### BƯỚC 7 (`S07–S08`, `2026-11-21`) — Wave 6: AutoCAD MCP Live Integration & Multi-Layer Beam (`v3.2.0`)
- Xây dựng `AutoCadMcpClient` (kết nối trực tiếp TCP `9877` offline 100%, không AI/Cloud), `Tcvn3Converter`, `CadBeamSectionParser`, lệnh CLI `parse_beam_section` & `scan_cad_beam`, nút Ribbon `btnScanCadBeam`, `modCadParser.ScanCadBeamSectionToSheet`, `modRebarConfig.AppendOrUpdateRebarBlock`.
- Nâng cấp `CadBeamSectionParser.cs`: chuẩn hóa `T1/B1` dáng `D07` (U móc 35D), gia cường gối `D06` (L neo 35D), đai ngoài `D39`, đai lồng C-tie `D24` (4 nhánh đứng + 2 nhánh ngang), thép giá/bên `D01`; giảm ngưỡng gom dòng từ `250` xuống `50`; bỏ fallback tự quét khi chưa chọn đối tượng CAD; nâng cấp `StructuralDiagramRenderer` 3 vùng (Gối Trái – Giữa Nhịp – Gối Phải) thể hiện 2 lớp thép và hệ đai đa nhánh.
- Khởi tạo Git repo (`https://github.com/magicxlll/zOfit.git`), cấu hình `.gitignore` loại trừ file `> 100 MB`, thiết lập `GEMINI.md`, `AGENTS.md`, `.agents/rules/git_sync_rules.md`.
- Kết quả: `dotnet test` 22/22 PASS, AutoCAD MCP Live scan 6 dầm (`1MBX1`..`1MBX9`) & dầm lớn `1300x1000`, `test_xlam` + `test_v2_e2e` (16 sheets, 0 lỗi), `build_release.ps1` (`137.04 MB`) PASS 100%.

### BƯỚC 8 (`S09`, `2026-12-08`) — Ecosystem Integration: Kết nối An toàn vào `zapp-brain` (`ECO-01`)
- Cài `graphifyy` + đồng bộ `$HOME/.zapp-brain` (vá tương thích Windows `msvcrt`/UTF-8 cho CLI `zapp-brain`), đăng ký `05-Apps-Knowledge/zofit/`.
- Khởi tạo `docs/LESSONS_LEARNED.md` (8 bài học) & `docs/ARCHITECTURE_DECISIONS.md` (5 ADR + Case MCP v3.2.0), cập nhật `AGENTS.md`, `GEMINI.md`, `.agents/rules/git_sync_rules.md`, tạo `scripts/sync_to_brain.sh` (LF, `100755`) & `.gitattributes`, harvest thành công sang `zapp-brain` (`02d8ee5`).

### BƯỚC 9 (`S10`, `2026-12-08`) — Ecosystem Integration: Bộ nhớ 3 Tầng & Graphify (`ECO-02`)
- Thiết lập đầy đủ Bộ nhớ 3 Tầng chuẩn zApp (`PROJECT_MEMORY.md`, `docs/project_memory_full.md`, `docs/PROJECT_HANDOVER_AND_DEBUG_GUIDE.md`, `scripts/check_memory_health.py`), giữ `memory.md` đồng bộ tương thích ngược.
- Thiết lập Graphify (`.graphifyignore`, `scripts/update_knowledge_graph.sh`, bỏ qua `graphify-out/` trong `.gitignore`), dựng đồ thị AST mã nguồn + docs và cập nhật chỉ thị `AGENTS.md`, `GEMINI.md`, `.agents/rules/git_sync_rules.md`, `tasks/todo.md`.

### BƯỚC 10 (`S11`, `2026-12-08`) — Roadmap Spec & Implementation Plan (`v3.3.0` → `v4.0.0`)
- Kiểm toán toàn bộ codebase phát hiện 5 điểm nghẽn nền tảng cần khóa trước khi mở rộng: đường dẫn cứng trong 7 script `build/*.ps1`, lệch phiên bản `2.1`/`2.1.0` tại 5 vị trí, thiếu `CONSTRAINTS.md` & `verify_all.ps1`, `AutoCadMcpClient.ParseEntityItems` nuốt exception im lặng, và lệch trạng thái trong `docs/spec.md` / `docs/HUONG_DAN_QS_REBARCONFIG.md`.
- Tạo `docs/SPEC_V3_3_TO_V4_ROADMAP.md` và `tasks/plan_v3_3_to_v4.md` (4 Waves / 21 Tasks: Wave 7 ổn định nền tảng `v3.3.0` làm cổng bắt buộc, Wave 8 mở rộng AutoCAD MCP `v3.4.0`, Wave 9 Code Signing & `MANUAL` toolkit `v3.5.0`, Wave 10 opt-in OTA + `ZAPP-ACT v2.0` `v4.0.0`), cập nhật `tasks/todo.md`, `PROJECT_MEMORY.md`, `memory.md`.

### BƯỚC 11 (`S12`, `2026-12-08`) — Wave 7: Foundation Stabilization (`v3.3.0` / `CP-7`)
- Thiết lập Version SSOT (`VERSION`, `Directory.Build.props`, `Program.GetAppVersion()`, `InstallService.AppVersion`, `modVersion` trong `.xlam`).
- Xóa toàn bộ đường dẫn cứng khỏi 7 script `build/*.ps1` và `install_addin.bat` (`$PSScriptRoot`, `%~dp0`, `--dry-run`, `--silent`).
- Ban hành `CONSTRAINTS.md` + `build/verify_all.ps1`, bổ sung kiểm tra `VERSION` trong `scripts/check_memory_health.py`, nâng cấp `build/build_release.ps1` chạy `verify_all.ps1` + `test_golden_bhflex.ps1`.
- Gia cố `AutoCadMcpClient` (ném `InvalidDataException` khi JSON malformed thay vì `catch {}`), bổ sung `AutoCadMcpClientTests.cs` & `RebarParamCalculatorTests.cs`, đồng bộ `docs/spec.md` & `docs/HUONG_DAN_QS_REBARCONFIG.md`.

### BƯỚC 12 (`S13`, `2026-12-08`) — Wave 8: AutoCAD MCP Expansion (`v3.4.0` / `CP-8`)
- Mở rộng `AutoCadMcpClient` hỗ trợ đủ 5 RPC TCP `9877` (`get_drawing_info`, `get_selection`, `query_entities`, `inspect_entities`, `measure_and_takeoff`) và tách `CadTableGridExtractor` dùng chung.
- Triển khai `CadColumnScheduleParser`, `CadFootingScheduleParser`, `CadWallSlabParser`, `CadGeometryTakeoffService` kèm 8 lệnh CLI (`parse_*` / `scan_cad_*`) và menu Ribbon hợp nhất `Quét CAD (MCP)` 5 chế độ (Pure-ASCII VBA).

### BƯỚC 13 (`S14`, `2026-12-08`) — Wave 9: Trusted Packaging, Code Signing & Manual Toolkit (`v3.5.0` / `CP-9`)
- Tạo `build/sign_artifacts.ps1` ký Authenticode SHA-256 + RFC3161 (`-RequireSigning` fail-closed), cập nhật `build/build_release.ps1` sinh `release-manifest.json` & `.sha256`, tạo `build/test_install_bat.ps1` kiểm chứng `install_addin.bat --dry-run --silent`.
- Ban hành `docs/HUONG_DAN_MANUAL_DXRXC.md`, bổ sung `InsertManualDxRxCTemplate` trong `modQsGenerator.bas` + sub-menu Ribbon `Mẫu MANUAL (DxRxC)` và kiểm thử `SyncEngineTests` cho cả 4 nhóm `MANUAL` (`SOIL_EXC`, `CONC_MISC`, `CONC_SUB`, `CONC_SUP`).

### BƯỚC 14 (`S15`, `2026-12-08`) — Wave 10: Dual-Profile OTA & `ZAPP-ACT v2.0` Opt-In (`v4.0.0` / `CP-10`)
- Tạo `ZofitDistributionConfig` (mặc định `OfflineOnly` 0 mạng, bật `CommercialOptIn` qua `#if ZOFIT_COMMERCIAL_OPTIN`), `UpdateCheckService` fail-closed (HTTPS allowlist, SHA-256 64-hex, Anti-Loop SemVer), `build/publish_ota_manifest.ps1` tách 2 kênh `version-debug.json` / `version.json`, và nút Ribbon `btnCheckUpdate` + `modEngineBridge.CheckForUpdates`.
- Triển khai `ZappActivationClient` tuân thủ `ZAPP-ACT v2.0` (`app_id = "zofit"`, `https://zapi.zit.io.vn`): Windows CNG `ECDSA P-256` (cấm fallback software key), `crypt32.dll` DPAPI `ProtectBytes`/`UnprotectBytes`, chuẩn hóa `DerToP1363` đúng 64 byte (`r_32 || s_32`), kiểm tra offline lease `<= 36h` & Offline Signed Voucher + `ActivationForm`.
- Kiểm chứng song song 2 profile (`OfflineOnly` + `CommercialOptIn`) đạt `63/63` xUnit PASS, full Excel COM/Golden BHFLEX/UIAutomation PASS.

### BƯỚC 15 (`S16`, `2026-12-08`) — Independent CAD Host (`2021–2027+`) & Unified MCP (`v4.1.0` / `v5.0 M1–M2`)
- Hoàn thiện nghiên cứu Clean-Room AutoCAD 2027 MCP tại `docs/RESEARCH_ZOFIT_INDEPENDENT_MCP_V5.md` (`ADR-09`..`ADR-12`).
- Xây dựng `zOfit.Cad.Core` (`net48;net8.0;net10.0`), `zOfit.CadHost.Acad` (`.bundle` Multi-Target `AutoCAD.NET 24.0/25.0.1/26.0.0`, TCP `9879`, lệnh `ZOFITMCP_*`, DWG NOD `ZOFIT_NOD_ROOT`), `zOfit.McpServer` (`11` MCP tools + Reflection `zofit_get_api_docs`), và `StructuralCheckKernel` (`D01..D41`, TCVN 5574:2018).
- Nâng cấp `zOfit.Engine` (`--serve 9878`, `AutoCadMcpClient` tự dò `9879 -> 9877`, `CustomXmlTraceStore`, `visual_audit_cad`, `tcvn_check`), tạo `build/build_cad_bundle.ps1` & `build/install_cad_bundle.ps1`, kiểm thử đạt `71/71` xUnit PASS.


### BƯỚC 16 (`S17`, `2026-12-09`) — `zOfit` Independent CAD + Excel MCP Platform (`v5.0.0` GA / `M3–M6`)
- **Milestone M3 (Drafting Primitives, ShopCut 1D, Beam & Slab Detailing):** Triển khai `DraftingPrimitivesHelper`, `ShopCut1DEngine` (FFD `11.7m/12m`, tự cắt Coupler `D >= 20`, nối so le `40D`), `BeamDetailingEngine` (vẽ lại tại chỗ NOD `BEAM_<mark>`, 3 mặt cắt, lỗ mở MEP, đai treo + 10 Golden Scenarios `SC01..SC10`), `SlabPlanRecognizer` (`SmallMep`/`MediumTrim`/`LargeFramed`) & `SlabDetailingEngine` (`26` Golden Scenarios `SL-01..SL-26`, `SLAB_<mark>`).
- **Milestone M4 (Column, Foundation & Pile, Wall & Tank):** Triển khai `ColumnDetailingEngine` (`rect`/`circle`, cổ chai `<= 1:6`, đai `135°` + C-tie `D24`, `COL-01..08`, `COL_<mark>`), `FoundationPileDetailingEngine` (`51` Golden Scenarios `MD-01..10`, `DC-01..12`, `MB-01..12`, `CP-01..18`, `FTG_<mark>`), và `WallTankDetailingEngine` (lưới 2 mặt + `PVC WATERSTOP` chân vách bể, `WALL_<mark>`).
- **Milestone M5 (Stair, General Notes 35 `SK_*`, Finishing/Infra Feed & Plot PDF):** Triển khai `StairDetailingEngine` (`detail_stair`/`detail_stair_batch`, góc lõm chéo, `STAIR_<mark>`), `GeneralNotesEngine` (5 presets, 3 ngôn ngữ, 35 `SK_*`, `AuditStandards` `autoFix` chuẩn 2026), `FinishingInfraCadFeed`, `PlotToPdf`, và đấu nối trọn bộ 74 actions vào `ActionRegistry`.
- **Milestone M6 (Unified Installer & Single MCP Surface):** Hợp nhất `McpProtocolRouter` về `ZOfit.Engine.Mcp` (`zofit-engine --mcp` + `zofit-mcp.exe`, mở rộng `8` kind `zofit_qs_audit`), đóng gói `dist/bundle/zOfit.CadHost.bundle.zip`, nhúng trọn vào `zOfit_QS_Pro_Setup.exe` v5.0.0 để cài 1-click cả `.xlam`, Engine, `zofit-mcp.cmd` và `.bundle` AutoCAD `2021–2027+`; kiểm chứng đạt `81/81` xUnit (`OfflineOnly` + `CommercialOptIn`) + full `build_release.ps1` + Golden BHFLEX + UIAutomation PASS (`ADR-13`).