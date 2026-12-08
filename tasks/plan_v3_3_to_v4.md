# Implementation Plan: zOfit QS Pro — Foundation Stabilization & Expansion (`v3.3.0` → `v4.0.0`)

> **Tài liệu đặc tả gốc:** [SPEC_V3_3_TO_V4_ROADMAP.md](../docs/SPEC_V3_3_TO_V4_ROADMAP.md)  
> **Bảng theo dõi Task:** [todo.md](todo.md)  
> **Bộ nhớ nóng:** [PROJECT_MEMORY.md](../PROJECT_MEMORY.md)

---

## 1. Overview & Stability-First Gate Rule

Kế hoạch này biến đặc tả [SPEC_V3_3_TO_V4_ROADMAP.md](../docs/SPEC_V3_3_TO_V4_ROADMAP.md) thành **4 Wave / 21 Task dọc (vertical slices)** cỡ `S`/`M` (mỗi task chạm `<= 5` tệp):
1. **Wave 7 (`v3.3.0`, 6 tasks) — Foundation Stabilization *(BẮT BUỘC ĐI TRƯỚC)*:** Xử lý dứt điểm đường dẫn cứng trong `build/*.ps1`, đồng bộ Version SSOT (`VERSION` + `Directory.Build.props`), thiết lập `CONSTRAINTS.md` & `build/verify_all.ps1`, gia cố `AutoCadMcpClient` + mở rộng unit tests `>= 35` cases, và đồng bộ tài liệu `docs/spec.md` / `docs/HUONG_DAN_QS_REBARCONFIG.md`.
   - **Cổng cứng `CP-7`:** Phải PASS 100% trước khi bắt đầu viết code Wave 8.
2. **Wave 8 (`v3.4.0`, 7 tasks) — AutoCAD MCP Expansion:** Mở rộng client MCP đủ 5 RPC TCP `9877`, tách `CadTableGridExtractor` dùng chung và triển khai parser cho Cột, Móng, Vách/Sàn, và Đo hình học trực tiếp (`LWPOLYLINE`/`HATCH`/`DIMENSION`/`INSERT`) + Menu Ribbon hợp nhất.
3. **Wave 9 (`v3.5.0`, 4 tasks) — Trusted Packaging & Manual-Boundary Toolkit:** Bổ sung `build/sign_artifacts.ps1` (Authenticode SHA-256 + RFC3161), `release-manifest.json` + `.sha256`, kiểm thử `install_addin.bat` offline fallback, và bộ mẫu/hướng dẫn `MANUAL` `DxRxC`.
4. **Wave 10 (`v4.0.0`, 4 tasks, Opt-In) — zApp Ecosystem Distribution:** Bổ sung OTA 2 kênh fail-closed (`https://zapi.zit.io.vn`) và kích hoạt phần cứng Windows CNG/DPAPI `ZAPP-ACT v2.0` (`app_id = "zofit"`), mặc định **TẮT** ở bản offline nội bộ.

---

## 2. New Architecture Decisions (Đề xuất ghi nhận vào `ARCHITECTURE_DECISIONS.md` khi duyệt)

- **ADR-06: Single Source of Truth Versioning (`VERSION` + `Directory.Build.props`)**  
  Tập trung chuỗi semver duy nhất tại file `VERSION`; `Directory.Build.props` tự nạp vào mọi project `.NET 8`, còn `build/*.ps1` và `scripts/check_memory_health.py` đọc trực tiếp từ `VERSION` — loại bỏ hoàn toàn lệch phiên bản giữa `Engine`, `Installer`, `Ribbon` và `Memory`.
- **ADR-07: Shared Coordinate-Grid Extractor & `ICadScheduleParser` cho AutoCAD MCP**  
  Tách logic gom hàng/cột theo tọa độ + chuyển mã `Tcvn3Converter` ra khỏi `CadBeamSectionParser` thành `CadTableGridExtractor` dùng chung, giúp mở rộng Cột / Móng / Vách / Sàn độc lập theo từng slice dọc mà không nhân bản code.
- **ADR-08: Dual-Profile Packaging (`OfflineOnly` mặc định vs. `CommercialOptIn`)**  
  Mọi tính năng lõi của `zOfit` vận hành 100% không cần Internet (`Security=s1`); chỉ build thương mại có bật cờ mới kích hoạt `UpdateCheckService` và `ZappActivationClient` (`ZAPP-ACT v2.0`), kèm offline voucher/lease cho công trường cách ly mạng.

---

## 3. Dependency Graph

```mermaid
flowchart TD
    subgraph W7["Wave 7 (v3.3.0): Foundation Stabilization — PREREQUISITE"]
        W7T01["W7-T01: VERSION + Directory.Build.props SSOT"]
        W7T02["W7-T02: Portable build/*.ps1 ($PSScriptRoot)"]
        W7T03["W7-T03: CONSTRAINTS.md + verify_all.ps1 + SSOT Check"]
        W7T04["W7-T04: AutoCadMcpClient Hardening + xUnit >=35"]
        W7T05["W7-T05: Sync spec.md & HUONG_DAN_QS_REBARCONFIG.md"]
        W7T06["W7-T06: Upgrade build_release.ps1 & CP-7 Gate"]
    end

    subgraph W8["Wave 8 (v3.4.0): AutoCAD MCP Expansion"]
        W8T01["W8-T01: 5-RPC Client + CadTableGridExtractor"]
        W8T02["W8-T02: CadColumnScheduleParser + CLI"]
        W8T03["W8-T03: CadFootingScheduleParser + CLI"]
        W8T04["W8-T04: CadWallSlabParser + CLI"]
        W8T05["W8-T05: CadGeometryTakeoffService + CLI"]
        W8T06["W8-T06: Unified Ribbon Menu + Pure-ASCII VBA"]
        W8T07["W8-T07: Wave 8 E2E Verification & CP-8"]
    end

    subgraph W9["Wave 9 (v3.5.0): Trusted Packaging & Manual Toolkit"]
        W9T01["W9-T01: build/sign_artifacts.ps1 (Authenticode)"]
        W9T02["W9-T02: release-manifest.json + install_addin.bat Test"]
        W9T03["W9-T03: MANUAL DxRxC Templates & Guide"]
        W9T04["W9-T04: Wave 9 Release Verification & CP-9"]
    end

    subgraph W10["Wave 10 (v4.0.0, Opt-In): OTA & ZAPP-ACT v2.0"]
        W10T01["W10-T01: Opt-In Config + UpdateCheckService"]
        W10T02["W10-T02: Ribbon OTA Check + publish_ota_manifest.ps1"]
        W10T03["W10-T03: ZappActivationClient (CNG/DPAPI + P1363)"]
        W10T04["W10-T04: Dual-Profile Verification & CP-10"]
    end

    W7T01 --> W7T02 --> W7T03 --> W7T06
    W7T01 --> W7T04 --> W7T06
    W7T05 --> W7T06
    W7T06 --> W8T01
    W7T06 --> W9T01
    W7T06 --> W9T03

    W8T01 --> W8T02 --> W8T06
    W8T01 --> W8T03 --> W8T06
    W8T01 --> W8T04 --> W8T06
    W8T01 --> W8T05 --> W8T06
    W8T06 --> W8T07

    W9T01 --> W9T02 --> W9T04
    W9T03 --> W9T04

    W9T04 --> W10T01 --> W10T02 --> W10T04
    W9T04 --> W10T03 --> W10T04
```

---

## 4. Vertically Sliced Task Breakdown

### WAVE 7 (`v3.3.0`) — Foundation Stabilization & Quality Hardening *(Prerequisite Gate)*

#### Task `W7-T01`: Thiết lập Version SSOT (`VERSION` + `Directory.Build.props`)
- **Description:** Tạo tệp `VERSION` (`3.3.0`) và `Directory.Build.props` để đồng bộ `<Version>`, `<AssemblyVersion>`, `<FileVersion>`, `<InformationalVersion>`; cập nhật `Program.cs`, `InstallService.cs`, `MainForm.cs` đọc version động từ Assembly và đồng bộ chuỗi hiển thị trong `modRibbon.bas`.
- **Acceptance criteria:**
  - [ ] Không còn chuỗi hardcode `"2.1.0"` hay `"v2.1"` trong `Program.cs`, `InstallService.cs`, `MainForm.cs`, `modRibbon.bas`.
  - [ ] `zofit-engine.exe --cmd ping` trả `version` khớp đúng nội dung `VERSION`.
  - [ ] `src/vba/modRibbon.bas` vẫn thuần ASCII `<= 127`.
- **Verification:** `dotnet test engine/zOfit.Engine.Tests/zOfit.Engine.Tests.csproj` và chạy CLI `dotnet run --project engine/zOfit.Engine -- --cmd ping`.
- **Dependencies:** None
- **Files likely touched:** `VERSION`, `Directory.Build.props`, `engine/zOfit.Engine/Program.cs`, `installer/zOfit.Installer/InstallService.cs`, `installer/zOfit.Installer/MainForm.cs`, `src/vba/modRibbon.bas` *(lưu ý tách phần VBA nếu vượt 5 file khi triển khai)*.
- **Estimated scope:** Medium (`4–5` files)

#### Task `W7-T02`: Loại bỏ đường dẫn cứng trong `build/*.ps1`
- **Description:** Thay toàn bộ giá trị hardcode `$Root`, `$OutXlam`, `$SrcDir`, `$OutDir` trong 7 script PowerShell ở `build/` bằng `Split-Path -Parent $PSScriptRoot` (kèm đọc `VERSION` động trong `build_release.ps1`).
- **Acceptance criteria:**
  - [ ] `Select-String -Path build\*.ps1 -Pattern "D:\\03_APP"` trả về `0` kết quả.
  - [ ] `build/build_xlam.ps1` và `build/build_release.ps1` chạy được từ bất kỳ thư mục clone nào.
- **Verification:** `Select-String -Path build\*.ps1 -Pattern "D:\\03_APP"` (trống) và chạy `powershell -ExecutionPolicy Bypass -File build/build_xlam.ps1`.
- **Dependencies:** `W7-T01`
- **Files likely touched:** `build/build_release.ps1`, `build/build_xlam.ps1`, `build/test_xlam.ps1`, `build/test_v2_e2e.ps1`, `build/test_golden_bhflex.ps1` *(cùng `generate_shape_bmps.ps1` & `prepare_shape_bmps.ps1` trong bước helper)*.
- **Estimated scope:** Medium (`5` files chính)

#### Task `W7-T03`: Tạo `CONSTRAINTS.md`, `build/verify_all.ps1` & Kiểm tra `VERSION` SSOT
- **Description:** Ban hành `CONSTRAINTS.md` theo chuẩn 2 mức zApp, tạo `build/verify_all.ps1` (gồm `dotnet test`, `check_memory_health.py`, kiểm tra Pure-ASCII `src/vba/`, XML `customUI14.xml`, Zero-PII, và tùy chọn `-WithExcelCom`), đồng thời nâng cấp `scripts/check_memory_health.py` đối chiếu `VERSION` với header `PROJECT_MEMORY.md`.
- **Acceptance criteria:**
  - [ ] `CONSTRAINTS.md` định nghĩa rõ Mức 1 (Pre-commit) và Mức 2 (Release Gate).
  - [ ] `powershell -ExecutionPolicy Bypass -File build/verify_all.ps1` PASS 100% (0 errors, 0 warnings).
  - [ ] `python scripts/check_memory_health.py` xác nhận SSOT khớp `VERSION`.
- **Verification:** `powershell -ExecutionPolicy Bypass -File build/verify_all.ps1` và `python scripts/check_memory_health.py`.
- **Dependencies:** `W7-T02`
- **Files likely touched:** `CONSTRAINTS.md`, `build/verify_all.ps1`, `scripts/check_memory_health.py`, `PROJECT_MEMORY.md`.
- **Estimated scope:** Medium (`4` files)

#### Task `W7-T04`: Gia cố `AutoCadMcpClient` & Mở rộng xUnit Tests (`>= 35` tests)
- **Description:** Loại bỏ `catch {}` nuốt lỗi im lặng trong `AutoCadMcpClient.ParseEntityItems` (trả lỗi cấu trúc rõ ràng khi JSON RPC sai định dạng), bổ sung unit tests xUnit cho `AutoCadMcpClient` (mock TCP loopback listener), `RebarParamCalculator`, và `Tcvn3Converter`.
- **Acceptance criteria:**
  - [ ] JSON malformed từ MCP ném exception có thông điệp chẩn đoán rõ ràng thay vì trả list rỗng im lặng.
  - [ ] Tổng số xUnit tests PASS `>= 35` với `0` test skip.
- **Verification:** `dotnet test engine/zOfit.Engine.Tests/zOfit.Engine.Tests.csproj --verbosity normal`
- **Dependencies:** `W7-T01`
- **Files likely touched:** `engine/zOfit.Engine/Parsers/AutoCadMcpClient.cs`, `engine/zOfit.Engine.Tests/AutoCadMcpClientTests.cs`, `engine/zOfit.Engine.Tests/RebarParamCalculatorTests.cs`, `engine/zOfit.Engine.Tests/CadBeamSectionParserTests.cs`.
- **Estimated scope:** Medium (`4` files)

#### Task `W7-T05`: Đồng bộ Tài liệu Hiện hành (`docs/spec.md` & `docs/HUONG_DAN_QS_REBARCONFIG.md`)
- **Description:** Cập nhật trạng thái hoàn thành & đánh dấu `[x]` toàn bộ tiêu chí §9 đã nghiệm thu trong `docs/spec.md`, và bổ sung chương hướng dẫn tính năng `Quét Dầm CAD (MCP)` v3.2 + xử lý lỗi kết nối cổng 9877 vào `docs/HUONG_DAN_QS_REBARCONFIG.md`.
- **Acceptance criteria:**
  - [ ] `docs/spec.md` phản ánh đúng trạng thái Wave 1–2 đã hoàn thành (`[x]`).
  - [ ] `docs/HUONG_DAN_QS_REBARCONFIG.md` có đầy đủ hướng dẫn từng bước quét dầm CAD MCP và xử lý lỗi khi chưa chọn đối tượng.
- **Verification:** Kiểm tra `git diff docs/` và `python scripts/check_memory_health.py`.
- **Dependencies:** None
- **Files likely touched:** `docs/spec.md`, `docs/HUONG_DAN_QS_REBARCONFIG.md`.
- **Estimated scope:** Small (`2` files)

#### Task `W7-T06`: Nâng cấp `build_release.ps1` & Checkpoint `CP-7` (Release `v3.3.0`)
- **Description:** Tích hợp `verify_all.ps1 -WithExcelCom` (gồm `test_golden_bhflex.ps1` & `check_memory_health.py`) vào `build/build_release.ps1`, chạy full release build `v3.3.0` và cập nhật bộ nhớ dự án.
- **Acceptance criteria:**
  - [ ] `build_release.ps1` chạy đủ toàn bộ suite kiểm định và sinh `dist/setup/zOfit_QS_Pro_Setup.exe` thành công.
  - [ ] `dotnet test` (`>= 35` tests), `check_memory_health.py`, `test_xlam.ps1`, `test_v2_e2e.ps1`, `test_golden_bhflex.ps1` PASS 100%.
- **Verification:** `powershell -ExecutionPolicy Bypass -File build/build_release.ps1`
- **Dependencies:** `W7-T03`, `W7-T04`, `W7-T05`
- **Files likely touched:** `build/build_release.ps1`, `PROJECT_MEMORY.md`, `memory.md`, `tasks/todo.md`.
- **Estimated scope:** Small (`4` files)

### 🚦 Checkpoint `CP-7` — Foundation Stabilization (`v3.3.0`)
- [ ] `0` đường dẫn hardcode trong `build/*.ps1` và `0` lệch phiên bản giữa `VERSION`, Engine, Installer, Ribbon, Memory.
- [ ] `CONSTRAINTS.md` & `build/verify_all.ps1 -WithExcelCom` PASS 100%, `dotnet test >= 35` tests PASS.
- [ ] Được phép chuyển sang **Wave 8**.

---

### WAVE 8 (`v3.4.0`) — AutoCAD MCP Expansion (Cột, Móng, Vách/Sàn & Đo Pline/Area/Dim)

#### Task `W8-T01`: Mở rộng 5 RPC MCP & Tách `CadTableGridExtractor` Dùng Chung
- **Description:** Bổ sung `GetDrawingInfoAsync`, `InspectEntitiesAsync`, `MeasureAndTakeoffAsync` và mở rộng tham số `QueryEntitiesAsync` trong `AutoCadMcpClient.cs`; tách logic gom tọa độ hàng/cột + `Tcvn3Converter` thành `CadTableGridExtractor` & `ICadScheduleParser`.
- **Acceptance criteria:**
  - [ ] `AutoCadMcpClient` hỗ trợ đủ 5 RPC TCP `9877` kèm unit tests mock JSON cho từng RPC.
  - [ ] `CadBeamSectionParser` chuyển sang dùng `CadTableGridExtractor` mà giữ nguyên 100% test cũ PASS.
- **Verification:** `dotnet test engine/zOfit.Engine.Tests/zOfit.Engine.Tests.csproj`
- **Dependencies:** `W7-T06` (`CP-7`)
- **Files likely touched:** `engine/zOfit.Engine/Parsers/AutoCadMcpClient.cs`, `engine/zOfit.Engine/Parsers/CadTableGridExtractor.cs`, `engine/zOfit.Engine/Parsers/CadBeamSectionParser.cs`, `engine/zOfit.Engine/Models/IpcModels.cs`, `engine/zOfit.Engine.Tests/AutoCadMcpClientTests.cs`.
- **Estimated scope:** Medium (`5` files)

#### Task `W8-T02`: Parser Bảng Thống Kê Cột (`CadColumnScheduleParser` + `scan_cad_column`)
- **Description:** Triển khai `CadColumnScheduleParser` đọc bảng thống kê cột CAD (TCVN3/Unicode: tên cột `C1..`, tiết diện `b×h`, tầng/cao độ, thép chủ `8D22`, đai `D10@100/200`, đai C-tie) sinh DTO cho `QS_Data` + `QS_RebarConfig` (`COL_STAGGER`), nối CLI `scan_cad_column` & `parse_column_schedule`.
- **Acceptance criteria:**
  - [ ] Parse chính xác cột vuông/chữ nhật nhiều tầng, thép chủ phân tầng và đai bước kép `@100/200`.
  - [ ] Khi selection rỗng trả lỗi hướng dẫn rõ, không fallback quét mù.
- **Verification:** `dotnet test engine/zOfit.Engine.Tests/zOfit.Engine.Tests.csproj --filter CadColumnScheduleParser`
- **Dependencies:** `W8-T01`
- **Files likely touched:** `engine/zOfit.Engine/Parsers/CadColumnScheduleParser.cs`, `engine/zOfit.Engine/Program.cs`, `engine/zOfit.Engine/Models/IpcModels.cs`, `engine/zOfit.Engine.Tests/CadColumnScheduleParserTests.cs`.
- **Estimated scope:** Medium (`4` files)

#### Task `W8-T03`: Parser Bảng Móng / Đài Cọc (`CadFootingScheduleParser` + `scan_cad_footing`)
- **Description:** Triển khai `CadFootingScheduleParser` đọc bảng thống kê móng/đài cọc (`PC1`, `M1`, kích thước `L×W×H`, số cọc, thép đáy/mặt trên X-Y) sinh DTO cho `QS_Data` + `QS_RebarConfig` (`FTG_2WAY`), nối CLI `scan_cad_footing` & `parse_footing_schedule`.
- **Acceptance criteria:**
  - [ ] Parse chính xác móng đơn, đài cọc 1 lớp và 2 lớp thép X/Y kèm lớp bảo vệ `SPEC_Cover_Ftg`.
  - [ ] Có `>= 3` unit/golden tests PASS.
- **Verification:** `dotnet test engine/zOfit.Engine.Tests/zOfit.Engine.Tests.csproj --filter CadFootingScheduleParser`
- **Dependencies:** `W8-T01`
- **Files likely touched:** `engine/zOfit.Engine/Parsers/CadFootingScheduleParser.cs`, `engine/zOfit.Engine/Program.cs`, `engine/zOfit.Engine/Models/IpcModels.cs`, `engine/zOfit.Engine.Tests/CadFootingScheduleParserTests.cs`.
- **Estimated scope:** Medium (`4` files)

#### Task `W8-T04`: Parser Bảng Vách / Bể & Sàn (`CadWallSlabParser` + `scan_cad_wall_slab`)
- **Description:** Triển khai `CadWallSlabParser` đọc bảng/ký hiệu thép vách, thành bể và sàn (bề dày, thép 2 mặt/2 lớp phương X-Y, thép mũ gối, đai C giữ khoảng cách) sinh DTO cho `QS_Data` + `QS_RebarConfig`, nối CLI `scan_cad_wall_slab`.
- **Acceptance criteria:**
  - [ ] Phân biệt đúng vách 2 mặt (`WALL_2FACE`) và sàn 2 lớp + mũ (`SLAB_2WAY_2LAYER`).
  - [ ] Có `>= 3` unit/golden tests PASS.
- **Verification:** `dotnet test engine/zOfit.Engine.Tests/zOfit.Engine.Tests.csproj --filter CadWallSlabParser`
- **Dependencies:** `W8-T01`
- **Files likely touched:** `engine/zOfit.Engine/Parsers/CadWallSlabParser.cs`, `engine/zOfit.Engine/Program.cs`, `engine/zOfit.Engine/Models/IpcModels.cs`, `engine/zOfit.Engine.Tests/CadWallSlabParserTests.cs`.
- **Estimated scope:** Medium (`4` files)

#### Task `W8-T05`: Dịch vụ Đo Hình Học Trực Tiếp (`CadGeometryTakeoffService` + `scan_cad_takeoff`)
- **Description:** Triển khai `CadGeometryTakeoffService` sử dụng `measure_and_takeoff` & `inspect_entities` trên các đối tượng `LWPOLYLINE`, `HATCH`, `DIMENSION`, `INSERT` do người dùng chọn, tổng hợp chiều dài, diện tích vùng kín và số lượng block theo Layer đổ sang `QS_CAD_Parsed` / `QS_Rooms` / `QS_Infra`.
- **Acceptance criteria:**
  - [ ] Tính đúng tổng chiều dài, diện tích kín và đếm block theo Layer từ payload RPC.
  - [ ] Bắt buộc có selection/handles đầu vào, từ chối an toàn khi rỗng.
- **Verification:** `dotnet test engine/zOfit.Engine.Tests/zOfit.Engine.Tests.csproj --filter CadGeometryTakeoff`
- **Dependencies:** `W8-T01`
- **Files likely touched:** `engine/zOfit.Engine/Parsers/CadGeometryTakeoffService.cs`, `engine/zOfit.Engine/Program.cs`, `engine/zOfit.Engine/Models/IpcModels.cs`, `engine/zOfit.Engine.Tests/CadGeometryTakeoffTests.cs`.
- **Estimated scope:** Medium (`4` files)

#### Task `W8-T06`: Tích hợp Menu `Quét CAD (MCP)` trên Ribbon & VBA Pure-ASCII
- **Description:** Cập nhật `src/ribbon/customUI14.xml`, `src/vba/modRibbon.bas`, `src/vba/modCadParser.bas` để hiển thị menu hợp nhất 5 chế độ quét (`Dầm`, `Cột`, `Móng`, `Vách/Sàn`, `Đo Pline/Area/Dim`) và ghi kết quả trực tiếp vào `QS_Data`, `QS_RebarConfig`, `QS_CAD_Parsed`.
- **Acceptance criteria:**
  - [ ] `customUI14.xml` hợp lệ OOXML (dùng `<menuSeparator />`), VBA thuần ASCII `<= 127`.
  - [ ] Giữ nguyên toàn bộ macro `ScanCadBeamSectionToSheet` để tương thích ngược.
- **Verification:** `powershell -ExecutionPolicy Bypass -File build/build_xlam.ps1` và `powershell -ExecutionPolicy Bypass -File build/verify_all.ps1`.
- **Dependencies:** `W8-T02`, `W8-T03`, `W8-T04`, `W8-T05`
- **Files likely touched:** `src/ribbon/customUI14.xml`, `src/vba/modRibbon.bas`, `src/vba/modCadParser.bas`.
- **Estimated scope:** Medium (`3` files)

#### Task `W8-T07`: Kiểm thử E2E & Đóng gói Checkpoint `CP-8` (`v3.4.0`)
- **Description:** Nâng `VERSION` lên `3.4.0`, chạy toàn bộ `build/verify_all.ps1 -WithExcelCom`, kiểm tra xuất công thức Excel sống cho cấu kiện quét từ Cột/Móng/Vách/Takeoff, và cập nhật Memory/Graphify/`zapp-brain`.
- **Acceptance criteria:**
  - [ ] `verify_all.ps1 -WithExcelCom` & `build_release.ps1` PASS 100%, `0` lỗi công thức Excel.
  - [ ] `docs/HUONG_DAN_QS_REBARCONFIG.md` bổ sung hướng dẫn 4 chế độ quét mới.
- **Verification:** `powershell -ExecutionPolicy Bypass -File build/build_release.ps1`
- **Dependencies:** `W8-T06`
- **Files likely touched:** `VERSION`, `docs/HUONG_DAN_QS_REBARCONFIG.md`, `PROJECT_MEMORY.md`, `memory.md`, `tasks/todo.md`.
- **Estimated scope:** Small (`5` files)

### 🚦 Checkpoint `CP-8` — AutoCAD MCP Expansion (`v3.4.0`)
- [ ] Cả 5 chế độ quét MCP (Dầm, Cột, Móng, Vách/Sàn, Takeoff) hoạt động offline TCP `9877`, 0 lỗi công thức Excel.

---

### WAVE 9 (`v3.5.0`) — Trusted Packaging, Code Signing & Manual-Boundary Toolkit

#### Task `W9-T01`: Script Ký Số Authenticode `build/sign_artifacts.ps1`
- **Description:** Tạo `build/sign_artifacts.ps1` ký SHA-256 + RFC3161 Timestamp cho `zofit-engine.exe` và `zOfit_QS_Pro_Setup.exe` hỗ trợ `-SignCertThumbprint` / `-SignPfxPath` / `-RequireSigning` (fail-closed khi bắt buộc ký, secrets chỉ đọc từ env hoặc `$HOME/.zapp-secrets/zofit/`).
- **Acceptance criteria:**
  - [ ] Khi truyền chứng thư tự ký/thật trong test: `Get-AuthenticodeSignature` trả `Status = Valid` hoặc xác thực chữ ký có mặt.
  - [ ] Khi bật `-RequireSigning` mà thiếu cert: trả lỗi rõ ràng, không tạo file release giả xanh.
- **Verification:** Chạy test ký với self-signed cert tạm thời (không commit cert vào repo) + `Select-String` Zero-PII check.
- **Dependencies:** `W7-T06` (`CP-7`)
- **Files likely touched:** `build/sign_artifacts.ps1`, `build/build_release.ps1`, `docs/PROJECT_HANDOVER_AND_DEBUG_GUIDE.md`.
- **Estimated scope:** Small (`3` files)

#### Task `W9-T02`: Sinh `release-manifest.json` + `.sha256` & Test `install_addin.bat`
- **Description:** Cập nhật `build/build_release.ps1` sinh `dist/setup/release-manifest.json` và `.sha256` cho installer; tạo `build/test_install_bat.ps1` kiểm chứng luồng cài đặt/fallback của `install_addin.bat` trong môi trường cô lập.
- **Acceptance criteria:**
  - [ ] `release-manifest.json` khớp `VERSION`, `sizeBytes` và SHA-256 64-hex của `zOfit_QS_Pro_Setup.exe`.
  - [ ] `test_install_bat.ps1` PASS.
- **Verification:** `powershell -ExecutionPolicy Bypass -File build/test_install_bat.ps1` & `build/build_release.ps1`.
- **Dependencies:** `W9-T01`
- **Files likely touched:** `build/build_release.ps1`, `build/test_install_bat.ps1`, `install_addin.bat`.
- **Estimated scope:** Small (`3` files)

#### Task `W9-T03`: Chuẩn hóa Bộ Mẫu & Hướng Dẫn `MANUAL` `DxRxC`
- **Description:** Tạo tài liệu [docs/HUONG_DAN_MANUAL_DXRXC.md](docs/HUONG_DAN_MANUAL_DXRXC.md) và bổ sung preset chèn nhanh dòng `MANUAL` `DxRxC` (San nền Civil3D, Cảnh quan, Cấu kiện dị hình, Chi tiết kiến trúc lẻ) vào `modQsGenerator.bas` / `SyncEngineTests.cs` bảo đảm `SyncEngine` bảo toàn 100%.
- **Acceptance criteria:**
  - [ ] Có hướng dẫn + preset mẫu cho 4 nhóm `MANUAL` theo đúng ranh giới `docs/spec.md` §1.3.
  - [ ] `SyncEngineTests` xác minh dòng `MANUAL` `DxRxC` mới không bị ghi đè khi sync lại.
- **Verification:** `dotnet test engine/zOfit.Engine.Tests/zOfit.Engine.Tests.csproj --filter SyncEngine`
- **Dependencies:** `W7-T06` (`CP-7`)
- **Files likely touched:** `docs/HUONG_DAN_MANUAL_DXRXC.md`, `src/vba/modQsGenerator.bas`, `engine/zOfit.Engine.Tests/SyncEngineTests.cs`.
- **Estimated scope:** Small (`3` files)

#### Task `W9-T04`: Checkpoint `CP-9` (Release `v3.5.0`)
- **Description:** Nâng `VERSION` lên `3.5.0`, chạy `verify_all.ps1 -WithExcelCom` & `build_release.ps1`, cập nhật Memory/Graphify/`zapp-brain`.
- **Acceptance criteria:**
  - [ ] Toàn bộ test & manifest checksum PASS 100%.
- **Verification:** `powershell -ExecutionPolicy Bypass -File build/verify_all.ps1 -WithExcelCom`
- **Dependencies:** `W9-T02`, `W9-T03`
- **Files likely touched:** `VERSION`, `PROJECT_MEMORY.md`, `memory.md`, `tasks/todo.md`.
- **Estimated scope:** Small (`4` files)

### 🚦 Checkpoint `CP-9` — Trusted Packaging & Manual Toolkit (`v3.5.0`)
- [ ] `release-manifest.json` + `.sha256` chuẩn xác, code signing sẵn sàng, ranh giới `MANUAL` `DxRxC` hoàn chỉnh.

---

### WAVE 10 (`v4.0.0`, Opt-In) — zApp Ecosystem Distribution (OTA & `ZAPP-ACT v2.0`)

#### Task `W10-T01`: Cờ Cấu Hình Opt-In & `UpdateCheckService` (Fail-Closed OTA)
- **Description:** Tạo `ZofitDistributionConfig` (mặc định `OfflineOnly`) và `UpdateCheckService.cs`: kiểm tra `version-debug.json` / `version.json` qua `HTTPS` allowlist (`*.zit.io.vn`, GitHub Releases), chống lặp phiên bản (`remote <= local` skip) và kiểm tra **SHA-256 64-hex** bắt buộc trước khi tải/cài đặt.
- **Acceptance criteria:**
  - [ ] Từ chối HTTP thường, URL ngoài allowlist, hoặc sai/thiếu SHA-256 64-hex.
  - [ ] Khi `OfflineOnly`: không tạo bất kỳ HTTP request nào.
- **Verification:** `dotnet test engine/zOfit.Engine.Tests/zOfit.Engine.Tests.csproj --filter UpdateCheckService`
- **Dependencies:** `W9-T04` (`CP-9`)
- **Files likely touched:** `engine/zOfit.Engine/Distribution/ZofitDistributionConfig.cs`, `engine/zOfit.Engine/Distribution/UpdateCheckService.cs`, `engine/zOfit.Engine/Program.cs`, `engine/zOfit.Engine.Tests/UpdateCheckServiceTests.cs`.
- **Estimated scope:** Medium (`4` files)

#### Task `W10-T02`: Tích hợp Ribbon `Kiểm tra cập nhật` & `build/publish_ota_manifest.ps1`
- **Description:** Thêm nút kiểm tra cập nhật trên Ribbon (chỉ kích hoạt hoặc hiển thị khi profile OTA bật) và script `build/publish_ota_manifest.ps1` xuất manifest chuẩn `version-debug.json` / `version.json` kèm `sha256` từ `release-manifest.json`.
- **Acceptance criteria:**
  - [ ] Xuất tách biệt hoàn toàn 2 kênh `version-debug.json` và `version.json`.
  - [ ] Pure-ASCII VBA & OOXML Ribbon PASS.
- **Verification:** `powershell -ExecutionPolicy Bypass -File build/verify_all.ps1`
- **Dependencies:** `W10-T01`
- **Files likely touched:** `build/publish_ota_manifest.ps1`, `src/ribbon/customUI14.xml`, `src/vba/modRibbon.bas`.
- **Estimated scope:** Small (`3` files)

#### Task `W10-T03`: Hardware Activation Windows CNG/DPAPI (`ZappActivationClient`)
- **Description:** Triển khai `ZappActivationClient.cs` tuân thủ `ZAPP-ACT v2.0` (`app_id = "zofit"`, API `https://zapi.zit.io.vn`): tạo khóa `ECDSA P-256` qua Windows CNG + lưu khóa bảo vệ DPAPI, chuẩn hóa chữ ký `DerToP1363` đúng **64 byte** (`r_32 || s_32`), hỗ trợ offline lease `<= 36h` và Offline Signed Voucher.
- **Acceptance criteria:**
  - [ ] Unit test `DerToP1363` bao phủ cả trường hợp `r[0] >= 0x80` (33 bytes DER) và `r.Length == 31` (leading-zero stripped).
  - [ ] Cấm fallback software key giả khi native CNG lỗi (ném lỗi rõ ràng).
- **Verification:** `dotnet test engine/zOfit.Engine.Tests/zOfit.Engine.Tests.csproj --filter ZappActivation`
- **Dependencies:** `W9-T04` (`CP-9`)
- **Files likely touched:** `engine/zOfit.Engine/Distribution/ZappActivationClient.cs`, `engine/zOfit.Engine/Distribution/ActivationForm.cs`, `engine/zOfit.Engine/Program.cs`, `engine/zOfit.Engine.Tests/ZappActivationClientTests.cs`.
- **Estimated scope:** Medium (`4` files)

#### Task `W10-T04`: Dual-Profile Verification & Checkpoint `CP-10` (`v4.0.0`)
- **Description:** Nâng `VERSION` lên `4.0.0`, kiểm chứng song song 2 profile build (`OfflineOnly` mặc định 0 mạng và `CommercialOptIn` có OTA + `ZAPP-ACT`), chạy full `verify_all.ps1 -WithExcelCom`, cập nhật Memory/Graphify/`zapp-brain`.
- **Acceptance criteria:**
  - [ ] Cả 2 profile PASS 100% test & `check_memory_health.py`.
- **Verification:** `powershell -ExecutionPolicy Bypass -File build/verify_all.ps1 -WithExcelCom` và `build_release.ps1`.
- **Dependencies:** `W10-T02`, `W10-T03`
- **Files likely touched:** `VERSION`, `build/build_release.ps1`, `PROJECT_MEMORY.md`, `memory.md`, `tasks/todo.md`.
- **Estimated scope:** Medium (`5` files)

### 🚦 Checkpoint `CP-10` — Ecosystem Distribution (`v4.0.0`)
- [ ] Hồ sơ `OfflineOnly` vẫn chạy 100% độc lập; hồ sơ `CommercialOptIn` đạt đầy đủ cổng OTA & `ZAPP-ACT v2.0`.

---

## 5. Parallelization Opportunities

- **Trong Wave 7:** `W7-T04` (Engine/MCP tests) và `W7-T05` (Docs sync) có thể chạy **song song** ngay sau `W7-T01`.
- **Trong Wave 8:** Ngay sau khi `W8-T01` chốt hợp đồng `AutoCadMcpClient` + `CadTableGridExtractor`, bốn module `W8-T02` (Cột), `W8-T03` (Móng), `W8-T04` (Vách/Sàn) và `W8-T05` (Đo Pline/Area/Dim) hoàn toàn độc lập và có thể làm **song song**.
- **Giữa Wave 8 & Wave 9:** `W9-T01` (`sign_artifacts.ps1`) và `W9-T03` (Bộ mẫu `MANUAL` `DxRxC`) không phụ thuộc Wave 8 — có thể triển khai ngay sau `CP-7`.
- **Trong Wave 10:** `W10-T01..02` (OTA) và `W10-T03` (`ZAPP-ACT`) có thể phát triển song song trước khi gom về `W10-T04`.

---

## 6. Risks & Mitigations

| Rủi ro | Mức độ | Giải pháp phòng ngừa |
|---|---|---|
| **Hỏng quy trình build hiện có khi sửa `build/*.ps1`** | Cao | Khóa Gate `CP-7` chạy full `verify_all.ps1 -WithExcelCom` & `test_golden_bhflex.ps1` trên Excel COM thật trước khi mở Wave 8. |
| **Bảng CAD thực tế đa dạng mẫu text/TCVN3 ở Cột/Móng/Vách** | Cao | Giữ bản vẽ mẫu thật làm golden JSON fixture cho từng parser trong `zOfit.Engine.Tests`; khi thiếu selection trả hướng dẫn rõ, không đoán/quét mù. |
| **SmartScreen / Macro Security khi ký số hoặc không ký số** | Trung bình | Tách rõ `-RequireSigning` cho bản phát hành có chữ ký; luôn cung cấp `.sha256` checksum và `install_addin.bat` đã kiểm chứng. |
| **Bị kẹt mạng ở công trường khi bật `ZAPP-ACT` (Wave 10)** | Cao | Mặc định `OfflineOnly` ở bản nội bộ; bản thương mại hỗ trợ offline lease `<= 36h` + Offline Signed Voucher. |
| **Lỗi chữ ký ASN.1 DER trên `ZAPP-ACT` Worker** | Cao | Bắt buộc unit test `DerToP1363` chuẩn 64-byte (`r_32 \|\| s_32`) với mọi biên độ dài `31`/`32`/`33` byte. |

---

## 7. Open Decisions (Chờ Chủ dự án xác nhận trước khi bắt đầu `W7-T01`)

1. Đồng ý triển khai **Wave 7 (Ổn định nền tảng `v3.3.0`)** trước toàn bộ Wave 8–10?
2. Thứ tự ưu tiên trong **Wave 8**: có đúng thứ tự **Cột → Móng → Vách/Sàn → Đo Pline/Area/Dim** không?
3. **Wave 9 (Code Signing):** dự án đã có chứng thư `.pfx` / USB Token chưa hay trước mắt thiết lập sẵn script + manifest `.sha256` để cắm chứng thư sau?
4. **Wave 10 (OTA + `ZAPP-ACT v2.0`):** có giữ chế độ **mặc định tắt (`OfflineOnly`)** cho bản nội bộ và chỉ bật ở bản thương mại không?
