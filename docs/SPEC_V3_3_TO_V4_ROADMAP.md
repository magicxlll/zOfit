# Spec: zOfit QS Pro — Lộ Trình Ổn Định Nền Tảng & Mở Rộng (`v3.3.0` → `v4.0.0`)

> **Trạng thái:** `Proposed — Chờ Chủ dự án duyệt trước khi triển khai Wave 7`  
> **Ngày lập:** `2026-12-08`  
> **Nền tảng hiện tại:** `v3.2.0` (`main`, 36/36 tasks hoàn thành, `dotnet test` 22/22 PASS, đã gắn `zapp-brain` + Bộ nhớ 3 Tầng + Graphify)  
> **Quy tắc bất biến:** Mọi thay đổi phải bảo toàn 100% công thức Excel sống chuẩn 2007–365, mã VBA Pure-ASCII (`byte <= 127`), hoạt động offline-first qua AutoCAD MCP cục bộ cổng `9877`, và không phá `.git/hooks/` hay pipeline hiện có.

---

## ASSUMPTIONS & OPEN DECISIONS (Xác nhận trước khi code Wave 7)

Các giả định thiết kế sau đang được dùng để lập spec và kế hoạch — hãy xác nhận hoặc điều chỉnh trước khi bắt đầu triển khai:
1. **Wave 7 (Ổn định Nền tảng `v3.3.0`) là cổng bắt buộc đi trước:** Chưa mở rộng tính năng mới ở Wave 8–10 cho đến khi toàn bộ đường dẫn cứng, lệch phiên bản, cổng kiểm tra `CONSTRAINTS.md` và test bao phủ của nền tảng hiện tại được khóa xanh 100%.
2. **Offline-First mặc định (`Security=s1`):** Toàn bộ tính năng lõi QS + AutoCAD MCP vẫn chạy 100% offline không cần mạng/tài khoản; **Wave 10 (OTA + `ZAPP-ACT v2.0`)** ở chế độ **`opt-in`** (bật qua cấu hình/profile build riêng khi phân phối thương mại).
3. **AutoCAD MCP giữ giao thức RPC cục bộ TCP `127.0.0.1:9877`:** Wave 8 tái sử dụng 5 RPC hiện có (`get_drawing_info`, `get_selection`, `query_entities`, `inspect_entities`, `measure_and_takeoff`), tuyệt đối không fallback quét mù toàn bản vẽ khi người dùng chưa chọn đối tượng.
4. **Chuẩn công thức Excel 2007–365 giữ nguyên 100%:** Cấm `LET`, `LAMBDA`, `XLOOKUP`, `IFS`, UDF; mọi bảng mới từ Wave 8 vẫn sinh công thức sống link về `QS_Data` / `QS_Spec`.
5. **Ký số Code Signing (Wave 9):** Hỗ trợ linh hoạt PFX file, Windows Cert Store (`-SignCertThumbprint`) hoặc Cloud HSM; chứng thư số và mật khẩu luôn đặt ngoài Git tại `$HOME/.zapp-secrets/zofit/`.

---

## 1. Objective & Stability-First Rationale (Mục tiêu & Lý do Ổn định Nền tảng Trước)

### 1.1 Điểm nghẽn kỹ thuật đã kiểm tra trong mã nguồn hiện tại (`v3.2.0`)
Qua kiểm toán trực tiếp mã nguồn `engine/`, `installer/`, `build/`, `src/vba/` và `docs/`, có 5 lỗ hổng nền tảng cần xử lý triệt để trước khi mở rộng tính năng mới:
1. **Đường dẫn máy dev hardcode trong toàn bộ `build/*.ps1`:** Cả 7 script (`build_release.ps1`, `build_xlam.ps1`, `generate_shape_bmps.ps1`, `prepare_shape_bmps.ps1`, `test_xlam.ps1`, `test_v2_e2e.ps1`, `test_golden_bhflex.ps1`) đều gán cứng `$Root` / `$OutXlam` / `$SrcDir` / `$OutDir` tới đường dẫn ổ đĩa máy gốc, làm gãy khả năng build/test khi clone sang máy khác hoặc worktree mới.
2. **Lệch phiên bản tại 5 nơi (Version Drift):** `Program.cs` dòng 117 vẫn trả `PingResponse.Version = "2.1.0"`; `InstallService.cs` dòng 56 ghi `"zOfit QS Pro v2.1.0"`; `MainForm.cs` (dòng 15, 31, 111, 112, 135), `modRibbon.bas` (dòng 99) và `build_release.ps1` (dòng 5, 23) vẫn hiển thị `"v2.1"`; hai tệp `.csproj` chưa khóa `<Version>`.
3. **Thiếu `CONSTRAINTS.md` & Cổng kiểm tra hợp nhất:** `build_release.ps1` hiện mới chạy `dotnet test`, `test_xlam.ps1` và `test_v2_e2e.ps1` — chưa chạy `test_golden_bhflex.ps1`, `scripts/check_memory_health.py` hay quét Zero-PII/Pure-ASCII tập trung.
4. **Độ bền & độ phủ test cho tầng MCP / UI Calculator:** `AutoCadMcpClient.ParseEntityItems` (dòng 152) đang dùng `catch {}` nuốt lỗi im lặng khiến người dùng khó phân biệt lỗi JSON/RPC với chọn rỗng; chưa có unit test cho `AutoCadMcpClient` và `RebarParamCalculator`.
5. **Tài liệu chưa đồng bộ với `v3.2.0`:** `docs/spec.md` vẫn mang trạng thái `Draft v1.0` với các checkbox mục 9 chưa đánh dấu `[x]`; `docs/HUONG_DAN_QS_REBARCONFIG.md` chưa có mục hướng dẫn `Quét Dầm CAD (MCP)`.

### 1.2 Lộ trình 4 Đợt (Wave 7 → Wave 10)
- **Wave 7 (`v3.3.0`) — Foundation Stabilization & Quality Hardening *(BẮT BUỘC ĐI TRƯỚC)*:** Xóa bỏ toàn bộ đường dẫn cứng, thống nhất Version SSOT, ban hành `CONSTRAINTS.md`, hợp nhất cổng `verify_all.ps1`, nâng test `>= 35` cases và đồng bộ tài liệu.
- **Wave 8 (`v3.4.0`) — AutoCAD MCP Expansion:** Mở rộng từ Dầm sang Cột, Móng/Đài cọc, Vách/Sàn và đo trực tiếp `LWPOLYLINE`/`HATCH`/`DIMENSION`/`INSERT` qua TCP `9877`.
- **Wave 9 (`v3.5.0`) — Trusted Packaging, Code Signing & Manual Boundary Toolkit:** Ký số Authenticode SHA-256 + RFC3161 cho `.exe`, sinh `release-manifest.json` + `.sha256`, kiểm định `install_addin.bat` offline và chuẩn hóa bộ mẫu nhập tay `MANUAL` `DxRxC`.
- **Wave 10 (`v4.0.0`, Opt-In) — zApp Ecosystem Distribution:** Tích hợp OTA 2 kênh fail-closed (`https://zapi.zit.io.vn`) và kích hoạt phần cứng Windows CNG/DPAPI theo chuẩn `ZAPP-ACT v2.0` cho bản phân phối thương mại (mặc định tắt ở bản nội bộ offline).

---

## 2. Detailed Wave Specifications (Đặc tả Chi tiết Từng Đợt)

### 2.1 Wave 7 (`v3.3.0`) — Foundation Stabilization & Quality Hardening *(Gate Bắt Buộc)*

1. **`7.1` Single Source of Truth (SSOT) cho Phiên bản (`VERSION` + `Directory.Build.props`):**
   - Tạo tệp `VERSION` tại root repo (chứa đúng 1 dòng semver, vd `3.3.0`) và `Directory.Build.props` dùng chung cho `zOfit.Engine`, `zOfit.Engine.Tests`, `zOfit.Installer` để đồng bộ `<Version>`, `<AssemblyVersion>`, `<FileVersion>`, `<InformationalVersion>`.
   - `Program.cs` đọc version động từ `AssemblyInformationalVersionAttribute` (trả trong `PingResponse.Version`).
   - `InstallService.cs` & `MainForm.cs` đọc version động từ assembly của `zOfit.Installer` (không hardcode `"v2.1"`).
   - `build/build_xlam.ps1` truyền/đồng bộ version vào `modRibbon.bas` (hoặc đọc từ `VERSION` khi build) và `scripts/check_memory_health.py` kiểm tra header `PROJECT_MEMORY.md` khớp `VERSION`.
2. **`7.2` Portable Build Scripts & Cổng Kiểm định Hợp nhất (`build/verify_all.ps1`):**
   - Thay toàn bộ đường dẫn hardcode trong 7 script `build/*.ps1` bằng `$Root = Split-Path -Parent $PSScriptRoot`.
   - Tạo `build/verify_all.ps1` hỗ trợ cờ `-WithExcelCom` (tùy chọn khi máy có Microsoft Excel):
     1. `dotnet test` (100% PASS, 0 warnings mới).
     2. `python scripts/check_memory_health.py` (0 errors).
     3. Kiểm tra Pure-ASCII (`byte <= 127`) cho toàn bộ `src/vba/*.{bas,cls,txt}` và valid XML cho `src/ribbon/customUI14.xml`.
     4. Quét Zero-PII/Zero-Secret (cấm token, private key, đường dẫn user cục bộ) trên repo.
     5. Nếu bật `-WithExcelCom`: chạy lần lượt `test_xlam.ps1` → `test_v2_e2e.ps1` → `test_golden_bhflex.ps1` (assert 0 `#REF!`, `#NAME?`, `#VALUE!`, `#N/A`, `#DIV/0!`).
   - Cập nhật `build/build_release.ps1` gọi cổng kiểm định đầy đủ trước khi đóng gói `dist/setup/zOfit_QS_Pro_Setup.exe`.
3. **`7.3` `CONSTRAINTS.md` (zApp Two-Level Quality Gates):**
   - Khóa hợp đồng chất lượng 2 mức:
     - **Mức 1 (Dev / Pre-Commit Gate):** `check_memory_health.py` PASS, Pure-ASCII VBA, Zero-PII/Zero-Secret, cấm bỏ qua/xóa test để ép xanh, cấm commit file `> 100 MB` hoặc `graphify-out/`.
     - **Mức 2 (Release Gate):** `verify_all.ps1 -WithExcelCom` PASS 100%, `0` lỗi công thức Excel, `build_release.ps1` PASS, Graphify & `zapp-brain` đồng bộ, Git `origin/main...HEAD = 0\t0`.
4. **`7.4` Engine & MCP Reliability Hardening:**
   - Sửa `AutoCadMcpClient.ParseEntityItems` không nuốt exception bằng `catch {}`: ném `InvalidDataException` kèm đoạn JSON trích ngắn khi payload lỗi định dạng, phân biệt rõ giữa `selection rỗng` và `lỗi phản hồi từ MCP server`.
   - Thêm unit test xUnit cho `AutoCadMcpClient` (JSON payload hợp lệ/lỗi/rỗng, RPC error, timeout/disconnect mock TCP listener), `RebarParamCalculator` (tính `Lbar`, `Hook`, `Lap`, `Weight`), và các edge case mới của `Tcvn3Converter` (mục tiêu tổng `>= 35` xUnit tests PASS).
5. **`7.5` Đồng bộ Tài liệu Hiện hành:**
   - Cập nhật `docs/spec.md` phản ánh trạng thái đã hoàn thành Wave 1–2 (`v2.0–v2.1 COMPLETED`) và đánh dấu `[x]` toàn bộ tiêu chí §9 đã nghiệm thu.
   - Bổ sung chương hướng dẫn sử dụng `Quét Dầm CAD (MCP)` v3.2 + xử lý lỗi thường gặp vào `docs/HUONG_DAN_QS_REBARCONFIG.md`.

### 2.2 Wave 8 (`v3.4.0`) — AutoCAD MCP Expansion (Cột, Móng, Vách/Sàn & Đo Pline/Area/Dim)

1. **`8.1` Hạ tầng MCP Client & Shared Table Grid Extractor:**
   - Mở rộng `AutoCadMcpClient.cs` hỗ trợ đầy đủ 5 RPC TCP `9877`: `GetDrawingInfoAsync()`, `GetSelectionAsync()`, `QueryEntitiesAsync(layer, entityType, blockName, windowMin, windowMax, textContains, maxCount)`, `InspectEntitiesAsync(handles)`, `MeasureAndTakeoffAsync(handles, layer)`.
   - Tách logic gom hàng/cột theo tọa độ + `Tcvn3Converter` từ `CadBeamSectionParser` thành `CadTableGridExtractor` dùng chung và chuẩn hóa interface `ICadScheduleParser` (giữ nguyên 100% kết quả test `CadBeamSectionParserTests`).
2. **`8.2` Parser Bảng Thống Kê Cột (`CadColumnScheduleParser`):**
   - CLI `--cmd scan_cad_column` & `--cmd parse_column_schedule`.
   - Trích `Mark` (`C1`, `C2`...), tiết diện `b×h`, tầng/cao độ `TopElev`/`BotElev`, thép chủ dọc (`8D22`, `4D20+4D18`), thép đai vùng nối/vùng giữa (`D10@100/200`), đai C-tie → xuất DTO ghi `QS_Data` + `QS_RebarConfig` (hỗ trợ `COL_STAGGER` & nối sole `SPEC_Col_StaggerOffset`).
3. **`8.3` Parser Bảng Móng / Đài Cọc (`CadFootingScheduleParser`):**
   - CLI `--cmd scan_cad_footing` & `--cmd parse_footing_schedule`.
   - Trích `Mark` (`PC1`, `M1`...), kích thước `L×W×H`, số cọc / cao độ đáy, thép đáy X/Y (`D16@150`), thép mặt trên (nếu 2 lớp) → xuất DTO ghi `QS_Data` + `QS_RebarConfig` (`FTG_2WAY`).
4. **`8.4` Parser Bảng Vách / Bể & Sàn (`CadWallSlabParser`):**
   - CLI `--cmd scan_cad_wall_slab` & `--cmd parse_wall_slab_schedule`.
   - Trích bề dày `t`/`H`, thép 2 mặt / 2 lớp phương X-Y, thép gia cường gối/mũ sàn, đai C giữ khoảng cách → xuất DTO ghi `QS_Data` + `QS_RebarConfig` (`WALL_2FACE`, `SLAB_2WAY_2LAYER`).
5. **`8.5` Đo Hình Học Trực Tiếp (`CadGeometryTakeoffService`):**
   - CLI `--cmd scan_cad_takeoff`: gọi `measure_and_takeoff` và `inspect_entities` trên các `handles` đang chọn (`LWPOLYLINE`, `HATCH`, `DIMENSION`, `INSERT` block), phân nhóm theo `Layer` + `EntityType` → đổ sang `QS_CAD_Parsed` (thuần công thức `SUMIFS` / `AVERAGEIFS`) hoặc ánh xạ nhanh sang `QS_Rooms` / `QS_Infra`.
   - Bắt buộc người dùng chọn đối tượng trên AutoCAD (nếu selection rỗng → trả thông báo hướng dẫn rõ ràng, **cấm** quét mù toàn bản vẽ).
6. **`8.6` Tích hợp Ribbon & VBA Pure-ASCII:**
   - Nâng cấp nút `btnScanCadBeam` trên `src/ribbon/customUI14.xml` thành menu **`Quét CAD (MCP)`** gồm: `Quét Dầm`, `Quét Cột`, `Quét Móng`, `Quét Vách / Sàn`, `Đo Pline / Area / Dim` (giữ nguyên macro cũ tương thích ngược); mọi code VBA mới trong `modRibbon.bas` & `modCadParser.bas` thuần ASCII `<= 127`.

### 2.3 Wave 9 (`v3.5.0`) — Trusted Packaging, Code Signing & Manual Boundary Toolkit

1. **`9.1` Code Signing Có Khả Năng Cắm Rút (`build/sign_artifacts.ps1`):**
   - Ký Authenticode SHA-256 + RFC3161 Timestamp cho `dist/engine/zofit-engine.exe` và `dist/setup/zOfit_QS_Pro_Setup.exe` khi truyền `-SignCertThumbprint` hoặc `-SignPfxPath` (mật khẩu lấy từ biến môi trường hoặc `$HOME/.zapp-secrets/zofit/`).
   - Hỗ trợ cờ `-RequireSigning` (fail-closed khi phát hành bản chính thức có chữ ký) và chế độ bỏ qua an toàn khi build test nội bộ chưa có chứng thư số.
   - Tài liệu hóa quy trình ký VBA Project cho `dist/zOfit_QS_Pro.xlam` nếu triển khai tại doanh nghiệp bật Macro Security cao.
2. **`9.2` Release Integrity Manifest & Kiểm Chứng Fallback Offline:**
   - `build_release.ps1` tự động sinh `dist/setup/release-manifest.json` (`version`, `sha256`, `sizeBytes`, `signed`, `builtAtUtc`) và tệp `.sha256`.
   - Thêm test kiểm chứng cài đặt/gỡ bỏ cho `install_addin.bat` (kịch bản IT doanh nghiệp chặn `.exe` lạ theo `tasks/plan.md` §6).
3. **`9.3` Bộ Công Cụ Ranh Giới Thủ Công `MANUAL` `DxRxC`:**
   - Chuẩn hóa hướng dẫn [docs/HUONG_DAN_MANUAL_DXRXC.md](docs/HUONG_DAN_MANUAL_DXRXC.md) & mẫu dòng `MANUAL` chèn nhanh trên `*_Detail` / `TKT_*` cho các hạng mục chủ đích giữ thủ công theo `docs/spec.md` §1.3 (san nền lưới ô vuông Civil3D, cảnh quan cây xanh, cấu kiện dị hình phức tạp, chi tiết kiến trúc lẻ), bảo đảm `SyncEngine` giữ nguyên 100% và `SUBTOTAL(9,...)` tự co giãn đúng.

### 2.4 Wave 10 (`v4.0.0`, Opt-In) — zApp Ecosystem Distribution (OTA & `ZAPP-ACT v2.0`)

> **Ràng buộc kích hoạt:** Mặc định `EnableCloudDistribution = false` (bản nội bộ chạy 100% offline không cần Internet). Chỉ bật khi biên dịch hồ sơ thương mại.

1. **`10.1` Dual-Channel Fail-Closed OTA (`UpdateCheckService`):**
   - Tái sử dụng Control Plane `https://zapi.zit.io.vn/ota/zofit/`: tách biệt `version-debug.json` (dev/test) và `version.json` (release chính thức).
   - Bảo mật bắt buộc: chỉ chấp nhận `HTTPS` từ allowlist (`*.zit.io.vn`, GitHub Releases chính thức), đối chiếu **SHA-256 64-hex** của installer tải về trước khi khởi chạy (sai hash → hủy cài đặt), chống lặp phiên bản (`remote <= local` bỏ qua).
   - Kích hoạt theo thao tác chủ động của người dùng trên Ribbon (`Kiểm tra cập nhật`) hoặc kiểm tra nền bất đồng bộ không làm treo Excel lúc khởi động.
2. **`10.2` Hardware Activation Chuẩn `ZAPP-ACT v2.0` (`app_id = "zofit"`):**
   - Dùng chung hạ tầng `https://zapi.zit.io.vn` + Bot Telegram + Web Console `https://zapp.zit.io.vn/admin` (cô lập bằng `app_id = "zofit"`, không tạo Worker riêng).
   - Định danh phần cứng Windows (CNG `ECDSA P-256` + bảo vệ khóa bằng DPAPI user/machine scope) kèm chuẩn hóa chữ ký **ASN.1 DER → IEEE P1363 64-byte** (`r_32 || s_32`, có unit test bắt buộc với `r[0] >= 0x80` và `r.Length == 31` theo bài học `02-zApp-Activation-Standard-v2`).
   - Hỗ trợ Offline Lease (`<= 36h` khi mất mạng tạm thời) và **Offline Signed Voucher** cho máy công trường hoàn toàn cách ly Internet.

---

## 3. Tech Stack & Executable Commands

- **Core Stack:** `.NET 8.0 SDK` (`net8.0-windows`, WinForms + GDI+, xUnit), Excel Add-in `.xlam` (Pure-ASCII VBA + OpenXML `customUI14.xml`), Python `3.11+` (`build/inject_ribbon.py`, `scripts/check_memory_health.py`), AutoCAD MCP Bridge (Local TCP `127.0.0.1:9877`), Git + `graphifyy` + `zapp-brain`.
- **Commands (mục tiêu sau Wave 7):**
  ```powershell
  # 1. Kiểm tra nhanh (Engine xUnit + Memory Health + Pure-ASCII + Zero-PII)
  powershell -ExecutionPolicy Bypass -File build/verify_all.ps1

  # 2. Kiểm tra đầy đủ gồm cả Excel COM E2E & Golden BHFLEX
  powershell -ExecutionPolicy Bypass -File build/verify_all.ps1 -WithExcelCom

  # 3. Đóng gói phát hành đầy đủ (tùy chọn ký số)
  powershell -ExecutionPolicy Bypass -File build/build_release.ps1
  powershell -ExecutionPolicy Bypass -File build/build_release.ps1 -SignPfxPath "$HOME\.zapp-secrets\zofit\codesign.pfx" -RequireSigning

  # 4. Cập nhật tri thức cuối phiên
  python scripts/check_memory_health.py
  & "C:\Program Files\Git\bin\bash.exe" scripts/update_knowledge_graph.sh --incremental
  & "C:\Program Files\Git\bin\bash.exe" scripts/sync_to_brain.sh
  ```

---

## 4. Project Structure (Sau Wave 7–10)

```text
zOfit/
├── VERSION                                  # (Wave 7) Semver SSOT (vd: 3.3.0)
├── Directory.Build.props                    # (Wave 7) Đồng bộ Version cho .NET projects
├── CONSTRAINTS.md                           # (Wave 7) Cổng chất lượng 2 mức zApp
├── PROJECT_MEMORY.md                        # Tầng 1 Bộ nhớ nóng (<= 32 KB / 320 dòng)
├── AGENTS.md / GEMINI.md                    # Tầng 0 Chỉ thị AI Agent
├── build/
│   ├── verify_all.ps1                       # (Wave 7) Cổng kiểm định hợp nhất
│   ├── sign_artifacts.ps1                   # (Wave 9) Authenticode SHA-256 signing
│   ├── publish_ota_manifest.ps1             # (Wave 10) OTA manifest emitter (opt-in)
│   └── build_release.ps1 / build_xlam.ps1 / test_*.ps1  # Portable ($PSScriptRoot)
├── engine/
│   ├── zOfit.Engine/
│   │   ├── Parsers/                         # AutoCadMcpClient, CadTableGridExtractor, Beam/Column/Footing/WallSlab/Takeoff
│   │   ├── Distribution/                    # (Wave 10 opt-in) UpdateCheckService, ZappActivationClient
│   │   └── ...
│   └── zOfit.Engine.Tests/                  # xUnit unit + golden + mock MCP TCP tests
├── installer/zOfit.Installer/               # 1-Click WinForms Setup.exe (đọc version động)
├── src/                                     # Pure-ASCII VBA (.bas/.cls) + customUI14.xml + data/
├── docs/                                    # spec.md, SPEC_V3_3_TO_V4_ROADMAP.md, HUONG_DAN_*, Tier 2 memory
└── scripts/                                 # check_memory_health.py, update_knowledge_graph.sh, sync_to_brain.sh
```

---

## 5. Code Style & SSOT Pattern

Mọi nơi hiển thị hoặc báo cáo phiên bản phải đọc từ SSOT (`VERSION` / `Directory.Build.props`), tuyệt đối không hardcode chuỗi `"2.1.0"` hay đường dẫn máy dev:

```csharp
// Đọc phiên bản SSOT trong zOfit.Engine / zOfit.Installer
using System.Reflection;

public static string GetAppVersion()
{
    var attr = typeof(Program).Assembly
        .GetCustomAttribute<AssemblyInformationalVersionAttribute>();
    if (!string.IsNullOrWhiteSpace(attr?.InformationalVersion))
    {
        return attr.InformationalVersion.Split('+')[0];
    }
    return typeof(Program).Assembly.GetName().Version?.ToString(3) ?? "0.0.0";
}
```

```powershell
# Portable root & version trong build/*.ps1
$Root = Split-Path -Parent $PSScriptRoot
$AppVersion = (Get-Content (Join-Path $Root "VERSION") -Raw).Trim()
```

---

## 6. Testing Strategy & Three-Tier Boundaries

### 6.1 Chiến lược Kiểm thử
- **Unit & Golden Tests (`dotnet test`):** Parser bảng CAD dùng mock TCP server (`TcpListener` trên loopback cổng ngẫu nhiên) + golden JSON trích từ bản vẽ thực tế (`S05`, cột/móng/vách mẫu); `derToP1363` test biên độ dài `31`/`33` byte; `RebarParamCalculator` test toàn bộ công thức 41 dáng thép.
- **Static & Compliance Tests (`verify_all.ps1`):** `check_memory_health.py`, kiểm tra Pure-ASCII `<= 127` trên `src/vba/`, valid OOXML `customUI14.xml`, Zero-PII scanner.
- **Excel COM Integration (`-WithExcelCom`):** `test_xlam.ps1` + `test_v2_e2e.ps1` + `test_golden_bhflex.ps1`, assert `0` lỗi công thức và xuất `.xlsx` sạch không macro.

### 6.2 Three-Tier Boundaries
- **Always Do:**
  - Chạy `dotnet test` + `check_memory_health.py` trước mọi commit; refresh Graphify (`scripts/update_knowledge_graph.sh --incremental`) và sync `zapp-brain` (`scripts/sync_to_brain.sh`) cuối phiên.
  - Giữ 100% công thức Excel 2007–365 sống, Pure-ASCII VBA, và chế độ offline-first cho mọi lệnh lõi.
- **Ask First (Hỏi trước khi làm):**
  - Thay đổi schema cột `QS_Data` / `QS_RebarConfig` hoặc tên Named Range `SPEC_*`.
  - Bật cờ `EnableCloudDistribution` (Wave 10 OTA / `ZAPP-ACT`) hoặc thay đổi chứng thư ký số ở Wave 9.
  - Thêm dependency NuGet mới hoặc chỉnh sửa chính sách giữ thủ công `MANUAL`.
- **Never Do:**
  - Không sửa trực tiếp các file tham chiếu gốc trong `Spec & form/`, `Hinhdangthep/`, `BOM_BHFLEX...xlsx`, `TKT.xlsm`.
  - Không commit secrets (`.pfx`, `.env`, `.dev.vars`, token), đường dẫn cứng máy cá nhân, file `> 100 MB` (`dist/setup/`, `dist/engine/`, `bin/`, `obj/`), hoặc `graphify-out/`.
  - Không xóa hoặc hạ chuẩn unit test để ép xanh; không dùng fallback quét mù AutoCAD khi selection rỗng.

---

## 7. Measurable Success Criteria (Tiêu chí Nghiệm thu)

- **Wave 7 (`v3.3.0`):** `0` đường dẫn hardcode trong `build/*.ps1`; `Program.cs`, `Installer`, `modRibbon.bas`, `VERSION` khớp nhau 100%; `verify_all.ps1 -WithExcelCom` PASS; `dotnet test >= 35` tests PASS (0 warnings); `CONSTRAINTS.md` hiệu lực.
- **Wave 8 (`v3.4.0`):** Quét được Dầm + Cột + Móng + Vách/Sàn + `measure_and_takeoff` từ AutoCAD MCP cổng `9877`; mỗi parser mới có `>= 3` unit/golden tests PASS; Excel COM E2E sinh công thức sống với `0` lỗi `#REF!/#VALUE!/#NAME?`.
- **Wave 9 (`v3.5.0`):** `build_release.ps1` sinh `release-manifest.json` + `.sha256`; khi cấp chứng thư ký số thì `Get-AuthenticodeSignature` trả `Status = Valid` cho cả 2 `.exe`; tài liệu + mẫu `MANUAL` `DxRxC` được kiểm chứng qua `SyncEngineTests`.
- **Wave 10 (`v4.0.0`, Opt-In):** Build mặc định `OfflineOnly` chạy `0` kết nối mạng; build thương mại pass test fail-closed OTA SHA-256 64-hex, pass test `derToP1363` biên `31/33` byte và cấp phát/thu hồi qua `https://zapi.zit.io.vn` (`app_id = "zofit"`).
