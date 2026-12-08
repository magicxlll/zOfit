# zOfit QS Pro — Project Long-Term Memory (`memory.md`)

> **Lưu ý chuẩn Bộ nhớ 3 Tầng zApp**: [`PROJECT_MEMORY.md`](PROJECT_MEMORY.md) là **Tầng 1 Working Memory chuẩn** được kiểm định bởi `scripts/check_memory_health.py`. Tệp `memory.md` này được giữ đồng bộ để tương thích ngược.
> **Mục đích file này**: Bộ nhớ cục bộ lâu dài của dự án **zOfit QS Pro**.
> **Quy tắc bắt buộc cho mọi AI Agent**:
> 1. **Đầu mỗi phiên**: Đọc ngay `PROJECT_MEMORY.md` (kèm `memory.md` nếu cần đối chiếu) → `tasks/todo.md` → phần liên quan trong `docs/spec.md` & `tasks/plan.md`.
> 2. **Cuối mỗi phiên (hoặc sau mỗi Checkpoint)**: Bắt buộc cập nhật `PROJECT_MEMORY.md` (cùng mục **2** & **6** tại đây), đánh dấu tiến độ trong `tasks/todo.md`, chạy `scripts/check_memory_health.py`, `scripts/update_knowledge_graph.sh` và `scripts/sync_to_brain.sh`.

---

## 1. Bản sắc & Mục tiêu cốt lõi của dự án

- **Tên sản phẩm**: **zOfit QS Pro**
- **Mục tiêu cuối cùng**: Hệ thống bóc tách khối lượng xây dựng (QS) bán tự động hóa tối đa cho dự án công nghiệp FDI / dân dụng / hạ tầng, giải quyết bài toán **Single-Entry (Nhập 1 lần → Tự ra toàn bộ bản tính chi tiết & Link BOQ)**.
- **Luồng nghiệp vụ chuẩn**:
  `AutoCAD (Linkcad / Raw Dump)` → `Sheet Data (CAD thô)` → `QS_Data (Nhập 1 lần theo Nhà/Khu vực)` + `QS_Spec (Tiêu chuẩn dự án)` → **1-click sinh thuần công thức Excel sống**:
  1. `<Building>_Detail` (Đào/Lấp đất, Cọc, Bê tông lót, Bê tông kết cấu, Cốp pha — đúng format CĐT `NO|L|W|H|a|b|c|QTY`)
  2. `TKT_<Building>` (Thống kê cốt thép chuẩn 41 hình dạng, link trực tiếp kích thước từ `QS_Data` & quy chuẩn từ `QS_Spec`)
  3. Hoàn thiện (`QS_DoorWin` + `QS_Rooms` → `Finishing_Detail`) & Hạ tầng (`QS_Infra` ← `QS_CAD_Parsed` → `Civil_Detail`)
  4. Map-Link sang BOQ Tổng (`2. ARC+STRUC.`, `3. CIVIL& LANDSCAPE`) giữ nguyên format BOQ CĐT.
- **4 Nguyên tắc bất di bất dịch (User Confirmed)**:
  1. **Chỉ làm việc trong Microsoft Excel** (Tab Ribbon `zOfit QS Pro`) — tuyệt đối không tạo phần mềm tách biệt.
  2. **Kiến trúc Lai + Cài đặt 1-click `.exe`**: Add-in `.xlam` mỏng làm UI + Engine biên dịch `.NET 8` (`zofit-engine.exe`) + Bộ cài `zOfit_QS_Pro_Setup.exe` (người dùng cuối không cần cài Python hay .NET Runtime).
  3. **Đầu ra 100% công thức Excel sống (`.xlsx`, chuẩn Excel 2007–365)**: Sếp/CĐT mở kiểm tra được mọi công thức mà không cần cài Add-in (cấm `LET`/`IFS`/`XLOOKUP`/UDF).
  4. **Thực dụng, không "ảo hóa"**: Ranh giới Tự động / Bán tự động / Thủ công rõ ràng; giữ ô kích thước mở tương thích `Linkcad`; đồng bộ `Sync` không phá hủy dòng sửa tay.

---

## 2. Trạng thái hiện tại (Snapshot)

- **Cập nhật lần cuối**: `2026-12-09`
- **Phiên bản hiện có**: **v5.0.0 GA (`M1–M6 Complete` — Independent CAD `2021–2027+` + Excel MCP Platform)**
  - **Kho mã nguồn Git**: `https://github.com/magicxlll/zOfit.git` (Nhánh `main` - tự động sao lưu & đồng bộ đa máy).
  - **1-Click Installer Hợp nhất**: `dist/setup/zOfit_QS_Pro_Setup.exe` cài 1 click trọn gói `.xlam` + `zofit-engine.exe` + `zofit-mcp.cmd` + `zOfit.CadHost.bundle` (multi-target `net48` / `net8.0-windows` / `net10.0-windows` cho AutoCAD `2021–2027+`, TCP `9879`).
  - **Excel Add-in**: `dist/zOfit_QS_Pro.xlam` (18 VBA modules Pure-ASCII + `customUI14.xml`).
  - **Local Engines, Structural Suite & MCP**: `dist/engine/zofit-engine.exe` (`--cmd` / `--serve 9878` / `--mcp`), `zofit-mcp.exe` (`11` MCP tools, `8` `zofit_qs_audit` kinds, `74` ActionRegistry actions với 0% doc-drift), `zOfit.Cad.Core/Structural/` (Beam/Slab/Column/Foundation/Wall/Stair/GeneralNotes/ShopCut1D/FinishingInfra/PlotToPdf), `81/81` xUnit PASS.
- **Tình trạng kiểm thử mới nhất (`2026-11-21`)**:
  - `dotnet test`: **22/22 PASS** (0 warnings, 0 errors — unit test cho `Tcvn3Converter`, `CadBeamSectionParser` gồm cả dầm 1 lớp thép và dầm lớn nhiều lớp `1300x1000` với 4 nhánh đai đứng + 2 nhánh đai ngang từ bản vẽ thực tế `S05-WATER TREATMENT.dwg`).
  - AutoCAD MCP Live Integration: Quét trực tiếp qua TCP Port 9877 vào AutoCAD đang mở bản vẽ S05 → Nhận diện chính xác 6 dầm (`1MBX1`, `1MBX9`, `1MBX2`, `1MBX4`, `1MBX6`, `1MBX8`) và dầm lớn (`1MBX3 / 1MBX5 / 1MBX7`).
  - Hình dạng thép & đai: T1/B1 nhận diện D07 (U móc 35D), tăng cường gối D06 (L neo 35D), đai ngoài D39, đai trong C-tie D24 (4 nhánh đứng + 2 nhánh ngang), thép giá D01, thép bên D01.
  - `build/test_xlam.ps1` + `build/test_v2_e2e.ps1`: **PASS 100%** (0 lỗi công thức trên 16 sheets xuất sạch).
- **Quy tắc phiên làm việc**:
  - Khi bắt đầu phiên trên bất kỳ máy nào: Tự động chạy `git pull origin main` (hoặc `clone` nếu máy mới) trước khi đọc `memory.md` và code; tra cứu chuẩn chung qua `zapp-brain query "<từ khóa>" --budget 1500` khi cần.
  - Sau mỗi phiên debug/sửa lỗi: Tự động chạy unit test, cập nhật `memory.md` + `docs/LESSONS_LEARNED.md` + `docs/ARCHITECTURE_DECISIONS.md`, đồng bộ về `$HOME/.zapp-brain/05-Apps-Knowledge/zofit/` qua `scripts/sync_to_brain.sh`, commit và push lên `https://github.com/magicxlll/zOfit.git`.
- **Kết nối `zapp-brain` (Ecosystem Knowledge Vault)**:
  - Đã gắn nối an toàn (non-destructive attach) vào `$HOME/.zapp-brain/05-Apps-Knowledge/zofit/` (`zofit-PROFILE.md`, `zofit-LESSONS.md`, `zofit-CASES.md`) với `scripts/sync_to_brain.sh`, giữ nguyên toàn bộ mã nguồn, Git hooks và pipeline build hiện có.
- **Lưu ý môi trường**:
  - Máy người dùng có Excel với `DecimalSeparator = ,` / `ThousandsSeparator = .` → đã xử lý chuẩn hóa bằng `CultureInfo.InvariantCulture` (C#) và `Replace(..., ",", ".")` (VBA).

---

## 3. Bản đồ Kho mã nguồn & Tài liệu Tham chiếu

### Tài liệu điều hành dự án
- `PROJECT_MEMORY.md` — Bộ nhớ nóng Tầng 1 chuẩn zApp (`<= 32 KB / 320 dòng`)
- `memory.md` — Bộ nhớ liên phiên (giữ đồng bộ tương thích ngược)
- `docs/spec.md` — Đặc tả kỹ thuật & nghiệp vụ đầy đủ cho Wave 1 (v2.0) & Wave 2 (v2.1)
- `docs/SPEC_V3_3_TO_V4_ROADMAP.md` — Đặc tả lộ trình ổn định nền tảng & mở rộng (`v3.3.0` → `v4.0.0`)
- `docs/LESSONS_LEARNED.md` — Danh sách bài học & RCA thu hoạch sang `zapp-brain`
- `docs/ARCHITECTURE_DECISIONS.md` — Các ADR & Reference Case kiến trúc thu hoạch sang `zapp-brain`
- `docs/project_memory_full.md` — Kho lịch sử đầy đủ Tầng 2 (`v1.0` → hiện tại)
- `docs/PROJECT_HANDOVER_AND_DEBUG_GUIDE.md` — Sổ tay bàn giao, debug, kiểm thử & phát hành
- `scripts/check_memory_health.py` — Cổng kiểm định sức khỏe Bộ nhớ 3 Tầng
- `scripts/update_knowledge_graph.sh` & `.graphifyignore` — Cập nhật đồ thị tri thức Graphify (`graphify-out/`)
- `scripts/sync_to_brain.sh` — Script đồng bộ tri thức `zOfit` về `$HOME/.zapp-brain/05-Apps-Knowledge/zofit/`
- `tasks/plan.md` — Kiến trúc, đồ thị phụ thuộc, kế hoạch 2 đợt & quản trị rủi ro
- `tasks/plan_v3_3_to_v4.md` — Kế hoạch triển khai chi tiết Wave 7–10 (21 tasks)
- `tasks/todo.md` — Bảng tracking tiến độ Wave 1–6 & Roadmap Wave 7–10

### Mã nguồn v2.2 Complete
- `engine/zOfit.Engine/`: `Program.cs`, `Models/IpcModels.cs`, `Generators/RcDetailGenerator.cs`, `Generators/BarShapeCatalog.cs`, `Generators/RebarBbsGenerator.cs`, `Generators/FinishingEngine.cs`, `Generators/InfraEngine.cs`, `Sync/SyncEngine.cs`, `Parsers/CadTextParser.cs`
- `engine/zOfit.Engine.Tests/`: `PingTests.cs`, `RcDetailGeneratorTests.cs`, `RebarBbsGeneratorTests.cs`, `SyncEngineTests.cs`, `CadTextParserTests.cs`, `FinishingAndInfraTests.cs`
- `installer/zOfit.Installer/`: `zOfit.Installer.csproj`, `Program.cs`, `InstallService.cs`, `MainForm.cs`
- `src/vba/` (Pure-ASCII): `modUnicode.bas`, `modRibbon.bas`, `modSettings.bas`, `modCatalog.bas`, `modTools.bas`, `modShapeDraw.bas`, `modRebarTKT.bas`, `modSteelShape.bas`, `modRebarSummary.bas`, `modEngineBridge.bas`, `modSpecSheet.bas`, `modQsData.bas`, `modRebarConfig.bas`, `modQsGenerator.bas`, `modCadParser.bas`, `modBoqLinker.bas`, `modFinishingData.bas`, `modInfraData.bas`, `clsShapeBtn.cls`, `frmSteelLookup_code.txt`, `frmBarShape_code.txt`, `frmBoqLinker_code.txt`, `ThisWorkbook_code.txt`
- `src/ribbon/customUI14.xml` — Ribbon UI v2.1
- `src/data/`: `catalog_rebar.csv`, `catalog_materials.csv`, `catalog_shapes.csv`, `i18n.csv`, `shapes_bmp/D01.bmp..D41.bmp`
- `build/`: `build_release.ps1`, `build_xlam.ps1`, `test_xlam.ps1`, `test_v2_e2e.ps1`, `test_golden_bhflex.ps1`, `inject_ribbon.py`, `extract_catalog.py`, `prepare_shape_bmps.ps1`
- `dist/`: `setup/zOfit_QS_Pro_Setup.exe`, `zOfit_QS_Pro.xlam`, `engine/zofit-engine.exe`

---

## 4. Các Quyết định Kiến trúc quan trọng (ADR Log)

| ID | Quyết định | Lý do |
|---|---|---|
| **ADR-01** | **Kiến trúc Lai (`.xlam` + `zofit-engine.exe` .NET 8)** | Tách logic phức tạp sang C# dễ test xUnit, chạy cực nhanh, giữ 100% trải nghiệm trong Excel. |
| **ADR-02** | **Giao tiếp JSON File IPC qua `%TEMP%\zofit_ipc\`** | Tránh lỗi COM registration / `regasm` / xung đột Excel 32-64 bit / quyền Admin. |
| **ADR-03** | **Đầu ra thuần công thức Excel 2007–365** | Gửi file `.xlsx` cho Sếp/CĐT audit 100% minh bạch không cần Add-in. |
| **ADR-04** | **1-Click Installer `.NET 8 WinForms` single-file compressed `.exe`** | Nhúng sẵn `.xlam` + `zofit-engine.exe` (`EnableCompressionInSingleFile` giảm xuống `102.16 MB`), không cần Python/.NET Runtime/Inno Setup. |
| **ADR-05** | **Tương thích `Linkcad` & Non-Destructive Sync** | Ô kích thước trên `QS_Data` luôn mở; `Sync` bám `ElementID` và bảo toàn 100% dòng `MANUAL`. |

---

## 5. Bài học kỹ thuật & Bẫy đã xử lý (KHÔNG lặp lại!)

1. **VBA Pure ASCII**: Mọi `.bas`/`.cls` phải thuần ASCII (script `build_xlam.ps1` tự kiểm tra byte > 127); tiêu đề UserForm dùng `SetFormCaptionU`.
2. **VBA giới hạn độ dài dòng (~1023 ký tự)**: Dòng code vượt ~1023 chars (như nối chuỗi JSON dài 1 dòng) làm VBE hỏng ngầm khi `SaveAs` → báo lỗi mù mờ `Document not saved.`. Luôn chia `s = s & ...` thành nhiều dòng ngắn!
3. **Build `.xlam` khi đã cài add-in vào `%APPDATA%`**: Phải đóng mọi workbook `*zOfit*` trước khi `Workbooks.Open` / `SaveAs` và build qua tên file tạm `_build_<guid>.xlam` rồi `Move-Item`.
4. **VBA JSON Parser & `Scripting.Dictionary` Case Sensitivity**: `CreateObject("Scripting.Dictionary")` mặc định `vbBinaryCompare`! Phải set **`dict.CompareMode = vbTextCompare`** và dùng `Sub ParseValueInto(ByRef outVal)` + `Set outVal = Nothing` để tránh lỗi `Object required` (424) / treo modal error dialog.
5. **Không bao giờ gọi `MsgBoxU` trong `ErrHandler` khi `showMsg = False`**: Excel chạy COM ẩn sẽ treo vĩnh viễn nếu bật MsgBox ẩn!
6. **Ribbon XML**: Bên trong `<menu>` **BẮT BUỘC dùng `<menuSeparator />`**, escape `&lt;`/`&gt;`.
7. **Đăng ký Excel Add-in Registry (`OPEN`) & PowerShell `WinExe`**: Registry `HKCU\...\Excel\Options` `OPEN*` dùng chuẩn `"zOfit_QS_Pro.xlam"` + Trusted Location `%APPDATA%\Microsoft\AddIns\`. Khi test `.exe` WinExe từ PowerShell phải dùng `Start-Process -Wait -PassThru` mới đợi đồng bộ và đọc đúng `ExitCode`.
8. **Locale dấu phẩy thập phân (`DecimalSeparator = ,`)**: Mọi JSON truyền qua engine dùng `InvariantCulture` (dấu chấm `.`) và công thức COM dùng chuẩn US-English.

---

## 6. Nhật ký Phiên làm việc (Session Log)

| Phiên | Ngày | Tóm tắt công việc đã hoàn thành | Kết quả / Verify |
|---|---|---|---|
| **S01** | 2026-11-19 | Hoàn thành v1.0 Phase 1 & Phase 2 (`QS_Settings`, 1.559 vật liệu, `TKT Pro` 5.000 dòng, 41 hình dạng BMP, Light Mode, Live Preview, Coupler, Cắt tối ưu 1D). | `zOfit_QS_Pro.xlam` v1.0 PASS |
| **S02** | 2026-11-19 | Phân tích 7 file Spec & file thực tế `BOM_BHFLEX...xlsx`. Tạo `docs/spec.md`, `tasks/plan.md`, `tasks/todo.md`, `memory.md`. Khởi chạy `/goal` triển khai Engine `.NET 8` (15/15 xUnit PASS), 8 VBA modules v2.1, `frmBoqLinker`, `zOfit.Installer`, `build_xlam.ps1` v2.1. | Engine 15/15 PASS; Installer compiled |
| **S03** | 2026-11-19..20 | Debug triệt để 4 lỗi COM/VBA/Installer: (1) dòng VBA >1023 ký tự, (2) JSON Parser `Set` + `CompareMode = vbTextCompare`, (3) `ErrHandler` modal hang khi `showMsg=False`, (4) nén single-file `.exe` (`219MB -> 102.16MB`) & Registry `OPEN` `"zOfit_QS_Pro.xlam"`. Chạy PASS toàn bộ suite kiểm thử + Golden BHFLEX + UIAutomation trên Excel thật. | **RELEASE v2.1 COMPLETE (21/21 Tasks PASS 100%)** |
| **S04** | 2026-11-20 | Nâng cấp lớn theo phản hồi test thực tế của User (**v2.2.0**): (1) Thiết lập BT Lót riêng theo từng loại cấu kiện (`SPEC_Lean_Ftg/Beam/Slab/Tank_Thk & _Ext`) + ghi đè từng cấu kiện trên `QS_Data!P:Q`; (2) Kiến trúc Master-Detail `QS_Data` (19 cột `A:S`) ↔ `QS_RebarConfig` (16 cột `A:P`) hỗ trợ Dầm (trên/dưới/giữa/gia cường gối-nhịp), Sàn (1-2 phương, 1-2 lớp, mũ+con kê), Vách (thanh đứng rải L, ngang rải H, đai C), Cột (nối sole `SPEC_Col_StaggerOffset`), đai thông minh + chèn thanh `CUSTOM` tự do + nút `frmBarShape` 41 hình thép trực quan ngay trên `QS_RebarConfig`; (3) Sửa ưu tiên `FindEngineExecutable()` dùng bản cạnh `.xlam` trước `%LOCALAPPDATA%`. | `dotnet test` **18/18 PASS**, `test_xlam` + `test_v2_e2e` (16 sheets, 0 lỗi) + `test_golden_bhflex` + `Setup.exe` (`102.18 MB`) PASS 100% |
| **S05** | 2026-11-20 | Thiết kế lại toàn diện bảng thép **`QS_RebarConfig` v3.0 (Transparent Parametric BBS)** học theo tinh hoa file `AAA_BOQ_CAL RC WORK_2026_V2.xlsx`: (1) Bố cục 3 vùng 39 cột `A..AM`: Vùng A link sống từ `QS_Data`, Vùng B tham số tường minh (`BarDir`, `DistDir`, `HookL <50 => xD`, `Bv`, `HookR`, `@1/@2`, `SL.m`, `L.m`, `±Pb`, `±Lth`), Vùng C công thức Excel 2007–365 live ngay trên dòng (`Left..Mid..Right`, `QT'Y bar`, `Lbar`, `Lap`, `Sum Len`, `Density`, `Rebar kg`), chia theo Block cấu kiện + `SUBTOTAL(9)` tổng từng Block & `AL2`; (2) Ánh xạ 1-1 toàn bộ 41 dáng thép `D01..D41` sang `TKT_*`; (3) Sửa bẫy VBA `Dim grpCol As New Collection` trong vòng lặp + mở rộng menu chèn nhanh (`Chèn Thanh Chính / Đai / CUSTOM`). | `dotnet test` **18/18 PASS**, `test_v2_e2e` (`PC1_Blk=231.94kg`, `GBX1=7`, `C1=5 Stagger=600mm`, `Custom D17 Lbar=1800mm`) + `test_golden_bhflex` + `Setup.exe` (`102.19 MB`) PASS 100% |
| **S06** | 2026-11-20 | Xây dựng **Bảng Vẽ & Nhập Thép Trực Quan (`RebarEditorForm` + `StructuralDiagramRenderer` + `RebarParamCalculator`)** trong `zOfit.Engine` (v3.1) + Tài liệu [HUONG_DAN_QS_REBARCONFIG.md](docs/HUONG_DAN_QS_REBARCONFIG.md): (1) Chuột phải bất kỳ cấu kiện nào trên `QS_Data` hoặc `QS_RebarConfig` (hoặc nút Ribbon `Nhập Thép (Hình vẽ)`) → mở Form đồ họa vẽ mặt bằng/mặt cắt cấu kiện kèm ghi chú thanh thép, tô sáng thanh đang chọn, nút thêm nhanh tiếng Việt theo vị trí, bảng chỉnh sửa không giới hạn & nạp lại chỉnh tiếp bất kỳ lúc nào; (2) Giải quyết bẫy `STARTUPINFO.wShowWindow = SW_HIDE` bằng `ShowWindow(Handle, 5 /*SW_SHOW*/)` trên `RebarEditorForm.Load` + giữ `<OutputType>Exe</OutputType>` đồng bộ CLI. | `dotnet test` **19/19 PASS**, UIAutomation `-WindowStyle Hidden` xác nhận Form `1240x770` + `test_xlam` + `test_v2_e2e` + `test_golden_bhflex` + `Setup.exe` (`137.02 MB`) PASS 100% |
| **S07** | 2026-11-21 | Triển khai tính năng **Quét Dầm AutoCAD MCP (3 bước)**: (1) Nâng cấp `StructuralDiagramRenderer` vẽ mặt cắt 3 vùng Gối Trái - Giữa Nhịp - Gối Phải kèm trắc diện dầm, chỉ số hàm lượng thép $\mu$, thể tích BT, diện tích ván khuôn, khối lượng thép sống; (2) Xây dựng `AutoCadMcpClient` (kết nối trực tiếp TCP 9877), bộ chuyển đổi TCVN3 sang Unicode `Tcvn3Converter`, parser bảng dầm `CadBeamSectionParser`, lệnh CLI `parse_beam_section` & `scan_cad_beam`; (3) Tích hợp Ribbon button `btnScanCadBeam`, `modRibbon.bas`, `modCadParser.ScanCadBeamSectionToSheet`, `modRebarConfig.AppendOrUpdateRebarBlock` ghi dữ liệu thuần công thức Excel vào `QS_Data` & `QS_RebarConfig`. Test live với AutoCAD trích xuất 6 dầm thành công. | `dotnet test` **21/21 PASS**, AutoCAD MCP Live scan 6 dầm (`1MBX1`, `1MBX9`,...), `test_xlam` + `test_v2_e2e` PASS 100% (0 lỗi), `Setup.exe` (`137.04 MB`) |
| **S08** | 2026-11-21 | Hoàn thiện nhận diện dầm đa lớp & đai phức hợp + Sao lưu Git & Thiết lập Rules đa máy: (1) Nâng cấp `CadBeamSectionParser.cs` chuẩn hóa hình dạng thép: T1/B1 dáng D07 (U móc 35D), tăng cường gối dáng D06 (L neo 35D), đai ngoài D39, đai lồng trong C-tie D24 (4 nhánh đứng + 2 nhánh ngang B,C,D), thép giá D01, thép bên D01; (2) Thu nhỏ ngưỡng phân nhóm dòng từ 250 xuống 50 đơn vị để tách biệt rõ hàng Thép Trên và Thép Dưới; (3) Loại bỏ fallback tự quét khi chưa chọn đối tượng CAD; (4) Nâng cấp đồ họa mặt cắt dầm trực quan (`StructuralDiagramRenderer.cs`) thể hiện 2 lớp thép gối và hệ đai đa nhánh; (5) Làm rõ cơ chế nhận diện CAD: 100% C# .NET 8 local offline, 0% AI / GPU / Cloud; (6) Khởi tạo Git repo, cấu hình `.gitignore` loại trừ file nặng >100MB, backup toàn bộ lên `https://github.com/magicxlll/zOfit.git`, tạo rules (`GEMINI.md`, `AGENTS.md`, `.agents/rules/git_sync_rules.md`) tự động pull khi mở phiên và push sau mỗi lần debug. | `dotnet test` **22/22 PASS**, `build_release.ps1` PASS 100%, Git push `main` thành công lên GitHub |
| **S09** | 2026-12-08 | Kết nối an toàn `zOfit` vào hệ sinh thái `zapp-brain` (`$HOME/.zapp-brain`) theo chế độ gắn nối (không chạy `zapp-init`): (1) Cài đặt `graphifyy` + đồng bộ `$HOME/.zapp-brain`, vá tương thích Windows (`msvcrt`/UTF-8/shims) cho CLI `zapp-brain` và đăng ký túi tri thức `05-Apps-Knowledge/zofit/`; (2) Khởi tạo `docs/LESSONS_LEARNED.md` (8 bài học từ Mục 5) & `docs/ARCHITECTURE_DECISIONS.md` (5 ADR + Case AutoCAD MCP v3.2.0); (3) Cập nhật `AGENTS.md`, `GEMINI.md` và `.agents/rules/git_sync_rules.md` tích hợp `zapp-brain query --budget 1500` và quy trình học ngược `--promote-global`; (4) Tạo `scripts/sync_to_brain.sh` & `.gitattributes` bảo toàn Git hooks/build hiện tại, harvest thành công sang `zapp-brain`. | `dotnet test` **22/22 PASS**, `validate_brain.py` PASS, `scripts/sync_to_brain.sh` harvest + idempotency PASS |
| **S10** | 2026-12-08 | Chuẩn hóa **Bộ nhớ 3 Tầng zApp** & **Đồ thị Tri thức Graphify**: (1) Tạo `PROJECT_MEMORY.md` (Tầng 1 `<= 32 KB / 320 dòng`, 5 BƯỚC trượt + 8 bài học nóng), `docs/project_memory_full.md`, `docs/PROJECT_HANDOVER_AND_DEBUG_GUIDE.md` và `scripts/check_memory_health.py`; (2) Thiết lập `.graphifyignore`, `scripts/update_knowledge_graph.sh`, bỏ qua `graphify-out/` trong `.gitignore` và dựng `graphify-out/graph.json`; (3) Cập nhật `AGENTS.md`, `GEMINI.md`, `.agents/rules/git_sync_rules.md` và `tasks/todo.md`. | `check_memory_health.py` PASS, `graphify query` OK, `dotnet test` **22/22 PASS**, `sync_to_brain.sh` PASS |
| **S11** | 2026-12-08 | Lập **Spec & Implementation Plan Lộ trình `v3.3.0` → `v4.0.0`** theo kỷ luật Foundation-First: kiểm toán codebase phát hiện đường dẫn cứng trong `build/*.ps1` và lệch phiên bản `2.1`/`2.1.0`; tạo `docs/SPEC_V3_3_TO_V4_ROADMAP.md` + `tasks/plan_v3_3_to_v4.md` (4 Waves / 21 Tasks: Wave 7 ổn định nền tảng làm cổng bắt buộc, Wave 8 MCP mở rộng, Wave 9 Code Signing & `MANUAL` toolkit, Wave 10 opt-in OTA + `ZAPP-ACT v2.0`); cập nhật `tasks/todo.md`, `PROJECT_MEMORY.md`, `docs/project_memory_full.md`, `memory.md`. | `check_memory_health.py` PASS, Graphify refreshed, `dotnet test` **22/22 PASS**, chờ duyệt triển khai Wave 7 |
| **S12** | 2026-12-08 | Triển khai **Wave 7 (`v3.3.0`) — Foundation Stabilization (`CP-7`)**: `VERSION` + `Directory.Build.props` SSOT, xóa sạch đường dẫn cứng khỏi `build/*.ps1` & `install_addin.bat`, tạo `CONSTRAINTS.md` + `build/verify_all.ps1`, gia cố `AutoCadMcpClient` + bổ sung xUnit tests, đồng bộ `docs/spec.md` & `docs/HUONG_DAN_QS_REBARCONFIG.md`, nâng cấp `build_release.ps1`. | `verify_all.ps1` + `build_release.ps1` (`CP-7`) PASS 100% |
| **S13** | 2026-12-08 | Triển khai **Wave 8 (`v3.4.0`) — AutoCAD MCP Expansion (`CP-8`)**: mở rộng `AutoCadMcpClient` đủ 5 RPC TCP `9877`, tách `CadTableGridExtractor`, thêm parser Cột/Móng/Vách-Sàn & `CadGeometryTakeoffService` (`LWPOLYLINE`/`HATCH`/`DIMENSION`/`INSERT`), tích hợp menu Ribbon `Quét CAD (MCP)` 5 chế độ (Pure-ASCII VBA). | `verify_all.ps1` + `build_release.ps1` (`CP-8`) PASS 100% |
| **S14** | 2026-12-08 | Triển khai **Wave 9 (`v3.5.0`) — Trusted Packaging & MANUAL DxRxC Toolkit (`CP-9`)**: tạo `build/sign_artifacts.ps1` (Authenticode SHA-256 + RFC3161), sinh `release-manifest.json` + `.sha256`, kiểm thử `install_addin.bat`, chuẩn hóa `docs/HUONG_DAN_MANUAL_DXRXC.md` & menu chèn nhanh 4 nhóm `MANUAL`. | `test_install_bat.ps1` + `build_release.ps1` (`CP-9`) PASS 100% |
| **S15** | 2026-12-08 | Triển khai **Wave 10 (`v4.0.0`, Opt-In) — Dual-Profile OTA & `ZAPP-ACT v2.0` (`CP-10`)**: `ZofitDistributionConfig`, `UpdateCheckService` fail-closed, `publish_ota_manifest.ps1`, `btnCheckUpdate`, và `ZappActivationClient` (Windows CNG `ECDSA P-256` + DPAPI `crypt32.dll` + `DerToP1363` 64-byte + offline lease 36h). | **63/63 xUnit** + Dual-Profile Build + `CP-10` PASS 100% |
| **S16** | 2026-12-08 | Triển khai **`v4.1.0` (`v5.0 M1–M2`) — Independent CAD Host (`2021–2027+`) & Unified MCP**: nghiên cứu Clean-Room `RESEARCH_ZOFIT_INDEPENDENT_MCP_V5.md`, `zOfit.Cad.Core`, `zOfit.CadHost.Acad` (`.bundle` `net48/net8/net10`, TCP `9879`), `zOfit.McpServer` (`11` tools), `StructuralCheckKernel`, `CustomXmlTraceStore`. | **71/71 xUnit** + Multi-Target Bundle + `build_release.ps1` PASS |
| **S17** | 2026-12-09 | Hoàn thiện **`v5.0.0` GA (`M3–M6 Complete`)**: trọn bộ Clean-Room Structural Detailing (`Beam SC01..10`, `Slab SL-01..26` + `SlabPlanRecognizer`, `Column COL-01..08`, `FoundationPile 51 scenarios`, `WallTank`, `Stair`, `GeneralNotes 35 SK_* + AutoFix`, `ShopCut1D`, `FinishingInfraCadFeed`, `PlotToPdf` = `74` actions), hợp nhất `McpProtocolRouter` (`zofit-engine --mcp`) & đóng gói `.bundle.zip` vào `zOfit_QS_Pro_Setup.exe`. | **81/81 xUnit** (Dual-Profile) + Multi-Target `.bundle` + Full `build_release.ps1` + Golden BHFLEX + UIAutomation PASS |
