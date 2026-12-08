# zOfit QS Pro — Architecture Decisions & Reference Cases (`docs/ARCHITECTURE_DECISIONS.md`)

> Tài liệu ghi nhận các quyết định kiến trúc (ADR) và case kỹ thuật đã kiểm chứng của **zOfit QS Pro**. Các mục `## ADR-NN:` và `### Case:` được `scripts/sync_to_brain.sh` đồng bộ tự động vào `$HOME/.zapp-brain/05-Apps-Knowledge/zofit/zofit-CASES.md`.

## ADR-01: Kiến trúc Lai (`.xlam` + `zofit-engine.exe` .NET 8)
- **Bối cảnh:** Logic bóc tách khối lượng, parser CAD TCVN3, sinh công thức 41 dáng thép và dựng đồ họa mặt cắt quá phức tạp nếu viết thuần VBA.
- **Quyết định:** Tách lớp giao diện & thao tác sheet sang Excel Add-in `.xlam` mỏng (Pure-ASCII VBA), còn toàn bộ logic tính toán, parser và WinForms/GDI+ đồ họa đặt trong `zofit-engine.exe` (.NET 8 Windows) dễ kiểm thử xUnit (`dotnet test`) và chạy tốc độ native.
- **Tệp tham chiếu:** `engine/zOfit.Engine/`, `engine/zOfit.Engine.Tests/`, `src/vba/modEngineBridge.bas`.

## ADR-02: Giao tiếp JSON File IPC qua `%TEMP%\zofit_ipc\`
- **Bối cảnh:** Giao tiếp trực tiếp VBA ↔ .NET qua COM Interop (`regasm`) hay bị chặn bởi xung đột Excel 32/64-bit và yêu cầu quyền Admin khi cài đặt.
- **Quyết định:** Dùng giao tiếp JSON File IPC trong `%TEMP%\zofit_ipc\` (`InvariantCulture`, UTF-8) kết hợp `WScript.Shell` / Process invocation.
- **Tệp tham chiếu:** `src/vba/modEngineBridge.bas`, `engine/zOfit.Engine/Models/IpcModels.cs`, `engine/zOfit.Engine/Program.cs`.

## ADR-03: Đầu ra 100% Công Thức Excel Sống Chuẩn 2007–365
- **Bối cảnh:** File `.xlsx` xuất cho Sếp / Chủ đầu tư (CĐT) cần mở kiểm tra công thức trực tiếp trên mọi phiên bản Excel mà không cần cài Add-in.
- **Quyết định:** Mọi bảng tính chi tiết (`*_Detail`), bảng thông số thép (`QS_RebarConfig`) và thống kê thép (`TKT_*`) phải dùng 100% công thức Excel sống tương thích Excel 2007–365; cấm dùng `LET`, `LAMBDA`, `XLOOKUP`, `IFS`, VBA UDF hoặc xuất số chết.
- **Tệp tham chiếu:** `engine/zOfit.Engine/Generators/RcDetailGenerator.cs`, `engine/zOfit.Engine/Generators/RebarBbsGenerator.cs`, `src/vba/modRebarConfig.bas`.

## ADR-04: 1-Click Installer `.NET 8 WinForms` Single-File Compressed `.exe`
- **Bối cảnh:** Người dùng QS cuối không có sẵn Python hay .NET Runtime và cần cài đặt / nâng cấp / gỡ cài đặt chỉ bằng 1 click hoặc `--silent`.
- **Quyết định:** Đóng gói `zOfit_QS_Pro_Setup.exe` bằng `.NET 8 WinForms` self-contained single-file compressed (`EnableCompressionInSingleFile`), nhúng sẵn `zOfit_QS_Pro.xlam` và `zofit-engine.exe` (xác thực SHA256 + ghi Registry `OPEN` + Trusted Location). Loại trừ file setup/engine > 100 MB khỏi Git theo `.gitignore` và biên dịch lại qua `build/build_release.ps1`.
- **Tệp tham chiếu:** `installer/zOfit.Installer/`, `build/build_release.ps1`, `.gitignore`.

## ADR-05: Tương Thích `Linkcad` & Non-Destructive Sync (`SyncEngine`)
- **Bối cảnh:** Kỹ sư QS thường đẩy số liệu hình học từ AutoCAD (`Linkcad`) hoặc chỉnh sửa/bổ sung dòng thủ công (`MANUAL`) trên bảng tính, không thể mất dữ liệu tay mỗi lần đồng bộ lại.
- **Quyết định:** Các ô kích thước `F..O` trên `QS_Data` luôn mở khóa tương thích `Linkcad`; `SyncEngine` đối chiếu theo `ElementID`, bảo toàn 100% dòng `MANUAL`, cập nhật đúng phần tử thay đổi và đánh dấu `[REMOVED]` thay vì xóa mù.
- **Tệp tham chiếu:** `src/vba/modQsData.bas`, `engine/zOfit.Engine/Sync/SyncEngine.cs`, `engine/zOfit.Engine.Tests/SyncEngineTests.cs`.

### Case: AutoCAD MCP Live Beam Section Parser & 3-Zone Blueprint Diagram (v3.2.0)
- **Bối cảnh:** Cần quét trực tiếp bảng/mặt cắt dầm đang mở trong AutoCAD (kể cả font TCVN3 cũ và dầm lớn nhiều lớp thép/đai phức hợp) hoàn toàn offline, không phụ thuộc AI đám mây, rồi đổ ra `QS_Data` + `QS_RebarConfig` + sơ đồ mặt cắt trực quan 3 vùng.
- **Quyết định:**
  1. **Local TCP MCP Client (`AutoCadMcpClient.cs`):** Kết nối cục bộ 100% qua TCP port `9877` lấy thực thể CAD do người dùng đang chọn (không fallback tự quét mù khi chưa chọn đối tượng).
  2. **TCVN3 Converter & Multi-Layer Beam Parser (`Tcvn3Converter.cs`, `CadBeamSectionParser.cs`):** Dịch TCVN3 sang Unicode, gom nhóm tọa độ với ngưỡng dòng `50` đơn vị để tách rõ lớp thép trên/dưới, chuẩn hóa hình dáng thép (`T1/B1 -> D07` U móc 35D, gia cường gối `-> D06` L neo 35D, đai ngoài `D39`, đai lồng C-tie `D24` đa nhánh đứng/ngang, thép giá/bên `D01`).
  3. **3-Zone Visual Diagram (`StructuralDiagramRenderer.cs` + `RebarEditorForm.cs`):** Vẽ mặt cắt dầm Gối Trái – Giữa Nhịp – Gối Phải bằng GDI+ kèm `ShowWindow(Handle, 5)` tránh bẫy `SW_HIDE` khi gọi từ Excel VBA, liên kết 2 chiều với nút Ribbon `btnScanCadBeam`.
- **Tệp tham chiếu:** `engine/zOfit.Engine/Parsers/CadBeamSectionParser.cs`, `engine/zOfit.Engine/Parsers/Tcvn3Converter.cs`, `engine/zOfit.Engine/UI/StructuralDiagramRenderer.cs`, `engine/zOfit.Engine/UI/RebarEditorForm.cs`, `src/vba/modCadParser.bas`.

## ADR-06: Single Source of Truth Versioning (`VERSION` + `Directory.Build.props`)
- **Bối cảnh:** Chuỗi phiên bản từng bị lặp cứng ở nhiều nơi (`Program.cs`, `InstallService.cs`, `MainForm.cs`, `modRibbon.bas`, `build_release.ps1`) gây lệch phiên bản khi nâng cấp (`2.1.0` vs `3.2.0`).
- **Quyết định:** Đặt tệp `VERSION` duy nhất ở thư mục gốc; `Directory.Build.props` tự động nạp vào toàn bộ dự án `.NET 8`, `build/build_xlam.ps1` sinh module `modVersion` cho VBA, `build/*.ps1` dùng `$PSScriptRoot` (0 đường dẫn cứng), và `scripts/check_memory_health.py` kiểm định đồng bộ với `PROJECT_MEMORY.md`.
- **Tệp tham chiếu:** `VERSION`, `Directory.Build.props`, `build/verify_all.ps1`, `build/build_xlam.ps1`, `scripts/check_memory_health.py`.

## ADR-07: Shared Coordinate-Grid Extractor & `ICadScheduleParser` cho AutoCAD MCP
- **Bối cảnh:** Mở rộng AutoCAD MCP từ Dầm sang Cột, Móng, Vách/Sàn và Đo hình học trực tiếp nếu mỗi parser tự viết lại logic chuẩn hóa TCVN3 và gom tọa độ X/Y sẽ gây trùng lặp và dễ lệch hành vi.
- **Quyết định:** Tách logic chuẩn hóa TCVN3, gom hàng theo Y (`GroupRowsByY`) và ánh xạ cột theo từ khóa (`DetectColumnAnchors`, `AssignRowToColumns`) sang `CadTableGridExtractor` + giao diện `ICadScheduleParser`; mở rộng `AutoCadMcpClient` đủ 5 RPC TCP `9877` (`get_drawing_info`, `get_selection`, `query_entities`, `inspect_entities`, `measure_and_takeoff`) nhưng luôn giữ nguyên tắc bắt buộc có selection từ người dùng (không fallback quét mù).
- **Tệp tham chiếu:** `engine/zOfit.Engine/Parsers/CadTableGridExtractor.cs`, `engine/zOfit.Engine/Parsers/AutoCadMcpClient.cs`, `engine/zOfit.Engine/Parsers/CadColumnScheduleParser.cs`, `engine/zOfit.Engine/Parsers/CadFootingScheduleParser.cs`, `engine/zOfit.Engine/Parsers/CadWallSlabParser.cs`, `engine/zOfit.Engine/Parsers/CadGeometryTakeoffService.cs`.

## ADR-08: Dual-Profile Packaging (`OfflineOnly` mặc định vs. `CommercialOptIn`)
- **Bối cảnh:** Sản phẩm cần chạy 100% độc lập không cần Internet ở công trường và máy nội bộ (`Security=s1`), đồng thời sẵn sàng phân phối thương mại có OTA an toàn và kích hoạt phần cứng theo chuẩn hệ sinh thái zApp (`ZAPP-ACT v2.0`, `app_id = "zofit"`).
- **Quyết định:**
  1. Mặc định biên dịch với hồ sơ `OfflineOnly` (`ZofitDistributionConfig.CurrentProfile`): `UpdateCheckService` và `ZappActivationClient` trả trạng thái offline ngay lập tức với **0** kết nối mạng.
  2. Chỉ khi biên dịch kèm `-p:ZofitDistributionProfile=CommercialOptIn` (`ZOFIT_COMMERCIAL_OPTIN`), `UpdateCheckService` mới bật kiểm tra 2 kênh (`version-debug.json` vs `version.json`, HTTPS allowlist `*.zit.io.vn`/`github.com`, bắt buộc SHA-256 64-hex, Anti-Loop SemVer), và `ZappActivationClient` dùng Windows CNG `ECDSA P-256` (không fallback software key), `crypt32.dll` DPAPI, `DerToP1363` 64-byte (`r_32 || s_32`), giới hạn offline lease `<= 36h` & Offline Signed Voucher.
- **Tệp tham chiếu:** `Directory.Build.props`, `engine/zOfit.Engine/Distribution/ZofitDistributionConfig.cs`, `engine/zOfit.Engine/Distribution/UpdateCheckService.cs`, `engine/zOfit.Engine/Distribution/ZappActivationClient.cs`, `build/publish_ota_manifest.ps1`.

## ADR-09: Multi-Target Autodesk `.bundle` Host (`net48` / `net8.0-windows` / `net10.0-windows`)
- **Bối cảnh:** AutoCAD thay đổi runtime theo thế hệ (`2021–2024` dùng `.NET Framework 4.8`, `2025–2026` dùng `.NET 8.0`, `2027+` dùng `.NET 10.0`), trong khi `zOfit` cần vận hành độc lập không phụ thuộc add-on bên thứ 3.
- **Quyết định:** Tách toàn bộ giao thức & kiểm tra kết cấu khỏi API AutoCAD thông qua `ICadHostAdapter` (`zOfit.Cad.Core` multi-target `net48;net8.0;net10.0`), và triển khai `zOfit.CadHost.Acad` tham chiếu gói `AutoCAD.NET` chính thức (`24.0.0`, `25.0.1`, `26.0.0` với `ExcludeAssets="runtime"`), đóng gói thành `dist/bundle/zOfit.CadHost.bundle` kèm `PackageContents.xml`.
- **Tệp tham chiếu:** `engine/zOfit.Cad.Core/`, `engine/zOfit.CadHost.Acad/`, `build/build_cad_bundle.ps1`, `build/install_cad_bundle.ps1`.

## ADR-10: Pure `.NET` CAD-Independent Structural & TCVN Kernel
- **Bối cảnh:** Gắn logic tính toán TCVN 5574:2018 vào `acdbmgd.dll` làm không thể chạy unit test tự động trên CI/CLI khi không mở AutoCAD.
- **Quyết định:** Toàn bộ thuật toán kiểm tra cấu tạo (`CheckBeam`, `CheckSlab`, `CheckColumn`, `CheckFoundation`) và thống kê dáng thép `D01..D41` nằm hoàn toàn trong `zOfit.Cad.Core` thuần C# (`StructuralCheckKernel`), chạy được ở mọi nơi kể cả headless MCP lẫn `dotnet test`.
- **Tệp tham chiếu:** `engine/zOfit.Cad.Core/StructuralCheckKernel.cs`, `engine/zOfit.Engine.Tests/StructuralCheckKernelTests.cs`.

## ADR-11: Code-First Self-Describing `ActionRegistry` (0% Doc-Drift)
- **Bối cảnh:** Tài liệu viết tay rời rạc dễ lệch so với danh sách action chạy thực tế.
- **Quyết định:** Mọi action CAD và QS/TCVN được đăng ký tập trung trong `ActionRegistry` kèm mô tả & schema rút gọn; lệnh `get_api_docs` (trên TCP) và `zofit_get_api_docs` (trên MCP) sinh trực tiếp từ `ActionRegistry`.
- **Tệp tham chiếu:** `engine/zOfit.Cad.Core/ActionRegistry.cs`, `engine/zOfit.Engine/Mcp/McpProtocolRouter.cs`.

## ADR-12: Bi-Directional Trace (`DWG NOD ZOFIT_* ↔ OOXML CustomXMLParts`) & Port Priority `9879 → 9877`
- **Bối cảnh:** Cần giữ khả năng chạy song song với plugin hiện hữu ở cổng `9877` trong giai đoạn chuyển tiếp, đồng thời liên kết bền vững giữa đối tượng CAD và dòng Excel sống.
- **Quyết định:** `zOfit.CadHost` mặc định lắng nghe loopback `127.0.0.1:9879` (có thể đổi sang `9877` qua `ZOFITMCP_PORT` / `ZOFIT_CAD_PORT`); `AutoCadMcpClient` tự dò `9879` trước rồi fallback về `9877`. DWG lưu trạng thái trong `NamedObjectsDictionary/ZOFIT_NOD_ROOT`, còn Excel `.xlsx/.xlsm` lưu liên kết `ElementId ↔ CadHandle` vô hình qua OOXML `CustomXMLParts`.
- **Tệp tham chiếu:** `engine/zOfit.Engine/Parsers/AutoCadMcpClient.cs`, `engine/zOfit.Engine/Sync/CustomXmlTraceStore.cs`, `engine/zOfit.CadHost.Acad/AutoCadHostAdapter.cs`.

## ADR-13: Clean-Room Structural Detailing Suite (M3–M5) & Unified Single-Installer Distribution (M6)
- **Bối cảnh:** Để hoạt động độc lập 100% không phụ thuộc bất kỳ add-on bên thứ 3 nào trong AutoCAD, `zOfit` vừa phải tự thực hiện đầy đủ các bài toán triển khai thép kết cấu, bóc tách CAD hoàn thiện/hạ tầng, in PDF và tối ưu cắt thép 1D, vừa phải cài đặt gọn chỉ bằng 1 file `.exe` duy nhất cho cả người dùng Excel, AutoCAD lẫn AI Agent MCP.
- **Quyết định:**
  1. Toàn bộ 11 engine triển khai kết cấu & bóc tách CAD (`DraftingPrimitivesHelper`, `ShopCut1DEngine`, `BeamDetailingEngine`, `SlabPlanRecognizer`, `SlabDetailingEngine`, `ColumnDetailingEngine`, `FoundationPileDetailingEngine`, `WallTankDetailingEngine`, `StairDetailingEngine`, `GeneralNotesEngine`, `FinishingInfraCadFeed`) viết thuần C# trong `zOfit.Cad.Core/Structural/` chạy qua interface `ICadHostAdapter` (multi-target `net48;net8.0;net10.0`), lưu vết trong DWG `NOD` (`BEAM_`, `SLAB_`, `COL_`, `FTG_`, `WALL_`, `STAIR_`, `GNOTE_`) để hỗ trợ vẽ lại tại chỗ (in-place redraw).
  2. Hợp nhất router MCP về `ZOfit.Engine.Mcp.McpProtocolRouter` dùng chung cho `zofit-engine.exe --mcp`, `zofit-mcp.exe` và sinh shim `zofit-mcp.cmd`.
  3. Đóng gói `zOfit.CadHost.bundle.zip` nhúng trực tiếp làm EmbeddedResource trong `zOfit_QS_Pro_Setup.exe`, tự động giải nén vào `%APPDATA%\Autodesk\ApplicationPlugins\zOfit.CadHost.bundle` kèm xử lý an toàn trường hợp AutoCAD đang khóa DLL.
- **Tệp tham chiếu:** `engine/zOfit.Cad.Core/Structural/`, `engine/zOfit.Engine/Mcp/McpProtocolRouter.cs`, `build/build_cad_bundle.ps1`, `installer/zOfit.Installer/InstallService.cs`.
