# Nghiên cứu Clean-Room AutoCAD 2027 MCP & Kiến trúc `zOfit Independent CAD + Excel MCP Platform (v5.0)`

> **Phương pháp luận:** Kết hợp **Craft Anything (`storytold/craft-anything`)** (Evidence-First Investigation: *Brief → Hypotheses → Verified Findings → Unknowns*) và **REA (`morluto/rea`)** (Structured Protocol & Surface Mapping) ở **chế độ Phòng sạch (Clean-Room Black-Box 100%)**.  
> **Đối tượng quan sát:** Bridge AutoCAD 2027 đang chạy cục bộ tại `127.0.0.1:9877` (`Ht.Structural AutoCAD / ZWCAD MCP Bridge`).  
> **Trạng thái bản vẽ kiểm chứng:** `Drawing2.dwg` · `modelEntityCount = 0` (toàn bộ phép dò chỉ sử dụng lệnh đọc/tính toán thuần, không vẽ hay sửa bản vẽ).

---

## 1. Clean-Room Charter & Brief (`craft-anything`)

### 1.1 Mục tiêu Chiến lược
Hiện tại [AutoCadMcpClient.cs](../engine/zOfit.Engine/Parsers/AutoCadMcpClient.cs) của `zOfit QS Pro` đang kết nối vào cổng `127.0.0.1:9877` do add-on thương mại bên thứ 3 (`HtStructural`, giấy phép theo năm) cung cấp. Nếu add-on hết hạn hoặc người dùng dùng máy chỉ cài AutoCAD thuần / ZWCAD, toàn bộ tính năng **`Quét CAD (MCP)`** sẽ ngừng hoạt động.

Mục tiêu của tài liệu này là:
1. Nghiên cứu thấu đáo kiến trúc, giao thức, năng lực và các khoảng trống của hệ MCP trên cổng `9877` bằng quan sát hành vi hộp đen sạch.
2. Đề xuất thiết kế hoàn chỉnh **`zOfit Independent CAD + Excel MCP Platform (v5.0)`** — mã nguồn **100% clean-room thuộc sở hữu `zOfit`**, chạy độc lập hoàn toàn trên AutoCAD `2021–2027` & ZWCAD, tái tạo đủ các năng lực cốt lõi của `HtStructural` và mở rộng thêm các thế mạnh riêng của `zOfit` (Excel công thức sống 2007–365, BOQ Linker, `MANUAL DxRxC`, Tối ưu cắt 1D & Visual QS Audit).

### 1.2 Ranh giới Clean-Room Bắt buộc
- **Không** đọc, dịch ngược, disassemble hay can thiệp vào tệp nhị phân hoặc cơ chế bản quyền của `HtStructural`.
- Mọi kết luận về `HtStructural` chỉ dựa trên:
  1. Phản hồi JSON trực tiếp từ `127.0.0.1:9877` thông qua 8 công cụ MCP công khai (`autocad_*`).
  2. Tài liệu công khai về **Autodesk ObjectARX Managed SDK** (.NET `net48` / `net8.0-windows` / `net10.0-windows`) và tiêu chuẩn kỹ thuật Việt Nam (`TCVN 5574:2018`, `TCVN 5575:2024`, `TCVN 13711:2023`, `QCVN 2026`).

---

## 2. `craft-anything` Evidence Ledger (Sổ Chứng Cứ Thực Nghiệm)

### 2.1 Giao thức & Bề mặt Công cụ (Protocol Surface Mapping)

| Thành phần | Quan sát thực nghiệm | Ý nghĩa kiến trúc |
| :--- | :--- | :--- |
| **Tên Server & Port** | `Ht.Structural AutoCAD / ZWCAD MCP Bridge` · TCP `127.0.0.1:9877` | Bridge 2 lớp: Thin `stdio` MCP Adapter bên ngoài gọi In-Process `.NET` Plugin bên trong AutoCAD/ZWCAD qua Local TCP JSON-RPC. |
| **8 MCP Tools** | `autocad_get_drawing_info`, `autocad_get_selection`, `autocad_query_entities`, `autocad_inspect_entities`, `autocad_measure_and_takeoff`, `autocad_execute_action`, `autocad_batch_execute`, `autocad_get_api_docs` | Áp dụng **Tool Surface Compression**: thay vì khai báo 70+ MCP tool làm loãng context AI, toàn bộ lệnh thực thi được dồn qua `execute_action` và `batch_execute` + 1 tool `get_api_docs` tự mô tả schema. |
| **60 Documented Actions** | `autocad_get_api_docs` liệt kê chính xác 60 action (Primitives, Transforms, Drafting/TitleBlock/PDF, Beam, Slab, Stair, General Notes) kèm `drafting_workflow` 4 bước. | Chuẩn hóa phối hợp AI: `setup_drawing_standard` → `insert_title_block` → `draw_* / detail_*` → `plot_to_pdf`. |
| **15+ Runtime-Discovered Actions** | Dò trực tiếp phát hiện hàng loạt action chạy thật nhưng chưa có trong `get_api_docs`: `list_beam_scenarios`, `list_foundation_scenarios`, `list_columns`, `get_column`, `list_foundations`, `get_foundation`, `check_foundation`, `list_walls`, `get_wall`... | Cho thấy hệ thống phát triển nhanh và tài liệu `get_api_docs` được viết tay rời rạc, dẫn tới **doc-drift** (tài liệu trễ hơn code). |

### 2.2 Kiểm chứng Ngẫu nhiên & Mô hình Kịch bản (`Observed Behavior`)

1. **Động cơ Dầm (`check_beam`):**
   - Thử 1 (`D1`, `300x600`, 2 nhịp `6.0m + 7.2m`): sinh 11 số hiệu thanh (`HT00`, `HT11`, `HT21`, `HT51`, `HT57`), `concreteM3 = 2.268`, `formworkM2 = 15.88`, `totalWeight = 373.02 kg`, `steelRatioKgM3 = 164.5`.
   - Thử 2 (`D_LONG`, `400x800`, 2 nhịp `9.0m + 9.0m`, `sideBars = 4d14`): tự phát hiện `b = 400 >= 400 mm` để sinh cảnh báo `[Info - TCVN_STIRRUP_LEGS]` yêu cầu đai `>= 4 nhánh`, tự bổ sung cả đai ngoài `HT51` (`130` đai) lẫn đai C-tie `HT57` (`88` đai) + thép giá `HT00` `L = 18450 mm`.
   - Thử 3 (`D_ERR`, `200x400`, `stirrups = d6a300`, `length = 13000`): bắt đúng cảnh báo `[Warning - TCVN_STIRRUP_MAX]` (`300 mm > 178 mm`).
2. **Động cơ Sàn (`check_slab`):**
   - Thử 1 (`S_TEST`, `7000x6000x100`, lỗ mở `600x800`): tự trừ diện tích lỗ `0.48 m²`, chia **25 vùng / 354 thanh / 12 số hiệu** (có thép viền + chéo 45°), xuất `concreteByThicknessM3` & `steelByDiaKg`, và phát cảnh báo `[W04]` độ mảnh `L/h = 60.0 > 32`.
   - Thử 2 (`S_FLAT`, 2 ô liền kề `FS1 7200x7200x220` + `BC1 1800x7200x150` công xôn): đồng thời phát `[W04]` (`L/h = 32.7 > 32`) và `[W14]` (cảnh báo 2 ô lệch chiều dày `220 vs 150 mm` đang để chế độ `Auto`), tách riêng thể tích bê tông (`150: 1.944 m³`, `220: 11.4048 m³`) và 2 nhóm chân chó `HT21`.
   - Thử 3 (`S_ERR`, `h = 80`, `a = 300`): phát đủ 4 cảnh báo `[W02]` (`TCVN 5574:2018 §10.3.8`, giới hạn `min(200; 1.5*h) = 120 mm`) + 1 cảnh báo `[W04]`.
3. **Ngân hàng 87 Kịch bản Chuẩn + 35 Sơ đồ Cấu tạo `SK_*`:**
   - **10 kịch bản Dầm (`SC01..SC10`):** dầm dài 26.4m nhiều lớp, công xôn 2 đầu, giật cấp WC cổ chai 1:6, đỡ dầm phụ + vai bò 45°, dầm biên 4–6 nhánh, lỗ MEP xuyên bụng (`D200`/`400x200`), gộp dầm toàn tầng + dàn trang A3/A1, các góc hook `0°/90°/135°/180°/U-cap`.
   - **26 kịch bản Sàn (`SL-01..SL-26`):** 1–2 phương, tự gộp 2 đầu mũ `< 500 mm`, khác chiều dày/bước thép, công xôn neo `>= 1.5*Lc` hoặc kẹp mép `HT29`, sàn âm uốn cổ chai `HT26`, lỗ mở 3 ngưỡng (`<= 300`, trung bình viền + 45°, lớn có dầm bo), đa giác vát/lõm chữ U, tường xây trực tiếp trên sàn, sàn phẳng + drop panel + chống chọc thủng, sàn dày `>= 300 mm` lưới giữa, mái dốc `1/cos`, cắt nối so le 50% `<= 11.7 m`, nhập `As` từ SAFE/ETABS.
   - **51 kịch bản Móng & Cọc (`MD/DC/MB/CP`):** Móng đơn phẳng/vát/bậc/lệch tâm/móng đôi (`MD-01..10`); Đài 1–9 cọc/tam giác/lục giác/lệch tâm (`DC-01..12`); Móng băng giao T/+/L/dưới tường gạch-BTCT (`MB-01..12`); Cọc vuông KCS/A1, cọc khoan nhồi `D600..D1200` (cắt giảm 50% mũi + ống siêu âm/lõi), cọc ly tâm PHC `D400..D600` (`CP-01..18`).
   - **5 Preset Ghi chú chung & 35 Sơ đồ `SK_*`:** `TownhouseVilla`, `HighRiseSeismic`, `IndustrialRc`, `PebSteelFactory`, `DeepBasement`; song ngữ Anh/Việt; chuẩn thép `Tcvn5575_2024` / `UsAisc360_22`; kháng chấn `Dcl/Dcm/Dch`; kèm kiểm toán `audit_general_notes_standards` (`autoFix`).
4. **Cơ chế Persistence qua Named Object Dictionary (`NOD`):**
   - Các đối tượng triển khai lưu bản ghi JSON cấu trúc trực tiếp trong DWG NOD (`SLAB_*`, `GNOTE_*`, Beam/Col/Ftg/Wall/Stair) → sửa thông số sẽ vẽ lại đúng tọa độ và giữ ổn định số hiệu thanh.

### 2.3 Bảng Kiểm chứng Giả thuyết & Khoảng mờ (`Hypotheses` & `Unknowns`)

| Mã | Giả thuyết / Câu hỏi | Kết quả | Cách `zOfit v5.0` xử lý |
| :-: | :--- | :---: | :--- |
| **H1** | Server dùng In-Process `.NET` + TCP JSON-RPC trên `9877` với Tool Compression | **Xác nhận** | Tách 2 module sạch: `zOfit.CadHost` (In-Process `.NET`) & `zOfit.McpServer` (8–10 tool MCP). |
| **H2** | Tài liệu `get_api_docs` bao phủ toàn bộ action hiện có | **Bác bỏ** (`15+` action bị thiếu) | Sinh `zofit_get_api_docs` **tự động từ `ActionRegistry`/Reflection** → **0% doc-drift**. |
| **H3** | Đã có module Móng/Cột/Vách/Cọc đầy đủ ở runtime | **Xác nhận** (`51` scenario Móng/Cọc, `list/get_column/wall`) | Hỗ trợ đầy đủ cả 5 nhóm Kết cấu + Tường/Bể + Thang ngay trong `zOfit.StructuralKernel`. |
| **U1** | Schema chính xác của `detail_column`, `detail_foundation`, `detail_wall`, `check_foundation` | **Unknown** (cần truyền đủ trường nội bộ) | `zOfit` tự định nghĩa schema JSON thống nhất mở rộng từ `IpcModels.cs` hiện có (`ElementDataDto` + `RebarConfigRowDto`). |
| **U2** | Xung đột khi kỹ sư sửa tay nét CAD đã vẽ bởi `detail_*` rồi gọi vẽ lại | **Unknown** (chưa vẽ lên `Drawing2.dwg`) | Áp dụng triết lý **Non-Destructive Sync** từ Excel sang CAD: giữ tag/layer `ZOFIT_MANUAL` trên CAD không bị xóa khi re-draw. |
| **U3** | Độ trễ thực tế của `recognize_slab_plan` trên bản vẽ nhà xưởng >50.000 entity | **Unknown** | Thiết kế bộ lọc R-Tree / Spatial Grid + Window/Layer filter bắt buộc trong `zOfit.CadHost`. |

---

## 3. Đánh giá Sức mạnh & Điểm yếu của `HtStructural MCP`

| Khía cạnh | Đánh giá | Phân tích chi tiết |
| :--- | :---: | :--- |
| **Kỹ nghệ Kết cấu CAD & Tiêu chuẩn TCVN** | **9.5 / 10** | Có chiều sâu thực chiến Việt Nam rất cao (87 kịch bản + 35 sơ đồ `SK_*`), hiểu cặn kẽ giật cấp cổ chai, cắt nối 11.7m, cốt đai đa nhánh, lỗ mở 3 ngưỡng, và tự kiểm tra TCVN `5574:2018`. |
| **Thiết kế Giao diện AI (Tool Compression & Batch)** | **9.0 / 10** | Mô hình 8 MCP tool + `batch_execute` + `drafting_workflow` giúp AI agent ít tốn token, không bị "rối chọn nhầm tool", thao tác CAD cực nhanh. |
| **Đồng bộ Tài liệu vs. Runtime** | **6.0 / 10** | Có độ trễ giữa tính năng thực tế (`list_foundation_scenarios`, `list_columns`...) và JSON trả về từ `autocad_get_api_docs`. |
| **Nghiệp vụ QS, Excel Sống & Chủ đầu tư** | **2.0 / 10** | Chỉ xuất bảng thống kê/bản vẽ CAD; **không** sinh sheet Excel công thức sống 2007–365, **không** có Finishing (`QS_DoorWin`/`QS_Rooms`), Infra (`QS_Infra`), Map-Link BOQ hay bảo toàn `MANUAL DxRxC`. |
| **Độc lập Thương mại** | **0 / 10** | Ràng buộc hoàn toàn với giấy phép add-on 1 năm của bên thứ 3; nếu ngừng gia hạn, cầu MCP `9877` không còn khả dụng. |

---

## 4. Kiến trúc `zOfit Independent CAD + Excel MCP Platform (v5.0)`

Để `zOfit QS Pro` **độc lập 100% vĩnh viễn**, kế thừa trọn vẹn những điểm tinh hoa nhất của mô hình MCP trên nhưng vẫn giữ nguyên bất biến sản phẩm ([CONSTRAINTS.md](../CONSTRAINTS.md)), kiến trúc v5.0 gồm **4 tầng tách rời rõ ràng**:

```mermaid
flowchart TD
    AI["AI Agents (Antigravity / Claude / Codex / zOfit UI)"] <-->|stdio JSON-RPC: 10 MCP Tools| MCP["Layer 4: zOfit.McpServer<br/>(Unified Router + Reflection get_api_docs)"]
    EXCEL["Microsoft Excel<br/>(zOfit_QS_Pro.xlam Pure-ASCII VBA)"] <-->|Named Pipe / TCP 9878 / File IPC| EXHOST["Layer 3: zOfit.ExcelHost + Sync<br/>(ROT COM STA + CustomXMLParts Trace)"]
    CAD["AutoCAD 2021-2027 & ZWCAD<br/>(.bundle PackageContents.xml)"] <-->|In-Process Transaction + NOD ZOFIT_*| CADHOST["Layer 1: zOfit.CadHost.*<br/>(TCP 9879 JSON-RPC Server)"]
    MCP <-->|TCP 9878| EXHOST
    MCP <-->|TCP 9879 / compat 9877| CADHOST
    KERNEL["Layer 2: zOfit.StructuralKernel<br/>(Pure C# .NET 8/10 · D01..D41 · TCVN 5574/5575)"] --> EXHOST
    KERNEL --> CADHOST
```

### 4.1 Tầng 1 — `zOfit.CadHost.*`: Multi-Target CAD Plugin (`.bundle`)
Dựa trên lộ trình thay đổi runtime thực tế của Autodesk:
- **`net48`**: AutoCAD `2021–2024` & ZWCAD.
- **`net8.0-windows`**: AutoCAD `2025–2026`.
- **`net10.0-windows`**: AutoCAD `2027`.

Giải pháp kỹ thuật:
1. Tách giao diện phần lõi giao thức khỏi CAD API qua **`ICadHostAdapter`**: chỉ một lớp mỏng trong `zOfit.CadHost.Acad` / `zOfit.CadHost.Zwcad` tham chiếu `accoremgd.dll`, `acdbmgd.dll`, `acmgd.dll` với `<Private>False</Private>` (`UseWindowsForms` / WPF chỉ bật khi cần).
2. Đóng gói theo chuẩn **Autodesk ApplicationPlugins `.bundle`** (`PackageContents.xml` khai báo `<RuntimeRequirements SeriesMin="R24.0" SeriesMax="R26.0" .../>`) đặt vào `%ProgramData%\Autodesk\ApplicationPlugins\zOfit.CadHost.bundle\` (và `%AppData%` khi không có quyền Admin) → AutoCAD/ZWCAD tự nạp plugin **không cần đăng ký Registry phức tạp**.
3. Chạy Local TCP Server cổng **`9879`** (hỗ trợ tùy chọn lắng nghe cổng **`9877`** tương thích ngược khi tắt plugin bên thứ 3), hoàn toàn `OfflineOnly` 100%, không phụ thuộc mạng hay AI đám mây.

### 4.2 Tầng 2 — `zOfit.StructuralKernel`: Động cơ Kết cấu & QS Thuần `.NET`
Toàn bộ logic kỹ thuật (tính hình học thép, cắt nối, kiểm tra tiêu chuẩn, tạo bản vẽ DXF/Canvas/Vector primitives và sinh dòng `QS_RebarConfig`) nằm trong library thuần C# **không phụ thuộc `acdbmgd.dll`**. Nhờ vậy:
- **100% testable bằng `dotnet test`** (hàng trăm Golden Scenario tests chạy trong vài trăm mili-giây không cần mở AutoCAD).
- Thống nhất trực tiếp với hệ **`D01..D41`** ([BarShapeCatalog.cs](../engine/zOfit.Engine/Generators/BarShapeCatalog.cs)) và **`SPEC_*`** của `QS_Spec`, hỗ trợ đầy đủ 9 phân hệ:
  1. **Beam Engine:** Dầm liên tục đa nhịp, giật cấp cổ chai, đổi tiết diện, công xôn 2 đầu, đỡ dầm phụ (đai treo + vai bò 45°), dầm biên 4–6 nhánh đai, lỗ mở MEP, gộp dầm tương đồng.
  2. **Slab Engine & `SlabPlanRecognizer`:** Sàn 1–2 phương, sàn phẳng/nấm đầu cột/chống chọc thủng, lỗ mở 3 ngưỡng (`<= 300`, viền + 45°, dầm bo), đa giác vát/lõm (`PolygonClipper`), sàn âm/dốc `1/cos`, nhận diện từ tập `LINE`/`LWPOLYLINE`/`TEXT` có lọc không gian (Spatial Grid).
  3. **Column Engine:** Cột chữ nhật/tròn, nối so le/tầng, cổ chai đổi tiết diện (`<= 1:6`), thép chờ từ móng, đai kháng chấn 135°.
  4. **Foundation & Pile Engine:** Móng đơn phẳng/vát/bậc/lệch tâm/móng đôi; Đài 1–9 cọc/tam giác/lục giác; Móng băng giao `T`/`+`/`L`; Cọc vuông (`KCS`/`A1`), Cọc khoan nhồi (cắt giảm mũi + ống siêu âm/lõi), Cọc PHC (`D400..D600` + nhồi lõi).
  5. **Wall & Tank Engine:** Vách chịu lực giao `T`/`L`, lỗ mở vách, thành bể 2 mặt + vát góc + băng cản nước PVC.
  6. **Stair Engine:** Cầu thang 1–3 vế, cắt chéo thép góc lõm bản thang – chiếu nghỉ, thép chờ cấy/neo.
  7. **General Notes & 35 Sketches (`SK_*`):** Sinh bảng Ghi chú chung song ngữ Anh/Việt theo `TCVN 5574:2018`, `TCVN 5575:2024`, `TCVN 13711:2023`, `QCVN 2026` + kiểm toán tự sửa `autoFix`.
  8. **Shop Cut 1D & Coupler Engine:** Tối ưu cắt thanh thép `11.7m` / `12m` (vốn đã có ở TKT Pro v1.0) + nối Coupler theo `SPEC_CouplerMinD`, đồng bộ cả lên bảng Excel lẫn bản vẽ Shop Drawing CAD.
  9. **Drafting & PDF Plotter Engine:** Khung tên TCVN, trục định vị (`bubble`, 2 lớp dim), mặt cắt/mặt đứng, bảng thống kê thép + `PlotToPdf` hàng loạt.

### 4.3 Tầng 3 — `zOfit.ExcelHost` & Đồng bộ Vết 2 Chiều (`DWG NOD ↔ Excel CustomXMLParts`)
- Nâng cấp `zofit-engine.exe` thêm chế độ `--serve --port 9878` (giữ nguyên JSON File IPC `%TEMP%\zofit_ipc\` làm fallback an toàn 100% tương thích ngược).
- Kết nối Microsoft Excel đang mở thông qua Running Object Table (`ROT`) trên STA thread riêng.
- **Lưu vết 2 chiều chuẩn công nghiệp:**
  - Trên **AutoCAD DWG**: lưu trạng thái đối tượng kết cấu trong **NOD (`ZOFIT_STRUCT_*`)** kèm `CadHandle` + hash tham số.
  - Trên **Excel `.xlsx` / `.xlsm`**: lưu bản đồ liên kết (`ElementId ↔ CadHandle ↔ NodId ↔ LastSyncedHash`) trong **OOXML `CustomXMLParts`** — hoàn toàn **vô hình với CĐT**, giữ nguyên 100% **công thức Excel sống 2007–365** (`=PRODUCT`, `INDEX/MATCH`, `SUMIFS`, `SUBTOTAL(9)`) và bảo toàn tuyệt đối dòng `MANUAL`.

### 4.4 Tầng 4 — `zOfit.McpServer` (10 MCP Tools Nén Bề Mặt, 0% Doc-Drift)
Thiết kế tiến hóa từ mô hình 8 tools của `HtStructural` thành **10 MCP tools hợp nhất cả CAD & Excel**:

| Nhóm Tool | Tên MCP Tool | Vai trò chính |
| :--- | :--- | :--- |
| **CAD Read** (3) | `zofit_cad_info`, `zofit_cad_query`, `zofit_cad_takeoff` | Đọc cấu trúc DWG/ZWCAD, lọc entity (Layer/Type/Text/Block/Window), Inspect đỉnh/chiều dài/diện tích & Takeoff. |
| **Excel & QS Read** (3) | `zofit_excel_info`, `zofit_excel_query`, `zofit_qs_audit` | Đọc sheet `QS_Spec`, `QS_Data`, `QS_RebarConfig`, BOQ; kiểm tra công thức lỗi (`#REF!`, `#NAME?`) & kiểm toán hàm lượng thép/BT/VK + TCVN `5574:2018`. |
| **Bi-Dir Sync** (1) | `zofit_sync_cad_excel` | Đồng bộ không phá hủy `CAD NOD ↔ QS_Data ↔ *_Detail/TKT_*`, tô màu/zoom đối tượng CAD từ dòng Excel (`Visual QS Audit`). |
| **Execution** (2) | `zofit_execute_action`, `zofit_batch_execute` | Gọi toàn bộ 65+ action dựng hình CAD, kết cấu, bảng tính Excel, BOQ Linker và xuất PDF hàng loạt trong 1 transaction. |
| **Self-Docs** (1) | `zofit_get_api_docs` | **Sinh tự động bằng Reflection từ `ActionRegistry` + Attribute schema** → bảo đảm tài liệu và runtime luôn khớp 100%, **0% doc-drift**. |

---

## 5. Đối chiếu Tính năng: Đạt 100% Tương đương `HtStructural` + 8 Năng lực Vượt trội của `zOfit`

### 5.1 Ma trận Đối chiếu Tính năng Đầy đủ

| Nhóm chức năng | Phía `HtStructural MCP` | Trong `zOfit Independent MCP v5.0` | Giá trị gia tăng của `zOfit` |
| :--- | :--- | :--- | :--- |
| **CAD Read / Query / Takeoff** | 5 tool đọc TCP `9877` | `zofit_cad_info/query/takeoff` trên `zOfit.CadHost` | Loại bỏ 100% phụ thuộc bản quyền bên thứ 3; chuẩn hóa sẵn TCVN3 → Unicode ngay tại nguồn. |
| **Primitives & Transforms** | `draw_line/pline/rect/circle/arc/ellipse/spline/hatch/text/mtext/dim/leader/table`, `move/copy/rotate/scale/mirror/offset/array`, layer/block | Đầy đủ `100%` action tương đương qua `zofit_execute_action` & `zofit_batch_execute` | Cho phép AI hoặc Excel đẩy thẳng bảng `TKT_*` & sơ đồ cắt 1D sang CAD không cần viết lại. |
| **Drafting, Title Block & PDF** | `setup_drawing_standard`, `inspect_template`, `insert_title_block`, `draw_grid_axes`, `plot_to_pdf`, level/section/break/notes | Đầy đủ `100%` + bộ layer chuẩn TCVN & `PlotToPdf` nhiều khung tên | Tự đọc đường dẫn template bản vẽ chuẩn của công ty từ `QS_Spec` nếu người dùng có sẵn. |
| **Dầm (`Beam`)** | `detail_beam`, `check_beam`, `SC01..SC10` | `BeamEngine` trong `zOfit.StructuralKernel` + ánh xạ `D01..D41` | Khi `check_beam`/`detail_beam` chạy xong → sinh đồng thời nét CAD + dòng `QS_Data` & `QS_RebarConfig` công thức sống. |
| **Sàn (`Slab` & Plan Rec)** | `detail_slab`, `check_slab`, `recognize_slab_plan`, `SL-01..SL-26` | `SlabEngine` + `SlabPlanRecognizer` (`26+` Golden Scenarios) | Kết nối trực tiếp diện tích/lỗ mở nhận diện được sang bóc bê tông, ván khuôn, xoa nền & cắt khe co giãn `QS_Data`. |
| **Móng, Cột, Vách, Thang** | `detail/list/get` Column/Foundation/Wall/Stair + `51` kịch bản `MD/DC/MB/CP` | Đầy đủ `ColumnEngine`, `FoundationPileEngine`, `WallTankEngine`, `StairEngine` | Bổ sung tính sẵn **bê tông lót (`SPEC_Lean_*`)**, **đào đất taluy (`SPEC_Exc_SlopeK`)**, **đắp đất** vào chuỗi bóc QS. |
| **Ghi chú chung & TCVN Audit** | `generate/audit/update_general_notes` + 5 presets + `35` `SK_*` | `GeneralNotesEngine` + `StandardsAuditor` + 35 `SK_*` | Đồng bộ tham số mác bê tông, mác thép, lớp bảo vệ từ bảng Ghi chú chung CAD sang `QS_Spec` (`SPEC_*`) chỉ 1 click. |

### 5.2 8 Siêu năng lực Độc quyền chỉ có ở `zOfit v5.0`
1. **Xuất 100% Công thức Excel sống 2007–365 (`*_Detail`, `TKT_*`, `TH_Thep_ToanCT`)** gửi Sếp/CĐT audit minh bạch không cần cài Add-in.
2. **Bảo toàn 100% dòng thủ công (`MANUAL DxRxC`) & `Linkcad`** trên cả Excel (`TagId = "MANUAL"`) và CAD (`ZOFIT_MANUAL` layer/NOD).
3. **Đa bộ môn vượt khỏi Kết cấu:** Gộp luôn **Hoàn thiện (`QS_DoorWin`, `QS_Rooms` → `Finishing_Detail`)** và **Hạ tầng (`QS_Infra` → `Civil_Detail`)** lấy số liệu trực tiếp từ mặt bằng CAD MCP (`recognize_room_plan`, `takeoff` tuyến ống/đường).
4. **BOQ Map-Link Thông minh:** Đẩy kết quả bóc tách CAD + Kết cấu + Hoàn thiện + Hạ tầng thẳng vào biểu mẫu BOQ của Chủ đầu tư giữ nguyên định dạng gốc.
5. **Visual QS Audit (Kiểm toán Bóc sót / Bóc trùng):** Chọn bất kỳ dòng nào trên `QS_Data` → AutoCAD tự `zoom_window` tới đúng cấu kiện và tô sáng/đánh dấu màu trên CAD những phần đã bóc tách.
6. **Tối ưu Cắt 1D (`11.7m`/`12m`) & Coupler đồng bộ 2 chiều:** Bài toán cắt tối ưu & nối ống ren vừa ra bảng Excel vừa vẽ sơ đồ cắt/nối Shop Drawing trên CAD.
7. **Zero Doc-Drift `zofit_get_api_docs`:** Mọi Action metadata dùng Attribute Reflection sinh JSON schema trực tiếp từ code C# thực thi.
8. **Chế độ Dual-Profile An toàn Công trường:** Giữ nguyên **`OfflineOnly`** mặc định (cổng TCP cục bộ `9878`/`9879`, 0% Internet/Cloud) và chỉ mở OTA/`ZAPP-ACT v2.0` ở profile `CommercialOptIn`.

---

## 6. Quy hoạch Kiến trúc Đề xuất (`ADR-09`..`ADR-12`) & Lộ trình 6 Mốc (`v5.0`)

- **ADR-09 — Dual-Adapter CAD Host (`.bundle` Multi-Target `net48`/`net8.0`/`net10.0`):** Mọi thao tác đồ họa đi qua `ICadHostAdapter`; build một giải pháp duy nhất cho AutoCAD `2021–2024`, `2025–2026`, `2027` và ZWCAD.
- **ADR-10 — Pure `.NET Structural & Drafting Kernel (`zOfit.StructuralKernel`):** Tách 100% toán học hình học thép, phân vùng đai, cắt đa giác và kiểm định TCVN khỏi CAD DLL để chạy unit test độc lập.
- **ADR-11 — Code-First Self-Describing Action Registry:** Mỗi Action C# kế thừa giao diện chung kèm `[ActionSchema]` → vừa thực thi, vừa kiểm tra tham số đầu vào, vừa tự sinh JSON cho `zofit_get_api_docs`.
- **ADR-12 — Bi-Directional Document Trace (`DWG NOD ZOFIT_* ↔ OOXML CustomXMLParts`):** Khóa ID liên thông bền vững giữa đối tượng bản vẽ CAD và dòng công thức sống Excel mà không chạm tới định dạng hiển thị gửi CĐT.

| Mốc | Phiên bản | Phạm vi bàn giao cốt lõi | Tiêu chí kiểm chứng (Gate) |
| :-: | :-: | :--- | :--- |
| **M1** | `v5.0-M1` | **`zOfit.CadHost` `.bundle` + Local TCP `9879` (tương thích `9877`)**: Đủ Primitives, Query, Inspect, Takeoff, Layer/Block, Batch, `PlotToPdf`. | **Cắt hoàn toàn lệ thuộc `HtStructural` cho toàn bộ lệnh `Quét CAD (MCP)` hiện tại của `zOfit`.** |
| **M2** | `v5.0-M2` | **`zOfit.McpServer` (10 Tools + Reflection `get_api_docs`) + `zOfit.ExcelHost` (TCP `9878` + `CustomXMLParts`) + Visual QS Audit.** | AI điều khiển trực tiếp Excel + AutoCAD 2 chiều, tô màu/zoom cấu kiện từ `QS_Data`. |
| **M3** | `v5.0-M3` | **`StructuralKernel` Giai đoạn 1:** `BeamEngine` + `SlabEngine` + `SlabPlanRecognizer` + Kiểm tra TCVN `5574:2018`. | Vượt qua bộ **36+ Golden Scenarios** (`SC01..10`, `SL-01..26`) trên `dotnet test` + vẽ & xuất Excel 0 lỗi. |
| **M4** | `v5.0-M4` | **`StructuralKernel` Giai đoạn 2:** `ColumnEngine` + `FoundationPileEngine` (Đơn/Đôi/Băng/Đài/CKN/PHC) + `WallTankEngine`. | Vượt qua bộ **50+ Golden Scenarios** (`MD/DC/MB/CP`, Cột, Vách/Bể) + đồng bộ trực tiếp `QS_Data`/`QS_RebarConfig`. |
| **M5** | `v5.0-M5` | **`StructuralKernel` Giai đoạn 3:** `StairEngine` + `GeneralNotesEngine` + `35` `SK_*` + Shop Cut 1D (`11.7m/12m`) & Coupler + `Finishing/Infra CAD Feed`. | Sinh bản vẽ Ghi chú chung song ngữ + sơ đồ Shop + tự nạp số liệu Hoàn thiện/Hạ tầng từ CAD. |
| **M6** | `v5.0` GA | **Full E2E & Installer v5.0:** `zOfit_QS_Pro_Setup.exe` tự cài cả `.xlam`, `zofit-engine.exe`, `zofit-mcp.exe` & AutoCAD `.bundle`. | `dotnet test >= 150` PASS, Live AutoCAD 2027 + Excel COM + UIAutomation PASS, `verify_all.ps1` 0 lỗi. |

---

## 7. Quản trị Rủi ro & Câu hỏi Chốt Trước Khi Bắt Đầu Code `v5.0`

| Rủi ro | Mức độ | Biện pháp kiểm soát |
| :--- | :---: | :--- |
| **Khác biệt SDK giữa AutoCAD `2021–2024` (`net48`), `2025–2026` (`net8`), `2027` (`net10`)** | Cao | Thiết kế `ICadHostAdapter` gọn nhẹ; dùng Conditional TargetFrameworks trong `.csproj` và cài đa bản DLL trong 1 `.bundle` duy nhất. |
| **Khối lượng công việc viết mới toàn bộ Structural Engine rất lớn** | Cao | Chia theo Vertical Slice `M1 → M6`: hoàn thành **M1** là `zOfit` đã **sống độc lập** ngay không sợ hết hạn add-on; sau đó mở dần các bộ môn kết cấu. |
| **Sai lệch hình học đa giác / cốt thép theo TCVN 5574:2018** | Cao | Đóng băng **87+ kịch bản chuẩn** làm bộ Golden Unit Tests trong `zOfit.StructuralKernel.Tests` (dùng chứng cứ hành vi TCVN làm tiêu chuẩn kiểm chứng). |
| **Tốn nhiều context khi AI gọi nhiều tool CAD/Excel** | Trung bình | Giữ chặt mô hình **10 MCP tools + `batch_execute`** và bắt buộc truyền `layer`/`windowMin..Max`/`maxCount` khi query bản vẽ lớn. |

### Câu hỏi chốt hướng triển khai tiếp theo:
1. Bạn hiện đang dùng thêm phiên bản CAD nào ngoài **AutoCAD 2027** (ví dụ AutoCAD 2024 trở xuống hoặc ZWCAD) để ưu tiên target framework ngay trong **Mốc M1**?
2. Khi chạy ở chế độ song song với `HtStructural` trong thời gian add-on còn hạn: bạn muốn `zOfit.CadHost` dùng **cổng mặc định `9879`** (tránh đụng cổng `9877`, kèm tùy chọn chuyển về `9877` khi gỡ `HtStructural`) hay dùng cơ chế tự phát hiện?
3. Bạn muốn bắt đầu viết **Spec + Plan triển khai chi tiết cho Mốc M1 (`zOfit.CadHost` + `zOfit.McpServer`)** trước để nhanh chóng độc lập khỏi `HtStructural`, rồi mới mở tiếp M2–M6?
