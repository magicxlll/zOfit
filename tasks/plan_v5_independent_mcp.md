# Kế hoạch Triển khai `zOfit Independent CAD + Excel MCP Platform` (`v4.1.0` → `v5.0`)

> **Tài liệu nghiên cứu gốc:** [RESEARCH_ZOFIT_INDEPENDENT_MCP_V5.md](../docs/RESEARCH_ZOFIT_INDEPENDENT_MCP_V5.md)  
> **Tiến độ tổng thể:** [todo.md](todo.md)

---

## Mục tiêu Đợt 1 (`v4.1.0` = Milestones `M1 + M2`: Cắt lệ thuộc `HtStructural` & Mở MCP Hợp nhất)

| Task | Tên | Thành phần chính | Trạng thái |
|---|---|---| :---: |
| `V5-M1-T01` | Thiết kế `zOfit.Cad.Core` Multi-Target (`net48;net8.0;net10.0`) | `ICadHostAdapter`, `CadProtocolModels`, `CadTcpServer`, `InMemoryMockCadHost` | `[x]` |
| `V5-M1-T02` | `ActionRegistry` + `StructuralCheckKernel` (`D01..D41`, TCVN 5574:2018) | Zero doc-drift `get_api_docs`, `CheckBeam/Slab/Column/Foundation` | `[x]` |
| `V5-M1-T03` | `zOfit.CadHost.Acad` Plugin (`2021–2027+`) | `UiThreadDispatcher`, `AutoCadHostAdapter`, `ZofitCadExtension`, port `9879` | `[x]` |
| `V5-M1-T04` | Đóng gói `.bundle` & Bộ cài không cần Admin | `build/build_cad_bundle.ps1`, `build/install_cad_bundle.ps1`, `PackageContents.xml` | `[x]` |
| `V5-M2-T01` | `zOfit.McpServer` (`zofit-mcp.exe`, 11 Tools `stdio`) | `McpProtocolRouter`, `Program.cs` (`stdio` JSON-RPC 2.0) | `[x]` |
| `V5-M2-T02` | Smart Port (`9879 → 9877`) + `zofit-engine.exe --serve 9878` | `AutoCadMcpClient` (`ExecuteAction`/`Batch`/`Highlight`), TCP Server `9878` | `[x]` |
| `V5-M2-T03` | Đồng bộ vết OOXML `CustomXMLParts` ↔ `DWG NOD ZOFIT_*` | `CustomXmlTraceStore`, `visual_audit_cad`, `tcvn_check` | `[x]` |
| `V5-M2-T04` | Kiểm thử Multi-Target + Protocol + E2E Release `v4.1.0` | `CadCoreProtocolTests`, `StructuralCheckKernelTests`, `McpServerStdioTests`, `build_release.ps1` | `[x]` |

---

## Mục tiêu Đợt 2 (`v5.0.0` GA = Milestones `M3 → M6`: Full Structural Detailing & Unified Installer)

| Task | Tên | Thành phần chính | Trạng thái |
|---|---|---| :---: |
| `V5-M3-T01` | Drafting Primitives & ShopCut 1D | `DraftingPrimitivesHelper`, `ShopCut1DEngine` (`11.7m/12m`, Coupler `D>=20`, `40D`) | `[x]` |
| `V5-M3-T02` | Beam & Slab Detailing (`36` Golden Scenarios) | `BeamDetailingEngine` (`SC01..10`), `SlabPlanRecognizer`, `SlabDetailingEngine` (`SL-01..26`) | `[x]` |
| `V5-M4-T01` | Column, Foundation/Pile & Wall/Tank (`59+` Scenarios) | `ColumnDetailingEngine` (`COL-01..08`), `FoundationPileDetailingEngine` (`51`), `WallTankDetailingEngine` | `[x]` |
| `V5-M5-T01` | Stair, General Notes (`35 SK_*`), Feed & Plot | `StairDetailingEngine`, `GeneralNotesEngine` (`AutoFix`), `FinishingInfraCadFeed`, `PlotToPdf` (`74` actions) | `[x]` |
| `V5-M6-T01` | Hợp nhất `--mcp` & Bộ cài 1-Click `v5.0.0` GA | `ZOfit.Engine.Mcp.McpProtocolRouter`, `zOfit.CadHost.bundle.zip`, `InstallService`, `build_release.ps1` (`81/81` PASS) | `[x]` |
