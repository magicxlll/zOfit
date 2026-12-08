# Cổng Chất Lượng & Ràng Buộc Dự Án (`CONSTRAINTS.md`)

> **Ứng dụng:** `zofit` (**zOfit QS Pro**) · **Stack:** `dotnet8-excel-vba` · **Security Tier:** `S1` (Offline-First) / `S2` (Opt-In Commercial)  
> **Tiêu chuẩn gốc:** `zapp-brain` (`07-Quality-Gates-And-Constraints`)

Tài liệu này khóa các cổng kiểm tra chất lượng 2 mức không thể thỏa hiệp cho **zOfit QS Pro**.

---

## 1. Mức 1 — Cổng Kiểm Tra Phát Triển & Trước Commit (Bắt buộc 100%)

1. **Zero Secret / Zero-PII / Không File Nặng:**
   - Tuyệt đối không commit token (`ghp_`, `github_pat_`, `gho_`), private key, chứng thư `.pfx`/`.p12`, mật khẩu hoặc đường dẫn cứng máy cá nhân (thư mục người dùng Windows/macOS, ổ đĩa nội bộ `D:\03_APP\`).
   - Không commit file `> 100 MB` (`dist/setup/`, `dist/engine/`, `bin/`, `obj/`), `dist/ota/` hay `graphify-out/`.
2. **Sức Khỏe Bộ Nhớ 3 Tầng (`python scripts/check_memory_health.py`):**
   - `AGENTS.md <= 18 KB` (`18,432 B`) & `<= 200 dòng`.
   - `PROJECT_MEMORY.md <= 32 KB` (`32,768 B`) & `<= 320 dòng`, tối đa **5 `BƯỚC`** ở Mục III và **15 bài học nóng** ở Mục IV.
   - Đủ tệp Tầng 2 (`docs/LESSONS_LEARNED.md`, `docs/project_memory_full.md`, `docs/PROJECT_HANDOVER_AND_DEBUG_GUIDE.md`), không tạo bản sao `project_memory_full.md` ở root, 0 link gãy, SSOT khớp `VERSION`.
3. **Bất Biến Kỹ Thuật Excel / VBA / CAD:**
   - Toàn bộ file trong `src/vba/` thuần ASCII (`byte <= 127`).
   - `src/ribbon/customUI14.xml` hợp lệ XML (dùng `<menuSeparator />` trong `<menu>`).
   - Toàn bộ công thức xuất ra tương thích Excel 2007–365 (cấm `LET`, `LAMBDA`, `XLOOKUP`, `IFS`, UDF, số chết).
   - AutoCAD MCP mặc định cục bộ TCP `127.0.0.1:9877`, tuyệt đối không fallback quét mù khi selection rỗng.
4. **Chống Hạ Chuẩn Âm Thầm:** Không xóa/skip unit test để ép xanh; sửa nguyên nhân gốc khi gặp cổng đỏ.

---

## 2. Mức 2 — Cổng Phát Hành Release (`build/verify_all.ps1 -WithExcelCom` & `build/build_release.ps1`)

| Cổng Kiểm Soát | Yêu Cầu Bắt Buộc | Công Cụ Kiểm Chứng |
| :--- | :--- | :--- |
| **xUnit Engine Suite** | 100% tests PASS (`0` failed, `0` skipped) | `dotnet test engine/zOfit.Engine.Tests/zOfit.Engine.Tests.csproj` |
| **Memory & SSOT Health** | `0` errors, khớp `VERSION` | `python scripts/check_memory_health.py` |
| **VBA & Ribbon Integrity** | 100% Pure ASCII `<= 127`, Valid OOXML Ribbon | `build/verify_all.ps1` |
| **Zero-PII & Portable Paths** | `0` đường dẫn cứng, `0` secret leak | `build/verify_all.ps1` |
| **Excel COM & Golden BHFLEX** | `0` lỗi công thức (`#REF!`, `#NAME?`, `#VALUE!`, `#N/A`, `#DIV/0!`), UIAutomation thấy tab Ribbon | `test_xlam.ps1`, `test_v2_e2e.ps1`, `test_golden_bhflex.ps1` |
| **Packaging & Integrity** | `Setup.exe` SHA-256 khớp, sinh `release-manifest.json` + `.sha256` | `build/build_release.ps1` |
| **Knowledge & Git Sync** | Graphify refreshed, `scripts/sync_to_brain.sh` PASS, `origin/main...HEAD = 0\t0` | `git rev-list`, `sync_to_brain.sh` |
