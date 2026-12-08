# 🛠️ SỔ TAY BÀN GIAO, DEBUG & PHÁT HÀNH: zOfit QS Pro (`zofit`)

> **Tầng 2**: Sổ tay tác nghiệp nhanh cho lập trình viên và AI Agent trong dự án `zofit` (`.NET 8 WinForms` + Pure-ASCII VBA `.xlam` + AutoCAD MCP Local TCP `9877`).

## 1. Lệnh Kiểm tra Hàng Ngày
- **Unit Test `.NET 8` Engine (xUnit)**:
  ```powershell
  dotnet test engine/zOfit.Engine.Tests/zOfit.Engine.Tests.csproj
  ```
- **Kiểm tra sức khỏe Bộ nhớ 3 Tầng**:
  ```powershell
  python scripts/check_memory_health.py
  ```
- **Cập nhật & Truy vấn Đồ thị Tri thức (Graphify)**:
  ```powershell
  & "C:\Program Files\Git\bin\bash.exe" scripts/update_knowledge_graph.sh --incremental
  graphify query "<câu hỏi về class/module>" --budget 1500
  ```
  *(Trên Git Bash / macOS / Linux chạy `bash scripts/update_knowledge_graph.sh --incremental`.)*
- **Tra cứu & Đồng bộ Tri thức Hệ sinh thái (`zapp-brain`)**:
  ```powershell
  zapp-brain query "<từ khóa>" --budget 1500
  & "C:\Program Files\Git\bin\bash.exe" scripts/sync_to_brain.sh
  ```

## 2. Build, E2E COM & Đóng Gói Phát Hành
- **Build Add-in `.xlam` (kiểm tra Pure-ASCII + inject Ribbon XML + nhúng 41 BMP)**:
  ```powershell
  powershell -ExecutionPolicy Bypass -File build/build_xlam.ps1
  ```
- **Kiểm thử E2E trên Excel COM & Golden Benchmark**:
  ```powershell
  powershell -ExecutionPolicy Bypass -File build/test_xlam.ps1
  powershell -ExecutionPolicy Bypass -File build/test_v2_e2e.ps1
  powershell -ExecutionPolicy Bypass -File build/test_golden_bhflex.ps1
  ```
- **Đóng gói Phát hành Đầy đủ (`zofit-engine.exe` + `.xlam` + `zOfit_QS_Pro_Setup.exe` + `release-manifest.json` + `.sha256`)**:
  ```powershell
  powershell -ExecutionPolicy Bypass -File build/build_release.ps1
  ```
- **Kiểm thử Bộ cài Offline (`install_addin.bat`) & Ký số Authenticode (`sign_artifacts.ps1`)**:
  ```powershell
  powershell -ExecutionPolicy Bypass -File build/test_install_bat.ps1
  powershell -ExecutionPolicy Bypass -File build/build_release.ps1 -SignCertThumbprint "<THUMBPRINT>" -RequireSigning
  ```
  *(Khi bật `-RequireSigning` mà chưa cấu hình chứng thư trong env/param hoặc `$HOME\.zapp-secrets\zofit\codesign.pfx`, script sẽ từ chối fail-closed.)*

## 3. Ghi chú Debug Cục Bộ (AutoCAD MCP, VBA & Excel Locale)
- **AutoCAD MCP Live (TCP `9877`)**: Engine kết nối trực tiếp vào AutoCAD đang mở ở `localhost:9877` (100% cục bộ, không gọi mạng hay Cloud AI). Khi test parser bảng dầm, kiểm tra lệnh `--cmd parse_beam_section` hoặc `--cmd scan_cad_beam`. Cần chọn đối tượng CAD trước khi quét (không dùng fallback quét mù).
- **VBA Pure ASCII & Độ dài dòng**: Mọi file `.bas`, `.cls`, `.txt` trong `src/vba/` chỉ được chứa ký tự ASCII `<= 127` và không có dòng vượt ~1023 ký tự.
- **Excel Locale (`,` vs `.`)**: Giữ `CultureInfo.InvariantCulture` cho mọi JSON IPC (`%TEMP%\zofit_ipc\`) và cú pháp US-English cho công thức ghi qua COM.
- **Chạy `WinExe` từ PowerShell**: Dùng `Start-Process -Wait -PassThru` để đợi tiến trình kết thúc và đọc đúng `ExitCode`.

## 4. Cổng Phát hành & Chống Rò rỉ (Release Checklist)
1. `dotnet test engine/zOfit.Engine.Tests/zOfit.Engine.Tests.csproj` PASS 100% (0 failed).
2. `python scripts/check_memory_health.py` PASS (0 errors).
3. Nếu sửa VBA / Engine: chạy `build/build_release.ps1` + E2E COM test đạt **0 lỗi công thức** (`#REF!`, `#NAME?`, `#VALUE!`, `#N/A`, `#DIV/0!`).
4. Không commit file `> 100 MB` (`dist/setup/`, `dist/engine/`, `bin/`, `obj/`) hoặc `graphify-out/`, không chứa token/PII hay đường dẫn user cục bộ.
5. Chạy `scripts/update_knowledge_graph.sh --incremental` và `scripts/sync_to_brain.sh`, sau đó `git commit` + `git push origin main` (`0	0`).
