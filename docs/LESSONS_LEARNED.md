# zOfit QS Pro — Bài học Xương máu & RCA (`docs/LESSONS_LEARNED.md`)

> Tệp này lưu các bài học thực chiến & RCA thu được trong quá trình phát triển/debug **zOfit QS Pro**, được `scripts/sync_to_brain.sh` thu hoạch tự động vào `$HOME/.zapp-brain/05-Apps-Knowledge/zofit/zofit-LESSONS.md`.
>
> **Quy ước định dạng & phân loại:**
> - Ghi theo danh sách đánh số `N. **Tiêu đề ngắn gọn:** ...` kèm RCA và quy tắc phòng tránh.
> - **Bài học dùng chung hệ sinh thái zApp** (ví dụ: Git, Windows CLI, security, packaging): gắn nhãn `[GLOBAL:security|uiux|audio|git|standard]` ngay trong tiêu đề để tự động thăng hạng về `04-Lessons-Learned/`.
> - **Bài học đặc thù Excel / VBA / AutoCAD của zOfit**: không gắn `[GLOBAL]` để giữ gọn trong kho riêng `zofit-LESSONS.md`.

1. **VBA Pure ASCII Bắt Buộc (`byte <= 127` & `SetFormCaptionU`):**
   - **RCA:** Trình biên dịch VBA / VBE lưu file `.bas`/`.cls` theo codepage Windows cục bộ nên ký tự tiếng Việt có dấu trực tiếp trong source sẽ hỏng dấu hoặc lỗi biên dịch khi mở trên máy khác locale.
   - **Quy chuẩn:** Toàn bộ `.bas`, `.cls`, `.txt` trong `src/vba/` chỉ được chứa ký tự ASCII `<= 127` (`build/build_xlam.ps1` kiểm tra tự động); chuỗi tiếng Việt có dấu dùng `DecodeUtf8(Chr(...))` hoặc Unicode Escape, và tiêu đề UserForm dùng `SetFormCaptionU`.

2. **Giới Hạn Độ Dài Dòng VBA (~1023 Ký Tự) Gây Lỗi `Document not saved.`:**
   - **RCA:** Dòng code VBA vượt quá ~1023 ký tự (thường gặp khi nối chuỗi JSON dài trên 1 dòng) làm VBE hỏng ngầm khi gọi `SaveAs` và báo lỗi mù mờ `Document not saved.`.
   - **Quy chuẩn:** Luôn tách chuỗi dài bằng `s = s & ...` trên nhiều dòng ngắn dưới 200 ký tự.

3. **Build `.xlam` Khi Add-in Đang Cài Đặt Trong `%APPDATA%`:**
   - **RCA:** Nếu Excel đang mở hoặc khóa file `zOfit_QS_Pro.xlam` trong `%APPDATA%\Microsoft\AddIns\`, lệnh build `Workbooks.Open` / `SaveAs` trực tiếp sẽ xung đột tên hoặc lỗi ghi đè.
   - **Quy chuẩn:** Đóng mọi workbook `*zOfit*` trước khi `Workbooks.Open` / `SaveAs`, build qua tên file tạm `_build_<guid>.xlam` rồi mới `Move-Item` về đích.

4. **VBA JSON Parser & `Scripting.Dictionary` Case Sensitivity (`CompareMode = vbTextCompare`):**
   - **RCA:** `CreateObject("Scripting.Dictionary")` mặc định dùng `vbBinaryCompare` (phân biệt hoa/thường), còn gán giá trị hàm đệ quy không phân biệt object/primitive gây lỗi `Object required` (424) hoặc treo modal error dialog.
   - **Quy chuẩn:** Luôn đặt `dict.CompareMode = vbTextCompare` và dùng `Sub ParseValueInto(ByRef outVal)` kết hợp `Set outVal = Nothing` an toàn cho cả Excel 32-bit và 64-bit.

5. **Cấm Gọi `MsgBoxU` Trong `ErrHandler` Khi `showMsg = False` (Treo COM Ẩn):**
   - **RCA:** Khi chạy kiểm thử hoặc tự động hóa Excel qua COM ở chế độ ẩn (`Visible = False`), bất kỳ `MsgBox` / `MsgBoxU` nào bật lên từ `ErrHandler` sẽ chặn luồng vĩnh viễn không có người bấm OK.
   - **Quy chuẩn:** Mọi `ErrHandler` phải kiểm tra cờ `showMsg` trước khi hiển thị hộp thoại; khi `showMsg = False`, chỉ ghi log / trả mã lỗi sạch.

6. **Excel Ribbon XML (`customUI14.xml`) Dùng `<menuSeparator />` & Escape `&lt;` / `&gt;`:**
   - **RCA:** Dùng thẻ `<separator />` bên trong `<menu>` hoặc ký tự `<` / `>` chưa escape trong thuộc tính `supertip`/`label` làm Ribbon XML invalid OOXML và Excel âm thầm ẩn toàn bộ tab `zOfit QS Pro`.
   - **Quy chuẩn:** Bên trong `<menu>` bắt buộc dùng `<menuSeparator />`, luôn escape `&lt;` / `&gt;`, và kiểm chứng lại bằng test Ribbon OOXML / UIAutomation.

7. **Đăng Ký Add-in Registry `OPEN` & Chạy `WinExe` Từ PowerShell (`Start-Process -Wait -PassThru`):**
   - **RCA:** Key `HKCU\...\Excel\Options` `OPEN*` cần giá trị chuẩn `"zOfit_QS_Pro.xlam"` kết hợp Trusted Location `%APPDATA%\Microsoft\AddIns\`. Ngoài ra, gọi trực tiếp file `.exe` build kiểu `WinExe` trong PowerShell sẽ trả về prompt ngay bất đồng bộ nên không đọc được `ExitCode`.
   - **Quy chuẩn:** Dùng `Start-Process -Wait -PassThru` khi kiểm thử `.exe` `WinExe` từ PowerShell để đợi đồng bộ và đọc đúng `ExitCode`.

8. **Chuẩn Hóa Locale Dấu Phẩy Thập Phân (`DecimalSeparator = ,`):**
   - **RCA:** Máy người dùng đặt locale Excel/Windows với `DecimalSeparator = ,` và `ThousandsSeparator = .` làm vỡ parse số JSON hoặc lỗi công thức nếu truyền chuỗi số dấu phẩy vào Excel COM.
   - **Quy chuẩn:** Mọi JSON trao đổi giữa VBA và `.NET 8` Engine phải dùng `CultureInfo.InvariantCulture` (dấu chấm `.`) ở C# và `Replace(..., ",", ".")` ở VBA; mọi công thức ghi qua COM dùng cú pháp chuẩn US-English.

9. **`Tcvn3Converter` Phải Có Guard Nhận Diện TCVN3 Trước Khi Map Latin-1 (`LooksLikeTcvn3`):**
   - **RCA:** Các chữ cái hoa tiếng Việt Unicode có mã Latin-1 `<= 0xFF` (`É`, `Ê`, `Ý`) trùng mã byte bảng TCVN3 nên nếu map trực tiếp không kiểm tra trước sẽ biến `"THÉP TRÊN"` thành `"THẫP TRấN"` và làm trượt nhận diện cột header.
   - **Quy chuẩn:** Luôn kiểm tra `LooksLikeTcvn3` (không chứa ký tự `> 0xFF`, khớp token cụm từ CAD hoặc marker byte TCVN3 rõ ràng) trước khi thay thế ký tự, và giữ nguyên `'Ø'` khi đứng ngay trước chữ số.

10. **Parser Bảng CAD & Ranh Giới `MANUAL`: Bắt Buộc Tiền Tố Đường Kính, Guard `grp.Count >= 2` & Đúng `SectionKey`:**
    - **RCA:** (a) Regex đai không bắt buộc tiền tố `(?:D|d|phi|%%c|Ø)?` có thể bắt nhầm chuỗi `"3A 500"` trong `"C3A 500x500"`; (b) chạy `DetectColumnAnchors` trên dòng text thô đơn lẻ (`grp.Count == 1`) làm bỏ qua nhầm dữ liệu 1 dòng; (c) dòng `MANUAL` trong `RcDetailGenerator` chỉ được gắn lại đúng mục khi `SectionKey` khớp một trong các mục engine hỗ trợ (`SOIL_EXC`, `CONC_SUB`, `CONC_SUP`, `CONC_MISC`).
    - **Quy chuẩn:** Yêu cầu tiền tố đường kính tường minh trong Regex thép CAD, chỉ gọi `DetectColumnAnchors` khi `grp.Count >= 2`, và dùng đúng `SectionKey` chuẩn của `RcDetailGenerator`.
