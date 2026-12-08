# Hướng Dẫn Ranh Giới & Bộ Mẫu `MANUAL` (`DxRxC`) — zOfit QS Pro

> Đối chiếu quy chuẩn ranh giới tại [docs/spec.md](spec.md) §1.3: **Tự động hóa tối đa những phần có cấu trúc lặp (`QS_Data`, `Finishing`, `Infra`, `CAD MCP`), KHÔNG ảo hóa những phần phi cấu trúc mà kỹ sư cần đo tay linh hoạt.**

---

## 1. Khi nào dùng dòng `MANUAL` (`DxRxC`)?

Sử dụng nút Ribbon **`Mẫu MANUAL (DxRxC)`** (hoặc nút **`Giữ dòng Tay (MANUAL)`**) ngay trên sheet `*_Detail` khi gặp 4 nhóm công việc đặc thù sau:

| Nhóm | SectionKey (`Cột N`) | Ví dụ thực tế | Công thức cột `L` |
|---|---|---|---|
| **1. San nền / Đào đắp Civil 3D** | `SOIL_EXC` | Bóc hữu cơ, đắp đất K95 ngoài nhà từ lưới cao độ Civil 3D | `=PRODUCT(E<r>:K<r>)` |
| **2. Cảnh quan / Cây xanh** | `CONC_MISC` | Thảm cỏ, trồng cây, bồn hoa sân vườn, tiểu cảnh | `=PRODUCT(E<r>:K<r>)` |
| **3. Cấu kiện dị hình ngầm** | `CONC_SUB` | Hố thang máy vát cạnh, hố thu nước đặc biệt, bệ máy đa cấp | `=PRODUCT(E<r>:K<r>)` |
| **4. Chi tiết kiến trúc phần thân** | `CONC_SUP` | Lam chắn nắng bê tông, phào chỉ đặc biệt, bệ mái lắt nhắt | `=PRODUCT(E<r>:K<r>)` |

---

## 2. Cơ chế Bảo toàn 100% khi `Sync` (`SyncEngine`)

1. Cột **13 (`M`)** giữ giá trị cố định `"MANUAL"` và cột **14 (`N`)** giữ `SectionKey` (`SOIL_EXC`, `CONC_MISC`, `CONC_SUB`, `CONC_SUP`).
2. Các dòng `MANUAL` được tô nền xanh nhạt (`RGB(235, 245, 255)`) để kỹ sư nhận biết tức thời khi rà soát.
3. Khi bấm **`Đồng bộ lại (Sync)`**: `SyncEngine` chỉ cập nhật / thêm / gắn `[REMOVED]` cho các dòng do Engine sinh (`TagId` có dạng `<ElementId>::<Section>`), còn **100% dòng `MANUAL`** kèm công thức `=PRODUCT(E<r>:K<r>)` và giá trị `D x R x C` do kỹ sư sửa tay được giữ nguyên đúng nhóm mục.
4. Trên bảng thống kê thép `TKT_*`, mọi thanh nhập tay có `TagId = "MANUAL"` ở cột **25 (`Y`)** cũng được bảo toàn tương tự.

---

## 3. Quy trình 3 bước sử dụng nhanh

1. Mở sheet `<Building>_Detail` (ví dụ `49.ELECTRIC SUPPLY_Detail`) và chọn vào dòng ngay phía trên vị trí muốn chèn.
2. Trên tab **`zOfit QS Pro`** → chọn **`Mẫu MANUAL (DxRxC)`** → chọn 1 trong 4 mẫu có sẵn (`San nền (Civil 3D)`, `Cảnh quan / Cây xanh`, `Cấu kiện dị hình ngầm`, `Chi tiết kiến trúc thân`).
3. Sửa trực tiếp các cột kích thước `E..K` (`Số cấu kiện`, `Dài`, `Rộng`, `Cao`, `Hệ số`). Công thức Excel sống `=PRODUCT(E<r>:K<r>)` ở cột `L` sẽ tự tính lại và giữ nguyên vẹn sau mọi lần Sync.
