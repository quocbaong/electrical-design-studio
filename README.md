# Electrical Design Studio

Phần mềm tự động hóa thiết kế điện công nghiệp (MEP) trên Windows, kết nối xuyên suốt **Bảng tính phụ tải Excel (Note đỏ Revision) → Giao diện Sơ đồ đơn tuyến (SLD) → Bản vẽ AutoCAD (cập nhật đè tại chỗ)**.

---

## Tính năng chính

1. **Tab 1 — Bảng tính Excel & Tự động Note đỏ (Revision Sync)**
   - Kết nối trực tiếp với **Microsoft Excel** hoặc **WPS Spreadsheets** đang mở.
   - Nạp file Excel thay đổi từ bộ môn khác: đối chiếu theo `(Tên tủ | Mã lộ)`, chỉ cập nhật cột đầu vào và **bảo vệ tuyệt đối công thức** (`=L22`, `SUM`, `VLOOKUP`, `HLOOKUP`).
   - Tự động **tô nền hồng, chữ đỏ đậm & gắn Comment `[Rev] Cũ -> Mới`** cho ô đầu vào đổi và `[Auto-Calc]` cho ô CB/cáp nhảy cấp.
   - Lộ bị bỏ (`DELETED`) được gạch ngang + đặt `P = 0` (không xóa dòng gây `#REF!`); lộ thêm mới (`NEW LOAD`) tự chèn trong vùng `SUM(...)` và copy nguyên công thức.
   - Nút **Xóa màu Note đỏ** hỗ trợ xóa theo vùng bôi đen hoặc xóa toàn bộ Note đỏ trên sheet mà vẫn giữ nguyên màu tiêu đề bảng gốc.

2. **Tab 2 — Bôi đen tủ trên Excel → Sơ đồ đơn tuyến (SLD)**
   - Bôi đen 1 tủ trên Excel (hoặc trên lưới Tab 1) → bấm **`Gửi tủ sang SLD`** để tự điền đủ CB tổng, đúng số lượng lộ, tự cân pha `R / Y / B` cho tải 1 pha, gán `RYB` cho tải 3 pha, nhận diện `MCB / MCCB / RCBO` và tiết diện cáp.
   - Tự loại bỏ lộ gạch ngang `DELETED`, giữ đánh dấu đỏ cho lộ vừa thay đổi, cập nhật đè đúng tab tủ (không tạo tab trùng), hỗ trợ chỉnh sửa và xuất file Excel mới.

3. **AutoCAD — Vẽ mới & Cập nhật đè đúng tủ cũ (Không nhảy tủ mới)**
   - Gắn mã định danh XDATA `MEP_SLD_PANEL` (mã DXF `1011` tự trượt theo lệnh `MOVE`).
   - Bấm **`VẼ CAD`** lần đầu để chọn điểm đặt tủ mới; các lần sửa sau tự xóa và vẽ cập nhật đè ngay đúng tọa độ cũ (kể cả sau khi `MOVE` tủ sang khung tên khác), không tạo tủ trùng.
   - Tự động đóng khung đỏ `REV` trên layer `E-SLD-REV` cho các lộ vừa thay đổi.
   - Bộ lệnh tiện ích gõ trực tiếp trong AutoCAD: `VESLD_LIST`, `VESLD_CLEARREV`, `VESLD_XOA`, `VESLD_GANTHE`.

---

## Cài đặt cho người dùng cuối (Windows 10/11)

Tải 2 file trong mục **Releases** của repository này:
1. `ElectricalDesignStudio_Setup.exe` — Bấm đúp → bấm **Cài đặt** (tự tạo icon Desktop, Start Menu và đăng ký gỡ cài đặt chuẩn trong Windows Settings → Apps).
2. `Huong_Dan_Su_Dung_Electrical_Design_Studio.docx` — Tài liệu hướng dẫn sử dụng chi tiết.

---

## Phát triển & Đóng gói từ mã nguồn

### Yêu cầu môi trường dev
- Windows 10/11 64-bit, Python 3.12, Node.js 18+, Microsoft Excel (hoặc WPS) và AutoCAD.

### Chạy ứng dụng chế độ phát triển
```powershell
.\RUN_DESKTOP.cmd
```

### Build lại giao diện Tab 1 (`ui/`)
```powershell
cd ui
npm install
npm run build
```

### Chạy kiểm thử tự động (`pytest`)
```powershell
.\.venv-dev\Scripts\pytest -v
```

### Đóng gói file cài đặt `ElectricalDesignStudio_Setup.exe`
```powershell
.\.venv-dev\Scripts\python.exe build_desktop.py
.\.venv-dev\Scripts\python.exe build_installer.py
```

---

## Cấu trúc mã nguồn

```text
.
├── desktop.py                     # Ứng dụng desktop hợp nhất 2 Tab (pywebview)
├── VeSoDoDonTuyen_UI.lsp          # Bộ vẽ & quản lý tủ SLD trên AutoCAD (XDATA Upsert)
├── build_desktop.py               # Đóng gói bản portable kèm Python runtime
├── build_installer.py             # Biên dịch ElectricalDesignStudio_Setup.exe + Uninstall.exe
├── src/excel_mcp/                 # COM engine, TNCOF parser, Revision Diff Engine, CAD export, MCP server
├── ui/                            # Mã nguồn giao diện Tab 1 (esbuild -> src/excel_mcp/assets/app.html)
├── tests/                         # Bộ unit tests (pytest)
├── studio_config.example.json     # Mẫu cấu hình API Key
├── .gitignore
└── README.md
```

## Bảo mật
- File cấu hình chứa Gemini API Key (`studio_config.json`) và toàn bộ file dữ liệu dự án (`*.xlsx`, `*.xlsm`, `*.dwg`, `*.docx`, `*.exe`) đã được loại trừ hoàn toàn trong `.gitignore`.

