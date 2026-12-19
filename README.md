# 🖨️ Quản Lý In Ấn THPT (School Print Manager)

> **Giải pháp quản lý phòng in trường học chuyên nghiệp trên Windows** — Kéo thả tài liệu, in trực tiếp Office/PDF/Ảnh qua Driver gốc, tự động phân loại **số tờ A3 / A4 thường / A4 bìa**, tính tiền, xuất báo cáo Excel 4 sheet, lập phiếu thu PDF và đồng bộ đa máy theo thời gian thực.

[![Latest Release](https://img.shields.io/github/v/release/bunreal210/QuanLyInAnTHPT?color=2563eb&label=Release)](https://github.com/bunreal210/QuanLyInAnTHPT/releases/latest)
[![CI](https://github.com/bunreal210/QuanLyInAnTHPT/actions/workflows/ci.yml/badge.svg)](https://github.com/bunreal210/QuanLyInAnTHPT/actions/workflows/ci.yml)
[![.NET 8 WPF](https://img.shields.io/badge/.NET-8.0%20WPF-512BD4?logo=dotnet)](https://dotnet.microsoft.com/)
[![Python](https://img.shields.io/badge/Python-3.11+-3776AB?logo=python)](https://python.org)
[![Platform](https://img.shields.io/badge/Platform-Windows%2010%20%2F%2011%20x64-0078D6?logo=windows)](https://github.com/bunreal210/QuanLyInAnTHPT)
[![License: MIT](https://img.shields.io/badge/License-MIT-16a34a.svg)](LICENSE)

---

## 📦 Tải về & Cài đặt (Phiên bản v3.1.1)

Tải bản phát hành mới nhất tại **[GitHub Releases](https://github.com/bunreal210/QuanLyInAnTHPT/releases/latest)**:

| Gói cài đặt | Mô tả |
| :--- | :--- |
| **`QuanLyInAn_Setup_v3.1.1.exe`** *(Khuyên dùng)* | Trình cài đặt hoàn chỉnh cho **Windows 10 (1809+) & Windows 11 (x64/ARM64)**, tự tạo lối tắt Desktop & Start Menu, gỡ cài đặt sạch sẽ, **không cần cài thêm .NET hay Python**. |
| **`QuanLyInAn_Windows_Portable_v3.1.1.zip`** | Bản Portable tối ưu ReadyToRun (mở nhanh trên HDD/SSD), giải nén chạy ngay, tiện sao chép vào USB. |

> [!NOTE]
> Từ phiên bản **v3.0.0+**, ứng dụng chính được viết lại hoàn toàn bằng **C# (.NET 8 + WPF)** (`QuanLyInAn.Win/`) cho tốc độ khởi động tức thì, tương thích sâu với Driver máy photocopy và đồng bộ đa máy bằng sự kiện. Phiên bản **Python (PySide6)** (`app/`) vẫn được duy trì đầy đủ tính năng phân loại giấy mới nhất để đối chiếu và phát triển chéo.

---

## ✨ Tính năng nổi bật

### 1. 📊 Phân loại rõ số tờ **A3**, **A4 thường** và **A4 bìa** *(Mới ở v3.1.0)*
- Tự động tách riêng số tờ theo **3 nhóm giấy**: `Tờ A3`, `Tờ A4 thường`, `Tờ A4 bìa` dựa trên khổ giấy, chế độ tách bìa (`Bìa trước`, `Bìa sau`, `Bìa trước & sau`, `Toàn bộ bìa`) và chất liệu giấy (`Thick Paper`, `Giấy bìa`, ...).
- **Lịch sử in:** Bổ sung 3 cột `Tờ A3`, `A4 thường`, `A4 bìa` + `Tổng tờ` cùng thanh tổng hợp số liệu theo đúng bộ lọc hiện tại (không bị giới hạn bởi số dòng hiển thị).
- **Báo cáo & Thu tiền:** Thẻ **Hôm nay**, thanh tổng hợp kỳ báo cáo và bảng công nợ từng giáo viên/lớp đều hiển thị rõ số tờ A3 / A4 thường / A4 bìa.
- **Xuất Excel 4 sheet (`TongHopInAn.xlsx`):**
  1. `Nhật ký in` (28 cột, kèm `Tờ A3`, `Tờ A4 thường`, `Tờ A4 bìa`, `Chế độ bìa`).
  2. `Tổng hợp Giáo viên` (công thức `SUMIFS` động + dòng `TỔNG CỘNG`).
  3. `Tổng hợp 42 Lớp` (công thức `SUMPRODUCT` khớp chính xác tên lớp, không cộng nhầm `10A1` vào `10A10` + dòng `TỔNG CỘNG`).
  4. `Tổng hợp theo loại giấy` (số tờ, tỷ lệ `%`, số ram ước tính 500 tờ/ram và phân bổ theo Giáo viên / Lớp / Khác).
- **Phiếu thu PDF:** Bảng kê 10 cột có sẵn `A3`, `A4 thường`, `A4 bìa`, `Tổng tờ` và dòng tổng kết chi tiết giấy in trước dòng tiền viết bằng chữ.
- **Tự động migration & backfill:** Dữ liệu cũ từ v1.x/v2.x/v3.0.x được tự động phân loại lại an toàn khi mở ứng dụng.

### 2. ⚡ Hàng đợi đa file & In trực tiếp siêu tốc
- Kéo thả hàng loạt file Word (`.docx`, `.doc`), Excel (`.xlsx`, `.xls`), PowerPoint (`.pptx`, `.ppt`), PDF và Ảnh (`.jpg`, `.png`, `.bmp`).
- In trực tiếp qua Office COM Pool hoặc động cơ **Windows GDI Native (Full DEVMODE)** hỗ trợ dập ghim, đục lỗ, Finisher, khay giấy bìa Khay 2 của Ricoh, Konica Minolta, Canon, HP, Brother...
- Tự động ghép **2-Up (2 trang/mặt)** và **Booklet (sách gập đôi)** kèm bù trang trắng.

### 3. 🎛️ Mẫu in nhanh (Quick Presets) & Tùy biến Driver gốc
- Mở trực tiếp hộp thoại **Printing Preferences** của hãng và lưu toàn bộ cấu hình nhị phân `DEVMODE` (bao gồm dữ liệu Finisher/Staple/Punch riêng của từng hãng) vào Preset 1 chạm.
- Thêm/xóa linh hoạt các mẫu in nhanh ngay trên màn hình chính.

### 4. 🏫 Quản lý 42 Lớp, Giáo viên & Bảng giá
- Nhập danh sách lớp và giáo viên từ Excel kèm file mẫu chuẩn; tự động điền **sĩ số học sinh** làm số bản in khi chọn lớp.
- Tìm kiếm không dấu siêu tốc (gõ `lan` tìm ngay `Nguyễn Thị Lan`).
- Hỗ trợ tính tiền linh hoạt theo **tờ giấy (`sheet`)** hoặc **mặt in (`page`)**, sửa tay thành tiền và đánh dấu miễn phí việc chung.

### 5. ☁️ Đồng bộ đa máy tính (Delta Cloud Sync)
- Trỏ chung một thư mục **Google Drive** hoặc **OneDrive** trên nhiều máy Windows để tự động đồng bộ sự kiện in mới, trạng thái thanh toán, danh sách giáo viên/lớp và bảng giá theo thời gian thực mà không cần mạng LAN hay xung đột SQLite.

### 6. 💾 Lưu trữ khoa học & Sao lưu 1 chạm
- Tự động lưu bản sao file gốc & PDF vào `DeDaIn/<Loai>/<Ten>/<Ngay>/`.
- Sao lưu & khôi phục CSDL SQLite `.bak` an toàn ngay trong ứng dụng.

---

## 🏗️ Cấu trúc dự án

```text
QuanLyInAnTHPT/
├── QuanLyInAn.Win/                # Ứng dụng chính C# (.NET 8 + WPF) — v3.x
│   ├── QuanLyInAn.Core/           # Models, SQLite/Dapper, PaperBreakdown, Pricing, Reports, Excel, PDF, DeltaSync, WinDriver
│   ├── QuanLyInAn.Wpf/            # Giao diện WPF (MVVM với CommunityToolkit.Mvvm & WPF-UI)
│   ├── QuanLyInAn.Tests/          # Kiểm thử tự động xUnit
│   ├── QuanLyInAn.sln             # Solution .NET 8
│   ├── publish.ps1                # Script publish self-contained win-x64
│   └── installer_csharp.iss       # Script Inno Setup cho bản v3.x
├── app/                           # Phiên bản Python (PySide6) — v2.x
│   ├── db/                        # SQLite WAL, schema.sql & models
│   ├── services/                  # paper_stats, pricing, printer, win_driver, excel_sync, receipt, reports, cloud_sync
│   ├── ui/                        # Giao diện PySide6
│   └── resources/                 # Icon ứng dụng
├── tests/                         # Kiểm thử tự động Python (unittest)
├── scripts/                       # Script đóng gói PyInstaller / Inno Setup
├── .github/                       # GitHub Actions CI, Issue & PR Templates
├── CHANGELOG.md                   # Lịch sử phiên bản (Keep a Changelog)
├── CONTRIBUTING.md                # Hướng dẫn đóng góp
└── LICENSE                        # Giấy phép MIT
```

---

## 💻 Dành cho Lập trình viên

### Yêu cầu
- Windows 10 / 11 (x64)
- [.NET 8 SDK](https://dotnet.microsoft.com/download/dotnet/8.0) (cho bản chính WPF)
- [Python 3.11+](https://www.python.org/downloads/) (cho bản PySide6)
- [Inno Setup 6](https://jrsoftware.org/isinfo.php) (tùy chọn, dùng để đóng gói bộ cài `.exe`)

### Chạy & Kiểm thử bản C# (.NET 8 WPF)
```powershell
dotnet restore QuanLyInAn.Win\QuanLyInAn.sln
dotnet test QuanLyInAn.Win\QuanLyInAn.sln -c Release
dotnet run --project QuanLyInAn.Win\QuanLyInAn.Wpf\QuanLyInAn.Wpf.csproj
```

### Đóng gói bộ cài Windows (`.exe` & Portable `.zip`)
```powershell
powershell -ExecutionPolicy Bypass -File QuanLyInAn.Win\publish.ps1
iscc QuanLyInAn.Win\installer_csharp.iss
```

### Chạy & Kiểm thử bản Python (PySide6)
```powershell
pip install -r requirements.txt
$env:QT_QPA_PLATFORM = "offscreen"
python -m unittest discover -s tests -v
python run.py
```

---

## 🤝 Đóng góp & Báo lỗi

Rất hoan nghênh mọi đóng góp cải tiến phần mềm! Vui lòng xem [CONTRIBUTING.md](CONTRIBUTING.md) để biết quy ước commit (Conventional Commits) và quy trình Pull Request. Nếu gặp lỗi hoặc có đề xuất tính năng mới, hãy mở issue tại [GitHub Issues](https://github.com/bunreal210/QuanLyInAnTHPT/issues).

---

## 📝 Tác giả & Giấy phép

- **Tác giả:** Phạm Công Vinh (`bunreal210`)
- **Đơn vị:** Trường THPT Bắc Đông Quan
- **Vai trò:** Bí thư chi đoàn 11A5, Chủ tịch CLB Nghiên cứu Khoa học, STEM và Robotics
- **Giấy phép:** Phát hành theo giấy phép [MIT License](LICENSE) — © 2026 Phạm Công Vinh.
