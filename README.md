# Leonardo Engineer Studio v2.2.2

**VI:** Bộ công cụ kỹ thuật độc lập trên Windows để dịch bản vẽ CAD, Excel, Word bằng AI (ChatGPT & Claude), quản lý vùng in theo **Excel Page Break View**, **Live PDF Preview**, gắn Header kèm Logo ngay đầu bảng tính, và xuất PDF chuẩn nét.  
**EN:** A standalone Windows engineering suite for CAD, Excel & Word AI translation (ChatGPT & Claude), interactive **Excel Page Break View**, **Live PDF Preview**, table-anchored logo headers, and multi-format PDF printing.

---

## Tính năng chính / Features

| Tiếng Việt | English |
|---|---|
| Giao diện **Habsburg Obsidian Golden** + icon Đại Bàng Hoàng Gia (cờ lê & tua-vít) | **Habsburg Obsidian Golden** UI with Imperial Eagle crest icon |
| **Excel Page Break View & Live PDF Preview** trực tiếp trong app (kéo chọn Print Area, bật/tắt H/V Page Break, bật/tắt Sheet trống, xem trước PDF ngay) | Interactive **Excel Page Break View & Live PDF Preview** right inside Studio |
| **Table-Anchored Logo Header (`TableTop`)**: tự bắt đúng bề rộng cột của bảng tính hiện hữu ngay trên dòng đầu bảng (không đè chữ, không nổi giữa trang trống), hỗ trợ lặp lại mỗi trang | **Table-Anchored Logo Header (`TableTop`)**: inserts crisp 3-zone banner & Logo directly above the detected table width (`firstCol..lastCol`), with zero text overlap |
| Tích hợp **ChatGPT & Claude WebView** lưu phiên đăng nhập & tự nối File 1 → File N | Persistent **ChatGPT & Claude** WebViews with uninterrupted Auto-Queue |
| **1 File = 1 Batch** chạy liên tục trong cùng đoạn chat, kết hợp **Global TM** | **1-File-1-Batch** same-chat continuity with Global Translation Memory |
| Dịch **DWG/DXF**, tự chuẩn hóa font Unicode (`Arial`), **Smart Title-Block Shield** | Native **DWG/DXF** patching, `Arial` Unicode normalization & Smart Title-Block Shield |
| Dịch **Excel (`.xls/.xlsx/.xlsm/.xlsb/.xltx/.xltm`)** & **Word (`.doc/.docx/.docm/.rtf`)** qua Office COM / OpenXML, giữ công thức & macro VBA | **All Excel & Word formats** via native Office COM + OpenXML fallback, preserving formulas & VBA macros |
| **Smart Feature Locking**: tự khóa các mục không phù hợp theo loại file đang đưa vào | **Smart Feature Locking** adapts UI controls to CAD-only, Office-only, or mixed queues |
| **Print PDF Studio**: xuất PDF cho **tất cả file** (CAD vector, Excel có tự bắt bảng & bỏ Sheet trống, Word) theo khổ giấy `A0–A4`, Đa sắc / Đơn sắc | **Universal PDF Printing** across DWG/DXF, Excel & Word (`A0–A4`, Color/Monochrome/Grayscale, Zoom / Fit-to-Page) |
| Trình cài đặt Desktop 1-click & **Cập nhật trực tuyến từ GitHub Releases** | One-click Desktop installer & Online **GitHub Releases Auto-Updater** |

---

## Yêu cầu / Requirements

- Windows 10 / 11 (x64) + .NET Framework 4.8 (tích hợp sẵn trên Windows)
- Microsoft Edge WebView2 Runtime (tích hợp sẵn trên Windows 10/11 hiện đại)
- Tài khoản ChatGPT và/hoặc Claude (đăng nhập trực tiếp trong ứng dụng)
- AutoCAD (`accoreconsole.exe`) hoặc ODA File Converter để xử lý `.dwg` và in `.pdf` (Excel/Word/DXF chạy không cần AutoCAD)

---

## Cài đặt Desktop nhanh / Desktop Installation

1. Tải `LeonardoEngineerStudio-Setup.zip` từ [GitHub Releases](https://github.com/baonguyenduong254-cmd/leonardo-engineer-studio/releases).
2. Giải nén và chạy **`installer\Install.bat`** (hoặc `.\installer\Install-LeonardoEngineerStudio.ps1`).
3. Mở shortcut **Leonardo Engineer Studio** trên Desktop hoặc Start Menu.

---

## Build từ mã nguồn / Build from Source

```powershell
# 1. Khôi phục WebView2 SDK (nếu clone mới từ GitHub)
.\scripts\restore_wv2.ps1

# 2. Biên dịch single-file LeonardoEngineerStudio.exe (C# 5.0 / .NET 4.8)
.\build.ps1

# 3. Chạy bộ kiểm thử tự động 29 bước (CAD, Excel Page Break View, Native Fit 1x1, Selective Sheets, Table Header, Live PDF, Word COM)
.\LeonardoEngineerStudio.exe --selftest
```

---

## Cập nhật trực tuyến / Online Auto-Update

Trong ứng dụng, bấm nút **`v2.2.2 · Update`** ở góc trên để kiểm tra và tự động tải phiên bản mới nhất từ [`baonguyenduong254-cmd/leonardo-engineer-studio`](https://github.com/baonguyenduong254-cmd/leonardo-engineer-studio/releases).
