# Leonardo Engineer Studio v2.0.0

**VI:** Bộ công cụ kỹ thuật độc lập trên Windows để dịch bản vẽ CAD, Excel, Word bằng AI (ChatGPT & Claude), làm đẹp layout CAD và xuất PDF vector.  
**EN:** A standalone Windows engineering suite for CAD, Excel & Word AI translation (ChatGPT & Claude), CAD layout optimization, and vector PDF printing.

---

## Tính năng chính / Features

| Tiếng Việt | English |
|---|---|
| Giao diện **Habsburg Obsidian Golden** + icon Đại Bàng Hoàng Gia (cờ lê & tua-vít) | **Habsburg Obsidian Golden** UI with Imperial Eagle crest icon |
| Tích hợp **ChatGPT & Claude WebView** lưu phiên đăng nhập | Persistent embedded **ChatGPT & Claude** WebViews |
| **1 File = 1 Batch** chạy liên tục trong cùng đoạn chat, kết hợp **Global TM** | **1-File-1-Batch** same-chat continuity with Global Translation Memory |
| Dịch **DWG/DXF**, tự chuẩn hóa font Unicode (`Arial`), **Smart Title-Block Shield** | Native **DWG/DXF** patching, `Arial` Unicode normalization & Smart Title-Block Shield |
| Dịch **Excel (`.xlsx`)** & **Word (`.docx`)** giữ nguyên định dạng OpenXML | **Excel (`.xlsx`)** & **Word (`.docx`)** OpenXML translation preserving styling |
| **Custom Header Studio** chèn header tùy chỉnh vào Excel & Word (`{FILE}`, `{DATE}`, `{PAGE}/{PAGES}`) | Custom Header injection for Excel & Word with dynamic tokens |
| Quy trình **Auto Run Pipeline 1-Click** (Scan → Dịch → Căn lề → Xuất file) | Zero-touch **One-Click Auto Pipeline** (Scan → Translate → Layout Audit → Export) |
| **Layout Beautifier**: tự co chữ (`WidthFactor`) & nhờ AI rút gọn câu tràn khung | **CAD Layout Beautifier**: auto-fit `WidthFactor` & AI overflow condensation |
| **Print PDF Studio**: xuất PDF vector theo khổ giấy `A0–A4`, Đa sắc / Đơn sắc, khớp khung bản vẽ | **Vector PDF Printing** via AutoCAD Core Console (`A0–A4`, Color/Monochrome/Grayscale, Extents/Layout) |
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

# 3. Chạy bộ kiểm thử tự động 20 bước (CAD, Excel, Word, Header, Layout, Updater, PDF Print)
.\LeonardoEngineerStudio.exe --selftest
```

---

## Cập nhật trực tuyến / Online Auto-Update

Trong ứng dụng, bấm nút **`v2.0.0 · Update`** ở góc trên để kiểm tra và tự động tải phiên bản mới nhất từ [`baonguyenduong254-cmd/leonardo-engineer-studio`](https://github.com/baonguyenduong254-cmd/leonardo-engineer-studio/releases).
