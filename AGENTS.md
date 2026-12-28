# Quy tắc làm việc cho repo QuanLyInAnTHPT

## Quy tắc bắt buộc khi Commit & Push: Luôn đẩy kèm GitHub Release
- Mỗi khi người dùng yêu cầu **commit / push** thay đổi mã nguồn hoặc phát hành phiên bản mới trong repo này, **luôn luôn** thực hiện đồng thời việc đóng gói và đẩy kèm **GitHub Release** (`gh release create`):
  1. **Tăng phiên bản (SemVer)** đồng bộ tại:
     - `QuanLyInAn.Win/QuanLyInAn.Wpf/QuanLyInAn.Wpf.csproj` (`<Version>`)
     - `QuanLyInAn.Win/installer_csharp.iss` (`#define MyAppVersion`)
     - `installer.iss` (`#define MyAppVersion`)
     - `scripts/build_exe.py` (`QuanLyInAn_Setup_v*.exe`)
     - `scripts/build_installer.py` (`QuanLyInAn_Setup_v*.exe`)
     - `version_info.txt` (`filevers`, `prodvers`, `FileVersion`, `ProductVersion`)
     - `README.md` (mục tải về & cài đặt)
     - `CHANGELOG.md` (ghi rõ thay đổi của phiên bản mới)
  2. **Kiểm thử** trước khi đóng gói:
     - `dotnet test QuanLyInAn.Win\QuanLyInAn.sln`
     - `python -m unittest discover -s tests -v` (nếu có thay đổi phần Python)
  3. **Đóng gói bản phát hành C# (.NET 8 WPF)**:
     - Chạy `powershell -ExecutionPolicy Bypass -File "QuanLyInAn.Win\publish.ps1"` (tạo `publish\win-x64` và `publish\QuanLyInAn_Windows_Portable_v<Version>.zip`).
     - Chạy Inno Setup (`ISCC.exe "QuanLyInAn.Win\installer_csharp.iss"`) để tạo `publish\QuanLyInAn_Setup_v<Version>.exe`.
     - Sao chép 2 file `.exe` và `.zip` vào thư mục `release\` (thư mục này đã được `.gitignore`, không commit file binary lớn vào git).
  4. **Commit, gắn tag & đẩy lên GitHub**:
     - Commit theo chuẩn Conventional Commits (`fix:`, `feat:`, `build(release):`, ...).
     - Không commit file CSDL cục bộ (`data/*.db`) hoặc file tạm không liên quan.
     - Tạo tag phiên bản `v<Version>` (ví dụ `git tag -a v3.1.2 -m "..."`) và đẩy cả `main` lẫn tag (`git push origin main --tags`).
  5. **Tạo GitHub Release** kèm đủ 2 asset:
     - Dùng `gh release create v<Version> "QuanLyInAn.Win\publish\QuanLyInAn_Setup_v<Version>.exe" "QuanLyInAn.Win\publish\QuanLyInAn_Windows_Portable_v<Version>.zip" --title "..." --notes "..." --latest`.
     - Ghi chú phát hành bằng tiếng Việt rõ ràng, có bảng dung lượng thực tế của 2 file `.exe` và `.zip`.
