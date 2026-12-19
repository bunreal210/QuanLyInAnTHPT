# Contributing to QuanLyInAnTHPT

Thank you for your interest in contributing to **Quản Lý In Ấn THPT**!

## Development Setup

1. **Primary app (.NET 8 WPF):**
   - Requires Windows 10/11 (x64) and [.NET 8 SDK](https://dotnet.microsoft.com/download/dotnet/8.0).
   - Restore & run tests:
     ```powershell
     dotnet restore QuanLyInAn.Win\QuanLyInAn.sln
     dotnet test QuanLyInAn.Win\QuanLyInAn.sln -c Release
     ```
2. **Legacy Python app (PySide6):**
   - Requires Python 3.11+.
   - Install dependencies & run tests:
     ```powershell
     pip install -r requirements.txt
     $env:QT_QPA_PLATFORM = "offscreen"
     python -m unittest discover -s tests -v
     ```

## Branching & Commit Guidelines

- Create a feature or fix branch from `main` (e.g. `feat/paper-stats`, `fix/excel-export`).
- Write commit messages in **English** using [Conventional Commits](https://www.conventionalcommits.org/):
  - `feat:` new feature
  - `fix:` bug fix
  - `docs:` documentation updates
  - `refactor:` code refactoring without behavior change
  - `test:` adding or updating tests
  - `build:` build scripts, packaging, or dependencies
  - `chore:` repository maintenance
- Never commit runtime databases (`*.db`), logs (`*.log`), or built binaries (`*.exe`, `*.zip`). Attach release binaries to GitHub Releases instead.

## Pull Request Checklist

- [ ] Both `.NET` (`dotnet test`) and `Python` (`python -m unittest discover -s tests`) test suites pass locally.
- [ ] Changes affecting database schema include backward-compatible migrations.
- [ ] `CHANGELOG.md` is updated for user-facing changes.
- [ ] No unrelated binaries, temp files, or local configuration files are included in the diff.
