# ANSI X12 837P / 835 File Viewer

A local, read-only Windows desktop application for viewing, searching, and analyzing **ANSI ASC X12 v5010 837P** (Professional Claims) and **835** (Electronic Remittance Advice / ERA) files.

Built in **100% pure Windows PowerShell 5.1 + Windows Forms + built-in .NET Framework 4.x** — zero external modules, zero admin rights, and zero C# compilation required.

## Key Features

- **Read-Only & Persistent Local Cache:** Drag and drop multiple `.837`, `.clm`, `.835`, or `.txt` files (or folders) anywhere on the window. Original files are never modified; parsed indexes (`.index.tsv.gz`) and segments (`.segments.gz`) are GZip-compressed into `%LOCALAPPDATA%\837_835_Viewer\cache` (~74–82% smaller), automatically restored on reopen, and bounded in RAM via an LRU segment cache. Re-dropping already-loaded files is skipped instantly without spawning workers.
- **Responsive Multi-Core Import:** Loads and indexes multiple large EDI files on background PowerShell RunspacePool worker threads with a live progress bar and Cancel button so the UI stays responsive even on slower workstations.
- **Multi-View Workspace:**
  - **837P Tab (`Claim | File`):** VirtualMode claim table with 15 columns (`Invoice`, `Patient`, `Member`, `Member ID`, `Rel`, `Filing P/S/T`, `DOS`, `Lines`, `Charges`, `Freq`, `ICN`, `Payer`, `Payer ID`, `Remarks`, `Source File`), graphical **Claim Details** / **ANSI X12** bottom pane (with line-level Rendering Provider, NDC codes, and collapsible COB), floating **Pop-Out / Pop-In** pane, and a **File** summary view with ISA metadata and drill-down.
  - **835 Tab (`Invoice | Check | File`):** Color-coded remittance table (`Denied`, `Reversal`, `Paid`, `Forwarded`), **Claim-Linked PLB** matching (by Invoice `CLP01`, Payer ICN `CLP07`, or claim-level `REF`), dedicated **Check** view (dates, totals, check balance reconciliation math, and a VirtualMode check-level PLB table), and **File** summary view.
- **Instant 837P ↔ 835 Cross-Jump:** When matching invoices are loaded across both tabs, right-click any row or click **`Jump to 835 (N)`** / **`Jump to 837P (N)`** in the preview bar to jump directly between the billed claim and its remittance payment(s).
- **Paper-Style CMS-1500 & EOB Drill-Downs:** Double-click any 837P claim to open a paper-layout **CMS-1500 View** (with 6-line pagination and COB drawer), or any 835 invoice to open the full **EOB View**.
- **Fast Search, Sorting & Export:** Press **Enter** or click **`→`** to search across thousands of claims/invoices, sort columns via `.NET Array::Sort`, right-click any cell/row to copy (`Ctrl+C`), and export filtered results to CSV.

## Requirements

- Windows 10 / 11
- Windows PowerShell 5.1 (built into Windows)

## Quick Start & Distributing to Coworkers

1. Place this folder anywhere (local drive, OneDrive, or a shared network drive).
2. Double-click **`Install-Shortcut.cmd`** once (no admin rights required). This unblocks downloaded scripts and creates an **`ANSI X12 Viewer`** Desktop shortcut with a custom icon pointing back to this folder.
3. Move or pin that shortcut anywhere (Desktop, Taskbar, Start Menu, or another folder) — or drag and drop 837P/835 files directly onto the icon. *(If you ever move the app folder itself, just run `Install-Shortcut.cmd` again.)*

You can also launch directly via `Launch-Viewer.cmd` or PowerShell:

```powershell
.\src\Start-Viewer.ps1
```

Or pass one or more file or folder paths directly:

```powershell
.\src\Start-Viewer.ps1 "C:\path\to\file1.837" "C:\path\to\file2.835"
```

## Project Structure

- `Launch-Viewer.cmd` — Launches the viewer directly (supports dragging & dropping EDI files onto it)
- `Install-Shortcut.cmd` — One-click Desktop shortcut creator & script unblocker (no admin rights)
- `assets/` — Multi-resolution `app.ico` and header `app-icon.png`
- `src/` — Application source scripts:
  - `Start-Viewer.ps1` / `Install-Shortcut.ps1` — STA-mode desktop launcher & shortcut setup script
  - `X12.Core.ps1` — Delimiter detection, streaming segment reader, envelope validation, and X12 code lookups
  - `X12.Cache.ps1` — Local GZip index/segment cache and unified in-memory session store
  - `X12.837P.ps1` — Two-tier 837P indexer (Tier 1) and on-demand full claim parser (Tier 2)
  - `X12.835.ps1` — Two-tier 835 ERA indexer, financial reconciliation, and claim/check detail parser
  - `UI.MainForm.ps1` — Tabbed WinForms claim & remittance browser
  - `UI.ViewsAndAsync.ps1` — Fast `.NET Array::Sort`, RunspacePool async import/restore, Check View, and File Views
  - `UI.Cms1500Form.ps1` — Paper-layout CMS-1500 claim view
  - `UI.EobForm.ps1` — Remittance / EOB detail view
- `tests/` — Automated verification suites (`Test-837P.ps1`, `Test-835.ps1`, `Test-UI.ps1`, `Test-Milestones3to5.ps1`; require de-identified test files placed locally under `test-files/deid/`, which is excluded from Git)

## Privacy Note

This repository intentionally excludes all EDI sample/test files (`test-files/`, `*.837`, `*.835`, `*.clm`) and local specifications via `.gitignore`. All EDI processing happens 100% locally on your machine.
