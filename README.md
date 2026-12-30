# M365 Mailbox PST Backup Suite

A local, read-only Windows desktop suite for backing up Microsoft 365 / Exchange Online mailboxes to genuine Unicode `.pst` files (or RFC 822 `.eml` archives) and managing verified cloud offload to **Google Drive** or **Microsoft OneDrive**.

Works for **any individual or any Microsoft 365 organization** out of the box — zero hardcoded tenant IDs, zero embedded credentials, zero telemetry.

---

## Included Applications

### 1. M365 Mailbox PST Downloader (`src/main.py` → `M365-PST-Downloader.exe`)
- **Two Export Engines:**
  - **Engine A — Classic Outlook COM (`.pst`):** Produces genuine, directly openable Unicode `.pst` files preserving Mail, Calendar, Contacts, and Tasks. Works with **zero Microsoft Graph permissions** by connecting read-only to a signed-in Classic Outlook for Windows profile.
  - **Engine B — Microsoft Graph (`.eml`):** Downloads RFC 822 `.eml` messages preserving folder hierarchy plus `metadata.json` (explicitly labelled `(EML, not PST)`). Supports Full, Recent (date-range `$filter`), and Incremental (`deltaLink`) modes.
- **Wave Delegation Pipeline (Batch-of-10 Automation):**
  - Uses a persistent Exchange Online PowerShell (`Connect-ExchangeOnline`) browser MFA/passkey session to delegate `FullAccess` in configurable waves (default: 10 mailboxes at a time), export them, and optionally revoke completed batches so Classic Outlook never hits its 32-store AutoMapping limit.
  - Silently grants `CanViewPrivateItems` when supported to unlock native `Folder.CopyTo()` ("Turbo CopyTo", 10×–20× faster than item-by-item export), with automatic per-folder fallback.
- **Global Smallest-to-Biggest Ordering & Target CSV Mode:**
  - Automatically queries Exchange Online mailbox sizes (and caches them in SQLite) to export pending mailboxes from smallest to largest.
  - Load any custom subset of accounts with the **Target CSV** button (see [examples/target_accounts.example.csv](examples/target_accounts.example.csv)).
- **Resumable & Duplicate-Safe:**
  - Tracks completed accounts in local SQLite (`state.db`) and a portable `_completed_accounts.json` ledger inside the destination folder so completed accounts are skipped even after moving/deleting local `.pst` files or switching PCs.
  - Optionally reads your Google Drive backup folder before starting to skip accounts already safely uploaded online.
  - Built-in binary `!BDN` PST header verification, empty 265 KB stub detection, and one-click **Sanitize** cleanup.
- **Workstation & Server Resilience:**
  - Windows kernel `PowerCreateRequest` + `SetThreadExecutionState` + `ShutdownBlockReasonCreate` guard prevents sleep, Modern Standby, and idle restarts during long unattended backups.
  - High-Power CPU priority + Windows 11 EcoQoS throttling disable for `OUTLOOK.EXE` and the downloader, with automatic Outlook RAM recycling between exports.
  - Optional hourly HTML status heartbeat email sent via Classic Outlook.

### 2. M365 PST Cloud Manager (`src/cloud_manager_main.py` → `M365-PST-Cloud-Manager.exe`)
A separate standalone companion app that manages cloud storage without interfering with active PST exports:
- **Zero-Interference Not-In-Use Gate:** Uses Win32 `CreateFileW(..., dwShareMode=0)` + idle-time check + `.exporting` marker detection to upload **only** completed, unlocked `.pst` files.
- **Continuous Sync (1 Copy Online • Empty Offline):**
  - Checks online storage, auto-deduplicates duplicate filenames (keeping the largest copy), skips re-uploading files whose exact size + MD5 already exist online, uploads new `.pst` files with resumable 64 MB chunks, verifies exact remote size + MD5, updates SQLite + `_completed_accounts.json`, and deletes the local copy to reclaim disk space.
  - Automatically throttles bandwidth while the PST Downloader is actively exporting and lifts to full speed when idle.
- **Google Drive & OneDrive Management Tabs:**
  - Inspect remote quota, health (valid, duplicate, 265 KB stub, `.inprogress`), download back to PC, move bad files to `_Quarantine_Invalid`, dedupe, delete to Trash, or empty Trash.
  - **Account Coverage Audit:** Side-by-side comparison of Cloud vs. Local Disk vs. Tenant Directory, one-click **Sync Ledger from Google Drive**, and CSV audit report export.

---

## Requirements

- **OS:** Windows 10 or Windows 11 (64-bit)
- **Python:** Python 3.11+ (only needed to run from source or build `.exe` files)
- **For Engine A (`.pst` export):** **Classic Outlook for Windows** installed and signed into an operator mailbox (the web-based "New Outlook for Windows" does not expose COM MAPI automation).
- **For Wave Auto-Delegation / Load Exchange:** Exchange Online Administrator role + `ExchangeOnlineManagement` PowerShell module (can be installed in CurrentUser scope directly from the app's **Delegation** dialog — no Windows admin rights needed).
- **For Cloud Upload (optional):** No manual setup required — clicking **Connect GDrive** / **Connect OneDrive** automatically downloads the official `rclone` binary into `%LOCALAPPDATA%\M365-PST-Downloader\bin\` and opens browser OAuth.

---

## Quick Start

### 1. Install Dependencies
Clone the repository and run the setup script:
```bat
git clone https://github.com/amourab/m365-pst-backup-suite.git
cd m365-pst-backup-suite
install.bat
```

### 2. Run from Source
```bat
:: Launch M365 Mailbox PST Downloader
.venv\Scripts\python.exe -m src.main

:: Launch M365 PST Cloud Manager (separate standalone tool)
.venv\Scripts\python.exe -m src.cloud_manager_main
```

### 3. Build Standalone Windows Executables (`.exe`)
```bat
build.bat
```
This builds two portable single-file executables in `dist\`:
- `dist\M365-PST-Downloader.exe`
- `dist\M365-PST-Cloud-Manager.exe`

---

## Configuring for Your Organization

All configuration is stored locally in `%LOCALAPPDATA%\M365-PST-Downloader\` (`config.json` and `cloud_manager_config.json`) — never inside the repository:

1. **Classic Outlook Zero-Graph Mode (Fastest Setup):**
   - Open Classic Outlook signed into your Microsoft 365 account.
   - Launch **M365 Mailbox PST Downloader** and click **Use Signed-In Classic Outlook Profile**.
   - Click **Load Exchange** to pull all tenant mailboxes via Exchange Online PowerShell, or click **Target CSV** to load a specific CSV/TXT file (format shown in [examples/target_accounts.example.csv](examples/target_accounts.example.csv)).
   - Pick a local destination folder outside OneDrive (e.g., `C:\MailboxBackups` or `D:\MailboxBackups`) and click **Start Export**.
2. **Optional Microsoft Graph Mode (Engine B `.eml`):**
   - Open **Settings** and leave **Tenant domain / ID** as `organizations` (works for any Microsoft 365 tenant) or enter your specific tenant domain (e.g., `contoso.onmicrosoft.com`) or Tenant GUID.
   - By default, the app uses Microsoft's first-party public client ID (`14d82eec-204b-4c2f-b7e8-296a70dab67e`, Microsoft Graph Command Line Tools) with **no client secret**. Organizations that prefer a custom Entra ID App Registration can create a Public Client app with redirect URI `http://localhost`, delegated scopes `User.Read`, `Mail.Read`, `MailboxSettings.Read` (and optionally `Mail.Read.Shared`, `User.ReadBasic.All`), and paste its Application (client) ID into **Settings**.
3. **Optional Google Drive / OneDrive Sync:**
   - Open **M365 PST Cloud Manager**, paste your Google Drive folder URL (e.g., `https://drive.google.com/drive/folders/<FOLDER_ID>`) or choose **OneDrive** and enter a folder name (e.g., `MailboxBackups`), click **Connect**, and click **Start Continuous Sync**.
4. **Optional Classic Outlook Trust Center Tip (for Unattended Turbo CopyTo):**
   - To avoid Outlook's "A program is trying to access data from Outlook" security prompt during long unattended exports, launch Classic Outlook once as Administrator → **File → Options → Trust Center → Trust Center Settings → Programmatic Access** → ensure antivirus status is Valid or choose **Never warn me about suspicious activity**.

---

## Running the Automated Test Suite

```bat
.venv\Scripts\python.exe -m pytest -v
```
All tests run offline using deterministic stubs (no live Microsoft 365 or Google Drive credentials required).

---

## Security & Read-Only Guarantees

- **Strictly read-only** against source Exchange Online mailboxes (never deletes, moves, or changes read/unread state on source mail).
- **Zero stored passwords or secrets** (interactive MFA/passkey browser sign-in + Windows DPAPI-encrypted local token cache).
- **Secret-redacting logs** strip any `Bearer` token, JWT, or credential pattern before writing to disk.
- See [SECURITY.md](SECURITY.md) for full details.

---

## License

Released under the [MIT License](LICENSE).
