# Security Policy

## Credential & Data-Safety Design

`m365-pst-backup-suite` is designed to operate locally with zero telemetry and strict source-mailbox safety:

- **No passwords stored or requested:** Authentication uses interactive browser MFA / passkey sign-in via Microsoft Entra ID (MSAL public client) and Exchange Online PowerShell (`Connect-ExchangeOnline`), or the operator's already-signed-in Classic Outlook profile.
- **No client secrets:** OAuth flows use public-client authentication only. Organizations can optionally register their own Entra ID Public Client Application and enter its Client ID under **Settings**.
- **Encrypted local token cache:** When Microsoft Graph sign-in is used, MSAL token caches are encrypted on disk with Windows DPAPI (`CryptProtectData`) and restricted via NTFS ACLs to the current Windows user only.
- **Secret redaction in logs:** Logging filters automatically redact `Bearer` tokens, JWTs, refresh tokens, and credential-like key/value pairs before writing to disk or the UI console.
- **Strictly read-only against source mailboxes:** Export engines never delete, move, modify, or change read/unread flags on source Exchange Online items.
- **Verified cloud cleanup:** Local `.pst` deletion after Google Drive or OneDrive upload occurs **only** after verifying exact remote byte-size and checksum (MD5) match and persisting the completion record to SQLite and `_completed_accounts.json`.

## What Never Belongs in This Repository

Do not commit any of the following to version control (all are excluded by `.gitignore`):

- `rclone.conf`, `*.dpapi`, `config.json`, `cloud_manager_config.json`, `.env`
- `state.db`, `_completed_accounts.json`, `*.log`
- Exported mailbox files (`*.pst`, `*.eml`, `*.msg`) or real tenant employee CSV lists

## Reporting a Vulnerability

If you discover a security issue, please open a private security advisory on GitHub rather than posting exploit details publicly.
