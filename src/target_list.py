"""Generic target-account CSV/TXT loader for focused mailbox backup runs.

Allows any organization to supply a CSV (`Name,Email` or `Email`) or plain-text
list of email addresses to run a focused lowest-to-highest PST export batch
without loading the entire tenant directory.
"""

from __future__ import annotations

import csv
from pathlib import Path

from src.graph_client import MailboxInfo


def load_target_accounts_file(file_path: Path) -> list[MailboxInfo]:
    """Load deduplicated MailboxInfo entries from a CSV (Name,Email) or TXT email list."""
    if not file_path or not file_path.exists() or not file_path.is_file():
        return []

    items: list[MailboxInfo] = []
    seen: set[str] = set()

    with open(file_path, "r", encoding="utf-8-sig", newline="") as fh:
        if file_path.suffix.lower() == ".csv":
            reader = csv.DictReader(fh)
            fieldnames = [f.strip().lower() for f in (reader.fieldnames or [])]
            has_header = any(
                h in fieldnames for h in ("email", "mail", "address", "upn", "userprincipalname")
            )
            if has_header:
                for row in reader:
                    norm = {(k or "").strip().lower(): (v or "").strip() for k, v in row.items()}
                    addr = (
                        norm.get("email")
                        or norm.get("mail")
                        or norm.get("address")
                        or norm.get("upn")
                        or norm.get("userprincipalname")
                        or ""
                    )
                    if "@" not in addr:
                        continue
                    key = addr.lower()
                    if key in seen:
                        continue
                    seen.add(key)
                    name = norm.get("name") or norm.get("displayname") or norm.get("display_name") or addr
                    items.append(MailboxInfo(address=addr, display_name=name))
            else:
                fh.seek(0)
                for row_cells in csv.reader(fh):
                    for cell in row_cells:
                        addr = (cell or "").strip()
                        if "@" in addr and addr.lower() not in seen:
                            seen.add(addr.lower())
                            items.append(MailboxInfo(address=addr, display_name=addr))
                            break
        else:
            for line in fh:
                raw = line.strip()
                if not raw or raw.startswith("#"):
                    continue
                if "," in raw:
                    parts = [p.strip() for p in raw.split(",", 1)]
                    if "@" in parts[1]:
                        name, addr = parts[0], parts[1]
                    elif "@" in parts[0]:
                        addr, name = parts[0], parts[1]
                    else:
                        continue
                else:
                    addr, name = raw, raw
                if "@" in addr and addr.lower() not in seen:
                    seen.add(addr.lower())
                    items.append(MailboxInfo(address=addr, display_name=name or addr))

    return items
