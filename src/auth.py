"""MSAL interactive browser authentication with DPAPI-encrypted token cache.

Hard constraints honoured:
- Interactive system browser sign-in supporting passkeys / FIDO2 / MFA.
- Delegated access only; zero client secrets embedded.
- No passwords ever asked for, stored, or logged.
- Token cache encrypted at rest with Windows DPAPI (CryptProtectData).
- Token cache file NTFS permissions restricted to the current Windows user.
- Silent refresh with explicit re-sign-in prompt when refresh token expires.
"""

from __future__ import annotations

import ctypes
import ctypes.wintypes as wintypes
import logging
import os
import threading
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Callable, Optional

import msal

from src.config import (
    AUTHORITY_BASE,
    CORE_GRAPH_SCOPES,
    DEFAULT_CLIENT_ID,
    DEFAULT_TENANT,
    EXTENDED_GRAPH_SCOPES,
    get_cache_dir,
)

logger = logging.getLogger("m365_pst.auth")

# Windows DPAPI constant: never display a UI prompt during encrypt/decrypt
CRYPTPROTECT_UI_FORBIDDEN = 0x01


class AuthError(Exception):
    """Base authentication error with operator-facing guidance."""


class SignInExpiredError(AuthError):
    """Raised when silent token refresh fails and interactive sign-in is required."""


class GraphPermissionError(AuthError):
    """Raised when Microsoft Graph refuses delegated access to a mailbox."""

    def __init__(
        self,
        mailbox: str,
        status_code: int,
        error_code: str,
        error_message: str,
        admin_consent_steps: str,
    ) -> None:
        self.mailbox = mailbox
        self.status_code = status_code
        self.error_code = error_code
        self.error_message = error_message
        self.admin_consent_steps = admin_consent_steps
        super().__init__(
            f"Mailbox '{mailbox}': Microsoft Graph refused access "
            f"(HTTP {status_code}, {error_code}: {error_message}). "
            f"{admin_consent_steps}"
        )


@dataclass
class SignedInAccount:
    """Operator identity displayed in the GUI."""

    display_name: str
    username: str
    tenant_id: str
    home_account_id: str
    granted_scopes: list[str]


class _DATA_BLOB(ctypes.Structure):
    _fields_ = [
        ("cbData", wintypes.DWORD),
        ("pbData", ctypes.POINTER(ctypes.c_char)),
    ]


def dpapi_protect(plaintext: bytes) -> bytes:
    """Encrypt bytes using Windows DPAPI bound to the current Windows user."""
    if os.name != "nt":
        raise RuntimeError("Windows DPAPI is only supported on Windows.")
    if not plaintext:
        return b""

    crypt32 = ctypes.windll.crypt32
    kernel32 = ctypes.windll.kernel32

    crypt32.CryptProtectData.argtypes = [
        ctypes.POINTER(_DATA_BLOB),
        wintypes.LPCWSTR,
        ctypes.POINTER(_DATA_BLOB),
        wintypes.LPVOID,
        wintypes.LPVOID,
        wintypes.DWORD,
        ctypes.POINTER(_DATA_BLOB),
    ]
    crypt32.CryptProtectData.restype = wintypes.BOOL
    kernel32.LocalFree.argtypes = [wintypes.HLOCAL]
    kernel32.LocalFree.restype = wintypes.HLOCAL

    buf = ctypes.create_string_buffer(plaintext, len(plaintext))
    blob_in = _DATA_BLOB(len(plaintext), ctypes.cast(buf, ctypes.POINTER(ctypes.c_char)))
    blob_out = _DATA_BLOB()

    ok = crypt32.CryptProtectData(
        ctypes.byref(blob_in),
        "M365-PST-Downloader Token Cache",
        None,
        None,
        None,
        CRYPTPROTECT_UI_FORBIDDEN,
        ctypes.byref(blob_out),
    )
    if not ok:
        err = ctypes.GetLastError()
        raise OSError(f"Windows DPAPI CryptProtectData failed (error {err}).")

    try:
        return ctypes.string_at(blob_out.pbData, blob_out.cbData)
    finally:
        kernel32.LocalFree(blob_out.pbData)


def dpapi_unprotect(ciphertext: bytes) -> bytes:
    """Decrypt Windows DPAPI-protected bytes for the current Windows user."""
    if os.name != "nt":
        raise RuntimeError("Windows DPAPI is only supported on Windows.")
    if not ciphertext:
        return b""

    crypt32 = ctypes.windll.crypt32
    kernel32 = ctypes.windll.kernel32

    crypt32.CryptUnprotectData.argtypes = [
        ctypes.POINTER(_DATA_BLOB),
        ctypes.POINTER(wintypes.LPWSTR),
        ctypes.POINTER(_DATA_BLOB),
        wintypes.LPVOID,
        wintypes.LPVOID,
        wintypes.DWORD,
        ctypes.POINTER(_DATA_BLOB),
    ]
    crypt32.CryptUnprotectData.restype = wintypes.BOOL
    kernel32.LocalFree.argtypes = [wintypes.HLOCAL]
    kernel32.LocalFree.restype = wintypes.HLOCAL

    buf = ctypes.create_string_buffer(ciphertext, len(ciphertext))
    blob_in = _DATA_BLOB(len(ciphertext), ctypes.cast(buf, ctypes.POINTER(ctypes.c_char)))
    blob_out = _DATA_BLOB()

    ok = crypt32.CryptUnprotectData(
        ctypes.byref(blob_in),
        None,
        None,
        None,
        None,
        CRYPTPROTECT_UI_FORBIDDEN,
        ctypes.byref(blob_out),
    )
    if not ok:
        err = ctypes.GetLastError()
        raise OSError(f"Windows DPAPI CryptUnprotectData failed (error {err}).")

    try:
        return ctypes.string_at(blob_out.pbData, blob_out.cbData)
    finally:
        kernel32.LocalFree(blob_out.pbData)


def restrict_file_to_current_user(file_path: Path) -> bool:
    """Restrict NTFS ACL on file_path to ONLY the current Windows user.

    Returns True when ACL restriction succeeds. Works without administrator rights
    because the current user owns files created in their own profile directory.
    """
    if os.name != "nt" or not file_path.exists():
        return False
    try:
        import ntsecuritycon
        import win32api
        import win32security

        username = win32api.GetUserNameEx(win32api.NameSamCompatible)
        user_sid, _, _ = win32security.LookupAccountName(None, username)

        sd = win32security.SECURITY_DESCRIPTOR()
        dacl = win32security.ACL()
        dacl.AddAccessAllowedAce(
            win32security.ACL_REVISION,
            ntsecuritycon.FILE_ALL_ACCESS,
            user_sid,
        )
        # Protected DACL (no inherited ACEs from parent folder)
        sd.SetSecurityDescriptorDacl(1, dacl, 0)
        sd.SetSecurityDescriptorControl(
            win32security.SE_DACL_PROTECTED,
            win32security.SE_DACL_PROTECTED,
        )
        win32security.SetFileSecurity(
            str(file_path),
            win32security.DACL_SECURITY_INFORMATION,
            sd,
        )
        return True
    except Exception as exc:
        logger.warning("Could not apply strict NTFS ACL via win32security: %s", exc)
        return False


class DPAPIPersistedTokenCache:
    """Thread-safe MSAL SerializableTokenCache encrypted on disk with DPAPI."""

    def __init__(self, cache_file: Path) -> None:
        self.cache_file = cache_file
        self.cache = msal.SerializableTokenCache()
        self._lock = threading.RLock()
        self._load()

    def _load(self) -> None:
        with self._lock:
            if not self.cache_file.exists():
                return
            try:
                encrypted = self.cache_file.read_bytes()
                if not encrypted:
                    return
                raw = dpapi_unprotect(encrypted).decode("utf-8")
                self.cache.deserialize(raw)
                logger.info("Loaded DPAPI-encrypted MSAL token cache from %s", self.cache_file.name)
            except Exception as exc:
                # Corrupt or wrong-user DPAPI blob: discard cleanly and require fresh login
                logger.warning(
                    "Could not decrypt existing token cache (%s); starting fresh cache.",
                    exc,
                )
                self.cache = msal.SerializableTokenCache()

    def save(self) -> None:
        with self._lock:
            if not self.cache.has_state_changed:
                return
            self.cache_file.parent.mkdir(parents=True, exist_ok=True)
            serialized = self.cache.serialize().encode("utf-8")
            encrypted = dpapi_protect(serialized)

            tmp = self.cache_file.with_suffix(".tmp")
            tmp.write_bytes(encrypted)
            restrict_file_to_current_user(tmp)
            tmp.replace(self.cache_file)
            restrict_file_to_current_user(self.cache_file)

    def clear(self) -> None:
        with self._lock:
            self.cache = msal.SerializableTokenCache()
            if self.cache_file.exists():
                try:
                    self.cache_file.unlink()
                except OSError as exc:
                    logger.warning("Could not delete token cache file: %s", exc)


def format_graph_permission_error(
    mailbox: str,
    status_code: int,
    error_code: str,
    error_message: str,
) -> GraphPermissionError:
    """Create an operator-ready permission error explaining exact admin-consent steps."""
    steps = (
        "Next step: In Microsoft Entra admin center (entra.microsoft.com) -> "
        "Applications -> Enterprise applications (or App registrations) -> "
        "select the M365 Mailbox PST Downloader app -> Permissions -> "
        "grant admin consent for delegated Microsoft Graph permissions "
        "'Mail.Read', 'Mail.Read.Shared', 'User.Read', 'User.ReadBasic.All', "
        "and 'MailboxSettings.Read', then sign out and sign in again. "
        "Meanwhile, Engine A (PST via Outlook) can export this mailbox directly "
        "using your existing Exchange Full Access delegation."
    )
    return GraphPermissionError(
        mailbox=mailbox,
        status_code=status_code,
        error_code=error_code or "AccessDenied",
        error_message=error_message or "Delegated Graph access was refused.",
        admin_consent_steps=steps,
    )


class AuthManager:
    """Handles MSAL interactive browser sign-in, silent refresh, and sign-out."""

    def __init__(
        self,
        tenant_id: str = DEFAULT_TENANT,
        client_id: str = DEFAULT_CLIENT_ID,
        cache_dir: Optional[Path] = None,
        request_extended_scopes: bool = True,
        on_sign_in_expired: Optional[Callable[[], None]] = None,
    ) -> None:
        self.tenant_id = (tenant_id or DEFAULT_TENANT).strip()
        self.client_id = (client_id or DEFAULT_CLIENT_ID).strip()
        self.request_extended_scopes = request_extended_scopes
        self.on_sign_in_expired = on_sign_in_expired

        cache_path = (cache_dir or get_cache_dir()) / "msal_token_cache.dpapi"
        self._token_cache = DPAPIPersistedTokenCache(cache_path)
        self._lock = threading.RLock()
        self._app: Optional[msal.PublicClientApplication] = None
        self._account: Optional[SignedInAccount] = None
        self._granted_scopes: list[str] = []

    @property
    def authority(self) -> str:
        return f"{AUTHORITY_BASE}/{self.tenant_id}"

    @property
    def cache_file(self) -> Path:
        return self._token_cache.cache_file

    @property
    def current_account(self) -> Optional[SignedInAccount]:
        return self._account

    @property
    def is_signed_in(self) -> bool:
        return self._account is not None

    def reconfigure(
        self,
        tenant_id: str,
        client_id: str,
        request_extended_scopes: bool = True,
    ) -> None:
        """Update tenant/client settings; resets MSAL app instance."""
        with self._lock:
            self.tenant_id = (tenant_id or DEFAULT_TENANT).strip()
            self.client_id = (client_id or DEFAULT_CLIENT_ID).strip()
            self.request_extended_scopes = request_extended_scopes
            self._app = None

    def _get_pca(self) -> msal.PublicClientApplication:
        with self._lock:
            if self._app is None:
                self._app = msal.PublicClientApplication(
                    client_id=self.client_id,
                    authority=self.authority,
                    token_cache=self._token_cache.cache,
                )
            return self._app

    def _desired_scopes(self) -> list[str]:
        if self.request_extended_scopes:
            return list(EXTENDED_GRAPH_SCOPES)
        return list(CORE_GRAPH_SCOPES)

    def _build_account_info(self, result: dict[str, Any], msal_account: Optional[dict[str, Any]] = None) -> SignedInAccount:
        claims = result.get("id_token_claims") or {}
        username = (
            claims.get("preferred_username")
            or claims.get("upn")
            or (msal_account or {}).get("username")
            or "Unknown account"
        )
        display_name = claims.get("name") or username
        tid = claims.get("tid") or self.tenant_id
        home_id = (msal_account or {}).get("home_account_id") or claims.get("oid") or username

        raw_scope = result.get("scope") or ""
        if isinstance(raw_scope, str):
            scopes = [s for s in raw_scope.split() if s]
        elif isinstance(raw_scope, list):
            scopes = list(raw_scope)
        else:
            scopes = list(CORE_GRAPH_SCOPES)

        self._granted_scopes = scopes
        return SignedInAccount(
            display_name=display_name,
            username=username,
            tenant_id=tid,
            home_account_id=home_id,
            granted_scopes=scopes,
        )

    def try_restore_session(self) -> Optional[SignedInAccount]:
        """Silently restore an existing signed-in session from the DPAPI cache."""
        with self._lock:
            try:
                app = self._get_pca()
                accounts = app.get_accounts()
                if not accounts:
                    return None
                acct = accounts[0]
                for scope_set in (self._desired_scopes(), list(CORE_GRAPH_SCOPES)):
                    result = app.acquire_token_silent(scope_set, account=acct)
                    if result and "access_token" in result:
                        self._token_cache.save()
                        self._account = self._build_account_info(result, acct)
                        logger.info(
                            "Restored cached session silently for %s",
                            self._account.username,
                        )
                        return self._account
            except Exception as exc:
                logger.warning("Could not restore cached session silently: %s", exc)
            return None

    def sign_in_interactive(self, login_hint: Optional[str] = None) -> SignedInAccount:
        """Open the system browser for passkey/MFA-compatible interactive sign-in."""
        with self._lock:
            app = self._get_pca()
            primary_scopes = self._desired_scopes()
            logger.info(
                "Starting interactive browser sign-in for tenant '%s' (delegated scopes: %s)",
                self.tenant_id,
                ", ".join(primary_scopes),
            )

            result = app.acquire_token_interactive(
                scopes=primary_scopes,
                login_hint=login_hint,
                prompt="select_account",
                timeout=300,
            )

            # If extended scopes were rejected by tenant consent policy, step down cleanly:
            # EXTENDED_GRAPH_SCOPES -> CORE_GRAPH_SCOPES -> ["User.Read"]
            if result and "access_token" not in result:
                err_code = str(result.get("error", ""))
                err_desc = str(result.get("error_description", ""))
                is_consent_err = any(
                    marker in (err_code + " " + err_desc).lower()
                    for marker in (
                        "consent",
                        "aadsts65001",
                        "aadsts90094",
                        "unauthorized_client",
                        "invalid_scope",
                    )
                )
                if is_consent_err:
                    fallback_sets: list[list[str]] = []
                    if primary_scopes != CORE_GRAPH_SCOPES:
                        fallback_sets.append(list(CORE_GRAPH_SCOPES))
                    fallback_sets.append(["User.Read"])

                    for fb_scopes in fallback_sets:
                        logger.warning(
                            "Graph scopes rejected by tenant consent (%s); retrying with %s.",
                            err_code,
                            ", ".join(fb_scopes),
                        )
                        result = app.acquire_token_interactive(
                            scopes=fb_scopes,
                            login_hint=login_hint,
                            prompt="select_account",
                            timeout=300,
                        )
                        if result and "access_token" in result:
                            break

            if not result or "access_token" not in result:
                err = (result or {}).get("error", "sign_in_failed")
                desc = (result or {}).get(
                    "error_description",
                    "The browser sign-in did not complete.",
                )
                logger.error("Interactive sign-in failed: %s", err)
                raise AuthError(
                    f"Microsoft Graph sign-in did not complete ({err}). {desc}\n\n"
                    "What to do next:\n"
                    "• If you do not have Microsoft Graph API permissions / admin consent, "
                    "click 'Use Signed-In Classic Outlook Profile (No Graph Permissions Needed)' "
                    "on the sign-in screen to export real .pst files directly using Engine A.\n"
                    "• Otherwise, ask a Global Administrator to approve the Entra ID App Registration "
                    "for your tenant."
                )

            self._token_cache.save()
            accounts = app.get_accounts()
            msal_acct = accounts[0] if accounts else None
            self._account = self._build_account_info(result, msal_acct)
            logger.info("Interactive sign-in succeeded for %s", self._account.username)
            return self._account

    def get_access_token(self, scopes: Optional[list[str]] = None) -> str:
        """Return a valid Graph access token using silent refresh.

        Never returns cached passwords and never loops on expired refresh tokens.
        """
        with self._lock:
            if not self._account:
                raise SignInExpiredError(
                    "You are not signed in. Click 'Sign in with Microsoft 365' to continue."
                )

            app = self._get_pca()
            accounts = app.get_accounts(username=self._account.username)
            if not accounts:
                accounts = app.get_accounts()
            if not accounts:
                self._account = None
                if self.on_sign_in_expired:
                    self.on_sign_in_expired()
                raise SignInExpiredError(
                    "Your Microsoft 365 sign-in session is no longer cached. "
                    "Please click 'Sign in with Microsoft 365' to sign in again."
                )

            target_scopes = scopes or (self._granted_scopes or list(CORE_GRAPH_SCOPES))
            # Filter out OIDC meta-scopes that MSAL rejects when passed explicitly
            target_scopes = [
                s
                for s in target_scopes
                if s.lower() not in ("openid", "profile", "offline_access")
            ] or list(CORE_GRAPH_SCOPES)

            result = app.acquire_token_silent(target_scopes, account=accounts[0])
            if result and "access_token" in result:
                self._token_cache.save()
                return str(result["access_token"])

            # Try fallback to core scopes if extended scopes failed silently
            if target_scopes != CORE_GRAPH_SCOPES:
                result = app.acquire_token_silent(list(CORE_GRAPH_SCOPES), account=accounts[0])
                if result and "access_token" in result:
                    self._token_cache.save()
                    return str(result["access_token"])

            logger.warning("Silent token refresh failed; operator must re-authenticate.")
            if self.on_sign_in_expired:
                try:
                    self.on_sign_in_expired()
                except Exception:
                    pass
            raise SignInExpiredError(
                "Your Microsoft 365 sign-in session has expired (refresh token expired or "
                "re-authentication required by tenant policy). Click 'Sign in with Microsoft 365' "
                "and retry the failed mailboxes."
            )

    def sign_out(self) -> None:
        """Remove cached tokens and clear signed-in session."""
        with self._lock:
            if self._app is not None:
                for acct in list(self._app.get_accounts()):
                    try:
                        self._app.remove_account(acct)
                    except Exception:
                        pass
            self._token_cache.clear()
            self._app = None
            prev_user = self._account.username if self._account else None
            self._account = None
            self._granted_scopes = []
            if prev_user:
                logger.info("Signed out %s and cleared DPAPI token cache.", prev_user)
