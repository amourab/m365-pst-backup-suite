"""Tests for DPAPI token encryption, NTFS ACL restriction, and secret redaction."""

import logging
import os
from pathlib import Path

import pytest

from src.auth import (
    AuthManager,
    DPAPIPersistedTokenCache,
    SignInExpiredError,
    dpapi_protect,
    dpapi_unprotect,
    format_graph_permission_error,
    restrict_file_to_current_user,
)
from src.config import SecretRedactingFilter, redact_secrets


@pytest.mark.skipif(os.name != "nt", reason="Windows DPAPI test")
def test_dpapi_roundtrip_and_encrypted_on_disk(tmp_path: Path) -> None:
    secret_payload = b'{"AccessToken": {"token_1": "super-secret-oauth-token"}}'
    ciphertext = dpapi_protect(secret_payload)
    assert ciphertext != secret_payload
    assert b"super-secret-oauth-token" not in ciphertext
    assert dpapi_unprotect(ciphertext) == secret_payload

    cache_file = tmp_path / "msal_token_cache.dpapi"
    cache = DPAPIPersistedTokenCache(cache_file)
    cache.cache.add(
        {
            "client_id": "14d82eec-204b-4c2f-b7e8-296a70dab67e",
            "scope": ["User.Read"],
            "token_endpoint": "https://login.microsoftonline.com/contoso.onmicrosoft.com/oauth2/v2.0/token",
            "response": {
                "token_type": "Bearer",
                "scope": "User.Read",
                "expires_in": 3600,
                "access_token": "eyJhbGciOiJSUzI1NiJ9.eyJzdWIiOiIxMjM0NTY3ODkwIn0.signaturevalue123",
            },
        }
    )
    cache.save()
    assert cache_file.exists()
    on_disk = cache_file.read_bytes()
    assert b"signaturevalue123" not in on_disk
    assert b"AccessToken" not in on_disk

    # Verify NTFS ACL restricted to a single ACE (the current user)
    assert restrict_file_to_current_user(cache_file) is True
    import win32security

    sd = win32security.GetFileSecurity(str(cache_file), win32security.DACL_SECURITY_INFORMATION)
    dacl = sd.GetSecurityDescriptorDacl()
    assert dacl.GetAceCount() == 1


def test_secret_redaction_strips_tokens_and_jwts(tmp_path: Path) -> None:
    sample = (
        "Authorization: Bearer eyJhbGciOiJSUzI1NiJ9.eyJ1cG4iOiJ1c2VyQGV4YW1wbGUuY29tIn0.abc123XYZ "
        'refresh_token="0.AXoA_secret_refresh_value" password=ShouldNeverExist'
    )
    cleaned = redact_secrets(sample)
    assert "eyJhbGci" not in cleaned
    assert "0.AXoA_secret_refresh_value" not in cleaned
    assert "ShouldNeverExist" not in cleaned

    log_file = tmp_path / "redacted.log"
    test_logger = logging.getLogger("m365_pst.test_redact")
    test_logger.setLevel(logging.INFO)
    handler = logging.FileHandler(log_file, encoding="utf-8")
    handler.addFilter(SecretRedactingFilter())
    test_logger.addHandler(handler)
    try:
        test_logger.info("Debug line: %s", sample)
    finally:
        test_logger.removeHandler(handler)
        handler.close()

    logged = log_file.read_text(encoding="utf-8")
    assert "eyJhbGci" not in logged
    assert "0.AXoA_secret_refresh_value" not in logged
    assert "ShouldNeverExist" not in logged


def test_unauthenticated_get_token_raises_signin_expired(tmp_path: Path) -> None:
    auth = AuthManager(cache_dir=tmp_path)
    with pytest.raises(SignInExpiredError):
        auth.get_access_token()


def test_graph_permission_error_contains_exact_admin_consent_steps() -> None:
    err = format_graph_permission_error(
        mailbox="director@example.com",
        status_code=403,
        error_code="ErrorAccessDenied",
        error_message="Access is denied.",
    )
    msg = str(err)
    assert "director@example.com" in msg
    assert "403" in msg
    assert "Mail.Read.Shared" in msg
    assert "admin consent" in msg.lower()
    assert "Engine A" in msg
