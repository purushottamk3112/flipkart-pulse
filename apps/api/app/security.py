"""Tenant context JWT verification, RBAC hierarchy, and PII scrubbing."""

from __future__ import annotations

import base64
import hashlib
import hmac
import json
import re
import time
from dataclasses import dataclass
from typing import Iterable

ROLE_RANK: dict[str, int] = {
    "VIEWER": 1,
    "ANALYST": 2,
    "ADMIN": 3,
    "OWNER": 4,
}


class AuthorizationError(PermissionError):
    """Raised when JWT, tenant boundary, workspace scope, or RBAC check fails."""


@dataclass(frozen=True)
class TenantContext:
    tenant_id: str
    user_id: str
    email: str
    role: str
    allowed_workspace_ids: frozenset[str]  # empty frozenset => all workspaces in tenant (OWNER/ADMIN)

    def can_access_workspace(self, workspace_id: str) -> bool:
        if self.role in ("OWNER", "ADMIN") and not self.allowed_workspace_ids:
            return True
        return workspace_id in self.allowed_workspace_ids

    def require_role(self, min_role: str) -> None:
        if ROLE_RANK.get(self.role, 0) < ROLE_RANK.get(min_role, 99):
            raise AuthorizationError(f"Role '{self.role}' lacks required permission '{min_role}'.")

    def require_workspace(self, workspace_id: str) -> None:
        if not self.can_access_workspace(workspace_id):
            raise AuthorizationError(f"Access denied to workspace '{workspace_id}'.")


def _b64url_encode(raw: bytes) -> str:
    return base64.urlsafe_b64encode(raw).rstrip(b"=").decode("ascii")


def _b64url_decode(text: str) -> bytes:
    pad = "=" * (-len(text) % 4)
    return base64.urlsafe_b64decode(text + pad)


def issue_tenant_jwt(
    *,
    secret: str,
    tenant_id: str,
    user_id: str,
    email: str,
    role: str,
    allowed_workspace_ids: Iterable[str] = (),
    ttl_seconds: int = 3600,
) -> str:
    """Issue a signed HS256 JWT carrying immutable tenant and RBAC claims."""
    if role not in ROLE_RANK:
        raise ValueError(f"Unsupported role: {role}")
    now = int(time.time())
    header = {"alg": "HS256", "typ": "JWT"}
    payload = {
        "sub": user_id,
        "tid": tenant_id,
        "email": email,
        "role": role,
        "wids": sorted(set(allowed_workspace_ids)),
        "iat": now,
        "exp": now + ttl_seconds,
    }
    signing_input = f"{_b64url_encode(json.dumps(header, separators=(',', ':')).encode())}.{_b64url_encode(json.dumps(payload, separators=(',', ':')).encode())}"
    sig = hmac.new(secret.encode("utf-8"), signing_input.encode("ascii"), hashlib.sha256).digest()
    return f"{signing_input}.{_b64url_encode(sig)}"


def verify_tenant_jwt(token: str, secret: str) -> TenantContext:
    """Verify HS256 JWT header, signature, claims & expiry and return TenantContext."""
    if not secret or len(secret) < 32:
        raise AuthorizationError("Server JWT secret is misconfigured.")
    parts = (token or "").split(".")
    if len(parts) != 3:
        raise AuthorizationError("Malformed bearer token.")
    try:
        header = json.loads(_b64url_decode(parts[0]).decode("utf-8"))
    except Exception as exc:
        raise AuthorizationError("Invalid token header.") from exc
    if not isinstance(header, dict) or header.get("alg") != "HS256" or header.get("typ") != "JWT":
        raise AuthorizationError("Unsupported or downgraded token algorithm.")
    signing_input = f"{parts[0]}.{parts[1]}"
    expected_sig = _b64url_encode(
        hmac.new(secret.encode("utf-8"), signing_input.encode("ascii"), hashlib.sha256).digest()
    )
    if not hmac.compare_digest(parts[2], expected_sig):
        raise AuthorizationError("Invalid bearer token signature.")
    try:
        payload = json.loads(_b64url_decode(parts[1]).decode("utf-8"))
    except Exception as exc:
        raise AuthorizationError("Invalid token payload.") from exc
    now = int(time.time())
    if int(payload.get("exp") or 0) < now:
        raise AuthorizationError("Bearer token has expired.")
    if payload.get("nbf") is not None and int(payload["nbf"]) > now + 30:
        raise AuthorizationError("Bearer token is not yet valid.")
    tenant_id = str(payload.get("tid") or "").strip()
    user_id = str(payload.get("sub") or "").strip()
    role = str(payload.get("role") or "").strip().upper()
    if not tenant_id or not user_id or role not in ROLE_RANK:
        raise AuthorizationError("Token missing required tenant/role claims.")
    return TenantContext(
        tenant_id=tenant_id,
        user_id=user_id,
        email=str(payload.get("email") or ""),
        role=role,
        allowed_workspace_ids=frozenset(str(w) for w in (payload.get("wids") or [])),
    )


_SECRET_PATTERNS = [
    re.compile(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}"),
    re.compile(r"\b(?:\+91[-\s]?)?[6-9]\d{9}\b"),
    re.compile(r"sb_secret_[A-Za-z0-9_-]+"),
    re.compile(r"sk-[A-Za-z0-9_-]{20,}"),
    re.compile(r"Bearer\s+[A-Za-z0-9._-]+", re.IGNORECASE),
]


def scrub_pii_for_llm(text: str) -> str:
    """Strip emails, phone numbers, and API credentials before optional ZDR LLM calls."""
    cleaned = text or ""
    for pat in _SECRET_PATTERNS:
        cleaned = pat.sub("[REDACTED]", cleaned)
    return cleaned


def safe_spreadsheet_cell(value: object) -> object:
    """Neutralize spreadsheet formula-injection prefixes on exported string cells."""
    if isinstance(value, str) and value and value[0] in ("=", "+", "-", "@", "\t", "\r"):
        return f"'{value}"
    return value


def encrypt_secret(plaintext: str, fernet_key: str) -> bytes:
    """Encrypt tenant connector secrets at rest using Fernet (AES-128-CBC + HMAC-SHA256)."""
    if not fernet_key:
        raise RuntimeError("CREDENTIAL_ENCRYPTION_KEY is required to store secrets.")
    try:
        from cryptography.fernet import Fernet
    except ImportError as exc:
        raise RuntimeError("Install 'cryptography' to encrypt connector secrets.") from exc
    return Fernet(fernet_key.encode("utf-8")).encrypt(plaintext.encode("utf-8"))
