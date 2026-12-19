"""Delegated read-only viewer & unique auto-ingest email connector provisioning."""

from __future__ import annotations

import hashlib
from typing import Any

from ..security import TenantContext
from ..store import TenantIsolatedStore
from .csv_ingest import SUPPORTED_PLATFORMS


def _short_hash(value: str) -> str:
    return hashlib.sha256(value.encode("utf-8")).hexdigest()[:10]


def provision_zero_terminal_connector(
    store: TenantIsolatedStore,
    ctx: TenantContext,
    *,
    workspace_id: str,
    platform: str,
    channel: str,
    mode: str,
) -> dict[str, Any]:
    """
    Create a password-free onboarding connector:
      - CSV_AUTO_INGEST: generates a unique tenant+workspace ingest drop address
      - DELEGATED_VIEWER: generates a dedicated read-only service seat email to invite
    """
    plat = platform.strip().lower()
    if plat not in SUPPORTED_PLATFORMS:
        raise ValueError(f"Unsupported platform '{platform}'.")
    if mode not in ("CSV_AUTO_INGEST", "DELEGATED_VIEWER", "OFFICIAL_API"):
        raise ValueError(f"Unsupported connector mode '{mode}'.")

    token = _short_hash(f"{ctx.tenant_id}:{workspace_id}:{plat}:{channel}")
    service_email = None
    ingest_email = None
    status = "PENDING_INVITE"
    instructions = ""

    if mode == "CSV_AUTO_INGEST":
        ingest_email = f"ingest-{token}@ingest.adpulse.local"
        status = "ACTIVE"
        instructions = (
            f"Configure your {plat.title()} Ads scheduled report to email CSV/XLSX to "
            f"{ingest_email}, or upload directly in the portal. Zero credentials required."
        )
    elif mode == "DELEGATED_VIEWER":
        service_email = f"readonly-{token}@connectors.adpulse.local"
        status = "PENDING_INVITE"
        instructions = (
            f"Inside your {plat.title()} Ads Business Account, invite {service_email} "
            "with strictly Read-Only / Analyst Viewer permissions. You may revoke access anytime."
        )
    else:
        instructions = f"Official {plat.title()} OAuth 2.0 partner authorization pending."

    record = store.register_connector(
        ctx,
        workspace_id=workspace_id,
        platform=plat,
        channel=channel,
        mode=mode,
        status=status,
        service_identity_email=service_email,
        ingest_address=ingest_email,
    )
    record["instructions"] = instructions
    return record
