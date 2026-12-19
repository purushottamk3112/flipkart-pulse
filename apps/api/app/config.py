"""Fail-closed enterprise configuration for AdPulse (ap-south-1)."""

from __future__ import annotations

import os
import secrets
from dataclasses import dataclass


@dataclass(frozen=True)
class Settings:
    app_env: str
    aws_region: str
    database_url: str
    jwt_signing_secret: str
    credential_encryption_key: str
    llm_provider: str
    llm_api_key: str
    llm_zdr_enabled: bool
    allowed_origins: tuple[str, ...]

    @property
    def is_production(self) -> bool:
        return self.app_env.lower() == "production"


def load_settings() -> Settings:
    app_env = os.environ.get("APP_ENV", "development").strip()
    is_prod = app_env.lower() == "production"

    jwt_secret = os.environ.get("JWT_SIGNING_SECRET", "").strip()
    enc_key = os.environ.get("CREDENTIAL_ENCRYPTION_KEY", "").strip()
    db_url = os.environ.get("DATABASE_URL", "sqlite:///./adpulse_dev.db").strip()

    if is_prod:
        if len(jwt_secret) < 32 or "replace-with" in jwt_secret:
            raise RuntimeError("APP_ENV=production requires JWT_SIGNING_SECRET (>= 32 chars).")
        if not enc_key or "replace-with" in enc_key:
            raise RuntimeError("APP_ENV=production requires CREDENTIAL_ENCRYPTION_KEY.")
        if db_url.startswith("sqlite:"):
            raise RuntimeError("APP_ENV=production requires PostgreSQL with FORCE RLS.")
    else:
        if not jwt_secret:
            jwt_secret = secrets.token_urlsafe(48)

    origins = tuple(
        o.strip()
        for o in os.environ.get("ALLOWED_ORIGINS", "http://localhost:3000").split(",")
        if o.strip()
    )
    return Settings(
        app_env=app_env,
        aws_region=os.environ.get("AWS_REGION", "ap-south-1").strip(),
        database_url=db_url,
        jwt_signing_secret=jwt_secret,
        credential_encryption_key=enc_key,
        llm_provider=os.environ.get("LLM_PROVIDER", "deterministic").strip().lower(),
        llm_api_key=os.environ.get("LLM_API_KEY", "").strip(),
        llm_zdr_enabled=os.environ.get("LLM_ZDR_ENABLED", "true").strip().lower() in ("1", "true", "yes"),
        allowed_origins=origins,
    )
