"""Pluggable read-only PlatformConnector interface for retail media & quick-commerce."""

from __future__ import annotations

from abc import ABC, abstractmethod
from typing import Any


class PlatformConnector(ABC):
    """All connectors must be read-only and scoped to a single tenant + workspace."""

    platform: str
    mode: str

    @abstractmethod
    def validate_access(self) -> dict[str, Any]:
        """Verify read-only connectivity without mutating campaigns."""

    @abstractmethod
    def fetch_daily_metrics(self, start_date: str, end_date: str) -> list[dict[str, Any]]:
        """Return canonical daily campaign metric rows."""
