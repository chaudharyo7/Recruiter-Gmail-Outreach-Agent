"""Data models for the outreach.log-backed Gmail Sending Security Engine."""

from dataclasses import dataclass
from datetime import datetime
from typing import Optional


@dataclass
class QuotaStatus:
    """Snapshot of current rolling-window Gmail quota usage and protection state."""

    enabled: bool
    max_emails_per_window: int
    window_hours: float
    effective_limit: int
    accepted_count: int
    reserved_count: int
    total_used: int
    remaining_allowance: int
    can_send: bool
    is_paused: bool
    uncertain_count: int = 0
    pause_reason: Optional[str] = None
    next_available_at: Optional[datetime] = None
    oldest_expiry_at: Optional[datetime] = None
    next_slot_count: int = 0
    full_quota_at: Optional[datetime] = None
    restriction_until: Optional[datetime] = None
    restriction_reason: Optional[str] = None


@dataclass
class ReservationDecision:
    """Result of an atomic pre-send quota check and in-memory slot reservation."""

    allowed: bool
    reservation_id: Optional[str]
    reason: Optional[str]
    status: QuotaStatus
    next_available_at: Optional[datetime] = None
