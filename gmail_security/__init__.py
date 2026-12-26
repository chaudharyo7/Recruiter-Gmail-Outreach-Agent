"""Simplified Gmail Sending Security Engine backed directly by outreach.log."""

from .config import SecurityConfig
from .models import QuotaStatus, ReservationDecision
from .quota_manager import QuotaManager
from .rolling_window import (
    calculate_next_available_at,
    calculate_recovery_info,
    compute_rolling_usage,
    parse_log_timestamp,
    read_quota_timestamps_from_log,
    read_sent_timestamps_from_log,
)

__all__ = [
    "SecurityConfig",
    "QuotaStatus",
    "ReservationDecision",
    "QuotaManager",
    "parse_log_timestamp",
    "read_quota_timestamps_from_log",
    "read_sent_timestamps_from_log",
    "calculate_next_available_at",
    "calculate_recovery_info",
    "compute_rolling_usage",
]
