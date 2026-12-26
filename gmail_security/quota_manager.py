"""Log-backed rolling 24-hour Gmail quota manager with in-memory atomic worker reservations."""

import os
import threading
import time
import uuid
from datetime import datetime
from typing import Dict, List, Optional, Set, Tuple

from .config import SecurityConfig
from .models import QuotaStatus, ReservationDecision
from .rolling_window import (
    calculate_recovery_info,
    compute_rolling_usage,
    read_quota_timestamps_from_log,
)


class QuotaManager:
    """Thread-safe rolling 24-hour Gmail quota manager backed by outreach.log.

    - Counts accepted submissions (`SENT`, legacy `SUBMITTED`/`UNKNOWN`, and bounced
      `UNDELIVERED`/`BOUNCED`) plus conservative `UNCERTAIN` holds from `outreach.log`.
    - Coordinates concurrent workers via a mutex lock and owner-bound slot reservations.
    - Never double-counts finalized accepted sends or double-releases failed slots.
    """

    def __init__(
        self,
        config: SecurityConfig,
        log_path: str = os.path.join("logs", "outreach.log"),
    ):
        self.config = config
        self.config.validate()
        self.log_path = log_path
        self._lock = threading.Lock()
        self._loaded = False
        self._sent_timestamps: List[float] = []
        self._log_uncertain_timestamps: List[float] = []
        # reservation_id -> (reserved_ts, owner_token)
        self._active_reservations: Dict[str, Tuple[float, Optional[str]]] = {}
        # reservation_id -> (event_ts, owner_token) retained conservatively until resolved
        self._uncertain_reservations: Dict[str, Tuple[float, Optional[str]]] = {}
        # finalized/released reservation IDs to enforce once-only state transitions
        self._settled_ids: Set[str] = set()
        self._restriction_until_ts: Optional[float] = None
        self._restriction_reason: Optional[str] = None

    def _load_log_locked(self) -> None:
        accepted, uncertain = read_quota_timestamps_from_log(self.log_path)
        self._sent_timestamps = accepted
        self._log_uncertain_timestamps = uncertain
        self._loaded = True

    def _compute_status_locked(self, now_ts: float) -> QuotaStatus:
        if not self._loaded:
            self._load_log_locked()

        usage = compute_rolling_usage(
            sent_timestamps=self._sent_timestamps,
            active_reservations=[ts for ts, _ in self._active_reservations.values()],
            now_ts=now_ts,
            window_seconds=self.config.window_seconds,
            uncertain_timestamps=(
                list(self._log_uncertain_timestamps)
                + [ts for ts, _ in self._uncertain_reservations.values()]
            ),
        )

        restriction_until_ts: Optional[float] = None
        restriction_reason: Optional[str] = None
        if self._restriction_until_ts is not None:
            if self._restriction_until_ts > now_ts:
                restriction_until_ts = self._restriction_until_ts
                restriction_reason = self._restriction_reason
            else:
                self._restriction_until_ts = None
                self._restriction_reason = None

        limit = self.config.max_emails_per_24h
        total_used = usage["total_used"]
        remaining = max(0, limit - total_used)

        recovery = calculate_recovery_info(
            counted_timestamps=usage["counted_timestamps"],
            now_ts=now_ts,
            window_seconds=self.config.window_seconds,
            total_used=total_used,
            effective_limit=limit,
            restriction_until_ts=restriction_until_ts,
        )
        next_available_at = recovery["next_available_at"]

        pause_reason: Optional[str] = None
        is_paused = False
        if restriction_until_ts is not None:
            is_paused = True
            pause_reason = restriction_reason or "Gmail sending restriction active"
        elif total_used >= limit:
            is_paused = True
            pause_reason = (
                f"Configured sending limit reached ({total_used}/{limit} used in "
                f"{self.config.limit_window_hours:g}h)"
            )

        can_send = (not is_paused) and (remaining > 0)

        return QuotaStatus(
            enabled=self.config.enabled,
            max_emails_per_window=limit,
            window_hours=self.config.limit_window_hours,
            effective_limit=limit,
            accepted_count=usage["accepted_count"],
            reserved_count=usage["reserved_count"],
            total_used=total_used,
            remaining_allowance=remaining,
            can_send=can_send,
            is_paused=is_paused,
            uncertain_count=usage["uncertain_count"],
            pause_reason=pause_reason,
            next_available_at=next_available_at,
            oldest_expiry_at=recovery["oldest_expiry_at"],
            next_slot_count=int(recovery["next_slot_count"] or 0),
            full_quota_at=recovery["full_quota_at"],
            restriction_until=datetime.fromtimestamp(restriction_until_ts) if restriction_until_ts else None,
            restriction_reason=restriction_reason,
        )

    def initialize(self, now_ts: Optional[float] = None) -> QuotaStatus:
        """Load successful/uncertain timestamps from outreach.log and return quota status."""
        ts = now_ts if now_ts is not None else time.time()
        with self._lock:
            self._active_reservations.clear()
            self._uncertain_reservations.clear()
            self._settled_ids.clear()
            self._load_log_locked()
            return self._compute_status_locked(ts)

    def request_send_slot(
        self,
        recipient: str = "",
        subject: str = "",
        rfc_message_id: Optional[str] = None,
        now_ts: Optional[float] = None,
        owner_token: Optional[str] = None,
    ) -> ReservationDecision:
        """Atomically check rolling 24h quota and reserve one sending slot bound to owner_token."""
        ts = now_ts if now_ts is not None else time.time()
        if not self.config.enabled:
            status = self.get_status(now_ts=ts)
            return ReservationDecision(
                allowed=True,
                reservation_id=None,
                reason=None,
                status=status,
            )

        with self._lock:
            status = self._compute_status_locked(ts)
            if status.is_paused or status.remaining_allowance <= 0:
                return ReservationDecision(
                    allowed=False,
                    reservation_id=None,
                    reason=status.pause_reason,
                    status=status,
                    next_available_at=status.next_available_at,
                )

            reservation_id = uuid.uuid4().hex
            self._active_reservations[reservation_id] = (ts, owner_token)
            updated_status = self._compute_status_locked(ts)
            return ReservationDecision(
                allowed=True,
                reservation_id=reservation_id,
                reason=None,
                status=updated_status,
            )

    def _pop_owned_reservation_locked(
        self,
        reservation_id: Optional[str],
        owner_token: Optional[str],
    ) -> Optional[Tuple[float, Optional[str]]]:
        if not reservation_id:
            return None
        entry = self._active_reservations.get(reservation_id)
        if entry is None:
            return None
        _, expected_owner = entry
        if owner_token is not None and expected_owner is not None and owner_token != expected_owner:
            raise PermissionError("Worker cannot modify or release another worker's quota reservation")
        return self._active_reservations.pop(reservation_id)

    def finalize_accepted(
        self,
        reservation_id: Optional[str],
        gmail_message_id: Optional[str] = None,
        accepted_ts: Optional[float] = None,
        owner_token: Optional[str] = None,
    ) -> bool:
        """Transition a reserved slot to accepted exactly once and record timestamp."""
        if not reservation_id:
            return False
        ts = accepted_ts if accepted_ts is not None else time.time()
        with self._lock:
            if reservation_id in self._settled_ids:
                return False
            entry = self._pop_owned_reservation_locked(reservation_id, owner_token)
            if entry is None:
                return False
            self._settled_ids.add(reservation_id)
            self._sent_timestamps.append(ts)
            return True

    def finalize_uncertain(
        self,
        reservation_id: Optional[str],
        error_detail: str = "",
        now_ts: Optional[float] = None,
        owner_token: Optional[str] = None,
    ) -> bool:
        """Move reservation to uncertain state conservatively; never releases quota slot."""
        ts = now_ts if now_ts is not None else time.time()
        with self._lock:
            if not reservation_id:
                return False
            if reservation_id in self._uncertain_reservations or reservation_id in self._settled_ids:
                return False
            entry = self._pop_owned_reservation_locked(reservation_id, owner_token)
            if entry is None:
                return False
            reserved_ts, expected_owner = entry
            self._uncertain_reservations[reservation_id] = (reserved_ts or ts, expected_owner)
            return True

    def finalize_failed(
        self,
        reservation_id: Optional[str],
        permanent: bool = False,
        error_detail: str = "",
        now_ts: Optional[float] = None,
        owner_token: Optional[str] = None,
    ) -> bool:
        """Release slot on confirmed failed submission so failed emails do not count toward quota."""
        return self.release_slot(
            reservation_id,
            reason=error_detail,
            now_ts=now_ts,
            owner_token=owner_token,
        )

    def release_slot(
        self,
        reservation_id: Optional[str],
        reason: str = "",
        now_ts: Optional[float] = None,
        owner_token: Optional[str] = None,
    ) -> bool:
        """Release an unused active slot reservation at most once; never releases UNCERTAIN holds."""
        if not reservation_id:
            return False
        with self._lock:
            if reservation_id in self._uncertain_reservations or reservation_id in self._settled_ids:
                return False
            entry = self._pop_owned_reservation_locked(reservation_id, owner_token)
            if entry is None:
                return False
            self._settled_ids.add(reservation_id)
            return True

    def record_rate_limit_restriction(
        self,
        until_dt: Optional[datetime],
        reason: str,
        now_ts: Optional[float] = None,
    ) -> None:
        """Record an active Gmail Retry-After / sending restriction."""
        ts = now_ts if now_ts is not None else time.time()
        until_ts = until_dt.timestamp() if until_dt is not None else (ts + 3600.0)
        with self._lock:
            self._restriction_until_ts = until_ts
            self._restriction_reason = reason

    def clear_restriction(self) -> None:
        """Clear any active Gmail restriction."""
        with self._lock:
            self._restriction_until_ts = None
            self._restriction_reason = None

    def get_status(self, now_ts: Optional[float] = None) -> QuotaStatus:
        """Return current rolling quota status."""
        ts = now_ts if now_ts is not None else time.time()
        with self._lock:
            return self._compute_status_locked(ts)

    def close(self) -> None:
        """No-op cleanup kept for API compatibility."""
        return None
