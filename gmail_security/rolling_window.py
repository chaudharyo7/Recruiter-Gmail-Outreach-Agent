"""Rolling 24-hour outreach.log parsing and usage calculation helpers."""

import os
import re
from datetime import datetime
from typing import Dict, Iterable, List, Optional, Tuple


_DIRECT_ACCEPTED_STATUSES = {"SENT", "SUBMITTED", "UNKNOWN"}


def parse_log_timestamp(ts_str: str) -> Optional[datetime]:
    """Parse timestamp string from outreach.log into a local datetime object."""
    if not ts_str:
        return None
    cleaned = ts_str.strip()
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%d"):
        try:
            return datetime.strptime(cleaned, fmt)
        except ValueError:
            pass
    try:
        return datetime.fromisoformat(cleaned)
    except Exception:
        return None


def read_quota_timestamps_from_log(log_path: str) -> Tuple[List[float], List[float]]:
    """Read counted submission timestamps and uncertain timestamps from outreach.log.

    Counts every entry accepted by Gmail (`SENT`, legacy `SUBMITTED`/`UNKNOWN`, and
    `UNDELIVERED`/`BOUNCED` which bounced only after Gmail accepted submission) plus
    conservative `UNCERTAIN` entries until reconciled.
    Excludes `FAILED_TO_SUBMIT`, `INVALID`, and `dry_run_*` entries.
    """
    if not log_path or not os.path.exists(log_path):
        return [], []

    accepted_timestamps: List[float] = []
    uncertain_timestamps: List[float] = []

    with open(log_path, "r", encoding="utf-8") as f:
        for line in f:
            raw = line.strip()
            if not raw:
                continue
            parts = [p.strip() for p in raw.split("|")]
            if len(parts) < 3:
                continue

            status_upper = parts[2].upper()
            is_bounced = status_upper.startswith("UNDELIVERED") or status_upper == "BOUNCED"
            is_accepted = status_upper in _DIRECT_ACCEPTED_STATUSES or is_bounced
            is_uncertain = status_upper == "UNCERTAIN"

            if not (is_accepted or is_uncertain):
                continue

            is_dry_run = False
            for p in parts[3:]:
                if p.startswith("ID:") or p.startswith("Message-ID:"):
                    mid_val = re.sub(r"^(?:ID|Message-ID):\s*", "", p).strip()
                    if mid_val.startswith("dry_run_"):
                        is_dry_run = True
                        break
            if is_dry_run:
                continue

            dt = parse_log_timestamp(parts[0])
            if dt is not None:
                if is_uncertain:
                    uncertain_timestamps.append(dt.timestamp())
                else:
                    accepted_timestamps.append(dt.timestamp())

    return accepted_timestamps, uncertain_timestamps


def read_sent_timestamps_from_log(log_path: str) -> List[float]:
    """Return combined accepted (including bounced-after-submission) and uncertain timestamps."""
    accepted, uncertain = read_quota_timestamps_from_log(log_path)
    combined = accepted + uncertain
    combined.sort()
    return combined


def compute_rolling_usage(
    sent_timestamps: Iterable[float],
    active_reservations: Iterable[float],
    now_ts: float,
    window_seconds: float,
    uncertain_timestamps: Iterable[float] = (),
) -> dict:
    """Compute rolling-window counts and sorted timestamps from accepted, active, and uncertain entries."""
    cutoff_ts = now_ts - max(0.0, float(window_seconds))
    counted_timestamps: List[float] = []
    accepted_count = 0
    reserved_count = 0
    uncertain_count = 0

    for ts in sent_timestamps:
        if ts > cutoff_ts:
            accepted_count += 1
            counted_timestamps.append(ts)

    for ts in active_reservations:
        if ts > cutoff_ts:
            reserved_count += 1
            counted_timestamps.append(ts)

    for ts in uncertain_timestamps:
        if ts > cutoff_ts:
            uncertain_count += 1
            counted_timestamps.append(ts)

    counted_timestamps.sort()
    total_used = accepted_count + reserved_count + uncertain_count

    return {
        "accepted_count": accepted_count,
        "reserved_count": reserved_count,
        "uncertain_count": uncertain_count,
        "total_used": total_used,
        "counted_timestamps": counted_timestamps,
    }


def calculate_next_available_at(
    counted_timestamps: List[float],
    now_ts: float,
    window_seconds: float,
    total_used: int,
    effective_limit: int,
    restriction_until_ts: Optional[float] = None,
) -> Optional[datetime]:
    """Calculate the earliest timestamp when at least 1 send slot becomes available."""
    return calculate_recovery_info(
        counted_timestamps=counted_timestamps,
        now_ts=now_ts,
        window_seconds=window_seconds,
        total_used=total_used,
        effective_limit=effective_limit,
        restriction_until_ts=restriction_until_ts,
    )["next_available_at"]


def calculate_recovery_info(
    counted_timestamps: List[float],
    now_ts: float,
    window_seconds: float,
    total_used: int,
    effective_limit: int,
    restriction_until_ts: Optional[float] = None,
) -> Dict[str, Optional[object]]:
    """Calculate next-slot expiry, slot count freed at next expiry, and full-quota recovery time."""
    win_sec = float(window_seconds)
    has_restriction = restriction_until_ts is not None and restriction_until_ts > now_ts

    oldest_expiry_at: Optional[datetime] = None
    next_available_at: Optional[datetime] = None
    next_slot_count: int = 0
    full_quota_at: Optional[datetime] = None

    if counted_timestamps:
        oldest_ts = counted_timestamps[0]
        newest_ts = counted_timestamps[-1]
        oldest_expiry_ts = max(now_ts, oldest_ts + win_sec)
        oldest_expiry_at = datetime.fromtimestamp(oldest_expiry_ts)

        full_ts = max(now_ts, newest_ts + win_sec)
        if has_restriction:
            full_ts = max(full_ts, restriction_until_ts)  # type: ignore[arg-type]
        full_quota_at = datetime.fromtimestamp(full_ts)

        if total_used >= effective_limit and effective_limit > 0:
            needed_to_expire = (total_used - effective_limit) + 1
            idx = min(len(counted_timestamps) - 1, needed_to_expire - 1)
            target_ts = counted_timestamps[idx]
            expiring_count = sum(1 for t in counted_timestamps if t <= target_ts + 1e-6)
            next_slot_count = max(1, effective_limit - (total_used - expiring_count))
            expiry_ts = max(now_ts, target_ts + win_sec)
            if has_restriction:
                expiry_ts = max(expiry_ts, restriction_until_ts)  # type: ignore[arg-type]
            next_available_at = datetime.fromtimestamp(expiry_ts)
        else:
            next_slot_count = sum(1 for t in counted_timestamps if abs(t - oldest_ts) <= 1e-6)
            if has_restriction:
                next_available_at = datetime.fromtimestamp(restriction_until_ts)  # type: ignore[arg-type]
    elif has_restriction:
        dt = datetime.fromtimestamp(restriction_until_ts)  # type: ignore[arg-type]
        next_available_at = dt
        full_quota_at = dt

    return {
        "next_available_at": next_available_at,
        "oldest_expiry_at": oldest_expiry_at,
        "next_slot_count": next_slot_count,
        "full_quota_at": full_quota_at,
    }
