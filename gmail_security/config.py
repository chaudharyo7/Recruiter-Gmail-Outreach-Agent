"""Configuration loader and fail-closed validator for Gmail Sending Security Engine."""

from dataclasses import dataclass, field
from typing import Callable, List, Optional


def _strict_parse_bool(raw: Optional[str], default: bool, key: str) -> tuple[bool, Optional[str]]:
    if raw is None or str(raw).strip() == "":
        return default, None
    s = str(raw).strip().lower()
    if s in ("true", "1", "yes", "y", "on", "enabled"):
        return True, None
    if s in ("false", "0", "no", "n", "off", "disabled"):
        return False, None
    return default, f"{key} must be a boolean (true/false), got '{raw}'"


def _strict_parse_int(raw: Optional[str], default: int, key: str) -> tuple[int, Optional[str]]:
    if raw is None or str(raw).strip() == "":
        return default, None
    try:
        return int(str(raw).strip()), None
    except (ValueError, TypeError):
        return default, f"{key} must be an integer, got '{raw}'"


@dataclass
class SecurityConfig:
    """Configuration for rolling 24-hour Gmail sending security.

    Only GMAIL_SECURITY_ENABLED and GMAIL_MAX_EMAILS_PER_24H are exposed via .env.
    """

    enabled: bool = True
    max_emails_per_24h: int = 400
    limit_window_hours: float = 24.0
    _parse_errors: List[str] = field(default_factory=list, repr=False)

    @classmethod
    def from_env(cls, get_val: Callable[[str], Optional[str]]) -> "SecurityConfig":
        """Load GMAIL_SECURITY_ENABLED and GMAIL_MAX_EMAILS_PER_24H."""
        errors: List[str] = []

        enabled, err = _strict_parse_bool(get_val("GMAIL_SECURITY_ENABLED"), True, "GMAIL_SECURITY_ENABLED")
        if err:
            errors.append(err)

        max_24h, err = _strict_parse_int(get_val("GMAIL_MAX_EMAILS_PER_24H"), 400, "GMAIL_MAX_EMAILS_PER_24H")
        if err:
            errors.append(err)

        return cls(
            enabled=enabled,
            max_emails_per_24h=max_24h,
            _parse_errors=errors,
        )

    def validate(self) -> None:
        """Fail closed (raise ValueError) if enabled and configuration is invalid."""
        for err in self._parse_errors:
            if err.startswith("GMAIL_SECURITY_ENABLED"):
                raise ValueError(err)

        if not self.enabled:
            return

        if self._parse_errors:
            raise ValueError(self._parse_errors[0])

        if not isinstance(self.max_emails_per_24h, int) or self.max_emails_per_24h < 1:
            raise ValueError(
                f"GMAIL_MAX_EMAILS_PER_24H must be a positive integer >= 1, got {self.max_emails_per_24h}"
            )
        if self.limit_window_hours <= 0:
            raise ValueError(
                f"limit_window_hours must be > 0, got {self.limit_window_hours}"
            )

    @property
    def window_seconds(self) -> float:
        return float(self.limit_window_hours) * 3600.0

    @property
    def effective_limit(self) -> int:
        return int(self.max_emails_per_24h)
