import base64
import concurrent.futures
import io
import os
import tempfile
import threading
import time
import unittest
from datetime import datetime, timedelta, timezone
from unittest.mock import MagicMock, patch

import httplib2
from googleapiclient.errors import HttpError

PROJECT_ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", ".."))
import sys
if PROJECT_ROOT not in sys.path:
    sys.path.insert(0, PROJECT_ROOT)

from gmail_security import QuotaManager, SecurityConfig
import main as agent


class TestGmailSendingSecurityEngine(unittest.TestCase):

    def setUp(self):
        self._tmp_files = []

    def tearDown(self):
        for p in self._tmp_files:
            if os.path.exists(p):
                try:
                    os.remove(p)
                except OSError:
                    pass

    def _new_log_path(self) -> str:
        fd, path = tempfile.mkstemp(suffix=".log")
        os.close(fd)
        self._tmp_files.append(path)
        return path

    @staticmethod
    def _write_log_line(
        fh,
        dt: datetime,
        recipient: str,
        status: str,
        msg_id: str = "1a2b3c4d5e6f",
        bounce: str = "N/A",
        error: str = "None",
    ) -> None:
        ts_str = dt.strftime("%Y-%m-%d %H:%M:%S")
        sub_str = dt.strftime("%H:%M:%S") if status in ("SENT", "SUBMITTED") or status.startswith("UNDELIVERED") else "N/A"
        fh.write(
            f"{ts_str} | {recipient} | {status} | Subject: Test Subject | "
            f"ID: {msg_id} | Submitted: {sub_str} | Bounce: {bounce} | Error: {error}\n"
        )

    def test_01_config_validation_fails_closed(self):
        """Verify security config loads only the 2 env vars and fails closed on invalid settings."""
        cfg = SecurityConfig.from_env({
            "GMAIL_SECURITY_ENABLED": "true",
            "GMAIL_MAX_EMAILS_PER_24H": "400",
        }.get)
        cfg.validate()
        self.assertTrue(cfg.enabled)
        self.assertEqual(cfg.max_emails_per_24h, 400)
        self.assertEqual(cfg.effective_limit, 400)
        self.assertEqual(cfg.limit_window_hours, 24.0)

        for bad in (
            {"GMAIL_SECURITY_ENABLED": "maybe"},
            {"GMAIL_SECURITY_ENABLED": "true", "GMAIL_MAX_EMAILS_PER_24H": "0"},
            {"GMAIL_SECURITY_ENABLED": "true", "GMAIL_MAX_EMAILS_PER_24H": "-5"},
            {"GMAIL_SECURITY_ENABLED": "true", "GMAIL_MAX_EMAILS_PER_24H": "abc"},
        ):
            bad_cfg = SecurityConfig.from_env(bad.get)
            with self.assertRaises(ValueError, msg=f"Should fail closed for {bad}"):
                bad_cfg.validate()

        with tempfile.NamedTemporaryFile("w", suffix=".env", delete=False) as f_env:
            f_env.write("GMAIL_SECURITY_ENABLED=false\nGMAIL_MAX_EMAILS_PER_24H=0\n")
            tmp_env = f_env.name
        try:
            dis_cfg = agent.Config(env_path=tmp_env)
            dis_cfg.validate()
            self.assertFalse(dis_cfg.gmail_security_enabled)
        finally:
            if os.path.exists(tmp_env):
                os.remove(tmp_env)

    def test_02_outreach_log_parsing_and_failed_emails_excluded(self):
        """Read outreach.log directly; count SENT within 24h and ignore failed/bounced/invalid/dry-run entries."""
        log_path = self._new_log_path()
        now_dt = datetime(2026, 12, 24, 12, 0, 0)

        with open(log_path, "w", encoding="utf-8") as f:
            # 3 valid SENT within last 24h
            self._write_log_line(f, now_dt - timedelta(hours=1), "a@example.com", "SENT", msg_id="mid_1")
            self._write_log_line(f, now_dt - timedelta(hours=5), "b@example.com", "SENT", msg_id="mid_2")
            self._write_log_line(f, now_dt - timedelta(hours=23), "c@example.com", "SENT", msg_id="mid_3")
            # 1 older than 24h (must NOT count)
            self._write_log_line(f, now_dt - timedelta(hours=25), "old@example.com", "SENT", msg_id="mid_old")
            # Failed / bounced / invalid / uncertain / dry-run within 24h (must NOT count)
            self._write_log_line(f, now_dt - timedelta(hours=1), "fail@example.com", "FAILED_TO_SUBMIT", msg_id="N/A", error="HTTP 429")
            self._write_log_line(f, now_dt - timedelta(hours=1), "inv@example.com", "INVALID", msg_id="N/A", error="Invalid")
            self._write_log_line(f, now_dt - timedelta(hours=1), "bounce@example.com", "UNDELIVERED (550 5.1.1)", msg_id="mid_b", bounce="11:05:00", error="550")
            self._write_log_line(f, now_dt - timedelta(hours=1), "unc@example.com", "UNCERTAIN", msg_id="N/A", error="Timeout")
            self._write_log_line(f, now_dt - timedelta(hours=1), "dry@example.com", "SENT", msg_id="dry_run_123456")

        cfg = SecurityConfig(enabled=True, max_emails_per_24h=400)
        qm = QuotaManager(cfg, log_path=log_path)
        st = qm.initialize(now_ts=now_dt.timestamp())

        self.assertEqual(st.accepted_count, 3)
        self.assertEqual(st.total_used, 3)
        self.assertEqual(st.remaining_allowance, 397)
        self.assertTrue(st.can_send)
        self.assertFalse(os.path.exists(os.path.join("data", "gmail_security.db")))

    def test_03_rolling_window_expiry_380_at_23h_then_400_after_24h(self):
        """380 emails sent 23h ago leave 20 slots; once past 24h, all 400 slots become available again."""
        log_path = self._new_log_path()
        t_send_dt = datetime(2026, 12, 23, 12, 0, 0)

        with open(log_path, "w", encoding="utf-8") as f:
            for i in range(380):
                self._write_log_line(f, t_send_dt, f"rec_{i}@example.com", "SENT", msg_id=f"mid_{i}")

        cfg = SecurityConfig(enabled=True, max_emails_per_24h=400)
        qm = QuotaManager(cfg, log_path=log_path)

        # At 23 hours later -> 380 used, 20 remaining
        t_23h = (t_send_dt + timedelta(hours=23)).timestamp()
        st_23h = qm.initialize(now_ts=t_23h)
        self.assertEqual(st_23h.total_used, 380)
        self.assertEqual(st_23h.remaining_allowance, 20)
        self.assertTrue(st_23h.can_send)

        # At exactly 24 hours + 1 second later -> 0 used, 400 remaining
        t_after_24h = (t_send_dt + timedelta(hours=24, seconds=1)).timestamp()
        st_after = qm.get_status(now_ts=t_after_24h)
        self.assertEqual(st_after.total_used, 0)
        self.assertEqual(st_after.remaining_allowance, 400)
        self.assertTrue(st_after.can_send)

        # Also verify exact 24h boundary stops counting old sends
        t_exact_24h = (t_send_dt + timedelta(hours=24)).timestamp()
        st_exact = qm.get_status(now_ts=t_exact_24h)
        self.assertEqual(st_exact.total_used, 0)
        self.assertEqual(st_exact.remaining_allowance, 400)

    def test_04_ten_workers_concurrent_atomic_reservation(self):
        """10 workers concurrently requesting quota must never exceed GMAIL_MAX_EMAILS_PER_24H or duplicate slots."""
        log_path = self._new_log_path()
        now_dt = datetime(2026, 12, 24, 10, 0, 0)

        with open(log_path, "w", encoding="utf-8") as f:
            for i in range(375):
                self._write_log_line(f, now_dt - timedelta(hours=2), f"hist_{i}@example.com", "SENT", msg_id=f"h_{i}")

        cfg = SecurityConfig(enabled=True, max_emails_per_24h=400)
        qm = QuotaManager(cfg, log_path=log_path)
        qm.initialize(now_ts=now_dt.timestamp())

        reservation_ids = []
        lock = threading.Lock()

        def worker_req(idx: int):
            dec = qm.request_send_slot(recipient=f"w{idx}@example.com", now_ts=now_dt.timestamp())
            if dec.allowed:
                with lock:
                    reservation_ids.append(dec.reservation_id)
                time.sleep(0.01)
                qm.finalize_accepted(dec.reservation_id, gmail_message_id=f"mid_{idx}", accepted_ts=now_dt.timestamp())
            return dec.allowed

        with concurrent.futures.ThreadPoolExecutor(max_workers=10) as ex:
            results = list(ex.map(worker_req, range(60)))

        self.assertEqual(sum(1 for r in results if r), 25)
        self.assertEqual(len(reservation_ids), 25)
        self.assertEqual(len(set(reservation_ids)), 25)

        st = qm.get_status(now_ts=now_dt.timestamp())
        self.assertEqual(st.total_used, 400)
        self.assertEqual(st.remaining_allowance, 0)
        self.assertTrue(st.is_paused)
        self.assertFalse(st.can_send)

    def test_05_exact_400_allows_400_and_blocks_401st(self):
        """GMAIL_MAX_EMAILS_PER_24H=400 allows exactly 400 sends and blocks the 401st."""
        log_path = self._new_log_path()
        cfg = SecurityConfig.from_env({
            "GMAIL_SECURITY_ENABLED": "true",
            "GMAIL_MAX_EMAILS_PER_24H": "400",
        }.get)
        cfg.validate()

        qm = QuotaManager(cfg, log_path=log_path)
        now_ts = datetime(2026, 12, 24, 12, 0, 0).timestamp()
        st0 = qm.initialize(now_ts=now_ts)
        self.assertEqual(st0.max_emails_per_window, 400)
        self.assertEqual(st0.remaining_allowance, 400)

        for i in range(1, 401):
            dec = qm.request_send_slot(f"rec_{i}@example.com", now_ts=now_ts + i * 0.01)
            self.assertTrue(dec.allowed, f"Request #{i} must be allowed")
            qm.finalize_accepted(dec.reservation_id, gmail_message_id=f"mid_{i}", accepted_ts=now_ts + i * 0.01)

        dec_401 = qm.request_send_slot("rec_401@example.com", now_ts=now_ts + 5.0)
        self.assertFalse(dec_401.allowed, "401st request must be blocked")
        self.assertEqual(dec_401.status.total_used, 400)
        self.assertEqual(dec_401.status.remaining_allowance, 0)
        self.assertTrue(dec_401.status.is_paused)
        self.assertIsNotNone(dec_401.next_available_at)
        self.assertAlmostEqual(dec_401.next_available_at.timestamp(), now_ts + 0.01 + 86400.0, places=1)

    def test_06_restart_reads_outreach_log_and_excludes_failed_sends(self):
        """After sends are logged to outreach.log (including failures), restart reads exact SENT count from log."""
        log_path = self._new_log_path()
        with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as f_xlsx:
            tmp_xlsx = f_xlsx.name

        try:
            cfg = agent.Config(env_path=None)
            cfg.gmail_security_enabled = True
            cfg.gmail_max_emails_per_24h = 5
            cfg.security.enabled = True
            cfg.security.max_emails_per_24h = 5
            cfg.num_workers = 4
            cfg.gmail_api_request_delay = 0.0
            cfg.max_retries = 0
            cfg.log_file = log_path
            cfg.excel_directory_file = tmp_xlsx
            cfg.validate()

            logger = agent.OutreachLogger(log_path)
            directory = agent.RecruiterDirectory(tmp_xlsx)
            qm1 = QuotaManager(cfg.security, log_path=log_path)
            qm1.initialize()

            mock_svc = MagicMock()
            def mock_send(userId, body):
                raw_bytes = base64.urlsafe_b64decode(body.get("raw", "").encode("utf-8"))
                m = MagicMock()
                def _ex():
                    if b"fail@example.com" in raw_bytes:
                        resp = httplib2.Response({"status": 400, "reason": "Bad Request"})
                        raise HttpError(resp, b"Invalid To header")
                    return {"id": f"mid_{abs(hash(raw_bytes[:100])) % 100000}"}
                m.execute.side_effect = _ex
                return m
            mock_svc.users().messages().send.side_effect = mock_send

            all_recs, sub_recs = agent.process_recipients_concurrently(
                recipients=["ok1@example.com", "fail@example.com", "ok2@example.com"],
                service=mock_svc,
                subject="Test",
                html_template="<p>Hi</p>",
                resume_path=agent.DEFAULT_RESUME,
                logger=logger,
                directory=directory,
                config=cfg,
                quota_manager=qm1,
            )
            logger.flush()

            self.assertEqual(len(sub_recs), 2)
            self.assertEqual(sum(1 for r in all_recs if r["status"] == "FAILED_TO_SUBMIT"), 1)
            self.assertEqual(qm1.get_status().total_used, 2)

            # Simulate restart: fresh QuotaManager reading only outreach.log
            qm2 = QuotaManager(cfg.security, log_path=log_path)
            st2 = qm2.initialize()
            self.assertEqual(st2.total_used, 2)
            self.assertEqual(st2.remaining_allowance, 3)
            self.assertFalse(os.path.exists(os.path.join("data", "gmail_security.db")))
        finally:
            if os.path.exists(tmp_xlsx):
                os.remove(tmp_xlsx)

    def test_07_live_dashboard_quota_and_429_restriction_pause(self):
        """Verify dashboard displays limit/used/remaining/note and pauses cleanly when limit or 429 is hit."""
        log_path = self._new_log_path()
        now_dt = datetime.now()
        with open(log_path, "w", encoding="utf-8") as f:
            for i in range(8):
                self._write_log_line(f, now_dt - timedelta(hours=1), f"prev_{i}@example.com", "SENT", msg_id=f"p_{i}")

        cfg = SecurityConfig(enabled=True, max_emails_per_24h=15)
        qm = QuotaManager(cfg, log_path=log_path)
        startup_status = qm.initialize()

        dash = agent.LiveDashboard(total_recipients=10, is_live=True, num_workers=10)
        captured_frames = []
        orig_render = dash._render_locked
        def spy_render(force=False):
            orig_render(force=force)
            if dash.last_rendered_lines:
                captured_frames.append("\n".join(dash.last_rendered_lines))
        dash._render_locked = spy_render

        with patch("sys.stdout", new=io.StringIO()):
            dash.set_counter("TOTAL_INPUT", 10)
            dash.set_counter("NEW_RECIPIENTS", 10)
            dash.set_quota_status(startup_status)
            dash.refresh(force=True)

            startup_frame = captured_frames[-1]
            self.assertIn("Recruiter Gmail Outreach Agent | LIVE | Workers: 10", startup_frame)
            self.assertIn("Progress: [", startup_frame)
            self.assertIn("Summary : Sent 0 | Failed 0 | Invalid 0 | Undelivered 0", startup_frame)
            self.assertIn("Quota   : Used 8/15 | Remaining 7", startup_frame)
            self.assertNotIn("500 emails", startup_frame)
            self.assertNotIn("GMAIL SENDING SECURITY", startup_frame)

            mock_svc = MagicMock()
            lock = threading.Lock()
            counter = {"n": 0}
            def ok_send(userId, body):
                m = MagicMock()
                def _ex():
                    with lock:
                        counter["n"] += 1
                        idx = counter["n"]
                    time.sleep(0.01)
                    return {"id": f"c2_mid_{idx}"}
                m.execute.side_effect = _ex
                return m
            mock_svc.users().messages().send.side_effect = ok_send

            all_recs, sub_recs = agent.process_recipients_concurrently(
                recipients=[f"c2_{i}@example.com" for i in range(10)],
                service=mock_svc,
                subject="Camp2",
                html_template="<p>Hi</p>",
                resume_path=agent.DEFAULT_RESUME,
                dashboard=dash,
                num_workers=10,
                api_call_delay=0.0,
                quota_manager=qm,
            )

            self.assertEqual(len(sub_recs), 7)
            self.assertEqual(sum(1 for r in all_recs if r["status"] == "FAILED_TO_SUBMIT"), 0)

            final_frame = captured_frames[-1]
            self.assertIn("Summary : Sent 7 | Failed 0 | Invalid 0 | Undelivered 0", final_frame)
            self.assertIn("Quota   : Used 15/15 | Remaining 0 [PAUSED]", final_frame)
            self.assertIn("Recovery: Next slot in", final_frame)
            self.assertIn("Full quota in", final_frame)

        # Verify long-window Gmail 429 restriction pauses cleanly
        qm2 = QuotaManager(SecurityConfig(enabled=True, max_emails_per_24h=50), log_path=self._new_log_path())
        qm2.initialize()
        future_iso = (datetime.now(timezone.utc) + timedelta(minutes=20)).strftime("%Y-%m-%dT%H:%M:%S.000Z")
        rl_svc = MagicMock()
        def send_429(userId, body):
            m = MagicMock()
            def _ex():
                resp = httplib2.Response({"status": 429, "reason": "User-rate limit exceeded"})
                raise HttpError(resp, f"User-rate limit exceeded. Retry after {future_iso} (Mail sending)".encode())
            m.execute.side_effect = _ex
            return m
        rl_svc.users().messages().send.side_effect = send_429

        dash_rl = agent.LiveDashboard(total_recipients=3, is_live=False, num_workers=3)
        agent.process_recipients_concurrently(
            recipients=["r1@example.com", "r2@example.com", "r3@example.com"],
            service=rl_svc,
            subject="S",
            html_template="<p>x</p>",
            resume_path=agent.DEFAULT_RESUME,
            dashboard=dash_rl,
            num_workers=3,
            api_call_delay=0.0,
            quota_manager=qm2,
        )
        self.assertTrue(qm2.get_status().is_paused)
        snap_rl = dash_rl.render_snapshot()
        self.assertIn("[PAUSED]", snap_rl)
        self.assertIn("Next slot in", snap_rl)
        qm2.clear_restriction()
        self.assertTrue(qm2.get_status().can_send)

    def test_08_live_dashboard_persistence_wrapping_and_resize(self):
        """Verify compact persistent layout, exact cursor-up without trailing newline, resize handling, and dumb/non-TTY fallback."""
        import os as _os
        import re as _re

        qm = QuotaManager(SecurityConfig(enabled=True, max_emails_per_24h=400), log_path=self._new_log_path())
        st = qm.initialize()

        # 1. Fixed 80-col interactive terminal: compact 7-line dashboard overwrites cleanly in place
        buf1 = io.StringIO()
        dash1 = agent.LiveDashboard(total_recipients=400, is_live=True, num_workers=3)
        with patch("sys.stdout", new=buf1), \
             patch("shutil.get_terminal_size", return_value=_os.terminal_size((80, 24))):
            dash1.set_quota_status(st)
            first_count = dash1.lines_rendered
            self.assertEqual(first_count, 7)
            self.assertTrue(all(len(l) <= 79 for l in dash1.last_rendered_lines))
            self.assertFalse(buf1.getvalue().endswith("\n"), "Must not end frame with trailing newline")

            buf1.seek(0)
            buf1.truncate(0)
            dash1.update_worker(1, state="SENDING", recipient="recruiter@example.com")
            dash1.refresh(force=True)
            out2 = buf1.getvalue()
            expected_up = first_count - 1
            self.assertTrue(out2.startswith(f"\033[{expected_up}A\r"), f"Expected cursor up {expected_up}, got {out2[:20]!r}")
            self.assertEqual(dash1.lines_rendered, 7)
            self.assertTrue(all(len(l) <= 79 for l in dash1.last_rendered_lines))

        # 2. Terminal resized narrower (100 -> 45 cols): cursor-up accounts for newly wrapped previous rows
        dash2 = agent.LiveDashboard(total_recipients=400, is_live=True, num_workers=3)
        buf2 = io.StringIO()
        with patch("sys.stdout", new=buf2):
            with patch("shutil.get_terminal_size", return_value=_os.terminal_size((100, 24))):
                dash2.set_quota_status(st)
                rendered_at_100 = list(dash2.last_rendered_lines)

            expected_wrapped_rows = agent.LiveDashboard._physical_row_count(rendered_at_100, 45)
            self.assertGreater(expected_wrapped_rows, len(rendered_at_100))

            buf2.seek(0)
            buf2.truncate(0)
            with patch("shutil.get_terminal_size", return_value=_os.terminal_size((45, 24))):
                dash2.refresh(force=True)
                out_resized = buf2.getvalue()
                m = _re.match(r"^\033\[(\d+)A\r", out_resized)
                self.assertIsNotNone(m)
                self.assertEqual(int(m.group(1)), expected_wrapped_rows - 1)
                self.assertTrue(all(len(l) <= 44 for l in dash2.last_rendered_lines))

        # 3. Dumb / non-interactive terminal fallback emits zero ANSI codes during refreshes
        buf_dumb = io.StringIO()
        with patch.dict(os.environ, {"TERM": "dumb"}), patch("sys.stdout", new=buf_dumb):
            dash_fb = agent.LiveDashboard(total_recipients=10, is_live=None, num_workers=3, dry_run=True)
            self.assertFalse(dash_fb.is_live)
            dash_fb.update_worker(1, state="SENDING", recipient="a@example.com")
            dash_fb.refresh(force=True)
            self.assertEqual(buf_dumb.getvalue(), "")
            self.assertIn("DRY RUN", dash_fb.render_snapshot())

    def test_09_rolling_recovery_countdowns_same_timestamps_and_full_quota(self):
        """Verify Next slot / Full quota recovery countdowns, 1s updates, same-timestamp expiry, and FULL QUOTA AVAILABLE — 400/400."""
        log_path = self._new_log_path()
        base_dt = datetime(2026, 12, 23, 14, 11, 0)
        newest_dt = datetime(2026, 12, 24, 12, 52, 0)
        t_check_dt = base_dt + timedelta(hours=23, minutes=41)  # 2026-12-24 13:52:00 -> 19m before oldest expires

        with open(log_path, "w", encoding="utf-8") as f:
            for i in range(5):
                self._write_log_line(f, base_dt, f"oldest_{i}@example.com", "SENT", msg_id=f"old_{i}")
            for i in range(394):
                self._write_log_line(f, base_dt + timedelta(hours=2), f"mid_{i}@example.com", "SENT", msg_id=f"mid_{i}")
            self._write_log_line(f, newest_dt, "newest@example.com", "SENT", msg_id="new_0")

        cfg = SecurityConfig(enabled=True, max_emails_per_24h=400)
        qm = QuotaManager(cfg, log_path=log_path)
        t0 = t_check_dt.timestamp()
        st0 = qm.initialize(now_ts=t0)

        self.assertEqual(st0.total_used, 400)
        self.assertEqual(st0.next_slot_count, 5)
        self.assertAlmostEqual(st0.next_available_at.timestamp(), (base_dt + timedelta(hours=24)).timestamp(), places=1)
        self.assertAlmostEqual(st0.full_quota_at.timestamp(), (newest_dt + timedelta(hours=24)).timestamp(), places=1)

        dash = agent.LiveDashboard(total_recipients=400, is_live=False, num_workers=3)
        dash.set_quota_manager(qm)

        # Render at t0: exhausted -> shows both Next slot (+5), Full quota countdown, and SAFE QUOTA REACHED warning
        lines_t0 = "\n".join(dash._build_lines_locked(now_wall=t0))
        self.assertIn("Quota   : Used 400/400 | Remaining 0 [PAUSED]", lines_t0)
        self.assertIn("Recovery: Next slot in 00h 19m 00s (+5) | Full quota in 23h 00m 00s", lines_t0)
        self.assertIn("SAFE QUOTA REACHED — Sending paused until quota recovers.", lines_t0)

        # 1 second later: countdown updates every second
        lines_t1 = "\n".join(dash._build_lines_locked(now_wall=t0 + 1.0))
        self.assertIn("Recovery: Next slot in 00h 18m 59s (+5) | Full quota in 22h 59m 59s", lines_t1)

        # After oldest batch expires: 5 slots free up; warning disappears automatically
        t_after_oldest = (base_dt + timedelta(hours=24, seconds=1)).timestamp()
        lines_after_old = "\n".join(dash._build_lines_locked(now_wall=t_after_oldest))
        self.assertIn("Quota   : Used 395/400 | Remaining 5", lines_after_old)
        self.assertNotIn("SAFE QUOTA REACHED — Sending paused until quota recovers.", lines_after_old)
        self.assertNotIn("Next slot in", lines_after_old)
        self.assertIn("Recovery: Full quota in", lines_after_old)

        # When next slot is about to become available (< 1h) even before exhaustion -> Next slot shown
        t_about_to_expire = (base_dt + timedelta(hours=25, minutes=30)).timestamp()
        lines_soon = "\n".join(dash._build_lines_locked(now_wall=t_about_to_expire))
        self.assertIn("Recovery: Next slot in 00h 30m 00s", lines_soon)

        # Once all counted emails are > 24 hours old: displays FULL QUOTA AVAILABLE — 400/400 and hides warning
        t_all_expired = (newest_dt + timedelta(hours=24, seconds=1)).timestamp()
        lines_full = "\n".join(dash._build_lines_locked(now_wall=t_all_expired))
        self.assertIn("Quota   : FULL QUOTA AVAILABLE — 400/400", lines_full)
        self.assertNotIn("SAFE QUOTA REACHED — Sending paused until quota recovers.", lines_full)

        # Verify 380 identical-timestamp emails expire simultaneously
        log_same = self._new_log_path()
        with open(log_same, "w", encoding="utf-8") as f:
            for i in range(380):
                self._write_log_line(f, base_dt, f"same_{i}@example.com", "SENT", msg_id=f"s_{i}")
        qm_same = QuotaManager(cfg, log_path=log_same)
        st_same = qm_same.initialize(now_ts=t0)
        self.assertEqual(st_same.total_used, 380)
        self.assertEqual(st_same.next_slot_count, 380)
        self.assertAlmostEqual(st_same.oldest_expiry_at.timestamp(), st_same.full_quota_at.timestamp(), places=1)

    def test_10_http_403_classification_transient_vs_daily_vs_permission(self):
        """Verify HTTP 403 rateLimitExceeded retries, dailyLimitExceeded stops immediately, and permission 403 fails without retry."""
        # 1. Transient per-user 403 rateLimitExceeded -> retries and succeeds
        attempts_rate = {"n": 0}
        def call_rate_403():
            attempts_rate["n"] += 1
            if attempts_rate["n"] == 1:
                resp = httplib2.Response({"status": 403, "reason": "rateLimitExceeded"})
                raise HttpError(resp, b"User-rate limit exceeded")
            return {"id": "ok_after_403_retry"}

        res = agent.execute_with_retry(call_rate_403, max_retries=2, initial_delay=0.01, backoff_factor=1.5)
        self.assertEqual(res, {"id": "ok_after_403_retry"})
        self.assertEqual(attempts_rate["n"], 2)

        # 2. HTTP 403 dailyLimitExceeded -> raises KnownRestrictionError on attempt 1 (no retry)
        attempts_daily = {"n": 0}
        def call_daily_403():
            attempts_daily["n"] += 1
            resp = httplib2.Response({"status": 403, "reason": "dailyLimitExceeded"})
            raise HttpError(resp, b"Daily limit exceeded")

        with self.assertRaises(agent.KnownRestrictionError):
            agent.execute_with_retry(call_daily_403, max_retries=3, initial_delay=0.01)
        self.assertEqual(attempts_daily["n"], 1)

        # 3. Permanent HTTP 403 permission error -> fails immediately without retry
        attempts_perm = {"n": 0}
        def call_perm_403():
            attempts_perm["n"] += 1
            resp = httplib2.Response({"status": 403, "reason": "Forbidden"})
            raise HttpError(resp, b"Insufficient Permission")

        with self.assertRaises(HttpError):
            agent.execute_with_retry(call_perm_403, max_retries=3, initial_delay=0.01)
        self.assertEqual(attempts_perm["n"], 1)


if __name__ == "__main__":
    unittest.main()
