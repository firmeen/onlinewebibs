from __future__ import annotations

import os
import time
from pathlib import Path
from datetime import datetime
from collections import deque
from contextlib import contextmanager

from rich import box
from rich.console import Console, Group
from rich.live import Live
from rich.panel import Panel
from rich.table import Table
from rich.text import Text
from rich.progress_bar import ProgressBar

from oic_all_dim import (
    auth_status,
    credential_values,
    run_auto_auth,
    schedule_available,
    next_schedule_start,
    THAILAND_TZ,
)


# ============================================================
# CONFIGURATION
# ============================================================

PROJECT_ROOT = Path(__file__).resolve().parent

LOCK_PATH = (
    PROJECT_ROOT
    / "output"
    / "oic_all_dim"
    / "auto_auth.lock"
)

INTERVAL = 20 * 60
RETRY_DELAY = 60
MAX_HISTORY = 8

console = Console()


# ============================================================
# SINGLE INSTANCE LOCK
# ============================================================

@contextmanager
def instance_lock():
    LOCK_PATH.parent.mkdir(
        parents=True,
        exist_ok=True,
    )

    with LOCK_PATH.open("a+b") as lock:

        if lock.seek(0, os.SEEK_END) == 0:
            lock.write(b"\0")
            lock.flush()

        lock.seek(0)

        try:
            if os.name == "nt":
                import msvcrt

                msvcrt.locking(
                    lock.fileno(),
                    msvcrt.LK_NBLCK,
                    1,
                )

            else:
                import fcntl

                fcntl.flock(
                    lock.fileno(),
                    fcntl.LOCK_EX | fcntl.LOCK_NB,
                )

        except OSError:
            yield False
            return

        try:
            yield True

        finally:
            lock.seek(0)

            if os.name == "nt":
                msvcrt.locking(
                    lock.fileno(),
                    msvcrt.LK_UNLCK,
                    1,
                )

            else:
                fcntl.flock(
                    lock.fileno(),
                    fcntl.LOCK_UN,
                )


def auto_auth_running() -> bool:
    with instance_lock() as acquired:
        return not acquired


# ============================================================
# AUTO AUTH MONITOR
# ============================================================

class AutoAuthMonitor:

    def __init__(self):

        self.started_at = time.time()

        # Schedule from the last successful Selenium login.
        # Never schedule from JWT expiry or last_refresh.

        self.last_auth = float(
            auth_status().get("last_login") or 0
        )

        self.retry_at = 0

        self.successes = 0
        self.failures = 0

        self.operation = "IDLE"
        self.env_state = "LOADED"
        self.last_error = "-"

        self.history = deque(maxlen=MAX_HISTORY)

        self.log("AUTO AUTH MONITOR STARTED", "cyan")
        self.log("AUTH SCRIPT: oic_auth.py")
        self.log("MODE: FULL SELENIUM LOGIN")
        self.log("INTERVAL: 20 MINUTES")


    # ========================================================
    # HELPERS
    # ========================================================

    def log(self, message, style="white"):

        self.history.append((
            datetime.now(THAILAND_TZ).strftime("%H:%M:%S"),
            message,
            style,
        ))


    @staticmethod
    def format_time(value):

        if not value:
            return "-"

        return datetime.fromtimestamp(value, THAILAND_TZ).strftime(
            "%Y-%m-%d %H:%M:%S"
        )


    @staticmethod
    def format_duration(seconds):

        seconds = max(0, int(seconds))

        hours, remainder = divmod(seconds, 3600)
        minutes, seconds = divmod(remainder, 60)

        return f"{hours:02}:{minutes:02}:{seconds:02}"


    def sync_last_auth(self):

        status = auth_status()

        latest = float(
            status.get("last_login") or 0
        )

        # Manual AUTO AUTH in Main Collector also resets
        # the schedule after a successful Selenium login.

        if latest > self.last_auth:

            self.last_auth = latest
            self.retry_at = 0
            self.env_state = "RELOADED"
            self.last_error = "-"

            self.log(
                "SHARED LOGIN DETECTED",
                "cyan",
            )

            self.log(
                "NEXT AUTH: "
                + self.format_time(
                    self.next_auth_time()
                )
            )


    def next_auth_time(self, now=None):

        now = time.time() if now is None else now
        scheduled = max(
            now,
            self.last_auth + INTERVAL if self.last_auth else self.started_at,
            self.retry_at,
            float(auth_status().get("retry_not_before") or 0),
        )
        return next_schedule_start("auth", at=scheduled)


    # ========================================================
    # FULL SELENIUM AUTHENTICATION
    # ========================================================

    def execute_auth(self):

        if not schedule_available("auth"):
            self.operation = "WAITING SCHEDULE"
            return

        self.operation = "AUTHENTICATING"
        self.env_state = "UPDATING"
        self.last_error = "-"

        self.log(
            "AUTH | STARTING oic_auth.py",
            "cyan",
        )

        try:

            previous_login = float(
                auth_status().get("last_login") or 0
            )

            # Existing authentication workflow:
            #
            # run_auto_auth(force=True)
            #     -> oic_auth_supervisor.py
            #     -> oic_auth.py
            #     -> Selenium Login
            #     -> Capture Cookie + Bearer JWT
            #     -> Update .env
            #
            # Reuse existing browser cleanup, authentication
            # locks and session validation.
            #
            # A forced login can invalidate an existing server
            # session. Collection recovery remains responsible
            # for affected requests.

            run_auto_auth(
                force=True,
                stop=lambda: not schedule_available("auth"),
            )

            # Reload both credentials from the updated .env.

            cookie, token = credential_values()

            status = auth_status()

            completed_at = float(
                status.get("last_login") or 0
            )

            if not cookie or not token:

                raise RuntimeError(
                    "CREDENTIALS_MISSING"
                )

            if completed_at <= previous_login:

                raise RuntimeError(
                    "LOGIN_NOT_CONFIRMED"
                )

            # Start the next 20-minute cycle only after
            # successful Selenium authentication.

            self.last_auth = completed_at

            self.retry_at = 0
            self.successes += 1

            self.operation = "IDLE"
            self.env_state = "RELOADED"

            self.log(
                "SELENIUM LOGIN SUCCESS",
                "green",
            )

            self.log(
                "OIC_COOKIE CAPTURED",
                "green",
            )

            self.log(
                "OIC_BEARER_TOKEN CAPTURED",
                "green",
            )

            self.log(
                "RELOAD .ENV SUCCESS",
                "green",
            )

            self.log(
                "NEXT AUTH: "
                + self.format_time(
                    self.next_auth_time()
                )
            )

        except Exception as exc:

            if getattr(exc, "kind", "") == "USER_STOP" and not schedule_available("auth"):
                self.operation = "WAITING SCHEDULE"
                self.env_state = "LOADED"
                self.log("AUTH WINDOW CLOSED", "yellow")
                return

            self.failures += 1

            status = auth_status()

            self.last_error = str(
                status.get("last_failure_reason")
                or getattr(
                    exc,
                    "kind",
                    type(exc).__name__,
                )
            )

            delay = max(
                RETRY_DELAY,
                float(
                    getattr(exc, "delay", 0) or 0
                ),
            )

            # Avoid repeatedly submitting invalid credentials.

            if self.last_error in {
                "ACCOUNT_LOCKED",
                "INVALID_CREDENTIALS",
                "CONFIG_MISSING",
            }:

                delay = INTERVAL

            self.retry_at = time.time() + delay

            self.operation = "RETRY WAIT"
            self.env_state = "NOT VERIFIED"

            self.log(
                f"AUTH FAILED | {self.last_error}",
                "red",
            )

            self.log(
                "NEXT RETRY: "
                + self.format_time(
                    self.next_auth_time()
                ),
                "yellow",
            )


    # ========================================================
    # DASHBOARD HEADER
    # ========================================================

    def render_header(self):

        return Panel(
            Text(
                "OIC AUTO AUTH | INDEPENDENT MONITOR",
                style="bold white",
                justify="center",
            ),
            subtitle="SELENIUM LOGIN / FIXED INTERVAL",
            border_style="#527E95",
            box=box.ROUNDED,
        )


    # ========================================================
    # DASHBOARD OVERVIEW
    # ========================================================

    def render_overview(self):

        remaining = max(
            0,
            int(
                self.next_auth_time() - time.time()
            ),
        )

        minutes, seconds = divmod(
            remaining,
            60,
        )

        overview = Table.grid(expand=True)

        overview.add_column(ratio=1)
        overview.add_column(ratio=1)
        overview.add_column(ratio=1)

        overview.add_row(
            Text("INTERVAL", style="dim"),
            Text("NEXT AUTH IN", style="dim"),
            Text("OPERATION", style="dim"),
        )

        countdown = (
            "RUNNING"
            if self.operation == "AUTHENTICATING"
            else self.format_duration(remaining)
        )

        styles = {
            "IDLE": "bold white",
            "AUTHENTICATING": "bold cyan",
            "RETRY WAIT": "bold yellow",
            "WAITING SCHEDULE": "bold yellow",
        }

        overview.add_row(
            Text(
                "20 MINUTES",
                style="bold white",
            ),
            Text(
                countdown,
                style="bold cyan",
            ),
            Text(
                self.operation,
                style=styles.get(
                    self.operation,
                    "white",
                ),
            ),
        )

        progress = ProgressBar(
            total=INTERVAL,
            completed=max(
                0,
                min(
                    INTERVAL,
                    INTERVAL - remaining,
                ),
            ),
            width=None,
            complete_style="#527E95",
            finished_style="#527E95",
        )

        return Panel(
            Group(
                overview,
                Text(""),
                progress,
            ),
            border_style="#30404D",
            box=box.ROUNDED,
        )


    # ========================================================
    # DASHBOARD AUTHENTICATION STATUS
    # ========================================================

    def render_status(self):

        status = auth_status()

        cookie, token = credential_values()

        table = Table(
            box=box.SIMPLE,
            expand=True,
            show_header=False,
            padding=(0, 1),
            border_style="#30404D",
        )

        table.add_column(
            style="dim",
            ratio=1,
        )

        table.add_column(
            ratio=2,
        )

        rows = [
            (
                "Process ID",
                str(os.getpid()),
            ),
            (
                "Monitor uptime",
                self.format_duration(
                    time.time() - self.started_at
                ),
            ),
            (
                "Auth script",
                "oic_auth.py",
            ),
            (
                "Auth mode",
                "FULL SELENIUM LOGIN",
            ),
            (
                "Last successful login",
                self.format_time(
                    self.last_auth
                ),
            ),
            (
                "Next scheduled login",
                self.format_time(
                    self.next_auth_time()
                ),
            ),
            (
                "Successful logins",
                Text(
                    str(self.successes),
                    style="green",
                ),
            ),
            (
                "Failed attempts",
                Text(
                    str(self.failures),
                    style=(
                        "red"
                        if self.failures
                        else "white"
                    ),
                ),
            ),
            (
                "Shared auth state",
                str(
                    status.get(
                        "state",
                        "IDLE",
                    )
                ),
            ),
            (
                "OIC_COOKIE",
                Text(
                    "LOADED" if cookie else "MISSING",
                    style="green" if cookie else "red",
                ),
            ),
            (
                "OIC_BEARER_TOKEN",
                Text(
                    "LOADED" if token else "MISSING",
                    style="green" if token else "red",
                ),
            ),
            (
                "ENV status",
                self.env_state,
            ),
            (
                "Last error",
                Text(
                    self.last_error,
                    style=(
                        "red"
                        if self.last_error != "-"
                        else "dim"
                    ),
                ),
            ),
        ]

        for label, value in rows:

            table.add_row(
                label,
                value,
            )

        return Panel(
            table,
            title="01 / AUTHENTICATION STATUS",
            title_align="left",
            border_style="#30404D",
            box=box.ROUNDED,
        )


    # ========================================================
    # DASHBOARD RECENT ACTIVITY
    # ========================================================

    def render_activity(self):

        table = Table.grid(
            expand=True,
            padding=(0, 1),
        )

        table.add_column(
            width=10,
            style="dim",
        )

        table.add_column(
            ratio=1,
        )

        for stamp, message, style in tuple(self.history):

            table.add_row(
                stamp,
                Text(
                    message,
                    style=style,
                ),
            )

        return Panel(
            table,
            title="02 / RECENT ACTIVITY",
            title_align="left",
            border_style="#30404D",
            box=box.ROUNDED,
        )


    # ========================================================
    # COMPLETE DASHBOARD
    # ========================================================

    def dashboard(self):

        return Group(
            self.render_header(),
            self.render_overview(),
            self.render_status(),
            self.render_activity(),
            Text(
                "Ctrl+C: Stop AUTO AUTH only"
                " | Independent process"
                " | Cookie + Bearer JWT",
                style="dim",
            ),
        )


    # ========================================================
    # MAIN LOOP
    # ========================================================

    def run(self):

        with Live(
            get_renderable=self.dashboard,
            console=console,
            refresh_per_second=2,
            screen=True,
        ):

            while True:

                self.sync_last_auth()

                now = time.time()

                # Scheduling depends only on the last successful
                # Selenium login and retry deadlines.
                #
                # No JWT lifetime checks.
                # No last_refresh scheduling.
                # No waiting on stale REFRESHING status.
                # Existing authentication locks serialize login
                # and recovery operations.

                if not schedule_available("auth", at=now):

                    if self.operation != "WAITING SCHEDULE":
                        self.log("AUTH WINDOW CLOSED", "yellow")
                    self.operation = "WAITING SCHEDULE"

                elif now >= self.next_auth_time(now):

                    self.execute_auth()

                elif now < self.retry_at:

                    self.operation = "RETRY WAIT"

                else:

                    self.operation = "IDLE"

                time.sleep(1)


# ============================================================
# ENTRY POINT
# ============================================================

def main() -> int:

    os.chdir(PROJECT_ROOT)

    console.set_window_title(
        "OIC AUTO AUTH"
    )

    if not (PROJECT_ROOT / "oic_auth.py").is_file():

        console.print(
            "ERROR: oic_auth.py not found",
            style="bold red",
        )

        return 1

    try:

        with instance_lock() as acquired:

            if not acquired:

                console.print(
                    "AUTO AUTH IS ALREADY RUNNING",
                    style="bold yellow",
                )

                return 0

            AutoAuthMonitor().run()

    except KeyboardInterrupt:

        console.print(
            "\nAUTO AUTH MONITOR STOPPED",
            style="bold cyan",
        )

        return 0

    except Exception as exc:

        console.print(
            f"AUTO AUTH ERROR | {type(exc).__name__}",
            style="bold red",
        )

        return 1

    return 0


if __name__ == "__main__":

    # Existing authentication interfaces verified from source.
    # Windows/Selenium runtime and concurrent collection behavior
    # have not been tested.

    raise SystemExit(main())