"""On-demand authentication recovery, independent of collection workers.

The parent owns the worker barrier. This process only repairs credentials.
"""
from __future__ import annotations

import argparse
import json
import logging
from logging.handlers import RotatingFileHandler
import os
from pathlib import Path
import shutil
import subprocess
import sys
import time
import uuid

import psutil
from dotenv import dotenv_values

from oic_all_dim import (
    OUTPUT, PROJECT_ROOT, CollectionError, auth_event, auth_status,
    auth_retry_requested, authentication_lock, credential_values,
    ensure_shared_auth, jwt_exp, process_alive,
)

PROFILE_ROOT = OUTPUT / "auth_profiles"
LOGIN_TIMEOUT = 300
RETRY_INITIAL_DELAY = 60
RETRY_MAX_DELAY = 300
POLL_INTERVAL = 0.5
UNKNOWN_FAILURE_LIMIT = 3
LOGGER = logging.getLogger("oic-auth-supervisor")
BLOCKED = {
    "CONFIG_MISSING", "INVALID_CREDENTIALS", "ACCOUNT_LOCKED",
    "UNKNOWN_DIALOG", "SESSION_CONFLICT_LIMIT", "DRIVER_INCOMPATIBLE",
    "ACCESS_DENIED", "TLS_ERROR",
}
# Ambiguous login failures may indicate an invalid password without a known dialog.
AMBIGUOUS = {"LOGIN_TIMEOUT", "UNKNOWN_FAILURE", "DRIVER_ERROR", "NO_RESULT", "FRESH_SESSION_REJECTED"}
TRANSIENT = {
    "CREATE_BROWSER_TIMEOUT", "OPEN_CUBE_TIMEOUT", "CAPTURE_GENTOKEN_TIMEOUT",
    "UPDATE_ENV_TIMEOUT", "BROWSER_TIMEOUT", "INVALID_TOKEN", "ENV_WRITE_FAILED",
    "ENV_CHANGED", "AUTH_ENDPOINT_ERROR", "AUTH_TOKEN_EXPIRED", "RATE_LIMITED",
    "SERVER_UNAVAILABLE", "AUTH_COOKIE_EXPIRED",
}


def parse_args():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--control-dir", type=Path, required=True)
    parser.add_argument("--parent-pid", type=int, required=True)
    parser.add_argument("--parent-created", type=float, required=True)
    parser.add_argument("--once", action="store_true")
    parser.add_argument("--force", action="store_true")
    return parser.parse_args()


def stop_requested(args):
    return ((args.control_dir / "stop.flag").exists()
            or not process_alive(args.parent_pid, args.parent_created))


def report_status(state, **fields):
    auth_event(state, recovery=True, supervisor_pid=os.getpid(), **fields)
    # Only allowlisted codes/counters are supplied by this module.
    LOGGER.info("%s | %s", state, " | ".join(
        f"{key}={value}" for key, value in fields.items()
        if key in {"last_failure_reason", "last_failure_stage", "relogin_attempts",
                   "next_retry_at", "exit_code", "attempt_seconds", "cleanup_status"}
    ))


def read_result(path):
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
        return data if isinstance(data, dict) else {}
    except (OSError, ValueError):
        return {}


def cleanup_browser(profile, child=None, tracked=None):
    """Only terminate the auth attempt's child tree and exact dedicated profile."""
    profile = Path(profile).resolve()
    if profile.parent != PROFILE_ROOT.resolve():
        return False
    targets = dict(tracked or {})
    if child is not None and child.poll() is None:
        try:
            root = psutil.Process(child.pid)
            for proc in root.children(recursive=True):
                targets[proc.pid] = proc
            targets[root.pid] = root
        except psutil.Error:
            pass
    expected = os.path.normcase(str(profile))
    for proc in psutil.process_iter(["name", "cmdline"]):
        try:
            if (proc.info["name"] or "").lower() not in ("chrome.exe", "chrome", "chromium", "chromium.exe"):
                continue
            for arg in proc.info["cmdline"] or ():
                if arg.startswith("--user-data-dir="):
                    value = os.path.normcase(os.path.abspath(arg.split("=", 1)[1].strip('"')))
                    if value == expected:
                        targets[proc.pid] = proc
                        for item in proc.children(recursive=True):
                            targets[item.pid] = item
        except (psutil.Error, OSError, ValueError):
            continue
    for proc in targets.values():
        try:
            if proc.is_running():
                proc.terminate()
        except psutil.Error:
            pass
    _, alive = psutil.wait_procs(list(targets.values()), timeout=3)
    for proc in alive:
        try:
            if proc.is_running():
                proc.kill()
        except psutil.Error:
            pass
    _, alive = psutil.wait_procs(alive, timeout=3)
    if child is not None:
        try:
            child.wait(timeout=3)
        except subprocess.TimeoutExpired:
            child.kill()
            child.wait()
    if alive:
        return False
    try:
        if profile.exists():
            shutil.rmtree(profile)
        return True
    except OSError:
        return False


def cleanup_previous_browsers():
    # Profiles survive a successful detached login or an unexpected supervisor exit.
    # Only profiles created under our dedicated runtime directory are considered.
    PROFILE_ROOT.mkdir(parents=True, exist_ok=True)
    for profile in PROFILE_ROOT.iterdir():
        if (profile.is_dir() and not profile.is_symlink()
                and profile.name.startswith("attempt-")):
            if not cleanup_browser(profile):
                LOGGER.warning("Previous auth profile cleanup incomplete")
                return False
    return True


def run_auth_attempt(args):
    """Equivalent to the manual BAT without pause, with timeout and safe result."""
    profile = PROFILE_ROOT / ("attempt-" + uuid.uuid4().hex)
    profile.mkdir(parents=True)
    result_path = args.control_dir / "login_result.json"
    result_path.unlink(missing_ok=True)
    command = [
        sys.executable, str(PROJECT_ROOT / "oic_auth.py"), "--supervised",
        "--result-file", str(result_path), "--profile-dir", str(profile),
    ]
    child = None
    tracked = {}
    started = time.monotonic()
    result = {"success": False, "stage": "CREATE_BROWSER", "error_code": "NO_RESULT"}
    try:
        child = subprocess.Popen(
            command, cwd=str(PROJECT_ROOT), stdin=subprocess.DEVNULL,
            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
            creationflags=getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0),
        )
        while child.poll() is None:
            try:
                for proc in psutil.Process(child.pid).children(recursive=True):
                    tracked[proc.pid] = proc
            except psutil.Error:
                pass
            if stop_requested(args):
                result.update(error_code="USER_STOP")
                return result, profile
            if time.monotonic() - started >= LOGIN_TIMEOUT:
                result.update(stage=read_result(result_path).get("stage", "LOGIN"),
                              error_code="BROWSER_TIMEOUT")
                return result, profile
            time.sleep(POLL_INTERVAL)
        result.update(read_result(result_path))
        result["exit_code"] = child.returncode
        if child.returncode == 130:
            result.update(success=False, error_code="USER_STOP")
        elif child.returncode != 0 or not result.get("completed"):
            result["success"] = False
            result["error_code"] = result.get("error_code") or "NO_RESULT"
        return result, profile
    except OSError:
        result.update(error_code="DRIVER_ERROR")
        return result, profile
    finally:
        result["attempt_seconds"] = round(time.monotonic() - started, 1)
        if not result.get("success"):
            result["cleanup_status"] = "COMPLETED" if cleanup_browser(profile, child, tracked) else "INCOMPLETE"


def validate_credentials(args):
    # Never allow this call to launch a second supervisor. It obtains auth.lock
    # itself, so this must be called outside the browser attempt's auth.lock.
    cookie, token = ensure_shared_auth(
        "AH", lambda: stop_requested(args), validate=True, allow_login=False,
    )
    if not cookie or jwt_exp(token) <= time.time() + 60:
        raise CollectionError("AUTH_ENDPOINT_ERROR", "No usable shared credentials")
    if (cookie, token) != credential_values():
        raise CollectionError("AUTH_ENDPOINT_ERROR", "Shared credentials changed during validation")
    return cookie, token


def wait_for_retry(args, delay, expected, config, not_before=0):
    deadline = time.monotonic() + delay if delay is not None else None
    while not stop_requested(args):
        manual = auth_retry_requested() if time.time() >= not_before else False
        changed = credential_values() != expected or login_config() != config
        if time.time() >= not_before:
            if manual or changed:
                return True
            if deadline is not None and time.monotonic() >= deadline:
                return True
        time.sleep(POLL_INTERVAL)
    return False


def login_config():
    values = dotenv_values(PROJECT_ROOT / ".env", interpolate=False, encoding="utf-8-sig")
    return values.get("USER"), values.get("PASSWORD")


def recover_session(args):
    started = time.time()
    failures = 0
    ambiguous = 0
    force = args.force
    pending_profile = None
    auth_retry_requested()  # discard a stale manual request from an earlier recovery
    try:
        while not stop_requested(args):
            expected = credential_values()
            config = login_config()
            error = None
            stage = "VALIDATE"
            retry_after = 0
            # Respect any server-imposed cooldown even before the first probe.
            not_before = float(auth_status().get("retry_not_before") or 0)
            if not_before > time.time():
                report_status("AUTH_RETRY_WAIT", next_retry_at=not_before,
                              recovery_started_at=started, cookie_status="NOT CHECKED")
                if not wait_for_retry(args, not_before-time.time(), expected, config, not_before):
                    break
                continue
            if not force:
                report_status("AUTH_VALIDATING", recovery_started_at=started,
                              next_retry_at=None, cookie_status="CHECKING")
                try:
                    validate_credentials(args)
                    report_status("AUTH_RECOVERED", cookie_status="VALID", next_retry_at=None,
                                  last_error=None, expires=jwt_exp(credential_values()[1]))
                    if pending_profile is not None:
                        auth_event("AUTH_RECOVERED", recovery=True, last_login=time.time(),
                                   relogin_count=auth_status().get("relogin_count", 0)+1)
                        pending_profile = None  # keep the successful browser
                    return 0
                except CollectionError as exc:
                    if exc.kind == "USER_STOP":
                        break
                    error, retry_after = exc.kind, exc.delay
            # A just-created session rejected by GenToken is not a reason to loop
            # immediately through another browser login. Back off first.
            if pending_profile is not None and error == "AUTH_COOKIE_EXPIRED":
                cleanup_browser(pending_profile)
                pending_profile = None
                error, stage = "FRESH_SESSION_REJECTED", "VALIDATE"
            # Only a confirmed expired session (or explicit manual force) warrants a new login.
            if force or error == "AUTH_COOKIE_EXPIRED":
                forced_attempt = force
                force = False
                recent_login = float(auth_status().get("last_login") or 0)
                if not forced_attempt and time.time() - recent_login < 60:
                    report_status("AUTH_RETRY_WAIT", next_retry_at=recent_login+60,
                                  recovery_started_at=started, cookie_status="REJECTED")
                    if not wait_for_retry(args, 60, expected, config, recent_login+60):
                        break
                    continue
                if not all(config) or not (PROJECT_ROOT / "oic_auth.py").is_file():
                    error, stage = "CONFIG_MISSING", "LOAD_CREDENTIALS"
                else:
                    try:
                        with authentication_lock(lambda: stop_requested(args)):
                            # A changed pair must be validated before another browser login.
                            if not forced_attempt and credential_values() != expected:
                                continue
                            if not cleanup_previous_browsers():
                                error, stage = "BROWSER_CLEANUP_FAILED", "CLEANUP"
                            else:
                                report_status("RELOGIN_RUNNING", cookie_status="CHECKING",
                                              recovery_started_at=started, next_retry_at=None,
                                              relogin_attempts=auth_status().get("relogin_attempts", 0)+1)
                                result, profile = run_auth_attempt(args)
                                stage = result.get("stage", "LOGIN")
                                if result.get("success"):
                                    pending_profile = profile
                                    # Validate immediately outside auth.lock on the next iteration.
                                    continue
                                error = result.get("error_code") or "NO_RESULT"
                                if error == "USER_STOP":
                                    break
                                report_status("RELOGIN_RUNNING", last_failure_stage=stage,
                                              last_failure_reason=error,
                                              exit_code=result.get("exit_code"),
                                              attempt_seconds=result.get("attempt_seconds"),
                                              cleanup_status=result.get("cleanup_status"),
                                              relogin_failures=auth_status().get("relogin_failures", 0)+1)
                    except CollectionError as exc:
                        if exc.kind == "USER_STOP":
                            break
                        error, retry_after = exc.kind, exc.delay
            failures += 1
            if error in AMBIGUOUS or error not in (TRANSIENT | BLOCKED):
                ambiguous += 1
            else:
                ambiguous = 0
            blocked = error in BLOCKED or ambiguous >= UNKNOWN_FAILURE_LIMIT
            if error == "RATE_LIMITED":
                retry_after = max(retry_after, 60)
            delay = None if blocked else max(retry_after, min(RETRY_MAX_DELAY,
                RETRY_INITIAL_DELAY * 2 ** min(failures - 1, 3)))
            retry_not_before = time.time() + retry_after if retry_after else 0
            report_status("WAITING_AUTH" if blocked else "AUTH_RETRY_WAIT",
                          cookie_status="REJECTED", recovery_started_at=started,
                          next_retry_at=time.time()+delay if delay is not None else None,
                          last_error=error, last_failure_reason=error,
                          last_failure_stage=stage, last_failure_at=time.time(),
                          retry_not_before=retry_not_before)
            if args.once:
                report_status("ERROR", next_retry_at=None, last_error=error)
                return 1
            # A change written by this attempt is not a new external retry signal.
            if not wait_for_retry(args, delay, credential_values(), login_config(), retry_not_before):
                break
            if blocked:
                ambiguous = 0
                failures = 0
        report_status("STOPPED", cookie_status="NOT CHECKED", next_retry_at=None)
        return 130
    finally:
        if pending_profile is not None:
            cleanup_browser(pending_profile)


def main():
    args = parse_args()
    OUTPUT.mkdir(parents=True, exist_ok=True)
    args.control_dir.mkdir(parents=True, exist_ok=True)
    handler = RotatingFileHandler(OUTPUT / "auth_recovery.log", maxBytes=2*1024*1024,
                                  backupCount=3, encoding="utf-8")
    handler.setFormatter(logging.Formatter("%(asctime)s | %(message)s"))
    LOGGER.addHandler(handler)
    LOGGER.setLevel(logging.INFO)
    try:
        # Serialize entire recovery cycles, including retry waits; ordinary GenToken
        # refresh uses the original auth.lock, never this recovery lock.
        with authentication_lock(lambda: stop_requested(args),
                                 lock_path=OUTPUT / "auth_recovery.lock", timeout=None):
            return recover_session(args)
    except KeyboardInterrupt:
        return 130
    except CollectionError as exc:
        if exc.kind == "USER_STOP":
            return 130
        LOGGER.error("SUPERVISOR_ERROR | %s", exc.kind)
        return 1
    except Exception as exc:
        LOGGER.error("SUPERVISOR_ERROR | %s", type(exc).__name__)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
