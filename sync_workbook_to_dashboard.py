import argparse
import getpass
import http.client
import json
import os
import subprocess
import sys
import tempfile
import time
from pathlib import Path
from urllib.error import HTTPError, URLError
from urllib.request import Request, urlopen

from env_file import ENV_FILE, env_value, save_env
from workbook_sync import MAX_WORKBOOK_BYTES, WorkbookSyncError, parse_workbook

TOKEN_ENV = "DASHBOARD_UPLOAD_TOKEN"


DEFAULT_ENDPOINT = "https://offload-dashboard-9cl7.onrender.com/api/upload"
TASK_NAME = "OffloadDashboardWorkbookSync"
CONFIG_DIRECTORY = Path(
    os.environ.get("LOCALAPPDATA")
    or os.environ.get("APPDATA")
    or Path.home()
) / "OffloadDashboard"
CONFIG_PATH = CONFIG_DIRECTORY / "sync-config.json"
SNAPSHOT_NAME = "tracker-latest.xlsx"  # saved in CONFIG_DIRECTORY by the co-authoring refresh
LOG_PATH = CONFIG_DIRECTORY / "dashboard-sync.log"
MAX_LOG_BYTES = 512 * 1024
RETRY_ATTEMPTS = 4
RETRY_DELAYS = (15, 30, 60)
SYNC_STATE_PATH = CONFIG_DIRECTORY / "onedrive-sync-state.json"
SYNC_WARNING_MINUTES = 15
# Same "Availability status" column Explorer shows; the low-level cloud-file
# state is not set on this laptop's OneDrive files, so it cannot be used.
ONEDRIVE_STATUS_SCRIPT = (
    "$p = $env:OFFLOAD_WORKBOOK_PATH; "
    "$d = (New-Object -ComObject Shell.Application).Namespace((Split-Path $p)); "
    "$i = $d.ParseName((Split-Path $p -Leaf)); "
    "foreach ($n in 0..400) { if ($d.GetDetailsOf($null, $n) -eq 'Availability status') "
    "{ $d.GetDetailsOf($i, $n); break } }"
)


def _read_workbook(path):
    workbook_path = Path(path).expanduser()
    if not workbook_path.is_file():
        raise WorkbookSyncError(f"Workbook file does not exist: {workbook_path}")
    size = workbook_path.stat().st_size
    if size <= 0 or size > MAX_WORKBOOK_BYTES:
        raise WorkbookSyncError("The workbook must be between 1 byte and 30 MB.")
    content = workbook_path.read_bytes()
    parse_workbook(content)
    return content


def configure(workbook_path, endpoint):
    workbook_path = Path(workbook_path).expanduser().resolve()
    _read_workbook(workbook_path)
    token = getpass.getpass("Paste the Render DASHBOARD_UPLOAD_TOKEN (input is hidden): ").strip()
    confirmation = getpass.getpass("Paste it again to confirm: ").strip()
    if len(token) < 32 or token != confirmation:
        raise WorkbookSyncError("The upload token must match both entries and be at least 32 characters.")
    if not endpoint.startswith("https://"):
        raise WorkbookSyncError("The dashboard upload endpoint must use HTTPS.")

    save_env({TOKEN_ENV: token}, ENV_FILE)
    CONFIG_DIRECTORY.mkdir(parents=True, exist_ok=True)
    content = json.dumps({
        "workbookPath": str(workbook_path),
        "endpoint": endpoint,
    }, indent=2)
    file_descriptor, temporary_path = tempfile.mkstemp(
        prefix=".sync-config-", suffix=".tmp", dir=CONFIG_DIRECTORY
    )
    try:
        with os.fdopen(file_descriptor, "w", encoding="utf-8", newline="\n") as output:
            output.write(content)
        os.replace(temporary_path, CONFIG_PATH)
    except Exception:
        try:
            os.unlink(temporary_path)
        except OSError:
            pass
        raise
    print(f"Sync settings saved to {CONFIG_PATH}; upload token saved to {ENV_FILE}")


def newest_workbook(workbook_path, snapshot_path=None):
    """The OneDrive copy, or the co-authoring refresh's snapshot if that is newer.

    When the refresh edits the online workbook directly, OneDrive may take a while
    to bring the change down to this laptop; the snapshot it saves is then newer.
    """
    snapshot = Path(snapshot_path or CONFIG_DIRECTORY / SNAPSHOT_NAME)
    workbook = Path(workbook_path).expanduser()
    try:
        if snapshot.is_file() and (not workbook.is_file()
                                   or snapshot.stat().st_mtime > workbook.stat().st_mtime):
            return snapshot
    except OSError:
        pass
    return workbook


def sync_once():
    if not CONFIG_PATH.is_file():
        raise WorkbookSyncError(
            f"Sync is not configured. Run this script with --configure first."
        )
    try:
        config = json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
        workbook_path = config["workbookPath"]
        endpoint = config["endpoint"]
    except (OSError, KeyError, json.JSONDecodeError) as exc:
        raise WorkbookSyncError(f"Could not read sync configuration at {CONFIG_PATH}.") from exc
    token = env_value(TOKEN_ENV, ENV_FILE)
    if not token:
        raise WorkbookSyncError(f"{TOKEN_ENV} is not set in {ENV_FILE.name}. Run --configure again.")
    if not endpoint.startswith("https://"):
        raise WorkbookSyncError("The saved sync configuration is incomplete.")

    content = _read_workbook(newest_workbook(workbook_path))
    request = Request(
        endpoint,
        data=content,
        headers={
            "Authorization": f"Bearer {token}",
            "Content-Type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            "Content-Length": str(len(content)),
            "User-Agent": "OffloadDashboardLocalSync/1.0",
        },
        method="POST",
    )
    try:
        with urlopen(request, timeout=120) as response:
            result = json.loads(response.read().decode("utf-8"))
    except HTTPError as exc:
        try:
            result = json.loads(exc.read().decode("utf-8"))
            message = result.get("error", f"Dashboard upload failed with HTTP {exc.code}.")
        except (UnicodeDecodeError, json.JSONDecodeError):
            message = f"Dashboard upload failed with HTTP {exc.code}."
        raise WorkbookSyncError(message) from exc
    except (URLError, TimeoutError, OSError, http.client.HTTPException) as exc:
        raise WorkbookSyncError(
            "Could not reach the dashboard upload API. Check the internet connection and dashboard URL."
        ) from exc
    if not result.get("ok"):
        raise WorkbookSyncError(result.get("error", "The dashboard rejected the workbook upload."))
    message = (
        f"Dashboard updated: {result['rows']:,} records "
        f"(version {result['version'][:12]})."
    )
    print(message)
    return message


def write_log(line):
    """Keep a short run history; Task Scheduler history is off on this laptop."""
    try:
        CONFIG_DIRECTORY.mkdir(parents=True, exist_ok=True)
        if LOG_PATH.is_file() and LOG_PATH.stat().st_size > MAX_LOG_BYTES:
            os.replace(LOG_PATH, LOG_PATH.with_suffix(".old.log"))
        with LOG_PATH.open("a", encoding="utf-8") as log:
            log.write(f"{time.strftime('%Y-%m-%d %H:%M:%S')} {line}\n")
    except OSError:
        pass


def onedrive_status(workbook_path):
    """Return Explorer's OneDrive status for the workbook, e.g. "Sync pending"."""
    try:
        completed = subprocess.run(
            ["powershell.exe", "-NoProfile", "-NonInteractive", "-Command", ONEDRIVE_STATUS_SCRIPT],
            capture_output=True, text=True, timeout=60,
            env={**os.environ, "OFFLOAD_WORKBOOK_PATH": str(workbook_path)},
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
    except (OSError, subprocess.SubprocessError):
        return None
    status = completed.stdout.strip().replace("‎", "").replace("‏", "")
    return status or None


def check_onedrive_sync(workbook_path, status_reader=onedrive_status, now=time.time):
    """Warn in the log once the online workbook has fallen behind for 15+ minutes."""
    status = status_reader(workbook_path)
    if not status:
        return None
    try:
        state = json.loads(SYNC_STATE_PATH.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        state = {}
    pending_since = state.get("pendingSince")
    if status.startswith("Available"):
        if pending_since is not None:
            minutes = int((now() - pending_since) // 60)
            if minutes >= SYNC_WARNING_MINUTES:
                write_log(f"OneDrive sync recovered after {minutes} min; the online workbook is up to date.")
            _save_sync_state({})
        return status
    if pending_since is None:
        pending_since = now()
        _save_sync_state({"pendingSince": pending_since})
    minutes = int((now() - pending_since) // 60)
    if minutes >= SYNC_WARNING_MINUTES:
        write_log(
            f"WARNING: OneDrive status has been \"{status}\" for {minutes} min; "
            "the online workbook is behind the laptop copy."
        )
    return status


def _save_sync_state(state):
    try:
        CONFIG_DIRECTORY.mkdir(parents=True, exist_ok=True)
        SYNC_STATE_PATH.write_text(json.dumps(state), encoding="utf-8")
    except OSError:
        pass


def configured_workbook_path():
    try:
        return json.loads(CONFIG_PATH.read_text(encoding="utf-8"))["workbookPath"]
    except (OSError, KeyError, ValueError):
        return None


def sync_with_retry(attempts=RETRY_ATTEMPTS, delays=RETRY_DELAYS, sleep=time.sleep):
    """Retry brief failures: the workbook mid-rewrite, a Render restart, a network blip."""
    for attempt in range(1, attempts + 1):
        try:
            message = sync_once()
        except (OSError, WorkbookSyncError) as exc:
            write_log(f"Attempt {attempt}/{attempts} failed: {exc}")
            if attempt == attempts:
                raise
            sleep(delays[min(attempt - 1, len(delays) - 1)])
        else:
            write_log(message if attempt == 1 else f"{message} (attempt {attempt})")
            return message


def allow_task_on_battery(task_name):
    """schtasks cannot set power options; new tasks otherwise skip runs on battery."""
    script = (
        f"$t = Get-ScheduledTask -TaskName '{task_name}'; "
        "$t.Settings.DisallowStartIfOnBatteries = $false; "
        "$t.Settings.StopIfGoingOnBatteries = $false; "
        "$t.Settings.StartWhenAvailable = $true; "
        "$t.Settings.ExecutionTimeLimit = 'PT30M'; "
        "Set-ScheduledTask -InputObject $t | Out-Null"
    )
    subprocess.run(
        ["powershell.exe", "-NoProfile", "-NonInteractive", "-Command", script],
        check=True, capture_output=True, text=True,
    )


def install_task():
    if not CONFIG_PATH.is_file():
        raise WorkbookSyncError("Configure the local sync before installing its scheduled task.")
    script_path = Path(__file__).resolve()
    interpreter = Path(sys.executable)
    if interpreter.with_name("pythonw.exe").is_file():
        interpreter = interpreter.with_name("pythonw.exe")
    action = f'"{interpreter}" "{script_path}" --sync'
    subprocess.run(
        [
            "schtasks.exe", "/Create", "/SC", "MINUTE", "/MO", "5",
            "/TN", TASK_NAME, "/TR", action, "/F", "/IT", "/RL", "LIMITED",
        ],
        check=True,
        capture_output=True,
        text=True,
    )
    allow_task_on_battery(TASK_NAME)
    print("Scheduled workbook sync every 5 minutes while you are signed in.")


def remove_task():
    subprocess.run(
        ["schtasks.exe", "/Delete", "/TN", TASK_NAME, "/F"],
        check=True,
        capture_output=True,
        text=True,
    )
    print("Scheduled workbook sync removed.")


def main():
    parser = argparse.ArgumentParser(
        description="Sync a locally available Excel workbook to the offload dashboard."
    )
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument("--configure", action="store_true", help="Save the workbook path and upload token.")
    mode.add_argument("--sync", action="store_true", help="Upload the configured workbook now.")
    mode.add_argument("--install-task", action="store_true", help="Schedule uploads every five minutes.")
    mode.add_argument("--remove-task", action="store_true", help="Remove the scheduled uploads.")
    parser.add_argument("--workbook", help="Local path to the synced or downloaded Excel workbook.")
    parser.add_argument("--endpoint", default=DEFAULT_ENDPOINT, help=argparse.SUPPRESS)
    args = parser.parse_args()

    try:
        if args.configure:
            if not args.workbook:
                parser.error("--workbook is required with --configure")
            configure(args.workbook, args.endpoint)
            sync_once()
        elif args.install_task:
            install_task()
        elif args.remove_task:
            remove_task()
        else:
            try:
                sync_with_retry()
            finally:
                workbook_path = configured_workbook_path()
                if workbook_path:
                    check_onedrive_sync(workbook_path)
    except (OSError, subprocess.CalledProcessError, WorkbookSyncError) as exc:
        print(f"Workbook sync failed: {exc}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
