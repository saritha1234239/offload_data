import json
import logging
import os
import re
import smtplib
import ssl
import sys
import urllib.error
import urllib.request
import uuid
from datetime import datetime, timedelta, timezone
from email.mime.image import MIMEImage
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from pathlib import Path

from dotenv import load_dotenv


LOGGER = logging.getLogger("dashboard_delivery")
TIMEZONE = timezone(timedelta(hours=5, minutes=30), name="IST")
DEFAULT_DASHBOARD_URL = "https://offload-dashboard-9cl7.onrender.com/"
DEFAULT_WHATSAPP_API_VERSION = "v22.0"
WHATSAPP_BASE_URL = "https://graph.facebook.com"
ENV_FILE = Path(__file__).with_name(".env")
LOG_DIRECTORY = Path(os.environ.get("LOCALAPPDATA") or os.environ.get("APPDATA") or Path.home()) / "OffloadDashboard"
LOG_PATH = LOG_DIRECTORY / "dashboard-email.log"
TASK_NAME = "OffloadDashboardDailyEmail"
TASK_TIME = "14:30"  # IST, the laptop's local time


class DeliveryError(Exception):
    pass


def _required_env(name):
    value = os.environ.get(name, "").strip()
    if not value:
        raise DeliveryError(f"Missing required setting: {name}.")
    return value


def _parse_recipients(value, setting_name):
    recipients = [address.strip() for address in value.split(",") if address.strip()]
    if not recipients:
        raise DeliveryError(f"Configure at least one recipient in {setting_name}.")
    return recipients


def render_dashboard(url=None):
    from playwright.sync_api import Error as PlaywrightError
    from playwright.sync_api import TimeoutError as PlaywrightTimeoutError
    from playwright.sync_api import sync_playwright

    dashboard_url = url or os.environ.get("DASHBOARD_URL", DEFAULT_DASHBOARD_URL)
    chromium_path = os.environ.get("CHROMIUM_PATH")
    try:
        with sync_playwright() as playwright:
            launch_options = {"headless": True, "args": ["--no-sandbox"]}
            if chromium_path:
                launch_options["executable_path"] = chromium_path
            try:
                browser = playwright.chromium.launch(**launch_options)
            except PlaywrightError as launch_error:
                # Playwright's own Chromium goes missing when the package is updated
                # without "playwright install"; Microsoft Edge is on every Windows laptop.
                if chromium_path or os.name != "nt":
                    raise
                LOGGER.warning("Playwright's Chromium did not start (%s); using Microsoft Edge.",
                               str(launch_error).splitlines()[0])
                browser = playwright.chromium.launch(channel="msedge", headless=True)
            try:
                page = browser.new_page(
                    viewport={"width": 1440, "height": 1000},
                    device_scale_factor=1,
                )
                response = page.goto(
                    dashboard_url,
                    wait_until="networkidle",
                    timeout=180_000,
                )
                if response is None or not response.ok:
                    status = response.status if response is not None else "no response"
                    raise DeliveryError(f"Dashboard returned HTTP {status}.")
                page.wait_for_function(
                    "() => Array.isArray(window.offloadWorkbookRecords) "
                    "&& window.offloadWorkbookRecords.length > 0",
                    timeout=30_000,
                )
                return page.screenshot(full_page=True, type="png")
            finally:
                browser.close()
    except DeliveryError:
        raise
    except PlaywrightTimeoutError as exc:
        raise DeliveryError("Timed out while loading the dashboard for its snapshot.") from exc
    except PlaywrightError as exc:
        reason = str(exc).splitlines()[0] if str(exc) else type(exc).__name__
        raise DeliveryError(f"Could not render the dashboard snapshot in Chromium: {reason}") from exc


def build_email(snapshot, recipients, sender, now=None):
    now = now or datetime.now(TIMEZONE)
    date_label = now.strftime("%d %b %Y")
    message = MIMEMultipart("related")
    message["Subject"] = f"Offload dashboard snapshot - {date_label}"
    message["From"] = sender
    # RFC 5322 empty group: recipients stay hidden (BCC) and Exchange Online
    # does not try to resolve the text as an address.
    message["To"] = "undisclosed-recipients:;"
    message["Date"] = now.strftime("%a, %d %b %Y %H:%M:%S %z")

    content = MIMEMultipart("alternative")
    content.attach(MIMEText(
        f"Daily offload dashboard snapshot for {date_label} is attached.",
        "plain",
        "utf-8",
    ))
    content.attach(MIMEText(
        "<p>Daily offload dashboard snapshot for "
        f"{date_label}.</p><img src=\"cid:dashboard-snapshot\" "
        "alt=\"Offload dashboard snapshot\" style=\"width:100%;height:auto\">",
        "html",
        "utf-8",
    ))
    message.attach(content)

    image = MIMEImage(snapshot, _subtype="png")
    image.add_header("Content-ID", "<dashboard-snapshot>")
    image.add_header(
        "Content-Disposition",
        "inline",
        filename=f"offload-dashboard-{now:%Y-%m-%d}.png",
    )
    message.attach(image)
    return message, recipients


def _smtp_features(smtp):
    return ", ".join(sorted(smtp.esmtp_features)) or "none"


def send_email(snapshot):
    host = os.environ.get("SMTP_HOST", "").strip() or os.environ.get("SMTP_SERVER", "").strip()
    if not host:
        raise DeliveryError("Missing required setting: SMTP_HOST (or SMTP_SERVER).")
    recipients = _parse_recipients(
        _required_env("EMAIL_RECIPIENTS"),
        "EMAIL_RECIPIENTS",
    )
    sender = (os.environ.get("EMAIL_FROM", "").strip()
              or os.environ.get("SMTP_USERNAME", "").strip())
    if not sender:
        raise DeliveryError("Set EMAIL_FROM (or SMTP_USERNAME) in .env.")
    port = int(os.environ.get("SMTP_PORT", "587"))
    username = os.environ.get("SMTP_USERNAME", "")
    password = os.environ.get("SMTP_PASSWORD", "")
    use_starttls = os.environ.get("SMTP_STARTTLS", "true").strip().lower() in {
        "1", "true", "yes",
    }
    if bool(username) != bool(password):
        raise DeliveryError("Configure both SMTP_USERNAME and SMTP_PASSWORD, or neither.")

    message, envelope_recipients = build_email(snapshot, recipients, sender)
    try:
        if port == 465:
            with smtplib.SMTP_SSL(
                host,
                port,
                timeout=30,
                context=ssl.create_default_context(),
            ) as smtp:
                if username:
                    smtp.login(username, password)
                smtp.sendmail(sender, envelope_recipients, message.as_string())
        else:
            with smtplib.SMTP(host, port, timeout=30) as smtp:
                smtp.ehlo()
                if use_starttls:
                    if not smtp.has_extn("starttls"):
                        raise DeliveryError(
                            f"{host}:{port} does not offer STARTTLS (server offers: "
                            f"{_smtp_features(smtp)}). Use port 587 on a submission server, "
                            "port 465 for SSL, or set SMTP_STARTTLS=false only for an internal relay."
                        )
                    smtp.starttls(context=ssl.create_default_context())
                    smtp.ehlo()
                if username:
                    if not smtp.has_extn("auth"):
                        raise DeliveryError(
                            f"{host}:{port} does not accept username/password sign-in "
                            f"(server offers: {_smtp_features(smtp)}). This looks like a relay "
                            "or MX endpoint; use the authenticated submission server "
                            "(for Microsoft 365: smtp.office365.com, port 587)."
                        )
                    smtp.login(username, password)
                smtp.sendmail(sender, envelope_recipients, message.as_string())
    except DeliveryError:
        raise
    except smtplib.SMTPAuthenticationError as exc:
        reply = exc.smtp_error.decode("utf-8", "replace") if isinstance(exc.smtp_error, bytes) else str(exc.smtp_error)
        raise DeliveryError(
            f"{host}:{port} rejected the sign-in for SMTP_USERNAME (server said {exc.smtp_code}: {reply.strip()}). "
            "Check SMTP_USERNAME is the full mailbox address and SMTP_PASSWORD is current; for Microsoft 365, "
            "SMTP AUTH must be enabled for that mailbox, and accounts with MFA need an app password."
        ) from exc
    except smtplib.SMTPResponseException as exc:
        reply = exc.smtp_error.decode("utf-8", "replace") if isinstance(exc.smtp_error, bytes) else str(exc.smtp_error)
        raise DeliveryError(
            f"SMTP delivery failed ({type(exc).__name__}); server said {exc.smtp_code}: {reply.strip()}"
        ) from exc
    except (OSError, smtplib.SMTPException) as exc:
        raise DeliveryError(
            f"SMTP delivery failed ({type(exc).__name__}); check relay settings and access."
        ) from exc
    LOGGER.info("Email snapshot sent to %d recipient(s).", len(recipients))


def _whatsapp_settings():
    names = (
        "WHATSAPP_ACCESS_TOKEN",
        "WHATSAPP_PHONE_NUMBER_ID",
        "WHATSAPP_RECIPIENTS",
        "WHATSAPP_TEMPLATE_NAME",
    )
    values = {name: os.environ.get(name, "").strip() for name in names}
    configured = [bool(value) for value in values.values()]
    if not any(configured):
        LOGGER.warning("WhatsApp is not configured; sending the email only.")
        return None
    if not all(configured):
        missing = ", ".join(name for name, value in values.items() if not value)
        raise DeliveryError(f"WhatsApp configuration is incomplete: {missing}.")
    if os.environ.get("WHATSAPP_RECIPIENTS_OPTED_IN", "").strip().lower() != "true":
        raise DeliveryError(
            "Set WHATSAPP_RECIPIENTS_OPTED_IN=true only after all recipients have opted in."
        )

    api_version = os.environ.get(
        "WHATSAPP_API_VERSION",
        DEFAULT_WHATSAPP_API_VERSION,
    ).strip()
    if not re.fullmatch(r"v\d+\.\d+", api_version):
        raise DeliveryError("WHATSAPP_API_VERSION must look like v22.0.")

    recipients = _parse_recipients(values["WHATSAPP_RECIPIENTS"], "WHATSAPP_RECIPIENTS")
    normalized_recipients = []
    for recipient in recipients:
        if not re.fullmatch(r"\+?[1-9]\d{6,14}", recipient):
            raise DeliveryError(
                "WhatsApp recipients must be phone numbers in international format."
            )
        normalized_recipients.append(recipient.lstrip("+"))

    if not re.fullmatch(r"\d+", values["WHATSAPP_PHONE_NUMBER_ID"]):
        raise DeliveryError("WHATSAPP_PHONE_NUMBER_ID must contain only digits.")

    return {
        **values,
        "api_version": api_version,
        "recipients": normalized_recipients,
        "language": os.environ.get("WHATSAPP_TEMPLATE_LANGUAGE", "en_US").strip(),
    }


def _read_whatsapp_json(request):
    try:
        with urllib.request.urlopen(request, timeout=30) as response:
            return json.loads(response.read().decode("utf-8"))
    except urllib.error.HTTPError as exc:
        raise DeliveryError(
            f"WhatsApp Cloud API returned HTTP {exc.code}."
        ) from exc
    except (OSError, json.JSONDecodeError) as exc:
        raise DeliveryError(
            f"WhatsApp Cloud API request failed ({type(exc).__name__})."
        ) from exc


def _upload_whatsapp_image(snapshot, settings):
    boundary = uuid.uuid4().hex
    fields = [
        ("messaging_product", "whatsapp"),
        ("type", "image/png"),
    ]
    chunks = []
    for name, value in fields:
        chunks.extend((
            f"--{boundary}\r\n".encode(),
            f'Content-Disposition: form-data; name="{name}"\r\n\r\n'.encode(),
            value.encode(),
            b"\r\n",
        ))
    chunks.extend((
        f"--{boundary}\r\n".encode(),
        b'Content-Disposition: form-data; name="file"; filename="dashboard.png"\r\n',
        b"Content-Type: image/png\r\n\r\n",
        snapshot,
        b"\r\n",
        f"--{boundary}--\r\n".encode(),
    ))
    url = (
        f"{WHATSAPP_BASE_URL}/{settings['api_version']}/"
        f"{settings['WHATSAPP_PHONE_NUMBER_ID']}/media"
    )
    request = urllib.request.Request(
        url,
        data=b"".join(chunks),
        headers={
            "Authorization": f"Bearer {settings['WHATSAPP_ACCESS_TOKEN']}",
            "Content-Type": f"multipart/form-data; boundary={boundary}",
        },
        method="POST",
    )
    response = _read_whatsapp_json(request)
    media_id = response.get("id")
    if not isinstance(media_id, str) or not media_id:
        raise DeliveryError("WhatsApp Cloud API did not return an uploaded image ID.")
    return media_id


def send_whatsapp(snapshot):
    settings = _whatsapp_settings()
    if settings is None:
        return

    media_id = _upload_whatsapp_image(snapshot, settings)
    endpoint = (
        f"{WHATSAPP_BASE_URL}/{settings['api_version']}/"
        f"{settings['WHATSAPP_PHONE_NUMBER_ID']}/messages"
    )
    failures = 0
    for recipient in settings["recipients"]:
        payload = {
            "messaging_product": "whatsapp",
            "to": recipient,
            "type": "template",
            "template": {
                "name": settings["WHATSAPP_TEMPLATE_NAME"],
                "language": {"code": settings["language"]},
                "components": [{
                    "type": "header",
                    "parameters": [{
                        "type": "image",
                        "image": {"id": media_id},
                    }],
                }],
            },
        }
        request = urllib.request.Request(
            endpoint,
            data=json.dumps(payload).encode("utf-8"),
            headers={
                "Authorization": f"Bearer {settings['WHATSAPP_ACCESS_TOKEN']}",
                "Content-Type": "application/json",
            },
            method="POST",
        )
        try:
            _read_whatsapp_json(request)
        except DeliveryError:
            failures += 1
    if failures:
        raise DeliveryError(
            f"WhatsApp delivery failed for {failures} of "
            f"{len(settings['recipients'])} recipient(s)."
        )
    LOGGER.info("WhatsApp snapshot sent to %d recipient(s).", len(settings["recipients"]))


def install_task():
    """Send the snapshot from this computer every day at TASK_TIME, using .env."""
    import subprocess
    from lccs_tracker_job import allow_task_on_battery

    interpreter = Path(sys.executable)
    windowless = interpreter.with_name("pythonw.exe")
    if windowless.is_file():
        interpreter = windowless
    action = f'"{interpreter}" "{Path(__file__).resolve()}"'
    subprocess.run(
        ["schtasks.exe", "/Create", "/SC", "DAILY", "/ST", TASK_TIME, "/TN", TASK_NAME,
         "/TR", action, "/F", "/IT", "/RL", "LIMITED"],
        check=True, capture_output=True, text=True,
    )
    allow_task_on_battery(TASK_NAME)  # also runs a missed send as soon as the laptop wakes
    print(f"Scheduled '{TASK_NAME}' daily at {TASK_TIME}. Log: {LOG_PATH}")


def remove_task():
    import subprocess

    subprocess.run(["schtasks.exe", "/Delete", "/TN", TASK_NAME, "/F"],
                   check=True, capture_output=True, text=True)
    print(f"Scheduled task '{TASK_NAME}' removed.")


def _configure_logging():
    handlers = []
    if sys.stdout is not None:  # pythonw (scheduled task) has no console
        handlers.append(logging.StreamHandler(sys.stdout))
    try:
        LOG_DIRECTORY.mkdir(parents=True, exist_ok=True)
        handlers.append(logging.FileHandler(LOG_PATH, encoding="utf-8"))
    except OSError:
        pass
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s",
                        handlers=handlers or [logging.NullHandler()], force=True)


def main(argv=None):
    argv = sys.argv[1:] if argv is None else argv
    if argv and argv[0] in ("--install-task", "--remove-task"):
        (install_task if argv[0] == "--install-task" else remove_task)()
        return 0
    load_dotenv(dotenv_path=ENV_FILE, override=False)
    _configure_logging()
    try:
        snapshot = render_dashboard()
        send_email(snapshot)
        send_whatsapp(snapshot)
    except (DeliveryError, ValueError) as exc:
        LOGGER.error("%s", exc)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
