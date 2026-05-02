"""LinkedIn UGC publication and background scheduler.

This module reads `.docx` drafts from the `scheduled_posts/` directory and
publishes those whose filename-encoded timestamp falls within the current
one-hour window on LinkedIn through the UGC Posts API.

Definitions (for newcomers):
    - UGC (User Generated Content): the LinkedIn endpoint family
      (`/v2/ugcPosts`) used to publish text/media on behalf of an authenticated
      member or organisation.
    - Access token: a short-lived secret string (Bearer token) returned by the
      LinkedIn OAuth 2.0 authorization-code flow. It must carry the
      `w_member_social` scope to publish on the member's own feed.
    - URN (Uniform Resource Name): LinkedIn's stable identifier for an entity.
      A member URN looks like `urn:li:person:<ID>`. Only the trailing `<ID>`
      goes into the `URN` environment variable.
    - Rate limit: LinkedIn caps the number of API calls per app/per member per
      day. UGC publishing is currently 150 posts/day/member; the code below
      surfaces HTTP 429 responses verbatim so a human can react.
"""

from __future__ import annotations

import glob
import logging
import os
import re
from datetime import datetime, timedelta
from pathlib import Path

import docx
import requests
from apscheduler.schedulers.blocking import BlockingScheduler
from datetimerange import DateTimeRange
from dotenv import load_dotenv
from termcolor import colored

# `.env` lives at the repository root, not in `libs/`. Resolve it explicitly so
# the module behaves identically whether `python main.py` is invoked from the
# project root or from another working directory.
PROJECT_ROOT = Path(__file__).resolve().parent.parent
DOTENV_PATH = PROJECT_ROOT / ".env"
load_dotenv(DOTENV_PATH)

API_URL_BASE = "https://api.linkedin.com/v2/"
# LinkedIn's hard cap for the `shareCommentary.text` field on UGC posts.
LINKEDIN_TEXT_MAX_CHARS = 3000
# Filename pattern emitted by `generate_scheduled_post.py`:
#   ___DD_MM_YYYY__HH_MM.docx
SCHEDULED_FILENAME_RE = re.compile(r"___(\d{2})_(\d{2})_(\d{4})__(\d{2})_(\d{2})\.docx$")
# Network timeout (in seconds) for every outbound HTTP call to LinkedIn.
HTTP_TIMEOUT_SECONDS = 15
# Small retry budget for transient failures (network blips, 5xx responses).
HTTP_MAX_RETRIES = 3
HTTP_BACKOFF_SECONDS = 5

logger = logging.getLogger(__name__)


def _require_env(name: str) -> str:
    """Read a required environment variable or raise a friendly error.

    Returning early with a clear French message is more helpful for novices
    than letting `requests` fail later with a 401.
    """
    value = os.getenv(name)
    if not value:
        raise RuntimeError(
            f"La variable d'environnement {name} est absente ou vide. "
            f"Renseignez-la dans le fichier .env (voir .env.example)."
        )
    return value


def _build_headers() -> dict[str, str]:
    """Build LinkedIn API headers each call so token rotation is picked up."""
    return {
        "X-Restli-Protocol-Version": "2.0.0",
        "Content-Type": "application/json",
        "Authorization": f"Bearer {_require_env('ACCESS_TOKEN')}",
    }


def _author_urn() -> str:
    return f"urn:li:person:{_require_env('URN')}"


def send_to_linkedin_api(current_document_text: str) -> bool:
    """Publish a single text post via the UGC API.

    Returns True on HTTP 201 (created), False otherwise. The function never
    raises on a non-2xx response: the scheduler must keep running for the next
    document in the queue.
    """
    if not current_document_text or not current_document_text.strip():
        print(colored(" Le document est vide, publication ignorée.", "red"))
        return False

    if len(current_document_text) > LINKEDIN_TEXT_MAX_CHARS:
        print(
            colored(
                f" Le texte fait {len(current_document_text)} caractères, "
                f"la limite LinkedIn est de {LINKEDIN_TEXT_MAX_CHARS}. Publication ignorée.",
                "red",
            )
        )
        return False

    api_url = f"{API_URL_BASE}ugcPosts"
    post_data = {
        "author": _author_urn(),
        "lifecycleState": "PUBLISHED",
        "specificContent": {
            "com.linkedin.ugc.ShareContent": {
                "shareCommentary": {"text": current_document_text},
                "shareMediaCategory": "NONE",
            },
        },
        "visibility": {"com.linkedin.ugc.MemberNetworkVisibility": "CONNECTIONS"},
    }

    last_status: int | None = None
    last_body: str = ""
    for attempt in range(1, HTTP_MAX_RETRIES + 1):
        try:
            response = requests.post(
                api_url,
                headers=_build_headers(),
                json=post_data,
                timeout=HTTP_TIMEOUT_SECONDS,
            )
        except requests.RequestException as exc:
            print(colored(f" Erreur réseau (tentative {attempt}/{HTTP_MAX_RETRIES}) : {exc}", "red"))
            if attempt == HTTP_MAX_RETRIES:
                return False
            continue

        last_status = response.status_code
        # Truncate the body to avoid spilling potentially long tokenised
        # responses to the terminal.
        last_body = response.text[:500]

        if response.status_code == 201:
            post_id = response.headers.get("x-restli-id", "?")
            print(colored(f" Post publié sur LinkedIn (id={post_id}).", "green"))
            return True

        # 4xx (other than 429) are deterministic; do not retry.
        if 400 <= response.status_code < 500 and response.status_code != 429:
            break

        # 429 (rate limit) and 5xx warrant a back-off retry.
        if attempt < HTTP_MAX_RETRIES:
            print(
                colored(
                    f" HTTP {response.status_code} — nouvelle tentative dans "
                    f"{HTTP_BACKOFF_SECONDS}s ({attempt}/{HTTP_MAX_RETRIES}).",
                    "yellow",
                )
            )
            import time

            time.sleep(HTTP_BACKOFF_SECONDS)

    print(colored(f" Erreur LinkedIn (HTTP {last_status}): {last_body}", "red"))
    return False


def get_document(filename: str) -> str:
    """Extract the plain-text content of a `.docx` file.

    `.docx parsing` here means: opening the OpenXML archive via `python-docx`
    and concatenating each paragraph's text. Inline images, tables and
    hyperlinks are intentionally dropped because the LinkedIn UGC text field
    only accepts plain text.
    """
    doc = docx.Document(filename)
    full_text = [element.text for element in doc.paragraphs if element.text]
    return "\n".join(full_text).strip()


def _parse_scheduled_filename(filename: str) -> datetime | None:
    """Return the publication datetime encoded in the filename, or None."""
    match = SCHEDULED_FILENAME_RE.search(filename)
    if not match:
        return None
    day, month, year, hour, minute = (int(x) for x in match.groups())
    try:
        return datetime(year, month, day, hour, minute)
    except ValueError:
        return None


def check_documents_every_hour() -> None:
    """Walk `scheduled_posts/` and publish any draft due within plus or minus one hour.

    Files whose filename does not match the expected pattern are skipped with a
    warning so a stray document cannot break the scheduler.
    """
    documents_in_repertory = glob.glob("./scheduled_posts/*.docx")
    if not documents_in_repertory:
        logger.info("Aucun document trouvé dans scheduled_posts/.")
        return

    now = datetime.today()
    time_range = DateTimeRange(now - timedelta(hours=1), now + timedelta(hours=1))

    for filename in documents_in_repertory:
        scheduled_document_date = _parse_scheduled_filename(filename)
        if scheduled_document_date is None:
            print(colored(f" Nom de fichier ignoré (format inattendu) : {filename}", "yellow"))
            continue

        if scheduled_document_date in time_range:
            try:
                current_document_text = get_document(filename)
            except Exception as exc:  # noqa: BLE001 - we want a wide net here
                print(colored(f" Lecture impossible de {filename} : {exc}", "red"))
                continue
            send_to_linkedin_api(current_document_text)


def send_test() -> None:
    """Manual sanity check: scan the directory once and publish if a slot matches."""
    print(colored("\n Un document dans ./scheduled_posts,", "red"))
    print(colored(" A la date et l'heure d'aujourd'hui, doit être présent pour ce test.", "yellow"))
    check_documents_every_hour()


def init() -> None:
    """Start the blocking hourly scheduler.

    APScheduler's `BlockingScheduler` runs in the foreground; killing the
    terminal (`Ctrl+C`) stops the scheduler. For a true daemon, wrap this
    process with `systemd`, `nssm`, `pm2` or a Docker container.
    """
    print(colored(" Automatisation lancée ...", "yellow"))
    print(colored(" Ne fermez pas ce terminal.", "yellow"))

    scheduler = BlockingScheduler()
    scheduler.add_job(check_documents_every_hour, "interval", hours=1)
    try:
        scheduler.start()
    except (KeyboardInterrupt, SystemExit):
        print(colored("\n Arrêt du superviseur demandé. Bye.", "blue"))
