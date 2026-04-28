#!/usr/bin/env python3
"""OneNote to Notion migration tooling.

Currently implements Step 1 only: delegated Microsoft Graph OAuth and
connection verification by listing OneNote notebooks.
"""

from __future__ import annotations

import argparse
import json
import os
import re
import secrets
import sys
import time
import urllib.parse
import webbrowser
from dataclasses import dataclass
from http.server import BaseHTTPRequestHandler, HTTPServer
from pathlib import Path
from typing import Any

if sys.version_info < (3, 10):
    raise SystemExit(
        "Python 3.10 or newer is required. "
        f"You are running Python {sys.version_info.major}.{sys.version_info.minor}."
    )

sys.stdout.reconfigure(line_buffering=True)


import requests
from bs4 import BeautifulSoup
from dotenv import load_dotenv


ENV_PATH = Path(".env")
REDIRECT_URI = "http://localhost:8000/callback"
GRAPH_BASE_URL = "https://graph.microsoft.com/v1.0"
AUTH_TIMEOUT_SECONDS = 300
SCOPES = ("offline_access", "Notes.Read")
DEFAULT_NOTEBOOK_NAME = "INSEAD Recovery"
MEDIA_DIR = Path("media")
CACHE_DIR = Path("cache")
CACHE_MANIFEST_PATH = CACHE_DIR / "manifest.json"
DEBUG_PAGE_PATH = Path("debug_page.html")
NOTION_RATE_LIMIT_DELAY_SECONDS = 0.4
NOTION_BLOCK_CHUNK_SIZE = 100
GRAPH_RETRY_ATTEMPTS = 5
GRAPH_RETRY_BACKOFF_SECONDS = 2.0
GRAPH_PAGE_CONTENT_FETCH_DELAY_SECONDS = 3.0
GRAPH_IMAGE_FETCH_DELAY_SECONDS = 2.0
GRAPH_THROTTLE_ERROR_CODE = "20166"
GRAPH_THROTTLE_RETRY_DELAY_SECONDS = 30.0


def request_with_retries(
    method: str,
    url: str,
    *,
    headers: dict[str, str] | None = None,
    timeout: int = 30,
    retry_label: str,
) -> requests.Response:
    last_error: requests.RequestException | None = None

    for attempt in range(1, GRAPH_RETRY_ATTEMPTS + 1):
        try:
            return requests.request(method, url, headers=headers, timeout=timeout)
        except requests.RequestException as exc:
            last_error = exc
            if attempt == GRAPH_RETRY_ATTEMPTS:
                break

            sleep_for = GRAPH_RETRY_BACKOFF_SECONDS * attempt
            print(
                f"  {retry_label} timed out or failed "
                f"(attempt {attempt}/{GRAPH_RETRY_ATTEMPTS}); retrying in {sleep_for:.1f}s"
            )
            time.sleep(sleep_for)

    raise RuntimeError(f"{retry_label} failed after retries: {last_error}")


@dataclass
class GraphClient:
    access_token: str
    refresh_window_seconds: int = 60

    @property
    def headers(self) -> dict[str, str]:
        return {"Authorization": f"Bearer {self.access_token}"}

    def ensure_token_valid(self) -> None:
        load_dotenv(ENV_PATH, override=True)
        expires_at = int(os.getenv("MS_TOKEN_EXPIRES_AT", "0") or "0")
        if expires_at and expires_at <= int(time.time()) + self.refresh_window_seconds:
            print("  Microsoft Graph token is near expiry; refreshing...")
            self.access_token = refresh_access_token()

    def request(self, method: str, url: str, *, timeout: int, error_label: str) -> requests.Response:
        for attempt in range(1, GRAPH_RETRY_ATTEMPTS + 1):
            self.ensure_token_valid()
            response = request_with_retries(
                method,
                url,
                headers=self.headers,
                timeout=timeout,
                retry_label=error_label,
            )

            if response.status_code == 401 and is_invalid_authentication_token(response):
                print("  Microsoft Graph token was rejected; refreshing and retrying once...")
                self.access_token = refresh_access_token()
                continue

            if is_graph_throttle_20166(response) and attempt < GRAPH_RETRY_ATTEMPTS:
                print(
                    f"  Microsoft Graph throttled request with 20166 during {error_label} "
                    f"(attempt {attempt}/{GRAPH_RETRY_ATTEMPTS}); "
                    f"sleeping {GRAPH_THROTTLE_RETRY_DELAY_SECONDS:.0f}s"
                )
                time.sleep(GRAPH_THROTTLE_RETRY_DELAY_SECONDS)
                continue

            return response

        return response

    def get_json(self, url: str, error_label: str) -> dict[str, Any]:
        try:
            response = self.request(
                "GET",
                url,
                timeout=30,
                error_label=error_label,
            )
        except RuntimeError as exc:
            raise SystemExit(str(exc)) from exc

        if not response.ok:
            raise SystemExit(
                f"{error_label} failed:\n" + json.dumps(safe_json(response), indent=2)
            )
        return response.json()

    def get_all(self, url: str, error_label: str) -> list[dict[str, Any]]:
        items: list[dict[str, Any]] = []
        next_url: str | None = url

        while next_url:
            payload = self.get_json(next_url, error_label)
            items.extend(payload.get("value", []))
            next_url = payload.get("@odata.nextLink")

        return items

    def get_bytes(self, url: str, error_label: str) -> bytes:
        try:
            response = self.request(
                "GET",
                url,
                timeout=60,
                error_label=error_label,
            )
        except RuntimeError as exc:
            raise RuntimeError(str(exc)) from exc

        if response.ok:
            return response.content

        raise RuntimeError(
            f"{error_label} failed: " + json.dumps(safe_json(response), indent=2)
        )

    def get_text(self, url: str, error_label: str) -> str:
        try:
            response = self.request(
                "GET",
                url,
                timeout=60,
                error_label=error_label,
            )
        except RuntimeError as exc:
            raise SystemExit(str(exc)) from exc

        if not response.ok:
            raise SystemExit(
                f"{error_label} failed:\n" + json.dumps(safe_json(response), indent=2)
            )
        return response.text

    def get_text_or_raise(self, url: str, error_label: str) -> str:
        try:
            response = self.request(
                "GET",
                url,
                timeout=60,
                error_label=error_label,
            )
        except RuntimeError as exc:
            raise RuntimeError(str(exc)) from exc

        if not response.ok:
            raise RuntimeError(
                f"{error_label} failed: " + json.dumps(safe_json(response), indent=2)
            )
        return response.text


@dataclass(frozen=True)
class SectionContext:
    id: str
    name: str
    ancestors: tuple[str, ...]


@dataclass(frozen=True)
class PageObject:
    title: str
    period: str
    subject: str
    type: str
    images: list[str]
    text: str
    page_id: str = ""

    def to_dict(self) -> dict[str, Any]:
        return {
            "title": self.title,
            "period": self.period,
            "subject": self.subject,
            "type": self.type,
            "images": self.images,
            "text": self.text,
            "page_id": self.page_id,
        }


@dataclass(frozen=True)
class NotionSettings:
    token: str
    database_id: str
    cloudinary_cloud_name: str
    cloudinary_upload_preset: str


@dataclass
class WriteSummary:
    total_attempted: int = 0
    succeeded: int = 0
    failed: int = 0
    skipped_existing: int = 0
    image_uploads_attempted: int = 0
    image_uploads_succeeded: int = 0
    image_uploads_failed: int = 0
    failed_page_ids: list[str] | None = None

    def __post_init__(self) -> None:
        if self.failed_page_ids is None:
            self.failed_page_ids = []


@dataclass(frozen=True)
class MicrosoftSettings:
    client_id: str
    client_secret: str
    tenant_id: str


class OAuthCallbackHandler(BaseHTTPRequestHandler):
    """Receives a single Microsoft OAuth callback."""

    server: "OAuthCallbackServer"

    def do_GET(self) -> None:  # noqa: N802 - stdlib method name
        parsed_url = urllib.parse.urlparse(self.path)

        if parsed_url.path != "/callback":
            self.send_response(404)
            self.end_headers()
            self.wfile.write(b"Not found")
            return

        query = urllib.parse.parse_qs(parsed_url.query)
        self.server.auth_code = query.get("code", [None])[0]
        self.server.auth_state = query.get("state", [None])[0]
        self.server.auth_error = query.get("error", [None])[0]
        self.server.auth_error_description = query.get("error_description", [None])[0]

        if self.server.auth_error:
            body = (
                "Microsoft authorization failed. You can close this tab and "
                "return to the terminal."
            )
            self.send_response(400)
        else:
            body = (
                "Microsoft authorization succeeded. You can close this tab and "
                "return to the terminal."
            )
            self.send_response(200)

        self.send_header("Content-Type", "text/plain; charset=utf-8")
        self.end_headers()
        self.wfile.write(body.encode("utf-8"))

    def log_message(self, format: str, *args: Any) -> None:
        return


class OAuthCallbackServer(HTTPServer):
    auth_code: str | None = None
    auth_state: str | None = None
    auth_error: str | None = None
    auth_error_description: str | None = None


def load_ms_settings() -> MicrosoftSettings:
    load_dotenv(ENV_PATH)
    missing = [
        name
        for name in ("MS_CLIENT_ID", "MS_CLIENT_SECRET")
        if not os.getenv(name)
    ]
    if missing:
        raise SystemExit(
            "Missing required environment variables in .env: "
            + ", ".join(missing)
            + "\nCopy .env.example to .env and fill the Microsoft app values."
        )

    return MicrosoftSettings(
        client_id=os.environ["MS_CLIENT_ID"],
        client_secret=os.environ["MS_CLIENT_SECRET"],
        tenant_id=os.getenv("MS_TENANT_ID", "common"),
    )


def load_notion_settings() -> NotionSettings:
    load_dotenv(ENV_PATH, override=True)
    required = (
        "NOTION_TOKEN",
        "NOTION_DATABASE_ID",
        "CLOUDINARY_CLOUD_NAME",
        "CLOUDINARY_UPLOAD_PRESET",
    )
    missing = [name for name in required if not os.getenv(name)]
    if missing:
        raise SystemExit(
            "Missing required environment variables in .env for Step 3: "
            + ", ".join(missing)
        )

    return NotionSettings(
        token=os.environ["NOTION_TOKEN"],
        database_id=os.environ["NOTION_DATABASE_ID"],
        cloudinary_cloud_name=os.environ["CLOUDINARY_CLOUD_NAME"],
        cloudinary_upload_preset=os.environ["CLOUDINARY_UPLOAD_PRESET"],
    )


def build_authorization_url(settings: MicrosoftSettings, state: str) -> str:
    authorize_endpoint = (
        f"https://login.microsoftonline.com/{settings.tenant_id}/oauth2/v2.0/authorize"
    )
    params = {
        "client_id": settings.client_id,
        "response_type": "code",
        "redirect_uri": REDIRECT_URI,
        "response_mode": "query",
        "scope": " ".join(SCOPES),
        "state": state,
        "prompt": "select_account",
    }
    return f"{authorize_endpoint}?{urllib.parse.urlencode(params)}"


def wait_for_oauth_callback(expected_state: str) -> str:
    server = OAuthCallbackServer(("localhost", 8000), OAuthCallbackHandler)
    server.timeout = 1
    deadline = time.monotonic() + AUTH_TIMEOUT_SECONDS

    print(f"Waiting for Microsoft OAuth callback on {REDIRECT_URI} ...")
    try:
        while time.monotonic() < deadline:
            server.handle_request()
            if server.auth_error:
                description = urllib.parse.unquote(
                    server.auth_error_description or server.auth_error
                )
                raise SystemExit(f"Microsoft authorization failed: {description}")

            if server.auth_code:
                if server.auth_state != expected_state:
                    raise SystemExit("Microsoft authorization failed: state mismatch.")
                return server.auth_code
    finally:
        server.server_close()

    raise SystemExit(
        f"Timed out after {AUTH_TIMEOUT_SECONDS} seconds waiting for OAuth callback."
    )


def exchange_code_for_tokens(settings: MicrosoftSettings, code: str) -> dict[str, Any]:
    token_endpoint = (
        f"https://login.microsoftonline.com/{settings.tenant_id}/oauth2/v2.0/token"
    )
    response = requests.post(
        token_endpoint,
        data={
            "client_id": settings.client_id,
            "client_secret": settings.client_secret,
            "code": code,
            "redirect_uri": REDIRECT_URI,
            "grant_type": "authorization_code",
            "scope": " ".join(SCOPES),
        },
        timeout=30,
    )
    if not response.ok:
        raise SystemExit(
            "Token exchange failed:\n"
            + json.dumps(safe_json(response), indent=2)
        )
    return response.json()


def safe_json(response: requests.Response) -> dict[str, Any] | str:
    try:
        return response.json()
    except ValueError:
        return response.text


def is_invalid_authentication_token(response: requests.Response) -> bool:
    payload = safe_json(response)
    if isinstance(payload, str):
        return "InvalidAuthenticationToken" in payload

    error = payload.get("error", {})
    return error.get("code") == "InvalidAuthenticationToken"


def is_graph_throttle_20166(response: requests.Response) -> bool:
    payload = safe_json(response)
    if isinstance(payload, str):
        return GRAPH_THROTTLE_ERROR_CODE in payload and "too many requests" in payload.lower()

    error = payload.get("error", {})
    code = str(error.get("code", ""))
    message = str(error.get("message", ""))
    return code == GRAPH_THROTTLE_ERROR_CODE or (
        GRAPH_THROTTLE_ERROR_CODE in message and "too many requests" in message.lower()
    )


def update_env_file(values: dict[str, str]) -> None:
    existing_lines = ENV_PATH.read_text(encoding="utf-8").splitlines() if ENV_PATH.exists() else []
    handled: set[str] = set()
    output_lines: list[str] = []

    for line in existing_lines:
        stripped = line.strip()
        if not stripped or stripped.startswith("#") or "=" not in line:
            output_lines.append(line)
            continue

        key = line.split("=", 1)[0].strip()
        if key in values:
            output_lines.append(f"{key}={values[key]}")
            handled.add(key)
        else:
            output_lines.append(line)

    for key, value in values.items():
        if key not in handled:
            output_lines.append(f"{key}={value}")

    ENV_PATH.write_text("\n".join(output_lines) + "\n", encoding="utf-8")
    for key, value in values.items():
        os.environ[key] = value


def save_ms_tokens(token_payload: dict[str, Any]) -> None:
    access_token = token_payload.get("access_token")
    refresh_token = token_payload.get("refresh_token")
    expires_in = int(token_payload.get("expires_in", 0))

    if not access_token:
        raise SystemExit("Token response did not include an access token.")

    values = {
        "MS_ACCESS_TOKEN": access_token,
        "MS_TOKEN_EXPIRES_AT": str(int(time.time()) + expires_in),
    }
    if refresh_token:
        values["MS_REFRESH_TOKEN"] = refresh_token

    update_env_file(values)


def load_access_token() -> str:
    load_dotenv(ENV_PATH, override=True)
    access_token = os.getenv("MS_ACCESS_TOKEN")
    if not access_token:
        raise SystemExit(
            "Missing MS_ACCESS_TOKEN in .env. Run `python3.10 onenote2notion.py auth` first."
        )

    expires_at = int(os.getenv("MS_TOKEN_EXPIRES_AT", "0") or "0")
    if expires_at and expires_at < int(time.time()) + 120:
        access_token = refresh_access_token()

    return access_token


def refresh_access_token() -> str:
    settings = load_ms_settings()
    refresh_token = os.getenv("MS_REFRESH_TOKEN")
    if not refresh_token:
        raise SystemExit(
            "MS_ACCESS_TOKEN is expired and MS_REFRESH_TOKEN is missing. "
            "Run `python3.10 onenote2notion.py auth` again."
        )

    token_endpoint = (
        f"https://login.microsoftonline.com/{settings.tenant_id}/oauth2/v2.0/token"
    )
    response = requests.post(
        token_endpoint,
        data={
            "client_id": settings.client_id,
            "client_secret": settings.client_secret,
            "refresh_token": refresh_token,
            "grant_type": "refresh_token",
            "scope": " ".join(SCOPES),
        },
        timeout=30,
    )
    if not response.ok:
        raise SystemExit(
            "Refresh token exchange failed. Run auth again.\n"
            + json.dumps(safe_json(response), indent=2)
        )

    token_payload = response.json()
    save_ms_tokens(token_payload)
    return token_payload["access_token"]


def list_notebooks(access_token: str) -> list[dict[str, Any]]:
    return GraphClient(access_token).get_all(
        f"{GRAPH_BASE_URL}/me/onenote/notebooks",
        "Graph notebook listing",
    )


def run_auth() -> None:
    settings = load_ms_settings()
    state = secrets.token_urlsafe(32)
    authorization_url = build_authorization_url(settings, state)

    print("Opening Microsoft sign-in in your browser.")
    print("If it does not open automatically, paste this URL into your browser:")
    print(authorization_url)
    webbrowser.open(authorization_url)

    code = wait_for_oauth_callback(state)
    token_payload = exchange_code_for_tokens(settings, code)
    save_ms_tokens(token_payload)

    notebooks = list_notebooks(token_payload["access_token"])

    print("\nMicrosoft Graph auth succeeded.")
    print("Tokens saved to .env.")
    if notebooks:
        print("\nOneNote notebooks:")
        for index, notebook in enumerate(notebooks, start=1):
            print(f"{index}. {notebook.get('displayName', '(untitled notebook)')}")
    else:
        print("\nConnected successfully, but no OneNote notebooks were returned.")


def graph_path_id(item_id: str) -> str:
    return urllib.parse.quote(item_id, safe="")


def find_notebook(client: GraphClient, notebook_name: str) -> dict[str, Any]:
    notebooks = client.get_all(
        f"{GRAPH_BASE_URL}/me/onenote/notebooks",
        "Graph notebook listing",
    )
    for notebook in notebooks:
        if notebook.get("displayName") == notebook_name:
            return notebook

    available = ", ".join(
        notebook.get("displayName", "(untitled notebook)") for notebook in notebooks
    )
    raise SystemExit(
        f'Notebook "{notebook_name}" was not found. Available notebooks: {available}'
    )


def list_notebook_sections(client: GraphClient, notebook_id: str) -> list[SectionContext]:
    sections: list[SectionContext] = []
    notebook_id_path = graph_path_id(notebook_id)

    root_sections = client.get_all(
        f"{GRAPH_BASE_URL}/me/onenote/notebooks/{notebook_id_path}/sections"
        "?$select=id,displayName",
        "Graph root section listing",
    )
    for section in root_sections:
        sections.append(
            SectionContext(
                id=section["id"],
                name=section.get("displayName", "(untitled section)"),
                ancestors=(),
            )
        )

    root_groups = client.get_all(
        f"{GRAPH_BASE_URL}/me/onenote/notebooks/{notebook_id_path}/sectionGroups"
        "?$select=id,displayName",
        "Graph root section group listing",
    )
    for group in root_groups:
        sections.extend(list_group_sections(client, group, ()))

    return sections


def list_group_sections(
    client: GraphClient,
    group: dict[str, Any],
    ancestors: tuple[str, ...],
) -> list[SectionContext]:
    sections: list[SectionContext] = []
    group_id_path = graph_path_id(group["id"])
    group_name = group.get("displayName", "(untitled group)")
    next_ancestors = ancestors + (group_name,)

    group_sections = client.get_all(
        f"{GRAPH_BASE_URL}/me/onenote/sectionGroups/{group_id_path}/sections"
        "?$select=id,displayName",
        f'Graph section listing for group "{group_name}"',
    )
    for section in group_sections:
        sections.append(
            SectionContext(
                id=section["id"],
                name=section.get("displayName", "(untitled section)"),
                ancestors=next_ancestors,
            )
        )

    child_groups = client.get_all(
        f"{GRAPH_BASE_URL}/me/onenote/sectionGroups/{group_id_path}/sectionGroups"
        "?$select=id,displayName",
        f'Graph child section group listing for group "{group_name}"',
    )
    for child_group in child_groups:
        sections.extend(list_group_sections(client, child_group, next_ancestors))

    return sections


def list_section_pages(client: GraphClient, section_id: str) -> list[dict[str, Any]]:
    section_id_path = graph_path_id(section_id)
    return client.get_all(
        f"{GRAPH_BASE_URL}/me/onenote/sections/{section_id_path}/pages"
        "?$select=id,title,contentUrl&$top=100",
        "Graph page listing",
    )


def extract_period(names: tuple[str, ...]) -> str:
    for name in names:
        match = re.search(r"\bPeriod\s*(\d+)\b", name, flags=re.IGNORECASE)
        if match:
            return match.group(1)
    return ""


def is_period_name(name: str) -> bool:
    return bool(re.search(r"\bPeriod\s*\d+\b", name, flags=re.IGNORECASE))


def extract_subject(section: SectionContext) -> str:
    if not is_period_name(section.name):
        return section.name

    for ancestor in reversed(section.ancestors):
        if not is_period_name(ancestor):
            return ancestor

    return ""


def infer_page_type(title: str) -> str:
    title_upper = title.upper()
    if "CASE" in title_upper:
        return "Case"
    if "EXAM" in title_upper:
        return "Exam"
    if "MY NOTES" in title_upper:
        return "My Notes"
    return "Handout"


def extract_title(page: dict[str, Any], soup: BeautifulSoup) -> str:
    if page.get("title"):
        return page["title"]

    title_node = soup.find("title") or soup.find("h1")
    if title_node:
        title = title_node.get_text(" ", strip=True)
        if title:
            return title

    return "(untitled page)"


def get_image_url(img_tag: Any) -> str | None:
    for attr in ("data-fullres-src", "data-render-src", "data", "src"):
        url = img_tag.get(attr)
        if url and not url.startswith("data:"):
            return url
    return None


def get_image_url_source(img_tag: Any) -> tuple[str, str] | None:
    for attr in ("data-fullres-src", "data-render-src", "data", "src"):
        url = img_tag.get(attr)
        if url and not url.startswith("data:"):
            return attr, url
    return None


def find_image_resource_tags(soup: BeautifulSoup) -> list[Any]:
    candidates: list[Any] = []
    seen: set[int] = set()

    for tag in soup.find_all("img"):
        candidates.append(tag)
        seen.add(id(tag))

    for tag in soup.find_all("object"):
        if id(tag) not in seen and tag.get("data"):
            candidates.append(tag)
            seen.add(id(tag))

    for attr in ("data-render-src", "data-fullres-src"):
        for tag in soup.find_all(attrs={attr: True}):
            if id(tag) not in seen:
                candidates.append(tag)
                seen.add(id(tag))

    return candidates


def extract_plain_text(soup: BeautifulSoup) -> str:
    for tag in soup(["script", "style", "noscript"]):
        tag.decompose()

    lines: list[str] = []
    seen: set[str] = set()
    for tag in soup.find_all(["p", "span", "div"]):
        text = tag.get_text(" ", strip=True)
        text = re.sub(r"\s+", " ", text).strip()
        if not text or text in seen:
            continue
        lines.append(text)
        seen.add(text)

    if lines:
        return "\n".join(lines)

    return soup.get_text("\n", strip=True)


def normalize_graph_url(url: str) -> str:
    if url.startswith("http://") or url.startswith("https://"):
        return url
    if url.startswith("/"):
        return "https://graph.microsoft.com" + url
    return f"{GRAPH_BASE_URL}/{url.lstrip('/')}"


def safe_media_stem(page_id: str) -> str:
    return re.sub(r"[^A-Za-z0-9._-]+", "_", page_id).strip("_") or "page"


def safe_path_part(value: str) -> str:
    cleaned = re.sub(r"[^A-Za-z0-9._ -]+", "_", value).strip(" ._")
    return cleaned or "untitled"


def cache_page_dir(section: SectionContext, page_id: str) -> Path:
    return CACHE_DIR / safe_path_part(section.name) / safe_media_stem(page_id)


def sorted_image_paths(images_dir: Path) -> list[str]:
    if not images_dir.exists():
        return []

    def sort_key(path: Path) -> tuple[int, str]:
        try:
            return int(path.stem), path.name
        except ValueError:
            return 10**9, path.name

    return [str(path) for path in sorted(images_dir.iterdir(), key=sort_key) if path.is_file()]


def page_object_from_html(
    html: str,
    page: dict[str, Any],
    section: SectionContext,
    image_paths: list[str],
) -> PageObject:
    soup = BeautifulSoup(html, "html.parser")
    title = extract_title(page, soup)
    return PageObject(
        title=title,
        period=extract_period(section.ancestors + (section.name,)),
        subject=extract_subject(section),
        type=infer_page_type(title),
        images=image_paths,
        text=extract_plain_text(soup),
        page_id=page["id"],
    )


def manifest_entry_from_page_object(
    page_object: PageObject,
    page: dict[str, Any],
    section: SectionContext,
    content_path: Path,
) -> dict[str, Any]:
    return {
        "page_id": page["id"],
        "title": page_object.title,
        "period": page_object.period,
        "subject": page_object.subject,
        "type": page_object.type,
        "section": section.name,
        "section_ancestors": list(section.ancestors),
        "content_html": str(content_path),
        "images": page_object.images,
        "text": page_object.text,
    }


def load_cache_manifest() -> dict[str, Any]:
    if not CACHE_MANIFEST_PATH.exists():
        return {"notebook": DEFAULT_NOTEBOOK_NAME, "pages": []}

    return json.loads(CACHE_MANIFEST_PATH.read_text(encoding="utf-8"))


def save_cache_manifest(manifest: dict[str, Any]) -> None:
    CACHE_DIR.mkdir(exist_ok=True)
    manifest["updated_at"] = time.strftime("%Y-%m-%dT%H:%M:%SZ", time.gmtime())
    temp_path = CACHE_MANIFEST_PATH.with_suffix(".tmp")
    temp_path.write_text(json.dumps(manifest, indent=2), encoding="utf-8")
    temp_path.replace(CACHE_MANIFEST_PATH)


def upsert_manifest_entry(manifest: dict[str, Any], entry: dict[str, Any]) -> None:
    pages = manifest.setdefault("pages", [])
    for index, existing_entry in enumerate(pages):
        if existing_entry.get("page_id") == entry["page_id"]:
            pages[index] = entry
            return
    pages.append(entry)


def update_manifest_upload_status(
    manifest: dict[str, Any],
    page_id: str,
    status: str,
    error: str | None = None,
) -> None:
    upload_status = manifest.setdefault("upload_status", {})
    upload_status[page_id] = {
        "status": status,
        "updated_at": time.strftime("%Y-%m-%dT%H:%M:%SZ", time.gmtime()),
    }
    if error:
        upload_status[page_id]["error"] = error


def page_object_from_manifest_entry(entry: dict[str, Any]) -> PageObject:
    text = entry.get("text")
    if text is None and entry.get("content_html"):
        html_path = Path(entry["content_html"])
        if html_path.exists():
            text = extract_plain_text(BeautifulSoup(html_path.read_text(encoding="utf-8"), "html.parser"))
        else:
            text = ""

    return PageObject(
        title=entry.get("title", "(untitled page)"),
        period=entry.get("period", ""),
        subject=entry.get("subject", ""),
        type=entry.get("type", "Handout"),
        images=entry.get("images", []),
        text=text or "",
        page_id=entry.get("page_id", ""),
    )


def parse_page_content(
    client: GraphClient,
    page: dict[str, Any],
    section: SectionContext,
    dry_run: bool,
) -> PageObject:
    page_id = page["id"]
    content_url = page.get("contentUrl") or (
        f"{GRAPH_BASE_URL}/me/onenote/pages/{graph_path_id(page_id)}/content"
    )
    time.sleep(GRAPH_PAGE_CONTENT_FETCH_DELAY_SECONDS)
    html = client.get_text(content_url, f'Graph content fetch for page "{page.get("title", page_id)}"')
    soup = BeautifulSoup(html, "html.parser")

    title = extract_title(page, soup)
    text = extract_plain_text(soup)
    period = extract_period(section.ancestors + (section.name,))
    subject = extract_subject(section)
    page_type = infer_page_type(title)
    image_tags = find_image_resource_tags(soup)
    image_paths: list[str] = []

    if not dry_run:
        MEDIA_DIR.mkdir(exist_ok=True)

    image_fetch_count = 0
    for index, img_tag in enumerate(image_tags, start=1):
        image_url = get_image_url(img_tag)
        if not image_url:
            print(f'  Skipping image {index}: no fetchable src found')
            continue

        filename = f"{safe_media_stem(page_id)}_{index}.png"
        image_path = MEDIA_DIR / filename

        if dry_run:
            image_paths.append(str(image_path))
            continue

        try:
            if image_fetch_count:
                time.sleep(GRAPH_IMAGE_FETCH_DELAY_SECONDS)
            image_fetch_count += 1
            image_bytes = client.get_bytes(
                normalize_graph_url(image_url),
                f'Graph image fetch for page "{title}" image {index}',
            )
        except RuntimeError as exc:
            print(f"  {exc}")
            continue

        image_path.write_bytes(image_bytes)
        image_paths.append(str(image_path))

    return PageObject(
        title=title,
        period=period,
        subject=subject,
        type=page_type,
        images=image_paths,
        text=text,
        page_id=page_id,
    )


def read_onenote_content(
    notebook_name: str,
    limit: int | None,
    dry_run: bool,
    skip: int = 0,
) -> list[PageObject]:
    client = GraphClient(load_access_token())
    notebook = find_notebook(client, notebook_name)
    print(f'Reading notebook: {notebook.get("displayName", notebook_name)}')

    sections = list_notebook_sections(client, notebook["id"])
    if not sections:
        print("No sections found.")
        return []

    print(f"Found {len(sections)} sections.")
    page_objects: list[PageObject] = []
    pages_seen = 0

    for section in sections:
        if limit is not None and len(page_objects) >= limit:
            break

        pages = list_section_pages(client, section.id)
        period = extract_period(section.ancestors + (section.name,)) or "(unknown)"
        subject = extract_subject(section) or "(unknown)"
        print(
            f'\nSection: {section.name} | Period: {period} | Subject: {subject} | Pages: {len(pages)}'
        )

        for page in pages:
            pages_seen += 1
            if pages_seen <= skip:
                continue

            if limit is not None and len(page_objects) >= limit:
                break

            page_object = parse_page_content(client, page, section, dry_run=dry_run)
            page_objects.append(page_object)
            print(
                f'  Page: {page_object.title} | Images: {len(page_object.images)} | '
                f'Type: {page_object.type}'
            )

    print(
        f"\nStep 2 complete. Structured page objects built: {len(page_objects)}"
        + (" (dry run; images were not saved)." if dry_run else ".")
    )
    if skip:
        print(f"Skipped first {skip} pages before processing.")
    return page_objects


def run_read(args: argparse.Namespace) -> None:
    read_onenote_content(
        notebook_name=args.notebook,
        limit=args.limit,
        dry_run=args.dry_run,
    )


def download_page_to_cache(
    client: GraphClient,
    page: dict[str, Any],
    section: SectionContext,
) -> dict[str, Any] | None:
    page_id = page["id"]
    page_dir = cache_page_dir(section, page_id)
    content_path = page_dir / "content.html"
    images_dir = page_dir / "images"

    page_dir.mkdir(parents=True, exist_ok=True)
    images_dir.mkdir(exist_ok=True)

    content_was_cached = content_path.exists()
    if content_was_cached:
        html = content_path.read_text(encoding="utf-8")
    else:
        content_url = page.get("contentUrl") or (
            f"{GRAPH_BASE_URL}/me/onenote/pages/{graph_path_id(page_id)}/content"
        )
        try:
            time.sleep(GRAPH_PAGE_CONTENT_FETCH_DELAY_SECONDS)
            html = client.get_text_or_raise(
                content_url,
                f'Graph content fetch for page "{page.get("title", page_id)}"',
            )
        except RuntimeError as exc:
            print(f"  Failed page content download: {exc}")
            return None

        content_path.write_text(html, encoding="utf-8")

    soup = BeautifulSoup(html, "html.parser")
    title = extract_title(page, soup)
    image_tags = find_image_resource_tags(soup)
    image_paths: list[str] = []
    image_fetch_count = 0

    for index, img_tag in enumerate(image_tags, start=1):
        image_url = get_image_url(img_tag)
        if not image_url:
            print(f'  Skipping image {index}: no fetchable src found')
            continue

        image_path = images_dir / f"{index}.png"
        if image_path.exists():
            image_paths.append(str(image_path))
            continue

        try:
            if image_fetch_count:
                time.sleep(GRAPH_IMAGE_FETCH_DELAY_SECONDS)
            image_fetch_count += 1
            image_bytes = client.get_bytes(
                normalize_graph_url(image_url),
                f'Graph image fetch for page "{title}" image {index}',
            )
        except RuntimeError as exc:
            print(f"  Failed image {index}: {exc}")
            continue

        image_path.write_bytes(image_bytes)
        image_paths.append(str(image_path))

    page_object = page_object_from_html(html, page, section, image_paths)
    status = "Cached" if content_was_cached and image_fetch_count == 0 else "Downloaded"
    print(f'  {status}: "{page_object.title}" | Images: {len(image_paths)}')
    return manifest_entry_from_page_object(page_object, page, section, content_path)


def run_download(args: argparse.Namespace) -> None:
    client = GraphClient(load_access_token())
    manifest = load_cache_manifest()
    manifest["notebook"] = args.notebook
    notebook = find_notebook(client, args.notebook)
    print(f'Downloading notebook to cache: {notebook.get("displayName", args.notebook)}')

    sections = list_notebook_sections(client, notebook["id"])
    print(f"Found {len(sections)} sections.")
    processed = 0
    pages_seen = 0
    failed = 0

    for section in sections:
        if args.limit is not None and processed >= args.limit:
            break

        pages = list_section_pages(client, section.id)
        print(f"\nSection: {section.name} | Pages: {len(pages)}")

        for page in pages:
            pages_seen += 1
            if pages_seen <= args.skip:
                continue
            if args.limit is not None and processed >= args.limit:
                break

            entry = download_page_to_cache(client, page, section)
            if entry:
                upsert_manifest_entry(manifest, entry)
                save_cache_manifest(manifest)
                processed += 1
            else:
                failed += 1

    save_cache_manifest(manifest)
    print("\nDownload summary:")
    print(f"Pages processed into cache: {processed}")
    print(f"Pages failed: {failed}")
    print(f"Manifest: {CACHE_MANIFEST_PATH.resolve()}")


def find_page_by_title(
    client: GraphClient,
    notebook_name: str,
    page_title: str,
) -> tuple[dict[str, Any], SectionContext]:
    notebook = find_notebook(client, notebook_name)
    sections = list_notebook_sections(client, notebook["id"])
    target_title = page_title.casefold()

    for section in sections:
        pages = list_section_pages(client, section.id)
        for page in pages:
            if page.get("title", "").casefold() == target_title:
                return page, section

    raise SystemExit(
        f'Page "{page_title}" was not found in notebook "{notebook_name}".'
    )


def run_debug_page(args: argparse.Namespace) -> None:
    client = GraphClient(load_access_token())
    page, section = find_page_by_title(
        client=client,
        notebook_name=args.notebook,
        page_title=args.title,
    )
    content_url = page.get("contentUrl") or (
        f"{GRAPH_BASE_URL}/me/onenote/pages/{graph_path_id(page['id'])}/content"
    )
    html = client.get_text(
        content_url,
        f'Graph content fetch for debug page "{page.get("title", args.title)}"',
    )
    DEBUG_PAGE_PATH.write_text(html, encoding="utf-8")
    soup = BeautifulSoup(html, "html.parser")
    tag_names = sorted({tag.name for tag in soup.find_all(True)})
    attributes_by_tag: dict[str, set[str]] = {}
    for tag in soup.find_all(True):
        attributes_by_tag.setdefault(tag.name, set()).update(tag.attrs.keys())
    image_resource_tags = find_image_resource_tags(soup)
    image_sources = [
        image_source
        for tag in image_resource_tags
        if (image_source := get_image_url_source(tag)) is not None
    ]

    print(f'Wrote raw Graph HTML for page "{page.get("title", args.title)}".')
    print(f"Section: {section.name}")
    print(f"Output: {DEBUG_PAGE_PATH.resolve()}")
    print(f"Unique tag names ({len(tag_names)}): {', '.join(tag_names) or '(none)'}")
    print("Attributes by tag:")
    for tag_name in tag_names:
        attributes = sorted(attributes_by_tag.get(tag_name, set()))
        print(f"  {tag_name}: {', '.join(attributes) if attributes else '(none)'}")
    print(f"Image/resource tags detected: {len(image_resource_tags)}")
    print(f"Fetchable image/resource URLs detected: {len(image_sources)}")
    source_counts: dict[str, int] = {}
    for attr, _url in image_sources:
        source_counts[attr] = source_counts.get(attr, 0) + 1
    if source_counts:
        print("Image URL attributes used:")
        for attr, count in sorted(source_counts.items()):
            print(f"  {attr}: {count}")


def page_properties(page: PageObject) -> dict[str, Any]:
    notion_subject = page.subject.replace(",", " -")
    properties: dict[str, Any] = {
        "Title": {
            "title": [
                {
                    "type": "text",
                    "text": {"content": page.title[:2000]},
                }
            ]
        },
        "Type": {"select": {"name": page.type}},
    }

    if page.period:
        properties["Period"] = {"select": {"name": page.period}}
    if notion_subject:
        properties["Subject"] = {"select": {"name": notion_subject[:100]}}

    return properties


def image_block(image_url: str) -> dict[str, Any]:
    return {
        "object": "block",
        "type": "image",
        "image": {
            "type": "external",
            "external": {"url": image_url},
        },
    }


def split_text_for_notion(text: str, chunk_size: int = 1900) -> list[str]:
    paragraphs: list[str] = []
    for raw_line in text.splitlines():
        line = raw_line.strip()
        if not line:
            continue

        while len(line) > chunk_size:
            split_at = line.rfind(" ", 0, chunk_size)
            if split_at < chunk_size // 2:
                split_at = chunk_size
            paragraphs.append(line[:split_at].strip())
            line = line[split_at:].strip()

        if line:
            paragraphs.append(line)

    return paragraphs


def paragraph_block(text: str) -> dict[str, Any]:
    return {
        "object": "block",
        "type": "paragraph",
        "paragraph": {
            "rich_text": [
                {
                    "type": "text",
                    "text": {"content": text},
                }
            ]
        },
    }


def page_body_blocks(page: PageObject, image_urls: list[str]) -> list[dict[str, Any]]:
    blocks = [paragraph_block(text) for text in split_text_for_notion(page.text)]
    blocks.extend(image_block(image_url) for image_url in image_urls)
    return blocks


def chunked(items: list[dict[str, Any]], size: int) -> list[list[dict[str, Any]]]:
    return [items[index : index + size] for index in range(0, len(items), size)]


def notion_sleep() -> None:
    time.sleep(NOTION_RATE_LIMIT_DELAY_SECONDS)


def notion_call(label: str, callback: Any) -> Any:
    from notion_client.errors import APIResponseError

    while True:
        try:
            result = callback()
            notion_sleep()
            return result
        except APIResponseError as exc:
            status = getattr(exc, "status", None)
            code = getattr(exc, "code", None)
            if status == 429 or code == "rate_limited":
                retry_after = 1.0
                response = getattr(exc, "response", None)
                if response is not None:
                    retry_after_header = response.headers.get("retry-after")
                    if retry_after_header:
                        retry_after = float(retry_after_header)
                print(f"  Notion rate limited during {label}; sleeping {retry_after:.1f}s")
                time.sleep(retry_after)
                continue
            raise


def upload_image_to_cloudinary(
    image_path: str,
    cloud_name: str,
    upload_preset: str,
) -> str | None:
    path = Path(image_path)
    if not path.exists():
        print(f"  Skipping image upload; file not found: {image_path}")
        return None

    upload_url = f"https://api.cloudinary.com/v1_1/{cloud_name}/image/upload"

    try:
        with path.open("rb") as image_file:
            response = requests.post(
                upload_url,
                data={"upload_preset": upload_preset},
                files={"file": image_file},
                timeout=60,
            )
    except requests.RequestException as exc:
        print(f"  Cloudinary upload failed for {image_path}: {exc}")
        return None

    if not response.ok:
        print(
            f"  Cloudinary upload failed for {image_path}: "
            + json.dumps(safe_json(response), indent=2)
        )
        return None

    payload = response.json()
    image_url = payload.get("secure_url")
    if not image_url:
        print(f"  Cloudinary upload failed for {image_path}: no secure_url returned")
        return None

    return image_url


def create_notion_page(
    notion: Any,
    database_id: str,
    page: PageObject,
    image_urls: list[str],
) -> str:
    created_page = notion_call(
        f'creating page "{page.title}"',
        lambda: notion.pages.create(
            parent={"database_id": database_id},
            properties=page_properties(page),
        ),
    )
    notion_page_id = created_page["id"]

    blocks = page_body_blocks(page, image_urls)
    for block_chunk in chunked(blocks, NOTION_BLOCK_CHUNK_SIZE):
        notion_call(
            f'appending body blocks to "{page.title}"',
            lambda block_chunk=block_chunk: notion.blocks.children.append(
                block_id=notion_page_id,
                children=block_chunk,
            ),
        )

    return notion_page_id


def notion_page_exists_by_title(notion_token: str, database_id: str, title: str) -> bool:
    response = requests.post(
        f"https://api.notion.com/v1/databases/{database_id}/query",
        headers={
            "Authorization": f"Bearer {notion_token}",
            "Notion-Version": "2022-06-28",
            "Content-Type": "application/json",
        },
        json={
            "filter": {
                "property": "Title",
                "title": {"equals": title},
            },
            "page_size": 1,
        },
        timeout=30,
    )

    if response.status_code == 429:
        retry_after = float(response.headers.get("retry-after", "1"))
        print(
            f'  Notion rate limited while checking existing page "{title}"; '
            f"sleeping {retry_after:.1f}s"
        )
        time.sleep(retry_after)
        return notion_page_exists_by_title(notion_token, database_id, title)

    if not response.ok:
        raise RuntimeError(
            "Notion duplicate check failed: " + json.dumps(safe_json(response), indent=2)
        )

    return len(response.json().get("results", [])) > 0


def write_pages_to_notion(
    pages: list[PageObject],
    settings: NotionSettings,
    dry_run: bool,
    manifest: dict[str, Any] | None = None,
) -> WriteSummary:
    summary = WriteSummary(total_attempted=len(pages))

    if dry_run:
        print("\nDry run: Notion pages and Cloudinary uploads will not be created.")
        for page in pages:
            print(
                f'Would create: "{page.title}" | Period: {page.period or "(blank)"} | '
                f"Subject: {page.subject or '(blank)'} | Type: {page.type} | "
                f"Text paragraphs: {len(split_text_for_notion(page.text))} | "
                f"Images: {len(page.images)}"
            )
        summary.succeeded = len(pages)
        return summary

    from notion_client import Client

    notion = Client(auth=settings.token)

    print("\nWriting pages to Notion...")
    for index, page in enumerate(pages, start=1):
        print(f'[{index}/{len(pages)}] Creating Notion page: "{page.title}"')
        image_urls: list[str] = []

        try:
            if notion_page_exists_by_title(settings.token, settings.database_id, page.title):
                summary.succeeded += 1
                summary.skipped_existing += 1
                if page.page_id and manifest is not None:
                    update_manifest_upload_status(manifest, page.page_id, "skipped_existing")
                    save_cache_manifest(manifest)
                print(f'  skipped (already exists): "{page.title}"')
                continue
        except Exception as exc:
            summary.failed += 1
            if page.page_id:
                summary.failed_page_ids.append(page.page_id)
                if manifest is not None:
                    update_manifest_upload_status(manifest, page.page_id, "failed", str(exc))
                    manifest["last_upload_failed_page_ids"] = summary.failed_page_ids
                    save_cache_manifest(manifest)
            print(f'  Failed to check existing Notion page "{page.title}": {exc}')
            continue

        for image_path in reversed(page.images):
            summary.image_uploads_attempted += 1
            image_url = upload_image_to_cloudinary(
                image_path=image_path,
                cloud_name=settings.cloudinary_cloud_name,
                upload_preset=settings.cloudinary_upload_preset,
            )
            if image_url:
                summary.image_uploads_succeeded += 1
                image_urls.append(image_url)
            else:
                summary.image_uploads_failed += 1

        try:
            notion_page_id = create_notion_page(
                notion=notion,
                database_id=settings.database_id,
                page=page,
                image_urls=image_urls,
            )
        except Exception as exc:
            summary.failed += 1
            if page.page_id:
                summary.failed_page_ids.append(page.page_id)
                if manifest is not None:
                    update_manifest_upload_status(manifest, page.page_id, "failed", str(exc))
                    manifest["last_upload_failed_page_ids"] = summary.failed_page_ids
                    save_cache_manifest(manifest)
            print(f'  Failed to create Notion page "{page.title}": {exc}')
            continue

        summary.succeeded += 1
        if page.page_id and manifest is not None:
            update_manifest_upload_status(manifest, page.page_id, "succeeded")
            manifest["last_upload_failed_page_ids"] = summary.failed_page_ids
            save_cache_manifest(manifest)
        print(
            f"  Created Notion page {notion_page_id} with "
            f"{len(split_text_for_notion(page.text))} paragraph blocks and "
            f"{len(image_urls)} image blocks."
        )

    if manifest is not None:
        manifest["last_upload_failed_page_ids"] = summary.failed_page_ids
        save_cache_manifest(manifest)

    return summary


def print_write_summary(summary: WriteSummary) -> None:
    print("\nStep 3 summary:")
    print(f"Total pages attempted: {summary.total_attempted}")
    print(f"Succeeded: {summary.succeeded}")
    print(f"Skipped existing: {summary.skipped_existing}")
    print(f"Failed: {summary.failed}")
    print(f"Image uploads attempted: {summary.image_uploads_attempted}")
    print(f"Image uploads succeeded: {summary.image_uploads_succeeded}")
    print(f"Image uploads failed: {summary.image_uploads_failed}")
    if summary.failed_page_ids:
        print(f"Failed page IDs saved for retry: {len(summary.failed_page_ids)}")


def load_pages_from_cache(
    skip: int = 0,
    limit: int | None = None,
    failed_only: bool = False,
) -> tuple[list[PageObject], dict[str, Any]]:
    manifest = load_cache_manifest()
    entries = manifest.get("pages", [])

    if failed_only:
        failed_page_ids = set(manifest.get("last_upload_failed_page_ids", []))
        entries = [
            entry
            for entry in entries
            if entry.get("page_id") in failed_page_ids
        ]
        print(f"Found {len(entries)} pages from last upload failure list.")

    selected_entries = entries[skip:]
    if limit is not None:
        selected_entries = selected_entries[:limit]

    pages = [page_object_from_manifest_entry(entry) for entry in selected_entries]
    print(f"Loaded {len(pages)} pages from {CACHE_MANIFEST_PATH}.")
    if skip:
        print(f"Skipped first {skip} cached pages.")
    return pages, manifest


def run_upload(args: argparse.Namespace) -> None:
    settings = load_notion_settings() if not args.dry_run else None
    pages, manifest = load_pages_from_cache(
        skip=args.skip,
        limit=args.limit,
        failed_only=args.failed_only,
    )
    summary = write_pages_to_notion(
        pages=pages,
        settings=settings or NotionSettings("", "", "", ""),
        dry_run=args.dry_run,
        manifest=None if args.dry_run else manifest,
    )
    print_write_summary(summary)


def run_write(args: argparse.Namespace) -> None:
    settings = load_notion_settings() if not args.dry_run else None
    pages = read_onenote_content(
        notebook_name=args.notebook,
        limit=args.limit,
        dry_run=args.dry_run,
        skip=args.skip,
    )
    summary = write_pages_to_notion(
        pages=pages,
        settings=settings or NotionSettings("", "", "", ""),
        dry_run=args.dry_run,
    )
    print_write_summary(summary)


def parse_args(argv: list[str]) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="OneNote to Notion migration tooling."
    )
    subparsers = parser.add_subparsers(dest="command", required=True)
    subparsers.add_parser(
        "auth",
        help="Run Microsoft delegated OAuth and list OneNote notebooks.",
    )
    read_parser = subparsers.add_parser(
        "read",
        help="Read OneNote pages into structured page objects.",
    )
    read_parser.add_argument(
        "--notebook",
        default=DEFAULT_NOTEBOOK_NAME,
        help=f'Notebook name to read. Default: "{DEFAULT_NOTEBOOK_NAME}".',
    )
    read_parser.add_argument(
        "--limit",
        type=int,
        default=None,
        help="Process only the first N pages.",
    )
    read_parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Log what would be read without saving images.",
    )
    download_parser = subparsers.add_parser(
        "download",
        help="Phase 1: download OneNote HTML and images to the local cache.",
    )
    download_parser.add_argument(
        "--notebook",
        default=DEFAULT_NOTEBOOK_NAME,
        help=f'Notebook name to download. Default: "{DEFAULT_NOTEBOOK_NAME}".',
    )
    download_parser.add_argument(
        "--limit",
        type=int,
        default=None,
        help="Download only the first N pages after --skip.",
    )
    download_parser.add_argument(
        "--skip",
        type=int,
        default=0,
        help="Skip the first N pages before downloading.",
    )
    debug_page_parser = subparsers.add_parser(
        "debug-page",
        help="Fetch raw Graph HTML for a page title and write debug_page.html.",
    )
    debug_page_parser.add_argument("title", help="Exact OneNote page title to debug.")
    debug_page_parser.add_argument(
        "--notebook",
        default=DEFAULT_NOTEBOOK_NAME,
        help=f'Notebook name to search. Default: "{DEFAULT_NOTEBOOK_NAME}".',
    )
    write_parser = subparsers.add_parser(
        "write",
        help="Read OneNote pages and write them to the configured Notion database.",
    )
    write_parser.add_argument(
        "--notebook",
        default=DEFAULT_NOTEBOOK_NAME,
        help=f'Notebook name to read. Default: "{DEFAULT_NOTEBOOK_NAME}".',
    )
    write_parser.add_argument(
        "--limit",
        type=int,
        default=None,
        help="Process only the first N pages.",
    )
    write_parser.add_argument(
        "--skip",
        type=int,
        default=0,
        help="Skip the first N pages before processing.",
    )
    write_parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Read and log what would be written without saving images, uploading to Cloudinary, or writing to Notion.",
    )
    upload_parser = subparsers.add_parser(
        "upload",
        help="Phase 2: upload cached pages to Cloudinary and Notion without Graph calls.",
    )
    upload_parser.add_argument(
        "--limit",
        type=int,
        default=None,
        help="Upload only the first N cached pages after --skip.",
    )
    upload_parser.add_argument(
        "--skip",
        type=int,
        default=0,
        help="Skip the first N cached pages before uploading.",
    )
    upload_parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Log what would be uploaded without Cloudinary or Notion writes.",
    )
    upload_parser.add_argument(
        "--failed-only",
        action="store_true",
        help="Retry only page IDs saved as failed by the previous upload run.",
    )
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    args = parse_args(argv or sys.argv[1:])
    if args.command == "auth":
        run_auth()
        return 0
    if args.command == "read":
        run_read(args)
        return 0
    if args.command == "download":
        run_download(args)
        return 0
    if args.command == "debug-page":
        run_debug_page(args)
        return 0
    if args.command == "write":
        run_write(args)
        return 0
    if args.command == "upload":
        run_upload(args)
        return 0

    raise SystemExit(f"Unknown command: {args.command}")


if __name__ == "__main__":
    raise SystemExit(main())
