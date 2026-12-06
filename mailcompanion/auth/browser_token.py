from dataclasses import dataclass, field, asdict
import json
import os
import shutil
import time
from typing import Optional
import keyring
from playwright.sync_api import sync_playwright, Request

from mailcompanion.config import PROFILE_DIR, OUTLOOK_WEB_URL, ensure_app_dirs

KEYRING_SERVICE = "mailcompanion"
KEYRING_USER = "active_token_bundle"


class TokenCaptureError(RuntimeError):
    """Raised when an Outlook Web Bearer token cannot be captured."""


@dataclass
class TokenBundle:
    outlook_token: Optional[str] = None
    graph_token: Optional[str] = None
    captured_at: float = field(default_factory=time.time)

    @property
    def is_valid(self) -> bool:
        if not (self.outlook_token or self.graph_token):
            return False
        return (time.time() - self.captured_at) < 2400


class TokenManager:
    """
    Replicates Scott Hanselman's OpenCalendarCompanion pattern:
    - Uses a persistent browser profile so SSO/MFA cookies survive across runs.
    - Intercepts Bearer tokens from Outlook Web's own API calls.
    - Caches the short-lived Bearer token in the OS Keychain so subsequent CLI
      and MCP calls run instantaneously without launching a headless browser.
    """

    def __init__(self) -> None:
        self._cached_bundle: Optional[TokenBundle] = None

    def _load_from_keyring(self) -> Optional[TokenBundle]:
        try:
            raw = keyring.get_password(KEYRING_SERVICE, KEYRING_USER)
            if not raw:
                return None
            data = json.loads(raw)
            bundle = TokenBundle(**data)
            return bundle if bundle.is_valid else None
        except Exception:
            return None

    def _save_to_keyring(self, bundle: TokenBundle) -> None:
        try:
            keyring.set_password(KEYRING_SERVICE, KEYRING_USER, json.dumps(asdict(bundle)))
        except Exception:
            pass

    def get_tokens(
        self,
        force_refresh: bool = False,
        interactive: bool = False,
        timeout_ms: Optional[int] = None,
    ) -> TokenBundle:
        if not force_refresh:
            if self._cached_bundle and self._cached_bundle.is_valid:
                return self._cached_bundle
            stored = self._load_from_keyring()
            if stored:
                self._cached_bundle = stored
                return stored

        effective_timeout = (
            timeout_ms if timeout_ms is not None else (300_000 if interactive else 8_000)
        )
        bundle = self._capture(interactive=interactive, timeout_ms=effective_timeout)
        self._cached_bundle = bundle
        self._save_to_keyring(bundle)
        return bundle

    def clear_session(self) -> None:
        self._cached_bundle = None
        try:
            keyring.delete_password(KEYRING_SERVICE, KEYRING_USER)
        except Exception:
            pass
        if PROFILE_DIR.exists():
            shutil.rmtree(PROFILE_DIR, ignore_errors=True)

    def _capture(self, interactive: bool = False, timeout_ms: int = 8_000) -> TokenBundle:
        ensure_app_dirs()
        bundle = TokenBundle()

        outlook_api_hosts = (
            "outlook.office.com/api",
            "outlook.office365.com/api",
            "outlook.cloud.microsoft",
            "outlook.live.com/api",
            "substrate.office.com",
        )

        def on_request(request: Request) -> None:
            auth = request.headers.get("authorization", "")
            if not auth.startswith("Bearer "):
                return
            token = auth.removeprefix("Bearer ").strip()
            url = request.url.lower()

            if "graph.microsoft.com" in url:
                bundle.graph_token = token
            elif any(host in url for host in outlook_api_hosts):
                bundle.outlook_token = token

        with sync_playwright() as p:
            channel = "msedge" if os.name == "nt" else "chrome"
            launch_args = ["--disable-blink-features=AutomationControlled"]
            try:
                context = p.chromium.launch_persistent_context(
                    user_data_dir=str(PROFILE_DIR),
                    headless=not interactive,
                    channel=channel,
                    args=launch_args,
                )
            except Exception:
                context = p.chromium.launch_persistent_context(
                    user_data_dir=str(PROFILE_DIR),
                    headless=not interactive,
                    args=launch_args,
                )

            try:
                page = context.pages[0] if context.pages else context.new_page()
                page.on("request", on_request)
                page.goto(OUTLOOK_WEB_URL, wait_until="domcontentloaded")

                elapsed = 0
                step = 500
                login_hosts = ("login.microsoftonline.com", "login.live.com")

                while elapsed < timeout_ms:
                    if bundle.outlook_token or bundle.graph_token:
                        break

                    if not interactive and any(host in page.url for host in login_hosts):
                        break

                    page.wait_for_timeout(step)
                    elapsed += step
            except Exception:
                pass
            finally:
                try:
                    context.close()
                except Exception:
                    pass

        if not (bundle.outlook_token or bundle.graph_token):
            if not interactive:
                return self._capture(interactive=True, timeout_ms=300_000)
            raise TokenCaptureError(
                "Sign-in window closed or timed out before capturing a token. "
                "Let the window close automatically once Outlook loads."
            )

        bundle.captured_at = time.time()
        return bundle
