"""
One-click updates from GitHub Releases.

  check()    asks GitHub for the latest release and returns it if it is newer.
  download() saves the installer to %LOCALAPPDATA%\\CAMIS Marks\\updates and
             verifies its size and SHA-256 against what GitHub reports.
  install()  starts the installer silently; it closes this app, replaces the
             files and opens the new version (see installer/camis-marks.iss).

Only the official repository below is ever contacted, over HTTPS, and only a
file named CAMIS-Marks-Setup-<version>.exe from its release is installed.
"""

from __future__ import annotations

import hashlib
import json
import os
import re
import subprocess
import sys
import urllib.request
from pathlib import Path
from typing import Any, Callable, Optional

REPO = "ndizeyedavid/camis-grader"
LATEST_URL = f"https://api.github.com/repos/{REPO}/releases/latest"
RELEASES_PAGE = f"https://github.com/{REPO}/releases/latest"
USER_AGENT = "CAMIS-Marks-Updater"
SETUP_RE = re.compile(r"^CAMIS-Marks-Setup-(\d+\.\d+\.\d+)\.exe$")


def parse_version(text: str) -> tuple[int, ...]:
    match = re.search(r"(\d+)\.(\d+)\.(\d+)", text or "")
    return tuple(int(x) for x in match.groups()) if match else (0, 0, 0)


def is_installed() -> bool:
    """True when running from the installer's folder (it can update itself).

    The portable zip has no uninstaller next to the exe, so it can only offer
    to open the download page.
    """
    if not getattr(sys, "frozen", False):
        return False
    return any(Path(sys.executable).parent.glob("unins*.exe"))


def _get_json(url: str, timeout: float = 10) -> Any:
    request = urllib.request.Request(
        url, headers={"User-Agent": USER_AGENT, "Accept": "application/vnd.github+json"}
    )
    with urllib.request.urlopen(request, timeout=timeout) as response:
        return json.loads(response.read().decode("utf-8"))


def check(current: str) -> Optional[dict[str, Any]]:
    """Return the newer release, or None if this is the latest (or offline)."""
    release = _get_json(LATEST_URL)
    if release.get("draft") or release.get("prerelease"):
        return None
    version = ".".join(map(str, parse_version(release.get("tag_name", ""))))
    if parse_version(version) <= parse_version(current):
        return None
    asset = next(
        (a for a in release.get("assets", []) if SETUP_RE.match(a.get("name", ""))), None
    )
    digest = (asset or {}).get("digest") or ""
    return {
        "version": version,
        "notes": (release.get("body") or "").strip(),
        "page": release.get("html_url") or RELEASES_PAGE,
        "url": asset.get("browser_download_url") if asset else None,
        "name": asset.get("name") if asset else None,
        "size": int(asset.get("size") or 0) if asset else 0,
        "sha256": digest.split(":", 1)[1].lower() if digest.startswith("sha256:") else "",
    }


def download(
    update: dict[str, Any], folder: Path, progress: Callable[[float], None]
) -> Path:
    """Download the installer and verify it. Returns the installer path."""
    if not update.get("url") or not update.get("name"):
        raise RuntimeError("This release has no installer to download.")
    url = update["url"]
    if not url.startswith(f"https://github.com/{REPO}/releases/download/"):
        raise RuntimeError("Refusing to download an update from an unexpected address.")

    folder.mkdir(parents=True, exist_ok=True)
    for old in folder.glob("CAMIS-Marks-Setup-*.exe"):
        try:
            old.unlink()
        except OSError:
            pass
    final = folder / update["name"]
    partial = final.with_suffix(".part")

    sha = hashlib.sha256()
    done = 0
    request = urllib.request.Request(url, headers={"User-Agent": USER_AGENT})
    with urllib.request.urlopen(request, timeout=30) as response, partial.open("wb") as out:
        total = int(response.headers.get("Content-Length") or update.get("size") or 0)
        while True:
            chunk = response.read(256 * 1024)
            if not chunk:
                break
            out.write(chunk)
            sha.update(chunk)
            done += len(chunk)
            if total:
                progress(min(1.0, done / total))

    expected_size = update.get("size") or 0
    if expected_size and done != expected_size:
        partial.unlink(missing_ok=True)
        raise RuntimeError("The download was incomplete. Please try again.")
    if update.get("sha256") and sha.hexdigest() != update["sha256"]:
        partial.unlink(missing_ok=True)
        raise RuntimeError("The downloaded update is damaged (checksum mismatch). Please try again.")
    os.replace(partial, final)
    progress(1.0)
    return final


def install(setup: Path) -> None:
    """Run the installer silently. It waits for this app to close, then reopens it."""
    subprocess.Popen(
        [str(setup), "/VERYSILENT", "/SUPPRESSMSGBOXES", "/NORESTART",
         "/CLOSEAPPLICATIONS", "/FORCECLOSEAPPLICATIONS", "/RELAUNCH=1"],
        close_fds=True,
        creationflags=getattr(subprocess, "DETACHED_PROCESS", 0)
        | getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0),
    )
