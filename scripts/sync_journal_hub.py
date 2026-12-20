#!/usr/bin/env python3
"""
Sync the latest vet_journal_hub_v{N}.html from the public Google Drive folder
into journal/index.html for GitHub Pages (no API key or credentials required).

Usage:
    python3 scripts/sync_journal_hub.py
    python3 scripts/sync_journal_hub.py --out journal/index.html
"""

from __future__ import annotations

import argparse
import html
import re
import shutil
import subprocess
import sys
import urllib.error
import urllib.request
from pathlib import Path
from typing import Optional

FOLDER_ID = "1DvOUsTKE8dc5Ty3oheuZBcN05SaUJqxN"
PUBLIC_FOLDER_URL = f"https://drive.google.com/drive/folders/{FOLDER_ID}"
EMBEDDED_FOLDER_URL = (
    f"https://drive.google.com/embeddedfolderview?id={FOLDER_ID}#list"
)

# Fallback candidate list (newest first) in case folder listing HTML changes.
FALLBACK_FILES: list[tuple[int, str, str]] = [
    (11, "vet_journal_hub_v11.html", "1yTXo1vOLNBcwIN2QVXX-gZH6GfWXoE2k"),
    (6, "vet_journal_hub_v6.html", "1Ndb9ELX7OlIgTkq8eTxpUwM4gx1s2oOH"),
    (5, "vet_journal_hub_v5.html", "1t5BBfzKTuwomAZkUjSgQZPVbtgMniQbe"),
    (4, "vet_journal_hub_v4.html", "1RLOnapUDrAocQp0JdzMIesuIlbVpw9qw"),
    (3, "vet_journal_hub_v3.html", "148hYxkiVWl8d64SWC66dKD2_ja-_iA4J"),
]

USER_AGENT = (
    "Mozilla/5.0 (compatible; VetJournalHubSync/1.0; "
    "+https://yub95.github.io/vet-internal-medicine-hub/journal/)"
)

# Strict match: must end with .html (ignores auto-converted Google Docs without .html).
VERSION_FILE_RE = re.compile(r"vet_journal_hub_v(\d+)\.html$", re.IGNORECASE)

IOS_META_TAGS = [
    (
        'name="apple-mobile-web-app-capable"',
        '<meta name="apple-mobile-web-app-capable" content="yes">',
    ),
    (
        'name="apple-mobile-web-app-title"',
        '<meta name="apple-mobile-web-app-title" content="VetJournal Hub">',
    ),
    (
        'rel="apple-touch-icon"',
        '<link rel="apple-touch-icon" href="./apple-touch-icon.png">',
    ),
]


def http_get(url: str, timeout: int = 60) -> bytes:
    """Download complete response bytes (prefers curl to avoid urllib truncation)."""
    if shutil.which("curl"):
        return subprocess.check_output(
            [
                "curl",
                "-sS",
                "-L",
                "--fail",
                "--retry",
                "3",
                "--retry-delay",
                "1",
                "-A",
                USER_AGENT,
                url,
            ],
            timeout=timeout,
        )

    req = urllib.request.Request(
        url,
        headers={
            "User-Agent": USER_AGENT,
            "Accept-Encoding": "identity",
            "Connection": "close",
        },
    )
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        expected = resp.headers.get("Content-Length")
        data = resp.read()
        if expected and len(data) < int(expected):
            raise RuntimeError(
                f"Incomplete download: {len(data)} / {expected} bytes"
            )
        return data


def parse_candidates_from_folder_html(raw_html: str) -> list[tuple[int, str, str]]:
    """Extract (version, filename, file_id) for strict .html files from Drive HTML."""
    found: dict[str, tuple[int, str, str]] = {}

    # Pattern 1: embeddedfolderview entry anchor
    for m in re.finditer(
        r'https://drive\.google\.com/file/d/([A-Za-z0-9_-]{15,})/view[^>]*>.*?'
        r'(vet_journal_hub_v(\d+)\.html)',
        raw_html,
        re.IGNORECASE | re.DOTALL,
    ):
        fid, fname, ver = m.group(1), html.unescape(m.group(2)), int(m.group(3))
        if VERSION_FILE_RE.fullmatch(fname):
            found[fid] = (ver, fname, fid)

    # Pattern 2: embeddedfolderview flip-entry block id="entry-<ID>"
    for m in re.finditer(
        r'id="entry-([A-Za-z0-9_-]{15,})".*?'
        r'class="flip-entry-title"[^>]*>\s*(vet_journal_hub_v(\d+)\.html)\s*<',
        raw_html,
        re.IGNORECASE | re.DOTALL,
    ):
        fid, fname, ver = m.group(1), html.unescape(m.group(2).strip()), int(m.group(3))
        if VERSION_FILE_RE.fullmatch(fname):
            found[fid] = (ver, fname, fid)

    # Pattern 3: standard Drive folder HTML JSON-like pairs ["<ID>", ..., "vet_journal_hub_vN.html"]
    for m in re.finditer(
        r'"([A-Za-z0-9_-]{20,45})"(?:(?!"[A-Za-z0-9_-]{20,45}").){0,260}?'
        r'"(vet_journal_hub_v(\d+)\.html)"',
        raw_html,
        re.IGNORECASE | re.DOTALL,
    ):
        fid, fname, ver = m.group(1), m.group(2), int(m.group(3))
        if VERSION_FILE_RE.fullmatch(fname):
            found[fid] = (ver, fname, fid)

    return sorted(found.values(), key=lambda x: (x[0], x[1]), reverse=True)


def discover_candidates() -> list[tuple[int, str, str]]:
    """Query public Drive folder views; fall back to known IDs if parsing fails."""
    for url in (EMBEDDED_FOLDER_URL, PUBLIC_FOLDER_URL):
        try:
            body = http_get(url, timeout=30).decode("utf-8", errors="ignore")
            candidates = parse_candidates_from_folder_html(body)
            if candidates:
                print(
                    f"[info] Discovered {len(candidates)} .html file(s) from folder listing; "
                    f"latest: {candidates[0][1]} ({candidates[0][2]})"
                )
                return candidates
        except Exception as exc:
            print(f"[warn] Could not parse folder listing {url}: {exc}")

    print("[warn] Falling back to built-in latest file ID list.")
    return list(FALLBACK_FILES)


def download_drive_file(file_id: str) -> bytes:
    """Download a raw file from Google Drive without authentication."""
    urls = [
        f"https://drive.usercontent.google.com/download?id={file_id}&export=download&confirm=t",
        f"https://drive.google.com/uc?export=download&id={file_id}&confirm=t",
    ]
    last_err: Optional[Exception] = None
    for url in urls:
        try:
            data = http_get(url, timeout=60)
            if data:
                return data
        except urllib.error.HTTPError as exc:
            last_err = exc
            print(f"[warn] HTTP {exc.code} for {url}")
        except Exception as exc:
            last_err = exc
            print(f"[warn] Download failed for {url}: {exc}")
    raise RuntimeError(f"Failed to download Drive file {file_id}: {last_err}")


def is_valid_hub_html(text: str) -> bool:
    """Validate that downloaded bytes are complete VetJournal Hub HTML."""
    head_sample = text[:2000].lower()
    tail_sample = text[-500:].lower()
    has_open = ("<!doctype html" in head_sample) or ("<html" in head_sample)
    has_close = "</html>" in tail_sample
    if not (has_open and has_close):
        return False
    if "accounts.google.com/servicelogin" in text[:8000].lower():
        return False
    if len(text) < 20_000:
        return False
    if "vetjournal hub" not in text.lower():
        return False
    return True


def ensure_ios_head_tags(html_text: str) -> str:
    """Inject missing iOS home-screen meta/icon tags inside <head> without altering app code."""
    head_close = re.search(r"</head>", html_text, re.IGNORECASE)
    if not head_close:
        return html_text

    head_section = html_text[: head_close.start()]
    head_lower = head_section.lower()
    # Rewrite legacy parent apple-touch-icon path if present
    updated_head = re.sub(
        r'(<link\s+[^>]*rel=["\']apple-touch-icon["\'][^>]*href=["\'])\.\./apple-touch-icon\.PNG(["\'])',
        r'\1./apple-touch-icon.png\2',
        head_section,
        flags=re.IGNORECASE,
    )
    head_lower = updated_head.lower()
    missing = [
        tag for marker, tag in IOS_META_TAGS if marker.lower() not in head_lower
    ]
    if not missing:
        return updated_head + html_text[head_close.start() :]

    insertion = "\n  " + "\n  ".join(missing) + "\n"
    return (
        updated_head
        + insertion
        + html_text[head_close.start() :]
    )


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Sync latest vet_journal_hub_vN.html from Drive to journal/index.html"
    )
    parser.add_argument(
        "--out",
        default="journal/index.html",
        help="Destination HTML path (default: journal/index.html)",
    )
    parser.add_argument(
        "--file-id",
        default="",
        help="Optional explicit Google Drive file ID to download directly",
    )
    args = parser.parse_args()

    out_path = Path(args.out)

    if args.file_id:
        candidates = [(0, f"explicit:{args.file_id}", args.file_id)]
    else:
        candidates = discover_candidates()

    selected: Optional[tuple[int, str, str, str]] = None
    for ver, fname, fid in candidates:
        print(f"[info] Trying {fname} ({fid})...")
        try:
            raw_bytes = download_drive_file(fid)
            text = raw_bytes.decode("utf-8")
        except Exception as exc:
            print(f"[warn] Skipping {fname}: {exc}")
            continue

        if is_valid_hub_html(text):
            selected = (ver, fname, fid, text)
            break
        print(
            f"[warn] Validation failed for {fname} ({len(text)} chars); "
            "skipping without overwriting destination."
        )

    if selected is None:
        print("[error] No valid vet_journal_hub_vN.html could be downloaded.")
        return 1

    _, fname, fid, html_text = selected
    updated_html = ensure_ios_head_tags(html_text)

    if out_path.exists():
        existing = out_path.read_text(encoding="utf-8")
        if existing == updated_html:
            print(f"[ok] {out_path} is already up to date ({fname}, {fid}).")
            return 0

    out_path.parent.mkdir(parents=True, exist_ok=True)
    tmp_path = out_path.with_suffix(".tmp")
    tmp_path.write_text(updated_html, encoding="utf-8")
    tmp_path.replace(out_path)

    print(
        f"[ok] Updated {out_path} from {fname} ({fid}) — "
        f"{len(updated_html):,} chars ({out_path.stat().st_size:,} bytes)."
    )
    return 0


if __name__ == "__main__":
    sys.exit(main())
