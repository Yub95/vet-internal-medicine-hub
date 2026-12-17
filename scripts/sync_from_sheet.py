#!/usr/bin/env python3
"""
Google Sheets('내과 데일리 스터디 진도표') -> GitHub Pages 자동 동기화 스크립트

기능:
1. Google Sheets CSV 공개 내보내기 URL에서 전체 행 읽기
2. J열(통합 HTML Drive 링크) / K열(출퇴근 MP3 Drive 링크)에서 File ID 정규식 추출
3. 아직 topics/ 또는 audio/에 없는 새 파일만 Google Drive에서 자동 다운로드
4. 다운로드한 HTML 내부의 금지 문구 안전 제거
5. topics.json을 최신 목록으로 자동 갱신 (동적 index.html이 fetch)
"""

from __future__ import annotations

import argparse
import csv
import io
import json
import os
import re
import sys
import urllib.parse
from datetime import datetime, timezone, timedelta
from pathlib import Path
from typing import Optional

try:
    import requests
except ImportError:
    requests = None
    import urllib.request

# ─────────────────────────────────────────────
# 기본 설정 (환경변수로 덮어쓰기 가능)
# ─────────────────────────────────────────────
DEFAULT_SHEET_ID = "1ziS7ebsZfED0uGJMblsHQ3BL87sZCwHvjT_MLfY6YaU"
DEFAULT_SHEET_NAME = "진도표"

SHEET_ID = os.environ.get("SHEET_ID", DEFAULT_SHEET_ID).strip() or DEFAULT_SHEET_ID
SHEET_NAME = os.environ.get("SHEET_NAME", DEFAULT_SHEET_NAME).strip() or DEFAULT_SHEET_NAME
DEFAULT_CSV_URL = (
    f"https://docs.google.com/spreadsheets/d/{SHEET_ID}/gviz/tq"
    f"?tqx=out:csv&sheet={urllib.parse.quote(SHEET_NAME)}"
)
SHEET_CSV_URL = os.environ.get("SHEET_CSV_URL", "").strip() or DEFAULT_CSV_URL

REPO_ROOT = Path(__file__).resolve().parent.parent
TOPICS_DIR = REPO_ROOT / "topics"
AUDIO_DIR = REPO_ROOT / "audio"
TOPICS_JSON_PATH = REPO_ROOT / "topics.json"

KST = timezone(timedelta(hours=9))
USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36"
)

# 금지 문구 목록 (안전 제거 대상)
FORBIDDEN_PHRASES = [
    "NotebookLM 유래",
    "NotebookLM 기반",
    "FCEM Depth",
    "FCEM 수준",
    "Drive 근거",
    "Drive 원문",
]

# Google Drive 링크에서 File ID 추출 정규식 패턴
DRIVE_ID_PATTERNS = [
    re.compile(r"/file/d/([a-zA-Z0-9_-]{20,})"),
    re.compile(r"/d/([a-zA-Z0-9_-]{20,})"),
    re.compile(r"[?&]id=([a-zA-Z0-9_-]{20,})"),
    re.compile(r"^([a-zA-Z0-9_-]{25,})$"),
]

# 파일명 힌트 추출 (예: iris_ckd_iphone13_20261215.html / lymphoma_commute_audio_20261217.mp3)
FILENAME_HTML_RE = re.compile(r"([a-zA-Z0-9][a-zA-Z0-9._-]*\.html)", re.IGNORECASE)
FILENAME_MP3_RE = re.compile(r"([a-zA-Z0-9][a-zA-Z0-9._-]*\.mp3)", re.IGNORECASE)
DURATION_RE = re.compile(r"(\d+\s*분\s*\d*\s*초?|\d{1,2}:\d{2})")


def extract_drive_id(text: str) -> Optional[str]:
    """셀 문자열에서 Google Drive File ID 추출."""
    if not text:
        return None
    cleaned = text.strip()
    for pat in DRIVE_ID_PATTERNS:
        m = pat.search(cleaned)
        if m:
            candidate = m.group(1)
            # 일반 영문 단어 오탐 방지 (최소 25자 권장, /file/d/ 등은 20자 이상 허용)
            if len(candidate) >= 20:
                return candidate
    return None


def safe_slug(text: str) -> str:
    """파일명 안전 문자열 생성."""
    text = text.strip().lower()
    text = re.sub(r"[^a-z0-9가-힣._-]+", "_", text)
    text = re.sub(r"_+", "_", text).strip("_")
    return text or "topic"


def extract_date_key(date_str: str) -> str:
    """'2026-12-17 (오후)' 같은 문자열에서 YYYYMMDD 키 추출."""
    m = re.search(r"(\d{4})[-./](\d{1,2})[-./](\d{1,2})", date_str or "")
    if not m:
        return "00000000"
    y, mo, d = m.group(1), int(m.group(2)), int(m.group(3))
    return f"{y}{mo:02d}{d:02d}"


def infer_filename(cell_text: str, ext: str, date_str: str, title: str, file_id: str) -> str:
    """시트 셀에 명시된 파일명이 있으면 사용하고, 없으면 날짜+제목/ID 기반 파일명 생성."""
    pat = FILENAME_HTML_RE if ext == "html" else FILENAME_MP3_RE
    m = pat.search(cell_text or "")
    if m:
        name = os.path.basename(m.group(1))
        return re.sub(r"[^a-zA-Z0-9._-]", "_", name)
    date_key = extract_date_key(date_str)
    suffix = "pm" if "오후" in (date_str or "") else ""
    short_id = file_id[:8]
    tag = f"{date_key}{suffix}_{short_id}"
    return f"topic_{tag}.html" if ext == "html" else f"audio_{tag}.mp3"


def fetch_csv_text(url: str) -> str:
    """Google Sheets 공개 CSV 가져오기."""
    headers = {"User-Agent": USER_AGENT}
    if requests is not None:
        resp = requests.get(url, headers=headers, timeout=30)
        resp.raise_for_status()
        resp.encoding = "utf-8"
        text = resp.text
    else:
        req = urllib.request.Request(url, headers=headers)
        with urllib.request.urlopen(req, timeout=30) as r:
            text = r.read().decode("utf-8", errors="replace")

    if "<html" in text[:400].lower() and "accounts.google.com" in text[:2000].lower():
        raise RuntimeError(
            "Google Sheets가 비공개 상태입니다. 시트 공유 설정을 "
            "'링크가 있는 모든 사용자 - 뷰어'로 변경하세요."
        )
    return text


def download_drive_file(file_id: str, dest_path: Path, expected_kind: str) -> bool:
    """
    Google Drive 파일을 drive.usercontent.google.com에서 다운로드.
    expected_kind: 'html' 또는 'mp3'
    """
    download_url = (
        f"https://drive.usercontent.google.com/download"
        f"?id={file_id}&export=download&confirm=t"
    )
    headers = {"User-Agent": USER_AGENT}

    if requests is not None:
        session = requests.Session()
        resp = session.get(download_url, headers=headers, timeout=120, allow_redirects=True)
        resp.raise_for_status()
        content = resp.content
        ctype = (resp.headers.get("Content-Type") or "").lower()
    else:
        req = urllib.request.Request(download_url, headers=headers)
        with urllib.request.urlopen(req, timeout=120) as r:
            content = r.read()
            ctype = (r.headers.get("Content-Type") or "").lower()

    if not content:
        print(f"  [경고] 빈 파일 응답: id={file_id}")
        return False

    head_lower = content[:600].lower()

    # 비공개 로그인 페이지 / 접근 거부 감지
    if b"accounts.google.com" in head_lower or b"servicelogin" in head_lower:
        print(
            f"  [건너뜀] 비공개 Drive 파일(공유 설정 필요): id={file_id}"
        )
        return False

    if expected_kind == "mp3":
        # MP3 요청인데 HTML 에러 페이지가 온 경우 차단
        is_html_err = (
            "text/html" in ctype
            or head_lower.lstrip().startswith(b"<!doctype html")
            or head_lower.lstrip().startswith(b"<html")
        )
        if is_html_err or len(content) < 4096:
            print(f"  [건너뜀] 유효한 MP3가 아님(권한 또는 바이러스 검사 확인 필요): id={file_id}")
            return False
        dest_path.parent.mkdir(parents=True, exist_ok=True)
        dest_path.write_bytes(content)
        return True

    # HTML 처리: 금지 문구 제거 후 저장
    text = content.decode("utf-8", errors="replace")
    if "<title>google drive" in text[:2000].lower() and "virus scan" in text[:3000].lower():
        print(f"  [건너뜀] Drive 확인 페이지 반환됨: id={file_id}")
        return False

    cleaned, removed_count = sanitize_html(text)
    if removed_count:
        print(f"  [정화] 금지 문구 {removed_count}건 제거 -> {dest_path.name}")

    dest_path.parent.mkdir(parents=True, exist_ok=True)
    dest_path.write_text(cleaned, encoding="utf-8")
    return True


def sanitize_html(html_text: str) -> tuple[str, int]:
    """HTML 내부 금지 문구 안전 제거 및 잔여 구분자 정리."""
    removed = 0
    out = html_text
    for phrase in FORBIDDEN_PHRASES:
        pattern = re.compile(re.escape(phrase), re.IGNORECASE)
        matches = pattern.findall(out)
        if matches:
            removed += len(matches)
            out = pattern.sub("", out)

    if removed:
        # 문구 제거 후 남는 빈 구분자(예: "· ·", "  · ")를 가볍게 정리
        out = re.sub(r"\s*[·|]\s*(?=[·|<])", "", out)
        out = re.sub(r"(?<=>)\s*[·|]\s*", "", out)
        out = re.sub(r"[ \t]{2,}", " ", out)
    return out, removed


def load_existing_json() -> dict[str, dict]:
    """기존 topics.json에서 topic id 기준 메타데이터 캐시 로드."""
    if not TOPICS_JSON_PATH.exists():
        return {}
    try:
        data = json.loads(TOPICS_JSON_PATH.read_text(encoding="utf-8"))
        items = data.get("topics", []) if isinstance(data, dict) else data
        return {item["id"]: item for item in items if isinstance(item, dict) and "id" in item}
    except Exception:
        return {}


def parse_rows(csv_text: str) -> list[list[str]]:
    reader = csv.reader(io.StringIO(csv_text))
    return [row for row in reader if any(cell.strip() for cell in row)]


def get_col(row: list[str], idx: int) -> str:
    return row[idx].strip() if idx < len(row) else ""


def sync(dry_run: bool = False, force: bool = False) -> int:
    print(f"[동기화 시작] CSV URL: {SHEET_CSV_URL}")
    csv_text = fetch_csv_text(SHEET_CSV_URL)
    rows = parse_rows(csv_text)

    if len(rows) < 2:
        print("[경고] 데이터 행이 없습니다.")
        return 0

    header = rows[0]
    data_rows = rows[1:]
    print(f"[시트 확인] 컬럼 {len(header)}개 / 데이터 {len(data_rows)}행")

    existing_map = load_existing_json()
    TOPICS_DIR.mkdir(parents=True, exist_ok=True)
    AUDIO_DIR.mkdir(parents=True, exist_ok=True)

    topics_out: list[dict] = []
    downloaded_html = 0
    downloaded_audio = 0

    for row_idx, row in enumerate(data_rows, start=2):
        date_str = get_col(row, 0)     # A열: 날짜
        system = get_col(row, 1)       # B열: 계통
        title = get_col(row, 2)        # C열: 주제
        refs = get_col(row, 3)         # D열: 참고 소스/가이드라인
        status = get_col(row, 8)       # I열: 상태
        html_cell = get_col(row, 9)    # J열: 통합 HTML (iPhone 13)
        audio_cell = get_col(row, 10)  # K열: 출퇴근 오디오 (TTS)

        if not title:
            continue

        date_key = extract_date_key(date_str)
        part_suffix = "pm" if "오후" in date_str else "am"
        topic_id = f"{date_key}-{part_suffix}-{row_idx}"

        html_id = extract_drive_id(html_cell)
        audio_id = extract_drive_id(audio_cell)

        html_filename = infer_filename(html_cell, "html", date_str, title, html_id or f"r{row_idx}")
        audio_filename = infer_filename(audio_cell, "mp3", date_str, title, audio_id or f"r{row_idx}")

        html_rel_path: Optional[str] = None
        audio_rel_path: Optional[str] = None

        # 기존에 로컬에 있는 파일 확인 (시트에 링크가 없더라도 파일명 매칭 지원)
        local_html_path = TOPICS_DIR / html_filename
        local_audio_path = AUDIO_DIR / audio_filename

        if html_id:
            if force or not local_html_path.exists():
                print(f"[HTML 다운로드] 행 {row_idx} '{title}' -> topics/{html_filename}")
                if not dry_run:
                    if download_drive_file(html_id, local_html_path, "html"):
                        downloaded_html += 1
                        html_rel_path = f"./topics/{html_filename}"
            else:
                html_rel_path = f"./topics/{html_filename}"
        elif local_html_path.exists():
            html_rel_path = f"./topics/{html_filename}"

        if audio_id:
            if force or not local_audio_path.exists():
                print(f"[MP3 다운로드] 행 {row_idx} '{title}' -> audio/{audio_filename}")
                if not dry_run:
                    if download_drive_file(audio_id, local_audio_path, "mp3"):
                        downloaded_audio += 1
                        audio_rel_path = f"./audio/{audio_filename}"
            else:
                audio_rel_path = f"./audio/{audio_filename}"
        elif local_audio_path.exists():
            audio_rel_path = f"./audio/{audio_filename}"

        dur_match = DURATION_RE.search(audio_cell)
        audio_duration = dur_match.group(1).strip() if dur_match else ""

        # 시트 HTML 셀이 '재제작 대기'인지 확인
        html_ready = html_rel_path is not None
        audio_ready = audio_rel_path is not None

        prev = existing_map.get(topic_id, {})
        topic_entry = {
            "id": topic_id,
            "date": date_str,
            "dateKey": date_key,
            "session": "오후" if "오후" in date_str else "오전",
            "system": system or "기타",
            "title": title,
            "status": status or ("완료" if html_ready else "대기"),
            "references": refs,
            "htmlPath": html_rel_path or prev.get("htmlPath"),
            "htmlFileName": html_filename if html_ready else "",
            "htmlDriveId": html_id or "",
            "htmlDriveUrl": f"https://drive.google.com/file/d/{html_id}/view" if html_id else "",
            "audioPath": audio_rel_path or prev.get("audioPath"),
            "audioFileName": audio_filename if audio_ready else "",
            "audioDriveId": audio_id or "",
            "audioDriveUrl": f"https://drive.google.com/file/d/{audio_id}/view" if audio_id else "",
            "audioDuration": audio_duration,
            "ready": html_ready or bool(prev.get("htmlPath")),
            "pendingNote": "" if (html_ready or audio_ready) else (
                html_cell if html_cell in ("재제작 대기", "대기", "") else html_cell
            ),
        }
        topics_out.append(topic_entry)

    # 최신 날짜 순 정렬 (같은 날은 오후 먼저)
    topics_out.sort(
        key=lambda x: (x["dateKey"], 1 if x["session"] == "오후" else 0, x["id"]),
        reverse=True,
    )

    payload = {
        "updatedAt": datetime.now(KST).strftime("%Y-%m-%d %H:%M KST"),
        "sheetId": SHEET_ID,
        "sheetName": SHEET_NAME,
        "stats": {
            "total": len(topics_out),
            "completed": sum(1 for t in topics_out if "완료" in (t.get("status") or "")),
            "htmlReady": sum(1 for t in topics_out if t.get("htmlPath")),
            "audioReady": sum(1 for t in topics_out if t.get("audioPath")),
        },
        "topics": topics_out,
    }

    if dry_run:
        print(f"[DRY-RUN] topics.json 갱신 예정: 총 {len(topics_out)}건")
        print(json.dumps(payload["stats"], ensure_ascii=False, indent=2))
        return 0

    new_json = json.dumps(payload, ensure_ascii=False, indent=2) + "\n"
    prev_json = TOPICS_JSON_PATH.read_text(encoding="utf-8") if TOPICS_JSON_PATH.exists() else ""

    # 타임스탬프만 달라진 경우에는 불필요한 커밋 방지
    def strip_ts(raw: str) -> str:
        try:
            d = json.loads(raw)
            d.pop("updatedAt", None)
            return json.dumps(d, ensure_ascii=False, sort_keys=True)
        except Exception:
            return raw

    if strip_ts(new_json) != strip_ts(prev_json) or downloaded_html or downloaded_audio:
        TOPICS_JSON_PATH.write_text(new_json, encoding="utf-8")
        print(
            f"[완료] topics.json 갱신됨 "
            f"(HTML 신규 {downloaded_html}건, MP3 신규 {downloaded_audio}건, 총 {len(topics_out)}주제)"
        )
    else:
        print("[완료] 변경사항 없음 (topics.json 유지)")

    return 0


def main() -> int:
    parser = argparse.ArgumentParser(description="Google Sheets -> GitHub Pages 자동 동기화")
    parser.add_argument("--dry-run", action="store_true", help="다운로드/파일쓰기 없이 파싱 결과만 확인")
    parser.add_argument("--force", action="store_true", help="기존 로컬 파일이 있어도 다시 다운로드")
    args = parser.parse_args()
    try:
        return sync(dry_run=args.dry_run, force=args.force)
    except Exception as exc:
        print(f"[오류] 동기화 실패: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
