#!/usr/bin/env python3
"""
내과 데일리 스터디 — 클린 단일 마스터 템플릿 동기화 스크립트 (v16)

아키텍처 (땜질 CSS/JS 패치 100% 폐기):
1. Google Sheets('내과 데일리 스터디 진도표') 진도표 탭에서 전체 행(Rows 2~43+) 읽기
2. HTML(J열) / MP3(K열) Drive 링크에서 File ID 추출 및 다운로드 (원본 HTML은 topics_raw/에 보관)
3. 각 회차 HTML에서 기존 <style>, <script>, 중복 글자크기/다크모드 바, 깨진 드로어 100% 폐기
   -> 순수 콘텐츠 데이터만 추출:
      - 플래시카드 앞/뒷면/태그/출처
      - 요약 섹션(①~⑥) 본문 + data-sources 출처 정규화
      - 슬라이드 장별 제목/본문
      - 인포그래픽 SVG/이미지
4. 단일 마스터 템플릿(topic_master_template.html)으로 100% 동일하게 재렌더링 -> topics/*.html
5. topics.json 생성 (index_v13.html 안정 localStorage 키 호환)

사용법:
  python3 scripts/sync_from_sheet.py                  # 전체 동기화 + 단일 템플릿 재렌더링
  python3 scripts/sync_from_sheet.py --render-only    # topics_raw/ 캐시만 사용하여 재렌더링
  python3 scripts/sync_from_sheet.py --local-test DIR # 로컬 샘플 HTML 폴더 대상 파서/렌더러 검증
"""

from __future__ import annotations

import argparse
import csv
import html as html_lib
import io
import json
import os
import re
import sys
import unicodedata
import urllib.parse
import urllib.request
from datetime import datetime, timezone, timedelta
from pathlib import Path
from typing import Any, Optional

try:
    import requests
except ImportError:
    requests = None

try:
    from bs4 import BeautifulSoup, Tag
except ImportError:
    print("[오류] beautifulsoup4 패키지가 필요합니다. 다음 명령으로 설치하세요:")
    print("       pip3 install beautifulsoup4 requests")
    sys.exit(1)

# ─────────────────────────────────────────────
# 기본 설정
# ─────────────────────────────────────────────
DEFAULT_SHEET_ID = "1ziS7ebsZfED0uGJMblsHQ3BL87sZCwHvjT_MLfY6YaU"
DEFAULT_SHEET_NAME = "진도표"

SHEET_ID = os.environ.get("SHEET_ID", DEFAULT_SHEET_ID).strip() or DEFAULT_SHEET_ID
SHEET_NAME = os.environ.get("SHEET_NAME", DEFAULT_SHEET_NAME).strip() or DEFAULT_SHEET_NAME
SHEET_CSV_URL = os.environ.get("SHEET_CSV_URL", "").strip() or (
    f"https://docs.google.com/spreadsheets/d/{SHEET_ID}/gviz/tq"
    f"?tqx=out:csv&sheet={urllib.parse.quote(SHEET_NAME)}"
)

SCRIPT_DIR = Path(__file__).resolve().parent
REPO_ROOT = SCRIPT_DIR.parent if SCRIPT_DIR.name == "scripts" else SCRIPT_DIR
RAW_DIR = REPO_ROOT / "topics_raw"
TOPICS_DIR = REPO_ROOT / "topics"
AUDIO_DIR = REPO_ROOT / "audio"
TOPICS_JSON_PATH = REPO_ROOT / "topics.json"

KST = timezone(timedelta(hours=9))
USER_AGENT = (
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
    "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36"
)

FORBIDDEN_PHRASES = [
    "NotebookLM 유래",
    "NotebookLM 기반",
    "FCEM Depth",
    "FCEM 수준",
    "iPhone 13 최적화",
    "아이폰 13 최적화",
    "출처 제한",
    "원문 전용",
    "외부 검색 배제",
]

ALLOWED_CONTENT_TAGS = {
    "p", "div", "span", "ul", "ol", "li", "table", "thead", "tbody", "tfoot",
    "tr", "th", "td", "strong", "b", "em", "i", "u", "br", "code", "sup", "sub",
    "h3", "h4", "blockquote", "small"
}


# ─────────────────────────────────────────────
# 템플릿 탐색
# ─────────────────────────────────────────────
def find_master_template(explicit_path: Optional[str] = None) -> Path:
    candidates = []
    if explicit_path:
        candidates.append(Path(explicit_path))
    candidates.extend([
        REPO_ROOT / "topic_master_template.html",
        SCRIPT_DIR / "topic_master_template.html",
        Path.cwd() / "topic_master_template.html",
    ])
    for p in candidates:
        if p.exists():
            return p
    raise FileNotFoundError(
        "topic_master_template.html 파일을 찾을 수 없습니다. "
        "저장소 루트 또는 scripts/ 폴더에 배치하세요."
    )


# ─────────────────────────────────────────────
# 정규화 / 키 유틸
# ─────────────────────────────────────────────
def normalize_key_part(s: str) -> str:
    s = unicodedata.normalize("NFC", str(s or "")).lower()
    s = re.sub(r"\s+", "", s)
    s = re.sub(r"[^a-z0-9가-힣]", "", s)
    return s


def extract_date_key(date_str: str) -> str:
    m = re.search(r"(\d{4})[-./](\d{1,2})[-./](\d{1,2})", str(date_str or ""))
    if not m:
        return "00000000"
    return f"{m.group(1)}{int(m.group(2)):02d}{int(m.group(3)):02d}"


def extract_session(date_str: str) -> str:
    s = str(date_str or "")
    if "오후" in s or re.search(r"\bpm\b", s, re.I):
        return "오후"
    if "오전" in s or re.search(r"\bam\b", s, re.I):
        return "오전"
    return ""


def make_stable_key(date_str: str, title: str, row_num: int) -> str:
    dk = extract_date_key(date_str)
    sess = "pm" if extract_session(date_str) == "오후" else "am"
    nt = normalize_key_part(title)
    if dk != "00000000" and nt:
        return f"{dk}-{sess}|{nt}"
    if nt:
        return f"title|{nt}"
    return f"{dk}-{sess}-{row_num}"


def slugify_filename(date_str: str, title: str, file_id: str, ext: str, row_num: int) -> str:
    dk = extract_date_key(date_str)
    sess = "pm" if extract_session(date_str) == "오후" else "am"
    base = re.sub(r"[^a-zA-Z0-9가-힣]+", "_", str(title or "topic")).strip("_")[:42]
    short_id = (file_id or f"r{row_num}")[:6]
    return f"r{row_num:02d}_{dk}_{sess}_{base}_{short_id}.{ext}"


def extract_drive_id(text: str) -> Optional[str]:
    if not text:
        return None
    patterns = [
        r"/file/d/([a-zA-Z0-9_-]{20,})",
        r"/document/d/([a-zA-Z0-9_-]{20,})",
        r"[?&]id=([a-zA-Z0-9_-]{20,})",
        r"drive\.google\.com/open\?id=([a-zA-Z0-9_-]{20,})",
    ]
    for pat in patterns:
        m = re.search(pat, text)
        if m:
            return m.group(1)
    return None


def strip_forbidden(text: str) -> str:
    out = str(text or "")
    for phrase in FORBIDDEN_PHRASES:
        out = out.replace(phrase, "")
    return out


# ─────────────────────────────────────────────
# JS 배열/객체 리터럴 안전 파서 (순수 Python)
# ─────────────────────────────────────────────
def extract_balanced_bracket(text: str, start_idx: int, open_ch: str = "[", close_ch: str = "]") -> Optional[str]:
    if start_idx < 0 or start_idx >= len(text) or text[start_idx] != open_ch:
        return None
    depth = 0
    in_str = None
    escaped = False
    i = start_idx
    n = len(text)
    while i < n:
        ch = text[i]
        if in_str:
            if escaped:
                escaped = False
            elif ch == "\\":
                escaped = True
            elif ch == in_str:
                in_str = None
        else:
            if ch in ('"', "'", "`"):
                in_str = ch
            elif ch == "/" and i + 1 < n and text[i + 1] == "/":
                nl = text.find("\n", i + 2)
                if nl == -1:
                    break
                i = nl
            elif ch == "/" and i + 1 < n and text[i + 1] == "*":
                end = text.find("*/", i + 2)
                if end == -1:
                    break
                i = end + 1
            elif ch == open_ch:
                depth += 1
            elif ch == close_ch:
                depth -= 1
                if depth == 0:
                    return text[start_idx:i + 1]
        i += 1
    return None


def js_literal_to_json(js_str: str) -> Any:
    """JS 객체/배열 리터럴을 JSON으로 안전 변환 후 파싱."""
    if not js_str:
        return None
    # 1차: 표준 JSON으로 바로 시도
    try:
        return json.loads(js_str)
    except Exception:
        pass

    out: list[str] = []
    i = 0
    n = len(js_str)
    while i < n:
        ch = js_str[i]
        # 주석 제거
        if ch == "/" and i + 1 < n and js_str[i + 1] == "/":
            nl = js_str.find("\n", i + 2)
            i = n if nl == -1 else nl + 1
            continue
        if ch == "/" and i + 1 < n and js_str[i + 1] == "*":
            end = js_str.find("*/", i + 2)
            i = n if end == -1 else end + 2
            continue
        # 문자열 리터럴 (", ', `)
        if ch in ('"', "'", "`"):
            quote = ch
            i += 1
            buf: list[str] = []
            while i < n:
                c = js_str[i]
                if c == "\\" and i + 1 < n:
                    nxt = js_str[i + 1]
                    if nxt == "n":
                        buf.append("\\n")
                    elif nxt == "r":
                        buf.append("\\r")
                    elif nxt == "t":
                        buf.append("\\t")
                    elif nxt == "'":
                        buf.append("'")
                    elif nxt == '"':
                        buf.append('\\"')
                    elif nxt == "\\":
                        buf.append("\\\\")
                    elif nxt == "`":
                        buf.append("`")
                    elif nxt == "u" and i + 5 < n:
                        buf.append(js_str[i:i + 6])
                        i += 4
                    else:
                        buf.append(nxt)
                    i += 2
                    continue
                if c == quote:
                    i += 1
                    break
                if c == '"':
                    buf.append('\\"')
                elif c == "\n":
                    buf.append("\\n")
                elif c == "\r":
                    buf.append("\\r")
                elif c == "\t":
                    buf.append("\\t")
                else:
                    buf.append(c)
                i += 1
            out.append('"' + "".join(buf) + '"')
            continue
        # 따옴표 없는 객체 키 ({ key: 또는 , key:)
        if ch.isalpha() or ch in ("_", "$"):
            j = i
            while j < n and (js_str[j].isalnum() or js_str[j] in ("_", "$")):
                j += 1
            ident = js_str[i:j]
            k = j
            while k < n and js_str[k].isspace():
                k += 1
            if k < n and js_str[k] == ":":
                # 직전의 유효 문자가 { 또는 , 인 경우 키로 간주
                prev = ""
                for p in reversed(out):
                    ps = p.strip()
                    if ps:
                        prev = ps[-1]
                        break
                if prev in ("{", ","):
                    out.append(f'"{ident}"')
                    i = j
                    continue
            out.append(ident)
            i = j
            continue
        out.append(ch)
        i += 1

    cleaned = "".join(out)
    # 후행 쉼표 제거
    cleaned = re.sub(r",\s*([\]}])", r"\1", cleaned)
    return json.loads(cleaned)


# ─────────────────────────────────────────────
# 출처(data-sources) 정규화
# ─────────────────────────────────────────────
def normalize_sources_value(raw: Any) -> list[dict[str, str]]:
    if not raw:
        return []
    items: list[dict[str, str]] = []
    data = raw
    if isinstance(raw, str):
        s = raw.strip()
        if not s:
            return []
        if s.startswith("[") or s.startswith("{"):
            try:
                data = json.loads(s)
            except Exception:
                try:
                    data = json.loads(html_lib.unescape(s))
                except Exception:
                    data = [p.strip() for p in re.split(r"[|;\n]+", s) if p.strip()]
        else:
            data = [p.strip() for p in re.split(r"[|;\n]+", s) if p.strip()]

    if isinstance(data, dict):
        data = [data]

    if isinstance(data, list):
        for el in data:
            if isinstance(el, str):
                txt = strip_forbidden(el).strip()
                if txt:
                    items.append({"src": txt, "loc": "", "quote": ""})
            elif isinstance(el, dict):
                src = str(el.get("src") or el.get("title") or el.get("name") or el.get("source") or "").strip()
                loc = str(el.get("loc") or el.get("file") or el.get("type") or el.get("page") or "").strip()
                quote = str(el.get("quote") or el.get("excerpt") or el.get("text") or "").strip()
                src = strip_forbidden(src)
                loc = strip_forbidden(loc)
                quote = strip_forbidden(quote)
                if src or quote:
                    items.append({"src": src, "loc": loc, "quote": quote})
    # 중복 제거
    seen = set()
    uniq = []
    for it in items:
        key = (it["src"], it["loc"], it["quote"][:80])
        if key not in seen:
            seen.add(key)
            uniq.append(it)
    return uniq


# ─────────────────────────────────────────────
# 본문 HTML 안전 정제 (기존 스타일/스크립트/버튼 제거)
# ─────────────────────────────────────────────
def clean_inner_html(node: Tag | str) -> str:
    if isinstance(node, str):
        frag = BeautifulSoup(node, "html.parser")
    else:
        frag = BeautifulSoup(str(node), "html.parser")

    # 위험/불필요 태그 완전 제거
    for bad in frag.find_all(["script", "style", "link", "meta", "button", "input", "select", "textarea", "svg", "noscript"]):
        bad.decompose()

    # 허용 태그만 남기고 속성 정제
    for tag in list(frag.find_all(True)):
        if tag.name not in ALLOWED_CONTENT_TAGS:
            tag.unwrap()
            continue
        keep_attrs = {}
        if tag.name in ("th", "td"):
            for a in ("colspan", "rowspan"):
                if tag.has_attr(a):
                    keep_attrs[a] = tag[a]
        tag.attrs = keep_attrs

    out = frag.decode_contents().strip()
    out = strip_forbidden(out)
    # 과도한 빈 태그/공백 정리
    out = re.sub(r"\n{3,}", "\n\n", out)
    return out


def clean_title_text(raw: str) -> str:
    t = re.sub(r"\s+", " ", strip_forbidden(raw)).strip()
    # 앞뒤 화살표/아코디언 장식 제거
    t = re.sub(r"^[▸▾▶▼•·\-\s]+", "", t)
    t = re.sub(r"[▸▾▶▼\s]+$", "", t)
    return t.strip()


# ─────────────────────────────────────────────
# 범용 콘텐츠 추출기 (Row 37~43+ 전 양식 대응)
# ─────────────────────────────────────────────
def extract_cards(soup: BeautifulSoup, scripts_text: list[str]) -> list[dict[str, Any]]:
    cards: list[dict[str, Any]] = []

    # 1) <script type="application/json"> (Row 41, 43 등)
    for sc in soup.find_all("script", attrs={"type": re.compile("json", re.I)}):
        raw = (sc.string or "").strip()
        if not raw.startswith("["):
            continue
        try:
            arr = json.loads(raw)
        except Exception:
            continue
        if isinstance(arr, list) and arr and isinstance(arr[0], dict) and ("q" in arr[0] or "question" in arr[0]):
            for item in arr:
                q = str(item.get("q") or item.get("question") or "").strip()
                a = str(item.get("a") or item.get("answer") or "").strip()
                tag = str(item.get("label") or item.get("tag") or "").strip()
                sub = str(item.get("sub") or item.get("meta") or item.get("note") or "").strip()
                srcs = normalize_sources_value(item.get("sources"))
                if q or a:
                    cards.append({
                        "tag": clean_title_text(tag),
                        "q": strip_forbidden(BeautifulSoup(q, "html.parser").get_text(" ", strip=True)),
                        "qHtml": clean_inner_html(q),
                        "a": strip_forbidden(BeautifulSoup(a, "html.parser").get_text(" ", strip=True)),
                        "aHtml": clean_inner_html(a),
                        "sub": strip_forbidden(sub),
                        "sources": srcs,
                    })
            if cards:
                return cards

    # 2) JS 변수 배열 (Row 38 cards, Row 40 cardsData, 등)
    var_pat = re.compile(
        r"(?:const|let|var)\s+(cardsData|cards|flashcards|fcData|CARDS)\s*=\s*\["
    )
    for txt in scripts_text:
        m = var_pat.search(txt)
        if not m:
            continue
        arr_str = extract_balanced_bracket(txt, m.end() - 1, "[", "]")
        if not arr_str:
            continue
        try:
            arr = js_literal_to_json(arr_str)
        except Exception:
            continue
        if isinstance(arr, list) and arr and isinstance(arr[0], dict):
            for item in arr:
                q = str(item.get("q") or item.get("question") or item.get("front") or "").strip()
                a = str(item.get("a") or item.get("answer") or item.get("back") or "").strip()
                tag = str(item.get("label") or item.get("tag") or "").strip()
                sub = str(item.get("sub") or item.get("meta") or item.get("cite") or item.get("source") or "").strip()
                srcs = normalize_sources_value(item.get("sources"))
                if q or a:
                    cards.append({
                        "tag": clean_title_text(tag),
                        "q": strip_forbidden(BeautifulSoup(q, "html.parser").get_text(" ", strip=True)),
                        "qHtml": clean_inner_html(q),
                        "a": strip_forbidden(BeautifulSoup(a, "html.parser").get_text(" ", strip=True)),
                        "aHtml": clean_inner_html(a),
                        "sub": strip_forbidden(sub),
                        "sources": srcs,
                    })
            if cards:
                return cards

    # 3) 정적 DOM 플래시카드 (Row 37, 39 등)
    tc = soup.find(id="tab-cards") or soup
    dom_cards = tc.select(".flashcard, .fc-card, .card-item")
    for el in dom_cards:
        q_el = el.select_one(".card-q, .card-question, .fc-q, .front-q, .q-text")
        a_el = el.select_one(".card-a, .card-answer, .fc-a, .back-a, .a-text")
        tag_el = el.select_one(".card-front .chip, .card-tag, .fc-tag, .tag")
        sub_el = el.select_one(".card-sub, .card-ref, .fc-ref, .answer-note, .card-note")
        src_el = el if el.has_attr("data-sources") else el.find(attrs={"data-sources": True})

        q_html = clean_inner_html(q_el) if q_el else ""
        a_html = clean_inner_html(a_el) if a_el else ""
        if not q_html and not a_html:
            # 폴백: card-front / card-back 전체에서 추출
            f_el = el.select_one(".card-front, .fc-front")
            b_el = el.select_one(".card-back, .fc-back")
            if f_el:
                q_html = clean_inner_html(f_el)
            if b_el:
                a_html = clean_inner_html(b_el)
        if not q_html and not a_html:
            continue

        q_text = BeautifulSoup(q_html, "html.parser").get_text(" ", strip=True)
        a_text = BeautifulSoup(a_html, "html.parser").get_text(" ", strip=True)
        if not q_text and not a_text:
            continue
        tag_text = clean_title_text(tag_el.get_text(" ", strip=True)) if tag_el else ""
        sub_text = strip_forbidden(sub_el.get_text(" ", strip=True)) if sub_el else ""
        srcs = normalize_sources_value(src_el.get("data-sources")) if src_el else []
        cards.append({
            "tag": tag_text,
            "q": q_text,
            "qHtml": q_html,
            "a": a_text,
            "aHtml": a_html,
            "sub": sub_text,
            "sources": srcs,
        })

    return cards


def extract_summary(soup: BeautifulSoup) -> tuple[list[dict[str, Any]], list[dict[str, str]]]:
    sections: list[dict[str, Any]] = []
    all_sources: list[dict[str, str]] = []
    ts = soup.find(id="tab-summary") or soup.find(id="summary")
    if not ts:
        return sections, all_sources

    # 1) <details> 아코디언 (Row 37, 39, 41, 43 등)
    details_list = ts.find_all("details")
    if details_list:
        for idx, det in enumerate(details_list, 1):
            sum_el = det.find("summary")
            title = clean_title_text(sum_el.get_text(" ", strip=True)) if sum_el else f"섹션 {idx}"
            clone = BeautifulSoup(str(det), "html.parser")
            c_det = clone.find("details")
            if c_det:
                cs = c_det.find("summary")
                if cs:
                    cs.decompose()
            # 섹션 내 모든 data-sources 수집
            sec_srcs: list[dict[str, str]] = []
            for snode in det.find_all(attrs={"data-sources": True}):
                sec_srcs.extend(normalize_sources_value(snode.get("data-sources")))
            if det.has_attr("data-sources"):
                sec_srcs.extend(normalize_sources_value(det.get("data-sources")))
            # 중복 제거
            seen = set()
            uniq_srcs = []
            for s in sec_srcs:
                k = (s["src"], s["loc"], s["quote"][:80])
                if k not in seen:
                    seen.add(k)
                    uniq_srcs.append(s)
            all_sources.extend(uniq_srcs)

            body_html = clean_inner_html(c_det if c_det else clone)
            if body_html:
                sections.append({
                    "title": title,
                    "bodyHtml": body_html,
                    "sources": uniq_srcs,
                })
        return sections, all_sources

    # 2) .acc-item 커스텀 아코디언 (Row 38, 40, 42 등)
    acc_items = ts.select(".acc-item, .accordion-item")
    if acc_items:
        for idx, item in enumerate(acc_items, 1):
            head_el = item.select_one(".acc-head, .accordion-header, h2, h3")
            body_el = item.select_one(".acc-body, .accordion-body")
            title = clean_title_text(head_el.get_text(" ", strip=True)) if head_el else f"섹션 {idx}"
            sec_srcs: list[dict[str, str]] = []
            for snode in item.find_all(attrs={"data-sources": True}):
                sec_srcs.extend(normalize_sources_value(snode.get("data-sources")))
            if item.has_attr("data-sources"):
                sec_srcs.extend(normalize_sources_value(item.get("data-sources")))
            seen = set()
            uniq_srcs = []
            for s in sec_srcs:
                k = (s["src"], s["loc"], s["quote"][:80])
                if k not in seen:
                    seen.add(k)
                    uniq_srcs.append(s)
            all_sources.extend(uniq_srcs)

            body_html = clean_inner_html(body_el if body_el else item)
            if body_html:
                sections.append({
                    "title": title,
                    "bodyHtml": body_html,
                    "sources": uniq_srcs,
                })
        return sections, all_sources

    # 3) 폴백: #tab-summary 전체를 단일 섹션으로
    sec_srcs = []
    for snode in ts.find_all(attrs={"data-sources": True}):
        sec_srcs.extend(normalize_sources_value(snode.get("data-sources")))
    all_sources.extend(sec_srcs)
    body_html = clean_inner_html(ts)
    if body_html:
        sections.append({"title": "요약 정리", "bodyHtml": body_html, "sources": sec_srcs})
    return sections, all_sources


def extract_slides(soup: BeautifulSoup, scripts_text: list[str]) -> list[dict[str, str]]:
    slides: list[dict[str, str]] = []

    # 1) JS 변수 배열 (Row 38 slides, Row 40 slidesData, 등)
    var_pat = re.compile(
        r"(?:const|let|var)\s+(slidesData|slides|SLIDES|slideData)\s*=\s*\["
    )
    for txt in scripts_text:
        m = var_pat.search(txt)
        if not m:
            continue
        arr_str = extract_balanced_bracket(txt, m.end() - 1, "[", "]")
        if not arr_str:
            continue
        try:
            arr = js_literal_to_json(arr_str)
        except Exception:
            continue
        if isinstance(arr, list) and arr and isinstance(arr[0], dict):
            total = len(arr)
            for idx, item in enumerate(arr, 1):
                kicker = str(item.get("kicker") or item.get("k") or item.get("num") or f"SLIDE {idx} / {total}").strip()
                title = str(item.get("title") or item.get("t") or "").strip()
                body = item.get("body") or item.get("b") or item.get("content") or ""
                if isinstance(body, list):
                    body = "<ul>" + "".join(f"<li>{x}</li>" for x in body) + "</ul>"
                slides.append({
                    "kicker": clean_title_text(kicker),
                    "title": clean_title_text(title),
                    "bodyHtml": clean_inner_html(str(body)),
                })
            if slides:
                return slides

    # 2) 정적 DOM 슬라이드 (Row 37, 39, 41, 43 등)
    tsl = soup.find(id="tab-slides") or soup
    dom_slides = tsl.select(".slide-card, .slide-item")
    total = len(dom_slides)
    for idx, el in enumerate(dom_slides, 1):
        k_el = el.select_one(".slide-kicker, .sl-num, .slide-num, .kicker")
        t_el = el.select_one(".slide-title, h2, h3")
        kicker = clean_title_text(k_el.get_text(" ", strip=True)) if k_el else f"SLIDE {idx} / {total}"
        title = clean_title_text(t_el.get_text(" ", strip=True)) if t_el else f"슬라이드 {idx}"
        clone = BeautifulSoup(str(el), "html.parser")
        for rm in clone.select(".slide-kicker, .sl-num, .slide-num, .kicker, .slide-title, h2, h3"):
            rm.decompose()
        body_html = clean_inner_html(clone)
        slides.append({
            "kicker": kicker,
            "title": title,
            "bodyHtml": body_html,
        })
    return slides


def extract_infographics(soup: BeautifulSoup) -> list[dict[str, str]]:
    infos: list[dict[str, str]] = []
    ti = (
        soup.find(id="tab-infographic")
        or soup.find(id="tab-info")
        or soup.find(id="infographic")
    )
    scope = ti if ti else soup

    for idx, svg in enumerate(scope.find_all("svg"), 1):
        raw_svg = str(svg)
        # 작은 UI 아이콘(달/해/화살표 등) 배제
        if len(raw_svg) < 180:
            continue
        # viewBox 확인 & 반응형 스케일링
        if not svg.has_attr("viewBox") and not svg.has_attr("viewbox"):
            w = re.sub(r"[^\d.]", "", str(svg.get("width", "")))
            h = re.sub(r"[^\d.]", "", str(svg.get("height", "")))
            if w and h:
                svg["viewBox"] = f"0 0 {w} {h}"
        svg["style"] = "width:100%;height:auto;max-width:100%;display:block;"

        # 가까운 카드 제목/캡션 추출
        parent_card = svg.find_parent(["div", "figure", "section"])
        title = ""
        caption = ""
        if parent_card:
            h_el = parent_card.find(["h2", "h3", "h4"])
            if h_el:
                title = clean_title_text(h_el.get_text(" ", strip=True))
            cap_el = parent_card.find(["figcaption", "p"])
            if cap_el:
                caption = strip_forbidden(cap_el.get_text(" ", strip=True))
        if not title:
            title = f"인포그래픽 {idx}"

        infos.append({
            "title": title,
            "html": str(svg),
            "caption": caption[:240],
        })

    # 인포그래픽 탭 내 <img>도 수집
    if ti:
        for idx, img in enumerate(ti.find_all("img"), 1):
            src = img.get("src", "")
            if not src:
                continue
            alt = clean_title_text(img.get("alt", "") or f"이미지 {idx}")
            infos.append({
                "title": alt,
                "html": f'<img src="{html_lib.escape(src)}" alt="{html_lib.escape(alt)}" />',
                "caption": "",
            })

    return infos


def extract_topic_data(html_text: str, meta: dict[str, Any]) -> dict[str, Any]:
    soup = BeautifulSoup(html_text, "html.parser")
    scripts_text = [s.string for s in soup.find_all("script") if s.string and len(s.string.strip()) > 30]

    # 제목/부제/종별 배지 추출
    title = meta.get("title") or ""
    if not title:
        h1 = soup.find("h1")
        if h1:
            title = clean_title_text(h1.get_text(" ", strip=True))
        elif soup.title and soup.title.string:
            title = clean_title_text(re.split(r"[|—–\-]\s*내과", soup.title.string)[0])

    subtitle = ""
    sub_el = soup.select_one("header p, .hero p, .subtitle, .hero-sub, .doc-sub")
    if sub_el:
        subtitle = strip_forbidden(sub_el.get_text(" ", strip=True))[:220]

    species = meta.get("species") or ""
    if not species:
        raw_top = title + " " + subtitle
        if "개·고양이 공통" in raw_top or ("개" in raw_top and "고양이" in raw_top):
            species = "개·고양이 공통"
        elif "고양이 전용" in raw_top or "(Feline)" in raw_top or "Feline" in raw_top:
            species = "고양이 전용"
        elif "개 전용" in raw_top or "(Canine)" in raw_top or "Canine" in raw_top:
            species = "개 전용"

    cards = extract_cards(soup, scripts_text)
    summary, all_sources = extract_summary(soup)
    slides = extract_slides(soup, scripts_text)
    infographics = extract_infographics(soup)

    return {
        "title": title or "내과 데일리 스터디",
        "subtitle": subtitle or meta.get("references") or "",
        "date": meta.get("date") or "",
        "session": meta.get("session") or extract_session(meta.get("date") or ""),
        "system": meta.get("system") or "",
        "species": species,
        "rowNum": meta.get("rowNum"),
        "references": meta.get("references") or "",
        "cards": cards,
        "summary": summary,
        "slides": slides,
        "infographics": infographics,
        "sources": all_sources,
    }


def render_with_master(template_html: str, topic_data: dict[str, Any]) -> str:
    safe_json = json.dumps(topic_data, ensure_ascii=False).replace("</", "<\\/")
    title_esc = html_lib.escape(topic_data.get("title") or "내과 데일리 스터디")
    out = template_html.replace("__TOPIC_TITLE__", title_esc)
    marker = re.compile(r"/\*__TOPIC_DATA_JSON__\*/\s*\{.*?\};", re.S)
    m = marker.search(out)
    if m:
        out = out[:m.start()] + safe_json + ";" + out[m.end():]
    else:
        raise ValueError("topic_master_template.html에 /*__TOPIC_DATA_JSON__*/ 마커가 없습니다.")
    return out


# ─────────────────────────────────────────────
# 네트워크 / Drive 다운로드
# ─────────────────────────────────────────────
def http_get_bytes(url: str, timeout: int = 30) -> bytes:
    if requests is not None:
        r = requests.get(url, headers={"User-Agent": USER_AGENT}, timeout=timeout, allow_redirects=True)
        r.raise_for_status()
        return r.content
    req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT})
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        return resp.read()


def download_drive_file(file_id: str, dest: Path, expected_kind: str = "html") -> bool:
    dest.parent.mkdir(parents=True, exist_ok=True)
    urls = [
        f"https://drive.usercontent.google.com/download?id={file_id}&export=download&confirm=t",
        f"https://drive.google.com/uc?export=download&id={file_id}&confirm=t",
    ]
    for url in urls:
        try:
            data = http_get_bytes(url, timeout=45)
            if not data:
                continue
            if expected_kind == "html":
                head = data[:600].decode("utf-8", errors="ignore").lower()
                if "<!doctype html" not in head and "<html" not in head and "<section" not in head:
                    continue
            dest.write_bytes(data)
            return True
        except Exception as e:
            print(f"    [재시도] {file_id} 다운로드 실패: {e}")
    return False


def fetch_sheet_rows(url: str) -> list[list[str]]:
    raw = http_get_bytes(url, timeout=30).decode("utf-8", errors="replace")
    return list(csv.reader(io.StringIO(raw)))


# ─────────────────────────────────────────────
# 로컬 샘플 테스트 모드
# ─────────────────────────────────────────────
def run_local_test(test_dir: Path, out_dir: Path, template_path: Path) -> int:
    template_html = template_path.read_text(encoding="utf-8")
    out_dir.mkdir(parents=True, exist_ok=True)
    files = sorted(test_dir.glob("*.html"))
    print(f"=== 로컬 테스트: {len(files)}개 파일 -> {out_dir} ===")
    ok_count = 0
    for f in files:
        raw_html = f.read_text(encoding="utf-8", errors="ignore")
        data = extract_topic_data(raw_html, {"title": "", "date": "", "system": ""})
        rendered = render_with_master(template_html, data)
        out_path = out_dir / f"unified_{f.name}"
        out_path.write_text(rendered, encoding="utf-8")

        # 자동 검증
        dup_controls = len(re.findall(r"90%\s*</button>.*?100%\s*</button>", rendered, re.S))
        has_fixed_4tab = "grid-template-columns: repeat(4, minmax(0, 1fr));" in rendered
        status = "OK" if (len(data["cards"]) > 0 and dup_controls == 0 and has_fixed_4tab) else "WARN"
        if status == "OK":
            ok_count += 1
        print(
            f"[{status}] {f.name:28s} | cards={len(data['cards']):2d} | "
            f"summary={len(data['summary']):2d} | slides={len(data['slides']):2d} | "
            f"svgs={len(data['infographics']):2d} | sources={len(data['sources']):2d} | "
            f"dup_ctrl={dup_controls} | 4tab={has_fixed_4tab}"
        )
    print(f"완료: {ok_count}/{len(files)} OK")
    return 0


# ─────────────────────────────────────────────
# 메인 동기화 실행
# ─────────────────────────────────────────────
def sync(args: argparse.Namespace) -> int:
    template_path = find_master_template(args.template)
    template_html = template_path.read_text(encoding="utf-8")
    print(f"[템플릿] {template_path}")

    RAW_DIR.mkdir(parents=True, exist_ok=True)
    TOPICS_DIR.mkdir(parents=True, exist_ok=True)
    AUDIO_DIR.mkdir(parents=True, exist_ok=True)

    rows = fetch_sheet_rows(SHEET_CSV_URL)
    if len(rows) < 2:
        print("[오류] 진도표 데이터가 비어 있습니다.")
        return 1

    topics_out: list[dict[str, Any]] = []
    warn_rows: list[str] = []

    for row_num, row in enumerate(rows[1:], start=2):
        def col(i: int) -> str:
            return row[i].strip() if i < len(row) else ""

        date_str = col(0)
        system = col(1)
        title = col(2)
        refs = col(3)
        status = col(8)
        html_cell = col(9)
        audio_cell = col(10)

        if not title:
            continue

        html_id = extract_drive_id(html_cell)
        audio_id = extract_drive_id(audio_cell)
        session = extract_session(date_str)
        stable_key = make_stable_key(date_str, title, row_num)

        html_rel: Optional[str] = None
        audio_rel: Optional[str] = None
        audio_dur = ""
        m_dur = re.search(r"\((\d{1,2}:\d{2})", audio_cell)
        if m_dur:
            audio_dur = m_dur.group(1)

        card_cnt = slide_cnt = sum_cnt = svg_cnt = src_cnt = 0

        # HTML 다운로드 + 단일 마스터 템플릿 재렌더링
        if html_id:
            fname = slugify_filename(date_str, title, html_id, "html", row_num)
            raw_path = RAW_DIR / fname
            out_path = TOPICS_DIR / fname

            need_dl = (not raw_path.exists() or args.force) and (not args.render_only) and (not args.no_download)
            if need_dl and not args.dry_run:
                print(f"  [HTML 다운로드] Row {row_num}: {title}")
                download_drive_file(html_id, raw_path, "html")

            if raw_path.exists() and not args.dry_run:
                raw_html = raw_path.read_text(encoding="utf-8", errors="ignore")
                data = extract_topic_data(raw_html, {
                    "title": title,
                    "date": date_str,
                    "session": session,
                    "system": system,
                    "references": refs,
                    "rowNum": row_num,
                })
                rendered = render_with_master(template_html, data)
                out_path.write_text(rendered, encoding="utf-8")

                card_cnt = len(data["cards"])
                sum_cnt = len(data["summary"])
                slide_cnt = len(data["slides"])
                svg_cnt = len(data["infographics"])
                src_cnt = len(data["sources"])
                html_rel = f"./topics/{fname}"

                tag = "OK" if (card_cnt > 0 or sum_cnt > 0 or slide_cnt > 0) else "FALLBACK"
                if tag != "OK":
                    warn_rows.append(f"Row {row_num} ({title})")
                print(
                    f"  [{tag}] Row {row_num:02d} | {title[:32]:32s} | "
                    f"cards={card_cnt:2d} sum={sum_cnt:2d} sl={slide_cnt:2d} svg={svg_cnt} src={src_cnt}"
                )

        # MP3 다운로드
        if audio_id:
            afname = slugify_filename(date_str, title, audio_id, "mp3", row_num)
            apath = AUDIO_DIR / afname
            if (not apath.exists() or args.force) and (not args.render_only) and (not args.no_download) and (not args.dry_run):
                print(f"  [MP3 다운로드] Row {row_num}: {title}")
                download_drive_file(audio_id, apath, "audio")
            if apath.exists():
                audio_rel = f"./audio/{afname}"

        topics_out.append({
            "id": f"{extract_date_key(date_str)}-{'pm' if session == '오후' else 'am'}-{row_num}",
            "stableKey": stable_key,
            "rowNum": row_num,
            "date": date_str,
            "session": session,
            "system": system,
            "title": title,
            "originalTitle": title,
            "references": refs,
            "status": status,
            "htmlPath": html_rel,
            "audioPath": audio_rel,
            "audioDuration": audio_dur,
            "cardCount": card_cnt,
            "summaryCount": sum_cnt,
            "slideCount": slide_cnt,
            "svgCount": svg_cnt,
        })

    if not args.dry_run:
        payload = {
            "updatedAt": datetime.now(KST).strftime("%Y-%m-%d %H:%M KST"),
            "templateVersion": "v13-master",
            "topics": topics_out,
        }
        TOPICS_JSON_PATH.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"\n[완료] topics.json 저장 ({len(topics_out)}개 주제)")
        if warn_rows:
            print("[주의] 파싱 확인 필요 행:", ", ".join(warn_rows))
    return 0


def main() -> int:
    ap = argparse.ArgumentParser(description="내과 데일리 스터디 v16 클린 동기화")
    ap.add_argument("--template", default=None, help="topic_master_template.html 경로")
    ap.add_argument("--render-only", action="store_true", help="topics_raw/ 캐시로만 재렌더링")
    ap.add_argument("--no-download", action="store_true", help="신규 다운로드 생략")
    ap.add_argument("--force", action="store_true", help="기존 파일 강제 재다운로드")
    ap.add_argument("--dry-run", action="store_true", help="실제 쓰기 없이 확인만")
    ap.add_argument("--local-test", default=None, help="로컬 샘플 HTML 폴더 테스트")
    ap.add_argument("--out-dir", default="/tmp/vh_test_out", help="로컬 테스트 출력 폴더")
    args = ap.parse_args()

    if args.local_test:
        tpl = find_master_template(args.template)
        return run_local_test(Path(args.local_test), Path(args.out_dir), tpl)
    return sync(args)


if __name__ == "__main__":
    raise SystemExit(main())
