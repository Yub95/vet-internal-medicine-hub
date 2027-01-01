#!/usr/bin/env python3
"""
내과 데일리 스터디 — 클린 단일 마스터 템플릿 동기화·발췌 추출기 (v17)

원칙: 기존 땜질 코드 완전 폐기, 처음부터 깔끔하게 재작성.
핵심 기능:
1. Google Sheets('내과 데일리 스터디 진도표') 진도표 탭 전체 행(Rows 2~43+) 읽기
2. HTML(J열) / MP3(K열) Drive 링크에서 File ID 추출 및 다운로드 (원본 HTML은 topics_raw/ 캐시)
3. 각 회차 HTML에서 기존 <style>/<script>/중복 바/깨진 드로어를 100% 폐기하고
   순수 콘텐츠 + 정규화된 출처·발췌 구조({"source", "loc", "excerpt"})만 추출
   - data-sources JSON ({src, loc, quote}, {title, file, excerpt}, {name, type, quote})
   - data-sources 문자열 배열 / 파이프(|) 구분 문자열
   - 요약 섹션 내 실제 <blockquote> 원문 인용구 (있을 경우 그대로 수집)
   - 절대 원문 추정/창작 금지 (발췌가 없는 기존 회차는 excerpt="" 로 유지 -> UI에서 미수록 안내 표시)
4. topic_master_template_v2.html 단일 마스터 템플릿으로 100% 동일하게 재렌더링 -> topics/*.html
5. topics.json 갱신 (index_v13.html 안정 localStorage 키 호환)

사용법:
  python3 scripts/sync_from_sheet.py                  # 전체 동기화 + 단일 템플릿 재렌더링
  python3 scripts/sync_from_sheet.py --render-only    # topics_raw/ 캐시만 사용하여 재렌더링
  python3 scripts/sync_from_sheet.py --local-test DIR # 로컬 샘플 HTML 대상 파서/렌더러 검증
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
    print("[오류] beautifulsoup4 패키지가 필요합니다: pip3 install beautifulsoup4 requests")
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
    candidates: list[Path] = []
    if explicit_path:
        candidates.append(Path(explicit_path))
    for name in ("topic_master_template_v2.html", "topic_master_template.html"):
        candidates.extend([
            REPO_ROOT / name,
            SCRIPT_DIR / name,
            Path.cwd() / name,
        ])
    for p in candidates:
        if p.exists():
            return p
    raise FileNotFoundError(
        "topic_master_template_v2.html(또는 topic_master_template.html)을 찾을 수 없습니다."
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
    for pat in (
        r"/file/d/([a-zA-Z0-9_-]{20,})",
        r"/document/d/([a-zA-Z0-9_-]{20,})",
        r"[?&]id=([a-zA-Z0-9_-]{20,})",
        r"drive\.google\.com/open\?id=([a-zA-Z0-9_-]{20,})",
    ):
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
# JS 리터럴 안전 파서 (순수 Python)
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
    if not js_str:
        return None
    try:
        return json.loads(js_str)
    except Exception:
        pass

    out: list[str] = []
    i = 0
    n = len(js_str)
    while i < n:
        ch = js_str[i]
        if ch == "/" and i + 1 < n and js_str[i + 1] == "/":
            nl = js_str.find("\n", i + 2)
            i = n if nl == -1 else nl + 1
            continue
        if ch == "/" and i + 1 < n and js_str[i + 1] == "*":
            end = js_str.find("*/", i + 2)
            i = n if end == -1 else end + 2
            continue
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
        if ch.isalpha() or ch in ("_", "$"):
            j = i
            while j < n and (js_str[j].isalnum() or js_str[j] in ("_", "$")):
                j += 1
            ident = js_str[i:j]
            k = j
            while k < n and js_str[k].isspace():
                k += 1
            if k < n and js_str[k] == ":":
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

    cleaned = re.sub(r",\s*([\]}])", r"\1", "".join(out))
    return json.loads(cleaned)


# ─────────────────────────────────────────────
# 출처 + 원문 발췌 정규화: {"source", "loc", "excerpt"}
# (절대 발췌문을 추정/생성하지 않음)
# ─────────────────────────────────────────────
def normalize_sources_value(raw: Any) -> list[dict[str, str]]:
    if not raw:
        return []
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

    items: list[dict[str, str]] = []
    if isinstance(data, list):
        for el in data:
            if isinstance(el, str):
                txt = strip_forbidden(el).strip()
                if not txt:
                    continue
                # "출처명 · 파일명/페이지" 형태 분리 시도 (발췌문으로 오인하지 않도록 주의)
                items.append({"source": txt, "loc": "", "excerpt": ""})
            elif isinstance(el, dict):
                source = str(
                    el.get("source") or el.get("src") or el.get("title") or el.get("name") or ""
                ).strip()
                loc = str(
                    el.get("loc") or el.get("file") or el.get("type") or el.get("page") or el.get("note") or ""
                ).strip()
                excerpt = str(
                    el.get("excerpt") or el.get("quote") or el.get("text") or el.get("snippet") or ""
                ).strip()
                source = strip_forbidden(source)
                loc = strip_forbidden(loc)
                excerpt = strip_forbidden(excerpt)
                if source or excerpt:
                    items.append({"source": source, "loc": loc, "excerpt": excerpt})

    return dedupe_sources(items)


def dedupe_sources(items: list[dict[str, str]]) -> list[dict[str, str]]:
    """중복 출처 제거 — 같은 source라도 excerpt가 있는 항목을 우선 유지."""
    merged: dict[tuple[str, str], dict[str, str]] = {}
    order: list[tuple[str, str]] = []
    for it in items:
        src = (it.get("source") or "").strip()
        loc = (it.get("loc") or "").strip()
        ex = (it.get("excerpt") or "").strip()
        if not src and not ex:
            continue
        key = (src.lower(), ex[:90].lower())
        if key not in merged:
            merged[key] = {"source": src, "loc": loc, "excerpt": ex}
            order.append(key)
        elif not merged[key]["loc"] and loc:
            merged[key]["loc"] = loc
    return [merged[k] for k in order]


def extract_blockquotes_as_sources(node: Tag) -> list[dict[str, str]]:
    """요약 섹션 안에 실제 <blockquote>가 있을 경우 원문 발췌로 수집."""
    out: list[dict[str, str]] = []
    for bq in node.find_all("blockquote"):
        text = strip_forbidden(bq.get_text(" ", strip=True)).strip()
        if len(text) < 20:
            continue
        # 직전 형제 요소에서 출처명 힌트 확인
        cite_el = bq.find("cite")
        src = strip_forbidden(cite_el.get_text(" ", strip=True)) if cite_el else ""
        if not src:
            prev = bq.find_previous_sibling(["p", "div", "h4", "strong"])
            if prev:
                ptxt = strip_forbidden(prev.get_text(" ", strip=True)).strip()
                if 3 <= len(ptxt) <= 120:
                    src = ptxt
        out.append({"source": src or "본문 원문 인용", "loc": "인용", "excerpt": text})
    return out


# ─────────────────────────────────────────────
# 본문 HTML 안전 정제
# ─────────────────────────────────────────────
def clean_inner_html(node: Tag | str) -> str:
    frag = BeautifulSoup(node if isinstance(node, str) else str(node), "html.parser")
    for bad in frag.find_all(["script", "style", "link", "meta", "button", "input", "select", "textarea", "svg", "noscript"]):
        bad.decompose()
    for tag in list(frag.find_all(True)):
        if tag.name not in ALLOWED_CONTENT_TAGS:
            tag.unwrap()
            continue
        keep = {}
        if tag.name in ("th", "td"):
            for a in ("colspan", "rowspan"):
                if tag.has_attr(a):
                    keep[a] = tag[a]
        tag.attrs = keep
    out = strip_forbidden(frag.decode_contents().strip())
    out = re.sub(r"\n{3,}", "\n\n", out)
    return out


def clean_title_text(raw: str) -> str:
    t = re.sub(r"\s+", " ", strip_forbidden(raw)).strip()
    t = re.sub(r"^[▸▾▶▼•·\-\s]+", "", t)
    t = re.sub(r"[▸▾▶▼\s]+$", "", t)
    return t.strip()


# ─────────────────────────────────────────────
# 콘텐츠 추출기 (카드 / 요약 / 슬라이드 / 인포그래픽)
# ─────────────────────────────────────────────
def extract_cards(soup: BeautifulSoup, scripts_text: list[str]) -> list[dict[str, Any]]:
    cards: list[dict[str, Any]] = []

    # 1) <script type="application/json">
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

    # 2) JS 변수 배열
    var_pat = re.compile(r"(?:const|let|var)\s+(cardsData|cards|flashcards|fcData|CARDS)\s*=\s*\[")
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

    # 3) 정적 DOM 플래시카드
    tc = soup.find(id="tab-cards") or soup
    for el in tc.select(".flashcard, .fc-card, .card-item"):
        q_el = el.select_one(".card-q, .card-question, .fc-q, .front-q, .q-text")
        a_el = el.select_one(".card-a, .card-answer, .fc-a, .back-a, .a-text")
        tag_el = el.select_one(".card-front .chip, .card-tag, .fc-tag, .tag")
        sub_el = el.select_one(".card-sub, .card-ref, .fc-ref, .answer-note, .card-note")

        # 카드 내 모든 data-sources 수집
        srcs: list[dict[str, str]] = []
        if el.has_attr("data-sources"):
            srcs.extend(normalize_sources_value(el.get("data-sources")))
        for sn in el.find_all(attrs={"data-sources": True}):
            srcs.extend(normalize_sources_value(sn.get("data-sources")))
        srcs = dedupe_sources(srcs)

        q_html = clean_inner_html(q_el) if q_el else ""
        a_html = clean_inner_html(a_el) if a_el else ""
        if not q_html and not a_html:
            continue
        q_text = BeautifulSoup(q_html, "html.parser").get_text(" ", strip=True)
        a_text = BeautifulSoup(a_html, "html.parser").get_text(" ", strip=True)
        if not q_text and not a_text:
            continue
        cards.append({
            "tag": clean_title_text(tag_el.get_text(" ", strip=True)) if tag_el else "",
            "q": q_text,
            "qHtml": q_html,
            "a": a_text,
            "aHtml": a_html,
            "sub": strip_forbidden(sub_el.get_text(" ", strip=True)) if sub_el else "",
            "sources": srcs,
        })
    return cards


def extract_section_sources(node: Tag) -> list[dict[str, str]]:
    srcs: list[dict[str, str]] = []
    if node.has_attr("data-sources"):
        srcs.extend(normalize_sources_value(node.get("data-sources")))
    for snode in node.find_all(attrs={"data-sources": True}):
        srcs.extend(normalize_sources_value(snode.get("data-sources")))
    srcs.extend(extract_blockquotes_as_sources(node))
    return dedupe_sources(srcs)


def extract_summary(soup: BeautifulSoup) -> tuple[list[dict[str, Any]], list[dict[str, str]]]:
    sections: list[dict[str, Any]] = []
    all_sources: list[dict[str, str]] = []
    ts = soup.find(id="tab-summary") or soup.find(id="summary")
    if not ts:
        return sections, all_sources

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
            sec_srcs = extract_section_sources(det)
            all_sources.extend(sec_srcs)
            body_html = clean_inner_html(c_det if c_det else clone)
            if body_html:
                sections.append({"title": title, "bodyHtml": body_html, "sources": sec_srcs})
        return sections, dedupe_sources(all_sources)

    acc_items = ts.select(".acc-item, .accordion-item")
    if acc_items:
        for idx, item in enumerate(acc_items, 1):
            head_el = item.select_one(".acc-head, .accordion-header, h2, h3")
            body_el = item.select_one(".acc-body, .accordion-body")
            title = clean_title_text(head_el.get_text(" ", strip=True)) if head_el else f"섹션 {idx}"
            sec_srcs = extract_section_sources(item)
            all_sources.extend(sec_srcs)
            body_html = clean_inner_html(body_el if body_el else item)
            if body_html:
                sections.append({"title": title, "bodyHtml": body_html, "sources": sec_srcs})
        return sections, dedupe_sources(all_sources)

    sec_srcs = extract_section_sources(ts)
    all_sources.extend(sec_srcs)
    body_html = clean_inner_html(ts)
    if body_html:
        sections.append({"title": "요약 정리", "bodyHtml": body_html, "sources": sec_srcs})
    return sections, dedupe_sources(all_sources)


def extract_slides(soup: BeautifulSoup, scripts_text: list[str]) -> list[dict[str, str]]:
    slides: list[dict[str, str]] = []
    var_pat = re.compile(r"(?:const|let|var)\s+(slidesData|slides|SLIDES|slideData)\s*=\s*\[")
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
        slides.append({"kicker": kicker, "title": title, "bodyHtml": clean_inner_html(clone)})
    return slides


def extract_infographics(soup: BeautifulSoup) -> list[dict[str, str]]:
    infos: list[dict[str, str]] = []
    ti = soup.find(id="tab-infographic") or soup.find(id="tab-info") or soup.find(id="infographic")
    scope = ti if ti else soup

    for idx, svg in enumerate(scope.find_all("svg"), 1):
        if len(str(svg)) < 180:
            continue
        if not svg.has_attr("viewBox") and not svg.has_attr("viewbox"):
            w = re.sub(r"[^\d.]", "", str(svg.get("width", "")))
            h = re.sub(r"[^\d.]", "", str(svg.get("height", "")))
            if w and h:
                svg["viewBox"] = f"0 0 {w} {h}"
        svg["style"] = "width:100%;height:auto;max-width:100%;display:block;"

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
        infos.append({"title": title or f"인포그래픽 {idx}", "html": str(svg), "caption": caption[:240]})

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
    summary, sum_sources = extract_summary(soup)
    slides = extract_slides(soup, scripts_text)
    infographics = extract_infographics(soup)

    card_sources = [s for c in cards for s in (c.get("sources") or [])]
    all_sources = dedupe_sources(sum_sources + card_sources)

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
    if not m:
        raise ValueError("마스터 템플릿에 /*__TOPIC_DATA_JSON__*/ 마커가 없습니다.")
    return out[:m.start()] + safe_json + ";" + out[m.end():]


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
    for url in (
        f"https://drive.usercontent.google.com/download?id={file_id}&export=download&confirm=t",
        f"https://drive.google.com/uc?export=download&id={file_id}&confirm=t",
    ):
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
# 로컬 샘플 테스트 모드 (출처 수 vs 발췌문 매칭 수 리포트)
# ─────────────────────────────────────────────
def run_local_test(test_dir: Path, out_dir: Path, template_path: Path) -> int:
    template_html = template_path.read_text(encoding="utf-8")
    out_dir.mkdir(parents=True, exist_ok=True)
    files = sorted(f for f in test_dir.glob("*.html") if re.match(r"^row\d+_", f.name))
    if not files:
        files = sorted(test_dir.glob("*.html"))

    print(f"=== 로컬 테스트 (템플릿: {template_path.name}): {len(files)}개 파일 ===")
    ok_count = 0
    for f in files:
        raw_html = f.read_text(encoding="utf-8", errors="ignore")
        data = extract_topic_data(raw_html, {"title": "", "date": "", "system": ""})
        rendered = render_with_master(template_html, data)
        (out_dir / f"v2_{f.name}").write_text(rendered, encoding="utf-8")

        all_src = data["sources"]
        ex_cnt = sum(1 for s in all_src if (s.get("excerpt") or "").strip())
        missing_cnt = len(all_src) - ex_cnt
        dup_controls = len(re.findall(r"90%\s*</button>.*?100%\s*</button>", rendered, re.S))
        has_4tab = "grid-template-columns: repeat(4, minmax(0, 1fr));" in rendered
        has_quote_ui = "vh-src-quote" in rendered and "vh-src-card" in rendered

        status = "OK" if (len(data["cards"]) > 0 and dup_controls == 0 and has_4tab and has_quote_ui) else "WARN"
        if status == "OK":
            ok_count += 1
        print(
            f"[{status}] {f.name:24s} | cards={len(data['cards']):2d} sum={len(data['summary']):2d} "
            f"sl={len(data['slides']):2d} svg={len(data['infographics'])} | "
            f"src={len(all_src):2d} (excerpt={ex_cnt:2d}, 미수록={missing_cnt:2d}) | "
            f"dup={dup_controls} 4tab={has_4tab}"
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

        card_cnt = slide_cnt = sum_cnt = svg_cnt = src_cnt = ex_cnt = 0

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
                ex_cnt = sum(1 for s in data["sources"] if (s.get("excerpt") or "").strip())
                html_rel = f"./topics/{fname}"

                tag = "OK" if (card_cnt > 0 or sum_cnt > 0 or slide_cnt > 0) else "FALLBACK"
                if tag != "OK":
                    warn_rows.append(f"Row {row_num} ({title})")
                print(
                    f"  [{tag}] Row {row_num:02d} | {title[:30]:30s} | "
                    f"c={card_cnt:2d} s={sum_cnt:2d} sl={slide_cnt:2d} svg={svg_cnt} | "
                    f"src={src_cnt:2d}(발췌={ex_cnt:2d})"
                )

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
            "sourceCount": src_cnt,
            "excerptCount": ex_cnt,
        })

    if not args.dry_run:
        payload = {
            "updatedAt": datetime.now(KST).strftime("%Y-%m-%d %H:%M KST"),
            "templateVersion": "v13-master-v2-excerpt",
            "topics": topics_out,
        }
        TOPICS_JSON_PATH.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"\n[완료] topics.json 저장 ({len(topics_out)}개 주제)")
        if warn_rows:
            print("[주의] 파싱 확인 필요 행:", ", ".join(warn_rows))
    return 0


def main() -> int:
    ap = argparse.ArgumentParser(description="내과 데일리 스터디 v17 클린 동기화·출처 발췌 추출")
    ap.add_argument("--template", default=None, help="topic_master_template_v2.html 경로")
    ap.add_argument("--render-only", action="store_true", help="topics_raw/ 캐시로만 재렌더링")
    ap.add_argument("--no-download", action="store_true", help="신규 다운로드 생략")
    ap.add_argument("--force", action="store_true", help="기존 파일 강제 재다운로드")
    ap.add_argument("--dry-run", action="store_true", help="실제 쓰기 없이 확인만")
    ap.add_argument("--local-test", default=None, help="로컬 샘플 HTML 폴더 테스트")
    ap.add_argument("--out-dir", default="/tmp/vh_test_out_v2", help="로컬 테스트 출력 폴더")
    args = ap.parse_args()

    if args.local_test:
        tpl = find_master_template(args.template)
        return run_local_test(Path(args.local_test), Path(args.out_dir), tpl)
    return sync(args)


if __name__ == "__main__":
    raise SystemExit(main())
