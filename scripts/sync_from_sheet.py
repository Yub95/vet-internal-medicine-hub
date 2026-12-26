#!/usr/bin/env python3
"""
Google Sheets('내과 데일리 스터디 진도표') -> GitHub Pages 자동 동기화 스크립트

기능:
1. Google Sheets CSV 공개 내보내기 URL에서 전체 행 읽기
2. J열(통합 HTML Drive 링크) / K열(출퇴근 MP3 Drive 링크)에서 File ID 정규식 추출
3. 아직 topics/ 또는 audio/에 없는 새 파일만 Google Drive에서 자동 다운로드
4. 다운로드한 HTML 내부 금지 문구('iPhone 13 최적화', '출처 제한~전용', 상단 '새 탭' 등) 제거 + 슬라이드 뷰어 고정 높이/내부 스크롤 + 출처 팝업 모달(최대 3개) 자동 주입
   (생성 프롬프트 규칙 6: 추정 금지 및 애매한 내용 출처명+원문 병기 준수)
5. 요약 보고서 탭 아코디언(접기/펼치기 + 모두 펼치기/모두 접기 버튼) 자동 적용
   - 기존 topics/*.html 파일에도 실행 시 누락된 경우 자동 1회 반영 (멱등성 보장)
6. topics.json을 최신 목록으로 자동 갱신 (동적 index.html이 fetch)
"""

from __future__ import annotations

import argparse
import csv
import io
import json
import os
import re
import shutil
import subprocess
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
    "iPhone 13 최적화",
    "아이폰 13 최적화",
    "출처 제한",
    "원문 전용",
    "외부 검색 배제",
]

# 요약 보고서 아코디언 자동 주입 마커 및 스니펫
ACCORDION_MARKER = "vet-hub-accordion-v1"
ACCORDION_SNIPPET = f"""
<!-- {ACCORDION_MARKER} -->
<style data-vh-acc>
  .vh-acc-bar {{
    display: flex;
    justify-content: flex-end;
    gap: 8px;
    margin: 8px 0 12px;
  }}
  .vh-acc-btn {{
    appearance: none;
    -webkit-appearance: none;
    border: 1px solid #cbd5e1;
    background: #ffffff;
    color: #0f172a;
    font-size: 12px;
    font-weight: 700;
    padding: 6px 12px;
    border-radius: 999px;
    cursor: pointer;
    box-shadow: 0 1px 2px rgba(15, 23, 42, 0.06);
  }}
  .vh-acc-btn:active {{ transform: scale(0.97); }}
  .vh-acc-head {{
    cursor: pointer;
    user-select: none;
    display: flex !important;
    align-items: center;
    justify-content: space-between;
    gap: 8px;
  }}
  .vh-acc-chev {{
    font-size: 13px;
    color: #64748b;
    flex-shrink: 0;
    margin-left: auto;
    transition: transform 0.2s ease;
  }}
  .vh-acc-item.vh-acc-collapsed > .vh-acc-body {{
    display: none !important;
  }}
  .vh-acc-item.vh-acc-collapsed .vh-acc-chev {{
    transform: rotate(-90deg);
  }}
  .vh-acc-item.vh-acc-collapsed .vh-acc-head {{
    margin-bottom: 0 !important;
  }}
</style>
<script data-vh-acc>
(function () {{
  function findReportPanel() {{
    return (
      document.getElementById('tab-report') ||
      document.getElementById('tab-summary') ||
      document.getElementById('panel-report') ||
      document.getElementById('panel-summary') ||
      document.querySelector('[id*="report"].tab-panel, [id*="summary"].tab-panel')
    );
  }}

  function hasNativeAccToggle(panel) {{
    if (panel.querySelector('#toggleAllAcc, .toggle-all-btn, [data-acc-toggle-all]')) return true;
    var btns = panel.querySelectorAll('button');
    for (var i = 0; i < btns.length; i++) {{
      if (btns[i].closest('.vh-acc-bar')) continue;
      var t = (btns[i].textContent || '').trim();
      if (/^모두\s*(펼치기|접기)$/.test(t)) return true;
    }}
    return false;
  }}

  function insertToolbar(panel, expandAll, collapseAll) {{
    if (panel.querySelector('.vh-acc-bar') || hasNativeAccToggle(panel)) return;
    var bar = document.createElement('div');
    bar.className = 'vh-acc-bar';
    var bOpen = document.createElement('button');
    bOpen.type = 'button';
    bOpen.className = 'vh-acc-btn';
    bOpen.textContent = '모두 펼치기';
    bOpen.addEventListener('click', expandAll);
    var bClose = document.createElement('button');
    bClose.type = 'button';
    bClose.className = 'vh-acc-btn';
    bClose.textContent = '모두 접기';
    bClose.addEventListener('click', collapseAll);
    bar.appendChild(bOpen);
    bar.appendChild(bClose);
    panel.insertBefore(bar, panel.firstChild);
  }}

  function init() {{
    var panel = findReportPanel();
    if (!panel) return;

    // 1) 이미 <details> 아코디언 구조인 경우: 기존 구조 유지 + 전체 열기/닫기 버튼만 추가
    var detailsList = panel.querySelectorAll('details');
    if (detailsList.length > 0) {{
      insertToolbar(
        panel,
        function () {{ detailsList.forEach(function (d) {{ d.open = true; }}); }},
        function () {{ detailsList.forEach(function (d) {{ d.open = false; }}); }}
      );
      return;
    }}

    // 2) 이미 자체 sec-card 아코디언(예: 림프종 toggleSec) 구조인 경우: 기존 토글 유지 + 전체 버튼만 추가
    var nativeCards = panel.querySelectorAll('.sec-card .sec-body');
    if (nativeCards.length > 0 && panel.querySelector('.sec-card button.sec-head')) {{
      var wrapCards = Array.prototype.slice.call(panel.querySelectorAll('.sec-card'));
      insertToolbar(
        panel,
        function () {{ wrapCards.forEach(function (c) {{ c.classList.add('open'); }}); }},
        function () {{ wrapCards.forEach(function (c) {{ c.classList.remove('open'); }}); }}
      );
      return;
    }}

    // 3) 펼쳐진 고정 섹션 카드들을 아코디언으로 변환 (기본: 1번 섹션만 열림)
    var cards = Array.prototype.slice.call(
      panel.querySelectorAll('article.card, article.sec-card, section.card, div.sec-card')
    ).filter(function (c) {{
      return !c.classList.contains('vh-acc-item') && c.querySelector('.sec-head, h2, h3');
    }});

    if (cards.length < 2) return;

    var items = [];
    cards.forEach(function (card, idx) {{
      var head = card.querySelector(':scope > .sec-head') ||
                 card.querySelector(':scope > h2') ||
                 card.querySelector(':scope > h3') ||
                 card.querySelector('.sec-head, h2, h3');
      if (!head) return;

      // section-kicker가 별도 직계 요소인 경우 제목 위가 아닌 body에 남지 않도록 함께 고려
      var kicker = card.querySelector(':scope > .section-kicker');
      var body = document.createElement('div');
      body.className = 'vh-acc-body';

      var nodesToMove = [];
      Array.prototype.forEach.call(card.childNodes, function (node) {{
        if (node === head || node === kicker) return;
        nodesToMove.push(node);
      }});
      nodesToMove.forEach(function (n) {{ body.appendChild(n); }});
      card.appendChild(body);

      head.classList.add('vh-acc-head');
      head.setAttribute('role', 'button');
      head.setAttribute('tabindex', '0');

      if (!head.querySelector('.vh-acc-chev')) {{
        var chev = document.createElement('span');
        chev.className = 'vh-acc-chev';
        chev.setAttribute('aria-hidden', 'true');
        chev.textContent = '▾';
        head.appendChild(chev);
      }}

      card.classList.add('vh-acc-item');
      var collapsed = idx !== 0; // 기본값: 1번 섹션만 펼침
      if (collapsed) card.classList.add('vh-acc-collapsed');
      head.setAttribute('aria-expanded', collapsed ? 'false' : 'true');

      function toggle() {{
        var isCollapsed = card.classList.toggle('vh-acc-collapsed');
        head.setAttribute('aria-expanded', isCollapsed ? 'false' : 'true');
      }}
      head.addEventListener('click', toggle);
      head.addEventListener('keydown', function (e) {{
        if (e.key === 'Enter' || e.key === ' ') {{
          e.preventDefault();
          toggle();
        }}
      }});
      items.push({{ card: card, head: head }});
    }});

    insertToolbar(
      panel,
      function () {{
        items.forEach(function (it) {{
          it.card.classList.remove('vh-acc-collapsed');
          it.head.setAttribute('aria-expanded', 'true');
        }});
      }},
      function () {{
        items.forEach(function (it) {{
          it.card.classList.add('vh-acc-collapsed');
          it.head.setAttribute('aria-expanded', 'false');
        }});
      }}
    );

    // 상단 목차 칩 클릭 시 해당 섹션을 자동으로 펼쳐서 이동
    panel.querySelectorAll('[data-jump], a[href^="#sec"]').forEach(function (chip) {{
      chip.addEventListener('click', function () {{
        var targetId = chip.getAttribute('data-jump') || (chip.getAttribute('href') || '').replace(/^#/, '');
        if (!targetId) return;
        var target = document.getElementById(targetId);
        if (!target) return;
        var accItem = target.classList.contains('vh-acc-item') ? target : target.closest('.vh-acc-item');
        if (accItem) {{
          accItem.classList.remove('vh-acc-collapsed');
          var h = accItem.querySelector('.vh-acc-head');
          if (h) h.setAttribute('aria-expanded', 'true');
        }}
      }});
    }});
  }}

  if (document.readyState === 'loading') {{
    document.addEventListener('DOMContentLoaded', init);
  }} else {{
    init();
  }}
}})();
</script>
<!-- /{ACCORDION_MARKER} -->
"""

ACCORDION_BLOCK_RE = re.compile(
    rf"\s*<!--\s*{re.escape(ACCORDION_MARKER)}\s*-->.*?<!--\s*/{re.escape(ACCORDION_MARKER)}\s*-->\s*",
    re.DOTALL,
)

# 표준 영문 질환명 매핑 (종 특화 질환은 괄호 표기, 공통 질환은 괄호 없음)
DISPLAY_TITLE_RULES: list[tuple[re.Pattern[str], str]] = [
    (re.compile(r"\bFCEM\b|섬유연골색전성\s*척수병증", re.I), "FCEM"),
    (re.compile(r"\bMMVD\b|점액종성\s*승모판", re.I), "MMVD (Canine)"),
    (re.compile(r"\bDIC\b|파종성\s*혈관내\s*응고", re.I), "DIC"),
    (re.compile(r"CJA.*CM.*SM|두개경추이행부\s*이상.*뇌수두증", re.I), "CJA·CM·SM & Hydrocephalus (Canine)"),
    (re.compile(r"세균성.*흡인성\s*폐렴|Bacterial.*Aspiration\s*Pneumonia", re.I), "Bacterial & Aspiration Pneumonia"),
    (re.compile(r"\bCIE\b.*\bPLE\b|만성\s*염증성\s*장병증.*단백소실성", re.I), "CIE & PLE (Canine)"),
    (re.compile(r"고양이\s*췌장염|Feline\s*Pancreatitis", re.I), "Pancreatitis (Feline)"),
    (re.compile(r"IRIS\s*CKD\s*2026|만성\s*신장병.*CKD|\bCKD\b", re.I), "CKD"),
    (re.compile(r"쿠싱\s*증후군|부신피질기능항진증|Cushing", re.I), "Cushing\u2019s syndrome (Canine)"),
    (re.compile(r"\bFIP\b|고양이\s*전염성\s*복막염", re.I), "FIP (Feline)"),
    (re.compile(r"림프종|\bLymphoma\b", re.I), "Lymphoma"),
]


def resolve_display_title(raw_title: str) -> str:
    """원본 시트 제목을 표준 영문 질환명(종 특화 괄호 표기)으로 매핑."""
    text = (raw_title or "").strip()
    if not text:
        return ""
    for pattern, display_name in DISPLAY_TITLE_RULES:
        if pattern.search(text):
            return display_name
    return text


# Google Drive 링크에서 File ID 추출 정규식 패턴
DRIVE_ID_PATTERNS = [
    re.compile(r"/file/d/([a-zA-Z0-9_-]{20,})"),
    re.compile(r"/d/([a-zA-Z0-9_-]{20,})"),
    re.compile(r"[?&]id=([a-zA-Z0-9_-]{20,})"),
    re.compile(r"^([a-zA-Z0-9_-]{25,})$"),
]

# 파일명 힌트 추출
FILENAME_HTML_RE = re.compile(r"([a-zA-Z0-9][a-zA-Z0-9._-]*\.html)", re.IGNORECASE)
FILENAME_MP3_RE = re.compile(r"([a-zA-Z0-9][a-zA-Z0-9._-]*\.mp3)", re.IGNORECASE)
DURATION_RE = re.compile(r"(\d+\s*분\s*\d*\s*초?|\d{1,2}:\d{2})")


def format_mmss(seconds: float) -> str:
    """초 단위 길이를 mm:ss 형식으로 변환 (예: 825 -> '13:45')."""
    if seconds is None or seconds <= 0:
        return ""
    total = int(round(seconds))
    mins, secs = divmod(total, 60)
    return f"{mins:02d}:{secs:02d}"


def normalize_duration_str(raw: str) -> str:
    """'15분 02초', '12분44초', '13:45' 등을 'mm:ss'로 통일."""
    if not raw:
        return ""
    s = str(raw).strip()
    m_col = re.match(r"^(\d+):(\d{2})$", s)
    if m_col:
        return f"{int(m_col.group(1)):02d}:{int(m_col.group(2)):02d}"
    m_kr = re.match(r"^(\d+)\s*분(?:\s*(\d+)\s*초?)?$", s)
    if m_kr:
        mins = int(m_kr.group(1))
        secs = int(m_kr.group(2) or 0)
        return f"{mins:02d}:{secs:02d}"
    return s


def probe_mp3_duration(path: Path) -> str:
    """로컬 MP3 파일의 실제 재생 길이를 'mm:ss' 문자열로 반환."""
    if not path or not path.exists() or path.stat().st_size == 0:
        return ""
    # 1) mutagen이 설치된 경우
    try:
        from mutagen.mp3 import MP3  # type: ignore
        audio = MP3(str(path))
        if audio.info and audio.info.length > 0:
            return format_mmss(float(audio.info.length))
    except Exception:
        pass
    # 2) ffprobe가 설치된 경우
    ffprobe = shutil.which("ffprobe")
    if ffprobe:
        try:
            proc = subprocess.run(
                [
                    ffprobe,
                    "-v", "error",
                    "-show_entries", "format=duration",
                    "-of", "default=noprint_wrappers=1:nokey=1",
                    str(path),
                ],
                capture_output=True,
                text=True,
                timeout=15,
            )
            if proc.returncode == 0 and proc.stdout.strip():
                return format_mmss(float(proc.stdout.strip()))
        except Exception:
            pass
    return ""


def verify_repo_relpath(rel_path: Optional[str]) -> Optional[str]:
    """상대 경로('./topics/foo.html')가 실제 저장소에 존재할 때만 반환해 404를 방지."""
    if not rel_path:
        return None
    cleaned = str(rel_path).strip()
    if not cleaned:
        return None
    norm = cleaned[2:] if cleaned.startswith("./") else cleaned
    candidate = REPO_ROOT / norm
    try:
        if candidate.is_file() and candidate.stat().st_size > 0:
            return f"./{norm}"
    except OSError:
        return None
    return None


def extract_drive_id(text: str) -> Optional[str]:
    """셀 문자열에서 Google Drive File ID 추출."""
    if not text:
        return None
    cleaned = text.strip()
    for pat in DRIVE_ID_PATTERNS:
        m = pat.search(cleaned)
        if m:
            candidate = m.group(1)
            if len(candidate) >= 20:
                return candidate
    return None


def extract_date_key(date_str: str) -> str:
    """'2026-12-17 (오후)' 같은 문자열에서 YYYYMMDD 키 추출."""
    m = re.search(r"(\d{4})[-./](\d{1,2})[-./](\d{1,2})", date_str or "")
    if not m:
        return "00000000"
    y, mo, d = m.group(1), int(m.group(2)), int(m.group(3))
    return f"{y}{mo:02d}{d:02d}"


def infer_filename(cell_text: str, ext: str, date_str: str, title: str, file_id: str) -> str:
    """시트 셀에 명시된 파일명이 있으면 사용하고, 없으면 날짜+ID 기반 파일명 생성."""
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



# 2026-12-17 규칙 1~4, 6~7 자동 후처리 확장 블록
EXTRA_SANITIZE_REGEXES = [
    re.compile(r'<span[^>]*class="[^"]*pill-tag[^"]*"[^>]*>\s*(?:iPhone|아이폰)\s*13\s*최적화\s*</span>', re.I),
    re.compile(r'(?:iPhone|아이폰)\s*13\s*최적화(?:\s*단일\s*HTML)?', re.I),
    re.compile(r'<p[^>]*class="header-sub"[^>]*>[^<]*출처\s*제한[^<]*전용[^<]*</p>', re.I),
    re.compile(r'<div[^>]*class="header-sub"[^>]*>[^<]*원문\s*전용[^<]*</div>', re.I),
    re.compile(r'<p[^>]*class="header-sub"[^>]*>[^<]*외부\s*검색\s*배제[^<]*</p>', re.I),
    re.compile(r'<li[^>]*>\s*출처\s*:\s*<strong[^>]*>[^<]*Gemini\s*Notebook[^<]*</strong>\s*전용\s*</li>', re.I),
    re.compile(r'출처\s*제한\s*:\s*@?Gemini\s*Notebook[^<\n]*전용', re.I),
    re.compile(r'<a[^>]*>\s*새\s*탭\s*↗?\s*</a>', re.I),
]

ENHANCE_MARKER = "vet-hub-enhancements-v2"
ENHANCE_SNIPPET = r"""
<!-- vet-hub-enhancements-v2 -->
<style data-vh-enhance>
  /* (4) 슬라이드 뷰어 고정 프레임 + 내부 스크롤 (버튼 위치 흔들림 방지) */
  .slide-card,
  .slide-shell {
    height: 500px !important;
    max-height: 62vh !important;
    min-height: 0 !important;
    display: flex !important;
    flex-direction: column !important;
    overflow: hidden !important;
  }
  .slide-viewport {
    height: 500px !important;
    max-height: 62vh !important;
    overflow-x: auto !important;
    overflow-y: hidden !important;
    align-items: stretch !important;
  }
  .slide-wrap .slide {
    height: 500px !important;
    max-height: 62vh !important;
    overflow-y: auto !important;
    overflow-x: hidden !important;
    -webkit-overflow-scrolling: touch;
  }
  .slide-viewport .slide-item,
  .slide-viewport .slide {
    height: 100% !important;
    max-height: 100% !important;
    overflow-y: auto !important;
    overflow-x: hidden !important;
    -webkit-overflow-scrolling: touch;
    display: flex !important;
    flex-direction: column !important;
    box-sizing: border-box !important;
  }
  .slide-card > .slide-body,
  .slide-shell > .slide-body,
  .slide-item > .slide-body,
  .slide > .slide-content,
  .slide > .slide-body {
    flex: 1 1 auto !important;
    min-height: 0 !important;
    overflow-y: auto !important;
    -webkit-overflow-scrolling: touch;
  }
  .slide-card > .slide-head,
  .slide-card > .slide-foot,
  .slide-shell > .slide-top,
  .slide-shell > .slide-takeaway {
    flex: 0 0 auto !important;
  }

  /* (7) 출처 팝업 버튼 & 모달(바텀시트) */
  .vh-cite-btn {
    appearance: none;
    -webkit-appearance: none;
    display: inline-flex;
    align-items: center;
    gap: 4px;
    border: 1px solid #99f6e4;
    background: #f0fdfa;
    color: #0f766e;
    font-size: 11px;
    font-weight: 700;
    line-height: 1;
    padding: 4px 8px;
    border-radius: 999px;
    cursor: pointer;
    vertical-align: middle;
    margin-left: 6px;
    white-space: nowrap;
    flex-shrink: 0;
  }
  .vh-cite-btn:active { transform: scale(0.96); }
  .vh-cite-backdrop {
    position: fixed;
    inset: 0;
    background: rgba(15, 23, 42, 0.48);
    display: none;
    align-items: flex-end;
    justify-content: center;
    z-index: 99999;
    padding: 12px;
    padding-bottom: max(12px, env(safe-area-inset-bottom));
    backdrop-filter: blur(2px);
  }
  .vh-cite-backdrop.open { display: flex; }
  .vh-cite-sheet {
    width: 100%;
    max-width: 480px;
    max-height: 76vh;
    background: #ffffff;
    color: #0f172a;
    border-radius: 20px;
    box-shadow: 0 18px 44px rgba(15, 23, 42, 0.28);
    display: flex;
    flex-direction: column;
    overflow: hidden;
    font-family: -apple-system, BlinkMacSystemFont, "Apple SD Gothic Neo", "Pretendard", sans-serif;
  }
  .vh-cite-sheet-head {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 10px;
    padding: 14px 16px;
    border-bottom: 1px solid #e2e8f0;
    background: #f8fafc;
  }
  .vh-cite-sheet-title {
    font-size: 14px;
    font-weight: 800;
    color: #0f172a;
  }
  .vh-cite-close {
    appearance: none;
    border: 1px solid #cbd5e1;
    background: #fff;
    color: #334155;
    width: 28px;
    height: 28px;
    border-radius: 999px;
    font-size: 15px;
    font-weight: 700;
    cursor: pointer;
    line-height: 1;
  }
  .vh-cite-sheet-body {
    padding: 14px 16px 18px;
    overflow-y: auto;
    -webkit-overflow-scrolling: touch;
    display: flex;
    flex-direction: column;
    gap: 10px;
  }
  .vh-cite-card {
    border: 1px solid #e2e8f0;
    border-left: 3px solid #0d9488;
    border-radius: 12px;
    padding: 10px 12px;
    background: #f8fafc;
  }
  .vh-cite-src {
    font-size: 12px;
    font-weight: 800;
    color: #0f766e;
    margin-bottom: 4px;
  }
  .vh-cite-excerpt {
    font-size: 12.5px;
    line-height: 1.5;
    color: #334155;
    word-break: keep-all;
  }
</style>
<script data-vh-enhance>
(function () {
  function initCiteModal() {
    if (document.getElementById("vhCiteBackdrop")) return;
    var backdrop = document.createElement("div");
    backdrop.id = "vhCiteBackdrop";
    backdrop.className = "vh-cite-backdrop";
    backdrop.setAttribute("role", "dialog");
    backdrop.setAttribute("aria-modal", "true");
    backdrop.setAttribute("aria-label", "근거 출처");
    backdrop.innerHTML =
      '<div class="vh-cite-sheet">' +
        '<div class="vh-cite-sheet-head">' +
          '<div class="vh-cite-sheet-title" id="vhCiteTitle">근거 출처</div>' +
          '<button type="button" class="vh-cite-close" id="vhCiteClose" aria-label="닫기">×</button>' +
        '</div>' +
        '<div class="vh-cite-sheet-body" id="vhCiteBody"></div>' +
      '</div>';
    document.body.appendChild(backdrop);

    function close() { backdrop.classList.remove("open"); }
    backdrop.addEventListener("click", function (e) { if (e.target === backdrop) close(); });
    document.getElementById("vhCiteClose").addEventListener("click", close);
    document.addEventListener("keydown", function (e) { if (e.key === "Escape") close(); });

    window.vhOpenCiteModal = function (title, items) {
      var list = (items || []).slice(0, 3);
      var titleEl = document.getElementById("vhCiteTitle");
      var bodyEl = document.getElementById("vhCiteBody");
      titleEl.textContent = title || ("근거 출처 (" + list.length + "건)");
      bodyEl.innerHTML = "";
      if (!list.length) {
        bodyEl.innerHTML = '<div class="vh-cite-card"><div class="vh-cite-excerpt">표시할 출처 정보가 없습니다.</div></div>';
      } else {
        list.forEach(function (it, idx) {
          var card = document.createElement("div");
          card.className = "vh-cite-card";
          var s = document.createElement("div");
          s.className = "vh-cite-src";
          s.textContent = "[" + (idx + 1) + "] " + (it.name || it.source || "참고 문헌");
          var ex = document.createElement("div");
          ex.className = "vh-cite-excerpt";
          ex.textContent = it.excerpt || it.quote || it.text || "";
          card.appendChild(s);
          if (ex.textContent) card.appendChild(ex);
          bodyEl.appendChild(card);
        });
      }
      backdrop.classList.add("open");
    };
  }

  function extractDocSources() {
    var results = [];
    var headings = document.querySelectorAll("h2, h3, summary");
    var refContainer = null;
    for (var i = 0; i < headings.length; i++) {
      var t = (headings[i].textContent || "").trim();
      if (/참고\s*(교과서|문헌|가이드라인)|출처/.test(t)) {
        refContainer = headings[i].closest("section, .section, .card, details, article") || headings[i].parentElement;
        break;
      }
    }
    if (refContainer) {
      var items = refContainer.querySelectorAll("li");
      for (var j = 0; j < items.length && results.length < 3; j++) {
        var raw = (items[j].textContent || "").replace(/\s+/g, " ").trim();
        if (!raw || raw.length < 5) continue;
        var parts = raw.split(/\s*[:—–]\s*/);
        results.push({
          name: parts[0].slice(0, 80),
          excerpt: parts.length > 1 ? parts.slice(1).join(" : ").slice(0, 260) : raw.slice(0, 260)
        });
      }
    }
    return results.slice(0, 3);
  }

  function attachCiteButtons() {
    // 1) Explicit data-sources buttons (max 3 sources)
    document.querySelectorAll("[data-sources]").forEach(function (el) {
      if (el.dataset.vhCiteBound === "1") return;
      el.dataset.vhCiteBound = "1";
      el.addEventListener("click", function (ev) {
        ev.stopPropagation();
        ev.preventDefault();
        try {
          var parsed = JSON.parse(el.getAttribute("data-sources") || "[]");
          if (Array.isArray(parsed) && parsed.length) {
            window.vhOpenCiteModal(el.getAttribute("data-cite-title") || "근거 출처", parsed.slice(0, 3));
          }
        } catch (err) {}
      });
    });

    // 2) Fallback: attach compact 출처 button to major summary report headings if doc has reference list
    var fallbackSources = extractDocSources();
    if (!fallbackSources.length) return;
    var targets = document.querySelectorAll(
      "#tab-report h2, #report h2, .report-section h2, section.card h2"
    );
    if (!targets.length) {
      targets = document.querySelectorAll("h2");
    }
    var added = 0;
    targets.forEach(function (h) {
      if (added >= 8) return;
      if (h.closest(".slide-card, .slide-shell, .slide-item, .slide-viewport, .slide-wrap")) return;
      if (h.querySelector(".vh-cite-btn")) return;
      var txt = (h.textContent || "").trim();
      if (/참고\s*(교과서|문헌|가이드라인)/.test(txt)) return;
      var btn = document.createElement("button");
      btn.type = "button";
      btn.className = "vh-cite-btn";
      btn.textContent = "출처 " + fallbackSources.length;
      btn.setAttribute("aria-label", "근거 출처 보기");
      btn.addEventListener("click", function (ev) {
        ev.stopPropagation();
        ev.preventDefault();
        window.vhOpenCiteModal("근거 출처 (" + fallbackSources.length + "개)", fallbackSources);
      });
      h.appendChild(btn);
      added++;
    });
  }

  function run() {
    initCiteModal();
    attachCiteButtons();
  }
  if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", run);
  } else {
    run();
  }
})();
</script>
"""


def inject_enhancements(html_text: str, force_update: bool = False) -> tuple[str, bool]:
    """슬라이드 고정 높이+내부 스크롤(규칙 4) 및 출처 팝업 모달(규칙 7) 스니펫 주입."""
    if ENHANCE_MARKER in html_text and not force_update:
        return html_text, False
    cleaned = re.sub(
        rf"<!--\s*{ENHANCE_MARKER}\s*-->.*?</script>",
        "",
        html_text,
        flags=re.S,
    )
    m = re.search(r"</body>", cleaned, flags=re.I)
    if m:
        return cleaned[: m.start()] + ENHANCE_SNIPPET + "\n" + cleaned[m.start() :], True
    return cleaned + "\n" + ENHANCE_SNIPPET, True


PROTECTED_BLOCK_RE = re.compile(
    r"(<script\b[^>]*>.*?</script>|<style\b[^>]*>.*?</style>)",
    re.IGNORECASE | re.DOTALL,
)


def sanitize_html(html_text: str) -> tuple[str, int]:
    """HTML 내부 금지 문구 안전 제거 및 잔여 구분자 정리.

    <script>/<style> 블록을 임시 플레이스홀더로 분리한 뒤 HTML 본문 텍스트에만
    금지 문구 및 구분자(·, |) 정리 정규식을 적용하고 마지막에 원복하여,
    자바스크립트 논리 OR 연산자(||)나 JSON/CSS 구문이 손상되지 않도록 보장한다.
    """
    removed = 0
    token = "__VH_PROTECTED_BLOCK_"
    while token in html_text:
        token += "X"

    protected_blocks: list[str] = []

    def _stash(match: re.Match[str]) -> str:
        idx = len(protected_blocks)
        protected_blocks.append(match.group(0))
        return f"{token}{idx}__"

    # 1) <script> 및 <style> 블록 보호 (임시 플레이스홀더 치환)
    body = PROTECTED_BLOCK_RE.sub(_stash, html_text)

    # 2) HTML 본문 텍스트에만 금지 문구 및 확장 정규식 제거 적용
    for rgx in EXTRA_SANITIZE_REGEXES:
        matches = rgx.findall(body)
        if matches:
            removed += len(matches)
            body = rgx.sub("", body)

    for phrase in FORBIDDEN_PHRASES:
        pattern = re.compile(re.escape(phrase), re.IGNORECASE)
        matches = pattern.findall(body)
        if matches:
            removed += len(matches)
            body = pattern.sub("", body)

    # 3) 본문에서 제거된 항목이 있을 때만 잔여 구분자(·, |) 및 수평 연속 공백 정리
    if removed:
        body = re.sub(r"[ \t]*[·|][ \t]*(?=[·|<])", "", body)
        body = re.sub(r"(?<=>)[ \t]*[·|][ \t]*", "", body)
        body = re.sub(r"[ \t]{2,}", " ", body)

    # 4) 보호해 둔 <script>/<style> 블록을 원본 그대로 복원
    for idx, block in enumerate(protected_blocks):
        body = body.replace(f"{token}{idx}__", block, 1)

    return body, removed


def inject_accordion(html_text: str, force_update: bool = False) -> tuple[str, bool]:
    """요약 보고서 탭 아코디언(접기/펼치기 + 모두 펼치기/모두 접기) 스니펫 주입."""
    if ACCORDION_MARKER in html_text:
        if not force_update:
            return html_text, False
        cleaned = ACCORDION_BLOCK_RE.sub("\n", html_text)
    else:
        cleaned = html_text

    m = re.search(r"</body>", cleaned, flags=re.IGNORECASE)
    if m:
        updated = cleaned[: m.start()] + ACCORDION_SNIPPET + "\n" + cleaned[m.start() :]
    else:
        updated = cleaned + "\n" + ACCORDION_SNIPPET
    return updated, True



UI_V7_MARKER = "vet-hub-ui-v12"
OLD_PATCH_PATTERNS = [
    re.compile(r"\s*<!--\s*vet-hub-accordion-v1\s*-->.*?<!--\s*/vet-hub-accordion-v1\s*-->\s*", re.S),
    re.compile(r"\s*<!--\s*vet-hub-enhancements-v2\s*-->.*?</script>\s*", re.S),
    re.compile(r"\s*<!--\s*vet-hub-ui-v7\s*-->.*?<!--\s*/vet-hub-ui-v7\s*-->\s*", re.S),
    re.compile(r"\s*<!--\s*vet-hub-ui-v9\s*-->.*?<!--\s*/vet-hub-ui-v9\s*-->\s*", re.S),
    re.compile(r"\s*<!--\s*vet-hub-ui-v12\s*-->.*?<!--\s*/vet-hub-ui-v12\s*-->\s*", re.S),
]

UI_V7_SNIPPET = r"""
<!-- vet-hub-ui-v12 -->
<style data-vh-v7>
  /* 1) 하단 탭바 4탭 균등 정렬 (카드 · 요약 · 슬라이드 · 인포그래픽) */
  .vh-tabbar-outer {
    display: block !important;
    width: 100% !important;
    box-sizing: border-box !important;
  }
  .vh-tabbar-4 {
    display: grid !important;
    grid-template-columns: repeat(4, minmax(0, 1fr)) !important;
    width: 100% !important;
    max-width: 980px !important;
    margin: 0 auto !important;
    gap: 4px !important;
    align-items: stretch !important;
    box-sizing: border-box !important;
  }
  .vh-tabbar-4 > button,
  .vh-tabbar-4 > .tab-btn,
  .vh-tabbar-4 > .nav-btn {
    width: 100% !important;
    min-width: 0 !important;
    display: flex !important;
    flex-direction: column !important;
    align-items: center !important;
    justify-content: center !important;
    gap: 3px !important;
    padding: 7px 4px !important;
    text-align: center !important;
  }
  .vh-tab-ico {
    font-size: 20px;
    line-height: 1.1;
    display: block;
    font-family: "Apple Color Emoji", "Segoe UI Emoji", "Noto Color Emoji", sans-serif;
  }
  .vh-tab-lbl {
    font-size: 11px;
    font-weight: 700;
    line-height: 1.15;
    letter-spacing: -0.02em;
    white-space: nowrap;
  }

  /* 2) 요약 보고서 아코디언 + 모두 펼치기 / 모두 접기 */
  .vh-acc-bar {
    display: flex;
    justify-content: flex-end;
    gap: 8px;
    margin: 6px 0 12px;
  }
  .vh-acc-btn {
    appearance: none;
    -webkit-appearance: none;
    border: 1px solid #cbd5e1;
    background: #ffffff;
    color: #0f172a;
    font-size: 12px;
    font-weight: 700;
    padding: 6px 12px;
    border-radius: 999px;
    cursor: pointer;
    box-shadow: 0 1px 2px rgba(15, 23, 42, 0.06);
  }
  .vh-acc-btn:active { transform: scale(0.97); }
  .vh-acc-head {
    cursor: pointer;
    user-select: none;
    display: flex !important;
    align-items: center;
    justify-content: space-between;
    gap: 8px;
  }
  .vh-acc-chev {
    font-size: 13px;
    color: #64748b;
    flex-shrink: 0;
    margin-left: auto;
    transition: transform 0.2s ease;
  }
  .vh-acc-item.vh-acc-collapsed > .vh-acc-body {
    display: none !important;
  }
  .vh-acc-item.vh-acc-collapsed .vh-acc-chev {
    transform: rotate(-90deg);
  }
  .vh-acc-item.vh-acc-collapsed .vh-acc-head {
    margin-bottom: 0 !important;
  }
  .vh-acc-item.vh-acc-collapsed .section-kicker {
    margin-bottom: 4px !important;
  }

  /* 3) 요약 탭 우측 하단 '맨 위로 가기' 플로팅 버튼 (SVG 아이콘만) */
  .vh-top-btn {
    position: fixed;
    right: 16px;
    bottom: calc(82px + env(safe-area-inset-bottom, 0px));
    width: 44px;
    height: 44px;
    border-radius: 50%;
    border: 1px solid rgba(15, 118, 110, 0.25);
    background: rgba(15, 118, 110, 0.94);
    color: #ffffff;
    display: inline-flex;
    align-items: center;
    justify-content: center;
    box-shadow: 0 8px 20px rgba(15, 23, 42, 0.22);
    cursor: pointer;
    z-index: 9990;
    opacity: 0;
    pointer-events: none;
    transform: translateY(8px);
    transition: opacity 0.18s ease, transform 0.18s ease;
    -webkit-tap-highlight-color: transparent;
  }
  .vh-top-btn.visible {
    opacity: 1;
    pointer-events: auto;
    transform: translateY(0);
  }
  .vh-top-btn:active { transform: scale(0.94); }

  /* 4) 슬라이드 뷰어 스타일·고정 높이 통일 + 내부 스크롤 */
  .slide-card,
  .slide-shell {
    height: 500px !important;
    max-height: 62vh !important;
    min-height: 0 !important;
    border-radius: 18px !important;
    border: 1px solid #e2e8f0 !important;
    box-shadow: 0 8px 24px rgba(15, 23, 42, 0.08) !important;
    display: flex !important;
    flex-direction: column !important;
    overflow: hidden !important;
    box-sizing: border-box !important;
  }
  .slide-viewport {
    height: 500px !important;
    max-height: 62vh !important;
    border-radius: 18px !important;
    border: 1px solid #e2e8f0 !important;
    box-shadow: 0 8px 24px rgba(15, 23, 42, 0.08) !important;
    overflow-x: auto !important;
    overflow-y: hidden !important;
    align-items: stretch !important;
    box-sizing: border-box !important;
  }
  .slide-wrap .slide {
    height: 500px !important;
    max-height: 62vh !important;
    border-radius: 18px !important;
    border: 1px solid #e2e8f0 !important;
    box-shadow: 0 8px 24px rgba(15, 23, 42, 0.08) !important;
    overflow-y: auto !important;
    overflow-x: hidden !important;
    -webkit-overflow-scrolling: touch;
    padding: 18px 16px !important;
    box-sizing: border-box !important;
  }
  /* 수평 캐러셀(.slide-track) 내부 슬라이드: 나란히 배치 유지 */
  .slide-track > .slide-item,
  .slide-track > .slide,
  .slides-track > .slide {
    height: 100% !important;
    max-height: 100% !important;
    overflow-y: auto !important;
    overflow-x: hidden !important;
    -webkit-overflow-scrolling: touch;
    display: flex !important;
    flex-direction: column !important;
    padding: 18px 16px !important;
    box-sizing: border-box !important;
  }
  /* 단일 활성(.active) 토글형 슬라이드: 비활성 슬라이드는 display:none 보존 (1페이지 고정 버그 수정) */
  .slide-viewport > .slide-item,
  .slide-viewport > .slide {
    height: 100% !important;
    max-height: 100% !important;
    overflow-y: auto !important;
    overflow-x: hidden !important;
    -webkit-overflow-scrolling: touch;
    padding: 18px 16px !important;
    box-sizing: border-box !important;
  }
  .slide-viewport > .slide-item:not(.active) {
    display: none !important;
  }
  .slide-viewport > .slide-item.active {
    display: flex !important;
    flex-direction: column !important;
  }
  .slide-card > .slide-body,
  .slide-shell > .slide-body,
  .slide-item > .slide-body,
  .slide > .slide-content,
  .slide > .slide-body {
    flex: 1 1 auto !important;
    min-height: 0 !important;
    overflow-y: auto !important;
    -webkit-overflow-scrolling: touch;
  }
  .slide-card > .slide-head,
  .slide-card > .slide-foot,
  .slide-shell > .slide-top,
  .slide-shell > .slide-takeaway,
  .slide-item > .slide-head,
  .slide-item > .slide-foot {
    flex: 0 0 auto !important;
  }
  .slide-controls,
  .slide-ctrl {
    display: flex !important;
    align-items: center !important;
    justify-content: space-between !important;
    gap: 10px !important;
    margin-top: 12px !important;
  }

  /* 4-1) <summary> 헤더 내부 em/i/strong 인라인 줄바꿈·우측 잘림 방지 */
  .vh-sum-text {
    flex: 1 1 auto;
    min-width: 0;
    display: block;
    white-space: normal !important;
    word-break: keep-all;
    overflow-wrap: anywhere;
    line-height: 1.4;
    text-align: left;
  }
  .vh-sum-text em,
  .vh-sum-text i,
  .vh-sum-text strong,
  .vh-sum-text b {
    display: inline !important;
    white-space: normal !important;
  }
  details > summary > .badge,
  details > summary > .vh-cite-btn {
    flex-shrink: 0 !important;
    margin-left: 6px !important;
  }

  /* 5) 출처 팝업 버튼 & 바텀시트 모달 (최대 3개) */
  .vh-cite-btn {
    appearance: none;
    -webkit-appearance: none;
    display: inline-flex;
    align-items: center;
    gap: 4px;
    border: 1px solid #99f6e4;
    background: #f0fdfa;
    color: #0f766e;
    font-size: 11px;
    font-weight: 700;
    line-height: 1;
    padding: 4px 8px;
    border-radius: 999px;
    cursor: pointer;
    vertical-align: middle;
    margin-left: 6px;
    white-space: nowrap;
    flex-shrink: 0;
  }
  .vh-cite-btn:active { transform: scale(0.96); }
  .vh-cite-backdrop {
    position: fixed;
    inset: 0;
    background: rgba(15, 23, 42, 0.48);
    display: none;
    align-items: flex-end;
    justify-content: center;
    z-index: 99999;
    padding: 12px;
    padding-bottom: max(12px, env(safe-area-inset-bottom));
    backdrop-filter: blur(2px);
  }
  .vh-cite-backdrop.open { display: flex; }
  .vh-cite-sheet {
    width: 100%;
    max-width: 480px;
    max-height: 76vh;
    background: #ffffff;
    color: #0f172a;
    border-radius: 20px;
    box-shadow: 0 18px 44px rgba(15, 23, 42, 0.28);
    display: flex;
    flex-direction: column;
    overflow: hidden;
    font-family: -apple-system, BlinkMacSystemFont, "Apple SD Gothic Neo", "Pretendard", sans-serif;
  }
  .vh-cite-sheet-head {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 10px;
    padding: 14px 16px;
    border-bottom: 1px solid #e2e8f0;
    background: #f8fafc;
  }
  .vh-cite-sheet-title {
    font-size: 14px;
    font-weight: 800;
    color: #0f172a;
  }
  .vh-cite-close {
    appearance: none;
    border: 1px solid #cbd5e1;
    background: #fff;
    color: #334155;
    width: 28px;
    height: 28px;
    border-radius: 999px;
    font-size: 15px;
    font-weight: 700;
    cursor: pointer;
    line-height: 1;
  }
  .vh-cite-sheet-body {
    padding: 14px 16px 18px;
    overflow-y: auto;
    -webkit-overflow-scrolling: touch;
    display: flex;
    flex-direction: column;
    gap: 10px;
  }
  .vh-cite-card {
    border: 1px solid #e2e8f0;
    border-left: 3px solid #0d9488;
    border-radius: 12px;
    padding: 10px 12px;
    background: #f8fafc;
  }
  .vh-cite-src {
    font-size: 12px;
    font-weight: 800;
    color: #0f766e;
    margin-bottom: 4px;
  }
  .vh-cite-excerpt {
    font-size: 12.5px;
    line-height: 1.5;
    color: #334155;
    word-break: keep-all;
  }
</style>
<script data-vh-v7>
(function () {
  var TAB_SPECS = [
    { key: "card",   match: /flash|quiz|fc|카드|자가|퀴즈|플래시/i, icon: "🗂️", label: "카드" },
    { key: "report", match: /report|summary|요약/i,               icon: "📄", label: "요약" },
    { key: "slides", match: /slide|슬라이드/i,                     icon: "🎞️", label: "슬라이드" },
    { key: "info",   match: /info|infographic|인포/i,              icon: "📊", label: "인포그래픽" }
  ];

  function findReportPanel() {
    return (
      document.getElementById("tab-report") ||
      document.getElementById("tab-summary") ||
      document.getElementById("panel-report") ||
      document.getElementById("panel-summary") ||
      document.querySelector('[id*="report"].tab-panel, [id*="summary"].tab-panel, [id*="report"].tab-view, [id*="summary"].tab-view')
    );
  }

  /* 1) 하단 탭바 4탭 통일 & 오디오 탭 제거 */
  function unifyTabBar() {
    var nav = document.querySelector("nav.bottom-nav, nav.tabbar, nav.bottom-tabs, nav.tab-bar");
    if (!nav) {
      var allNavs = document.querySelectorAll("nav");
      for (var i = 0; i < allNavs.length; i++) {
        if (allNavs[i].querySelectorAll("button").length >= 4) {
          nav = allNavs[i];
          break;
        }
      }
    }
    if (!nav) return;

    var btns = Array.prototype.slice.call(nav.querySelectorAll("button"));
    if (btns.length < 4) return;

    var audioWasActive = false;
    var kept = [];

    btns.forEach(function (btn) {
      var dt = (btn.getAttribute("data-tab") || btn.getAttribute("data-target") || "").toLowerCase();
      var txt = (btn.textContent || "").trim();
      var isAudio = /audio/.test(dt) || /오디오/.test(txt);
      if (isAudio) {
        if (btn.classList.contains("active") || btn.getAttribute("aria-selected") === "true") {
          audioWasActive = true;
        }
        btn.remove();
        return;
      }
      kept.push(btn);
    });

    // 오디오 패널 숨김 및 정지
    document.querySelectorAll('#tab-audio, #panel-audio, [id*="audio"].tab-panel, [id*="audio"].tab-view').forEach(function (panel) {
      panel.querySelectorAll("audio").forEach(function (a) {
        try { a.pause(); } catch (e) {}
      });
      panel.style.display = "none";
      panel.classList.remove("active");
    });

    // 4개 버튼 아이콘+라벨 통일 (기존 onclick / data-tab / 이벤트 리스너 유지)
    kept.forEach(function (btn, idx) {
      var dt = (btn.getAttribute("data-tab") || btn.getAttribute("data-target") || "").toLowerCase();
      var txt = (btn.textContent || "").trim();
      var hay = dt + " " + txt;
      var spec = null;
      for (var j = 0; j < TAB_SPECS.length; j++) {
        if (TAB_SPECS[j].match.test(hay)) { spec = TAB_SPECS[j]; break; }
      }
      if (!spec && idx < TAB_SPECS.length) spec = TAB_SPECS[idx];
      if (!spec) return;
      btn.innerHTML =
        '<span class="vh-tab-ico" aria-hidden="true">' + spec.icon + '</span>' +
        '<span class="vh-tab-lbl">' + spec.label + '</span>';
    });

    if (kept.length === 4) {
      var btnParent = kept[0].parentElement || nav;
      if (btnParent !== nav) {
        nav.classList.add("vh-tabbar-outer");
        nav.classList.remove("vh-tabbar-4");
      }
      btnParent.classList.add("vh-tabbar-4");
    }

    if (audioWasActive && kept.length > 0) {
      kept[0].click();
    }
  }

  /* 2) 요약 보고서 아코디언 + 모두 펼치기 / 모두 접기 */
  function hasNativeAccToggle(panel) {
    if (panel.querySelector("#toggleAllAcc, .toggle-all-btn, [data-acc-toggle-all]")) return true;
    var btns = panel.querySelectorAll("button");
    for (var i = 0; i < btns.length; i++) {
      if (btns[i].closest(".vh-acc-bar")) continue;
      var t = (btns[i].textContent || "").trim();
      if (/^모두\s*(펼치기|접기)$/.test(t)) return true;
    }
    return false;
  }

  function insertAccToolbar(panel, expandAll, collapseAll) {
    if (panel.querySelector(".vh-acc-bar") || hasNativeAccToggle(panel)) return;
    var bar = document.createElement("div");
    bar.className = "vh-acc-bar";
    var bOpen = document.createElement("button");
    bOpen.type = "button";
    bOpen.className = "vh-acc-btn";
    bOpen.textContent = "모두 펼치기";
    bOpen.addEventListener("click", expandAll);
    var bClose = document.createElement("button");
    bClose.type = "button";
    bClose.className = "vh-acc-btn";
    bClose.textContent = "모두 접기";
    bClose.addEventListener("click", collapseAll);
    bar.appendChild(bOpen);
    bar.appendChild(bClose);
    panel.insertBefore(bar, panel.firstChild);
  }

  function initAccordion() {
    var panel = findReportPanel();
    if (!panel) return;

    // 2a) 이미 자체 .sec-card button.sec-head 아코디언이 있는 경우 (예: 림프종)
    var nativeCards = panel.querySelectorAll(".sec-card .sec-body");
    if (nativeCards.length > 0 && panel.querySelector(".sec-card button.sec-head")) {
      var wrapCards = Array.prototype.slice.call(panel.querySelectorAll(".sec-card"));
      wrapCards.forEach(function (c, i) {
        if (i === 0) c.classList.add("open");
        else c.classList.remove("open");
      });
      insertAccToolbar(
        panel,
        function () { wrapCards.forEach(function (c) { c.classList.add("open"); }); },
        function () { wrapCards.forEach(function (c) { c.classList.remove("open"); }); }
      );
      return;
    }

    // 2b) article.card / section.card / div.sec-card / div.card 섹션 우선 변환
    var rawCards = Array.prototype.slice.call(
      panel.querySelectorAll("article.card, article.sec-card, section.card, div.sec-card, div.card")
    );
    // 중첩된 하위 .card 제외, 제목(h2/h3/.sec-head/.card-title) 포함 카드만 선택
    var cards = rawCards.filter(function (c) {
      if (c.classList.contains("vh-acc-item")) return false;
      var parentCard = c.parentElement && c.parentElement.closest("article.card, article.sec-card, section.card, div.sec-card, div.card");
      if (parentCard && panel.contains(parentCard)) return false;
      return Boolean(c.querySelector(":scope > .sec-head, :scope > .card-title, :scope > h2, :scope > h3, .sec-head, h2, h3"));
    });

    if (cards.length >= 2) {
      var items = [];
      cards.forEach(function (card, idx) {
        var head = card.querySelector(":scope > .sec-head") ||
                   card.querySelector(":scope > .card-title") ||
                   card.querySelector(":scope > h2") ||
                   card.querySelector(":scope > h3") ||
                   card.querySelector(".sec-head, h2, h3");
        if (!head) return;

        var kicker = card.querySelector(":scope > .section-kicker");
        var body = document.createElement("div");
        body.className = "vh-acc-body";

        var nodesToMove = [];
        Array.prototype.forEach.call(card.childNodes, function (node) {
          if (node === head || node === kicker) return;
          nodesToMove.push(node);
        });
        nodesToMove.forEach(function (n) { body.appendChild(n); });
        card.appendChild(body);

        head.classList.add("vh-acc-head");
        head.setAttribute("role", "button");
        head.setAttribute("tabindex", "0");
        if (!head.querySelector(".vh-acc-chev")) {
          var chev = document.createElement("span");
          chev.className = "vh-acc-chev";
          chev.setAttribute("aria-hidden", "true");
          chev.textContent = "▾";
          head.appendChild(chev);
        }

        card.classList.add("vh-acc-item");
        var collapsed = idx !== 0; // 기본값: 1번 섹션만 열림
        if (collapsed) card.classList.add("vh-acc-collapsed");
        head.setAttribute("aria-expanded", collapsed ? "false" : "true");

        function toggle() {
          var isCollapsed = card.classList.toggle("vh-acc-collapsed");
          head.setAttribute("aria-expanded", isCollapsed ? "false" : "true");
        }
        head.addEventListener("click", toggle);
        head.addEventListener("keydown", function (e) {
          if (e.key === "Enter" || e.key === " ") {
            e.preventDefault();
            toggle();
          }
        });
        if (kicker) {
          kicker.style.cursor = "pointer";
          kicker.addEventListener("click", toggle);
        }
        items.push({ card: card, head: head });
      });

      insertAccToolbar(
        panel,
        function () {
          items.forEach(function (it) {
            it.card.classList.remove("vh-acc-collapsed");
            it.head.setAttribute("aria-expanded", "true");
          });
        },
        function () {
          items.forEach(function (it) {
            it.card.classList.add("vh-acc-collapsed");
            it.head.setAttribute("aria-expanded", "false");
          });
        }
      );

      // 목차/점프 링크 클릭 시 해당 섹션 자동 펼침
      panel.querySelectorAll('[data-jump], a[href^="#"]').forEach(function (chip) {
        chip.addEventListener("click", function () {
          var targetId = chip.getAttribute("data-jump") || (chip.getAttribute("href") || "").replace(/^#/, "");
          if (!targetId) return;
          var target = document.getElementById(targetId);
          if (!target) return;
          var accItem = target.classList.contains("vh-acc-item") ? target : target.closest(".vh-acc-item");
          if (accItem) {
            accItem.classList.remove("vh-acc-collapsed");
            var h = accItem.querySelector(".vh-acc-head");
            if (h) h.setAttribute("aria-expanded", "true");
          }
        });
      });
      return;
    }

    // 2c) 폴백: 섹션 카드가 없는 <details> 기반 문서
    var detailsList = Array.prototype.slice.call(panel.querySelectorAll("details"));
    if (detailsList.length > 0) {
      detailsList.forEach(function (d, i) { d.open = i === 0; });
      insertAccToolbar(
        panel,
        function () { detailsList.forEach(function (d) { d.open = true; }); },
        function () { detailsList.forEach(function (d) { d.open = false; }); }
      );
    }
  }

  /* 2-1) <summary> 내부 텍스트/<em> 인라인 흐름 정리 (flex 분할·잘림 방지) */
  function fixSummaryHeaders() {
    document.querySelectorAll("details > summary").forEach(function (sum) {
      if (sum.querySelector(".vh-sum-text")) return;
      var nodes = Array.prototype.slice.call(sum.childNodes);
      if (!nodes.length) return;
      var textWrap = document.createElement("span");
      textWrap.className = "vh-sum-text";
      var tailNodes = [];
      nodes.forEach(function (n) {
        if (n.nodeType === 1 && (n.classList.contains("badge") || n.classList.contains("vh-cite-btn") || n.classList.contains("vh-acc-chev"))) {
          tailNodes.push(n);
        } else {
          textWrap.appendChild(n);
        }
      });
      if (!textWrap.textContent.trim()) return;
      sum.innerHTML = "";
      sum.appendChild(textWrap);
      tailNodes.forEach(function (t) { sum.appendChild(t); });
    });
  }

  /* 3) 요약 탭 우측 하단 '맨 위로 가기' 플로팅 버튼 (SVG 화살표만) */
  function initBackToTop() {
    var existingTops = Array.prototype.slice.call(
      document.querySelectorAll('#vhTopBtn, #topFab, .top-fab, #backToTop, .back-to-top, .scroll-top, .to-top, button[aria-label*="맨 위"], button[aria-label*="위로"]')
    );
    if (existingTops.length > 0) {
      // 이미 원본 HTML에 ↑ 버튼이 있으면 중복 제거 후 1개만 유지
      for (var k = 1; k < existingTops.length; k++) {
        existingTops[k].remove();
      }
      return;
    }
    var btn = document.createElement("button");
    btn.id = "vhTopBtn";
    btn.type = "button";
    btn.className = "vh-top-btn";
    btn.setAttribute("aria-label", "맨 위로 이동");
    btn.innerHTML =
      '<svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.6" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">' +
      '<path d="M12 19V5"></path><path d="M5 12l7-7 7 7"></path></svg>';
    document.body.appendChild(btn);

    function isPanelVisible(panel) {
      if (!panel) return false;
      var style = window.getComputedStyle(panel);
      return style.display !== "none" && style.visibility !== "hidden" && panel.offsetParent !== null;
    }

    function updateVisibility() {
      var panel = findReportPanel();
      if (!isPanelVisible(panel)) {
        btn.classList.remove("visible");
        return;
      }
      var scrollTop = Math.max(
        window.scrollY || 0,
        document.documentElement.scrollTop || 0,
        panel.scrollTop || 0
      );
      if (scrollTop > 160) btn.classList.add("visible");
      else btn.classList.remove("visible");
    }

    btn.addEventListener("click", function () {
      var panel = findReportPanel();
      if (panel && panel.scrollTop > 0) {
        panel.scrollTo({ top: 0, behavior: "smooth" });
      }
      window.scrollTo({ top: 0, behavior: "smooth" });
    });

    window.addEventListener("scroll", updateVisibility, { passive: true });
    var panel = findReportPanel();
    if (panel) panel.addEventListener("scroll", updateVisibility, { passive: true });
    document.addEventListener("click", function () {
      setTimeout(updateVisibility, 60);
    }, true);
    updateVisibility();
  }

  /* 4) 출처 팝업 모달 (원본 '출처 및 원문 발췌' 모달이 있으면 중복 생성/바인딩 금지) */
  function hasNativeCiteModal() {
    var nodes = document.querySelectorAll('.modal-sheet, .modal-title, [role="dialog"], .cite-modal, #sourceModal, #citeModal');
    for (var i = 0; i < nodes.length; i++) {
      if (nodes[i].closest("#vhCiteBackdrop")) continue;
      var txt = nodes[i].textContent || "";
      if (/출처\s*및\s*원문\s*발췌|원문\s*발췌/.test(txt)) return true;
    }
    return false;
  }

  function initCiteModal() {
    if (hasNativeCiteModal()) {
      var old = document.getElementById("vhCiteBackdrop");
      if (old) old.remove();
      return;
    }
    if (document.getElementById("vhCiteBackdrop")) return;
    var backdrop = document.createElement("div");
    backdrop.id = "vhCiteBackdrop";
    backdrop.className = "vh-cite-backdrop";
    backdrop.setAttribute("role", "dialog");
    backdrop.setAttribute("aria-modal", "true");
    backdrop.setAttribute("aria-label", "근거 출처");
    backdrop.innerHTML =
      '<div class="vh-cite-sheet">' +
        '<div class="vh-cite-sheet-head">' +
          '<div class="vh-cite-sheet-title" id="vhCiteTitle">근거 출처</div>' +
          '<button type="button" class="vh-cite-close" id="vhCiteClose" aria-label="닫기">×</button>' +
        '</div>' +
        '<div class="vh-cite-sheet-body" id="vhCiteBody"></div>' +
      '</div>';
    document.body.appendChild(backdrop);

    function close() { backdrop.classList.remove("open"); }
    backdrop.addEventListener("click", function (e) { if (e.target === backdrop) close(); });
    document.getElementById("vhCiteClose").addEventListener("click", close);
    document.addEventListener("keydown", function (e) { if (e.key === "Escape") close(); });

    window.vhOpenCiteModal = function (title, items) {
      var list = (items || []).slice(0, 3);
      var titleEl = document.getElementById("vhCiteTitle");
      var bodyEl = document.getElementById("vhCiteBody");
      titleEl.textContent = title || ("근거 출처 (" + list.length + "건)");
      bodyEl.innerHTML = "";
      if (!list.length) {
        bodyEl.innerHTML = '<div class="vh-cite-card"><div class="vh-cite-excerpt">표시할 출처 정보가 없습니다.</div></div>';
      } else {
        list.forEach(function (it, idx) {
          var card = document.createElement("div");
          card.className = "vh-cite-card";
          var s = document.createElement("div");
          s.className = "vh-cite-src";
          s.textContent = "[" + (idx + 1) + "] " + (it.name || it.source || "참고 문헌");
          var ex = document.createElement("div");
          ex.className = "vh-cite-excerpt";
          ex.textContent = it.excerpt || it.quote || it.text || "";
          card.appendChild(s);
          if (ex.textContent) card.appendChild(ex);
          bodyEl.appendChild(card);
        });
      }
      backdrop.classList.add("open");
    };
  }

  function extractDocSources() {
    var results = [];
    var headings = document.querySelectorAll("h2, h3, summary");
    var refContainer = null;
    for (var i = 0; i < headings.length; i++) {
      var t = (headings[i].textContent || "").trim();
      if (/참고\s*(교과서|문헌|가이드라인)|출처/.test(t)) {
        refContainer = headings[i].closest("section, .section, .card, details, article") || headings[i].parentElement;
        break;
      }
    }
    if (refContainer) {
      var items = refContainer.querySelectorAll("li");
      for (var j = 0; j < items.length && results.length < 3; j++) {
        var raw = (items[j].textContent || "").replace(/\s+/g, " ").trim();
        if (!raw || raw.length < 5) continue;
        var parts = raw.split(/\s*[:—–]\s*/);
        results.push({
          name: parts[0].slice(0, 80),
          excerpt: parts.length > 1 ? parts.slice(1).join(" : ").slice(0, 260) : raw.slice(0, 260)
        });
      }
    }
    return results.slice(0, 3);
  }

  function attachCiteButtons() {
    if (hasNativeCiteModal()) return;
    document.querySelectorAll("[data-sources]").forEach(function (el) {
      if (el.dataset.vhCiteBound === "1") return;
      el.dataset.vhCiteBound = "1";
      el.addEventListener("click", function (ev) {
        ev.stopPropagation();
        ev.preventDefault();
        try {
          var parsed = JSON.parse(el.getAttribute("data-sources") || "[]");
          if (Array.isArray(parsed) && parsed.length) {
            window.vhOpenCiteModal(el.getAttribute("data-cite-title") || "근거 출처", parsed.slice(0, 3));
          }
        } catch (err) {}
      });
    });

    var fallbackSources = extractDocSources();
    if (!fallbackSources.length) return;
    var targets = document.querySelectorAll(
      "#tab-report h2, #tab-summary h2, #report h2, .report-section h2, section.card h2, #tab-report .card > h3"
    );
    if (!targets.length) targets = document.querySelectorAll("h2");
    var added = 0;
    targets.forEach(function (h) {
      if (added >= 8) return;
      if (h.closest(".slide-card, .slide-shell, .slide-item, .slide-viewport, .slide-wrap")) return;
      if (h.querySelector(".vh-cite-btn")) return;
      var txt = (h.textContent || "").trim();
      if (/참고\s*(교과서|문헌|가이드라인)/.test(txt)) return;
      var btn = document.createElement("button");
      btn.type = "button";
      btn.className = "vh-cite-btn";
      btn.textContent = "출처 " + fallbackSources.length;
      btn.setAttribute("aria-label", "근거 출처 보기");
      btn.addEventListener("click", function (ev) {
        ev.stopPropagation();
        ev.preventDefault();
        window.vhOpenCiteModal("근거 출처 (" + fallbackSources.length + "개)", fallbackSources);
      });
      var chev = h.querySelector(".vh-acc-chev");
      if (chev) h.insertBefore(btn, chev);
      else h.appendChild(btn);
      added++;
    });
  }

  function run() {
    unifyTabBar();
    initAccordion();
    fixSummaryHeaders();
    initBackToTop();
    initCiteModal();
    attachCiteButtons();
  }

  if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", run);
  } else {
    run();
  }
})();
</script>
<!-- /vet-hub-ui-v12 -->
"""


def strip_legacy_patches(html_text: str) -> tuple[str, bool]:
    """기존에 누적된 옛 패치(accordion-v1, enhancements-v2, ui-v7)를 깨끗하게 제거."""
    cleaned = html_text
    changed = False
    for pat in OLD_PATCH_PATTERNS:
        new_text, count = pat.subn("\n", cleaned)
        if count > 0:
            cleaned = new_text
            changed = True
    return cleaned, changed


def inject_ui_v7(html_text: str, force_update: bool = False) -> tuple[str, bool]:
    """통합 UI v7 스니펫(4탭 하단바·아코디언·맨 위로 버튼·슬라이드 통일·출처 팝업) 주입."""
    if UI_V7_MARKER in html_text and not force_update:
        # 옛 패치가 함께 남아 있는 경우에만 정리 후 재주입
        has_legacy = ("vet-hub-accordion-v1" in html_text) or ("vet-hub-enhancements-v2" in html_text) or ("vet-hub-ui-v7" in html_text) or ("vet-hub-ui-v9" in html_text)
        if not has_legacy:
            return html_text, False
    cleaned, _ = strip_legacy_patches(html_text)
    m = re.search(r"</body>", cleaned, flags=re.I)
    if m:
        updated = cleaned[: m.start()] + UI_V7_SNIPPET + "\n" + cleaned[m.start() :]
    else:
        updated = cleaned + "\n" + UI_V7_SNIPPET
    return updated, True



FONT_SCALE_MARKER = "vet-study-font-scale-v1"
FONT_SCALE_BLOCK_RE = re.compile(
    rf"\s*<!--\s*vet-study-font-scale-v1\s*-->.*?<!--\s*/vet-study-font-scale-v1\s*-->\s*",
    re.S,
)
FONT_SCALE_SNIPPET = r"""
<!-- vet-study-font-scale-v1 -->
<style data-vh-font>
  :root { --font-scale: 1; }
  html {
    font-size: calc(100% * var(--font-scale, 1));
    max-width: 100vw;
    overflow-x: hidden;
  }
  body {
    max-width: 100vw;
    overflow-x: hidden;
  }
  /* 카드 · 요약 · 슬라이드 본문 비례 확대 (390px 모바일 가로 넘침 방지) */
  body.vh-scaled .card p,
  body.vh-scaled .card li,
  body.vh-scaled .card td,
  body.vh-scaled .card th,
  body.vh-scaled .sec-card p,
  body.vh-scaled .sec-card li,
  body.vh-scaled .sec-card td,
  body.vh-scaled .sec-card th,
  body.vh-scaled .flashcard .q,
  body.vh-scaled .flashcard .a,
  body.vh-scaled .fc-q,
  body.vh-scaled .fc-a,
  body.vh-scaled .slide-body,
  body.vh-scaled .slide-content,
  body.vh-scaled .slide-list,
  body.vh-scaled .slide-list li,
  body.vh-scaled .slide-points li,
  body.vh-scaled .slide-bullets li,
  body.vh-scaled .bullet-list li,
  body.vh-scaled .bullet-list p {
    font-size: calc(14px * var(--font-scale, 1)) !important;
    line-height: 1.55 !important;
    overflow-wrap: anywhere;
  }
  body.vh-scaled .card h2,
  body.vh-scaled .card h3,
  body.vh-scaled .sec-card .sec-head {
    font-size: calc(16px * var(--font-scale, 1)) !important;
  }
  body.vh-scaled .slide-title {
    font-size: calc(17px * var(--font-scale, 1)) !important;
  }

  /* 단독 열람 시 우측 상단 컴팩트 글자 크기 조절 버튼 (버튼 크기는 고정) */
  .vh-font-ctrl {
    position: fixed;
    top: calc(10px + env(safe-area-inset-top, 0px));
    right: 12px;
    z-index: 9992;
    display: inline-flex;
    align-items: center;
    gap: 1px;
    padding: 2px;
    border-radius: 10px;
    border: 1px solid #cbd5e1;
    background: rgba(255, 255, 255, 0.94);
    backdrop-filter: blur(8px);
    box-shadow: 0 2px 10px rgba(15, 23, 42, 0.12);
    font-family: -apple-system, BlinkMacSystemFont, "Apple SD Gothic Neo", "Pretendard", sans-serif;
  }
  .vh-font-ctrl button {
    appearance: none;
    -webkit-appearance: none;
    border: none;
    background: transparent;
    color: #0f172a;
    font-size: 11px !important;
    font-weight: 700 !important;
    line-height: 1 !important;
    height: 26px;
    min-width: 26px;
    padding: 0 5px;
    border-radius: 7px;
    cursor: pointer;
  }
  .vh-font-ctrl button:disabled { opacity: 0.35; cursor: not-allowed; }
  .vh-font-ctrl .vh-font-val {
    color: #0f766e;
    min-width: 32px;
    font-variant-numeric: tabular-nums;
  }
  /* 허브 iframe 내부에서는 상단 허브 바의 글자 크기 컨트롤을 사용하므로 페이지 내 중복 컨트롤 숨김 */
  body.vh-in-iframe .font-controls,
  body.vh-in-iframe .font-ctrl,
  body.vh-in-iframe .font-size-ctrl,
  body.vh-in-iframe .vh-font-ctrl {
    display: none !important;
  }
</style>
<script data-vh-font>
(function () {
  var KEY = "vet-hub-font-scale";
  var STEPS = [0.9, 1.0, 1.15, 1.3];
  var curScale = 1.0;

  function clampStep(val) {
    var num = Number(val);
    if (!Number.isFinite(num) || num <= 0) return 1.0;
    var best = STEPS[1];
    var minDiff = Infinity;
    for (var i = 0; i < STEPS.length; i++) {
      var d = Math.abs(STEPS[i] - num);
      if (d < minDiff) { minDiff = d; best = STEPS[i]; }
    }
    return best;
  }

  function applyScale(val, save) {
    var scale = clampStep(val);
    curScale = scale;
    document.documentElement.style.setProperty("--font-scale", String(scale));
    document.documentElement.style.setProperty("font-size", Math.round(scale * 100) + "%");
    if (document.body) {
      if (Math.abs(scale - 1.0) > 0.01) document.body.classList.add("vh-scaled");
      else document.body.classList.remove("vh-scaled");
    }
    if (save) {
      try { localStorage.setItem(KEY, String(scale)); } catch (e) {}
    }
    updateStandaloneCtrl();
  }

  function stepIndex(scale) {
    for (var i = 0; i < STEPS.length; i++) {
      if (Math.abs(STEPS[i] - scale) < 0.01) return i;
    }
    return 1;
  }

  function updateStandaloneCtrl() {
    var ctrl = document.getElementById("vhFontCtrl");
    if (!ctrl) return;
    var idx = stepIndex(curScale);
    var dec = ctrl.querySelector("[data-vh-dec]");
    var inc = ctrl.querySelector("[data-vh-inc]");
    var rst = ctrl.querySelector("[data-vh-rst]");
    if (dec) dec.disabled = idx === 0;
    if (inc) inc.disabled = idx === STEPS.length - 1;
    if (rst) rst.textContent = Math.round(curScale * 100) + "%";
  }

  function mountStandaloneCtrl() {
    // 허브 iframe 안에서는 허브 상단 바 버튼을 사용하므로 중복 삽입하지 않음
    if (window.self !== window.top) return;
    if (document.getElementById("vhFontCtrl") || document.getElementById("fontDecBtn") || document.getElementById("fontDec") || document.querySelector(".font-controls, .font-ctrl, .font-size-ctrl, [aria-label*=\"글자 크기\"]")) return;
    var box = document.createElement("div");
    box.id = "vhFontCtrl";
    box.className = "vh-font-ctrl";
    box.setAttribute("role", "group");
    box.setAttribute("aria-label", "글자 크기 조절");
    box.innerHTML =
      '<button type="button" data-vh-dec aria-label="글자 작게">가-</button>' +
      '<button type="button" data-vh-rst class="vh-font-val" aria-label="보통 크기">100%</button>' +
      '<button type="button" data-vh-inc aria-label="글자 크게">가+</button>';
    box.querySelector("[data-vh-dec]").addEventListener("click", function () {
      var i = Math.max(0, stepIndex(curScale) - 1);
      applyScale(STEPS[i], true);
    });
    box.querySelector("[data-vh-inc]").addEventListener("click", function () {
      var i = Math.min(STEPS.length - 1, stepIndex(curScale) + 1);
      applyScale(STEPS[i], true);
    });
    box.querySelector("[data-vh-rst]").addEventListener("click", function () {
      applyScale(1.0, true);
    });
    document.body.appendChild(box);
    updateStandaloneCtrl();
  }

  window.addEventListener("message", function (ev) {
    var d = ev && ev.data;
    if (d && d.type === "vet-hub-font-scale" && Number.isFinite(Number(d.scale))) {
      applyScale(Number(d.scale), true);
    }
  });

  function init() {
    if (window.self !== window.top && document.body) {
      document.body.classList.add("vh-in-iframe");
    }
    var saved = 1.0;
    try {
      var raw = localStorage.getItem(KEY);
      if (raw) saved = Number(raw) || 1.0;
    } catch (e) {}
    applyScale(saved, false);
    mountStandaloneCtrl();
  }

  if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", init);
  } else {
    init();
  }
})();
</script>
<!-- /vet-study-font-scale-v1 -->
"""


def inject_font_scale_bridge(html_text: str, force_update: bool = False) -> tuple[str, bool]:
    """토픽 HTML에 공통 글자 크기 조절 브리지(vet-study-font-scale-v1)를 중복 없이 주입."""
    if FONT_SCALE_MARKER in html_text and not force_update:
        return html_text, False
    cleaned = FONT_SCALE_BLOCK_RE.sub("\n", html_text)
    m = re.search(r"</body>", cleaned, flags=re.I)
    if m:
        updated = cleaned[: m.start()] + FONT_SCALE_SNIPPET + "\n" + cleaned[m.start() :]
    else:
        updated = cleaned + "\n" + FONT_SCALE_SNIPPET
    return updated, True



THEME_MARKER = "vet-study-theme-v11"
THEME_BLOCK_RE = re.compile(
    r"\s*<!--\s*vet-study-theme-v\d+\s*-->.*?<!--\s*/vet-study-theme-v\d+\s*-->\s*",
    re.S,
)
THEME_SNIPPET = r"""
<!-- vet-study-theme-v11 -->
<style data-vh-theme>
  html[data-theme="dark"] {
    color-scheme: dark;
    /* 공통 CSS 변수 일괄 오버라이드 (신규·구버전 테마 변수 대응) */
    --bg: #0b1117;
    --bg-elevated: #141c24;
    --bg-subtle: #1e293b;
    --surface: #162033;
    --surface-alt: #1e293b;
    --card: #162033;
    --card-bg: #162033;
    --panel: #162033;
    --border: #2c3b4f;
    --line: #2c3b4f;
    --text: #f1f5f9;
    --ink: #f1f5f9;
    --text-secondary: #cbd5e1;
    --text-muted: #94a3b8;
    --text-soft: #94a3b8;
    --muted: #94a3b8;
    --vh-dk-bg: #0b1117;
    --vh-dk-surface: #162033;
    --vh-dk-subtle: #1e293b;
    --vh-dk-border: #2c3b4f;
    --vh-dk-text: #f1f5f9;
    --vh-dk-muted: #a6b2c2;
    --vh-dk-accent: #2dd4bf;
    --vh-dk-accent-soft: rgba(45, 212, 191, 0.16);
  }
  html[data-theme="dark"],
  html[data-theme="dark"] body {
    background: var(--vh-dk-bg) !important;
    color: var(--vh-dk-text) !important;
  }

  /* 카드 · 플래시카드 앞/뒷면 · 아코디언 · 슬라이드 · 인포그래픽 · 모달 */
  html[data-theme="dark"] .card,
  html[data-theme="dark"] .card-face,
  html[data-theme="dark"] .card-face.front,
  html[data-theme="dark"] .card-face.back,
  html[data-theme="dark"] .flashcard-face,
  html[data-theme="dark"] .fc-face,
  html[data-theme="dark"] .sec-card,
  html[data-theme="dark"] article.card,
  html[data-theme="dark"] section.card,
  html[data-theme="dark"] details.acc,
  html[data-theme="dark"] .accordion,
  html[data-theme="dark"] .vh-acc-item,
  html[data-theme="dark"] .flashcard,
  html[data-theme="dark"] .fc-card,
  html[data-theme="dark"] .fc-front,
  html[data-theme="dark"] .fc-back,
  html[data-theme="dark"] .slide-frame,
  html[data-theme="dark"] .slide-card,
  html[data-theme="dark"] .slide-shell,
  html[data-theme="dark"] .slide-viewport,
  html[data-theme="dark"] .slide-item,
  html[data-theme="dark"] .slide-wrap .slide,
  html[data-theme="dark"] .info-card,
  html[data-theme="dark"] .modal-sheet,
  html[data-theme="dark"] .vh-cite-sheet,
  html[data-theme="dark"] .quiz-box {
    background: var(--vh-dk-surface) !important;
    color: var(--vh-dk-text) !important;
    border-color: var(--vh-dk-border) !important;
  }
  html[data-theme="dark"] .card-face.back {
    background: #132132 !important;
    border-top-color: #2dd4bf !important;
  }

  /* 헤더 · 아코디언 헤더 · 슬라이드 상/하단 · 모달 헤더 */
  html[data-theme="dark"] details.acc summary,
  html[data-theme="dark"] .acc-head,
  html[data-theme="dark"] .acc-body,
  html[data-theme="dark"] .vh-acc-head,
  html[data-theme="dark"] .sec-head,
  html[data-theme="dark"] .slide-head,
  html[data-theme="dark"] .slide-foot,
  html[data-theme="dark"] .slide-top,
  html[data-theme="dark"] .vh-cite-sheet-head {
    background: var(--vh-dk-subtle) !important;
    color: var(--vh-dk-text) !important;
    border-color: var(--vh-dk-border) !important;
  }
  html[data-theme="dark"] .acc-body {
    background: var(--vh-dk-surface) !important;
  }

  /* 보조 박스 · 표 · 출처 카드 · 카드 번호 배지 */
  html[data-theme="dark"] .kpi-tile,
  html[data-theme="dark"] .info-box,
  html[data-theme="dark"] .sub-box,
  html[data-theme="dark"] .callout,
  html[data-theme="dark"] .note-box,
  html[data-theme="dark"] .card-num,
  html[data-theme="dark"] .src-item,
  html[data-theme="dark"] .vh-cite-card,
  html[data-theme="dark"] .table-wrap,
  html[data-theme="dark"] .svg-wrap,
  html[data-theme="dark"] th {
    background: var(--vh-dk-subtle) !important;
    color: var(--vh-dk-text) !important;
    border-color: var(--vh-dk-border) !important;
  }
  html[data-theme="dark"] .progress-track {
    background: #2c3b4f !important;
  }
  html[data-theme="dark"] td,
  html[data-theme="dark"] tr,
  html[data-theme="dark"] p,
  html[data-theme="dark"] li,
  html[data-theme="dark"] h1,
  html[data-theme="dark"] h2,
  html[data-theme="dark"] h3,
  html[data-theme="dark"] h4,
  html[data-theme="dark"] strong,
  html[data-theme="dark"] summary,
  html[data-theme="dark"] .card-q,
  html[data-theme="dark"] .card-a {
    color: var(--vh-dk-text);
    border-color: var(--vh-dk-border);
  }
  html[data-theme="dark"] .header-sub,
  html[data-theme="dark"] .section-kicker,
  html[data-theme="dark"] .vh-acc-chev,
  html[data-theme="dark"] .vh-cite-excerpt,
  html[data-theme="dark"] .card-hint,
  html[data-theme="dark"] .info-sub,
  html[data-theme="dark"] .kpi-tile .l {
    color: var(--vh-dk-muted) !important;
  }

  /* 버튼 · 카드 번호 원형 버튼(.dot-btn) · 출처 버튼 */
  html[data-theme="dark"] .dot-btn {
    background: #1e293b !important;
    color: #e2e8f0 !important;
    border-color: #334155 !important;
  }
  html[data-theme="dark"] .dot-btn.active {
    background: #0f766e !important;
    color: #ffffff !important;
    border-color: #14b8a6 !important;
  }
  html[data-theme="dark"] .nav-btn,
  html[data-theme="dark"] .toggle-all-btn,
  html[data-theme="dark"] .quiz-toggle,
  html[data-theme="dark"] .modal-close,
  html[data-theme="dark"] .src-btn,
  html[data-theme="dark"] .vh-acc-btn,
  html[data-theme="dark"] .vh-cite-close,
  html[data-theme="dark"] .slide-controls button,
  html[data-theme="dark"] .slide-ctrl button,
  html[data-theme="dark"] .btn {
    background: var(--vh-dk-subtle) !important;
    color: var(--vh-dk-text) !important;
    border-color: #334155 !important;
  }
  html[data-theme="dark"] .btn-primary,
  html[data-theme="dark"] .nav-btn.primary {
    background: #0f766e !important;
    border-color: #14b8a6 !important;
    color: #ffffff !important;
  }
  html[data-theme="dark"] .vh-cite-btn {
    background: var(--vh-dk-accent-soft) !important;
    border-color: rgba(45, 212, 191, 0.35) !important;
    color: #5eead4 !important;
  }
  html[data-theme="dark"] .vh-cite-src {
    color: #5eead4 !important;
  }

  /* 하단 4탭바 */
  html[data-theme="dark"] nav.tabbar,
  html[data-theme="dark"] nav.bottom-nav,
  html[data-theme="dark"] nav.bottom-tabs,
  html[data-theme="dark"] nav.tab-bar {
    background: rgba(20, 28, 36, 0.96) !important;
    border-top-color: var(--vh-dk-border) !important;
  }
  html[data-theme="dark"] nav.tabbar button,
  html[data-theme="dark"] nav.bottom-nav button,
  html[data-theme="dark"] nav.bottom-tabs button,
  html[data-theme="dark"] nav.tab-bar button {
    color: var(--vh-dk-muted) !important;
  }
  html[data-theme="dark"] nav.tabbar button.active,
  html[data-theme="dark"] nav.bottom-nav button.active,
  html[data-theme="dark"] nav.bottom-tabs button.active,
  html[data-theme="dark"] nav.tab-bar button.active {
    color: #5eead4 !important;
    background: var(--vh-dk-accent-soft) !important;
  }

  /* JS 밝은 배경 자동 감지 보정 대상 */
  html[data-theme="dark"] [data-vh-dk-bg="surface"] {
    background: #162033 !important;
    color: #f1f5f9 !important;
    border-color: #2c3b4f !important;
  }
  html[data-theme="dark"] [data-vh-dk-bg="subtle"] {
    background: #1e293b !important;
    color: #e2e8f0 !important;
    border-color: #334155 !important;
  }

  /* 하드코딩된 밝은 인라인 배경색 안전 오버라이드 */
  html[data-theme="dark"] [style*="background:#fff"],
  html[data-theme="dark"] [style*="background: #fff"],
  html[data-theme="dark"] [style*="background:#ffffff"],
  html[data-theme="dark"] [style*="background: #ffffff"],
  html[data-theme="dark"] [style*="background:#f8fafc"],
  html[data-theme="dark"] [style*="background: #f8fafc"],
  html[data-theme="dark"] [style*="background:#f8fffe"],
  html[data-theme="dark"] [style*="background: #f8fffe"],
  html[data-theme="dark"] [style*="background:#fcfdff"],
  html[data-theme="dark"] [style*="background: #fcfdff"],
  html[data-theme="dark"] [style*="background:#f1f5f9"],
  html[data-theme="dark"] [style*="background: #f1f5f9"],
  html[data-theme="dark"] [style*="background:white"],
  html[data-theme="dark"] [style*="background: white"] {
    background: var(--vh-dk-surface) !important;
    color: var(--vh-dk-text) !important;
    border-color: var(--vh-dk-border) !important;
  }

  /* SVG 인포그래픽 내부 흰 배경 / 진한 글자 가독성 보정 */
  html[data-theme="dark"] .svg-wrap svg rect[fill="#fff"],
  html[data-theme="dark"] .svg-wrap svg rect[fill="#ffffff"],
  html[data-theme="dark"] .svg-wrap svg rect[fill="#FFFFFF"],
  html[data-theme="dark"] .svg-wrap svg rect[fill="#f8fafc"],
  html[data-theme="dark"] .svg-wrap svg rect[fill="#f1f5f9"],
  html[data-theme="dark"] .svg-wrap svg rect[fill="#f8fffe"],
  html[data-theme="dark"] .svg-wrap svg rect[fill="white"] {
    fill: #1e293b !important;
    stroke: #334155 !important;
  }
  html[data-theme="dark"] .svg-wrap svg text[fill="#0f172a"],
  html[data-theme="dark"] .svg-wrap svg text[fill="#111827"],
  html[data-theme="dark"] .svg-wrap svg text[fill="#1e293b"],
  html[data-theme="dark"] .svg-wrap svg text[fill="#334155"],
  html[data-theme="dark"] .svg-wrap svg text[fill="#475569"] {
    fill: #e2e8f0 !important;
  }

  /* 글자 크기 컨트롤 다크 톤 */
  html[data-theme="dark"] .vh-font-ctrl,
  html[data-theme="dark"] .font-ctrl,
  html[data-theme="dark"] .font-controls {
    background: rgba(20, 28, 36, 0.94) !important;
    border-color: var(--vh-dk-border) !important;
  }
  html[data-theme="dark"] .vh-font-ctrl button,
  html[data-theme="dark"] .font-ctrl button,
  html[data-theme="dark"] .font-controls button {
    color: var(--vh-dk-text) !important;
  }
  html[data-theme="dark"] .vh-font-ctrl .vh-font-val {
    color: #5eead4 !important;
  }

  /* 단독 열람 시 컴팩트 다크 모드 토글 버튼 */
  .vh-theme-btn {
    position: fixed;
    top: calc(10px + env(safe-area-inset-top, 0px));
    right: 12px;
    z-index: 9993;
    width: 32px;
    height: 32px;
    border-radius: 10px;
    border: 1px solid #cbd5e1;
    background: rgba(255, 255, 255, 0.94);
    color: #0f172a;
    backdrop-filter: blur(8px);
    box-shadow: 0 2px 10px rgba(15, 23, 42, 0.12);
    font-size: 14px;
    line-height: 1;
    display: inline-flex;
    align-items: center;
    justify-content: center;
    cursor: pointer;
    padding: 0;
  }
  .vh-theme-btn:active { transform: scale(0.94); }
  html[data-theme="dark"] .vh-theme-btn {
    background: rgba(20, 28, 36, 0.94);
    border-color: #2c3b4f;
    color: #f1f5f9;
  }
  body.vh-has-font-ctrl .vh-theme-btn {
    right: 112px;
  }
</style>
<script data-vh-theme>
(function () {
  var THEME_KEY = "vet-hub-theme";

  function parseRgb(str) {
    if (!str) return null;
    var m = str.match(/rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)(?:\s*,\s*([\d.]+))?\s*\)/i);
    if (!m) return null;
    return {
      r: Number(m[1]),
      g: Number(m[2]),
      b: Number(m[3]),
      a: m[4] === undefined ? 1 : Number(m[4])
    };
  }

  function isVeryLight(rgb) {
    if (!rgb || rgb.a < 0.5) return false;
    var lum = (0.2126 * rgb.r + 0.7152 * rgb.g + 0.0722 * rgb.b) / 255;
    return lum >= 0.80;
  }

  function fixBrightDarkSurfaces() {
    var isDark = document.documentElement.getAttribute("data-theme") === "dark";
    if (!isDark) {
      document.querySelectorAll("[data-vh-dk-bg]").forEach(function (el) {
        el.removeAttribute("data-vh-dk-bg");
      });
      return;
    }
    var sel = "div, section, article, aside, main, details, summary, button, table, thead, tbody, tr, th, td";
    var nodes = document.querySelectorAll(sel);
    for (var i = 0; i < nodes.length; i++) {
      var el = nodes[i];
      if (el.hasAttribute("data-vh-dk-bg")) continue;
      if (el.closest(".vh-theme-btn, .vh-font-ctrl, .top-header, .top-fab, .vh-top-btn")) continue;
      if (el.classList.contains("sp-badge") || el.classList.contains("badge") || el.classList.contains("meta-chip")) continue;
      var st = window.getComputedStyle(el);
      var bg = parseRgb(st.backgroundColor);
      if (isVeryLight(bg)) {
        var isSmallBtn = el.tagName === "BUTTON" || el.tagName === "TH" || el.classList.contains("dot-btn");
        el.setAttribute("data-vh-dk-bg", isSmallBtn ? "subtle" : "surface");
      }
    }
  }

  function getInitialTheme() {
    try {
      var saved = localStorage.getItem(THEME_KEY);
      if (saved === "dark" || saved === "light") return saved;
    } catch (e) {}
    if (window.matchMedia && window.matchMedia("(prefers-color-scheme: dark)").matches) {
      return "dark";
    }
    return "light";
  }

  function applyTheme(theme, save, notifyParent) {
    var norm = theme === "dark" ? "dark" : "light";
    document.documentElement.setAttribute("data-theme", norm);
    if (save) {
      try { localStorage.setItem(THEME_KEY, norm); } catch (e) {}
    }
    var btn = document.getElementById("vhThemeBtn");
    if (btn) btn.textContent = norm === "dark" ? "☀️" : "🌙";
    if (notifyParent && window.self !== window.top) {
      try { window.parent.postMessage({ type: "vet-hub-theme", theme: norm }, "*"); } catch (e) {}
    }
    setTimeout(fixBrightDarkSurfaces, 40);
  }

  function mountStandaloneThemeBtn() {
    if (window.self !== window.top) return;
    if (document.getElementById("vhThemeBtn") || document.getElementById("themeBtn")) return;
    if (document.getElementById("vhFontCtrl") || document.getElementById("fontDec") || document.querySelector(".font-controls, .font-ctrl")) {
      document.body.classList.add("vh-has-font-ctrl");
    }
    var btn = document.createElement("button");
    btn.id = "vhThemeBtn";
    btn.type = "button";
    btn.className = "vh-theme-btn";
    btn.setAttribute("aria-label", "다크/라이트 테마 전환");
    btn.title = "다크/라이트 테마 전환";
    var cur = document.documentElement.getAttribute("data-theme") || "light";
    btn.textContent = cur === "dark" ? "☀️" : "🌙";
    btn.addEventListener("click", function () {
      var next = (document.documentElement.getAttribute("data-theme") || "light") === "dark" ? "light" : "dark";
      applyTheme(next, true, true);
    });
    document.body.appendChild(btn);
  }

  window.addEventListener("message", function (ev) {
    var d = ev && ev.data;
    if (d && d.type === "vet-hub-theme" && (d.theme === "dark" || d.theme === "light")) {
      applyTheme(d.theme, true, false);
    }
  });

  applyTheme(getInitialTheme(), false, false);

  function init() {
    applyTheme(getInitialTheme(), false, false);
    mountStandaloneThemeBtn();
    // 탭 전환·카드 뒤집기 등으로 동적으로 생기는 밝은 배경도 안전 보정
    document.addEventListener("click", function () {
      if (document.documentElement.getAttribute("data-theme") === "dark") {
        setTimeout(fixBrightDarkSurfaces, 80);
      }
    }, true);
  }
  if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", init);
  } else {
    init();
  }
})();
</script>
<!-- /vet-study-theme-v11 -->
"""


def inject_theme_bridge(html_text: str, force_update: bool = False) -> tuple[str, bool]:
    """토픽 HTML에 고대비 다크 모드 지원 브리지(vet-study-theme-v11)를 중복 없이 주입."""
    if THEME_MARKER in html_text and not force_update:
        if "vet-study-theme-v1" not in html_text.replace(THEME_MARKER, ""):
            return html_text, False
    cleaned = THEME_BLOCK_RE.sub("\n", html_text)
    m = re.search(r"</body>", cleaned, flags=re.I)
    if m:
        updated = cleaned[: m.start()] + THEME_SNIPPET + "\n" + cleaned[m.start() :]
    else:
        updated = cleaned + "\n" + THEME_SNIPPET
    return updated, True




# ---------------------------------------------------------------------------
# 기기간 자동 반응형 레이아웃 + 플래시카드 상단 정렬 공통 패치 (v13)
# ---------------------------------------------------------------------------
RESPONSIVE_V14_MARKER = 'id="vet-study-responsive-v14"'
RESPONSIVE_V14_BLOCK_RE = re.compile(
    r'\s*(?:<style[^>]*id=["\']vet-study-responsive-v1[0-9]["\'][^>]*>.*?</style>|<script[^>]*id=["\']vet-study-dedup-acc-v1[0-9]["\'][^>]*>.*?</script>)\s*',
    flags=re.I | re.S,
)

RESPONSIVE_V14_SNIPPET = """<style id="vet-study-responsive-v14">
  /* 1) 플래시카드 앞·뒷면 정렬 통일: 배지와 본문 사이 과도한 빈 공간 제거 */
  .card-face,
  .card-face.front,
  .card-face.back,
  .card-front,
  .card-back,
  .fc-face,
  .fc-front,
  .fc-back,
  .flashcard-front,
  .flashcard-back {
    display: flex !important;
    flex-direction: column !important;
    justify-content: flex-start !important;
    gap: 14px !important;
  }
  .card-face > *,
  .card-front > *,
  .card-back > * {
    margin-top: 0;
  }
  .card-hint,
  .fc-hint,
  .flip-hint,
  .tap-hint,
  .card-face .hint {
    margin-top: auto !important;
    padding-top: 10px;
  }
  .section-intro {
    padding-top: 6px;
    margin-bottom: 14px;
  }
  .tab-panel {
    scroll-margin-top: 12px;
  }

  /* 2) 모바일 기본 (< 768px): 전체 폭 100% + 터치 친화적 여백 */
  .app-shell,
  .container,
  .study-shell,
  .study-container,
  .page-wrap,
  .main-wrap,
  .content-wrap,
  main.content {
    width: 100% !important;
    max-width: 100% !important;
    margin-left: auto !important;
    margin-right: auto !important;
    box-sizing: border-box !important;
  }
  .bottom-nav,
  .tab-bar,
  .bottom-tabs,
  .vh-bottom-nav,
  nav[role="tablist"] {
    width: 100% !important;
    left: 0 !important;
    right: 0 !important;
    box-sizing: border-box !important;
  }

  /* 3) 태블릿 (768px ~ 1023px): max-width 760px 중앙 정렬 */
  @media (min-width: 768px) and (max-width: 1023px) {
    .app-shell,
    .container,
    .study-shell,
    .study-container,
    .page-wrap,
    .main-wrap,
    .content-wrap,
    main.content,
    .app,
    .wrap,
    .wrapper {
      width: 100% !important;
      max-width: 760px !important;
      margin-left: auto !important;
      margin-right: auto !important;
    }
    .tab-panel {
      padding: 20px 22px 28px !important;
    }
    .card,
    .summary-card,
    .info-card,
    .slide-card,
    .section-card,
    .infographic-card {
      padding-left: 22px !important;
      padding-right: 22px !important;
    }
    .card-face,
    .card-front,
    .card-back {
      padding: 22px 24px !important;
    }
    .bottom-nav,
    .tab-bar,
    .bottom-tabs,
    .vh-bottom-nav {
      padding-left: max(16px, calc((100vw - 760px) / 2)) !important;
      padding-right: max(16px, calc((100vw - 760px) / 2)) !important;
    }
    .bottom-nav-inner,
    .tab-bar-inner,
    .vh-tab-grid {
      max-width: 760px !important;
      margin-left: auto !important;
      margin-right: auto !important;
    }
  }

  /* 4) 데스크톱 (>= 1024px): max-width 980px 중앙 정렬 (390px/430px 모바일 고정 폭 해제) */
  @media (min-width: 1024px) {
    .app-shell,
    .container,
    .study-shell,
    .study-container,
    .page-wrap,
    .main-wrap,
    .content-wrap,
    main.content,
    .app,
    .wrap,
    .wrapper {
      width: 100% !important;
      max-width: 980px !important;
      margin-left: auto !important;
      margin-right: auto !important;
    }
    .tab-panel {
      padding: 24px 28px 34px !important;
    }
    .card,
    .summary-card,
    .info-card,
    .slide-card,
    .section-card,
    .infographic-card {
      padding-left: 26px !important;
      padding-right: 26px !important;
    }
    .card-face,
    .card-front,
    .card-back {
      padding: 26px 30px !important;
    }
    .bottom-nav,
    .tab-bar,
    .bottom-tabs,
    .vh-bottom-nav {
      padding-left: max(20px, calc((100vw - 980px) / 2)) !important;
      padding-right: max(20px, calc((100vw - 980px) / 2)) !important;
    }
    .bottom-nav-inner,
    .tab-bar-inner,
    .vh-tab-grid {
      max-width: 980px !important;
      margin-left: auto !important;
      margin-right: auto !important;
    }
  }
  /* 5) 아코디언 <summary> 화살표(▼) 줄바꿈 깨짐 방지 — 한 줄 가로 정렬 */
  details.accordion > summary,
  details > summary {
    display: flex !important;
    flex-direction: row !important;
    align-items: center !important;
    justify-content: flex-start !important;
    gap: 8px !important;
    list-style: none !important;
    cursor: pointer !important;
    text-align: left !important;
    line-height: 1.45 !important;
    flex-wrap: nowrap !important;
  }
  details > summary::-webkit-details-marker,
  details > summary::marker {
    display: none !important;
    content: "" !important;
  }
  details > summary:not(:has(.acc-arrow)):not(:has(.acc-chevron)):not(:has(.vh-acc-chev))::before {
    content: "▸";
    display: inline-flex;
    align-items: center;
    justify-content: center;
    flex-shrink: 0;
    font-size: 0.9em;
    line-height: 1;
    opacity: 0.85;
    transition: transform 0.2s ease;
  }
  details[open] > summary:not(:has(.acc-arrow)):not(:has(.acc-chevron)):not(:has(.vh-acc-chev))::before {
    transform: rotate(90deg);
  }
  details > summary > .acc-num,
  details > summary .acc-num {
    flex-shrink: 0 !important;
    display: inline-flex !important;
    align-items: center !important;
  }
  details > summary .acc-arrow,
  details > summary .acc-chevron,
  details > summary .vh-acc-chev {
    flex-shrink: 0 !important;
    display: inline-flex !important;
    align-items: center !important;
    margin-left: auto !important;
  }
  /* 6) 원본 모두 펼치기/접기 버튼이 있는 경우 중복 .vh-acc-bar 숨김 (JS 이중 안전장치 포함) */
  .summary-hint-row .toggle-all-btn,
  .summary-controls .toggle-all-btn {
    flex-shrink: 0;
    white-space: nowrap;
  }
</style>
<script id="vet-study-dedup-acc-v14">
(function () {
  function dedupAccBars() {
    var bars = document.querySelectorAll('.vh-acc-bar');
    for (var i = 0; i < bars.length; i++) {
      var bar = bars[i];
      var panel = bar.closest('.tab-panel, [role="tabpanel"], section') || document.body;
      var nativeBtn = panel.querySelector('#toggleAllAcc, .toggle-all-btn, [data-acc-toggle-all]');
      if (!nativeBtn) {
        var btns = panel.querySelectorAll('button');
        for (var j = 0; j < btns.length; j++) {
          if (btns[j].closest('.vh-acc-bar')) continue;
          var t = (btns[j].textContent || '').trim();
          if (/^모두\s*(펼치기|접기)$/.test(t)) { nativeBtn = btns[j]; break; }
        }
      }
      if (nativeBtn) {
        bar.remove();
      }
    }
  }
  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', dedupAccBars);
  } else {
    dedupAccBars();
  }
  setTimeout(dedupAccBars, 120);
})();
</script>
"""


def inject_responsive_v14(html_text: str, force_update: bool = False) -> tuple[str, bool]:
    """토픽 HTML에 기기간 자동 반응형 레이아웃 + 플래시카드 정렬 CSS(v13)를 중복 없이 주입."""
    if RESPONSIVE_V14_MARKER in html_text and not force_update:
        return html_text, False
    cleaned = RESPONSIVE_V14_BLOCK_RE.sub("\n", html_text)
    m = re.search(r"</head>", cleaned, flags=re.I)
    if m:
        updated = cleaned[: m.start()] + RESPONSIVE_V14_SNIPPET + "\n" + cleaned[m.start() :]
    else:
        m2 = re.search(r"</body>", cleaned, flags=re.I)
        if m2:
            updated = cleaned[: m2.start()] + RESPONSIVE_V14_SNIPPET + "\n" + cleaned[m2.start() :]
        else:
            updated = cleaned + "\n" + RESPONSIVE_V14_SNIPPET
    return updated, True


def postprocess_existing_topics(force_update: bool = False, dry_run: bool = False) -> int:
    """이미 내려받아진 topics/*.html에도 금지 문구 정화 + 아코디언 스크립트를 1회 자동 적용."""
    if not TOPICS_DIR.exists():
        return 0
    modified_count = 0
    for html_path in sorted(TOPICS_DIR.glob("*.html")):
        try:
            raw = html_path.read_text(encoding="utf-8", errors="replace")
        except Exception as exc:
            print(f"  [경고] 파일 읽기 실패: {html_path.name} ({exc})")
            continue

        cleaned, removed = sanitize_html(raw)
        updated, acc_added = inject_ui_v7(cleaned, force_update=force_update)
        updated, font_added = inject_font_scale_bridge(updated, force_update=force_update)
        updated, theme_added = inject_theme_bridge(updated, force_update=force_update)
        updated, resp_added = inject_responsive_v14(updated, force_update=force_update)
        acc_added = acc_added or font_added or theme_added or resp_added

        if removed or acc_added:
            modified_count += 1
            notes = []
            if removed:
                notes.append(f"금지 문구 {removed}건 제거")
            if acc_added:
                notes.append("UI v14 반응형·정렬·아코디언 통합 스니펫 적용")
            print(f"  [후처리] {html_path.name}: {', '.join(notes)}")
            if not dry_run:
                html_path.write_text(updated, encoding="utf-8")
    return modified_count


def download_drive_file(file_id: str, dest_path: Path, expected_kind: str) -> bool:
    """Google Drive 파일을 drive.usercontent.google.com에서 다운로드."""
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

    if b"accounts.google.com" in head_lower or b"servicelogin" in head_lower:
        print(f"  [건너뜀] 비공개 Drive 파일(공유 설정 필요): id={file_id}")
        return False

    if expected_kind == "mp3":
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

    text = content.decode("utf-8", errors="replace")
    if "<title>google drive" in text[:2000].lower() and "virus scan" in text[:3000].lower():
        print(f"  [건너뜀] Drive 확인 페이지 반환됨: id={file_id}")
        return False

    cleaned, removed_count = sanitize_html(text)
    if removed_count:
        print(f"  [정화] 금지 문구 {removed_count}건 제거 -> {dest_path.name}")

    cleaned, ui_added = inject_ui_v7(cleaned)
    if ui_added:
        print(f"  [UI v7] 4탭·아코디언·맨 위로 버튼·슬라이드 통일 적용 -> {dest_path.name}")

    cleaned, font_added = inject_font_scale_bridge(cleaned)
    if font_added:
        print(f"  [글자 크기] 공통 글자 크기 브리지 적용 -> {dest_path.name}")

    cleaned, theme_added = inject_theme_bridge(cleaned)
    if theme_added:
        print(f"  [다크 모드] 테마 동기화 브리지 적용 -> {dest_path.name}")

    cleaned, resp_added = inject_responsive_v14(cleaned)
    if resp_added:
        print(f"  [반응형 v14] 모바일·태블릿·데스크톱 반응형 + 카드 정렬 CSS 적용 -> {dest_path.name}")

    dest_path.parent.mkdir(parents=True, exist_ok=True)
    dest_path.write_text(cleaned, encoding="utf-8")
    return True


def load_existing_json() -> dict[str, dict]:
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


def sync(dry_run: bool = False, force: bool = False, force_reprocess: bool = False) -> int:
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

        prev = existing_map.get(topic_id, {})

        # 실제 저장소에 존재하는 파일만 경로로 기록 (404 원천 차단)
        verified_html_path = verify_repo_relpath(html_rel_path) or verify_repo_relpath(prev.get("htmlPath"))
        verified_audio_path = verify_repo_relpath(audio_rel_path) or verify_repo_relpath(prev.get("audioPath"))

        if html_rel_path and not verified_html_path:
            print(f"  [경고] HTML 파일 없음(404 방지 제외): {html_rel_path}")
        if audio_rel_path and not verified_audio_path:
            print(f"  [경고] MP3 파일 없음(404 방지 제외): {audio_rel_path}")

        html_ready = verified_html_path is not None
        audio_ready = verified_audio_path is not None

        # 실제 MP3 길이 계산 (mm:ss). 실패 시 시트/기존 값 정규화 사용
        audio_duration = ""
        if verified_audio_path:
            local_audio_check = REPO_ROOT / verified_audio_path.lstrip("./")
            audio_duration = probe_mp3_duration(local_audio_check)
        if not audio_duration:
            dur_match = DURATION_RE.search(audio_cell)
            raw_dur = dur_match.group(1).strip() if dur_match else str(prev.get("audioDuration") or "")
            audio_duration = normalize_duration_str(raw_dur)

        topic_entry = {
            "id": topic_id,
            "date": date_str,
            "dateKey": date_key,
            "session": "오후" if "오후" in date_str else "오전",
            "system": system or "기타",
            "title": title,
            "displayTitle": resolve_display_title(title),
            "originalTitle": title,
            "status": status or ("완료" if html_ready else "대기"),
            "references": refs,
            "htmlPath": verified_html_path,
            "htmlFileName": Path(verified_html_path).name if verified_html_path else "",
            "htmlDriveId": html_id or "",
            "htmlDriveUrl": f"https://drive.google.com/file/d/{html_id}/view" if html_id else "",
            "audioPath": verified_audio_path,
            "audioFileName": Path(verified_audio_path).name if verified_audio_path else "",
            "audioDriveId": audio_id or "",
            "audioDriveUrl": f"https://drive.google.com/file/d/{audio_id}/view" if audio_id else "",
            "audioDuration": audio_duration,
            "ready": html_ready,
            "pendingNote": "" if html_ready else "HTML 준비 중",
        }
        topics_out.append(topic_entry)

    # 기존에 내려받아진 HTML에도 아코디언·정화 일괄 적용 (이미 적용된 파일은 스킵)
    reprocessed = postprocess_existing_topics(force_update=force_reprocess, dry_run=dry_run)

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
        print(f"[DRY-RUN] topics.json 갱신 예정: 총 {len(topics_out)}건 / 후처리 대상 {reprocessed}건")
        return 0

    new_json = json.dumps(payload, ensure_ascii=False, indent=2) + "\n"
    prev_json = TOPICS_JSON_PATH.read_text(encoding="utf-8") if TOPICS_JSON_PATH.exists() else ""

    def strip_ts(raw: str) -> str:
        try:
            d = json.loads(raw)
            d.pop("updatedAt", None)
            return json.dumps(d, ensure_ascii=False, sort_keys=True)
        except Exception:
            return raw

    if strip_ts(new_json) != strip_ts(prev_json) or downloaded_html or downloaded_audio or reprocessed:
        TOPICS_JSON_PATH.write_text(new_json, encoding="utf-8")
        print(
            f"[완료] HTML 신규 {downloaded_html}건, MP3 신규 {downloaded_audio}건, "
            f"기존 HTML 후처리 {reprocessed}건, 총 {len(topics_out)}주제"
        )
    else:
        print("[완료] 변경사항 없음 (topics.json 유지)")

    return 0


def main() -> int:
    parser = argparse.ArgumentParser(description="Google Sheets -> GitHub Pages 자동 동기화")
    parser.add_argument("--dry-run", action="store_true", help="다운로드/파일쓰기 없이 파싱 결과만 확인")
    parser.add_argument("--force", action="store_true", help="기존 로컬 파일이 있어도 다시 다운로드")
    parser.add_argument("--force-reprocess", action="store_true", help="이미 적용된 아코디언 스니펫도 최신 버전으로 교체")
    args = parser.parse_args()
    try:
        return sync(dry_run=args.dry_run, force=args.force, force_reprocess=args.force_reprocess)
    except Exception as exc:
        print(f"[오류] 동기화 실패: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
