# promo_change_mail.py
# 2026-12-09  Jonghyun Park w/ Claude
# updated: 2026-12-29 - v1.16: 영역 비교 (AREA_COMPARE). 감지 전 mhtml 과 지금 페이지를 카드끼리 비교해 바뀐 카드 표,
#   탭별 AS-WAS / AS-IS, 전체 레이아웃을 싣는다. 캠페인 링크가 처음 걸린 카드는 신규로 표시한다.
# updated: 2026-12-18 - v1.15: 첫 hit 메일이 발송된 요소만 변경 알림에서 제외한다.
# (이전 버전 이력은 git history / GitHub Releases 참조 — 헤더에는 최근 2개 항목만 남긴다)
r"""
promo_change_mail — promo_link_checker 가 새로 캡처한 클릭 요소(신규 · 디자인변경)를 모아 메일로 알린다.

promo_link_checker 본체의 메일은 "그 sitecode 가 처음 hit 됐을 때" 한 번만 간다. 이미 hit 기록이 있는
sitecode 에서 새 배너가 붙거나 디자인이 바뀐 것은 캡처 · 리포트에만 남으므로, 그걸 따로 알리는 도구다.

동작
  1) 같은 폴더의 promo_link_checker_v*.py (최신 버전 1개) 를 불러와 설정값(OUTPUT_DIR · CAPTURE_DIR ·
     메일 제목 접두 · 폴더 이동 등)을 그대로 쓴다 — 캠페인 사본마다 이 파일만 복사하면 된다.
  2) output/_capture_state.json 에서 SINCE_DAYS 안에 처음 기록된 요소 중 KINDS(신규 · 디자인변경)만 고른다.
  3) 이미 보낸 요소(output/_change_mail_sent.json)는 빼고, 남은 게 있으면 메일 1통으로 묶어 보낸다.
  4) 보낸 요소를 기록한다 → 하루에 몇 번 돌려도 같은 요소는 다시 안 간다.

실행
  python promo_change_mail.py              보낼 게 있으면 보낸다
  python promo_change_mail.py --dry-run    보내지 않고 대상 · 본문만 확인 (output/_change_mail_preview.html)
  python promo_change_mail.py --day 2026-11-20 --resend   그날 요소를 보낸 기록과 상관없이 다시 보낸다
  python promo_change_mail.py --test       본인에게만 [TEST] 로 보낸다 (보낸 기록 안 남김)

메일 본문 = 종류별 절(KINDS 순서: 신규 → 디자인변경) 안에 sitecode 별 비교표 (페이지 · 구분 · 링크 · 전 · 후) — 전 / 후 칸에 요소 설명(날짜 · 카드 종류 · 크기 ·
  이미지 파일명 / 텍스트)과 캡처 이미지를 나란히. 같은 캡처 쌍을 공유하는 요소는 한 행으로 묶는다.
  - 디자인변경: 같은 링크의 **앞선 날짜** 기록이 있을 때만. 같은 날 같은 링크로 함께 잡힌 다른 요소(이미지 카드 ·
    텍스트 카드 등)는 checker 가 디자인변경으로 적어도 신규로 본다.
  - 신규: 전은 "— (신규)".

  작업 스케줄러에서 checker 작업의 **두 번째 동작**으로 등록한다 — 동작은 순서대로 돌므로 감지가 끝나면 바로 메일이 나간다.
"""
from __future__ import annotations

import argparse
import html
import importlib.util
import json
import re
import sys
from collections import defaultdict
from datetime import datetime, timedelta
from pathlib import Path

# ════════════════════════════ 사용자가 바꿔야 하는 부분 ════════════════════════════

# ─── 받는 사람 ─────────────────────────────────────────────────────
# 여러 명이면 세미콜론. 비우면 Outlook 기본 계정 = 자기 자신에게 보낸다.
# (checker 의 MAIL_TO 와 따로 둔다 — 첫 hit 는 팀, 변경 알림은 본인만 같은 식으로 나눌 수 있게)
CHANGE_MAIL_TO: str = ""

# ─── 대상 ─────────────────────────────────────────────────────────
# 알릴 요소 종류 — checker 의 KIND_LABELS 키 ("new" 신규 / "changed" 디자인변경 / "recapture" 재캡처)
KINDS: tuple[str, ...] = ("new", "changed")
# 오늘 포함 며칠 안에 처음 기록된 요소를 볼지 (1 = 오늘만). 보낸 기록이 있어 겹쳐도 다시 가지 않는다.
SINCE_DAYS: int = 1
# 첫 hit 메일로 발송이 확인된 요소만 뺀다. 구버전 기록은 기존 날짜 판정을 유지한다.
SKIP_FIRST_HIT_SITES: bool = True

# ─── 기간 진행중인데 감지 안 된 site (맨 위 요약에 한 줄) ──────────────
# 캠페인 일정 엑셀 — 올해 기간 안인데 checker 최신 결과에 hit(O)가 하나도 없는 site 를 요약에 적는다. 비우면 안 적는다.
SCHEDULE_XLSX: str = ""
SCHEDULE_SHEET: str = "MASTER"
# 머리글 행 번호 (SCHEDULE_SITE_HEADER 가 있는 행)
SCHEDULE_HEADER_ROW: int = 4
SCHEDULE_SITE_HEADER: str = "Site Code"
# 올해 기간 열 (시작, 끝) — 하나라도 오늘이 들어가면 진행중. 날짜가 아닌 칸('X' 등)은 무시
SCHEDULE_PERIOD_COLS: list[tuple[str, str]] = [("H", "I"), ("J", "K"), ("L", "M")]
# API 수기 제외 표시 열의 머리글 — 이 열이 'O' 인 site 는 '감지 안 됨' 에서 별도 줄(API 제외)로 뺀다.
# 비우거나 엑셀에 그 열이 없으면 전부 한 줄로 적는다.
SCHEDULE_API_EXCLUDE_HEADER: str = "api수기제외"

# ─── 제외 규칙으로 뺀 링크 (맨 위 요약 맨 아래 회색 한 줄) ──────────────
# checker 의 EXCLUDE_LINK_KEYWORDS 로 뺀 링크(캠페인 키워드에도 걸린 것)가 기간 안에 있으면 sitecode 별로 적는다.
# False 면 안 적는다. 기간 안에 제외된 링크가 없으면 줄 자체가 없다.
SHOW_EXCLUDED_LINKS: bool = True

# ─── 보내기 전 검토 ────────────────────────────────────────────────
# 디자인변경의 전 / 후 두 기록이 정말 같은 자리의 요소인지 요소 내용으로 확인한다.
# class, 텍스트, 크기, 이미지 유무, 메뉴 캡처 여부 중 REVIEW_MIN_MISMATCH 개 이상 다르면 의심 쌍.
# 의심 쌍이 있으면 팀에 보내지 않고 본인에게만 REVIEW_SUBJECT_TAG 제목으로 보낸다 (보낸 기록 안 남김).
# 확인 후 팀에 보내려면 --no-review 로 다시 실행 (다른 날이면 --day YYYY-MM-DD 도 같이).
# False 면 검토 결과를 표에 표시만 하고 평소대로 팀에 보낸다.
REVIEW_BEFORE_SEND: bool = True
REVIEW_MIN_MISMATCH: int = 2
# 전 / 후 크기(가로, 세로 각각)가 이 배수 넘게 차이 나면 크기가 다르다고 본다. 0 인 크기는 비교 안 함
REVIEW_SIZE_RATIO: float = 2.0
REVIEW_SUBJECT_TAG: str = "[CHECK]"

# ─── 메일 모양 ─────────────────────────────────────────────────────
# 제목 = checker 의 MAIL_SUBJECT_PREFIX + 아래 꼬리표. checker 접두를 그대로 쓰므로
# checker 가 실행될 때 받은 메일을 MAIL_MOVE_TO_FOLDER 로 같이 옮긴다.
SUBJECT_TAG: str = "[변경]"
# 보낸 뒤 받은편함에 도착할 때까지 최대 몇 초 기다렸다가 checker 의 MAIL_MOVE_TO_FOLDER 로 옮길지
MOVE_WAIT_SEC: int = 300
# 원본 캡처를 첨부로도 붙일지 (False 면 본문 이미지만 — 메일 용량이 절반 정도)
ATTACH_ORIGINALS: bool = True
# 요소 텍스트를 목록에 몇 자까지 적을지
TEXT_MAX_CHARS: int = 60
# 비교표에 전 / 후 캡처를 나란히 놓을 때 이미지 한 장의 가로(px)
COMPARE_IMAGE_WIDTH: int = 360
# 요소 class 에 들어 있는 문자열 → 표에 적을 카드 종류 (앞에서부터 먼저 맞는 것)
CARD_KINDS: dict[str, str] = {"image-link": "이미지 카드", "text-link": "텍스트 카드"}

# ─── 영역 비교 (AS-WAS / AS-IS) ───────────────────────────────────
# "off" = 안 씀 / "test" = --test, --dry-run 에서만 / "on" = 팀 메일에도.
# 비교할 mhtml 이 없거나 바뀐 카드를 못 찾은 페이지는 기존 전 / 후 표로 나간다.
AREA_COMPARE: str = "on"
# 페이지 → (매일 캡처 폴더, mhtml 파일 패턴). {site} = 소문자 sitecode, {SITE} = 대문자. 감지 시각 직전 파일을 AS-WAS 로 쓴다
AREA_WAS_SOURCES: dict[str, tuple[str, str]] = {
    "offer": (r"C:\path\to\page_capture\offer", "{SITE}/{SITE}_PC_offer_page_*.mhtml"),
    "home": (r"C:\path\to\page_capture\home", "{site}_*.mhtml"),
}
AREA_WAS_MAX_AGE_DAYS: int = 7           # 이보다 오래된 mhtml 과는 비교하지 않는다
AREA_WAS_TRIES: int = 3                  # 가장 최근 mhtml 이 이미 바뀐 뒤면 더 앞선 것을 몇 개까지 볼지
AREA_DETAIL_WIDTH: int = 860             # 바뀐 영역 확대 이미지 폭 (px)
AREA_LAYOUT_COL_WIDTH: int = 330         # 전체 레이아웃에서 한쪽 페이지 폭 (px)
AREA_LAYOUT_SLICE: int = 1500            # 전체 레이아웃 이미지를 이 높이마다 나눠 싣는다 (px)
AREA_PAGE_MAX_HEIGHT: int = 16000        # 전체 페이지를 한 장으로 찍는 최대 높이 (크롬 한계 16,384px)
AREA_FONT: str = r"C:\Windows\Fonts\malgunbd.ttf"
AREA_SUBFOLDER: str = "area_compare"     # OUTPUT_DIR 아래 비교 이미지 폴더 (같은 이름은 덮어쓴다)
# 탭 패널, 탭 제목, 카드 하나로 볼 요소
AREA_PANEL_SELECTOR: str = '[role="tabpanel"], [class*="__panel"]:not([class*="panel-wrap"])'
AREA_TAB_SELECTOR: str = '[role="tab"], [class*="tab__item-title"]'
# 카드는 앞의 것부터 찾는다 (class 에 card 가 든 이미지 링크, 글자 링크가 따로 카드가 되지 않게)
AREA_CARD_SELECTORS: list[str] = ['.swiper-slide', '[class*="__item"]', 'li', '[class*="card"]']
AREA_WORKERS: int = 2                    # 동시에 비교할 페이지 수

# ─── 파일 ─────────────────────────────────────────────────────────
# 같은 폴더에서 찾을 checker 파일 (여러 개면 버전이 가장 높은 것)
CHECKER_GLOB: str = "promo_link_checker_v*.py"
SENT_LOG_NAME: str = "_change_mail_sent.json"
PREVIEW_HTML_NAME: str = "_change_mail_preview.html"
# pythonw(작업 스케줄러)로 돌 때 출력 · 에러를 남길 로그 (매 실행 덮어씀)
RUN_LOG_NAME: str = "_change_mail_latest.log"

# ════════════════════════════════ 내부 사용 ════════════════════════════════
SCRIPT_DIR = Path(__file__).resolve().parent
_VERSION_RE = re.compile(r"_v(\d+)\.(\d+)\.py$")
_KIND_COLORS = {"new": "#c00", "changed": "#06c"}
_AREA_COLORS = {"was": "#C0504D", "now": "#0B7A53"}
_ITEM_SEP = '<hr style="border:0;border-top:1px dashed #ccc">'


# ── Outlook 연결 (2026-12-09) ─────────────────────────────────
# 화면에서 쓰는 새 Outlook(olk.exe)은 COM 을 지원하지 않아, 이 스크립트는 창 없는 클래식
# OUTLOOK.EXE(-Embedding)를 백그라운드로 띄워 쓴다. 이게 멈추면 Dispatch 가 끝없이 기다리므로
# 별도 프로세스로 먼저 응답을 확인하고, 시간 안에 답이 없으면 창 없는 OUTLOOK.EXE 만 종료 후 재시도한다.
# 클래식 Outlook 만 쓰는 PC 에서도 그대로 동작한다 (응답 확인이 바로 통과).
OUTLOOK_PROBE_TIMEOUT_SEC = 180     # 응답 확인 대기 (다른 스크립트의 긴 검색과 겹쳐도 오판하지 않게 넉넉히)
OUTLOOK_RESTART_WAIT_SEC = 15       # 종료 후 다시 띄우기 전 대기


def _outlook_app():
    import subprocess, sys as _sys, time as _time, win32com.client as _w
    exe = _sys.executable
    if exe.lower().endswith("pythonw.exe"):
        exe = exe[:-len("pythonw.exe")] + "python.exe"
    probe = ('import win32com.client as w; '
             'print(w.Dispatch("Outlook.Application").GetNamespace("MAPI").GetDefaultFolder(6).Name)')
    for attempt in (1, 2):
        try:
            r = subprocess.run([exe, "-c", probe], timeout=OUTLOOK_PROBE_TIMEOUT_SEC,
                               capture_output=True, creationflags=0x08000000)
            if r.returncode == 0 and r.stdout.strip():
                return _w.Dispatch("Outlook.Application")
            reason = "오류: " + r.stderr.decode("utf-8", "replace").strip()[-200:]
        except subprocess.TimeoutExpired:
            reason = f"{OUTLOOK_PROBE_TIMEOUT_SEC}초 응답 없음"
        print(f"⚠ Outlook 확인 실패 ({attempt}회차, {reason}) → 창 없는 OUTLOOK.EXE 재시작")
        ps = ("Get-CimInstance Win32_Process -Filter \"Name='OUTLOOK.EXE'\" | "
              "Where-Object { $_.CommandLine -match '-Embedding' } | "
              "ForEach-Object { Stop-Process -Id $_.ProcessId -Force }")
        subprocess.run(["powershell", "-NoProfile", "-Command", ps],
                       capture_output=True, timeout=60, creationflags=0x08000000)
        _time.sleep(OUTLOOK_RESTART_WAIT_SEC)
    raise RuntimeError("Outlook 연결 실패: 창 없는 OUTLOOK.EXE 를 재시작해도 응답 없음")


def load_checker():
    """같은 폴더의 promo_link_checker 를 모듈로 불러온다 (설정값 · 헬퍼 재사용)."""
    found = [p for p in SCRIPT_DIR.glob(CHECKER_GLOB) if _VERSION_RE.search(p.name)]
    if not found:
        sys.exit(f"❌ {SCRIPT_DIR} 에 {CHECKER_GLOB} 가 없습니다.")
    path = max(found, key=lambda p: tuple(int(x) for x in _VERSION_RE.search(p.name).groups()))
    spec = importlib.util.spec_from_file_location("promo_link_checker", path)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod, path


def _el_id(state_key: str, el_key: str, fp: str) -> str:
    return f"{state_key}|{el_key}|{fp}"


def load_json(path: Path) -> dict:
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except FileNotFoundError:
        return {}


def _classes(v: dict) -> set:
    return set((v.get("design") or {}).get("classes") or [])


def _element_score(a: dict, b: dict) -> tuple[int, int]:
    """두 기록이 얼마나 같은 자리의 요소인지: (겹치는 class 수, 메뉴 캡처 여부 일치).
    예: GNB 1단 메뉴(nv00-gnb-v5__l0-menu-link) 와 펼친 메뉴 카드(…l2-highlights-link) 는 0 개가 겹쳐 다른 요소로,
    KV 버튼 cta--white → cta--black 은 'cta', 'cta--outlined' 가 겹쳐 같은 요소로 본다.
    두 번째 값은 캡처 파일명의 '_menu_'(메뉴를 펼쳐 찍은 캡처) 여부가 같은지."""
    ca = set((a.get("design") or {}).get("classes") or [])
    cb = set((b.get("design") or {}).get("classes") or [])
    menu = ("_menu_" in Path(a.get("capture", "")).name) == ("_menu_" in Path(b.get("capture", "")).name)
    return len(ca & cb), int(menu)


def _previous(fps: dict, fp: str, first_seen: str) -> dict | None:
    """같은 링크의 직전 디자인 기록. 이번보다 **앞선 날짜**에 처음 기록된 것 중에서 고른다.
    같은 날 기록은 같은 실행에서 함께 발견된 다른 요소(같은 링크의 이미지 카드 · 텍스트 카드 등)라 전으로 보지 않는다.
    같은 링크에 요소가 여러 개면(GNB 1단 메뉴 + 펼친 메뉴 카드 + KV 버튼 등) **이번 요소와 가장 닮은 요소**
    (_element_score) 를 먼저, 그중 가장 늦은 기록을 고른다. 날짜만 보면 '전' 이 다른 요소의 캡처로 잡혀 비교 이미지가 어긋난다.
    둘 다 class 가 있는데 하나도 안 겹치는 기록은 다른 자리의 요소라 '전' 으로 보지 않는다
    (예: 새로 생긴 GNB 메뉴 링크에 전날 KV 버튼이 붙던 문제). 남는 게 없으면 None, 즉 신규로 본다."""
    cur = fps.get(fp) or {}
    cur_cls = _classes(cur)
    older = [v for f, v in fps.items() if f != fp and v.get("first_seen", "") < first_seen]
    if cur_cls:
        older = [v for v in older if not _classes(v) or _classes(v) & cur_cls]
    return max(older, key=lambda v: (_element_score(v, cur), v.get("first_seen", ""))) if older else None


def review_pair(r: dict) -> list[str]:
    """디자인변경 행의 전 / 후가 같은 요소인지 요소 내용으로 확인한다. 다른 항목 이름 목록.
    REVIEW_MIN_MISMATCH 개 미만이면 빈 목록 (텍스트만 바뀐 것처럼 실제 디자인변경일 수 있어서)."""
    b = r.get("before")
    if r.get("kind") != "changed" or not b:
        return []
    da, db = r.get("design") or {}, b.get("design") or {}
    out = []
    ca, cb = set(da.get("classes") or []), set(db.get("classes") or [])
    if ca and cb and not ca & cb:
        out.append("class")
    ta, tb = (da.get("text") or "").strip().lower(), (db.get("text") or "").strip().lower()
    if ta and tb and ta != tb:
        out.append("텍스트")
    sa, sb = list(da.get("size") or [0, 0]), list(db.get("size") or [0, 0])
    if all(sa) and all(sb) and any(max(x, y) / min(x, y) > REVIEW_SIZE_RATIO for x, y in zip(sa, sb)):
        out.append("크기")
    if bool(da.get("images")) != bool(db.get("images")):
        out.append("이미지 유무")
    if ("_menu_" in Path(r.get("capture", "")).name) != ("_menu_" in Path(b.get("capture", "")).name):
        out.append("메뉴 캡처")
    return out if len(out) >= REVIEW_MIN_MISMATCH else []


def collect(state: dict, days: set[str], sent: dict, resend: bool) -> dict[str, list[dict]]:
    """{sitecode: [요소 행, ...]} — days 안에 처음 기록됐고 아직 안 보낸 KINDS 요소. 행에 직전 기록(before)을 붙인다."""
    by_site: dict[str, list[dict]] = defaultdict(list)
    # first_mail 필드가 없는 구버전 기록용
    site_first: dict[str, str] = {}
    for state_key, bucket in state.items():
        sc = state_key.partition("|")[0]
        for fps in bucket.values():
            for v in fps.values():
                d = v.get("first_seen", "")
                if d and (sc not in site_first or d < site_first[sc]):
                    site_first[sc] = d
    for state_key, bucket in state.items():
        sc, _, page = state_key.partition("|")
        legacy_skip = site_first.get(sc, "") >= min(days)
        for el_key, fps in bucket.items():
            for fp, v in fps.items():
                if v.get("kind") not in KINDS or v.get("first_seen") not in days:
                    continue
                if SKIP_FIRST_HIT_SITES and (v.get("first_mail") == "sent" or
                                             ("first_mail" not in v and legacy_skip)):
                    continue
                eid = _el_id(state_key, el_key, fp)
                if eid in sent and not resend:
                    continue
                prev = _previous(fps, fp, v["first_seen"]) if v["kind"] != "new" else None
                # 앞선 날짜 기록이 없는 디자인변경 = 같은 실행의 같은 링크 다른 요소 → 신규로 본다
                kind = "new" if v["kind"] == "changed" and not prev else v["kind"]
                if kind not in KINDS:
                    continue
                by_site[sc].append({"id": eid, "page": page, "link": el_key, "kind": kind,
                                    "design": v.get("design") or {}, "capture": v.get("capture", ""),
                                    "first_seen": v["first_seen"], "before": prev})
    return by_site


def _commented_reasons(m) -> dict[str, str]:
    """checker SITECODES 에서 '#' 으로 막아 둔 sitecode → 괄호 표기. '/offer/ 없음' 사유면 'offer 없음'."""
    out = {}
    for line in (getattr(m, "SITECODES", "") or "").splitlines():
        s = line.strip()
        if not s.startswith("#"):
            continue
        parts = s.lstrip("#").split(None, 1)
        if not parts or not re.fullmatch(r"[a-z]{2}(?:_[a-z]{2,3})?|[a-z_]+", parts[0]):
            continue
        reason = parts[1] if len(parts) > 1 else ""
        if "offer" in reason.lower() and "없음" in reason:
            out[parts[0].lower()] = "offer 없음"
    return out


def undetected_sites(m, today: str) -> tuple[list[str], list[str]] | None:
    """일정 엑셀 기준 오늘 진행중인데 checker 오늘 결과에 hit(O)가 없는 sitecode — (일반, API 제외) 두 목록.
    항목 형태: "ua", "mn(offer 없음)". API 제외 = 일정 엑셀 SCHEDULE_API_EXCLUDE_HEADER 열이 'O' 인 site.
    괄호: offer 없음 = checker 에서 '/offer/ 없음' 사유로 주석 처리, 점검 목록 밖 = checker SITECODES 에 없음(그 밖의 주석 포함),
    오늘 결과 없음 = 목록엔 있는데 오늘 결과 행이 없음, 접속 실패 = 결과가 O/X 가 아닌 것(접근실패 등)만 있음.
    SCHEDULE_XLSX 가 비었거나 읽을 수 없으면 None (요약 줄을 안 적는다)."""
    if not SCHEDULE_XLSX.strip():
        return None
    try:
        import openpyxl
        from openpyxl.utils import column_index_from_string
        wb = openpyxl.load_workbook(SCHEDULE_XLSX, read_only=True, data_only=True)
        rows = list(wb[SCHEDULE_SHEET].iter_rows(min_row=SCHEDULE_HEADER_ROW, values_only=True))
        wb.close()
    except Exception as e:
        print(f"⚠ 일정 엑셀을 못 읽어 '감지 안 됨' 요약을 뺀다: {e}")
        return None
    header = [str(c).strip() if c is not None else "" for c in rows[0]]
    site_idx = header.index(SCHEDULE_SITE_HEADER)
    api_idx = header.index(SCHEDULE_API_EXCLUDE_HEADER) if SCHEDULE_API_EXCLUDE_HEADER in header else None
    if SCHEDULE_API_EXCLUDE_HEADER and api_idx is None:
        print(f"⚠ 일정 엑셀에 '{SCHEDULE_API_EXCLUDE_HEADER}' 열이 없어 API 제외 줄 없이 한 줄로 적는다.")
    pairs = [(column_index_from_string(a) - 1, column_index_from_string(b) - 1) for a, b in SCHEDULE_PERIOD_COLS]
    in_period: list[str] = []
    api_excluded: set[str] = set()
    for row in rows[1:]:
        sc = str(row[site_idx] or "").strip().lower() if site_idx < len(row) else ""
        if not sc:
            continue
        if api_idx is not None and api_idx < len(row) and str(row[api_idx] or "").strip().upper() == "O":
            api_excluded.add(sc)
        for a, b in pairs:
            s, e = (row[a] if a < len(row) else None), (row[b] if b < len(row) else None)
            if isinstance(s, datetime) and isinstance(e, datetime) and s.date().isoformat() <= today <= e.date().isoformat():
                in_period.append(sc)
                break
    # checker 오늘 결과 — 일일 리포트의 오늘 날짜 블록 첫 열(결과). 결과 CSV 는 완주하면 지워지므로 리포트를 본다.
    results: dict[str, set[str]] = defaultdict(set)
    try:
        wb = openpyxl.load_workbook(m.OUTPUT_DIR / m.DAILY_REPORT_NAME, read_only=True, data_only=True)
        rep = list(wb.active.iter_rows(values_only=True))
        wb.close()
        mmdd = today[5:7] + today[8:10]          # checker 의 run_date 형식 (%m%d)
        col = next((i for i, v in enumerate(rep[0]) if i >= m.REPORT_FIXED_COLS and str(v or "") == mmdd), None)
        if col is not None:
            for row in rep[2:]:
                if row[0] and col < len(row) and row[col] is not None:
                    results[str(row[0]).strip().lower()].add(str(row[col]).strip())
    except Exception as e:
        print(f"⚠ 일일 리포트를 못 읽음: {e}")
    if not results:
        print("⚠ checker 오늘 결과가 없어 '감지 안 됨' 요약을 뺀다.")
        return None
    checked = set(m.parse_sitecodes())
    reasons = _commented_reasons(m)
    main, api = [], []
    for sc in sorted(set(in_period)):
        got = results.get(sc)
        if sc not in checked:
            item = f"{sc}({reasons.get(sc, '점검 목록 밖')})"
        elif got is None:
            item = f"{sc}(오늘 결과 없음)"
        elif "O" not in got:
            item = sc + ("(접속 실패)" if any(x not in ("O", "X") for x in got) else "")
        else:
            continue
        (api if sc in api_excluded else main).append(item)
    return main, api


def excluded_links(m, days: list[str]) -> list[str]:
    """기간 안에 checker 가 EXCLUDE_LINK_KEYWORDS 로 뺀 링크 → ["gr: christmas theater 1건", ...].
    같은 링크는 하루 여러 번 · 여러 날 기록돼도 1건. 기록 파일이 없거나 SHOW_EXCLUDED_LINKS 가 False 면 빈 목록."""
    name = getattr(m, "EXCLUDED_LINK_LOG_NAME", "")
    if not SHOW_EXCLUDED_LINKS or not name:
        return []
    path = m.OUTPUT_DIR / name
    if not path.is_file():
        return []
    import csv
    links: dict[tuple[str, str], set[str]] = defaultdict(set)
    try:
        with open(path, encoding="utf-8-sig", newline="") as f:
            for r in csv.DictReader(f):
                if (r.get("checked_at") or "")[:10] in days:
                    links[(r["sitecode"], r["exclude_rule"])].add(r["link"])
    except Exception as e:
        print(f"⚠ 제외 링크 기록을 못 읽음: {e}")
        return []
    return [f"{sc}: {rule} {len(v)}건" for (sc, rule), v in sorted(links.items())]


def excluded_link_rows(m, days: list[str]) -> list[tuple[str, str, str]]:
    """기간 안에 제외 키워드로 뺀 링크 [(sitecode, 제외 규칙, URL), ...] — 중복 제거. 메일에 URL 까지 작게 적는 용."""
    name = getattr(m, "EXCLUDED_LINK_LOG_NAME", "")
    path = m.OUTPUT_DIR / name if name else None
    if not SHOW_EXCLUDED_LINKS or not path or not path.is_file():
        return []
    import csv
    rows: set[tuple[str, str, str]] = set()
    try:
        with open(path, encoding="utf-8-sig", newline="") as f:
            for r in csv.DictReader(f):
                if (r.get("checked_at") or "")[:10] in days:
                    rows.add((r["sitecode"], r["exclude_rule"], r["link"]))
    except Exception as e:
        print(f"⚠ 제외 링크 기록을 못 읽음: {e}")
        return []
    return sorted(rows)


def _desc(design: dict, first_seen: str, esc) -> str:
    """요소 한 줄 설명 — 날짜 · 카드 종류 · 크기 + 이미지 파일명 또는 텍스트."""
    classes = " ".join(design.get("classes") or [])
    kind = next((name for key, name in CARD_KINDS.items() if key in classes), classes or "요소")
    size = design.get("size") or []
    size_s = f" {size[0]}×{size[1]}" if len(size) == 2 else ""
    if size_s and not any(size):
        size_s = " (숨김 0×0)"
    imgs = [Path(str(u).split("?", 1)[0]).name for u in design.get("images") or []]
    text = (design.get("text") or "")[:TEXT_MAX_CHARS]
    detail = (f'<br>이미지: {esc(", ".join(imgs))}' if imgs else "") + (f'<br>텍스트: "{esc(text)}"' if text else "")
    return f'<b>{esc(first_seen)}</b> · {esc(kind)}{esc(size_s)}<span style="color:#555">{detail}</span>'


# ── 영역 비교 (AS-WAS / AS-IS) ─────────────────────────────────
# 매일 도는 페이지 캡처(mhtml)에서 감지 직전 상태를, 지금 연 페이지에서 바뀐 상태를 읽어 같은 자리의 카드끼리 맞춰 본다.
# 안 열린 탭 안의 카드도 mhtml 에 들어 있어 비교된다 (캡처 이미지만으로는 알 수 없다).
_AREA_COLLECT_JS = r"""
(cfg) => {
  const H = el => el.getBoundingClientRect().height, cls = el => (el.className || '').toString();
  const SKIP_TAG = ['SCRIPT','STYLE','NOSCRIPT','HEADER','FOOTER','NAV','IFRAME'];
  const SKIP_RE = /(^|[\s_-])(gnb|footer|header|breadcrumb|cookie|truste|chatbot|floating|fab)([\s_-]|$)/i;
  const typeOf = el => cls(el).trim().split(/\s+/)[0] || (el.id ? '#' + el.id : el.tagName.toLowerCase());
  const vis = el => [...el.children].filter(c => H(c) >= cfg.minH && !SKIP_TAG.includes(c.tagName) && !SKIP_RE.test(cls(c) + ' ' + (c.id || '')));
  const tidy = s => (s || '').trim().replace(/\s+/g, ' ');
  let root = document.querySelector('#content') || document.querySelector('#container') || document.querySelector('main') || document.body;
  for (let i = 0; i < 30; i++) {
    const v = vis(root);
    if (v.length >= 3 || !v.length) break;
    root = v.sort((a, b) => H(b) - H(a))[0];
  }
  let items = [];
  for (const el of vis(root)) {
    const inner = vis(el);
    if (/(wrap|responsivegrid|aem-Grid$)/i.test(typeOf(el)) && inner.length >= 2) items.push(...inner); else items.push(el);
  }
  return items.map((el, i) => {
    el.setAttribute('data-pcm-comp', i);
    const panels = [...el.querySelectorAll(cfg.panel)].filter((p, _, all) => !all.some(o => o !== p && o.contains(p)));
    const tabs = [...el.querySelectorAll(cfg.tab)].filter((t, _, all) => !all.some(o => o !== t && t.contains(o)));
    panels.forEach((p, k) => p.setAttribute('data-pcm-panel', i + '-' + k));
    if (tabs.length === panels.length) tabs.forEach((t, k) => t.setAttribute('data-pcm-tab', i + '-' + k));
    const cards = [], seen = new Set();
    for (const a of el.querySelectorAll('a[href]')) {
      if (a.closest('.swiper-slide-duplicate')) continue;
      const c = cfg.card.map(q => a.closest(q)).find(x => x && x !== el && el.contains(x)) || a;
      if (seen.has(c)) continue;
      seen.add(c);
      const p = a.closest('[data-pcm-panel]'), t = c.querySelector('[class*="title"], [class*="headline"], h2, h3, h4');
      const im = c.querySelector('img'), full = tidy(c.textContent), title = tidy(t && t.textContent);
      c.setAttribute('data-pcm-card', i + '-' + cards.length);
      cards.push({n: cards.length, panel: p ? +p.getAttribute('data-pcm-panel').split('-')[1] : -1, link: a.href,
                  img: im ? (im.getAttribute('data-desktop-src') || im.getAttribute('data-src') || im.currentSrc || im.src || '') : '',
                  title: title || (full.length > 110 ? full.slice(0, 110) + '…' : full), text: full});
    }
    return {i, type: typeOf(el), head: tidy((el.innerText || '').trim().split('\n')[0]).slice(0, 80),
            tabs: tabs.length === panels.length ? tabs.map(t => tidy(t.textContent)) : [], cards};
  });
}
"""
# 안 열린 탭을 강제로 편다 (mhtml 은 스크립트가 안 돌아 눌러도 안 열린다)
_AREA_OPEN_JS = r"""
([comp, k]) => {
  for (const p of document.querySelectorAll(`[data-pcm-panel^="${comp}-"]`))
    p.style.setProperty('display', p.getAttribute('data-pcm-panel') === `${comp}-${k}` ? 'block' : 'none', 'important');
  for (const t of document.querySelectorAll(`[data-pcm-tab^="${comp}-"]`)) {
    const on = t.getAttribute('data-pcm-tab') === `${comp}-${k}`;
    for (const x of [t, t.parentElement, ...t.children]) {            // 원래 열려 있던 탭의 표시를 옮긴다
      if (x.hasAttribute('aria-selected')) x.setAttribute('aria-selected', on);
      if (!on) x.className = (x.className || '').toString().split(/\s+/).filter(c => !/active|selected/i.test(c)).join(' ');
      x.style.setProperty('border-bottom-color', 'transparent', 'important');
      x.style.setProperty('text-decoration', 'none', 'important');
    }
    t.style.setProperty('font-weight', on ? '700' : '400', 'important');
    t.style.setProperty('box-shadow', on ? 'inset 0 -3px 0 #000' : 'none', 'important');
  }
}
"""
_AREA_LAZY_JS = r"""
(sel) => [...document.querySelectorAll(sel + ' img')].map((m, i) => {
  m.setAttribute('data-pcm-img', i);
  const u = m.getAttribute('data-desktop-src') || m.getAttribute('data-src') || m.currentSrc || m.src || '';
  return {i, ok: m.complete && m.naturalWidth > 1 && !!(m.currentSrc || m.src), u: u.startsWith('//') ? 'https:' + u : u};
}).filter(x => !x.ok && x.u.startsWith('http'))
"""
_AREA_UNSTICK_JS = r"""
() => { for (const el of document.querySelectorAll('body *')) {
  const p = getComputedStyle(el).position;
  if (p === 'fixed') el.style.setProperty('opacity', '0', 'important');
  else if (p === 'sticky') el.style.setProperty('position', 'relative', 'important');
} }
"""
_AREA_RECT_JS = r"""
(sel) => [...document.querySelectorAll(sel)].map(e => { const r = e.getBoundingClientRect();
  return [e.getAttribute('data-pcm-card') || e.getAttribute('data-pcm-comp'), Math.round(r.left + scrollX), Math.round(r.top + scrollY), Math.round(r.width), Math.round(r.height)]; })
"""


def _area_was_files(sc: str, page: str, before_ts: float) -> list[Path]:
    """감지 시각보다 앞선 mhtml, 최신순 AREA_WAS_TRIES 개 (AREA_WAS_MAX_AGE_DAYS 안)."""
    folder, pattern = AREA_WAS_SOURCES.get(page, ("", ""))
    if not folder or not Path(folder).is_dir():
        return []
    found = [p for p in Path(folder).glob(pattern.format(site=sc, SITE=sc.upper()))
             if before_ts - AREA_WAS_MAX_AGE_DAYS * 86400 < p.stat().st_mtime < before_ts]
    return sorted(found, key=lambda p: p.stat().st_mtime, reverse=True)[:AREA_WAS_TRIES]


def _img_name(url: str) -> str:
    return url.split("?", 1)[0].rsplit("/", 1)[-1]


def _letters(s: str) -> str:
    return "".join(ch for ch in s.lower() if ch.isalpha())


def _is_detected(m, card: dict, rows: list[dict]) -> bool:
    """카드가 이번에 감지된 요소인지. 링크가 같고 이미지 파일명이나 글자가 맞아야 한다
    (같은 링크를 쓰는 기존 띠배너 등을 바뀐 것으로 적지 않게)."""
    for r in rows:
        if m.element_key(card["link"]) != r["link"]:
            continue
        d = r["design"]
        if card["img"] and _img_name(card["img"]).lower() in {_img_name(str(u)).lower() for u in d.get("images") or []}:
            return True
        t = _letters(d.get("text") or "")[:40]
        if len(t) >= 6 and t in _letters(card["text"]):
            return True
    return False


def _area_diff(m, was: list[dict], now: list[dict], rows: list[dict]) -> list[dict]:
    """감지된 링크가 있는 영역(컴포넌트 × 탭)에서 같은 자리의 카드끼리 비교 → 바뀐 영역 목록."""
    used: set[int] = set()
    areas = []
    for nc in now:
        # 같은 종류 중 제목이 같은 것 먼저, 없으면 순서대로
        same = [w for w in was if w["type"] == nc["type"] and w["i"] not in used]
        wc = next((w for w in same if w["head"] == nc["head"]), same[0] if same else None)
        if wc:
            used.add(wc["i"])
        for k in sorted({c["panel"] for c in nc["cards"] if _is_detected(m, c, rows)}):
            tab = nc["tabs"][k] if 0 <= k < len(nc["tabs"]) else ""
            wk = wc["tabs"].index(tab) if wc and tab in wc["tabs"] else k
            left = [c for c in wc["cards"] if c["panel"] == wk] if wc else []
            right = [c for c in nc["cards"] if c["panel"] == k]
            sig = lambda c: (c["link"], c["text"], _img_name(c["img"]))
            pool = [sig(c) for c in left]
            changes = []
            for pos, c in enumerate(right):
                if sig(c) in pool or not _is_detected(m, c, rows):
                    continue                        # 자리만 옮긴 카드, 캠페인과 상관없는 카드는 뺀다
                b = left[pos] if pos < len(left) else None
                if b and sig(b) in [sig(x) for x in right]:
                    b = None                        # 그 자리의 전 카드는 다른 자리에 그대로 있다
                changes.append({"was": b, "now": c})
            if changes:
                areas.append({"was_comp": wc, "now_comp": nc, "was_panel": wk, "panel": k, "tab": tab, "changes": changes})
    return areas


def _area_shot(page):
    """지금 상태의 전체 페이지를 PIL 이미지로 (한 장이 오래 걸려 상태마다 한 번만 찍고 잘라 쓴다)."""
    import io
    from PIL import Image
    h = min(page.evaluate("Math.ceil(document.documentElement.scrollHeight)"), AREA_PAGE_MAX_HEIGHT)
    data = page.screenshot(full_page=True, clip={"x": 0, "y": 0, "width": page.viewport_size["width"], "height": h},
                           type="jpeg", quality=92)
    return Image.open(io.BytesIO(data)).convert("RGB")


def _area_open(ctx, page, comp: int, panel: int) -> None:
    """탭을 펴고 그 안의 덜 뜬 이미지를 채운다."""
    import base64
    if panel >= 0:
        try:                                        # 실제 페이지는 눌러야 슬라이드 폭이 다시 계산된다
            if not page.url.startswith("file:"):
                page.locator(f'[data-pcm-tab="{comp}-{panel}"]').first.click(timeout=3_000)
                page.wait_for_timeout(800)
        except Exception:
            pass
        page.evaluate(_AREA_OPEN_JS, [comp, panel])
    sel = f'[data-pcm-panel="{comp}-{panel}"]' if panel >= 0 else f'[data-pcm-comp="{comp}"]'
    for x in page.evaluate(_AREA_LAZY_JS, sel):
        try:
            r = ctx.request.get(x["u"], timeout=10_000)
            if r.ok:
                src = f"data:{r.headers.get('content-type', 'image/jpeg')};base64,{base64.b64encode(r.body()).decode()}"
                page.evaluate("([s, i, u]) => { const m = document.querySelector(`${s} img[data-pcm-img=\"${i}\"]`); "
                              "m.removeAttribute('srcset'); m.src = u; for (const [k, v] of [['opacity', '1'], ['visibility', 'visible']]) m.style.setProperty(k, v, 'important'); }", [sel, x["i"], src])
        except Exception:
            pass
    page.wait_for_timeout(500)


def _area_font(size: int):
    from PIL import ImageFont
    try:
        return ImageFont.truetype(AREA_FONT, size)
    except OSError:
        return ImageFont.load_default()


def _area_box(draw, box, label: str, color: str, font, width: int) -> None:
    x1, y1, x2, y2 = box
    draw.rectangle(box, outline=color, width=width)
    l, t, r, b = draw.textbbox((0, 0), label, font=font)
    draw.rectangle((x1, y1, x1 + r - l + 14, y1 + b - t + 10), fill=color)
    draw.text((x1 + 7 - l, y1 + 5 - t), label, fill="white", font=font)


def _area_detail(ctx, page, comp: dict, panel: int, marks: dict[int, int], color: str):
    """탭을 편 컴포넌트를 찍고 바뀐 카드에 번호 테두리. marks = {카드 n: 번호}
    반환: (컴포넌트 이미지, 전체 페이지 이미지, 그때의 컴포넌트 좌표)"""
    from PIL import ImageDraw
    i = comp["i"]
    _area_open(ctx, page, i, panel)
    rect = page.evaluate(_AREA_RECT_JS, f'[data-pcm-comp="{i}"]')[0][1:]
    sheet = _area_shot(page)
    im = sheet.crop((rect[0], rect[1], min(rect[0] + rect[2], sheet.width), min(rect[1] + rect[3], sheet.height)))
    rects = {int(x[0]): x[1:] for x in page.evaluate(_AREA_RECT_JS, "[data-pcm-comp]")}
    d, font = ImageDraw.Draw(im), _area_font(26)
    for key, x, y, w, h in page.evaluate(_AREA_RECT_JS, f'[data-pcm-card^="{i}-"]'):
        no = marks.get(int(key.split("-")[1]))
        x, y = x - rect[0], y - rect[1]
        if no and w > 5 and h > 5 and x < im.width - 5:
            _area_box(d, (max(x, 2), max(y, 2), min(x + w, im.width - 3), min(y + h, im.height - 3)), str(no), color, font, 5)
    return im, sheet, rects


def _area_layout(sheets: dict, was: list[dict], now: list[dict], areas: list[dict]):
    """페이지 전체를 좌우로. 같은 영역은 같은 높이에 맞추고, 바뀐 영역만 진하게 + 테두리, 나머지는 흐리게.
    바뀐 탭이 여럿이면 그 영역 자리에 탭 화면을 이어 붙인다."""
    from difflib import SequenceMatcher
    from PIL import Image, ImageDraw
    w, gap, pad, bar = AREA_LAYOUT_COL_WIDTH, 24, 3, 24
    font = _area_font(13)
    hot = {"was": {a["was_comp"]["i"]: a for a in areas if a["was_comp"]}, "now": {a["now_comp"]["i"]: a for a in areas}}
    n_of = lambda side, i: sum(len(a["changes"]) for a in areas if (a[side + "_comp"] or {}).get("i") == i)
    tiles = {}
    for side, comps in (("was", was), ("now", now)):
        sheet, rects = sheets[side]
        for c in comps:
            x, y, cw, ch = rects.get(c["i"], (0, 0, 0, 0))
            if cw < 5 or ch < 5 or y >= sheet.height:
                continue
            im = sheet.crop((max(x, 0), max(y, 0), min(x + cw, sheet.width), min(y + ch, sheet.height)))
            if c["i"] in hot[side]:                 # 번호 테두리가 그려진 탭 화면들
                shots = [a["ims"][side] for a in areas if (a[side + "_comp"] or {}).get("i") == c["i"]]
                im = Image.new("RGB", (max(p.width for p in shots), sum(p.height for p in shots)), "white")
                yy = 0
                for p in shots:
                    im.paste(p, (0, yy))
                    yy += p.height
            im = im.resize((w, max(1, round(im.height * w / im.width))), Image.LANCZOS)
            tiles[side, c["i"]] = im if c["i"] in hot[side] else Image.blend(im, Image.new("RGB", im.size, "white"), 0.6)
    rows = []
    for op, i1, i2, j1, j2 in SequenceMatcher(None, [c["type"] for c in was], [c["type"] for c in now], autojunk=False).get_opcodes():
        if op == "equal":
            rows += [([was[i1 + k]], [now[j1 + k]]) for k in range(i2 - i1)]
        else:
            rows.append((was[i1:i2], now[j1:j2]))
    placed, y = [], 0
    for left, right in rows:
        ends = [y]
        for x, side, col in ((0, "was", left), (w + gap, "now", right)):
            yy = y
            for c in col:
                im = tiles.get((side, c["i"]))
                if im:
                    yy += bar if c["i"] in hot[side] else 0
                    placed.append((x, yy, im, side, c["i"]))
                    yy += im.height + pad
            ends.append(yy)
        y = max(ends)
    out = Image.new("RGB", (w * 2 + gap, max(y, 1)), "#E9EDF0")
    d = ImageDraw.Draw(out)
    for x, yy, im, side, i in placed:
        out.paste(im, (x, yy))
        if i in hot[side]:
            color = _AREA_COLORS[side]
            d.rectangle((x, yy - bar, x + w - 1, yy), fill=color)
            d.rectangle((x, yy - bar, x + w - 1, yy + im.height - 1), outline=color, width=4)
            d.text((x + 8, yy - bar + 4), f"바뀐 영역 - 카드 {n_of(side, i)}개", fill="white", font=font)
    return out


def _mark_rows(m, sc: str, areas: list[dict], rows: list[dict]) -> set[str]:
    """바뀐 카드에 구분(kind)을 적고, 그 카드에 해당하는 감지 행의 id 를 돌려준다.
    전 카드가 없거나 캠페인 링크가 아니었으면 신규다. checker 는 페이지 안에 같은 링크가 이미 있으면 디자인변경으로 적으므로 여기서 바로잡는다."""
    rules = m.rules_for_site(m.parse_keyword_rules(), sc)
    done: dict[str, set[str]] = defaultdict(set)
    for ch in (ch for a in areas for ch in a["changes"]):
        was = ch["was"]
        was_campaign = was and (m.element_key(was["link"]) == m.element_key(ch["now"]["link"]) or m.match_rules(was["link"], rules))
        ch["kind"] = "changed" if was_campaign else "new"
        for r in rows:
            if _is_detected(m, ch["now"], [r]):
                done[r["id"]].add(ch["kind"])
    for r in rows:
        if r["id"] in done:
            r["review"] = []                        # 같은 자리끼리 비교했으므로 전 / 후 의심 검토는 필요 없다
            if done[r["id"]] == {"new"} and "new" in KINDS:
                r["kind"] = "new"
    return set(done)


def area_compare(m, sc: str, page_key: str, rows: list[dict], out_dir: Path) -> dict | None:
    """sitecode/페이지 하나의 영역 비교. 비교할 수 없으면 None (기존 전 / 후 표를 쓴다)."""
    caps = [m._capture_path(r["capture"]) for r in rows if r["capture"]]
    caps = [p for p in caps if p.is_file()]
    if not caps:
        return None
    files = _area_was_files(sc, page_key, min(p.stat().st_mtime for p in caps))
    if not files:
        print(f"   {sc}/{page_key}: 감지 전 페이지 캡처(mhtml)가 없어 영역 비교 생략")
        return None
    import shutil
    import tempfile
    session = m._get_thread_session()
    ctxs = []
    with tempfile.TemporaryDirectory() as tmp:
        try:
            def open_page(url: str):
                kw = {"locale": m.BROWSER_LOCALE, "viewport": m.BROWSER_VIEWPORT}
                if m.BROWSER_USER_AGENT:
                    kw["user_agent"] = m.BROWSER_USER_AGENT
                ctx = session._browser.new_context(**kw)
                ctxs.append(ctx)
                ctx.set_default_timeout(m.BROWSER_TIMEOUT_MS)
                p = ctx.new_page()
                p.goto(url, wait_until="domcontentloaded")
                if url.startswith("http"):
                    m._dismiss_cookie_popup(p, sc)
                    m._scroll_through(p)
                p.wait_for_timeout(1500)
                p.evaluate(_AREA_UNSTICK_JS)
                return ctx, p, p.evaluate(_AREA_COLLECT_JS, cfg)

            cfg = {"minH": 40, "panel": AREA_PANEL_SELECTOR, "tab": AREA_TAB_SELECTOR, "card": AREA_CARD_SELECTORS}
            url = m.build_url(sc, page_key)
            now_ctx, now_page, now = open_page(url)
            if not m._same_page(url, now_page.url):
                print(f"   {sc}/{page_key}: 다른 URL 로 넘어가 영역 비교 생략 ({now_page.url})")
                return None
            areas = []
            for k, src in enumerate(files):         # 가장 최근 캡처가 이미 바뀐 뒤면 더 앞선 것과 비교한다
                local = Path(tmp) / f"was{k}.mhtml"     # 경로의 '#', 공백 때문에 짧은 이름으로 복사해서 연다
                shutil.copyfile(src, local)
                was_ctx, was_page, was = open_page(local.as_uri())
                areas = _area_diff(m, was, now, rows)
                if areas:
                    break
            if not areas:
                print(f"   {sc}/{page_key}: {files[-1].name} 까지 비교해 바뀐 카드를 못 찾음 → 기존 전 / 후 표 사용")
                return None
            out_dir.mkdir(parents=True, exist_ok=True)
            sheets: dict = {}
            stamp, no = f"{sc}_{page_key}", 0
            for k, a in enumerate(areas):
                for ch in a["changes"]:
                    no += 1
                    ch["no"] = no
                a["shots"], a["ims"] = {}, {}
                for side, ctx, p in (("was", was_ctx, was_page), ("now", now_ctx, now_page)):
                    comp = a[side + "_comp"]
                    if not comp:
                        continue
                    marks = {ch[side]["n"]: ch["no"] for ch in a["changes"] if ch[side]}
                    im, sheet, rects = _area_detail(ctx, p, comp, a["was_panel"] if side == "was" else a["panel"], marks,
                                                    _AREA_COLORS[side])
                    a["ims"][side] = im
                    sheets.setdefault(side, (sheet, rects))
                    im = im.resize((AREA_DETAIL_WIDTH, round(im.height * AREA_DETAIL_WIDTH / im.width)))
                    a["shots"][side] = out_dir / f"{stamp}_area{k + 1}_{side}.jpg"
                    im.save(a["shots"][side], quality=85)
            if "was" not in sheets:                 # 영역 자체가 새로 생겼으면 전 페이지를 그대로 찍는다
                sheets["was"] = (_area_shot(was_page), {int(x[0]): x[1:] for x in was_page.evaluate(_AREA_RECT_JS, "[data-pcm-comp]")})
            whole, layout = _area_layout(sheets, was, now, areas), []
            for top in range(0, whole.height, AREA_LAYOUT_SLICE):       # 긴 이미지는 Outlook 이 잘라 보여 줘서 나눠 넣는다
                layout.append(out_dir / f"{stamp}_layout{len(layout) + 1}.jpg")
                whole.crop((0, top, whole.width, min(top + AREA_LAYOUT_SLICE, whole.height))).save(layout[-1], quality=80)
            ids = _mark_rows(m, sc, areas, rows)
            print(f"   {sc}/{page_key}: {src.name} 과 비교, 바뀐 카드 {no}개")
            return {"areas": areas, "layout": layout, "n": no, "hits": len(ids), "ids": ids, "url": m.build_url(sc, page_key),
                    "was_at": datetime.fromtimestamp(src.stat().st_mtime).strftime("%m-%d %H:%M"),
                    "now_at": datetime.now().strftime("%m-%d %H:%M"),
                    "found_at": datetime.fromtimestamp(min(p.stat().st_mtime for p in caps)).strftime("%m-%d %H:%M")}
        except Exception as e:
            print(f"⚠ {sc}/{page_key}: 영역 비교 실패 → 기존 전 / 후 표 사용: {str(e).splitlines()[0][:200]}")
            return None
        finally:
            for ctx in ctxs:
                try:
                    ctx.close()
                except Exception:
                    pass
            m._close_thread_session()               # 세션은 스레드마다 따로라 이 스레드 안에서 닫는다


def _area_html(sc: str, page_key: str, res: dict, add_image) -> str:
    """영역 비교 한 페이지 분: 한 줄 요약 → 바뀐 카드 표 → 탭별 AS-WAS / AS-IS → 전체 레이아웃."""
    esc = html.escape
    td = 'style="border:1px solid #ccc;padding:5px 7px;vertical-align:top"'
    th = 'style="border:1px solid #ccc;padding:5px 7px;background:#f2f2f2;text-align:left"'

    def card(c: dict | None, other: dict | None, color: str) -> str:
        if not c:
            return '<span style="color:#888">(없던 카드)</span>'
        bold = "font-weight:bold;" if not other or other["title"] != c["title"] else ""
        short = re.sub(r"^https?://(www\.)?[^/]+", "", c["link"])
        lst = f"color:{color};font-weight:bold" if not other or other["link"] != c["link"] else "color:#888"
        return (f'<span style="{bold}">{esc(c["title"])}</span><br>'
                f'<a href="{esc(c["link"], quote=True)}" style="font-size:8.5pt;{lst}">{esc(short)}</a>')

    names = [f"{a['now_comp']['head']}{' > ' + a['tab'] + ' 탭' if a['tab'] else ''}" for a in res["areas"]]
    def tag(ch: dict) -> str:
        text = ("디자인변경" if ch["kind"] == "changed" else "신규 (없던 카드)" if not ch["was"] else "신규 (다른 링크 → 캠페인 링크)")
        return f'<br><b style="font-size:8.5pt;color:{_KIND_COLORS.get(ch["kind"], "#666")}">{text}</b>'

    parts = [f'<p style="margin:6px 0 8px"><a href="{esc(res["url"], quote=True)}">{esc(res["url"])}</a><br>'
             f'<b>바뀐 카드 {res["n"]}개</b> (감지된 클릭 요소 {res["hits"]}건): ' + ", ".join(f"{esc(n)} {len(a['changes'])}개" for n, a in zip(names, res["areas"]))
             + f'<br><span style="color:#888;font-size:9pt">AS-WAS = {res["was_at"]} 페이지 캡처, 감지 {res["found_at"]}, '
               f'AS-IS = {res["now_at"]} 에 연 페이지</span></p>',
             f'<table style="border-collapse:collapse;font-size:9.5pt;margin:4px 0 10px" width="{AREA_DETAIL_WIDTH}">'
             f'<tr><th {th} width="30">번호</th><th {th} width="120">영역</th><th {th}>AS-WAS</th><th {th}>AS-IS</th></tr>']
    for a in res["areas"]:
        for i, ch in enumerate(a["changes"]):
            span = f'<td {td} rowspan="{len(a["changes"])}">{esc(a["now_comp"]["head"])}<br><b>{esc(a["tab"])}</b></td>' if not i else ""
            parts.append(f'<tr><td {td} align="center"><b>{ch["no"]}</b></td>{span}<td {td}>{card(ch["was"], ch["now"], _AREA_COLORS["was"])}</td>'
                         f'<td {td}>{card(ch["now"], ch["was"], _AREA_COLORS["now"])}{tag(ch)}</td></tr>')
    parts.append("</table>")
    for name, a in zip(names, res["areas"]):
        for side, label, at in (("was", "AS-WAS", res["was_at"]), ("now", "AS-IS", res["now_at"])):
            if side in a["shots"]:
                parts.append(f'<p style="margin:10px 0 2px"><b style="color:{_AREA_COLORS[side]}">{label}</b> {esc(name)} '
                             f'<span style="color:#888;font-size:9pt">({at})</span></p>'
                             f'<img src="cid:{add_image(a["shots"][side])}" width="{AREA_DETAIL_WIDTH}" style="border:1px solid #ccc">')
    lw = AREA_LAYOUT_COL_WIDTH * 2 + 24
    parts.append(f'<p style="margin:16px 0 4px"><b>페이지 전체에서 바뀐 위치</b> '
                 f'<span style="color:#888;font-size:9pt">흐린 부분은 감지 대상이 아닌 영역</span></p>'
                 f'<table cellspacing="0" cellpadding="0" width="{lw}" style="border-collapse:collapse"><tr style="background:#eee">'
                 f'<th width="50%" style="padding:4px 0">AS-WAS ({res["was_at"]})</th><th width="50%" style="padding:4px 0">AS-IS ({res["now_at"]})</th></tr>'
                 + "".join(f'<tr><td colspan="2" style="padding:0;font-size:0;line-height:0"><img src="cid:{add_image(p)}" width="{lw}" '
                           f'style="display:block;border:0"></td></tr>' for p in res["layout"]) + "</table>")
    return "".join(parts)


def build_html(m, by_site: dict[str, list[dict]], days: list[str],
               undetected: tuple[list[str], list[str]] | None = None,
               excluded: list[str] | None = None,
               area: dict[tuple[str, str], dict] | None = None) -> tuple[str, list[tuple[str, Path]], dict]:
    """sitecode 별 표 — 한 행 = 같은 캡처 쌍(전 · 후)을 공유하는 요소 묶음. 전 / 후 캡처 이미지를 나란히 놓는다."""
    esc = html.escape
    counts = defaultdict(int)
    for rows in by_site.values():
        for r in rows:
            counts[r["kind"]] += 1
    summary = " · ".join(f"{m.KIND_LABELS.get(k, k)} {counts[k]}" for k in KINDS if counts[k])
    period = days[0] if len(days) == 1 else f"{days[0]} ~ {days[-1]}"
    parts = ['<div style="font-family:Segoe UI,Malgun Gothic,sans-serif;font-size:10.5pt">',
             f"<p>{esc(period)} 새로 캡처된 클릭 요소 <b>{sum(counts.values())}건</b> ({esc(summary)}), "
             f"sitecode <b>{len(by_site)}개</b></p>"]
    # 맨 위 요약 — 종류별로 어느 site 인지 (site 옆 숫자 = 요소 수)
    lines = []
    for kind in KINDS:
        per = {sc: sum(1 for r in rows if r["kind"] == kind) for sc, rows in by_site.items()}
        per = {sc: n for sc, n in per.items() if n}
        if per:
            sites_s = ", ".join(f"{sc}({n})" for sc, n in sorted(per.items()))
            lines.append(f'<li><b style="color:{_KIND_COLORS.get(kind, "#666")}">{esc(m.KIND_LABELS.get(kind, kind))}</b> '
                         f"{len(per)}개 site: {esc(sites_s)}</li>")
    if undetected is not None:
        main_u, api_u = undetected
        # API 제외가 아닌데 감지 안 된 site 가 더 중요 → 먼저, 굵게. API 제외 site 는 다음 줄에 회색으로
        lines.append(f'<li><b style="color:#c00000">기간 진행중 · 감지 안 됨</b> {len(main_u)}개 site: '
                     f'<b>{esc(", ".join(main_u)) if main_u else "없음"}</b></li>')
        if api_u:
            lines.append(f'<li style="color:#888">(API 제외 site) 기간 진행중 · 감지 안 됨 {len(api_u)}개 site: '
                         f'{esc(", ".join(api_u))}</li>')
    if excluded:
        # 의도적으로 뺀 것이라 강조 없이 회색 (팀원이 누락으로 오해하지 않게만)
        lines.append(f'<li style="color:#888">(제외 규칙으로 뺀 링크) {esc(", ".join(excluded))}</li>')
    parts.append(f'<ul style="margin:4px 0 10px">{"".join(lines)}</ul>')
    # 제외 키워드 전체 + 뺀 링크 URL 을 작은 회색 글씨로 (checker 의 첫 hit 메일과 같은 모양)
    ex_rows = excluded_link_rows(m, days) if excluded else []
    rules = [m.describe_rule(r) for r in m.parse_keyword_rules(getattr(m, "EXCLUDE_LINK_KEYWORDS", ""))]
    if SHOW_EXCLUDED_LINKS and (rules or ex_rows):
        fs = getattr(m, "MAIL_SUMMARY_FONT_SIZE", "8.5pt")
        block = [f'<div style="font-size:{fs};color:#888;margin:0 0 12px">'
                 f'<b>제외 키워드</b>: {esc(" | ".join(rules)) if rules else "없음"}']
        if ex_rows:
            block.append(f'<table style="font-size:{fs};color:#888;border-collapse:collapse">' + "".join(
                f'<tr><td style="padding:0 10px 0 0">{esc(sc)}</td><td style="padding:0 10px 0 0">{esc(rule)}</td>'
                f'<td><a style="color:#888" href="{esc(link, quote=True)}">{esc(link)}</a></td></tr>'
                for sc, rule, link in ex_rows) + "</table>")
        parts.append("".join(block) + "</div>")
    images: list[tuple[str, Path]] = []
    cid_of: dict[Path, str] = {}       # 같은 캡처는 메일에 한 번만 싣는다
    td = 'style="border:1px solid #ccc;padding:4px 6px;vertical-align:top"'
    th = 'style="border:1px solid #ccc;padding:4px 6px;background:#f2f2f2;text-align:left"'

    shown: set[tuple[str, Path]] = set()   # (sitecode 절, 캡처) — 같은 표 안에서 같은 캡처를 두 번 그리지 않는다

    def img_html(ref: str, scope: str = "") -> str:
        if not ref:
            return ""
        path = m._capture_path(ref)
        label = esc(m._capture_label(path))
        if not path.is_file():
            return f'<span style="color:#888">캡처 파일 없음: {label}</span>'
        if (scope, path) in shown:
            return f'<span style="color:#888">↑ 위 행과 같은 캡처 ({label})</span>'
        shown.add((scope, path))
        if path not in cid_of:
            cid_of[path] = f"pcm{len(images)}"
            images.append((cid_of[path], path))
        return (f'<img src="cid:{cid_of[path]}" width="{COMPARE_IMAGE_WIDTH}"><br>'
                f'<span style="color:#888;font-size:8.5pt">{label}</span>')

    def side_cell(descs: list[str], ref: str, empty: str, scope: str = "") -> str:
        body = _ITEM_SEP.join(descs) if descs else f'<span style="color:#888">{esc(empty)}</span>'
        img = img_html(ref, scope)
        return f"<td {td}>{body}" + (f'<div style="margin-top:6px">{img}</div>' if img else "") + "</td>"

    # 영역 비교로 찾은 요소는 맨 앞에 따로 싣고 아래 전 / 후 표에서는 뺀다 (못 찾은 요소는 표에 남는다)
    area = area or {}
    if area:
        def add_image(path: Path) -> str:
            images.append((f"pcm{len(images)}", path))
            return images[-1][0]
        parts.append(f'<h1 style="margin:24px 0 4px;font-size:15pt;color:{_AREA_COLORS["now"]}">바뀐 영역 비교 '
                     f'<span style="font-size:10.5pt;color:#888">({len(area)}개 페이지)</span></h1>')
        for (sc, page_key), res in sorted(area.items()):
            parts.append(f'<h2 style="margin:16px 0 6px;font-size:12.5pt;border-bottom:2px solid {_AREA_COLORS["now"]}">{esc(sc)} / {esc(page_key)}</h2>'
                         + _area_html(sc, page_key, res, add_image))
        shown = {(sc, i) for (sc, _), res in area.items() for i in res["ids"]}
        by_site = {sc: [r for r in rows if (sc, r["id"]) not in shown] for sc, rows in by_site.items()}
    # 종류(KINDS 순서 = 신규 → 디자인변경) 별로 큰 절을 나누고, 그 안에서 sitecode 별 표
    for kind in KINDS:
        sites = {sc: [r for r in rows if r["kind"] == kind] for sc, rows in by_site.items()}
        sites = {sc: rows for sc, rows in sites.items() if rows}
        if not sites:
            continue
        color = _KIND_COLORS.get(kind, "#666")
        parts.append(f'<h1 style="margin:24px 0 4px;font-size:15pt;color:{color}">'
                     f'{esc(m.KIND_LABELS.get(kind, kind))} {sum(len(v) for v in sites.values())}건 '
                     f'<span style="font-size:10.5pt;color:#888">({len(sites)}개 site)</span></h1>')
        _site_tables(parts, sites, color, m, esc, td, th, img_html, side_cell)
    parts.append(f'<p style="margin-top:18px;color:#888">캡처 폴더: {esc(m._share_path(m.CAPTURE_DIR))}</p></div>')
    return "".join(parts), images, counts


def _site_tables(parts, by_site, color, m, esc, td, th, img_html, side_cell) -> None:
    for sc in sorted(by_site):
        # (페이지, 후 캡처, 전 캡처) 가 같은 요소는 한 행으로 묶는다
        groups: dict[tuple[str, str, str], list[dict]] = defaultdict(list)
        for r in sorted(by_site[sc], key=lambda r: (r["page"], r["link"])):
            prev = r["before"] or {}
            groups[(r["page"], r["capture"], prev.get("capture", ""))].append(r)
        parts.append(f'<h2 style="margin:16px 0 6px;font-size:12.5pt;border-bottom:2px solid {color}">{esc(sc)}</h2>'
                     '<table style="border-collapse:collapse;font-size:9.5pt;margin:4px 0 8px">'
                     f"<tr><th {th}>페이지</th><th {th}>구분 · 링크</th><th {th}>전</th><th {th}>후</th></tr>")
        keys = list(groups)
        for page, after_ref, before_ref in keys[:m.MAIL_MAX_IMAGES_PER_SITE]:
            rows = groups[(page, after_ref, before_ref)]
            links, befores, afters = [], [], []
            for r in rows:
                label = m.KIND_LABELS.get(r["kind"], r["kind"])
                link = r["link"] if r["link"].startswith("http") else "https://" + r["link"]
                links.append(f'<span style="color:{_KIND_COLORS.get(r["kind"], "#666")}">{esc(label)}</span><br>'
                             f'<a href="{esc(link, quote=True)}">{esc(r["link"])}</a>')
                afters.append(_desc(r["design"], r["first_seen"], esc))
                if r["before"]:
                    note = (f'<br><span style="color:#c60">비교 확인 필요: {esc(", ".join(r["review"]))} 다름</span>'
                            if r.get("review") else "")
                    befores.append(_desc(r["before"].get("design") or {}, r["before"].get("first_seen", ""), esc)
                                   + note)
            kind_new = all(r["kind"] == "new" for r in rows)
            parts.append(f"<tr><td {td}>{esc(page)}</td>"
                         f"<td {td}>{_ITEM_SEP.join(links)}</td>"
                         + side_cell(befores, before_ref, "— (신규)" if kind_new else "전 기록 없음", f"{color}|{sc}")
                         + side_cell(afters, after_ref, "", f"{color}|{sc}") + "</tr>")
        parts.append("</table>")
        if len(keys) > m.MAIL_MAX_IMAGES_PER_SITE:
            rest = keys[m.MAIL_MAX_IMAGES_PER_SITE:]
            parts.append(f'<p style="color:#666">비교 {len(rest)}건 더 있음 (후 캡처):<br>'
                         + "<br>".join(esc(m._capture_label(m._capture_path(a))) if a else esc(p)
                                       for p, a, _ in rest) + "</p>")


def send(m, subject: str, body: str, images: list[tuple[str, Path]]) -> str:
    import win32com.client
    outlook = _outlook_app()
    ns = outlook.GetNamespace("MAPI")
    mail = outlook.CreateItem(m._OL_MAIL_ITEM)
    mail.To = CHANGE_MAIL_TO.strip() or m._outlook_self_address(ns)
    mail.Subject = subject
    mail.HTMLBody = body
    for cid, path in images:
        inline = mail.Attachments.Add(str(path))
        inline.PropertyAccessor.SetProperty(m._MAPI_ATTACH_CONTENT_ID, cid)
        if ATTACH_ORIGINALS and path.parent.name != AREA_SUBFOLDER:
            mail.Attachments.Add(str(path))
    to = mail.To
    mail.Send()
    return to


def main() -> int:
    ap = argparse.ArgumentParser(description="promo_link_checker 신규 · 디자인변경 요소 알림 메일")
    ap.add_argument("--dry-run", action="store_true", help="보내지 않고 대상 · 본문 미리보기만")
    ap.add_argument("--day", help="이 날짜(YYYY-MM-DD) 하루만 본다 (기본: 오늘부터 SINCE_DAYS 일)")
    ap.add_argument("--resend", action="store_true", help="보낸 기록과 상관없이 다시 보낸다")
    ap.add_argument("--test", action="store_true",
                    help="본인에게만 [TEST] 제목으로 보내고 보낸 기록은 남기지 않는다 (--resend 포함)")
    ap.add_argument("--no-review", action="store_true",
                    help="보내기 전 검토에서 의심 쌍이 나와도 팀에 그대로 보낸다 (본인이 [CHECK] 메일을 확인한 뒤)")
    ap.add_argument("--site", help="이 sitecode 만 (쉼표로 여러 개, --test / --dry-run 확인용)")
    args = ap.parse_args()
    if args.site and not (args.test or args.dry_run):
        ap.error("--site 는 --test 또는 --dry-run 과 같이 쓴다")
    if args.test:
        global CHANGE_MAIL_TO
        CHANGE_MAIL_TO = ""
        args.resend = True

    m, checker_path = load_checker()
    if sys.stdout is None:           # pythonw — 콘솔이 없으니 로그 파일로
        m.OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
        sys.stdout = sys.stderr = open(m.OUTPUT_DIR / RUN_LOG_NAME, "w", encoding="utf-8", buffering=1)
        print(datetime.now().strftime("%Y-%m-%d %H:%M:%S"), "promo_change_mail 시작")
    if args.day:
        days = [args.day]
    else:
        today = datetime.now().date()
        days = [(today - timedelta(days=i)).isoformat() for i in range(max(1, SINCE_DAYS) - 1, -1, -1)]
    state = load_json(m.OUTPUT_DIR / m.CAPTURE_STATE_NAME)
    sent_path = m.OUTPUT_DIR / SENT_LOG_NAME
    sent = load_json(sent_path)
    by_site = collect(state, set(days), sent, args.resend)
    if args.site:
        only = {s.strip().lower() for s in args.site.split(",")}
        by_site = {sc: rows for sc, rows in by_site.items() if sc in only}
    n = sum(len(v) for v in by_site.values())
    print(f"checker: {checker_path.name} · 기간 {days[0]} ~ {days[-1]} · 대상 {n}건 / sitecode {len(by_site)}개")
    if not n:
        print("보낼 요소 없음.")
        return 0

    undetected = undetected_sites(m, days[-1])
    if undetected is not None:
        print(f"기간 진행중 · 감지 안 됨 {len(undetected[0])}개: {', '.join(undetected[0]) or '없음'}")
        if undetected[1]:
            print(f"(API 제외 site) 기간 진행중 · 감지 안 됨 {len(undetected[1])}개: {', '.join(undetected[1])}")
    for rows in by_site.values():
        for r in rows:
            r["review"] = review_pair(r)
    excluded = excluded_links(m, days)
    if excluded:
        print(f"(제외 규칙으로 뺀 링크) {', '.join(excluded)}")
    area: dict[tuple[str, str], dict] = {}
    if AREA_COMPARE == "on" or (AREA_COMPARE == "test" and (args.test or args.dry_run)):
        print("🧩 영역 비교")
        groups: dict[tuple[str, str], list[dict]] = defaultdict(list)
        for sc, rows in by_site.items():
            for r in rows:
                groups[(sc, r["page"])].append(r)
        try:
            from concurrent.futures import ThreadPoolExecutor
            with ThreadPoolExecutor(AREA_WORKERS) as ex:
                jobs = {k: ex.submit(area_compare, m, *k, rows, m.OUTPUT_DIR / AREA_SUBFOLDER) for k, rows in groups.items()}
            area = {k: f.result() for k, f in jobs.items() if f.result()}
        except Exception as e:                      # 비교가 안 돼도 메일은 기존 모양으로 나가야 한다
            print(f"⚠ 영역 비교 중단: {str(e).splitlines()[0][:200]}")
    flagged = []
    for sc, rows in by_site.items():
        for r in rows:
            if r["review"]:
                flagged.append((sc, r))
    if flagged:
        print(f"🔎 보내기 전 검토: 전 / 후가 다른 요소로 보이는 디자인변경 {len(flagged)}건")
        for sc, r in flagged:
            print(f"   {sc} {r['link']}: {', '.join(r['review'])} 다름")
    else:
        print("🔎 보내기 전 검토: 문제 없음")
    hold = bool(flagged) and REVIEW_BEFORE_SEND and not args.no_review and not args.test
    body, images, counts = build_html(m, by_site, days, undetected, excluded, area)
    summary = " · ".join(f"{m.KIND_LABELS.get(k, k)} {counts[k]}" for k in KINDS if counts[k])
    subject = f"{m.MAIL_SUBJECT_PREFIX}{SUBJECT_TAG} {days[-1][5:]} {summary} ({len(by_site)}개 site: {', '.join(sorted(by_site))})"
    print(subject)
    print(f"이미지 {len(images)}장")

    if args.dry_run:
        preview = m.OUTPUT_DIR / PREVIEW_HTML_NAME
        preview.write_text(body, encoding="utf-8")
        print(f"(dry-run) 미리보기: {preview}")
        return 0

    if args.test:
        # [TEST] 는 checker 접두 뒤에 붙인다 — 제목이 접두로 시작해야 폴더 이동 대상이 된다
        subject = subject.replace(m.MAIL_SUBJECT_PREFIX, m.MAIL_SUBJECT_PREFIX + "[TEST]", 1)
    if hold:
        CHANGE_MAIL_TO = ""
        subject = subject.replace(m.MAIL_SUBJECT_PREFIX, m.MAIL_SUBJECT_PREFIX + REVIEW_SUBJECT_TAG, 1)
        day_opt = f" --day {days[-1]}" if len(days) == 1 else ""
        print(f"⏸ 의심 쌍이 있어 팀 발송 보류, 본인에게만 보낸다. 확인 후 팀 발송: "
              f"python {Path(__file__).name} --no-review{day_opt}")
    to = send(m, subject, body, images)
    print(f"📧 발송 → {to}")
    if not args.test and not hold:
        now = datetime.now().strftime("%Y-%m-%d %H:%M")
        for rows in by_site.values():
            for r in rows:
                sent[r["id"]] = now
        sent_path.write_text(json.dumps(sent, ensure_ascii=False, indent=1), encoding="utf-8")
    # 이미지가 많아 받은편함 도착이 늦으므로 checker 보다 길게 기다린다
    moved = m.move_alert_mails(max(MOVE_WAIT_SEC, m.MAIL_MOVE_WAIT_SEC))
    print(f"📁 {moved}통을 '{m.MAIL_MOVE_TO_FOLDER}' 로 옮김" if moved
          else f"📁 받은편함에 아직 안 들어와 못 옮김 — 다음 checker / 이 스크립트 실행 때 같이 옮겨진다")
    return 0


if __name__ == "__main__":
    sys.exit(main())
