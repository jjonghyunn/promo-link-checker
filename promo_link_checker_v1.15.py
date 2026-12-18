# promo_link_checker_v1.15.py
# 2026-12-17  Jonghyun Park w/ Claude
# updated: 2026-12-18 - v1.15: 첫 hit 메일 발송 실패 시 최초 감지일을 유지해 다음 검사에서 재시도한다.
# updated: 2026-12-17 - v1.14: 경로가 .html 로 끝나는 hit 링크는 열어 보고 판정한다 (RESOLVE_LINK_*).
#                       캠페인 페이지로 넘어가면 최종 주소로 hit, html 이 그대로 열리거나 404 면 제외, 확인 실패면 원래 주소로 hit.
# (이전 버전 이력은 git history / GitHub Releases 참조 — 헤더에는 최근 2개 항목만 남긴다)
r"""
promo_link_checker — 국가별 홈 · 프로모션(offer) 페이지의 클릭 가능한 요소 중에
타겟 캠페인 링크가 걸려 있는지 매일 확인한다. 볼 페이지는 CHECK_PAGES 로 고른다.

전체 흐름:
  SITECODES × CHECK_PAGES → URL 생성 (home = /{sitecode}/, offer = /{sitecode}/offer/, hq 는 /hq/shop/)
  → Playwright 로 방문 · 쿠키 배너 닫기 · 끝까지 스크롤(레이지 로딩 링크 노출)
  → 모든 <a href> 의 URL 경로를 '/' 로 쪼개 각 구간을 KEYWORDS 규칙과 대조
  → 처음 보는 hit 요소(또는 디자인이 바뀐 요소)가 있을 때만 빨간 테두리 + 번호 배지를 그려 전체 페이지 캡처 (1회성)
    캡처 맨 위 범례 박스에 번호별 링크를 적고, 접힌 메뉴 안이라 안 보이는 요소는 메뉴를 펼쳐 찍는다
    (새 요소가 전부 접힌 메뉴 안이면 전체 캡처 없이 펼친 캡처만. GNB/Footer 요소는 sitecode 당 한 번만)
  → (IMAGE_HASH_MODE) 화면에 보이는 hit 요소 영역의 이미지 해시를 지난 실행과 비교 — 같은 URL 에 그림만 바뀐 경우용
  → output/_daily_report.xlsx 에 하루 1블록 누적 (최신이 D~F열, 과거는 오른쪽으로 밀림)

키워드 규칙 (KEYWORDS):
  한 줄 = 규칙 1개. 줄 안의 단어는 공백으로 구분하고, **URL 경로의 '/' 와 '/' 사이 한 구간 안에
  모두 들어 있어야(AND)** hit. 구간 안에서의 순서·사이 단어·구분자(- _ .)는 무관하다.
    예) "summer sale" → /summer-sale/ · /summer_sale/ · /summer-big-sale/ · /summersale/ hit
        /summer/megasales/ (두 구간에 나뉨) · ?campaign=summer-sale (쿼리) · 링크 텍스트만 일치 → 제외
  host(도메인)·쿼리 파라미터·#fragment 는 보지 않는다. 여러 줄이면 OR.
  경로가 EXCLUDE_LINK_EXTENSIONS(기본 .pdf)로 끝나는 링크는 키워드가 맞아도 제외한다 (약관·고지 PDF).
  RESOLVE_LINK_EXTENSIONS(.html)로 끝나는 링크는 열어 보고, 캠페인 페이지로 넘어가면 그 주소로 잡고 html 이 그대로 열리면 제외한다.
  줄 끝에 '@sitecode,sitecode' 를 붙이면 그 sitecode 페이지에서만 쓰는 규칙이 된다 (없으면 전 sitecode).
    예) "galaxy gifts @pl,bg" → pl·bg 페이지에서만 hit. 상시 페이지가 같은 표현을 쓰는 다른 나라(uk 등)의 오탐 방지.
  EXCLUDE_LINK_KEYWORDS 는 같은 문법의 제외 규칙이다. 여기 걸리는 링크는 KEYWORDS 가 맞아도 hit 에서 뺀다.
    예) "christmas theater @gr" → gr 페이지의 /…christmas_theater…/ 링크 제외 (다른 sitecode 는 그대로)

사용 예:
  python promo_link_checker_v1.15.py
  python promo_link_checker_v1.15.py --sitecodes ae,hq
  python promo_link_checker_v1.15.py --pages home
  python promo_link_checker_v1.15.py --sitecodes uk --debug --no-capture
  python promo_link_checker_v1.15.py --no-mail          (첫 hit 메일 알림을 이번 실행만 끔)

출력 (스크립트 폴더 기준):
  output/_daily_report.xlsx                      일일 누적 리포트 (유일한 상시 산출물)
  <CAPTURE_DIR>/<sitecode>/<sitecode>_<page>_<YYMMDD>_<HHMM>.jpg  화면에 보이는 새 요소·디자인 변경이 있을 때만
  <CAPTURE_DIR>/<sitecode>/<sitecode>_<page>_menu_<YYMMDD>_<HHMM>.jpg  hit 요소가 접힌 메뉴 안에 있을 때, 메뉴를 펼친 화면
  output/_capture_state.json                     이미 캡처한 요소 기록 (지우면 처음부터 다시 캡처)
  output/_image_hash_state.json                  요소 영역별 마지막 이미지 해시 (IMAGE_HASH_MODE 가 off 가 아닐 때)
  output/_image_hash_log.csv                     실행마다 요소 영역별 해시 거리 누적 (기준값 정하기용)
  output/_run_latest.log                         매 실행 덮어씀 (pythonw 스케줄 실행 추적용)

의존성: playwright, openpyxl, Pillow(IMAGE_HASH_MODE 를 켤 때만), pywin32(메일 알림을 켤 때만)   (설치 후 `python -m playwright install chromium` 1회)
"""
from __future__ import annotations

import argparse
import csv
import hashlib
import html
import io
import json
import logging
import os
import queue
import re
import shutil
import sys
import threading
import time
import zipfile
from datetime import datetime
from pathlib import Path
from urllib.parse import unquote, urlparse

from playwright.sync_api import sync_playwright, Page, TimeoutError as PlaywrightTimeoutError


# ════════════════════════════════════════════════════════════════════
# 사용자가 바꿔야 하는 부분
# ════════════════════════════════════════════════════════════════════

SCRIPT_DIR = Path(__file__).resolve().parent

# ─── 감지 키워드 ───────────────────────────────────────────────────
# 한 줄 = 규칙 1개 / 줄 안 단어는 AND / 줄끼리는 OR. 대소문자·구분자 무시, 부분일치.
# '#' 으로 시작하는 줄과 빈 줄은 무시한다. 따옴표 없이 그대로 적는다.
KEYWORDS = """
summer sale
"""

# ─── 제외 키워드 ───────────────────────────────────────────────────
# KEYWORDS 와 같은 문법 (한 줄 = 규칙 1개, 경로 한 구간 안 AND, 줄 끝 '@sitecode,…' 로 sitecode 한정).
# 여기 걸리는 링크는 KEYWORDS 가 맞아도 hit 에서 뺀다. 비우면 제외 안 함.
EXCLUDE_LINK_KEYWORDS = """
"""

# ─── 대상 국가 ─────────────────────────────────────────────────────
# 한 줄에 sitecode 하나. 따옴표·쉼표 없이 적는다. '#' 줄·빈 줄은 무시.
# 2026-09-29 전수 점검(홈 92개 + /offer/): 87개 정상 + ru(/hero-products/) = 88개. 아래 '#' 3개는 offer 페이지 없음. (ge 는 운영 중단 sitecode 라 목록에서 제외)
# cn 은 도메인이 달라 SITE_OVERRIDES 로 https://www.company_name.com.cn/offer/ 를 연다.
SITECODES = """
ae
ae_ar
africa_en
africa_fr
africa_pt
al
ar
at
au
az
ba
bd
be
be_fr
bg
br
ca
ca_fr
ch
ch_fr
cl
cn
co
cz
de
dk
ee
eg
es
fi
fr
gr
hk
hk_en
hr
hu
id
ie
il
in
iq_ar
iq_ku
# iran    — /offer/ 없음 → 홈 리다이렉트, 대체 슬러그도 없음 (2026-09-29)
it
jp
kz_kz
kz_ru
latin
latin_en
lb
levant
levant_ar
lt
lv
mk
mm
# mn      — /offer/ 없음 → 홈 리다이렉트, 대체 슬러그도 없음 (2026-09-29)
mx
my
n_africa
nl
no
nz
pe
ph
pk
pl
# ps      — /offer/ 없음 → 홈 리다이렉트, 대체 슬러그도 없음 (2026-09-29)
pt
py
ro
rs
ru
sa
sa_en
se
hq
sg
si
sk
th
tr
tw
ua
uk
us
uy
uz_ru
uz_uz
vn
za
"""

# ─── 검사할 페이지 ─────────────────────────────────────────────────
# 한 줄에 하나, 따옴표 없이. 안 볼 페이지는 지우거나 앞에 '#'. (쓸 수 있는 값 = 아래 PAGE_SEGMENTS 의 키)
CHECK_PAGES = """
home
offer
"""

# ─── 대상 URL ──────────────────────────────────────────────────────
# URL = {BASE_DOMAIN}/{sitecode}/{페이지 슬러그}/   (슬러그가 "" 면 홈 = {BASE_DOMAIN}/{sitecode}/)
BASE_DOMAIN: str = "https://www.company_name.com"
PAGE_SEGMENTS: dict[str, str] = {
    "home": "",
    "offer": "offer",
}
# 기본 패턴을 안 따르는 사이트만:
#   base_domain / include_sitecode / segments({페이지: 그 사이트에서 쓸 슬러그})
SITE_OVERRIDES: dict[str, dict] = {
    "cn": {"base_domain": "https://www.company_name.com.cn", "include_sitecode": False},
    # 본사(hq)는 Offer 허브가 /hq/shop/ 이다 (/hq/offer/ 는 404).
    "hq": {"segments": {"offer": "shop"}},
    # ru 는 /ru/offer/ 가 홈으로 리다이렉트되고, 프로모션 허브가 /ru/hero-products/ 다.
    "ru": {"segments": {"offer": "hero-products"}},
}
# 리포트에 링크 설명으로 적을 속성 (보이는 텍스트가 없는 이미지 배너용). ⚠ 매칭에는 쓰지 않는다.
TEXT_ATTRIBUTES: list[str] = ["aria-label", "title"]
# 링크 URL 경로가 이 확장자로 끝나면 키워드가 맞아도 hit 에서 뺀다 (대소문자 무시).
# 경로에 캠페인명이 들어간 약관·고지 PDF 가 hit 로 잡히는 오탐 방지. 빈 리스트면 제외 안 함.
EXCLUDE_LINK_EXTENSIONS: list[str] = [".pdf"]
# 경로가 이 확장자로 끝나는 hit 링크는 바로 잡지 않고 새 탭으로 열어 최종 주소를 본다. 빈 리스트면 확인 안 함.
#   캠페인 페이지로 넘어감(/offer/summer-sale.html → /offer/summer-sale/) = 최종 주소로 hit
#   html 파일이 그대로 열림 · 없는 페이지(404) · 캠페인과 무관한 페이지로 이동 = 제외
#   시간 초과 등으로 확인 실패 = 놓치지 않게 원래 주소로 hit
RESOLVE_LINK_EXTENSIONS: list[str] = [".html", ".htm"]
RESOLVE_LINK_TIMEOUT_MS: int = 30_000
RESOLVE_LINK_WAIT_MS: int = 2_000              # 스크립트로 이동하는 페이지를 기다리는 시간
# "클릭 가능한 요소" 셀렉터
CLICKABLE_SELECTOR: str = "a[href], area[href]"
# True 면 GNB/Footer 안 링크는 hit 에서 뺀다 (False = 페이지 전체. 리포트엔 영역 태그가 붙는다)
EXCLUDE_GLOBAL_UI: bool = False
GLOBAL_UI_SELECTOR: str = "header, nav, footer, [class*='gnb'], [id*='gnb'], [an-ac='gnb']"
# 이 선택자 안(또는 자신)에 있는 링크는 키워드가 맞아도 hit 에서 뺀다. 빈 문자열이면 제외 안 함.
# 채팅봇 위젯 프로모 배너 — 위젯이 닫혀 있어 화면에 안 보이는데(0×0), 배너 이미지만 바뀌어도 디자인변경으로
# 재캡처돼 테두리 없는 캡처만 쌓였다.
# Insider 개인화 팝업 링크 — 화면에 안 보이는(0×0) 레이어인데 디자인변경으로 재캡처됐다.
EXCLUDE_HIT_SELECTOR: str = "[class*='rcw-promo'], .ins-element-link, .ins-content-link"

# ─── 출력 ──────────────────────────────────────────────────────────
OUTPUT_DIR: Path = SCRIPT_DIR / "output"
DAILY_REPORT_NAME: str = "_daily_report.xlsx"
# 캡처 저장 폴더 (절대경로) — 이 아래에 sitecode 폴더가 생긴다. 리포트·기록·로그는 OUTPUT_DIR 에 그대로 남는다.
# OUTPUT_DIR 밖이면 리포트·기록에는 절대경로로 적힌다.
CAPTURE_DIR: Path = Path(r"C:\path\to\your\capture_archive")
# 캡처 파일명 맨 뒤에 붙는 찍은 날짜·시각 (strftime 형식) → <sitecode>_<page>[_menu]_261001_1133.jpg
CAPTURE_TIME_FORMAT: str = "%y%m%d_%H%M"
# 캡처 이미지 형식 — ".jpg"(용량 작음, 다른 캡처 도구와 같은 방식) 또는 ".png"(무손실)
CAPTURE_IMAGE_EXT: str = ".jpg"
# JPG 품질 (1~100). ".png" 면 쓰지 않는다
CAPTURE_JPEG_QUALITY: int = 82
# hit 요소를 캡처한다. False 면 캡처를 아예 안 한다 (--no-capture 와 같음)
CAPTURE_ON_HIT: bool = True
CAPTURE_FULL_PAGE: bool = True
# ── 캡처 중복 방지 (1회성 캡처) ──
# 같은 요소(sitecode + page + 링크 URL)는 **한 번만** 캡처한다. 매일 hit 여도 다시 찍지 않는다.
# GNB/Footer 안 요소는 페이지마다 똑같이 나오므로 page 를 빼고 sitecode + 링크 URL 로 본다 (home 에서 찍었으면 offer 는 생략).
# 단 그 요소의 디자인 지문(아래 FINGERPRINT_FIELDS)이 바뀌면 한 번 더 찍는다. 새 링크는 당연히 찍는다.
# 기록 파일을 지우면 처음부터 다시 캡처한다.
CAPTURE_STATE_NAME: str = "_capture_state.json"
# True 면 기록에 있는 요소라도 그 캡처 파일이 실제로 있는지 확인하고, 없으면 다시 찍는다 (리포트 태그 ♻재캡처)
VERIFY_CAPTURE_EXISTS: bool = True
# 디자인 지문에 넣을 항목:
#   size    = 요소 크기(FINGERPRINT_SIZE_STEP px 단위로 반올림)
#   classes = class 목록 (FINGERPRINT_CLASS_IGNORE 에 걸리는 상태 class 는 제외)
#   images  = 안쪽 <img> src · 배경 이미지 URL (쿼리 제외)
#   text    = 요소 텍스트 (숫자는 지운다 — 가격·날짜만 바뀐 건 디자인 변경으로 안 본다)
FINGERPRINT_FIELDS: list[str] = ["size", "classes", "images", "text"]
FINGERPRINT_SIZE_STEP: int = 20
# 지문이 달라도 class·이미지·텍스트가 같고 크기 차이가 가로·세로 각각 이 값(px) 이하면 같은 디자인으로 본다.
# 반올림 경계(예: 90px)에서 1~2px 흔들려 80 ↔ 100 으로 갈리는 것 방지. 한쪽이 0×0(탭·캐러셀 안 숨김 상태)이면 크기는 안 본다.
# 0 이면 지문이 정확히 같을 때만 같은 디자인.
FINGERPRINT_SIZE_TOLERANCE: int = 20
# 캐러셀·레이지 로딩이 로드할 때마다 바꾸는 상태 class — 지문에서 뺀다 (정규식, 대소문자 무시)
FINGERPRINT_CLASS_IGNORE: str = r"active|current|visible|hidden|loaded|loading|lazy|hover|focus|prev|next|duplicate|selected|animat|is-|swiper-slide-"
# ── 영역 이미지 해시 (dHash) ──
# 위 DOM 지문은 이미지 URL 이 같으면 그림이 바뀌어도 모른다. 그래서 화면에 보이는 hit 요소 영역만 따로 찍어
# dHash(64비트)를 만들고, 지난 실행에서 같은 요소의 해시와 다른 비트 수(해밍 거리 0~64)를 잰다.
#   "off"    = 안 한다
#   "log"    = 거리만 _image_hash_log.csv 에 남긴다 (캡처 판정에는 안 씀 — 기준값을 정하는 기간용)
#   "detect" = DOM 지문으로는 이미 찍은 요소라도 거리가 IMAGE_HASH_THRESHOLD 를 넘으면 디자인 변경으로 보고 다시 찍는다
IMAGE_HASH_MODE: str = "log"
# 이 값보다 거리가 크면 "바뀜". 압축·렌더링 노이즈는 보통 0~5. 로그를 며칠 보고 조정한다.
IMAGE_HASH_THRESHOLD: int = 10
# 한 페이지에서 영역을 찍을 hit 요소 최대 개수 (실행 시간 제한). 가로·세로가 이 px 보다 작은 요소는 건너뛴다.
IMAGE_HASH_MAX_PER_PAGE: int = 20
IMAGE_HASH_MIN_SIZE: int = 16
IMAGE_HASH_TIMEOUT_MS: int = 5000
IMAGE_HASH_STATE_NAME: str = "_image_hash_state.json"
IMAGE_HASH_LOG_NAME: str = "_image_hash_log.csv"
# EXCLUDE_LINK_KEYWORDS 로 뺀 링크 기록 (캠페인 키워드에도 걸렸던 것만). promo_change_mail 이 요약 한 줄로 알린다.
EXCLUDED_LINK_LOG_NAME: str = "_excluded_link_log.csv"
# 캡처 시 테두리: 새로 찍는 이유가 된 요소(신규·디자인 변경) / 이미 찍은 적 있는 요소
# 기본은 둘을 같은 색으로 둔다 (구분은 범례의 신규/디자인변경/기존 표기로). 색으로 나누려면 KNOWN 쪽 값을 바꾼다.
HIGHLIGHT_STYLE: str = "4px solid red"
HIGHLIGHT_KNOWN_STYLE: str = "4px solid red"
# ── 캡처에서 hit 요소 찾기 쉽게 ──
# 번호 배지: 테두리 왼쪽 위에 1·2·3… 번호를 붙인다 (범례 박스의 번호와 같다)
CAPTURE_BADGE: bool = True
BADGE_COLOR_NEW: str = "red"
BADGE_COLOR_KNOWN: str = "red"
BADGE_STYLE: str = ("min-width:24px;height:24px;padding:0 7px;border-radius:12px;color:#fff;"
                    "font:700 15px/24px Arial,sans-serif;text-align:center;box-shadow:0 0 0 2px #fff")
# 범례 박스: 캡처 맨 위에 "번호 [영역] 링크 텍스트 → URL (신규/디자인변경/기존)" 을 한 줄씩 적는다
CAPTURE_LEGEND: bool = True
LEGEND_TITLE: str = "promo_link_checker — 타겟 링크가 걸린 요소"
LEGEND_HIDDEN_NOTE: str = "  ⚠ 화면에 안 보임 (접힌 메뉴·안 열린 탭·안 보이는 슬라이드 안) — 전체 캡처에는 테두리가 없을 수 있다"
LEGEND_BOX_STYLE: str = ("position:relative;z-index:2147483647;box-sizing:border-box;width:100%;padding:12px 16px;"
                         "background:#fffbe6;border-bottom:3px solid red;color:#111;text-align:left;"
                         "font:14px/1.5 Arial,'Malgun Gothic',sans-serif")
# 리포트 매칭링크에 붙는 태그 (화면에 안 보이는 요소)
HIDDEN_TAG: str = "[숨김]"
# 숨은 hit 요소 펼쳐 찍기: 그 요소의 가장 가까운 "보이는 조상"(GNB 1단계 메뉴 등)에 마우스를 올려
# 요소가 나타나면 현재 화면(뷰포트)을 <캡처명>_menu.jpg 로 찍는다. 안 나타나면 건너뛴다.
# 새 요소가 전부 숨은 요소이고 펼친 캡처가 찍혔으면 전체 페이지 캡처는 생략한다 (테두리 없는 전체 캡처는 볼 게 없다).
CAPTURE_REVEAL_HIDDEN: bool = True
REVEAL_CAPTURE_SUFFIX: str = "_menu"
REVEAL_HOVER_WAIT_MS: int = 800
# 마우스를 메뉴 위로 옮길 때 거치는 중간 단계 수 (한 번에 점프하면 hover 이벤트가 안 걸리는 메뉴가 있다)
REVEAL_MOUSE_STEPS: int = 5
# 한 페이지에서 펼쳐 찍는 추가 캡처 상한 (서로 다른 메뉴·탭에 흩어져 있을 때 — 메뉴·탭 합산)
REVEAL_MAX_CAPTURES: int = 3
# 숨은 본문 hit 요소가 안 열린 탭 패널 안에 있으면 그 탭을 눌러 펼친 뒤 테두리를 그려 뷰포트를 <캡처명>_tab.jpg 로 찍는다.
# 탭 찾는 순서: aria-controls / href="#id" / data-target="#id" (패널·조상 id) → aria-labelledby → 같은 개수 탭 목록의 같은 순번.
# 페이지 이동이 일어나지 않게 button · [role=tab] · href 가 '#'/'javascript:'/없음 인 <a> 만 누른다.
CAPTURE_REVEAL_TABS: bool = True
REVEAL_TAB_SUFFIX: str = "_tab"
REVEAL_TAB_WAIT_MS: int = 1_200
# 탭 목록 후보를 찾을 때 패널에서 위로 올라가 볼 조상 단계 수
REVEAL_TAB_SEARCH_DEPTH: int = 5
# 탭 캡처 순간에만 화면에 떠 있는(position: fixed) 팝업·채팅 위젯·고정 GNB 를 숨긴다 — 테두리 친 요소를 가리지 않게
REVEAL_TAB_HIDE_FLOATING: bool = True
# 탭 캡처 범위 — 테두리 친 요소들을 감싼 영역에서 위아래로 이만큼(px) 더 찍는다 (앞뒤 콘텐츠가 뭔지 알아볼 수 있게).
# 범위 바로 위에 전체 캡처와 같은 범례 박스를 붙인다 (CAPTURE_LEGEND 가 켜져 있을 때).
REVEAL_TAB_CONTEXT_PX: int = 700
# 리포트 셀에 적을 매칭 링크 최대 개수 (넘으면 "… 외 N건")
MAX_LINKS_IN_REPORT: int = 20
# 리포트 저장 전 최소 여유공간(MB). 0 이면 검사 안 함.
DAILY_REPORT_MIN_FREE_MB: int = 200
# 실행 중 건별 append 되는 안전망 CSV. 완주 후 삭제(KEEP_RESULT_CSV=False).
RESULT_CSV_NAME: str = "_result_latest.csv"
KEEP_RESULT_CSV: bool = False
# 실행 로그 (매 실행 덮어씀). pythonw 스케줄 실행은 콘솔이 없어서 이것만 남는다.
LOG_TO_FILE: bool = True
RUN_LOG_NAME: str = "_run_latest.log"

# ─── 메일 알림 ─────────────────────────────────────────────────────
# 한 번도 hit 된 적 없던 sitecode(실행 시작 시점의 캡처 기록에 그 sitecode 가 아예 없음)가 처음 hit 되면 메일을 보낸다.
# 로컬 Outlook 앱으로 보낸다 (pywin32 필요, 별도 인증 없음). 메일이 실패해도 경고만 남기고 검사 결과에는 영향이 없다.
# ⚠ 캡처에 성공한 hit 만 알린다 — 캡처를 끄면(CAPTURE_ON_HIT=False · --no-capture) 기록이 안 남아 알림도 가지 않는다.
MAIL_ON_FIRST_HIT: bool = False
# 받는 사람 (여러 명이면 세미콜론). 비우면 Outlook 기본 계정 = 자기 자신에게 보낸다.
MAIL_TO: str = ""
# 메일 제목 맨 앞에 붙는 말. 아래 폴더 이동 대상도 이 접두로 찾으니 다른 메일 제목과 겹치지 않게 적는다.
MAIL_SUBJECT_PREFIX: str = "[promo_link_checker]"
# 받은 알림 메일을 옮길 폴더 — 받은편함 기준 하위 경로("/" 구분, 예: "Alerts/Promo"). 없으면 만든다. 빈 문자열이면 안 옮긴다.
MAIL_MOVE_TO_FOLDER: str = ""
# 보낸 메일이 받은편함에 도착하기를 기다리는 상한(초). 그 안에 안 오면 다음 실행 때 옮긴다. (메일 서버에 따라 2~3분 걸릴 때가 있어 300)
MAIL_MOVE_WAIT_SEC: int = 300
# 첫 hit 메일 맨 위 '발견된 타겟 랜딩 URL' 요약의 글자 크기 (본문 10.5pt 보다 작게 — sitecode 가 많으면 길어진다)
MAIL_SUMMARY_FONT_SIZE: str = "8.5pt"
# 본문에 넣는 캡처 이미지 가로폭(px) / sitecode 당 넣을 캡처 최대 장수 (넘는 건 경로만 적는다)
MAIL_INLINE_IMAGE_WIDTH: int = 700
MAIL_MAX_IMAGES_PER_SITE: int = 3

# ─── 첫 hit 메일: 일정 대비 감지 시점 ──────────────────────────────────
# 캠페인 일정 엑셀(운영 중인 Auto 파일)에서 sitecode 의 올해 시작 · 끝 날짜를 읽어 감지일과 비교한다
# (일정보다 빠름 / 시작일 당일 / 늦게 감지 / 종료 후 감지). 일정 URL 열이 있으면 발견한 랜딩 URL 과도 대조한다.
# SCHEDULE_XLSX 를 비우면 이 줄을 안 적는다. 열은 엑셀 열 문자 (URL 열은 비워도 된다).
SCHEDULE_XLSX: str = ""
SCHEDULE_SHEET: str = "MASTER"
SCHEDULE_HEADER_ROW: int = 4                   # "Site Code" 머리글이 있는 행
SCHEDULE_SITE_HEADER: str = "Site Code"
# 올해 Start / End Date 열. 기간이 여러 구간이면 쉼표로 (예: "H,J,L" / "I,K,M") - 가장 이른 시작, 가장 늦은 끝을 쓴다
SCHEDULE_START_COL: str = "H"
SCHEDULE_END_COL: str = "I"
SCHEDULE_URL_COL: str = "O"                    # 올해 URL (줄바꿈으로 여러 개). 비우면 URL 대조 안 함
SCHEDULE_PAGENAME_COL: str = "P"               # 올해 Page Name (URL 열과 같은 줄 순서). 랜딩에서 못 읽으면 이 값을 쓴다
# 일정 자동화가 Auto 파일에 마지막으로 반영한 원본(법인별 일정 파일) 마커 — SCHEDULE_XLSX 와 같은 폴더의 파일명.
# 내용 'YYMMDD_HHMM_<원본 파일명>|…' 을 메일에 '일정 기준: YYMMDD HH:MM <원본 파일명>' 으로 적는다. 비우면 Auto 파일명만 적는다
SCHEDULE_SOURCE_MARKER: str = ""
# 원본 파일에서 날짜가 있는 곳 (메일의 일정 기준 문구 끝에 붙인다). 비우면 안 붙인다
SCHEDULE_SOURCE_DESC: str = ""

# ─── 첫 hit 메일: 타겟 랜딩 페이지 live 확인 ────────────────────────────
# 버튼만 먼저 걸리고 랜딩 페이지는 아직 404 · 홈 리다이렉트일 수 있어, 메일 보내기 전에 발견한 랜딩 URL 을 직접 열어 본다.
LANDING_CHECK: bool = True
LANDING_CHECK_MAX_PER_SITE: int = 10           # sitecode 당 확인할 랜딩 URL 최대 개수
LANDING_CHECK_TIMEOUT_MS: int = 45_000
# 페이지 제목에 이 말이 들어 있으면 HTTP 200 이어도 404 페이지로 본다 (소문자 비교)
LANDING_SOFT404_TITLE_WORDS: tuple[str, ...] = ("404", "page not found", "not found")
# 랜딩 페이지의 AA 페이지명을 읽는 JS 와 기다리는 시간. 쿠키 동의 전에는 값이 없는 사이트(de 등)가 있어 동의를 누른 뒤 읽는다
LANDING_PAGENAME_JS: str = "() => window.s && s.pageName"
LANDING_PAGENAME_WAIT_MS: int = 10_000
# 첫 hit 메일 요약 표 색 (정상 / 주의 / 문제 / 보조 글자 / 줄 구분선)
MAIL_COLOR_OK: str = "#15803d"
MAIL_COLOR_WARN: str = "#b45309"
MAIL_COLOR_BAD: str = "#b91c1c"
MAIL_COLOR_MUTED: str = "#6b7280"
MAIL_COLOR_LINE: str = "#e5e7eb"
# 요약 표 PAGE NAME 글자 크기 (작게)
MAIL_PAGENAME_FONT_SIZE: str = "6.5pt"

# ─── 브라우저 ──────────────────────────────────────────────────────
MAX_WORKERS: int = 4
BROWSER_HEADLESS: bool = True
BROWSER_CHANNEL: str | None = "chrome"     # None 이면 Playwright 번들 Chromium
BROWSER_TIMEOUT_MS: int = 60_000
BROWSER_WAIT_UNTIL: str = "load"
BROWSER_LOCALE: str = "en-US"
BROWSER_USER_AGENT: str | None = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/135.0.0.0 Safari/537.36"
)
BROWSER_VIEWPORT: dict = {"width": 1440, "height": 900}
# 쿠키 배너 동의 버튼 — 사이트마다 배너가 달라서 여러 개를 둔다 (먼저 보이는 것 하나를 누른다)
COOKIE_CONSENT_SELECTORS: list[str] = [
    "#truste-consent-button",                      # TrustArc 배너 (uk 등 대부분)
    ".cookie-bar [an-ac='cookie bar:accept']",     # 자체 cookie-bar (kz_kz · kz_ru 등)
]
# 캡처 직전에 숨길 요소 — 동의 버튼을 못 눌러 배너가 남아도 hit 요소를 가리지 않게 한다. 빈 문자열이면 안 숨긴다.
CAPTURE_HIDE_SELECTOR: str = "#truste-consent-track, .cookie-bar"
COOKIE_BANNER_WAIT_MS: int = 3_000
COOKIE_RELOAD_TIMEOUT_MS: int = 3_000
# 레이지 로딩 링크를 띄우기 위한 스크롤 (한 화면씩 내리며 잠깐 대기)
SCROLL_PAUSE_MS: int = 400
SCROLL_MAX_STEPS: int = 60
# 스크롤 후 추가 요청이 잦아들기를 기다리는 상한
SETTLE_NETWORKIDLE_MS: int = 8_000
# 숨김으로 판정된 본문 hit 요소를 하나씩 화면 가운데로 스크롤해 기다린 뒤 다시 판정한다.
# KV 텍스트·CTA 는 화면 안에 잠깐 머물러야 페이드인되는데(co76-feature-kv--animate), 위 스크롤은 빨라서 건너뛸 때가 있다
# (그러면 [숨김] 처리돼 테두리가 빠진다. 페이지 전체를 더 기다려도 안 나타난다).
# 크기 0 인 요소(display:none 복제본 등)와 GNB/Footer 요소(메뉴 펼침 캡처로 처리)는 건너뛴다.
RESCROLL_HIDDEN: bool = True
RESCROLL_HIDDEN_WAIT_MS: int = 1_200
RESCROLL_HIDDEN_MAX: int = 10
# 전체 캡처 직전에 화면 높이를 페이지 전체로 늘려 두고 기다리는 시간. 전체 캡처가 화면 높이를 바꾸는 순간 KV 가
# 이미지를 다시 골라 저화질 미리보기가 찍히던 문제 (캡처가 흐릿하게 나왔다). 0 이면 이 단계를 건너뛴다.
CAPTURE_SETTLE_MS: int = 1_500
# 접근 실패 재시도 횟수 — 타임아웃·브라우저 오류, 그리고 아래 RETRY_HTTP_STATUS. 404·리다이렉트는 재시도 안 함.
RETRY_COUNT: int = 2
# 이 HTTP 상태면 새 브라우저 컨텍스트로 잠깐 쉬었다 다시 연다.
# ⚠ 2026-09-29 스케줄 실행에서 400 이 한 워커에 연달아(1초 간격) 15건 났다 — 일시적 차단·세션 상태 문제로 보여 재시도 대상.
RETRY_HTTP_STATUS: set[int] = {400, 429, 500, 502, 503, 504}
RETRY_DELAY_SEC: int = 10


# ════════════════════════════════════════════════════════════════════
# 내부 사용 — 보통 수정 불필요
# ════════════════════════════════════════════════════════════════════

LOGGER_NAME = "promo_link_checker"
logger = logging.getLogger(LOGGER_NAME)

RESULT_COLUMNS = ["sitecode", "page", "url", "final_url", "result", "keywords", "links",
                  "capture", "more_captures", "prev_capture", "new_elements", "image_hashes", "detail", "checked_at"]
IMAGE_HASH_LOG_COLUMNS = ["checked_at", "sitecode", "page", "n", "element", "link", "dom_kind",
                          "hash", "prev_hash", "distance", "over_threshold"]
EXCLUDED_LINK_LOG_COLUMNS = ["checked_at", "sitecode", "page", "exclude_rule", "keyword", "link"]
_RE_CSS_URL = re.compile(r"""url\(["']?([^"')]+)["']?\)""")
_RE_DIGITS = re.compile(r"\d+")
_RE_URI_ESCAPE = re.compile(r"[%# ]")       # file:// 하이퍼링크에서 인코딩할 글자 (_capture_link)
# 리포트: A=sitecode, B=page, C=url 고정, 이후 하루 3열 [결과, 매칭키워드, 매칭링크]
REPORT_FIXED_COLS = 3
REPORT_DAY_HEADERS = ("결과", "매칭키워드", "매칭링크")
RESULT_HIT, RESULT_MISS = "O", "X"
RESULT_FAIL_PREFIX = "접근실패"
RESULT_NOT_RUN = "(미실행)"
# Outlook (메일 알림)
_OL_MAIL_ITEM = 0
_OL_FOLDER_INBOX = 6
_MAPI_ATTACH_CONTENT_ID = "http://schemas.microsoft.com/mapi/proptag/0x3712001F"
_MAIL_MOVE_SCAN_LIMIT = 200      # 받은편함에서 최근 몇 통까지 볼지
_MAIL_MOVE_POLL_SEC = 5

_RE_NON_WORD = re.compile(r"[\W_]+", re.UNICODE)

_thread_local = threading.local()

# 페이지 안에서 링크를 모으는 JS. 각 요소에 data-plc-idx 를 달아 캡처 때 다시 찾는다.
_JS_COLLECT = r"""({selector, textAttrs, uiSelector, excludeSelector}) => {
    const out = [];
    document.querySelectorAll(selector).forEach((el, i) => {
        el.setAttribute("data-plc-idx", String(i));
        const text = (el.innerText || el.textContent || "").replace(/\s+/g, " ").trim();
        const extra = textAttrs.map(a => el.getAttribute(a) || "")
            .concat(Array.from(el.querySelectorAll("img[alt]")).map(img => img.getAttribute("alt") || ""))
            .filter(Boolean).join(" ");
        out.push({
            idx: i,
            href: el.getAttribute("href") || "",
            abs: el.href || "",
            text: text.slice(0, 300),
            extra: extra.slice(0, 300),
            global_ui: Boolean(uiSelector && el.closest(uiSelector)),
            excluded: Boolean(excludeSelector && el.closest(excludeSelector)),
        });
    });
    return out;
}"""

# 요소가 실제로 화면에 그려지는지 판정하는 JS 헬퍼 (아래 JS 들이 앞에 붙여 쓴다).
#   plcRect    = 요소 사각형 (inline <a> 가 크기 0 이면 크기 있는 첫 자식 것)
#   plcVisible = 크기 있음 + visibility/opacity/display 로 안 숨음 + overflow 조상에 잘려 나가지 않음
_JS_VISIBLE_FN = r"""
    const plcRect = (el) => {
        const r = el.getBoundingClientRect();
        if (r.width >= 1 && r.height >= 1) return r;
        for (const c of el.children) {
            const cr = c.getBoundingClientRect();
            if (cr.width >= 1 && cr.height >= 1) return cr;
        }
        return r;
    };
    const plcVisible = (el) => {
        if (!el) return false;
        const r = plcRect(el);
        if (r.width < 1 || r.height < 1) return false;
        if (el.checkVisibility && !el.checkVisibility({checkOpacity: true, checkVisibilityCSS: true})) return false;
        for (let p = el.parentElement; p && p !== document.body && p !== document.documentElement; p = p.parentElement) {
            const cs = getComputedStyle(p);
            if (!/hidden|clip|scroll|auto/.test(cs.overflowX + " " + cs.overflowY)) continue;
            const pr = p.getBoundingClientRect();
            if (r.right <= pr.left + 1 || r.left >= pr.right - 1 || r.bottom <= pr.top + 1 || r.top >= pr.bottom - 1) return false;
        }
        return true;
    };
"""

# hit 요소의 디자인 지문 재료 (크기·class·이미지·텍스트) + 화면에 보이는지(visible — 지문에는 안 넣는다)
_JS_DESCRIBE = "(idxs) => {" + _JS_VISIBLE_FN + r"""
    return idxs.map(i => {
        const el = document.querySelector(`[data-plc-idx="${i}"]`);
        if (!el) return null;
        const r = el.getBoundingClientRect();
        const imgs = Array.from(el.querySelectorAll("img"))
            .map(im => im.currentSrc || im.getAttribute("src") || im.getAttribute("data-src") || "");
        const bgs = [el, ...Array.from(el.querySelectorAll("*")).slice(0, 50)]
            .map(n => getComputedStyle(n).backgroundImage).filter(b => b && b !== "none");
        return {
            idx: i, w: r.width, h: r.height,
            classes: el.getAttribute("class") || "",
            imgs: imgs, bgs: bgs,
            text: (el.innerText || el.textContent || "").replace(/\s+/g, " ").trim().slice(0, 300),
            visible: plcVisible(el),
        };
    });
}"""

# idx 목록 중 지금 화면에 보이는 것만 돌려준다 (메뉴를 펼친 뒤 확인용)
_JS_VISIBLE_IDXS = "(idxs) => {" + _JS_VISIBLE_FN + r"""
    return idxs.filter(i => plcVisible(document.querySelector(`[data-plc-idx="${i}"]`)));
}"""

# 테두리 + 번호 배지. marks = [{idx, n, outline, color}], temp=True 면 배지를 _JS_CLEAR_TEMP 로 지울 수 있다.
_JS_MARK = "({marks, badge, badgeStyle, temp}) => {" + _JS_VISIBLE_FN + r"""
    for (const m of marks) {
        const el = document.querySelector(`[data-plc-idx="${m.idx}"]`);
        if (!el) continue;
        // 크기 0 인 inline <a> 는 테두리가 안 보인다 → 크기 있는 첫 자식에 그린다 (plcRect 와 같은 기준)
        const own = el.getBoundingClientRect();
        const box = (own.width >= 1 && own.height >= 1) ? el
            : (Array.from(el.children).find(c => { const cr = c.getBoundingClientRect(); return cr.width >= 1 && cr.height >= 1; }) || el);
        box.style.outline = m.outline;
        box.style.outlineOffset = "2px";
        const r = plcRect(el);
        // 부모가 overflow 로 테두리를 잘라내는 카드형 링크 대비 — 같은 테두리 사각형을 맨 위 레이어에 한 겹 더 그린다
        const f = document.createElement("div");
        f.setAttribute("data-plc-badge", temp ? "temp" : "1");
        f.style.cssText = `position:absolute;z-index:2147483646;pointer-events:none;box-sizing:border-box;border:${m.outline}`
            + `;left:${r.left + window.scrollX - 2}px;top:${r.top + window.scrollY - 2}px`
            + `;width:${r.width + 4}px;height:${r.height + 4}px`;
        document.body.appendChild(f);
        if (!badge) continue;
        const b = document.createElement("div");
        b.setAttribute("data-plc-badge", temp ? "temp" : "1");
        b.textContent = String(m.n);
        b.style.cssText = badgeStyle + ";position:absolute;z-index:2147483647;pointer-events:none"
            + `;background:${m.color};left:${Math.max(0, r.left + window.scrollX - 16)}px`
            + `;top:${Math.max(0, r.top + window.scrollY - 16)}px`;      // 요소 왼쪽 위 모서리에 걸친다
        document.body.appendChild(b);
    }
}"""

_JS_CLEAR_TEMP = r"""() => document.querySelectorAll('[data-plc-badge="temp"]').forEach(n => n.remove())"""

# 범례 박스를 페이지 맨 위(본문 흐름 안)에 끼워 넣는다. lines = [{n, color, text}]
_JS_LEGEND = r"""({title, lines, boxStyle}) => {
    const box = document.createElement("div");
    box.setAttribute("data-plc-legend", "1");
    box.style.cssText = boxStyle;
    const head = document.createElement("div");
    head.textContent = title;
    head.style.cssText = "font-weight:700;margin-bottom:6px";
    box.appendChild(head);
    for (const l of lines) {
        const row = document.createElement("div");
        row.style.cssText = "margin:3px 0;word-break:break-all";
        if (l.n) {
            const num = document.createElement("span");
            num.textContent = String(l.n);
            num.style.cssText = "display:inline-block;min-width:22px;padding:0 6px;margin-right:8px;border-radius:11px;"
                + `color:#fff;font-weight:700;text-align:center;background:${l.color}`;
            row.appendChild(num);
        }
        row.appendChild(document.createTextNode(l.text));
        box.appendChild(row);
    }
    document.body.insertBefore(box, document.body.firstChild);
}"""

# 숨은 요소의 가장 가까운 "보이는 조상"(마우스를 올릴 대상)의 화면 좌표. 없으면 null.
_JS_REVEAL_TARGET = "(idx) => {" + _JS_VISIBLE_FN + r"""
    const el = document.querySelector(`[data-plc-idx="${idx}"]`);
    for (let p = el && el.parentElement; p && p !== document.body; p = p.parentElement) {
        const own = p.getBoundingClientRect();          // 높이 0 으로 접힌 컨테이너는 건너뛴다 (자식 크기로 대신하지 않음)
        if (own.width < 1 || own.height < 1 || !plcVisible(p)) continue;
        p.scrollIntoView({block: "nearest"});
        const r = p.getBoundingClientRect();
        // 대상 위에 실제로 놓인 요소가 대상 안쪽이어야 한다 (다른 레이어에 덮여 있으면 hover 가 안 먹는다)
        const x = r.left + r.width / 2, y = r.top + r.height / 2;
        const top = document.elementFromPoint(x, y);
        return {x: x, y: y, covered: !(top && p.contains(top)),
                tag: p.tagName + "." + (p.getAttribute("class") || ""),
                over: top ? top.tagName + "." + (top.getAttribute("class") || "") : ""};
    }
    return null;
}"""

# 숨은 요소를 품은 "안 열린 탭 패널" 의 탭 버튼을 찾아 data-plc-tab="1" 로 표시한다. 못 찾으면 null.
#   panel = 요소에서 위로 올라가며 "부모가 보이는" 첫 숨은 조상 (= 접힌 탭 패널)
_JS_TAB_TARGET = "({idx, depth}) => {" + _JS_VISIBLE_FN + r"""
    document.querySelectorAll('[data-plc-tab]').forEach(n => n.removeAttribute('data-plc-tab'));
    const el = document.querySelector(`[data-plc-idx="${idx}"]`);
    if (!el) return null;
    let panel = el;
    while (panel.parentElement && panel.parentElement !== document.body && !plcVisible(panel.parentElement))
        panel = panel.parentElement;
    if (panel === el || !panel.parentElement) return null;
    const clickable = (t) => {
        if (!t || !plcVisible(t)) return false;
        if (t.tagName === "A") return /^(#|javascript:|$)/i.test((t.getAttribute("href") || "").trim());
        return true;
    };
    const pick = (t, how) => {
        if (!clickable(t)) return null;
        t.setAttribute("data-plc-tab", "1");
        return {how: how, text: (t.innerText || t.getAttribute("aria-label") || "").replace(/\s+/g, " ").trim().slice(0, 40)};
    };
    // 1) id 로 연결된 탭 (패널 ~ 요소 사이 숨은 조상 전부)
    for (let p = el; p && p !== panel.parentElement; p = p.parentElement) {
        const id = p.id;
        if (id) {
            const q = CSS.escape(id);
            for (const t of document.querySelectorAll(`[aria-controls="${q}"], a[href="#${q}"], [data-target="#${q}"], [data-bs-target="#${q}"], [data-tab="${q}"]`)) {
                const r = pick(t, "id:" + id); if (r) return r;
            }
        }
        const lb = p.getAttribute && p.getAttribute("aria-labelledby");
        if (lb) {
            const r = pick(document.getElementById(lb.split(/\s+/)[0]), "labelledby"); if (r) return r;
        }
    }
    // 2) 순번: 패널 형제(같은 태그) 중 몇 번째인지 → 같은 개수의 탭 버튼 목록에서 같은 순번
    const sibs = Array.from(panel.parentElement.children).filter(s => s.tagName === panel.tagName);
    const i = sibs.indexOf(panel);
    if (sibs.length < 2 || i < 0) return null;
    let anc = panel.parentElement;
    for (let d = 0; anc && anc !== document.body && d < depth; d++, anc = anc.parentElement) {
        const lists = anc.querySelectorAll('[role="tablist"], [class*="tab"]');
        for (const L of lists) {
            if (L.contains(panel) || panel.contains(L) || !plcVisible(L)) continue;
            for (const sel of ['[role="tab"]', 'button', 'a', 'li']) {
                const items = Array.from(L.querySelectorAll(sel)).filter(t => plcVisible(t));
                if (items.length === sibs.length) {
                    const t = sel === 'li' ? (items[i].querySelector('button, a, [role="tab"]') || items[i]) : items[i];
                    const r = pick(t, `index ${i + 1}/${sibs.length}`); if (r) return r;
                }
            }
        }
    }
    return null;
}"""

# 화면에 떠 있는 요소(position: fixed) 숨기기 / 되돌리기 — 배지(data-plc-badge)·범례는 건드리지 않는다
#   opacity 로 숨긴다 (visibility 는 자식이 visible 로 되살릴 수 있다). shadow DOM 안쪽까지 본다.
_JS_HIDE_FLOATING = r"""() => {
    window.__plcHidden = [];
    const walk = (root) => {
        for (const e of root.querySelectorAll("*")) {
            if (e.shadowRoot) walk(e.shadowRoot);
            if (e.hasAttribute("data-plc-badge") || e.hasAttribute("data-plc-legend")) continue;
            if (getComputedStyle(e).position !== "fixed") continue;   // sticky(탭 바 등 본문 흐름 안)는 그대로 둔다
            window.__plcHidden.push([e, e.style.getPropertyValue("opacity"), e.style.getPropertyPriority("opacity")]);
            e.style.setProperty("opacity", "0", "important");
        }
    };
    walk(document);
    return window.__plcHidden.length;
}"""
_JS_SHOW_FLOATING = r"""() => {
    for (const [e, v, pr] of (window.__plcHidden || [])) {
        if (v) e.style.setProperty("opacity", v, pr); else e.style.removeProperty("opacity");
    }
    window.__plcHidden = [];
}"""

# 탭 캡처 범위 계산 + 범위 바로 위에 범례 박스(absolute) 배치 → 잘라 찍을 영역(page 좌표) 반환.
#   idxs = 테두리 친 요소, ctx = 위아래 여백(px). lines/title 이 없으면 범례 없이 범위만.
_JS_TAB_CLIP = "({idxs, ctx, title, lines, boxStyle}) => {" + _JS_VISIBLE_FN + r"""
    let top = Infinity, bottom = -Infinity;
    for (const i of idxs) {
        const el = document.querySelector(`[data-plc-idx="${i}"]`);
        if (!el) continue;
        const r = plcRect(el);
        top = Math.min(top, r.top + window.scrollY);
        bottom = Math.max(bottom, r.bottom + window.scrollY);
    }
    if (!isFinite(top)) return null;
    const docH = document.documentElement.scrollHeight;
    const width = document.documentElement.clientWidth;
    let y0 = Math.max(0, top - ctx);
    const y1 = Math.min(docH, bottom + ctx);
    if (lines && lines.length) {
        const box = document.createElement("div");
        box.setAttribute("data-plc-badge", "temp");          // _JS_CLEAR_TEMP 로 같이 지운다
        box.setAttribute("data-plc-legend", "1");
        box.style.cssText = boxStyle + ";position:absolute;left:0;width:" + width + "px;z-index:2147483647";
        const head = document.createElement("div");
        head.textContent = title;
        head.style.cssText = "font-weight:700;margin-bottom:6px";
        box.appendChild(head);
        for (const l of lines) {
            const row = document.createElement("div");
            row.style.cssText = "margin:3px 0;word-break:break-all";
            const num = document.createElement("span");
            num.textContent = String(l.n);
            num.style.cssText = "display:inline-block;min-width:22px;padding:0 6px;margin-right:8px;border-radius:11px;"
                + `color:#fff;font-weight:700;text-align:center;background:${l.color}`;
            row.appendChild(num);
            row.appendChild(document.createTextNode(l.text));
            box.appendChild(row);
        }
        document.body.appendChild(box);
        const h = box.offsetHeight;
        y0 = Math.max(0, y0 - h);              // 범례 높이만큼 위로 넓혀 범례 아래에 원래 범위가 온다
        box.style.top = y0 + "px";
    }
    return {x: 0, y: y0, width: width, height: Math.max(1, y1 - y0)};
}"""

KIND_LABELS = {"new": "신규", "changed": "디자인변경", "recapture": "재캡처 — 기존 캡처 파일 없음", "known": "기존"}


# ─── 설정 파싱 ─────────────────────────────────────────────────────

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


def _parse_lines(block: str) -> list[str]:
    """여러 줄 문자열 → 줄 목록 ('#' 줄·빈 줄 제외, 앞뒤 공백 제거)."""
    lines = []
    for line in block.splitlines():
        s = line.strip()
        if s and not s.startswith("#"):
            lines.append(s)
    return lines


def normalize_text(value: str) -> str:
    """소문자화 + 구분자(- _ / . 공백 등)를 공백 하나로. 매칭은 이 결과 위에서 부분일치로 한다."""
    return " " + _RE_NON_WORD.sub(" ", (value or "").lower()).strip() + " "


def parse_keyword_rules(block: str | None = None) -> list[tuple[str, list[str], frozenset[str] | None]]:
    """KEYWORDS → [(키워드 원문, [정규화 단어...], 적용 sitecode 집합 또는 None), ...]
    줄 끝 '@sc1,sc2' 는 그 sitecode 에만 적용 (None = 전 sitecode). block 미지정 시 호출 시점의 KEYWORDS."""
    rules = []
    for line in _parse_lines(KEYWORDS if block is None else block):
        keyword, _, scope = line.partition("@")
        keyword = keyword.strip()
        sites = frozenset(s.strip().lower() for s in re.split(r"[,\s]+", scope) if s.strip()) or None
        words = [w for w in normalize_text(keyword).split() if w]
        if words:
            rules.append((keyword, words, sites))
    return rules


def rules_for_site(rules, sitecode: str):
    """sitecode 에 적용되는 규칙만 (scope 가 None 이거나 sitecode 를 포함)."""
    sc = (sitecode or "").lower()
    return [r for r in rules if r[2] is None or sc in r[2]]


def describe_rule(rule) -> str:
    keyword, _, sites = rule
    return keyword if sites is None else f"{keyword} @{','.join(sorted(sites))}"


def parse_sitecodes(block: str | None = None) -> list[str]:
    return list(dict.fromkeys(s.lower() for s in _parse_lines(SITECODES if block is None else block)))


def parse_pages(block: str | None = None) -> list[str]:
    pages = list(dict.fromkeys(s.lower() for s in _parse_lines(CHECK_PAGES if block is None else block)))
    unknown = [p for p in pages if p not in PAGE_SEGMENTS]
    if unknown:
        raise ValueError(f"CHECK_PAGES 에 모르는 페이지: {unknown} (가능: {list(PAGE_SEGMENTS)})")
    return pages


def path_segments(url: str) -> list[str]:
    """URL 경로를 '/' 로 쪼갠 구간들 (정규화). host·쿼리·#fragment 는 버린다."""
    path = urlparse(url or "").path
    return [normalize_text(unquote(seg)) for seg in path.split("/") if seg.strip()]


def match_rules(url: str, rules) -> list[str]:
    """경로 구간 **하나**에 규칙 단어가 모두 들어 있으면 그 규칙의 키워드 원문을 돌려준다.
    sitecode 한정은 호출 전에 rules_for_site() 로 거른다.
    ⚠ 구간을 합쳐서 보면 /summer/megasales/ 처럼 서로 다른 구간의 단어가 섞여 걸린다."""
    segments = path_segments(url)
    return [keyword for keyword, words, _ in rules
            if any(all(w in seg for w in words) for seg in segments)]


def is_excluded_link(url: str) -> bool:
    """URL 경로가 EXCLUDE_LINK_EXTENSIONS 로 끝나면 True (쿼리·#fragment 는 무시)."""
    if not EXCLUDE_LINK_EXTENSIONS:
        return False
    path = unquote(urlparse(url or "").path).lower().rstrip("/")
    return path.endswith(tuple(e.lower() for e in EXCLUDE_LINK_EXTENSIONS))


def _has_extension(url: str, extensions: list[str]) -> bool:
    path = unquote(urlparse(url or "").path).lower().rstrip("/")
    return bool(extensions) and path.endswith(tuple(e.lower() for e in extensions))


_resolved_links: dict[str, str] = {}           # 확인한 링크 → 최종 주소 ("" = 제외). 실행 1회 동안만 쓴다


def resolve_link(session, link: str, tag: str = "") -> str:
    """RESOLVE_LINK_EXTENSIONS 링크를 열어 최종 주소를 돌려준다. 제외할 링크면 "", 확인 실패면 원래 주소."""
    if not _has_extension(link, RESOLVE_LINK_EXTENSIONS):
        return link
    if link in _resolved_links:
        return _resolved_links[link]
    page = None
    try:
        page = session.new_page()
        response = page.goto(link, wait_until="domcontentloaded", timeout=RESOLVE_LINK_TIMEOUT_MS)
        page.wait_for_timeout(RESOLVE_LINK_WAIT_MS)
        status = response.status if response else None
        if status in (404, 410):
            final = ""
        elif status is not None and status >= 400:
            logger.warning("⚠️ %s: 링크 확인 실패 (HTTP %s) → 원래 주소로 둠: %s", tag, status, link)
            return link
        else:
            final = "" if _has_extension(page.url, RESOLVE_LINK_EXTENSIONS) else page.url
    except Exception as e:
        logger.warning("⚠️ %s: 링크 확인 실패 → 원래 주소로 둠: %s (%s)", tag, link, str(e).splitlines()[0][:120])
        return link
    finally:
        if page is not None:
            try:
                page.close()
            except Exception:
                pass
    _resolved_links[link] = final
    logger.debug("[%s] 링크 확인: %s → %s", tag, link, final or "제외")
    return final


# ─── URL ───────────────────────────────────────────────────────────

def build_url(sitecode: str, page: str) -> str:
    override = SITE_OVERRIDES.get(sitecode, {})
    base = override.get("base_domain", BASE_DOMAIN).rstrip("/")
    segment = override.get("segments", {}).get(page, PAGE_SEGMENTS[page])
    parts = ([sitecode] if override.get("include_sitecode", True) else []) + ([segment] if segment else [])
    return "/".join([base] + parts) + "/"


def _same_page(requested: str, final: str) -> bool:
    """host(www 무시) + path(끝 슬래시 무시)가 같으면 같은 페이지로 본다 (쿼리·#fragment 무시)."""
    a, b = urlparse(requested), urlparse(final)
    host = lambda h: (h or "").lower().removeprefix("www.")
    return host(a.netloc) == host(b.netloc) and a.path.rstrip("/") == b.path.rstrip("/")


# ─── 브라우저 세션 ─────────────────────────────────────────────────

class BrowserSession:
    """Chromium 1개를 띄워 여러 페이지에 재사용한다. 스레드당 1개."""

    def __init__(self) -> None:
        self._playwright = None
        self._browser = None
        self.context = None

    def start(self) -> None:
        self._playwright = sync_playwright().start()
        kwargs = {"headless": BROWSER_HEADLESS}
        if BROWSER_CHANNEL:
            kwargs["channel"] = BROWSER_CHANNEL
        self._browser = self._playwright.chromium.launch(**kwargs)
        self._new_context()

    def _new_context(self) -> None:
        kwargs = {"locale": BROWSER_LOCALE, "viewport": BROWSER_VIEWPORT}
        if BROWSER_USER_AGENT:
            kwargs["user_agent"] = BROWSER_USER_AGENT
        self.context = self._browser.new_context(**kwargs)
        self.context.set_default_timeout(BROWSER_TIMEOUT_MS)

    def new_page(self) -> Page:
        """작업마다 **새 컨텍스트**의 페이지를 준다 (브라우저 프로세스는 재사용).
        ⚠ 컨텍스트를 여러 사이트에 이어 쓰면 쿠키·세션 상태가 다음 사이트로 넘어간다 —
          2026-09-29 한 워커에서만 HTTP 400 이 연달아 난 뒤로 작업 단위로 격리한다."""
        try:
            if self.context is not None:
                self.context.close()
        except Exception:
            pass
        self._new_context()
        return self.context.new_page()

    def close(self) -> None:
        for obj in (self.context, self._browser):
            try:
                if obj:
                    obj.close()
            except Exception:
                pass
        try:
            if self._playwright:
                self._playwright.stop()
        except Exception:
            pass


def _get_thread_session() -> BrowserSession:
    session = getattr(_thread_local, "session", None)
    if session is None:
        session = BrowserSession()
        _thread_local.session = session       # start 가 중간에 실패해도 close 대상에 남도록 먼저 등록
        session.start()
    return session


def _close_thread_session() -> None:
    """현재 스레드의 세션을 닫는다 — 반드시 세션을 만든 워커 스레드 안에서 부를 것."""
    session = getattr(_thread_local, "session", None)
    if session is not None:
        session.close()
        _thread_local.session = None


def _dismiss_cookie_popup(page: Page, sitecode: str) -> None:
    if not COOKIE_CONSENT_SELECTORS:
        return
    # 셀렉터를 콤마로 묶어 한 번만 기다린다 (셀렉터 수만큼 대기가 늘지 않게)
    try:
        button = page.wait_for_selector(", ".join(COOKIE_CONSENT_SELECTORS), timeout=COOKIE_BANNER_WAIT_MS)
    except Exception:
        return
    # 동의 클릭이 같은 URL 재로드를 일으킬 수 있어 클릭 **전에** 네비게이션 대기를 건다.
    try:
        with page.expect_navigation(wait_until="load", timeout=COOKIE_RELOAD_TIMEOUT_MS):
            button.click()
    except PlaywrightTimeoutError:
        pass
    except Exception as e:
        logger.debug("[%s] cookie click failed: %s", sitecode, e)


def _scroll_through(page: Page) -> None:
    """한 화면씩 끝까지 내려 레이지 로딩 영역(배너·카드)을 띄운 뒤 맨 위로 돌아온다."""
    step = BROWSER_VIEWPORT["height"]
    y = 0
    for _ in range(SCROLL_MAX_STEPS):
        height = page.evaluate("() => document.documentElement.scrollHeight")
        if y >= height:
            break
        y += step
        page.evaluate("y => window.scrollTo(0, y)", y)
        page.wait_for_timeout(SCROLL_PAUSE_MS)
    else:
        logger.debug("scroll step limit reached (%d)", SCROLL_MAX_STEPS)
    try:
        page.wait_for_load_state("networkidle", timeout=SETTLE_NETWORKIDLE_MS)
    except Exception:
        pass
    page.evaluate("() => window.scrollTo(0, 0)")


# ─── 캡처 중복 방지 (요소 지문 · 상태 파일) ─────────────────────────

def element_key(url: str) -> str:
    """요소 식별용 링크 키 = host + path (쿼리·#fragment·끝 슬래시 제외, 소문자)."""
    p = urlparse(url or "")
    return (p.netloc.lower().removeprefix("www.") + p.path.rstrip("/")).lower()


def _clean_src(src: str) -> str:
    if not src or src.startswith("data:"):
        return ""                      # 레이지 로딩 placeholder
    p = urlparse(src)
    return (p.netloc + p.path).lower()


def design_fingerprint(desc: dict) -> tuple[str, dict]:
    """요소 디자인 지문 (12자리 해시) + 사람이 볼 요약."""
    parts: dict = {}
    if "size" in FINGERPRINT_FIELDS:
        step = max(1, FINGERPRINT_SIZE_STEP)
        parts["size"] = [round(desc.get("w", 0) / step) * step, round(desc.get("h", 0) / step) * step]
    if "classes" in FINGERPRINT_FIELDS:
        ignore = re.compile(FINGERPRINT_CLASS_IGNORE, re.IGNORECASE) if FINGERPRINT_CLASS_IGNORE else None
        parts["classes"] = sorted({c for c in (desc.get("classes") or "").split()
                                   if not (ignore and ignore.search(c))})
    if "images" in FINGERPRINT_FIELDS:
        srcs = list(desc.get("imgs") or [])
        for bg in desc.get("bgs") or []:
            srcs += _RE_CSS_URL.findall(bg)
        parts["images"] = sorted({c for c in map(_clean_src, srcs) if c})
    if "text" in FINGERPRINT_FIELDS:
        parts["text"] = " ".join(_RE_DIGITS.sub("", desc.get("text") or "").lower().split())[:200]
    raw = json.dumps(parts, sort_keys=True, ensure_ascii=False)
    return hashlib.sha1(raw.encode("utf-8")).hexdigest()[:12], parts


def _same_design(a: dict, b: dict) -> bool:
    """크기 외 항목이 같고, 크기는 허용오차 안이거나 한쪽이 0×0(숨김 상태)이면 같은 디자인."""
    if FINGERPRINT_SIZE_TOLERANCE <= 0 or not a or not b:
        return False
    if any(a.get(k) != b.get(k) for k in FINGERPRINT_FIELDS if k != "size"):
        return False
    sa, sb = a.get("size") or [0, 0], b.get("size") or [0, 0]
    if sa == [0, 0] or sb == [0, 0]:
        return True
    return all(abs(x - y) <= FINGERPRINT_SIZE_TOLERANCE for x, y in zip(sa, sb))


# ─── 영역 이미지 해시 (dHash) ──────────────────────────────────────

_image_hash_warned = False


def dhash_png(data: bytes, size: int = 8) -> str:
    """이미지 바이트 → dHash 16자리 hex. 흑백 (size+1)×size 로 줄인 뒤 가로로 이웃한 픽셀 밝기 비교."""
    from PIL import Image
    with Image.open(io.BytesIO(data)) as im:
        px = im.convert("L").resize((size + 1, size), Image.LANCZOS).tobytes()
    bits = 0
    for r in range(size):
        row = px[r * (size + 1):(r + 1) * (size + 1)]
        for c in range(size):
            bits = (bits << 1) | (row[c] > row[c + 1])
    return f"{bits:0{size * size // 4}x}"


def hash_distance(a: str, b: str) -> int:
    """두 dHash 의 해밍 거리 (다른 비트 수)."""
    return bin(int(a, 16) ^ int(b, 16)).count("1")


def _image_hash_keys(hit_items: list[dict]) -> list[str]:
    """요소별 기록 키 = 링크키#순번 (같은 링크가 한 페이지에 여러 요소면 DOM 순서로 1, 2, …)."""
    seen: dict[str, int] = {}
    keys = []
    for it in hit_items:
        ekey = element_key(it["abs"] or it["href"])
        seen[ekey] = seen.get(ekey, 0) + 1
        keys.append(f"{ekey}#{seen[ekey]}")
    return keys


def _compute_image_hashes(page: Page, hit_items: list[dict], descs: list, known_img: dict, tag: str) -> dict:
    """화면에 보이는 hit 요소 영역을 찍어 dHash 계산 → {idx: {"key", "hash", "prev", "dist"}}.
    숨은 요소·너무 작은 요소·찍기 실패한 요소는 빠진다. 찍은 뒤 맨 위로 스크롤을 되돌린다."""
    global _image_hash_warned
    out: dict[int, dict] = {}
    if IMAGE_HASH_MODE not in ("log", "detect"):
        return out
    try:
        import PIL  # noqa: F401
    except ImportError:
        if not _image_hash_warned:
            _image_hash_warned = True
            logger.warning("⚠️ Pillow 가 없어 영역 이미지 해시를 건너뜁니다 (pip install pillow)")
        return out
    keys = _image_hash_keys(hit_items)
    done = 0
    for it, desc, hkey in zip(hit_items, descs, keys):
        if done >= IMAGE_HASH_MAX_PER_PAGE:
            break
        d = desc or {}
        if not d.get("visible", True) or d.get("w", 0) < IMAGE_HASH_MIN_SIZE or d.get("h", 0) < IMAGE_HASH_MIN_SIZE:
            continue
        try:
            data = page.locator(f'[data-plc-idx="{it["idx"]}"]').first.screenshot(
                type="png", animations="disabled", timeout=IMAGE_HASH_TIMEOUT_MS)
            h = dhash_png(data)
        except Exception as e:
            logger.debug("[%s] 영역 해시 실패 #%s: %s", tag, it.get("n"), str(e).splitlines()[0][:150])
            continue
        done += 1
        prev = (known_img.get(hkey) or {}).get("hash", "")
        out[it["idx"]] = {"key": hkey, "hash": h, "prev": prev,
                          "dist": hash_distance(h, prev) if prev else None}
    try:
        page.evaluate("() => window.scrollTo(0, 0)")
    except Exception:
        pass
    return out


def _load_json_state(name: str, label: str) -> dict:
    path = OUTPUT_DIR / name
    if not path.exists():
        return {}
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except Exception as e:
        logger.warning("⚠️ %s 파일을 읽지 못해 새로 시작합니다: %s (%s)", label, path.name, e)
        return {}


def _save_json_state(name: str, state: dict, label: str) -> None:
    path = OUTPUT_DIR / name
    tmp = path.with_name(path.name + ".tmp")
    try:
        tmp.write_text(json.dumps(state, ensure_ascii=False, indent=1), encoding="utf-8")
        os.replace(tmp, path)
    except Exception as e:
        logger.warning("⚠️ %s 저장 실패: %s", label, e)


def _append_image_hash_log(rows: list[dict]) -> None:
    if not rows:
        return
    path = OUTPUT_DIR / IMAGE_HASH_LOG_NAME
    new = not path.exists()
    try:
        with open(path, "a", encoding="utf-8-sig", newline="") as f:
            w = csv.DictWriter(f, fieldnames=IMAGE_HASH_LOG_COLUMNS)
            if new:
                w.writeheader()
            w.writerows(rows)
    except Exception as e:
        logger.warning("⚠️ 이미지 해시 로그 기록 실패: %s", e)


def _append_csv_log(name: str, columns: list[str], rows: list[dict], label: str) -> None:
    """OUTPUT_DIR/name 에 행을 덧붙인다 (없으면 머리글부터). 메인 스레드에서만 부른다."""
    if not rows:
        return
    path = OUTPUT_DIR / name
    new = not path.exists()
    try:
        with open(path, "a", encoding="utf-8-sig", newline="") as f:
            w = csv.DictWriter(f, fieldnames=columns)
            if new:
                w.writeheader()
            w.writerows(rows)
    except Exception as e:
        logger.warning("⚠️ %s 실패: %s", label, e)


def load_capture_state() -> dict:
    """{"sitecode|page": {링크키: {지문: {"first_seen", "capture", "design"}}}}"""
    path = OUTPUT_DIR / CAPTURE_STATE_NAME
    if not path.exists():
        return {}
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except Exception as e:
        # 깨진 상태 파일 때문에 매일 전부 재캡처되지 않도록 옆으로 치우고 경고만 남긴다
        broken = path.with_name(f"{path.name}.broken_{time.strftime('%y%m%d_%H%M')}")
        try:
            os.replace(path, broken)
        except OSError:
            pass
        logger.warning("⚠️ 캡처 기록 파일을 읽지 못해 새로 시작합니다: %s (%s)", broken.name, e)
        return {}


def save_capture_state(state: dict) -> None:
    path = OUTPUT_DIR / CAPTURE_STATE_NAME
    tmp = path.with_name(path.name + ".tmp")
    try:
        tmp.write_text(json.dumps(state, ensure_ascii=False, indent=1), encoding="utf-8")
        os.replace(tmp, path)
    except Exception as e:
        logger.warning("⚠️ 캡처 기록 저장 실패: %s", e)


def _state_key(sitecode: str, page_key: str) -> str:
    return f"{sitecode}|{page_key}"


def _site_known(state: dict, sitecode: str) -> dict:
    """이 sitecode 의 모든 페이지 기록을 합친 {링크키: {지문: info}} — GNB/Footer 요소 판정용."""
    merged: dict = {}
    prefix = _state_key(sitecode, "")
    for key, bucket in state.items():
        if key.startswith(prefix):
            for ekey, fps in bucket.items():
                merged.setdefault(ekey, {}).update(fps)
    return merged


# ─── 한 사이트 검사 ────────────────────────────────────────────────

class RetryableHttpStatus(Exception):
    """RETRY_HTTP_STATUS 응답 — check_site_with_retry 가 새 컨텍스트로 다시 연다."""

    def __init__(self, status: int):
        super().__init__(f"HTTP {status}")
        self.status = status


def _result(sitecode, page, url, result, final_url="", keywords="", links="", capture="", detail="",
            prev_capture="", new_elements="", more_captures="", image_hashes="", excluded=""):
    # excluded 는 결과 CSV 에 안 쓰는 내부 값 — 메인 스레드가 꺼내 EXCLUDED_LINK_LOG_NAME 에 기록한다
    return {
        "excluded": excluded,
        "sitecode": sitecode, "page": page, "url": url, "final_url": final_url, "result": result,
        "keywords": keywords, "links": links, "capture": capture, "more_captures": more_captures,
        "prev_capture": prev_capture,
        "new_elements": new_elements, "image_hashes": image_hashes, "detail": detail,
        "checked_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }


def _format_link(item: dict) -> str:
    area = " [GNB/Footer]" if item["global_ui"] else ""
    hidden = f" {HIDDEN_TAG}" if item.get("hidden") else ""
    label = item["text"] or item["extra"]
    label = f"  ({label[:50]})" if label else ""
    return f"{item['abs'] or item['href']}{label}{area}{hidden}"


def _marks(items: list[dict]) -> list[dict]:
    """_JS_MARK 인자 — 기존 요소는 HIGHLIGHT_KNOWN_STYLE·BADGE_COLOR_KNOWN, 신규·변경은 HIGHLIGHT_STYLE·BADGE_COLOR_NEW."""
    return [{"idx": it["idx"], "n": it["n"],
             "outline": HIGHLIGHT_KNOWN_STYLE if it.get("kind") == "known" else HIGHLIGHT_STYLE,
             "color": BADGE_COLOR_KNOWN if it.get("kind") == "known" else BADGE_COLOR_NEW}
            for it in items]


def _legend_lines(hit_items: list[dict], revealed: dict[int, str]) -> list[dict]:
    """revealed = {요소 idx: 펼친 캡처 상대경로} — 숨은 요소 줄에 그 파일명을 적는다."""
    lines = []
    for it in hit_items[:MAX_LINKS_IN_REPORT]:
        area = "GNB/Footer" if it["global_ui"] else "본문"
        label = (it["text"] or it["extra"])[:60]
        text = f"[{area}] {label + ' → ' if label else ''}{it['abs'] or it['href']}  ({KIND_LABELS.get(it.get('kind'), '')})"
        if it.get("hidden"):
            text += LEGEND_HIDDEN_NOTE
            if it["idx"] in revealed:
                text += f" → 펼친 캡처: {Path(revealed[it['idx']]).name}"
        lines.append({"n": it["n"], "text": text,
                      "color": BADGE_COLOR_KNOWN if it.get("kind") == "known" else BADGE_COLOR_NEW})
    if len(hit_items) > MAX_LINKS_IN_REPORT:
        lines.append({"n": "", "color": "", "text": f"… 외 {len(hit_items) - MAX_LINKS_IN_REPORT}건"})
    return lines


def _capture_ref(path: Path) -> str:
    """리포트·기록에 적을 캡처 경로 — OUTPUT_DIR 아래면 상대경로, 밖이면 절대경로."""
    try:
        return path.relative_to(OUTPUT_DIR).as_posix()
    except ValueError:
        return str(path)


def _screenshot(page: Page, out: Path, **kw) -> None:
    """캡처 저장 — 확장자가 .jpg/.jpeg 면 CAPTURE_JPEG_QUALITY 로 JPEG 저장 (Playwright 가 확장자로 형식을 고른다)."""
    if out.suffix.lower() in (".jpg", ".jpeg"):
        kw["quality"] = CAPTURE_JPEG_QUALITY
    page.screenshot(path=str(out), **kw)


def _capture_exists(ref: str) -> bool:
    """기록에 적힌 캡처(_capture_ref 형식 — OUTPUT_DIR 기준 상대경로 또는 절대경로)가 실제로 있는지."""
    if not ref:
        return False
    path = Path(ref)
    try:
        return (path if path.is_absolute() else OUTPUT_DIR / path).is_file()
    except OSError:
        return False


def _capture_link(ref: str) -> str:
    """리포트 하이퍼링크 대상 — 절대경로는 file:// URI 로 바꾼다.
    ⚠ '#' 을 그대로 두면 Excel 이 그 뒤를 문서 내 위치로 잘라 읽는다 → %23 으로 인코딩.
      한글은 인코딩하지 않는다 — Path.as_uri() 처럼 UTF-8 로 %인코딩하면 Excel 이 깨진 글자로 푼다 (2026-10-01 확인)."""
    path = Path(ref)
    if not path.is_absolute():
        return ref
    return "file:///" + _RE_URI_ESCAPE.sub(lambda m: f"%{ord(m.group()):02X}", path.as_posix())


def _reveal_by_tab(page: Page, it: dict, hidden: list[dict], done: dict[int, str], tag: str) -> tuple[set[int], str]:
    """it 를 품은 안 열린 탭을 눌러 펼친다 → (펼친 뒤 보이는 숨은 요소 idx 집합, 누른 탭 텍스트).
    it 이 안 보이면 빈 집합."""
    target = page.evaluate(_JS_TAB_TARGET, {"idx": it["idx"], "depth": REVEAL_TAB_SEARCH_DEPTH})
    if not target:
        logger.debug("[%s] 탭 못 찾음: %s", tag, it["abs"] or it["href"])
        return set(), ""
    logger.debug("[%s] 탭 클릭 (%s) '%s'", tag, target["how"], target["text"])
    page.locator('[data-plc-tab="1"]').first.click(timeout=5_000)
    page.wait_for_timeout(REVEAL_TAB_WAIT_MS)
    pending = [h["idx"] for h in hidden if h["idx"] not in done]
    shown = set(page.evaluate(_JS_VISIBLE_IDXS, pending))
    if it["idx"] not in shown:
        logger.debug("[%s] 탭을 눌러도 안 보임: %s", tag, it["abs"] or it["href"])
        return set(), ""
    page.evaluate("i => document.querySelector(`[data-plc-idx=\"${i}\"]`).scrollIntoView({block: 'center'})", it["idx"])
    page.wait_for_timeout(REVEAL_TAB_WAIT_MS)
    return set(page.evaluate(_JS_VISIBLE_IDXS, pending)), target["text"]


def _tab_legend_lines(items: list[dict]) -> list[dict]:
    """탭 캡처 범례 — 전체 캡처 범례와 같은 형식, 숨김 경고 문구는 빼고 (이 캡처에서는 보이므로)."""
    lines = []
    for it in items[:MAX_LINKS_IN_REPORT]:
        area = "GNB/Footer" if it["global_ui"] else "본문"
        label = (it["text"] or it["extra"])[:60]
        lines.append({"n": it["n"],
                      "text": f"[{area}] {label + ' → ' if label else ''}{it['abs'] or it['href']}  ({KIND_LABELS.get(it.get('kind'), '')})",
                      "color": BADGE_COLOR_KNOWN if it.get("kind") == "known" else BADGE_COLOR_NEW})
    return lines


def _shoot_tab(page: Page, items: list[dict], out: Path, tag: str, tab_text: str) -> None:
    """탭을 연 상태에서: 테두리·배지 → 범례 → 위아래 여백 포함 범위만 잘라 찍기 → 임시 표시 제거."""
    page.evaluate(_JS_MARK, {"marks": _marks(items), "badge": CAPTURE_BADGE, "badgeStyle": BADGE_STYLE, "temp": True})
    clip = page.evaluate(_JS_TAB_CLIP, {
        "idxs": [h["idx"] for h in items], "ctx": REVEAL_TAB_CONTEXT_PX,
        "title": f"{LEGEND_TITLE} · {tag} · 탭 '{tab_text}' 을 눌러 연 화면 · hit {len(items)}건",
        "lines": _tab_legend_lines(items) if CAPTURE_LEGEND else [], "boxStyle": LEGEND_BOX_STYLE})
    if REVEAL_TAB_HIDE_FLOATING:
        page.evaluate(_JS_HIDE_FLOATING)
    try:
        if clip:
            _screenshot(page, out, full_page=True, clip=clip)
        else:
            _screenshot(page, out)
    finally:
        if REVEAL_TAB_HIDE_FLOATING:
            page.evaluate(_JS_SHOW_FLOATING)
        page.evaluate(_JS_CLEAR_TEMP)


def _capture_revealed(page: Page, hit_items: list[dict], out_dir: Path, name_fmt: str, tag: str) -> dict[int, str]:
    """숨은 hit 요소를 펼쳐 뷰포트 캡처 → {요소 idx: 캡처 경로(_capture_ref)}.
    본문 요소는 먼저 안 열린 탭을 눌러 보고(CAPTURE_REVEAL_TABS, <캡처명>_tab.jpg),
    아니면 가장 가까운 보이는 조상에 hover 해 메뉴를 펼친다(<캡처명>_menu.jpg).
    name_fmt = 캡처 파일명 틀 — '{}' 자리에 REVEAL_TAB_SUFFIX / REVEAL_CAPTURE_SUFFIX(+번호)가 들어간다."""
    hidden = [it for it in hit_items if it.get("hidden")]
    done: dict[int, str] = {}
    shots = 0
    for it in hidden:
        if it.get("kind") == "known":       # 이미 찍은 요소 때문에 메뉴를 다시 펼쳐 찍지 않는다 (같이 보이면 테두리는 그린다)
            continue
        if it["idx"] in done:
            continue
        if shots >= REVEAL_MAX_CAPTURES:
            break
        if CAPTURE_REVEAL_TABS and not it["global_ui"]:
            try:
                shown, tab_text = _reveal_by_tab(page, it, hidden, done, tag)
                if shown:
                    shots += 1
                    out = out_dir / name_fmt.format(REVEAL_TAB_SUFFIX + ("" if shots == 1 else str(shots)))
                    _shoot_tab(page, [h for h in hidden if h["idx"] in shown], out, tag, tab_text)
                    rel = _capture_ref(out)
                    for i in shown:
                        done[i] = rel
                    continue
            except Exception as e:
                logger.debug("[%s] 탭 펼친 캡처 실패: %s", tag, str(e).splitlines()[0][:150])
        try:
            target = page.evaluate(_JS_REVEAL_TARGET, it["idx"])
            if not target:
                continue
            logger.debug("[%s] hover 대상: %s%s", tag, target["tag"][:80],
                         f" (덮고 있는 요소: {target['over'][:80]})" if target["covered"] else "")
            page.mouse.move(0, 0)
            page.mouse.move(target["x"], target["y"], steps=REVEAL_MOUSE_STEPS)
            page.wait_for_timeout(REVEAL_HOVER_WAIT_MS)
            pending = [h["idx"] for h in hidden if h["idx"] not in done]
            shown = set(page.evaluate(_JS_VISIBLE_IDXS, pending))
            if it["idx"] not in shown:
                logger.debug("[%s] hover 로 안 펼쳐짐: %s", tag, it["abs"] or it["href"])
                continue
            shots += 1
            suffix = REVEAL_CAPTURE_SUFFIX + ("" if shots == 1 else str(shots))
            out = out_dir / name_fmt.format(suffix)
            page.evaluate(_JS_MARK, {"marks": _marks([h for h in hidden if h["idx"] in shown]),
                                     "badge": CAPTURE_BADGE, "badgeStyle": BADGE_STYLE, "temp": True})
            _screenshot(page, out)                  # 펼친 상태는 뷰포트만 (전체 캡처는 스크롤하며 메뉴가 닫힌다)
            page.evaluate(_JS_CLEAR_TEMP)
            rel = _capture_ref(out)
            for i in shown:
                done[i] = rel
        except Exception as e:
            logger.debug("[%s] 펼친 캡처 실패: %s", tag, str(e).splitlines()[0][:150])
    if hidden:
        try:                                        # 메뉴를 닫고 전체 캡처로 넘어간다
            page.mouse.move(0, 0)
            page.wait_for_timeout(REVEAL_HOVER_WAIT_MS)
        except Exception:
            pass
    return done


def _rescroll_hidden(page: Page, hit_items: list[dict], descs: list, tag: str) -> list:
    """숨김 판정된 본문 hit 요소를 화면 가운데로 스크롤해 기다린 뒤(페이드인 애니메이션) 다시 판정 → 새 descs."""
    targets = [it["idx"] for it, d in zip(hit_items, descs)
               if d and not d.get("visible", True) and not it["global_ui"]
               and d.get("w", 0) >= 1 and d.get("h", 0) >= 1][:RESCROLL_HIDDEN_MAX]
    if not targets:
        return descs
    try:
        for i in targets:
            page.evaluate("i => { const el = document.querySelector(`[data-plc-idx=\"${i}\"]`);"
                          " if (el) el.scrollIntoView({block: 'center'}); }", i)
            page.wait_for_timeout(RESCROLL_HIDDEN_WAIT_MS)
        page.evaluate("() => window.scrollTo(0, 0)")
        new = page.evaluate(_JS_DESCRIBE, [it["idx"] for it in hit_items])
    except Exception as e:
        logger.debug("[%s] 숨김 요소 재스크롤 실패: %s", tag, str(e).splitlines()[0][:150])
        return descs
    shown = sum(1 for o, n in zip(descs, new) if o and n and not o.get("visible", True) and n.get("visible"))
    logger.debug("[%s] 숨김 요소 재스크롤 %d개 → %d개 보임", tag, len(targets), shown)
    return new


def check_site(sitecode: str, page_key: str, rules, capture: bool, run_date: str,
               known: dict | None = None, known_site: dict | None = None, known_img: dict | None = None) -> dict:
    """known = 이 (sitecode, page) 의 캡처 기록 {링크키: {지문: info}} — 읽기 전용.
    known_site = 이 sitecode 전 페이지의 기록을 합친 것 — GNB/Footer 요소는 여기서 찾는다 (미지정 시 known).
    known_img = 이 (sitecode, page) 의 영역 이미지 해시 기록 {링크키#순번: {"hash", …}} — 읽기 전용."""
    known = known or {}
    known_img = known_img or {}
    known_site = known if known_site is None else known_site
    url = build_url(sitecode, page_key)
    tag = f"{sitecode}/{page_key}"
    session = _get_thread_session()
    page = session.new_page()
    try:
        response = page.goto(url, wait_until=BROWSER_WAIT_UNTIL)
        status = response.status if response else None
        if status in RETRY_HTTP_STATUS:
            raise RetryableHttpStatus(status)
        if status is not None and status >= 400:
            return _result(sitecode, page_key, url, f"{RESULT_FAIL_PREFIX}(HTTP {status})", page.url)
        if not _same_page(url, page.url):
            return _result(sitecode, page_key, url, f"{RESULT_FAIL_PREFIX}(redirect)", page.url,
                           detail=f"redirect → {page.url}")

        _dismiss_cookie_popup(page, tag)
        _scroll_through(page)

        items = page.evaluate(_JS_COLLECT, {
            "selector": CLICKABLE_SELECTOR,
            "textAttrs": TEXT_ATTRIBUTES,
            "uiSelector": GLOBAL_UI_SELECTOR,
            "excludeSelector": EXCLUDE_HIT_SELECTOR,
        })
        logger.debug("[%s] clickable elements: %d", tag, len(items))

        site_rules = rules_for_site(rules, sitecode)
        site_exclude_rules = rules_for_site(parse_keyword_rules(EXCLUDE_LINK_KEYWORDS), sitecode)
        matched_rules: list[str] = []
        hit_items: list[dict] = []
        excluded_hits: list[dict] = []     # 제외 키워드로 뺀 링크 중 캠페인 키워드에도 걸린 것 (메일 요약용 기록)
        for item in items:
            if EXCLUDE_GLOBAL_UI and item["global_ui"]:
                continue
            if item.get("excluded"):
                continue
            # 상대경로도 브라우저가 해석한 절대 URL(abs)로 본다
            link = item["abs"] or item["href"]
            if is_excluded_link(link):
                continue
            hits = match_rules(link, site_rules)
            if hits and _has_extension(link, RESOLVE_LINK_EXTENSIONS):
                link = resolve_link(session, link, tag)
                if not link:
                    continue
                item["abs"] = link                  # 이후 기록 · 메일 · 캡처는 최종 주소로
                hits = match_rules(link, site_rules)
            ex_hits = match_rules(link, site_exclude_rules) if site_exclude_rules else []
            if ex_hits:
                if hits and not any(e["link"] == link for e in excluded_hits):
                    excluded_hits.append({"exclude_rule": ", ".join(ex_hits), "keyword": ", ".join(hits), "link": link})
                continue
            if not hits:
                continue
            hit_items.append(item)
            for h in hits:
                if h not in matched_rules:
                    matched_rules.append(h)
        excluded_json = json.dumps(excluded_hits, ensure_ascii=False) if excluded_hits else ""

        if not hit_items:
            return _result(sitecode, page_key, url, RESULT_MISS, page.url,
                           detail=f"clickable {len(items)}", excluded=excluded_json)

        # ── 요소별 디자인 지문 → 이미 캡처한 요소인지 판정 ──
        descs = page.evaluate(_JS_DESCRIBE, [it["idx"] for it in hit_items])
        if RESCROLL_HIDDEN:
            descs = _rescroll_hidden(page, hit_items, descs, tag)
        for n, (it, desc) in enumerate(zip(hit_items, descs), start=1):
            it["n"] = n                                              # 캡처 배지·범례 번호
            it["hidden"] = not (desc or {}).get("visible", True)     # 접힌 메뉴 안 등 화면에 안 보임
        # 영역 이미지 해시 — 테두리·범례를 그리기 전에 찍는다
        img_hashes = _compute_image_hashes(page, hit_items, descs, known_img, tag)
        new_elems: dict[tuple[str, str], dict] = {}     # (링크키, 지문) → 신규/변경 정보
        link_kind: dict[str, str] = {}                  # 링크키 → "new" / "changed" / "recapture" / "known"
        prev_captures: list[tuple[str, str]] = []       # (first_seen, capture)
        for it, desc in zip(hit_items, descs):
            ekey = element_key(it["abs"] or it["href"])
            fp, design = design_fingerprint(desc or {})
            # GNB/Footer 는 페이지 공통 — 다른 페이지에서 이미 찍었으면 다시 안 찍는다
            seen_fps = (known_site if it["global_ui"] else known).get(ekey, {})
            # 지문이 달라도 크기만 조금 다른(또는 숨김 상태 0×0) 같은 디자인이면 그 기록을 쓴다
            match_fp = fp if fp in seen_fps else next(
                (f for f, inf in seen_fps.items() if _same_design(design, inf.get("design") or {})), fp)
            # 기록에 있어도 그 캡처 파일이 실제로 없으면(지워짐·옮겨짐) 다시 찍는다
            img = img_hashes.get(it["idx"]) or {}
            img_changed = (IMAGE_HASH_MODE == "detect" and img.get("dist") is not None
                           and img["dist"] > IMAGE_HASH_THRESHOLD)
            if img_changed:
                logger.debug("[%s] #%s 영역 이미지 변화 거리 %s → 디자인 변경으로 다시 찍는다", tag, it["n"], img["dist"])
            if (match_fp in seen_fps and not img_changed
                    and (not VERIFY_CAPTURE_EXISTS or _capture_exists(seen_fps[match_fp].get("capture", "")))):
                it["kind"] = "known"
                info = seen_fps[match_fp]
                prev_captures.append((info.get("first_seen", ""), info.get("capture", "")))
                link_kind.setdefault(ekey, "known")
                continue
            kind = ("changed" if img_changed else "recapture" if match_fp in seen_fps
                    else "changed" if seen_fps else "new")
            it["kind"] = kind
            new_elems.setdefault((ekey, fp), {"key": ekey, "fp": fp, "kind": kind, "design": design,
                                              "idxs": []})["idxs"].append(it["idx"])
            if link_kind.get(ekey) != "changed":
                link_kind[ekey] = kind

        # ── 리포트용 링크 목록 (링크당 1줄 + 신규/변경 태그) ──
        matched_links: list[str] = []
        seen_links: set[str] = set()
        for it in hit_items:
            ekey = element_key(it["abs"] or it["href"])
            if ekey in seen_links:
                continue
            seen_links.add(ekey)
            tag_txt = {"new": "  🆕신규", "changed": "  🔄디자인변경",
                       "recapture": "  ♻재캡처"}.get(link_kind.get(ekey, ""), "")
            matched_links.append(_format_link(it) + tag_txt)

        capture_rel = ""
        more_captures: list[str] = []
        if capture and new_elems:
            main_rel = ""
            revealed: dict[int, str] = {}
            shots: list[str] = []
            hidden_idxs = {it["idx"] for it in hit_items if it["hidden"]}
            new_idxs = {i for el in new_elems.values() for i in el["idxs"]}
            try:
                # 날짜 폴더 없이 sitecode 폴더에 모은다 (1회성 캡처라 날짜별로 나눌 만큼 쌓이지 않는다)
                # 파일명 = <sitecode>_<page>[_menu]_<YYMMDD>_<HHMM>.jpg — 날짜·시각은 항상 맨 뒤
                out_dir = CAPTURE_DIR / sitecode
                name_fmt = f"{sitecode}_{page_key}{{}}_{datetime.now():{CAPTURE_TIME_FORMAT}}{CAPTURE_IMAGE_EXT}"
                out = out_dir / name_fmt.format("")
                out_dir.mkdir(parents=True, exist_ok=True)
                if CAPTURE_HIDE_SELECTOR:
                    page.add_style_tag(content=f"{CAPTURE_HIDE_SELECTOR} {{ display: none !important; }}")
                # ⚠ 순서: 펼친 캡처 → 범례 → 배지 → 전체 캡처.
                #   범례를 넣어 본문이 밀린 뒤에는 GNB 메뉴가 hover 로 안 열린다 (2026-10-01 확인).
                #   배지 좌표도 범례가 들어간 뒤에 잡아야 맞는다.
                if CAPTURE_REVEAL_HIDDEN:
                    revealed = _capture_revealed(page, hit_items, out_dir, name_fmt, tag)
                # 전체 캡처는 새 요소가 화면에 보일 때만 찍는다. 새 요소가 전부 숨은 요소이고 펼친 캡처에
                # 잡혔으면 전체 캡처에는 테두리가 하나도 없으니 생략한다. (하나도 못 펼쳤으면 범례라도 남기려고 찍는다)
                if (new_idxs - hidden_idxs) or not (new_idxs & set(revealed)):
                    if CAPTURE_LEGEND:
                        page.evaluate(_JS_LEGEND, {
                            "title": f"{LEGEND_TITLE} · {tag} · hit {len(hit_items)}건 · 키워드: {', '.join(matched_rules)}",
                            "lines": _legend_lines(hit_items, revealed), "boxStyle": LEGEND_BOX_STYLE})
                    # 테두리는 지금 실제로 보이는 요소에 — 탭을 눌러 열어 둔 패널 안 요소도 같이 표시된다
                    visible_now = set(page.evaluate(_JS_VISIBLE_IDXS, [it["idx"] for it in hit_items]))
                    page.evaluate(_JS_MARK, {"marks": _marks([it for it in hit_items
                                                              if not it["hidden"] or it["idx"] in visible_now]),
                                             "badge": CAPTURE_BADGE, "badgeStyle": BADGE_STYLE, "temp": False})
                    if CAPTURE_SETTLE_MS and CAPTURE_FULL_PAGE:
                        # 전체 캡처는 순간적으로 화면 높이를 페이지 전체로 늘려 찍는데, 그때 KV 가 이미지를 다시 골라
                        # 저화질 미리보기가 찍힌다 → 미리 늘려 두고 기다린 뒤 찍는다. (이 page 는 캡처 후 닫으므로 되돌리지 않는다)
                        full_h = page.evaluate("() => document.documentElement.scrollHeight")
                        page.set_viewport_size({"width": BROWSER_VIEWPORT["width"], "height": int(full_h)})
                        page.wait_for_timeout(CAPTURE_SETTLE_MS)
                    _screenshot(page, out, full_page=CAPTURE_FULL_PAGE)
                    main_rel = _capture_ref(out)
                shots = list(dict.fromkeys(([main_rel] if main_rel else []) + list(revealed.values())))
            except Exception as e:
                logger.warning("⚠️ %s: 캡처 실패 — %s", tag, e)
            if shots:
                # 요소별 대표 캡처: 보이는 요소 = 전체 캡처 / 숨은 요소 = 펼친 캡처(있으면)
                for el in new_elems.values():
                    idxs = el.pop("idxs")
                    shown = [revealed[i] for i in idxs if i in revealed]
                    el["capture"] = (shown[0] if shown and all(i in hidden_idxs for i in idxs) else main_rel) or shots[0]
                firsts = [el["capture"] for el in new_elems.values()]
                capture_rel = main_rel if main_rel in firsts else firsts[0]
                more_captures = [c for c in shots if c != capture_rel]
        for el in new_elems.values():
            el.pop("idxs", None)

        prev = max((c for c in prev_captures if c[1]), default=("", ""))[1]
        return _result(sitecode, page_key, url, RESULT_HIT, page.url,
                       keywords=", ".join(matched_rules),
                       links="\n".join(matched_links),
                       capture=capture_rel,
                       more_captures="\n".join(more_captures),
                       prev_capture=prev,
                       # 캡처에 성공했을 때만 기록 대상으로 넘긴다 (못 찍었으면 다음 실행에서 다시 시도)
                       new_elements=json.dumps(list(new_elems.values()), ensure_ascii=False) if capture_rel else "",
                       image_hashes=json.dumps([{**img_hashes[it["idx"]], "n": it["n"], "kind": it.get("kind", ""),
                                                 "link": it["abs"] or it["href"]}
                                                for it in hit_items if it["idx"] in img_hashes],
                                               ensure_ascii=False) if img_hashes else "",
                       detail=f"clickable {len(items)} / hit {len(hit_items)} / new {len(new_elems)}",
                       excluded=excluded_json)
    finally:
        try:
            page.close()
        except Exception:
            pass


def check_site_with_retry(sitecode: str, page_key: str, rules, capture: bool, run_date: str,
                          known: dict | None = None, known_site: dict | None = None,
                          known_img: dict | None = None) -> dict:
    last_error = ""
    last_status = None
    for attempt in range(RETRY_COUNT + 1):
        if attempt:
            time.sleep(RETRY_DELAY_SEC)
        try:
            return check_site(sitecode, page_key, rules, capture, run_date, known, known_site, known_img)
        except RetryableHttpStatus as e:
            last_status, last_error = e.status, f"HTTP {e.status}"
            logger.debug("[%s/%s] attempt %d: HTTP %s → retry", sitecode, page_key, attempt + 1, e.status)
        except Exception as e:
            last_status = None
            last_error = f"{type(e).__name__}: {str(e).splitlines()[0][:150]}"
            logger.debug("[%s/%s] attempt %d failed: %s", sitecode, page_key, attempt + 1, last_error)
    if last_status is not None:
        return _result(sitecode, page_key, build_url(sitecode, page_key),
                       f"{RESULT_FAIL_PREFIX}(HTTP {last_status})",
                       detail=f"{RETRY_COUNT + 1}회 모두 HTTP {last_status}")
    kind = "timeout" if "Timeout" in last_error else "error"
    return _result(sitecode, page_key, build_url(sitecode, page_key), f"{RESULT_FAIL_PREFIX}({kind})",
                   detail=last_error)


# ─── 메일 알림 (처음 hit 된 sitecode) ──────────────────────────────

def _capture_path(ref: str) -> Path:
    """_capture_ref 형식(OUTPUT_DIR 기준 상대경로 또는 절대경로) → 실제 경로."""
    path = Path(ref)
    return path if path.is_absolute() else OUTPUT_DIR / path


def _share_path(path: Path) -> str:
    """메일에 적을 경로. 사용자 홈 아래면 홈을 뗀다 (받는 사람마다 로컬 경로 앞부분이 다르다)."""
    try:
        return str(Path(path).relative_to(Path.home()))
    except ValueError:
        return str(path)


def _capture_label(path: Path) -> str:
    """메일에 적을 캡처 파일 표기. CAPTURE_DIR 기준 상대경로, 그 밖이면 파일명만."""
    try:
        return str(Path(path).relative_to(CAPTURE_DIR))
    except ValueError:
        return Path(path).name


def _excluded_html(excluded: list[dict]) -> str:
    """첫 hit 메일용 — 지금 쓰는 제외 키워드 + 이번 실행에서 그 규칙으로 뺀 링크(sitecode · 규칙 · URL)를 작은 회색 글씨로.
    excluded = [{"sitecode", "exclude_rule", "link"}, ...]. 제외 규칙이 하나도 없으면 빈 문자열."""
    esc = html.escape
    rules = [describe_rule(r) for r in parse_keyword_rules(EXCLUDE_LINK_KEYWORDS)]
    if not rules and not excluded:
        return ""
    out = [f'<div style="font-size:{MAIL_SUMMARY_FONT_SIZE};color:#888;margin:0 0 14px">'
           f'<b>제외 키워드</b>: {esc(" | ".join(rules)) if rules else "없음"}']
    seen: set[tuple[str, str]] = set()
    rows = []
    for e in sorted(excluded, key=lambda e: (e["sitecode"], e["link"])):
        if (e["sitecode"], e["link"]) in seen:
            continue
        seen.add((e["sitecode"], e["link"]))
        rows.append(f'<tr><td style="padding:0 10px 0 0">{esc(e["sitecode"])}</td>'
                    f'<td style="padding:0 10px 0 0">{esc(e["exclude_rule"])}</td>'
                    f'<td><a style="color:#888" href="{esc(e["link"], quote=True)}">{esc(e["link"])}</a></td></tr>')
    if rows:
        out.append(f'<br>이번 실행에서 제외 키워드로 뺀 링크 {len(rows)}건'
                   f'<table style="font-size:{MAIL_SUMMARY_FONT_SIZE};color:#888;border-collapse:collapse">'
                   + "".join(rows) + "</table>")
    out.append("</div>")
    return "".join(out)


def _landing_links(rows: list[dict]) -> list[str]:
    """결과 행들의 매칭 링크(타겟 랜딩 URL)를 중복 없이 순서대로."""
    seen: list[str] = []
    for row in rows:
        for ln in (row.get("links") or "").split("\n"):
            link = ln.strip().partition(" ")[0]
            if link.startswith("http") and link not in seen:
                seen.append(link)
    return seen


def load_schedule() -> dict[str, dict]:
    """일정 엑셀 → {sitecode: {"start", "end", "urls": [..], "names": {url키: Page Name}}}. 못 읽으면 빈 dict."""
    if not SCHEDULE_XLSX.strip():
        return {}
    try:
        import openpyxl
        from openpyxl.utils import column_index_from_string as col
        wb = openpyxl.load_workbook(SCHEDULE_XLSX, read_only=True, data_only=True)
        rows = list(wb[SCHEDULE_SHEET].iter_rows(min_row=SCHEDULE_HEADER_ROW, values_only=True))
        wb.close()
    except Exception as e:
        logger.warning("⚠️ 일정 엑셀을 못 읽어 일정 대비 판정을 뺀다 — %s", str(e)[:200])
        return {}
    header = [str(c).strip() if c is not None else "" for c in rows[0]]
    if SCHEDULE_SITE_HEADER not in header:
        logger.warning("⚠️ 일정 엑셀에 '%s' 머리글이 없어 일정 대비 판정을 뺀다.", SCHEDULE_SITE_HEADER)
        return {}
    si = header.index(SCHEDULE_SITE_HEADER)
    cols = lambda spec: [col(c.strip()) - 1 for c in spec.split(",") if c.strip()]
    s_cols, e_cols = cols(SCHEDULE_START_COL), cols(SCHEDULE_END_COL)
    u_i = col(SCHEDULE_URL_COL) - 1 if SCHEDULE_URL_COL.strip() else None
    n_i = col(SCHEDULE_PAGENAME_COL) - 1 if SCHEDULE_PAGENAME_COL.strip() else None
    cell = lambda r, i: r[i] if i is not None and i < len(r) else None
    as_date = lambda v: v.date() if isinstance(v, datetime) else None
    out: dict[str, dict] = {}
    for r in rows[1:]:
        sc = str(cell(r, si) or "").strip().lower()
        if not sc or sc in out:
            continue
        raw_urls = [u.strip() for u in str(cell(r, u_i) or "").split("\n")]
        raw_names = [n.strip() for n in str(cell(r, n_i) or "").split("\n")]
        urls = [u for u in raw_urls if u.startswith("http")]
        names = {_url_key(u): (raw_names[k] if k < len(raw_names) else "")
                 for k, u in enumerate(raw_urls) if u.startswith("http")}
        starts = [d for d in (as_date(cell(r, i)) for i in s_cols) if d]
        ends = [d for d in (as_date(cell(r, i)) for i in e_cols) if d]
        out[sc] = {"start": min(starts, default=None), "end": max(ends, default=None), "urls": urls, "names": names}
    return out


def schedule_source_label() -> str:
    """메일에 적을 일정 기준 — '261209 18:15 <원본 파일명> 기반 (Auto 파일명)'. 일정 파일이 없으면 빈 문자열."""
    if not SCHEDULE_XLSX.strip():
        return ""
    auto = Path(SCHEDULE_XLSX).name
    if SCHEDULE_SOURCE_MARKER.strip():
        try:
            raw = (Path(SCHEDULE_XLSX).parent / SCHEDULE_SOURCE_MARKER).read_text(encoding="utf-8").strip()
            name = raw.split("|", 1)[0]
            m = re.match(r"^(\d{6})_(\d{2})(\d{2})_(.+)$", name)
            src = f"{m.group(1)} {m.group(2)}:{m.group(3)} {m.group(4)}" if m else name
            if src:
                where = f" {SCHEDULE_SOURCE_DESC.strip()}" if SCHEDULE_SOURCE_DESC.strip() else ""
                return f"{src}{where} 기반 (운영 일정 파일 {auto})"
        except OSError as e:
            logger.info("일정 원본 마커를 못 읽음: %s", e)
    return f"운영 일정 파일 {auto} 기준"


def schedule_verdict(info: dict | None, detected: str) -> tuple[str, str]:
    """(판정 문구, 색). detected = 감지일 YYYY-MM-DD."""
    if not info or not info.get("start"):
        return "일정 파일에 올해 시작일 없음", MAIL_COLOR_MUTED
    d = datetime.strptime(detected, "%Y-%m-%d").date()
    s, e = info["start"], info.get("end")
    period = f"일정 {s:%m/%d} ~ {e:%m/%d}" if e else f"일정 시작 {s:%m/%d}"
    if d < s:
        return f"일정보다 {(s - d).days}일 빠르게 감지 ({period})", MAIL_COLOR_WARN
    if d == s:
        return f"시작일 당일 감지 ({period})", MAIL_COLOR_OK
    if e and d > e:
        return f"일정 종료 후 감지, 종료 {(d - e).days}일 뒤 ({period})", MAIL_COLOR_BAD
    return f"시작일보다 {(d - s).days}일 늦게 감지 ({period})", MAIL_COLOR_BAD


def _url_key(url: str) -> str:
    p = urlparse(url)
    return (p.netloc or "").lower().removeprefix("www.") + p.path.rstrip("/").lower()


def check_landings(urls: list[str]) -> dict[str, tuple[str, str, str]]:
    """랜딩 URL 을 열어 {url: (짧은 상태, 색, AA 페이지명)}. 브라우저를 못 띄우면 빈 dict."""
    out: dict[str, tuple[str, str, str]] = {}
    if not urls:
        return out
    try:
        pw = sync_playwright().start()
    except Exception as e:
        logger.warning("⚠️ 랜딩 live 확인 생략 — 브라우저 시작 실패: %s", str(e)[:200])
        return out
    try:
        kwargs = {"headless": True}
        if BROWSER_CHANNEL:
            kwargs["channel"] = BROWSER_CHANNEL
        browser = pw.chromium.launch(**kwargs)
        for url in urls:
            ctx_kw = {"locale": BROWSER_LOCALE, "viewport": BROWSER_VIEWPORT}
            if BROWSER_USER_AGENT:
                ctx_kw["user_agent"] = BROWSER_USER_AGENT
            ctx = browser.new_context(**ctx_kw)
            page = ctx.new_page()
            try:
                resp = page.goto(url, wait_until="domcontentloaded", timeout=LANDING_CHECK_TIMEOUT_MS)
                status = resp.status if resp else None
                final = page.url
                title = (page.title() or "").lower()
                if status is not None and status >= 400:
                    out[url] = (str(status), MAIL_COLOR_BAD, "")
                elif not _same_page(url, final):
                    home = len(urlparse(final).path.strip("/").split("/")) <= 1
                    out[url] = ("홈 이동" if home else "다른 페이지", MAIL_COLOR_WARN, "")
                elif any(w in title for w in LANDING_SOFT404_TITLE_WORDS):
                    out[url] = ("404", MAIL_COLOR_BAD, "")
                else:
                    _dismiss_cookie_popup(page, url)
                    name = ""
                    try:
                        page.wait_for_function(LANDING_PAGENAME_JS, timeout=LANDING_PAGENAME_WAIT_MS)
                        name = str(page.evaluate(LANDING_PAGENAME_JS) or "")
                    except Exception:
                        pass
                    out[url] = (str(status or "OK"), MAIL_COLOR_OK, name)
            except Exception as e:
                logger.info("랜딩 확인 실패 %s: %s", url, str(e).splitlines()[0][:120])
                out[url] = ("확인 실패", MAIL_COLOR_WARN, "")
            finally:
                ctx.close()
        browser.close()
    except Exception as e:
        logger.warning("⚠️ 랜딩 live 확인 중 오류 — %s", str(e)[:200])
    finally:
        pw.stop()
    return out


def _first_hit_html(first_hits: dict[str, list[dict]],
                    excluded: list[dict] | None = None,
                    detected: dict[str, str] | None = None) -> tuple[str, list[tuple[str, Path]]]:
    """메일 본문 HTML 과 인라인으로 넣을 이미지 [(content-id, 경로)] 를 만든다. first_hits = {sitecode: [결과 행, ...]}
    detected = {sitecode: 감지일 YYYY-MM-DD} (없으면 오늘)."""
    esc = html.escape
    today = datetime.now().strftime("%Y-%m-%d")
    detected = detected or {}
    parts = ['<div style="font-family:Segoe UI,Malgun Gothic,sans-serif;font-size:10.5pt">',
             f"<p>지금까지 hit 가 없던 sitecode <b>{len(first_hits)}개</b>에서 타겟 링크가 처음 발견됐습니다.</p>"]
    links_by_site = {sc: _landing_links(first_hits[sc]) for sc in first_hits}
    schedule = load_schedule()
    live: dict[str, tuple[str, str]] = {}
    if LANDING_CHECK:
        targets = [u for sc in sorted(links_by_site) for u in links_by_site[sc][:LANDING_CHECK_MAX_PER_SITE]]
        live = check_landings(list(dict.fromkeys(targets)))
    # 맨 위 요약 — 한 행 = sitecode + 랜딩 URL 1개. 앞 두 칸(sitecode, URL)은 링크 없는 글자라
    # 두 칸을 드래그하면 sitecode 와 URL 이 한 번에 복사된다 (엑셀에 붙이면 두 열). 열어 보기는 끝 칸 '열기'.
    summary: list[str] = []
    missing: list[str] = []
    font = "font-family:Segoe UI,Malgun Gothic,sans-serif"
    mono = "font-family:Consolas,Menlo,monospace"
    cell = f"padding:7px 16px 7px 0;border-bottom:1px solid {MAIL_COLOR_LINE};vertical-align:top;{font}"
    dot = lambda c, s: (f'<span style="color:{c}">&#9679;</span>&nbsp;<span style="color:#111827">{esc(s)}</span>'
                        if s else "")
    for sc in sorted(first_hits):
        info = schedule.get(sc)
        det = detected.get(sc, today)
        verdict, color = schedule_verdict(info, det) if SCHEDULE_XLSX.strip() else ("", MAIL_COLOR_MUTED)
        for link in links_by_site[sc]:
            state, scolor, pname = live.get(link, ("", MAIL_COLOR_MUTED, ""))
            from_sched = not pname and bool((info or {}).get("names", {}).get(_url_key(link)))
            pname = pname or (info or {}).get("names", {}).get(_url_key(link), "")
            summary.append(
                f'<tr><td style="{cell};{mono};font-weight:600;color:#111827">{esc(sc)}</td>'
                f'<td style="{cell};{mono};color:#374151">{esc(link)}</td>'
                f'<td style="{cell};{mono};font-size:{MAIL_PAGENAME_FONT_SIZE};color:{MAIL_COLOR_MUTED}">'
                f'{esc(pname)}{" (일정)" if from_sched else ""}</td>'
                f'<td style="{cell};white-space:nowrap">{dot(scolor, state)}</td>'
                f'<td style="{cell}"><span style="color:{MAIL_COLOR_MUTED}">{esc(det[5:].replace("-", "/"))}</span>'
                f'&nbsp;&nbsp;<span style="color:{color}">{esc(verdict)}</span></td></tr>')
        found = {_url_key(u) for u in links_by_site[sc]}
        missing += [f"{esc(sc)} {esc(u)}" for u in (info or {}).get("urls", []) if _url_key(u) not in found]
    if summary:
        th = (f"padding:0 16px 6px 0;border-bottom:1px solid #d1d5db;text-align:left;font-weight:600;"
              f"font-size:8pt;color:{MAIL_COLOR_MUTED};letter-spacing:.04em;{font}")
        head = "".join(f'<th style="{th}">{h}</th>' for h in
                       ("SITECODE", "LANDING URL", "PAGE NAME", "LIVE", "감지일 / 일정 대비"))
        note = f'margin-top:6px;color:{MAIL_COLOR_MUTED};font-size:8pt;{font}'
        parts.append(
            f'<div style="margin:6px 0 22px;{font}">'
            f'<div style="font-size:11.5pt;font-weight:600;color:#111827">발견된 타겟 랜딩 URL</div>'
            f'<div style="font-size:8.5pt;color:{MAIL_COLOR_MUTED};margin:2px 0 10px">'
            + (f"일정 대비: {esc(schedule_source_label())}. " if schedule else "")
            + "SITECODE 부터 PAGE NAME 까지 드래그하면 같이 복사됩니다.</div>"
            + f'<table cellspacing="0" cellpadding="0" style="border-collapse:collapse;font-size:{MAIL_SUMMARY_FONT_SIZE}">'
            + f"<tr>{head}</tr>" + "".join(summary) + "</table>"
            + (f'<div style="{note}">일정 URL 중 이번에 링크로 못 찾음: ' + ", ".join(missing) + "</div>"
               if missing else "")
            + (f'<div style="{note}">감지일은 이 도구가 처음 찾은 날입니다. 검사는 예약 시각에만 돌아서, '
               "검사 사이에 열린 페이지는 다음 검사에서 잡힙니다 (실제 오픈과 최대 하루 차이). "
               "LIVE 는 메일을 보내기 직전에 랜딩 URL 을 직접 열어 본 HTTP 결과 (홈 이동 = 아직 안 열렸을 수 있음), PAGE NAME 은 그때 읽은 AA 페이지명입니다 ((일정) = 못 읽어서 일정 파일 값).</div>" if schedule or live else "")
            + "</div>")
    parts.append(_excluded_html(excluded or []))
    images: list[tuple[str, Path]] = []
    for sc in sorted(first_hits):
        parts.append(f'<h2 style="margin:18px 0 6px;border-bottom:2px solid #c00">{esc(sc)}</h2>')
        shots: list[str] = []
        for row in first_hits[sc]:
            url = row.get("final_url") or row.get("url") or ""
            parts.append(f'<p style="margin:8px 0 2px"><b>{esc(row.get("page", ""))}</b> — '
                         f'<a href="{esc(url, quote=True)}">{esc(url)}</a><br>'
                         f'키워드: {esc(row.get("keywords", ""))}</p>')
            lines = [ln for ln in (row.get("links") or "").split("\n") if ln.strip()]
            if lines:
                parts.append('<ul style="margin:2px 0 8px">')
                for ln in lines:
                    link, _, rest = ln.partition(" ")
                    if link.startswith("http"):
                        parts.append(f'<li><a href="{esc(link, quote=True)}">{esc(link)}</a> {esc(rest)}</li>')
                    else:
                        parts.append(f"<li>{esc(ln)}</li>")
                parts.append("</ul>")
            for ref in [row.get("capture", "")] + (row.get("more_captures") or "").split("\n"):
                if ref and ref not in shots:
                    shots.append(ref)
        for ref in shots[:MAIL_MAX_IMAGES_PER_SITE]:
            path = _capture_path(ref)
            if not path.is_file():
                parts.append(f'<p style="color:#888">캡처 파일 없음: {esc(_capture_label(path))}</p>')
                continue
            cid = f"plc{len(images)}"
            images.append((cid, path))
            parts.append(f'<p style="margin:10px 0 2px;color:#666">{esc(_capture_label(path))}</p>'
                         f'<p style="margin:0"><img src="cid:{cid}" width="{MAIL_INLINE_IMAGE_WIDTH}"></p>')
        if len(shots) > MAIL_MAX_IMAGES_PER_SITE:
            parts.append('<p style="color:#666">캡처 ' + str(len(shots) - MAIL_MAX_IMAGES_PER_SITE) + '장 더 있음:<br>'
                         + "<br>".join(esc(_capture_label(_capture_path(r))) for r in shots[MAIL_MAX_IMAGES_PER_SITE:]) + "</p>")
    parts.append(f'<p style="margin-top:18px;color:#888">캡처 폴더: {esc(_share_path(CAPTURE_DIR))}</p></div>')
    return "".join(parts), images


def _outlook_self_address(ns) -> str:
    """Outlook 기본 계정의 메일 주소 (Exchange 면 SMTP 주소)."""
    user = ns.CurrentUser
    try:
        ex = user.AddressEntry.GetExchangeUser()
        if ex is not None and ex.PrimarySmtpAddress:
            return ex.PrimarySmtpAddress
    except Exception:
        pass
    return user.Address


def send_first_hit_mail(first_hits: dict[str, list[dict]], subject_tag: str = "",
                        excluded: list[dict] | None = None, detected: dict[str, str] | None = None,
                        to_self: bool = False) -> bool:
    """처음 hit 된 sitecode 알림 메일을 보낸다. 실패하면 경고만 남기고 False.
    to_self = 본인에게만 (테스트용)."""
    try:
        import win32com.client
    except ImportError:
        logger.warning("⚠️ 메일 알림 생략 — pywin32 가 없습니다 (`pip install pywin32`).")
        return False
    try:
        # 랜딩 live 확인(브라우저)을 먼저 끝내고 Outlook 에 연결한다
        body, images = _first_hit_html(first_hits, excluded, detected)
        outlook = _outlook_app()
        ns = outlook.GetNamespace("MAPI")
        mail = outlook.CreateItem(_OL_MAIL_ITEM)
        mail.To = _outlook_self_address(ns) if to_self else (MAIL_TO.strip() or _outlook_self_address(ns))
        mail.Subject = (f"{MAIL_SUBJECT_PREFIX}{subject_tag} 첫 hit {len(first_hits)}개 site: "
                        f"{', '.join(sorted(first_hits))}")
        mail.HTMLBody = body
        for cid, path in images:
            # 같은 파일을 두 번 붙인다 — content-id 를 단 것은 본문 안에 그려지고, 안 단 것은 첨부 목록에 원본으로 남는다
            inline = mail.Attachments.Add(str(path))
            inline.PropertyAccessor.SetProperty(_MAPI_ATTACH_CONTENT_ID, cid)
            mail.Attachments.Add(str(path))
        mail.Send()
        logger.info("📧 첫 hit 메일 발송 — %s (이미지 %d장)", ", ".join(sorted(first_hits)), len(images))
        return True
    except Exception as e:
        logger.warning("⚠️ 첫 hit 메일 발송 실패 — %s", str(e).splitlines()[0][:200] if str(e) else type(e).__name__)
        return False


def move_alert_mails(wait_sec: int = 0) -> int:
    """받은편함에 있는 알림 메일(제목이 MAIL_SUBJECT_PREFIX 로 시작)을 MAIL_MOVE_TO_FOLDER 로 옮긴다. 옮긴 통수를 돌려준다.
    wait_sec > 0 이면 방금 보낸 메일이 도착할 때까지 그만큼 기다린다."""
    names = [n.strip() for n in MAIL_MOVE_TO_FOLDER.split("/") if n.strip()]
    if not names:
        return 0
    try:
        import win32com.client
    except ImportError:
        return 0
    try:
        ns = _outlook_app().GetNamespace("MAPI")
        inbox = ns.GetDefaultFolder(_OL_FOLDER_INBOX)
        target = inbox
        for name in names:
            try:
                target = target.Folders.Item(name)
            except Exception:
                target = target.Folders.Add(name)
        deadline = time.monotonic() + max(0, wait_sec)
        moved = 0
        while True:
            items = inbox.Items
            items.Sort("[ReceivedTime]", True)
            found = []
            item = items.GetFirst()
            for _ in range(_MAIL_MOVE_SCAN_LIMIT):
                if item is None:
                    break
                try:
                    if str(item.Subject or "").startswith(MAIL_SUBJECT_PREFIX):
                        found.append(item)
                except Exception:
                    pass
                item = items.GetNext()
            for item in found:          # 다 찾은 뒤에 옮긴다 (도는 중에 옮기면 순서가 틀어진다)
                item.Move(target)
                moved += 1
            if moved or time.monotonic() >= deadline:
                break
            time.sleep(_MAIL_MOVE_POLL_SEC)
        if moved:
            logger.info("📁 알림 메일 %d통을 '%s' 폴더로 옮김", moved, "/".join(names))
        return moved
    except Exception as e:
        logger.warning("⚠️ 알림 메일 폴더 이동 실패 — %s", str(e).splitlines()[0][:200] if str(e) else type(e).__name__)
        return 0


# ─── 결과 CSV (안전망) ──────────────────────────────────────────────

def _append_result_csv(path: Path, row: dict) -> None:
    new = not path.exists()
    with open(path, "a", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=RESULT_COLUMNS)
        if new:
            w.writeheader()
        w.writerow(row)


# ─── 일일 리포트 ───────────────────────────────────────────────────
# 일일 리포트 구조: 최신 날짜 블록이 항상 고정열 바로 오른쪽,
# 과거는 오른쪽으로 밀림 / 같은 날 재실행은 그 블록 재사용 / 대상 밖 행 보존 / 원자적 저장.

def write_daily_report(csv_path: Path, run_date: str, target_keys: list[tuple[str, str]]) -> Path | None:
    """target_keys = 이번 실행 대상 [(sitecode, page), ...] — 이 밖의 행은 손대지 않는다."""
    try:
        from openpyxl import Workbook, load_workbook
        from openpyxl.styles import Alignment, Font, PatternFill
        from openpyxl.utils import get_column_letter
    except Exception as e:
        logger.warning("⚠️ 일일 리포트 건너뜀(openpyxl 없음): %s", e)
        return None

    path = OUTPUT_DIR / DAILY_REPORT_NAME
    N = len(REPORT_DAY_HEADERS)
    first_day_col = REPORT_FIXED_COLS + 1

    try:
        with open(csv_path, encoding="utf-8-sig", newline="") as f:
            rows = list(csv.DictReader(f))
    except FileNotFoundError:
        logger.warning("⚠️ 일일 리포트 건너뜀(결과 CSV 없음): %s", csv_path)
        return None
    day_vals = {(r["sitecode"], r["page"]): r for r in rows if r.get("sitecode")}   # 뒤엣것이 최종
    targets = set(target_keys)

    if DAILY_REPORT_MIN_FREE_MB:
        try:
            free_mb = shutil.disk_usage(OUTPUT_DIR).free / (1024 * 1024)
            if free_mb < DAILY_REPORT_MIN_FREE_MB:
                logger.warning("⚠️ 일일 리포트 건너뜀(디스크 여유 %.0fMB) — 기존 파일 보존", free_mb)
                return None
        except OSError:
            pass

    if path.exists():
        try:
            wb = load_workbook(path)
        except Exception as e:
            broken = path.with_name(f"{path.name}.broken_{time.strftime('%y%m%d_%H%M')}")
            try:
                os.replace(path, broken)
                logger.warning("⚠️ 기존 리포트가 손상돼 치워두고 새로 만든다: %s (%s)", broken.name, e)
            except OSError as e2:
                logger.warning("⚠️ 일일 리포트 건너뜀(손상 파일 이동 실패): %s", e2)
                return None
            return write_daily_report(csv_path, run_date, target_keys)
        ws = wb.active
        # ⚠ openpyxl 의 insert_cols 는 병합 범위를 옮기지 않는다 → 헤더 병합을 풀고 끝에서 다시 건다.
        for rng in list(ws.merged_cells.ranges):
            ws.unmerge_cells(str(rng))
        existing = {ws.cell(row=1, column=c).value: c
                    for c in range(first_day_col, ws.max_column + 1, N)}
        if run_date in existing:
            base = existing[run_date]
        else:
            ws.insert_cols(first_day_col, N)
            base = first_day_col
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = "daily"
        base = first_day_col

    for c, name in enumerate(("sitecode", "page", "url"), start=1):
        ws.cell(row=1, column=c, value=name)
        ws.cell(row=2, column=c, value=name)
    ws.cell(row=1, column=base, value=run_date)
    for off, name in enumerate(REPORT_DAY_HEADERS):
        ws.cell(row=2, column=base + off, value=name)

    row_of = {}
    for r in range(3, ws.max_row + 1):
        sc, pg = ws.cell(row=r, column=1).value, ws.cell(row=r, column=2).value
        if sc:
            row_of[(str(sc), str(pg or ""))] = r
    next_row = max(ws.max_row + 1, 3)
    # 새 행은 실행 대상 순서(sitecode → page)대로 붙인다 — 병렬 완료 순서로 뒤섞이지 않게
    for key in list(target_keys) + [k for k in day_vals if k not in targets]:
        if key not in row_of:
            ws.cell(row=next_row, column=1, value=key[0])
            ws.cell(row=next_row, column=2, value=key[1])
            row_of[key] = next_row
            next_row += 1

    fill_hit = PatternFill("solid", fgColor="C6EFCE")
    fill_fail = PatternFill("solid", fgColor="FFC7CE")
    fill_none = PatternFill(fill_type=None)
    wrap = Alignment(wrap_text=True, vertical="top")
    top = Alignment(vertical="top")
    n_hit = n_fail = 0
    for key, r in row_of.items():
        if key in day_vals:
            v = day_vals[key]
            result, kw = v["result"], v["keywords"]
            links = [l for l in (v["links"] or "").split("\n") if l]
            if len(links) > MAX_LINKS_IN_REPORT:
                links = links[:MAX_LINKS_IN_REPORT] + [f"… 외 {len(links) - MAX_LINKS_IN_REPORT}건"]
            if v.get("capture"):
                links.append(f"📷 새 캡처: {v['capture']}")
                links += [f"📷 추가 캡처: {c}" for c in (v.get("more_captures") or "").split("\n") if c]
            elif v.get("prev_capture"):
                links.append(f"📷 기존 캡처: {v['prev_capture']}")
            if result.startswith(RESULT_FAIL_PREFIX) and v.get("detail"):
                links.append(v["detail"])
            link_text = "\n".join(links)[:32000]
            ws.cell(row=r, column=3, value=v["url"])
        elif key not in targets:
            continue                    # 이번 실행 대상이 아니다 — 기존 칸 보존
        else:
            result, kw, link_text = RESULT_NOT_RUN, "", ""
            v = {}

        c_res = ws.cell(row=r, column=base, value=result)
        c_kw = ws.cell(row=r, column=base + 1, value=kw)
        c_ln = ws.cell(row=r, column=base + 2, value=link_text)
        c_res.alignment, c_kw.alignment, c_ln.alignment = top, wrap, wrap
        c_res.hyperlink = None
        if result == RESULT_HIT:
            n_hit += 1
            for c in (c_res, c_kw):
                c.fill = fill_hit
            snap = v.get("capture") or v.get("prev_capture")
            if snap:
                c_res.hyperlink = _capture_link(snap)   # 클릭하면 캡처가 열린다 (리포트 기준 상대경로 또는 file:// URI)
                c_res.font = Font(bold=True, underline="single", color="006100")
            else:
                c_res.font = Font(bold=True, color="006100")
        elif result.startswith(RESULT_FAIL_PREFIX) or result == RESULT_NOT_RUN:
            n_fail += 1
            c_res.fill, c_res.font = fill_fail, Font()
            c_kw.fill = fill_none
        else:
            c_res.fill, c_kw.fill, c_res.font = fill_none, fill_none, Font()

    # 헤더 병합 복구 + 서식
    for c in range(first_day_col, ws.max_column + 1, N):
        if ws.cell(row=1, column=c).value:
            ws.merge_cells(start_row=1, start_column=c, end_row=1, end_column=c + N - 1)
            ws.cell(row=1, column=c).alignment = Alignment(horizontal="center")
            ws.cell(row=1, column=c).font = Font(bold=True)
            for off in range(N):
                ws.cell(row=2, column=c + off).font = Font(bold=True)
                ws.column_dimensions[get_column_letter(c + off)].width = (10, 22, 70)[off]
    for c in range(1, REPORT_FIXED_COLS + 1):
        ws.cell(row=1, column=c).font = Font(bold=True)
        ws.cell(row=2, column=c).font = Font(bold=True)
    ws.column_dimensions["A"].width = 12
    ws.column_dimensions["B"].width = 8
    ws.column_dimensions["C"].width = 44
    ws.freeze_panes = ws.cell(row=3, column=first_day_col)
    # ⚠ openpyxl 의 insert_cols 는 셀 값은 옮기지만 하이퍼링크의 ref(좌표)는 그대로 둔다.
    #   안 맞추면 과거 블록의 캡처 링크가 오늘 칸(D열)에 겹쳐 저장돼 엉뚱한 캡처가 열린다.
    for row_cells in ws.iter_rows(min_row=3):
        for cell in row_cells:
            if cell.hyperlink is not None:
                cell.hyperlink.ref = cell.coordinate

    # 저장: 임시파일 → 필수 파트 확인 → 원자적 교체 (저장 도중 실패해도 누적 이력이 안 날아가게)
    tmp = path.with_name(path.name + ".tmp")
    try:
        wb.save(tmp)
        with zipfile.ZipFile(tmp) as zf:
            missing = {"[Content_Types].xml", "_rels/.rels", "xl/workbook.xml",
                       "xl/styles.xml"} - set(zf.namelist())
        if missing:
            raise OSError(f"저장 결과에 필수 파트 누락: {sorted(missing)}")
        os.replace(tmp, path)
    except Exception as e:
        logger.warning("⚠️ 일일 리포트 저장 실패(기존 파일 보존): %s", e)
        try:
            os.remove(tmp)
        except OSError:
            pass
        return None

    logger.info("📊 일일 리포트 갱신: %s  (%s · hit %d · 실패/미실행 %d)", path, run_date, n_hit, n_fail)
    return path


# ─── 실행 ──────────────────────────────────────────────────────────

def record_capture(state: dict, row: dict, first: bool) -> None:
    """캡처와 발송 대기를 함께 저장한다. 원본 링크와 캡처 목록은 페이지당 한 번만 보관한다."""
    bucket = state.setdefault(_state_key(row["sitecode"], row["page"]), {})
    day = datetime.now().strftime("%Y-%m-%d")
    for index, el in enumerate(json.loads(row["new_elements"])):
        info = {"first_seen": day, "kind": el["kind"], "capture": el.get("capture") or row["capture"],
                "design": el["design"], "first_mail": "pending" if first else "off"}
        if first and index == 0:
            info["mail_row"] = {k: row.get(k, "") for k in
                                ("sitecode", "page", "url", "final_url", "keywords", "links", "capture", "more_captures")}
        bucket.setdefault(el["key"], {})[el["fp"]] = info
    save_capture_state(state)


def deliver_pending(state: dict, jobs: set[tuple[str, str]], excluded: list[dict]) -> bool:
    """이번 검사 범위의 미발송 건만 최초 감지일 기준으로 묶어 보낸다."""
    hits: dict[str, list[dict]] = {}
    detected: dict[str, str] = {}
    pending = []
    for key, bucket in state.items():
        sc, _, page = key.partition("|")
        if (sc, page) not in jobs:
            continue
        for versions in bucket.values():
            for info in versions.values():
                if info.get("first_mail") != "pending":
                    continue
                pending.append(info)
                if "mail_row" in info:
                    hits.setdefault(sc, []).append(info["mail_row"])
                    day = info["first_seen"]
                    detected[sc] = min(detected.get(sc, day), day)
    if not hits or not send_first_hit_mail(hits, excluded=excluded, detected=detected):
        return False
    for info in pending:
        info["first_mail"] = "sent"
        info.pop("mail_row", None)
    save_capture_state(state)
    return True


def run(sitecodes: list[str], pages: list[str], capture: bool, run_date: str, mail: bool = True) -> int:
    rules = parse_keyword_rules()
    if not rules:
        logger.error("❌ KEYWORDS 가 비어 있습니다 — 파일 상단에 한 줄 이상 적어 주세요.")
        return 2
    if not sitecodes or not pages:
        logger.error("❌ 대상 sitecode 또는 CHECK_PAGES 가 비어 있습니다.")
        return 2

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    csv_path = OUTPUT_DIR / RESULT_CSV_NAME
    try:
        csv_path.unlink()
    except FileNotFoundError:
        pass

    # 작업 단위 = (sitecode, page). sitecode 순서 안에서 CHECK_PAGES 순서.
    jobs = [(sc, pg) for sc in sitecodes for pg in pages]
    logger.info("🔑 키워드 규칙 %d개: %s", len(rules), " | ".join(describe_rule(r) for r in rules))
    logger.info("🌍 대상 %d개국 × 페이지 %s = %d건 · 캡처 %s · 리포트 날짜 %s",
                len(sitecodes), "/".join(pages), len(jobs), "ON" if capture else "OFF", run_date)

    # 캡처 기록 — 워커에는 읽기 전용 스냅샷을 주고, 갱신·저장은 메인 스레드에서만 한다.
    # (같은 (sitecode, page) 는 한 실행에서 한 번만 돌므로 스냅샷으로 충분하다)
    capture_state = load_capture_state()
    # 메일 알림용 — 캡처 기록이 하나라도 있는 sitecode. 여기에 없는 sitecode 가 이번 실행에서 hit 면 "첫 hit" 다.
    seen_sites = {key.split("|", 1)[0] for key, bucket in capture_state.items() if bucket}
    run_excluded: list[dict] = []               # 이번 실행에서 제외 키워드로 뺀 링크 (첫 hit 메일에 작게 적는다)
    # GNB/Footer 판정용 sitecode 단위 기록 — 워커가 자기 sitecode 것만 고친다 (앞 페이지에서 찍은 요소를 다음 페이지에 알림)
    site_known = {sc: _site_known(capture_state, sc) for sc in sitecodes}
    # 영역 이미지 해시 기록 — 캡처 기록과 같이 워커는 읽기만, 갱신·저장은 메인 스레드
    image_state = _load_json_state(IMAGE_HASH_STATE_NAME, "이미지 해시 기록") if IMAGE_HASH_MODE in ("log", "detect") else {}
    image_changed: list[str] = []
    completed = False
    hits = []
    new_captures = 0
    # ⚠ ThreadPoolExecutor 를 쓰지 않는다 — Playwright sync 객체는 **만든 스레드에서만** 닫을 수 있어
    #   메인 스레드에서 세션을 정리하면 greenlet.error 로 실패하고 Chrome 이 남는다(2026-09-29 확인).
    #   워커 스레드가 큐를 비운 뒤 자기 세션을 직접 닫고, 결과는 result 큐로 메인 스레드에 넘긴다.
    # 큐 단위는 sitecode — 한 sitecode 의 페이지들은 같은 워커가 CHECK_PAGES 순서대로 이어서 돈다.
    # (home·offer 를 다른 워커가 동시에 돌리면 같은 GNB 요소를 서로 모른 채 둘 다 찍는다)
    job_q: queue.Queue = queue.Queue()
    for sc in sitecodes:
        job_q.put(sc)
    result_q: queue.Queue = queue.Queue()

    def _worker() -> None:
        try:
            while True:
                try:
                    sc = job_q.get_nowait()
                except queue.Empty:
                    break
                known_site = site_known[sc]
                for pg in pages:
                    try:
                        row = check_site_with_retry(sc, pg, rules, capture, run_date,
                                                    capture_state.get(_state_key(sc, pg), {}), known_site,
                                                    image_state.get(_state_key(sc, pg), {}))
                    except Exception as e:          # 세션 기동 실패 등 — 결과는 반드시 한 줄 남긴다
                        row = _result(sc, pg, build_url(sc, pg), f"{RESULT_FAIL_PREFIX}(error)",
                                      detail=f"{type(e).__name__}: {str(e).splitlines()[0][:150]}")
                    if row["new_elements"]:
                        for el in json.loads(row["new_elements"]):
                            known_site.setdefault(el["key"], {})[el["fp"]] = {
                                "first_seen": datetime.now().strftime("%Y-%m-%d"),
                                "capture": el.get("capture") or row["capture"],
                            }
                    result_q.put(row)
        finally:
            _close_thread_session()

    workers = [threading.Thread(target=_worker, daemon=True) for _ in range(max(1, MAX_WORKERS))]
    try:
        for t in workers:
            t.start()
        for i in range(1, len(jobs) + 1):
            row = result_q.get()
            tag = f"{row['sitecode']}/{row['page']}"
            excluded = row.pop("excluded", "")
            _append_result_csv(csv_path, row)     # 메인 스레드에서만 쓴다
            if excluded:
                run_excluded.extend({"sitecode": row["sitecode"], **e} for e in json.loads(excluded))
                _append_csv_log(EXCLUDED_LINK_LOG_NAME, EXCLUDED_LINK_LOG_COLUMNS,
                                [{"checked_at": row["checked_at"], "sitecode": row["sitecode"], "page": row["page"], **e}
                                 for e in json.loads(excluded)], "제외 링크 기록")
            if row.get("image_hashes"):
                img_bucket = image_state.setdefault(_state_key(row["sitecode"], row["page"]), {})
                log_rows = []
                for h in json.loads(row["image_hashes"]):
                    over = h["dist"] is not None and h["dist"] > IMAGE_HASH_THRESHOLD
                    log_rows.append({"checked_at": row["checked_at"], "sitecode": row["sitecode"], "page": row["page"],
                                     "n": h["n"], "element": h["key"], "link": h["link"], "dom_kind": h["kind"],
                                     "hash": h["hash"], "prev_hash": h["prev"],
                                     "distance": "" if h["dist"] is None else h["dist"],
                                     "over_threshold": "Y" if over else ""})
                    if over:
                        image_changed.append(f"{tag} #{h['n']}({h['dist']})")
                    img_bucket[h["key"]] = {"hash": h["hash"], "updated": row["checked_at"]}
                _append_image_hash_log(log_rows)
                _save_json_state(IMAGE_HASH_STATE_NAME, image_state, "이미지 해시 기록")
            if row["new_elements"]:
                first = row["sitecode"] not in seen_sites and mail and MAIL_ON_FIRST_HIT
                record_capture(capture_state, row, first)
                new_captures += 1
            if row["result"] == RESULT_HIT:
                hits.append(tag)
                snap = "📷 새로 캡처" if row["capture"] else "기존 캡처 있음 → 캡처 생략"
                logger.info("🎯 [%d/%d] %s: HIT — %s (%s)", i, len(jobs), tag, row["keywords"], snap)
            elif row["result"] == RESULT_MISS:
                logger.info("➖ [%d/%d] %s: 없음", i, len(jobs), tag)
            else:
                logger.info("❌ [%d/%d] %s: %s %s", i, len(jobs), tag, row["result"], row["detail"])
        completed = True
    finally:
        for t in workers:
            t.join(timeout=60)
        # 중간에 죽어도 그때까지의 결과는 리포트에 남긴다
        if csv_path.exists():
            write_daily_report(csv_path, run_date, jobs)
        if completed and not KEEP_RESULT_CSV:
            try:
                csv_path.unlink()
            except OSError:
                pass

    if mail and MAIL_ON_FIRST_HIT:
        sent = capture and deliver_pending(capture_state, set(jobs), run_excluded)
        # 보낸 직후에는 도착을 기다려 옮기고, 보낸 게 없어도 지난 실행에서 못 옮긴 메일이 있으면 옮긴다
        move_alert_mails(MAIL_MOVE_WAIT_SEC if sent else 0)

    if image_changed:
        logger.info("🖼 영역 이미지 거리 > %d (%s): %s", IMAGE_HASH_THRESHOLD,
                    "판정 반영" if IMAGE_HASH_MODE == "detect" else "로그만", ", ".join(image_changed))
    logger.info("✅ 완료 — HIT %d건 · 새 캡처 %d건%s", len(hits), new_captures,
                f": {', '.join(sorted(hits))}" if hits else "")
    return 0


class OperatorFormatter(logging.Formatter):
    def format(self, record: logging.LogRecord) -> str:
        return "" if record.getMessage() == "" else super().format(record)


def _setup_logging(debug: bool) -> None:
    handlers: list[logging.Handler] = []
    fmt = OperatorFormatter("[%(asctime)s] %(message)s", datefmt="%H:%M:%S")
    if sys.stderr is not None:              # pythonw 는 stderr 가 None
        try:
            sys.stderr.reconfigure(encoding="utf-8", errors="replace")   # cp949 콘솔에서 한글·이모지 깨짐 방지
        except Exception:
            pass
        h = logging.StreamHandler()
        h.setFormatter(fmt)
        handlers.append(h)
    if LOG_TO_FILE:
        OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
        fh = logging.FileHandler(OUTPUT_DIR / RUN_LOG_NAME, mode="w", encoding="utf-8")
        fh.setFormatter(OperatorFormatter("[%(asctime)s] %(message)s", datefmt="%Y-%m-%d %H:%M:%S"))
        handlers.append(fh)
    logging.basicConfig(level=logging.INFO, handlers=handlers)
    # root 를 DEBUG 로 내리면 playwright 로그가 섞인다 — 이 스크립트 logger 만 내린다.
    if debug:
        logger.setLevel(logging.DEBUG)


def first_hits_from_state(sitecodes: list[str]) -> tuple[dict[str, list[dict]], dict[str, str]]:
    """테스트용 — 캡처 기록에서 그 sitecode 의 hit 행과 첫 감지일을 다시 만든다 (페이지 재검사 없음)."""
    state = load_capture_state()
    rules = parse_keyword_rules()
    hits: dict[str, list[dict]] = {}
    detected: dict[str, str] = {}
    for key, bucket in state.items():
        sc, _, page_key = key.partition("|")
        if sc not in sitecodes or not bucket:
            continue
        links, shots, kws, days = [], [], [], []
        for ekey, fps in bucket.items():
            link = ekey if ekey.startswith("http") else "https://" + ekey
            infos = list(fps.values())
            text = next((i["design"].get("text") for i in infos if (i.get("design") or {}).get("text")), "")
            links.append(f"{link}  ({text[:50]})" if text else link)
            for i in infos:
                days.append(i.get("first_seen", ""))
                if i.get("capture") and i["capture"] not in shots:
                    shots.append(i["capture"])
            for k in match_rules(link, rules_for_site(rules, sc)):
                if k not in kws:
                    kws.append(k)
        hits.setdefault(sc, []).append({"sitecode": sc, "page": page_key, "url": build_url(sc, page_key),
                                        "final_url": "", "keywords": ", ".join(kws), "links": "\n".join(links),
                                        "capture": shots[0] if shots else "", "more_captures": "\n".join(shots[1:])})
        d = min(x for x in days if x) if any(days) else ""
        if d and (sc not in detected or d < detected[sc]):
            detected[sc] = d
    return hits, detected


def main() -> None:
    parser = argparse.ArgumentParser(description="홈·프로모션(offer) 페이지에 타겟 캠페인 링크가 있는지 매일 확인합니다.")
    parser.add_argument("--sitecodes", default=None, help="쉼표 구분 sitecode (예: ae,hq). 미지정 시 SITECODES 전체")
    parser.add_argument("--pages", default=None, help="쉼표 구분 페이지 (예: home). 미지정 시 CHECK_PAGES")
    parser.add_argument("--no-capture", action="store_true", help="hit 여도 캡처하지 않음")
    parser.add_argument("--no-mail", action="store_true", help="처음 hit 된 sitecode 가 있어도 메일을 보내지 않음")
    parser.add_argument("--debug", action="store_true", help="진단 로그")
    parser.add_argument("--run-date", default=None, help=argparse.SUPPRESS)   # 리포트 날짜 블록 테스트용 (MMDD)
    parser.add_argument("--test-first-hit-mail", default=None, metavar="SITES",
                        help="쉼표 구분 sitecode 의 첫 hit 메일을 캡처 기록으로 다시 만들어 본인에게만 [TEST] 로 보냄 (검사 안 함)")
    args = parser.parse_args()

    _setup_logging(args.debug)
    if args.test_first_hit_mail:
        sites = [s.strip().lower() for s in args.test_first_hit_mail.split(",") if s.strip()]
        hits, detected = first_hits_from_state(sites)
        missing = [s for s in sites if s not in hits]
        if missing:
            logger.info("ℹ️ 캡처 기록이 없어 뺀 sitecode: %s", ", ".join(missing))
        if not hits:
            raise SystemExit(1)
        ok = send_first_hit_mail(hits, subject_tag="[TEST]", detected=detected, to_self=True)
        raise SystemExit(0 if ok else 1)
    all_sitecodes = parse_sitecodes()
    if args.sitecodes:
        requested = [s.strip().lower() for s in args.sitecodes.split(",") if s.strip()]
        unknown = [s for s in requested if s not in all_sitecodes]
        if unknown:
            logger.info("ℹ️ SITECODES 목록에 없는 코드도 그대로 실행합니다: %s", ", ".join(unknown))
        sitecodes = list(dict.fromkeys(requested))
    else:
        sitecodes = all_sitecodes

    started = time.monotonic()
    logger.info("🚀 promo_link_checker 시작")
    pages = parse_pages(args.pages.replace(",", "\n")) if args.pages else parse_pages()
    code = run(sitecodes, pages, CAPTURE_ON_HIT and not args.no_capture,
               args.run_date or datetime.now().strftime("%m%d"), mail=not args.no_mail)
    logger.info("⏱️ 총 소요 %d초", round(time.monotonic() - started))
    raise SystemExit(code)


if __name__ == "__main__":
    main()
