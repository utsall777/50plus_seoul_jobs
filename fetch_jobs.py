#!/usr/bin/env python3
"""서울시 채용공고 일일 수집기 (2곳 통합)

수집처
  1) 서울특별시 채용시험 게시판  https://www.seoul.go.kr/news/news_employ.do
     - 일반 HTML 표라서 requests 로 읽습니다.
  2) 서울시 일자리포털 지역별 채용공고  https://job.seoul.go.kr/hmpg/rmim/rsmg/rsmgListPage.do
     - 목록을 자바스크립트로 그리는 페이지라서 Playwright(브라우저)로 화면을 열어 읽습니다.

'오늘 지원 가능한'(마감 전) 공고만 골라 직종별·구별로 정리해
docs/index.html, docs/jobs.json 으로 저장하고, SMTP 설정이 있으면 이메일도 보냅니다.

사용법
    python fetch_jobs.py                      # 실제 사이트 2곳에서 수집
    python fetch_jobs.py --skip-portal        # 서울시 게시판만
    python fetch_jobs.py --html-file tests/sample_board.html \
        --portal-html-file tests/sample_portal.html --today 2026-12-18   # 테스트
"""
import argparse
import json
import os
import re
import smtplib
import sys
import time
from datetime import date, datetime, timedelta, timezone
from email.mime.text import MIMEText
from html import escape
from pathlib import Path
from urllib.parse import urljoin

import requests
from bs4 import BeautifulSoup

# ───────────────────────── 설정 (필요하면 여기만 고치세요) ─────────────────────────
BOARD_URL = "https://www.seoul.go.kr/news/news_employ.do"
BOARD_LIST = BOARD_URL + "?bbsNo=166&curPage={page}"
PORTAL_URL = "https://job.seoul.go.kr/hmpg/rmim/rsmg/rsmgListPage.do"
SRC_BOARD = "서울시 게시판"
SRC_PORTAL = "일자리포털"
KST = timezone(timedelta(hours=9))

LOOKBACK_DAYS = 45          # 등록일 기준 최근 며칠치까지 훑을지 (서울시 게시판)
BOARD_MAX_PAGES = 15        # 서울시 게시판에서 최대 몇 페이지까지 읽을지
PORTAL_MAX_PAGES = 10       # 일자리포털에서 최대 몇 페이지까지 넘겨 볼지
WATCH_DISTRICTS = ["은평구", "서대문구"]   # 맨 위에 따로 모아 보여줄 구 (비우면 생략)

# 신규 모집이 아닌 공고(합격자 발표·면접 안내 등)는 제목에 아래 단어가 있으면 제외
EXCLUDE_WORDS = [
    "합격자", "합격 발표", "최종합격", "면접시험 시행", "면접시험 안내",
    "면접 안내", "면접전형 안내", "임용후보자", "시험 결과", "채용 결과",
]

# 직종 분류: 위에서부터 먼저 맞는 것으로 분류됩니다.
CATEGORIES = [
    ("임원·센터장", ["임원", "이사", "감사 모집", "센터장", "관장", "시설장", "대표이사"]),
    ("의료·보건", ["간호", "의사", "보건", "병원", "약사", "방사선", "임상", "치과"]),
    ("돌봄·보육·복지", ["키움센터", "돌봄", "어린이집", "보육", "사회복지", "복지관", "요양", "청소년", "키즈카페", "여성"]),
    ("교육·강사·코치", ["강사", "교사", "교원", "교직원", "코치", "지도자", "교육", "체육"]),
    ("시설·청소·현장", ["미화", "청소", "시설관리", "안전관리", "경비", "조리", "급식", "소독", "환경", "제어실", "식물"]),
    ("전산·기술·연구", ["전산", "정보시스템", "연구", "기술", "전기", "설계", "토목", "건축", "디자인", "큐레이터", "학예"]),
    ("사무·행정", ["사무", "행정", "인사", "총무", "회계", "기록물", "기간제근로자"]),
    ("공무원·공무직", ["공무원", "임기제", "공무직", "임용시험"]),
]
OTHER = "기타"

DISTRICTS = [
    "강남구", "강동구", "강북구", "강서구", "관악구", "광진구", "구로구", "금천구", "노원구",
    "도봉구", "동대문구", "동작구", "마포구", "서대문구", "서초구", "성동구", "성북구",
    "송파구", "양천구", "영등포구", "용산구", "은평구", "종로구", "중구", "중랑구",
]
# ─────────────────────────────────────────────────────────────────────────────────

DATE_RE = re.compile(r"(\d{4})\s*[-./]\s*(\d{1,2})\s*[-./]\s*(\d{1,2})")
HEADERS = {"User-Agent": "Mozilla/5.0 (compatible; seoul-jobs-bot/1.0)"}
STATUS_WORDS = {"접수중", "접수 중", "마감", "접수마감", "접수 마감", "접수 전", "접수전"}


def norm_dates(text: str):
    """문자열 안의 날짜를 YYYY-MM-DD 로 바꿔 순서대로 돌려준다."""
    out = []
    for y, m, d in DATE_RE.findall(text):
        try:
            out.append(date(int(y), int(m), int(d)).isoformat())
        except ValueError:
            pass
    return out


def parse_rows(html: str, base_url: str, source: str):
    """표(tr/td) 형태의 목록에서 공고를 뽑는다. 두 사이트 공용."""
    soup = BeautifulSoup(html, "html.parser")
    rows = []
    for tr in soup.select("tr"):
        tds = tr.find_all("td")
        if len(tds) < 3:
            continue
        texts = [td.get_text(" ", strip=True) for td in tds]
        row_text = " ".join(texts)

        anchors = [a for a in tr.find_all("a") if a.get_text(strip=True)]
        a = max(anchors, key=lambda x: len(x.get_text(strip=True))) if anchors else None
        title = a.get_text(" ", strip=True) if a else max(texts, key=len)
        title = re.sub(r"\s*파일있음\s*$", "", title).strip()
        if not title:
            continue

        # 제목 안에 들어 있는 날짜(예: '2026. 12. 1. 시행')를 등록일/마감일로 착각하지 않도록 제목 칸은 뺀다
        date_text = " ".join(t for t in texts if title not in t)
        dates = norm_dates(date_text)
        if not dates:
            continue
        due = dates[-1]
        reg = dates[-2] if len(dates) >= 2 else ""

        link = base_url
        if a is not None:
            href = a.get("href") or ""
            m = re.search(r"nttNo=(\d+)", str(a))
            if m:
                link = f"{BOARD_URL}?nttNo={m.group(1)}"
            elif href and not href.startswith(("#", "javascript")):
                link = urljoin(base_url, href)

        rest = [
            t for t in texts
            if t and not t.isdigit() and not DATE_RE.search(t) and t not in STATUS_WORDS and title not in t
        ]
        dept = rest[0] if rest else ""
        rows.append({
            "title": title, "dept": dept, "reg": reg, "due": due,
            "link": link, "source": source, "_text": row_text,
        })
    return rows


# ───────────────────────── 1) 서울시 채용시험 게시판 ─────────────────────────
def fetch_board_page(page: int) -> str:
    last_err = None
    for attempt in range(3):
        try:
            r = requests.get(BOARD_LIST.format(page=page), headers=HEADERS, timeout=20)
            r.raise_for_status()
            return r.text
        except requests.RequestException as e:
            last_err = e
            time.sleep(2 * (attempt + 1))
    raise RuntimeError(f"{page}페이지를 가져오지 못했습니다: {last_err}")


def collect_board(today: date, html_file):
    cutoff = today - timedelta(days=LOOKBACK_DAYS)
    seen, items = set(), []
    pages = [None] if html_file else range(1, BOARD_MAX_PAGES + 1)
    for p in pages:
        html = Path(html_file).read_text(encoding="utf-8") if html_file else fetch_board_page(p)
        rows = parse_rows(html, BOARD_URL, SRC_BOARD)
        if not rows:
            if p in (None, 1):
                raise RuntimeError("서울시 게시판 목록을 읽지 못했습니다. 사이트 구조가 바뀌었을 수 있습니다.")
            break
        for r in rows:
            key = (r["title"], r["reg"])
            if key in seen:
                continue
            seen.add(key)
            items.append(r)
        if not html_file:
            if all(r["reg"] and datetime.strptime(r["reg"], "%Y-%m-%d").date() < cutoff for r in rows):
                break
            time.sleep(0.7)
    return items


# ───────────────────────── 2) 서울시 일자리포털 (브라우저로 읽기) ─────────────────────────
def _go_page(page, n: int) -> bool:
    """페이지 번호 n 으로 이동. 성공하면 True (화면이 실제로 바뀐 경우만)."""
    try:
        before = page.content()
        clicked = False
        for sel in (f"a:text-is('{n}')", f"button:text-is('{n}')"):
            loc = page.locator(sel)
            if loc.count():
                loc.first.click(timeout=5000)
                clicked = True
                break
        if not clicked:  # 10페이지 단위로 넘어가는 '다음' 버튼
            nxt = page.locator("a:has-text('다음'), button:has-text('다음')")
            if not nxt.count():
                return False
            nxt.first.click(timeout=5000)
            page.wait_for_load_state("networkidle", timeout=20000)
            loc = page.locator(f"a:text-is('{n}'), button:text-is('{n}')")
            if loc.count():
                loc.first.click(timeout=5000)
        page.wait_for_load_state("networkidle", timeout=20000)
        page.wait_for_timeout(500)
        return page.content() != before
    except Exception:
        return False


def fetch_portal_pages(debug_dir: Path):
    from playwright.sync_api import sync_playwright  # 포털을 쓰지 않을 때는 설치 안 해도 되도록 여기서 불러온다

    htmls = []
    with sync_playwright() as p:
        browser = p.chromium.launch()
        try:
            page = browser.new_page(user_agent=HEADERS["User-Agent"], locale="ko-KR")
            page.goto(PORTAL_URL, wait_until="networkidle", timeout=60000)
            page.wait_for_timeout(1500)
            html = page.content()

            # 처음 열었을 때 결과가 비어 있으면 '검색' 버튼을 눌러 목록을 불러온다
            if not parse_rows(html, PORTAL_URL, SRC_PORTAL):
                try:
                    page.locator("button:has-text('검색'), a:has-text('검색'), input[value='검색']").first.click(timeout=5000)
                    page.wait_for_load_state("networkidle", timeout=30000)
                    page.wait_for_timeout(1000)
                    html = page.content()
                except Exception as e:
                    print("검색 버튼을 누르지 못했습니다:", e, file=sys.stderr)

            debug_dir.mkdir(parents=True, exist_ok=True)
            (debug_dir / "portal_page1.html").write_text(html, encoding="utf-8")  # 문제가 생기면 이 파일로 원인 확인
            htmls.append(html)

            for n in range(2, PORTAL_MAX_PAGES + 1):
                if not _go_page(page, n):
                    break
                htmls.append(page.content())
        finally:
            browser.close()
    return htmls


def collect_portal(html_file, debug_dir: Path):
    htmls = [Path(html_file).read_text(encoding="utf-8")] if html_file else fetch_portal_pages(debug_dir)
    seen, items = set(), []
    for html in htmls:
        for r in parse_rows(html, PORTAL_URL, SRC_PORTAL):
            key = (r["title"], r["reg"], r["due"])
            if key in seen:
                continue
            seen.add(key)
            items.append(r)
    if not items:
        raise RuntimeError(
            "일자리포털 목록을 읽지 못했습니다. 사이트 구조가 바뀌었거나 목록이 늦게 뜬 것일 수 있습니다. "
            "Actions 실행 결과의 'debug' 파일(portal_page1.html)을 확인해 주세요."
        )
    return items


# ───────────────────────── 분류·필터 ─────────────────────────
def classify(title: str) -> str:
    for name, words in CATEGORIES:
        if any(w in title for w in words):
            return name
    return OTHER


def find_district(*texts: str) -> str:
    joined = " ".join(texts)
    for d in DISTRICTS:
        if d in joined:
            return d
    return ""


def dedupe(items):
    seen, out = set(), []
    for r in items:  # 서울시 게시판 공고가 먼저 들어 있어서 중복이면 게시판 쪽을 남긴다
        key = (re.sub(r"\s+", "", r["title"]), r["due"])
        if key in seen:
            continue
        seen.add(key)
        out.append(r)
    return out


def select_open(items, today: date):
    out = []
    for r in dedupe(items):
        due = datetime.strptime(r["due"], "%Y-%m-%d").date()
        if due < today:
            continue
        if any(w in r["title"] for w in EXCLUDE_WORDS):
            continue
        reg = datetime.strptime(r["reg"], "%Y-%m-%d").date() if r["reg"] else None
        out.append({
            "title": r["title"], "dept": r["dept"], "reg": r["reg"], "due": r["due"],
            "link": r["link"], "source": r["source"],
            "category": classify(r["title"]),
            "district": find_district(r["title"], r["dept"], r.get("_text", "")),
            "dday": (due - today).days,
            "is_new": bool(reg and (today - reg).days <= 1),
        })
    out.sort(key=lambda x: (x["due"], x["title"]))
    return out


# ───────────────────────────── 출력 ─────────────────────────────
CSS = """
body{font-family:-apple-system,'Malgun Gothic',sans-serif;max-width:1000px;margin:24px auto;padding:0 16px;color:#222}
h1{font-size:22px}h2{font-size:17px;margin-top:28px;border-bottom:2px solid #1f4e79;padding-bottom:4px}
table{width:100%;border-collapse:collapse;font-size:14px}th,td{padding:7px 8px;border-bottom:1px solid #e3e3e3;text-align:left;vertical-align:top}
th{background:#f4f6f9}.d{white-space:nowrap}.hot{color:#c0392b;font-weight:700}.new{background:#fff3cd;border-radius:4px;padding:0 4px;font-size:12px}
.muted{color:#777;font-size:13px}a{color:#1f4e79}.warn{background:#fdecea;border:1px solid #e57373;border-radius:6px;padding:8px 12px;margin:12px 0;font-size:14px}
"""


def dday_label(n: int) -> str:
    return "오늘 마감" if n == 0 else f"D-{n}"


def table_html(rows) -> str:
    head = "<tr><th>마감</th><th>공고</th><th>기관/부서</th><th>구</th><th>등록일</th><th>출처</th></tr>"
    body = []
    for r in rows:
        hot = ' class="d hot"' if r["dday"] <= 3 else ' class="d"'
        new = ' <span class="new">신규</span>' if r["is_new"] else ""
        body.append(
            f"<tr><td{hot}>{escape(r['due'][5:])} ({dday_label(r['dday'])})</td>"
            f"<td><a href=\"{escape(r['link'])}\">{escape(r['title'])}</a>{new}</td>"
            f"<td>{escape(r['dept'])}</td><td>{escape(r['district'] or '-')}</td>"
            f"<td class=\"d\">{escape(r['reg'][5:] if r['reg'] else '-')}</td>"
            f"<td class=\"d\">{escape(r['source'])}</td></tr>"
        )
    return f"<table>{head}{''.join(body)}</table>"


def render_html(rows, today: date, warnings) -> str:
    n_board = sum(1 for r in rows if r["source"] == SRC_BOARD)
    n_portal = sum(1 for r in rows if r["source"] == SRC_PORTAL)
    parts = [f"<h1>서울시 지원 가능 채용공고 — {today:%Y-%m-%d}</h1>"]
    for w in warnings:
        parts.append(f"<div class=\"warn\">⚠ {escape(w)}</div>")
    parts.append(
        f"<p class=\"muted\">총 {len(rows)}건 (서울시 게시판 {n_board}건 · 일자리포털 {n_portal}건) · "
        "마감이 지난 공고와 합격자 발표·면접 안내는 제외 · 출처: "
        f"<a href=\"{BOARD_URL}\">서울특별시 채용시험 게시판</a>, "
        f"<a href=\"{PORTAL_URL}\">서울시 일자리포털</a><br>"
        "마감 시각·응시 자격은 공고문마다 다르니 반드시 원문을 확인하세요.</p>"
    )
    for d in WATCH_DISTRICTS:
        sel = [r for r in rows if r["district"] == d]
        parts.append(f"<h2>★ {escape(d)} ({len(sel)}건)</h2>")
        parts.append(table_html(sel) if sel else "<p class=\"muted\">제목·부서·지역에 구 이름이 표기된 접수 중 공고가 없습니다.</p>")
    urgent = [r for r in rows if r["dday"] <= 3]
    parts.append(f"<h2>마감 임박 (3일 이내, {len(urgent)}건)</h2>")
    parts.append(table_html(urgent) if urgent else "<p class=\"muted\">없음</p>")

    order = [c for c, _ in CATEGORIES] + [OTHER]
    for cat in order:
        sel = [r for r in rows if r["category"] == cat]
        if sel:
            parts.append(f"<h2>{escape(cat)} ({len(sel)}건)</h2>")
            parts.append(table_html(sel))
    return (
        "<!doctype html><html lang=\"ko\"><head><meta charset=\"utf-8\">"
        "<meta name=\"viewport\" content=\"width=device-width,initial-scale=1\">"
        f"<title>서울시 채용공고 {today:%Y-%m-%d}</title><style>{CSS}</style></head><body>"
        + "".join(parts)
        + "</body></html>"
    )


def send_email(subject: str, html: str):
    host = os.environ.get("SMTP_HOST")
    user = os.environ.get("SMTP_USER")
    pw = os.environ.get("SMTP_PASSWORD")
    to = os.environ.get("MAIL_TO")
    if not (host and user and pw and to):
        print("SMTP 설정이 없어 이메일은 보내지 않습니다.")
        return
    msg = MIMEText(html, "html", "utf-8")
    msg["Subject"] = subject
    msg["From"] = user
    msg["To"] = to
    port = int(os.environ.get("SMTP_PORT") or "465")
    with smtplib.SMTP_SSL(host, port, timeout=30) as s:
        s.login(user, pw)
        s.sendmail(user, [x.strip() for x in to.split(",")], msg.as_string())
    print("이메일 발송 완료:", to)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--html-file", help="테스트용: 서울시 게시판 목록 HTML 파일")
    ap.add_argument("--portal-html-file", help="테스트용: 일자리포털 목록 HTML 파일")
    ap.add_argument("--skip-portal", action="store_true", help="일자리포털 수집 생략")
    ap.add_argument("--skip-board", action="store_true", help="서울시 게시판 수집 생략")
    ap.add_argument("--today", help="테스트용 기준일 YYYY-MM-DD")
    ap.add_argument("--out", default="docs")
    ap.add_argument("--debug-dir", default="debug")
    args = ap.parse_args()

    today = datetime.strptime(args.today, "%Y-%m-%d").date() if args.today else datetime.now(KST).date()
    items, warnings, ok = [], [], 0

    if not args.skip_board:
        try:
            got = collect_board(today, args.html_file)
            items += got
            ok += 1
            print(f"[{SRC_BOARD}] {len(got)}건 읽음")
        except Exception as e:
            warnings.append(f"{SRC_BOARD} 수집 실패: {e}")
    if not args.skip_portal:
        try:
            got = collect_portal(args.portal_html_file, Path(args.debug_dir))
            items += got
            ok += 1
            print(f"[{SRC_PORTAL}] {len(got)}건 읽음")
        except Exception as e:
            warnings.append(f"{SRC_PORTAL} 수집 실패: {e}")

    for w in warnings:
        print("경고:", w, file=sys.stderr)
    if ok == 0:
        sys.exit(1)  # 전부 실패하면 실패로 끝내서 GitHub가 알림 메일을 보내게 한다

    rows = select_open(items, today)
    out = Path(args.out)
    out.mkdir(parents=True, exist_ok=True)
    html = render_html(rows, today, warnings)
    (out / "index.html").write_text(html, encoding="utf-8")
    (out / "jobs.json").write_text(
        json.dumps({"date": str(today), "count": len(rows), "warnings": warnings, "jobs": rows},
                   ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    print(f"{today} 지원 가능 공고 {len(rows)}건 → {out}/index.html")
    suffix = " (일부 수집 실패)" if warnings else ""
    send_email(f"[서울시 채용공고] {today:%m/%d} 지원 가능 {len(rows)}건{suffix}", html)


if __name__ == "__main__":
    main()
