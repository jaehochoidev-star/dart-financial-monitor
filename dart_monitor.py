"""
DART 재무제표 모니터링 스크립트
- 전날 공시된 사업/반기/분기 보고서 기업만 대상
- 전년도 동일 분기 대비 매출액·영업이익·당기순이익 모두 증가한 기업 필터링
- 연결재무제표(CFS) 우선, 없을 때만 별도재무제표(OFS) 사용
- 결과를 엑셀로 저장 후 텔레그램 전송

[비교 기준]
- 사업보고서  : thstrm_amount      vs frmtrm_amount      (당기 연간 vs 전년도 연간)
- 분기/반기   : thstrm_add_amount  vs frmtrm_add_amount  (당기 누적 vs 전년 동기 누적)
  * 단일 분기 비교가 필요하면 thstrm_amount vs frmtrm_q_amount 로 변경 가능
- 연결재무제표(CFS) 우선 → 없으면 별도재무제표(OFS)
"""

import os, sys, time, logging, smtplib, requests
import ssl
import argparse
import json
import re
from pathlib import Path
from html import escape
from report_archive import KST, archive_report, plain_message
from datetime import datetime, timedelta
from email.message import EmailMessage
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ── 로깅 ───────────────────────────────────────────────────────────────────────
logging.basicConfig(level=logging.INFO,
                    format="%(asctime)s [%(levelname)s] %(message)s",
                    handlers=[logging.StreamHandler(sys.stdout)])
log = logging.getLogger(__name__)

# ── 환경변수 ───────────────────────────────────────────────────────────────────
DART_API_KEY     = os.environ["DART_API_KEY"]
TELEGRAM_TOKEN   = os.getenv("TELEGRAM_BOT_TOKEN", "")
TELEGRAM_CHAT_ID = os.getenv("TELEGRAM_CHAT_ID", "")
SMTP_HOST        = os.getenv("SMTP_HOST") or "smtp.gmail.com"
SMTP_PORT        = int(os.getenv("SMTP_PORT") or "587")
SMTP_USER        = os.getenv("SMTP_USER", "")
SMTP_PASSWORD    = os.getenv("SMTP_PASSWORD", "")
EMAIL_FROM       = os.getenv("EMAIL_FROM") or SMTP_USER
EMAIL_TO         = os.getenv("EMAIL_TO", "")


class PrivateLogFormatter(logging.Formatter):
    """Redact configured credentials and addresses, including exception URLs."""

    def format(self, record):
        rendered = super().format(record)
        private_values = [DART_API_KEY, TELEGRAM_TOKEN, TELEGRAM_CHAT_ID,
                          SMTP_USER, SMTP_PASSWORD, EMAIL_FROM]
        private_values.extend(address.strip() for address in EMAIL_TO.split(","))
        for value in sorted(set(private_values), key=len, reverse=True):
            if value:
                rendered = rendered.replace(value, "[REDACTED]")
        return rendered


for handler in logging.getLogger().handlers:
    handler.setFormatter(PrivateLogFormatter("%(asctime)s [%(levelname)s] %(message)s"))


BASE_URL = "https://opendart.fss.or.kr/api"

# 공시 목록의 A003은 1분기와 3분기 모두 포함한다. A004는 구법 결산서류.
TARGET_REPORT_CODES = {
    "A001": ("11011",),
    "A002": ("11012",),
    "A003": ("11013", "11014"),
}
REPORT_NAMES = {
    "11011": "사업보고서",
    "11012": "반기보고서",
    "11013": "분기보고서(1분기)",
    "11014": "분기보고서(3분기)",
}

# 손익계산서(IS) 또는 포괄손익계산서(CIS) 계정 ID
ACCOUNT_MAP = {
    "매출액":     ["ifrs-full_Revenue",
                   "ifrs-full_GrossProfit",       # 일부 기업 대체 표기
                   "dart_Revenues"],
    "영업이익":   ["dart_OperatingIncomeLoss",
                   "ifrs-full_ProfitLossFromOperatingActivities"],
    "당기순이익": ["ifrs-full_ProfitLoss",
                   "ifrs-full_ProfitLossAttributableToOwnersOfParent"],
}

# 손익 관련 재무제표 구분만 사용 (재무상태표 BS 제외)
INCOME_SJ_DIV = {"IS", "CIS"}


# ── DART API ───────────────────────────────────────────────────────────────────

def dart_get(endpoint: str, params: dict, retries: int = 3) -> dict | None:
    params = {**params, "crtfc_key": DART_API_KEY}
    url = f"{BASE_URL}/{endpoint}.json"
    for attempt in range(1, retries + 1):
        try:
            res = requests.get(url, params=params, timeout=30)
            res.raise_for_status()
            data = res.json()
            if data.get("status") in ("000", "013"):
                return data
            log.warning("DART 오류 [%s] %s", data.get("status"), data.get("message"))
            if data.get("status") == "020":   # API 한도 초과
                time.sleep(5 * attempt)
        except requests.RequestException as e:
            log.warning("요청 실패: %s (시도 %d)", e, attempt)
            time.sleep(2 * attempt)
    return None


# ── 공시 목록 조회 ─────────────────────────────────────────────────────────────

def get_recent_disclosures(target_date: str | None = None) -> tuple[list[dict], str]:
    """기본: 최근 공시일. 날짜 지정 시 해당 접수일만 조회(과거 검증용)."""
    today = datetime.now(KST)
    dates = [target_date] if target_date else [
        (today - timedelta(days=n)).strftime("%Y%m%d") for n in range(1, 8)
    ]
    for date_str in dates:
        disclosures = []
        for detail_type in TARGET_REPORT_CODES:
            page = 1
            while True:
                data = dart_get("list", {
                    "bgn_de": date_str, "end_de": date_str,
                    "pblntf_detail_ty": detail_type,
                    "page_no": str(page), "page_count": "100",
                })
                if data is None:
                    # API 오류를 공시 없음으로 처리하여 이전 날짜로 넘어가지 않는다.
                    raise RuntimeError(f"DART 공시 목록 조회 실패: {date_str} {detail_type}")
                if data.get("status") == "013":
                    break
                if "list" not in data:
                    raise RuntimeError(f"DART 공시 목록 응답 누락: {date_str} {detail_type}")
                for item in data["list"]:
                    stock_code = item.get("stock_code", "").strip()
                    if not stock_code:
                        continue
                    disclosures.append({
                        "corp_code": item["corp_code"],
                        "corp_name": item["corp_name"], "stock_code": stock_code,
                        "detail_type": detail_type,
                        "report_nm": item.get("report_nm", ""),
                        "rcept_no": item.get("rcept_no", ""),
                        "rcept_dt": item.get("rcept_dt", date_str),
                    })
                if page * 100 >= int(data.get("total_count", 0)):
                    break
                page += 1
        if disclosures:
            log.info("%s 공시 %d건 발견 (상장사)", date_str, len(disclosures))
            return disclosures, date_str
        log.info("%s 공시 없음", date_str)
    return [], target_date or ""


def report_period(report_nm: str) -> tuple[int, int] | None:
    """정정 접두어 포함 보고서명 끝의 회계기간(YYYY.MM)을 추출."""
    match = re.search(r"\((\d{4})\.(0[1-9]|1[0-2])\)\s*$", report_nm)
    return (int(match[1]), int(match[2])) if match else None


def fetch_financials(disclosure: dict) -> tuple[dict | None, str, str, str]:
    """공시 접수번호와 재무 API 응답의 접수번호가 같은 경우만 채택.

    비12월 결산 및 지연/정정공시 때문에 접수일 연도를 사업연도로 가정하지 않는다.
    보고서명에 기재된 종료연도와 인접 연도는 후보일 뿐, 증거는 응답의 동일 접수번호다.
    """
    period = report_period(disclosure["report_nm"])
    receipt = disclosure["rcept_no"]
    if period is None or not re.fullmatch(r"\d{14}", receipt):
        return None, "", "", ""
    year, month = period
    codes = TARGET_REPORT_CODES[disclosure["detail_type"]]
    # 일반적인 12월 결산사의 조회 순서만 최적화. 분기 판정은 응답 검증으로 수행.
    if codes == ("11013", "11014") and month == 9:
        codes = tuple(reversed(codes))
    for fs_div in ("CFS", "OFS"):
        for candidate_year in (str(year), str(year - 1), str(year + 1)):
            for code in codes:
                data = dart_get("fnlttSinglAcntAll", {
                    "corp_code": disclosure["corp_code"], "bsns_year": candidate_year,
                    "reprt_code": code, "fs_div": fs_div,
                })
                if data is None:
                    raise RuntimeError(f"DART 재무 조회 실패: {receipt} {candidate_year}/{code}/{fs_div}")
                if data.get("status") == "013":
                    continue
                rows = data.get("list")
                if not rows:
                    raise RuntimeError(f"DART 재무 응답 누락: {receipt} {candidate_year}/{code}/{fs_div}")
                # 다른 접수번호(예: 다른 분기 또는 이후 정정분)를 후보로 사용하지 않는다.
                if all(
                    str(row.get("rcept_no", "")) == receipt
                    and str(row.get("corp_code", "")) == disclosure["corp_code"]
                    and str(row.get("reprt_code", "")) == code
                    and str(row.get("bsns_year", "")) == candidate_year
                    for row in rows
                ):
                    return data, fs_div, candidate_year, code
    return None, "", "", ""


def _to_int(value: str) -> int | None:
    """콤마 제거 후 정수 변환. 빈 값·비숫자는 None"""
    v = value.replace(",", "").strip() if value else ""
    if not v or v in ("-", ""):
        return None
    try:
        return int(v)
    except ValueError:
        return None


def parse_financials(data: dict, is_annual: bool) -> dict:
    """
    API 응답에서 매출액·영업이익·당기순이익의 당기/전년동기 금액 추출.

    [비교 로직]
    - 사업보고서(is_annual=True):
        당기  = thstrm_amount   (당기 연간 합계)
        전년  = frmtrm_amount   (전기 연간 합계)

    - 분기/반기(is_annual=False):
        당기  = thstrm_add_amount   (당기 누적, e.g. 1Q·반기·9M)
        전년  = frmtrm_add_amount   (전년 동기 누적)
        * 누적금액 미제공 시 비교 불가(3개월 실적으로 대체하지 않음)
    """
    result = {}
    if not data:
        return result

    for item in data.get("list", []):
        # 손익계산서·포괄손익계산서만 사용
        if item.get("sj_div", "") not in INCOME_SJ_DIV:
            continue

        acnt_id = item.get("account_id", "")
        acnt_nm = item.get("account_nm", "")

        for label, id_list in ACCOUNT_MAP.items():
            if label in result:   # 이미 찾은 계정은 skip
                continue
            matched = any(code in acnt_id for code in id_list) or label in acnt_nm
            if not matched:
                continue

            if is_annual:
                cur  = _to_int(item.get("thstrm_amount", ""))
                prev = _to_int(item.get("frmtrm_amount", ""))
            else:
                cur  = _to_int(item.get("thstrm_add_amount", ""))
                prev = _to_int(item.get("frmtrm_add_amount", ""))

            if cur is not None:   # 당기값이 있어야 유효
                result[f"{label}_당기"] = cur
                result[f"{label}_전년동기"] = prev

    return result


def is_all_increasing(fin: dict) -> bool:
    """세 지표 모두 전년 동기 대비 증가 여부"""
    for label in ACCOUNT_MAP:
        cur  = fin.get(f"{label}_당기")
        prev = fin.get(f"{label}_전년동기")
        if cur is None or prev is None:
            return False
        if cur <= prev:
            return False
    return True


def growth(cur, prev) -> float | None:
    if cur is None or prev is None or prev == 0:
        return None
    return round((cur - prev) / abs(prev) * 100, 2)


# ── 메인 수집 ──────────────────────────────────────────────────────────────────

def collect_data(target_date: str | None = None) -> tuple[pd.DataFrame, str, int]:
    disclosures, base_date = get_recent_disclosures(target_date)
    if not disclosures:
        return pd.DataFrame(), base_date, 0

    # 중복 제거 (재공시 등)
    seen, unique = set(), []
    for d in disclosures:
        key = (d["corp_code"], d["rcept_no"]) if d["rcept_no"] else None
        if key is None or key not in seen:
            seen.add(key)
            unique.append(d)

    total_count = len(unique)
    log.info("중복 제거 후 조회 대상: %d개", total_count)

    records = []
    audit = []
    for i, disc in enumerate(unique):
        corp_name = disc["corp_name"]
        stock_code = disc["stock_code"]
        entry = {
            "기업명": corp_name, "종목코드": stock_code,
            "공시명": disc["report_nm"], "접수번호": disc["rcept_no"],
            "접수일": disc["rcept_dt"], "사업연도": "", "재무보고서코드": "",
            "재무제표": "", "판정": "", "사유": "",
        }
        audit.append(entry)
        log.info("[%d/%d] %s (%s) - %s 접수번호=%s", i + 1, total_count,
                 corp_name, stock_code, disc["report_nm"], disc["rcept_no"])
        data, fs_div, bsns_year, reprt_code = fetch_financials(disc)
        if data is None:
            entry.update({"판정": "검토 필요", "사유": "기간/접수번호를 확인할 수 있는 재무제표 없음"})
            log.warning("  → 검토 필요: 재무 신고 동일성 미확인")
            continue
        reprt_name = REPORT_NAMES[reprt_code]
        is_annual = reprt_code == "11011"
        entry.update({"사업연도": bsns_year, "재무보고서코드": reprt_code, "재무제표": fs_div})
        fin = parse_financials(data, is_annual)
        missing = [label for label in ACCOUNT_MAP
                   if fin.get(f"{label}_당기") is None or fin.get(f"{label}_전년동기") is None]
        if missing:
            entry.update({"판정": "검토 필요", "사유": "동일 기준 금액 누락: " + ", ".join(missing)})
            log.warning("  → 검토 필요: 동일 기준 금액 누락 %s", ", ".join(missing))
            continue

        if is_all_increasing(fin):
            entry["판정"] = "조건 충족"
            records.append({
                "종목코드":          stock_code,
                "기업명":            corp_name,
                "보고서유형":        reprt_name,
                "기준연도":          bsns_year,
                "재무제표구분":      "연결" if fs_div == "CFS" else "별도",
                "비교기준":          "전년동기(누적)" if not is_annual else "전기(연간)",
                "매출액_당기":       fin.get("매출액_당기"),
                "매출액_전년동기":   fin.get("매출액_전년동기"),
                "매출액_증감률":     growth(fin.get("매출액_당기"), fin.get("매출액_전년동기")),
                "영업이익_당기":     fin.get("영업이익_당기"),
                "영업이익_전년동기": fin.get("영업이익_전년동기"),
                "영업이익_증감률":   growth(fin.get("영업이익_당기"), fin.get("영업이익_전년동기")),
                "당기순이익_당기":   fin.get("당기순이익_당기"),
                "당기순이익_전년동기": fin.get("당기순이익_전년동기"),
                "당기순이익_증감률": growth(fin.get("당기순이익_당기"), fin.get("당기순이익_전년동기")),
            })
            log.info("  → ✅ 조건 충족!")
        else:
            entry["판정"] = "조건 미충족"
            log.info("  → 조건 미충족")

        time.sleep(0.3)

    df = pd.DataFrame(records)
    df.attrs["audit"] = audit
    log.info("최종 조건 충족: %d개 / %d개", len(df), total_count)
    return df, base_date, total_count


# ── 엑셀 저장 ──────────────────────────────────────────────────────────────────

def save_excel(df: pd.DataFrame, filepath: str, base_date: str):
    wb  = Workbook()
    ws  = wb.active
    ws.title = "증가 기업 목록"

    H  = PatternFill("solid", start_color="1F4E79")
    S  = PatternFill("solid", start_color="2E75B6")
    A  = PatternFill("solid", start_color="EBF3FB")
    W  = PatternFill("solid", start_color="FFFFFF")
    bs = Side(style="thin", color="BDD7EE")
    BD = Border(left=bs, right=bs, top=bs, bottom=bs)
    CC = Alignment(horizontal="center", vertical="center", wrap_text=True)
    RT = Alignment(horizontal="right",  vertical="center")
    LT = Alignment(horizontal="left",   vertical="center")

    date_fmt = (f"{base_date[:4]}년 {base_date[4:6]}월 {base_date[6:]}일"
                if len(base_date) == 8 else base_date)

    ws.merge_cells("A1:O1")
    c = ws["A1"]
    c.value = f"DART 재무성장 기업 모니터링  |  공시일: {date_fmt}  (전년 동기 대비 증가)"
    c.font  = Font(bold=True, color="FFFFFF", name="Arial", size=13)
    c.fill  = H; c.alignment = CC
    ws.row_dimensions[1].height = 30

    ws.merge_cells("A2:O2")
    c = ws["A2"]
    c.value = ("매출액 · 영업이익 · 당기순이익 전년 동기(누적) 대비 모두 증가한 기업  "
               "| 연결재무제표 우선 적용  (단위: 원)")
    c.font  = Font(color="FFFFFF", name="Arial", size=10)
    c.fill  = S; c.alignment = CC
    ws.row_dimensions[2].height = 20

    headers = [
        "종목코드", "기업명", "보고서유형", "기준연도", "재무제표", "비교기준",
        "매출액(당기)", "매출액(전년동기)", "매출액증감률(%)",
        "영업이익(당기)", "영업이익(전년동기)", "영업이익증감률(%)",
        "당기순이익(당기)", "당기순이익(전년동기)", "당기순이익증감률(%)",
    ]
    widths = [10, 20, 16, 10, 10, 14, 16, 16, 13, 16, 16, 13, 16, 16, 13]
    money_c = {7, 8, 10, 11, 13, 14}
    pct_c   = {9, 12, 15}

    for ci, (h, w) in enumerate(zip(headers, widths), 1):
        c = ws.cell(row=3, column=ci, value=h)
        c.font = Font(bold=True, color="FFFFFF", name="Arial", size=10)
        c.fill = H; c.alignment = CC; c.border = BD
        ws.column_dimensions[get_column_letter(ci)].width = w
    ws.row_dimensions[3].height = 36

    df_s = df.sort_values("매출액_증감률", ascending=False).reset_index(drop=True)
    for ri, row in df_s.iterrows():
        er   = ri + 4
        fill = A if ri % 2 == 0 else W
        vals = [
            row["종목코드"], row["기업명"], row["보고서유형"], row["기준연도"],
            row["재무제표구분"], row["비교기준"],
            row["매출액_당기"], row["매출액_전년동기"], row["매출액_증감률"],
            row["영업이익_당기"], row["영업이익_전년동기"], row["영업이익_증감률"],
            row["당기순이익_당기"], row["당기순이익_전년동기"], row["당기순이익_증감률"],
        ]
        for ci, val in enumerate(vals, 1):
            c = ws.cell(row=er, column=ci, value=val)
            c.fill = fill; c.border = BD
            c.font = Font(name="Arial", size=9)
            if ci in money_c:
                c.number_format = '#,##0'; c.alignment = RT
            elif ci in pct_c:
                c.number_format = '0.00"%"'; c.alignment = RT
                c.font = Font(name="Arial", size=9, color="375623")
            elif ci == 2:
                c.alignment = LT
            else:
                c.alignment = CC

    ws.freeze_panes = "A4"
    ws.auto_filter.ref = f"A3:{get_column_letter(len(headers))}{len(df_s)+3}"

    # 시트2: 요약
    ws2 = wb.create_sheet("보고서유형별 요약")
    ws2.merge_cells("A1:F1")
    c = ws2["A1"]
    c.value = "보고서 유형별 전년동기 대비 증가 기업 요약"
    c.font  = Font(bold=True, color="FFFFFF", name="Arial", size=12)
    c.fill  = H; c.alignment = CC
    ws2.row_dimensions[1].height = 28

    sh = ["보고서유형", "기업수", "연결/별도비율",
          "매출액증감률평균(%)", "영업이익증감률평균(%)", "당기순이익증감률평균(%)"]
    for ci, h in enumerate(sh, 1):
        c = ws2.cell(row=2, column=ci, value=h)
        c.font = Font(bold=True, color="FFFFFF", name="Arial", size=10)
        c.fill = S; c.alignment = CC; c.border = BD
        ws2.column_dimensions[get_column_letter(ci)].width = 22

    for ri, (rtype, grp) in enumerate(df.groupby("보고서유형"), 3):
        cfs_cnt = (grp["재무제표구분"] == "연결").sum()
        ratio   = f"연결 {cfs_cnt}/{len(grp)}"
        ws2.cell(row=ri, column=1, value=rtype).alignment = CC
        ws2.cell(row=ri, column=2, value=len(grp)).alignment = CC
        ws2.cell(row=ri, column=3, value=ratio).alignment = CC
        for ci, col in enumerate(["매출액_증감률", "영업이익_증감률", "당기순이익_증감률"], 4):
            c = ws2.cell(row=ri, column=ci, value=round(grp[col].dropna().mean(), 2))
            c.number_format = '0.00"%"'; c.alignment = RT
        for ci in range(1, 7):
            ws2.cell(row=ri, column=ci).border = BD

    audit = df.attrs.get("audit", [])
    if audit:
        ws3 = wb.create_sheet("조회 검증")
        ws3.append(list(audit[0]))
        for entry in audit:
            ws3.append(list(entry.values()))
        ws3.freeze_panes = "A2"
        ws3.auto_filter.ref = ws3.dimensions
        for column, width in enumerate([24, 12, 48, 20, 16, 12, 16, 12, 18, 45], 1):
            ws3.column_dimensions[get_column_letter(column)].width = width
    wb.save(filepath)
    log.info("엑셀 저장 완료: %s", filepath)


# ── 텔레그램 ───────────────────────────────────────────────────────────────────

def send_message(text: str):
    res = requests.post(
        f"https://api.telegram.org/bot{TELEGRAM_TOKEN}/sendMessage",
        json={"chat_id": TELEGRAM_CHAT_ID, "text": text, "parse_mode": "HTML"},
        timeout=30
    )
    res.raise_for_status()
    log.info("텔레그램 메시지 전송 완료")


def send_file(filepath: str, caption: str):
    with open(filepath, "rb") as f:
        res = requests.post(
            f"https://api.telegram.org/bot{TELEGRAM_TOKEN}/sendDocument",
            data={"chat_id": TELEGRAM_CHAT_ID, "caption": caption, "parse_mode": "HTML"},
            files={"document": (os.path.basename(filepath), f,
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")},
            timeout=60
        )
    res.raise_for_status()
    log.info("텔레그램 파일 전송 완료")


def send_email(subject: str, text: str, attachment_path: str | None = None):
    if not EMAIL_TO:
        return
    if not SMTP_USER or not SMTP_PASSWORD or not EMAIL_FROM:
        raise ValueError("메일 전송 설정이 부족합니다: SMTP_USER, SMTP_PASSWORD, EMAIL_FROM 필요")

    message = EmailMessage()
    message["Subject"] = subject
    message["From"] = EMAIL_FROM
    message["To"] = [address.strip() for address in EMAIL_TO.split(",") if address.strip()]
    message.set_content(plain_message(text))
    message.add_alternative(
        '<html lang="ko"><body><div style="white-space:pre-wrap;font-family:sans-serif">'
        + text + '</div></body></html>', subtype="html")

    if attachment_path:
        with open(attachment_path, "rb") as f:
            message.add_attachment(
                f.read(),
                maintype="application",
                subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                filename=os.path.basename(attachment_path),
            )

    context = ssl.create_default_context()
    connection = (smtplib.SMTP_SSL(SMTP_HOST, SMTP_PORT, timeout=30, context=context)
                  if SMTP_PORT == 465 else smtplib.SMTP(SMTP_HOST, SMTP_PORT, timeout=30))
    with connection as smtp:
        if SMTP_PORT != 465:
            smtp.starttls(context=context)
        smtp.login(SMTP_USER, SMTP_PASSWORD)
        smtp.send_message(message)
    log.info("메일 전송 완료")


def build_message(df: pd.DataFrame, base_date: str, total_count: int) -> str:
    date_fmt = (f"{base_date[:4]}-{base_date[4:6]}-{base_date[6:]}"
                if len(base_date) == 8 else base_date)
    lines = [
        "📊 <b>DART 재무성장 기업 모니터링</b>",
        f"📅 공시일: {date_fmt}",
        f"🔍 조회 공시: {total_count}건 → 조건 충족: <b>{len(df)}건</b>",
        f"📌 기준: 전년 동기(누적) 대비 매출·영업이익·순이익 모두 증가",
        f"📋 재무제표: 연결 우선, 없으면 별도",
        "",
    ]
    for rtype, grp in df.groupby("보고서유형"):
        cfs = (grp["재무제표구분"] == "연결").sum()
        lines.append(f"📁 <b>{escape(str(rtype))}</b> ({len(grp)}개 | 연결 {cfs}개)")
        for _, r in grp.nlargest(5, "매출액_증감률").iterrows():
            fs_tag = "연결" if r["재무제표구분"] == "연결" else "별도"
            lines.append(
                f"  • {escape(str(r['기업명']))} ({escape(str(r['종목코드']))}) [{fs_tag}]  "
                f"매출 <b>+{r['매출액_증감률']:.1f}%</b> / "
                f"영업이익 <b>+{r['영업이익_증감률']:.1f}%</b>"
            )
        lines.append("")
    lines.append("📎 상세 내역은 첨부 엑셀 파일을 확인하세요.")
    return "\n".join(lines)


# ── 엔트리포인트 ───────────────────────────────────────────────────────────────

def main():
    run_day = datetime.now(KST)
    today_str  = run_day.strftime("%Y%m%d")
    excel_path = f"dart_report_{today_str}.xlsx"

    try:
        df, base_date, total_count = collect_data()

        if df.empty:
            message = (
                f"📊 <b>DART 모니터링 결과</b>\n"
                f"📅 {run_day.strftime('%Y-%m-%d')}\n\n"
                f"검증된 공시 중 조건을 충족하는 기업이 없습니다."
            )
            attachment = None
        else:
            save_excel(df, excel_path, base_date)
            message = build_message(df, base_date, total_count)
            attachment = excel_path

        pending = sum(row["판정"] == "검토 필요" for row in df.attrs.get("audit", []))
        if pending:
            message += f"\n⚠️ 기간 또는 비교 금액 미확인으로 검토 필요: {pending}건 (성장 판정 제외)."

        # Each destination is attempted even when another destination fails.
        operations = [
            ("기록 저장", lambda: archive_report(
                message, base_date, total_count, len(df), attachment,
                run_date=run_day.strftime("%Y-%m-%d"))),
            ("텔레그램 메시지", lambda: send_message(message)),
        ]
        if attachment:
            operations.append(("텔레그램 첨부", lambda: send_file(
                attachment, caption=f"DART 재무성장 기업 목록 ({base_date})")))
        operations.append(("이메일", lambda: send_email(
            f"DART 모니터링 결과 ({today_str})", message, attachment)))
        failures = []
        for label, operation in operations:
            try:
                operation()
            except Exception:
                log.exception("%s 실패", label)
                failures.append(label)
        if failures:
            raise RuntimeError("실패한 작업: " + ", ".join(failures))

    except Exception as e:
        log.error("오류 발생: %s", e, exc_info=True)
        try:
            send_message(f"⚠️ DART 모니터링 오류\n<code>{escape(str(e))}</code>")
        except Exception:
            pass
        sys.exit(1)


def dry_run(target_date: str, output_dir: Path) -> None:
    """로컬 파일만 생성; 메일, 텔레그램, reports/ 아카이브, Pages 불사용."""
    if not re.fullmatch(r"\d{8}", target_date):
        raise ValueError("날짜는 YYYYMMDD 형식이어야 합니다")
    datetime.strptime(target_date, "%Y%m%d")
    json_path = output_dir / f"review_{target_date}.json"
    xlsx_path = output_dir / f"review_{target_date}.xlsx"
    if json_path.exists() or xlsx_path.exists():
        raise FileExistsError("검증 결과가 이미 있습니다. 새 출력 폴더를 지정하세요.")
    df, base_date, total_count = collect_data(target_date)
    output_dir.mkdir(parents=True, exist_ok=True)
    result = {
        "base_date": base_date, "total_count": total_count,
        "matched_count": len(df), "audit": df.attrs.get("audit", []),
        "records": json.loads(df.to_json(orient="records", force_ascii=False)),
    }
    json_path.write_text(
        json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    if not df.empty:
        save_excel(df, str(xlsx_path), base_date)
    log.info("검증용 로컬 결과 저장: %s", output_dir)


def cli(argv=None):
    parser = argparse.ArgumentParser()
    parser.add_argument("--dry-run", action="store_true")
    parser.add_argument("--date", help="정확한 공시 접수일 YYYYMMDD")
    parser.add_argument("--output-dir", type=Path)
    args = parser.parse_args(argv)
    if args.dry_run:
        if not args.date or not args.output_dir:
            parser.error("--dry-run에는 --date와 --output-dir 필요")
        dry_run(args.date, args.output_dir)
    else:
        if args.date or args.output_dir:
            parser.error("--date/--output-dir은 --dry-run에서만 사용")
        if not TELEGRAM_TOKEN or not TELEGRAM_CHAT_ID:
            parser.error("운영 실행에는 Telegram 환경변수 필요")
        main()


if __name__ == "__main__":
    cli()
