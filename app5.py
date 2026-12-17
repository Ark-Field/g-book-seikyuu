import calendar
import io
import os
import urllib.request
from datetime import date
from decimal import Decimal, ROUND_HALF_UP

import openpyxl
from openpyxl.cell import MergedCell
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.page import PageMargins
from openpyxl.worksheet.pagebreak import Break
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import cm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.pdfmetrics import registerFontFamily
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas
import requests
import streamlit as st

# ==========================================
# 1. ページ基本設定・定数
# ==========================================
st.set_page_config(page_title="期間集計 請求書・収支管理システム", layout="wide")

APP_ID = 48
CLOSING_FIELD = "field-106"
DELIVERY_DATE_FIELD = "field-46"
SUBTABLE_FIELD = "field-76"
TARGET_KUBUN_FIELD = "field-76_8"
TARGET_KUBUN_VALUE = "売上"
OUTSOURCE_KUBUN_VALUE = "外注"
PURCHASE_KUBUN_VALUE = "仕入"
DELIVERY_KUBUN_VALUE = "納品"

VENDOR_FIELD = "field-76_12"
DEST_FIELD = "field-76_10"

TAX_RATE = Decimal("0.10")
ITEMS_PER_PAGE = 18
MAX_QUERY_RECORDS = 1000
DEFAULT_BUFFER_DAYS = 14
DEFAULT_POCKET_BASE_URL = "https://app070.at-pocket.com/arkf05_bb"

CLOSING_OPTIONS = [
    ("すべて", None),
    ("10日締め (10)", 10),
    ("15日締め (15)", 15),
    ("20日締め (20)", 20),
    ("月末締め (99)", 99),
]

COMPANY_INFO = {
    "name": "株式会社 ジーブック",
    "zip": "〒000-0000",
    "address": "埼玉県入間郡三芳町北永井144-1",
    "tel": "TEL 049-259-9701",
}

BANK_INFO_PROVISIONAL = (
    "【振込先（暫定）】〇〇銀行 △△支店（普通）1234567 口座名義：カ）ジーブック"
)


def _get_pocket_config() -> tuple[str, str]:
    """
    毎回最新の st.secrets から API キーとベース URL を取得する。
    """
    api_key = ""
    base_url = DEFAULT_POCKET_BASE_URL

    try:
        if "pocket" in st.secrets:
            p_sec = st.secrets["pocket"]
            if isinstance(p_sec, dict):
                api_key = str(p_sec.get("api_key") or p_sec.get("API_KEY") or "").strip()
                base_url = str(p_sec.get("base_url") or p_sec.get("BASE_URL") or base_url).strip()

        if not api_key:
            for k in (
                "ATPOCKET_API_TOKEN",
                "POCKET_API_KEY",
                "AT_POCKET_API_KEY",
                "POCKET_API_KEY_48",
            ):
                if k in st.secrets and st.secrets[k]:
                    api_key = str(st.secrets[k]).strip()
                    break

        if "ATPOCKET_BASE_URL" in st.secrets and st.secrets["ATPOCKET_BASE_URL"]:
            base_url = str(st.secrets["ATPOCKET_BASE_URL"]).strip()
    except Exception:
        pass

    return api_key, base_url.rstrip("/")


# ==========================================
# 2. 日本語フォント登録（同梱フォント優先＋自動取得フォールバック）
# ==========================================
def setup_japanese_font():
    reg_path = "NotoSansJP-Regular.ttf"
    bold_path = "NotoSansJP-Bold.ttf"

    if not os.path.exists(reg_path):
        try:
            urllib.request.urlretrieve(
                "https://github.com/google/fonts/raw/main/ofl/notosansjp/NotoSansJP%5Bwght%5D.ttf",
                reg_path,
            )
        except Exception:
            pass

    if os.path.exists(reg_path):
        try:
            pdfmetrics.registerFont(TTFont("JPFont", reg_path))
            b_target = bold_path if os.path.exists(bold_path) else reg_path
            pdfmetrics.registerFont(TTFont("JPFont-Bold", b_target))
            registerFontFamily("JPFont", normal="JPFont", bold="JPFont-Bold")
            return "JPFont", "JPFont-Bold"
        except Exception:
            pass

    win_font = os.path.join(
        os.environ.get("SystemRoot", "C:\\Windows"), "Fonts", "msgothic.ttc"
    )
    if os.path.exists(win_font):
        try:
            pdfmetrics.registerFont(TTFont("JPFont", win_font, subfontIndex=0))
            pdfmetrics.registerFont(TTFont("JPFont-Bold", win_font, subfontIndex=0))
            registerFontFamily("JPFont", normal="JPFont", bold="JPFont-Bold")
            return "JPFont", "JPFont-Bold"
        except Exception:
            pass

    return "Helvetica", "Helvetica-Bold"


FONT_NAME, BOLD_FONT_NAME = setup_japanese_font()


# ==========================================
# 3. パスワード認証（PW: gbook）
# ==========================================
def check_password():
    if st.session_state.get("authenticated", False):
        return True

    st.title("🔒 期間集計 請求書・収支管理システム")
    pw = st.text_input("パスワードを入力してください", type="password")
    if st.button("ログイン"):
        try:
            correct_pw = st.secrets.get("APP_PASSWORD", "gbook")
        except Exception:
            correct_pw = "gbook"
        if pw == correct_pw:
            st.session_state["authenticated"] = True
            st.rerun()
        else:
            st.error("パスワードが正しくありません。")
    return False


# ==========================================
# 4. ＠ポケット API 連携・日付＆数値・集計ユーティリティ
# ==========================================
def clean_val(val) -> str:
    if val is None:
        return ""
    if isinstance(val, dict):
        for key in ("value", "name", "label", "text", "title", "code"):
            if key in val and val.get(key) is not None:
                res = clean_val(val.get(key))
                if res:
                    return res
        return ""
    if isinstance(val, list):
        return ", ".join(clean_val(v) for v in val if clean_val(v))
    s = str(val).strip().strip("\u3000")
    if s.lower() in ["none", "nan", "nat", "null"]:
        return ""
    return s


def parse_number(val_str):
    s = (
        clean_val(val_str)
        .replace(",", "")
        .replace("¥", "")
        .replace("￥", "")
        .replace("円", "")
        .strip()
    )
    if not s:
        return None
    try:
        f = float(s)
        return int(f) if f.is_integer() else f
    except ValueError:
        return None


def calc_row_amount_int(r_body: dict) -> int:
    amt_raw = clean_val(r_body.get("field-76_6", ""))
    amt_num = parse_number(amt_raw)
    if amt_num is not None:
        return int(round(amt_num))
    unit_n = parse_number(r_body.get("field-76_5", ""))
    copies_n = parse_number(r_body.get("field-76_4", ""))
    if unit_n is not None and copies_n is not None:
        return int(round(unit_n * copies_n))
    return 0


def parse_closing_code(val) -> int | None:
    s = clean_val(val)
    if not s:
        return None
    if "末" in s or "99" in s:
        return 99
    digits = "".join(ch for ch in s if ch.isdigit())
    if not digits:
        return None
    n = int(digits)
    return n if n in (10, 15, 20, 99) else n


def parse_item_date(val_str: str) -> date | None:
    s = clean_val(val_str)
    if not s:
        return None
    s_norm = s[:10].replace("/", "-").replace(".", "-")
    parts = s_norm.split("-")
    if len(parts) == 3:
        try:
            y, m, d = int(parts[0]), int(parts[1]), int(parts[2])
            return date(y, m, d)
        except ValueError:
            pass
    if len(s_norm) == 8 and s_norm.isdigit():
        try:
            return date(int(s_norm[:4]), int(s_norm[4:6]), int(s_norm[6:8]))
        except ValueError:
            pass
    return None


def compute_closing_period(
    ref_year: int, ref_month: int, closing_code: int | None
) -> tuple[date, date]:
    """
    指定年・月と締日コード（10/15/20/99）から対象期間（開始日, 終了日）を計算する。
    """
    if closing_code is None or closing_code == 99:
        last_day = calendar.monthrange(ref_year, ref_month)[1]
        return date(ref_year, ref_month, 1), date(ref_year, ref_month, last_day)

    day_clamped = min(closing_code, calendar.monthrange(ref_year, ref_month)[1])
    end_d = date(ref_year, ref_month, day_clamped)

    if ref_month == 1:
        prev_y, prev_m = ref_year - 1, 12
    else:
        prev_y, prev_m = ref_year, ref_month - 1

    prev_last = calendar.monthrange(prev_y, prev_m)[1]
    start_day = min(closing_code + 1, prev_last)
    start_d = date(prev_y, prev_m, start_day)
    return start_d, end_d


def calc_tax_and_total(subtotal_int: int) -> tuple[int, int]:
    """
    税抜合計から消費税（10%・四捨五入）と税込合計を算出する。
    """
    sub_dec = Decimal(subtotal_int)
    tax_dec = (sub_dec * TAX_RATE).quantize(Decimal("1"), rounding=ROUND_HALF_UP)
    tax_int = int(tax_dec)
    return tax_int, subtotal_int + tax_int


def extract_record_id(item: dict, rec_body: dict) -> str:
    for src in (rec_body, item):
        if not isinstance(src, dict):
            continue
        for key in ("Id", "id", "recordId", "record_id", "$id"):
            val = clean_val(src.get(key))
            if val:
                return val
    return ""


def _parse_response_records(
    data: dict, base_url: str = DEFAULT_POCKET_BASE_URL
) -> list[dict]:
    raw_items = data.get("records", data.get("Data", data.get("Records", [])))
    if not isinstance(raw_items, list):
        return []

    clean_base = base_url.rstrip("/")
    parsed = []
    for item in raw_items:
        if not isinstance(item, dict):
            continue
        rec_body = item.get("record", {})
        if not isinstance(rec_body, dict):
            rec_body = {}
        rec_id = extract_record_id(item, rec_body)
        merged = {**item, **rec_body}
        merged["_recordId"] = rec_id
        merged["_detail_url"] = (
            f"{clean_base}/apps/{APP_ID}/records/{rec_id}/detail" if rec_id else ""
        )
        parsed.append(merged)
    return parsed


def _get_subtable_rows(rec: dict) -> list[dict]:
    raw_sub = rec.get(SUBTABLE_FIELD, [])
    if isinstance(raw_sub, dict):
        raw_sub = raw_sub.get("value", raw_sub.get("records", []))
    if not isinstance(raw_sub, list):
        return []

    rows = []
    for row_item in raw_sub:
        if not isinstance(row_item, dict):
            continue
        r_body = row_item.get("record", row_item)
        if isinstance(r_body, dict):
            rows.append(r_body)
    return rows


def _has_subtable_rows(rec: dict) -> bool:
    return len(_get_subtable_rows(rec)) > 0


def _build_date_queries(
    start_d: date, end_d: date, buffer_days: int = DEFAULT_BUFFER_DAYS
) -> list[str]:
    q_start = start_d.fromordinal(start_d.toordinal() - buffer_days)
    q_end = end_d.fromordinal(end_d.toordinal() + buffer_days)

    iso_s, iso_e = q_start.strftime("%Y-%m-%d"), q_end.strftime("%Y-%m-%d")
    sl_s, sl_e = q_start.strftime("%Y/%m/%d"), q_end.strftime("%Y/%m/%d")

    return [
        f'{DELIVERY_DATE_FIELD} >= "{iso_s}" and {DELIVERY_DATE_FIELD} <= "{iso_e}" order by {DELIVERY_DATE_FIELD} desc',
        f'{DELIVERY_DATE_FIELD} >= "{sl_s}" and {DELIVERY_DATE_FIELD} <= "{sl_e}" order by {DELIVERY_DATE_FIELD} desc',
        f'{DELIVERY_DATE_FIELD} >= "{iso_s}" and {DELIVERY_DATE_FIELD} <= "{iso_e}"',
        f'{DELIVERY_DATE_FIELD} >= "{sl_s}" and {DELIVERY_DATE_FIELD} <= "{sl_e}"',
    ]


@st.cache_data(ttl=60, show_spinner=False)
def _fetch_filtered_order_records_cached(
    api_key: str,
    base_url: str,
    start_date: date,
    end_date: date,
    selected_closing: int | None,
    buffer_days: int,
    max_records: int,
) -> tuple[list[dict], str, bool]:
    """
    納期（field-46）に前後バッファを持たせたクエリで絞り込み、
    1,000件の壁を意識して取得する。サブテーブル（field-76）空欄は除外。
    """
    if not api_key:
        raise RuntimeError(
            "Secrets に API キーが設定されていません（[pocket] の api_key または ATPOCKET_API_TOKEN を確認してください）。"
        )

    clean_base = base_url.rstrip("/")
    url = f"{clean_base}/api/apps/{APP_ID}/records"
    headers = {
        "X-At-Pocket-API-Key": api_key,
        "Accept": "application/json",
    }

    candidate_queries = _build_date_queries(start_date, end_date, buffer_days=buffer_days)

    closing_clauses = [""]
    if selected_closing is not None:
        closing_clauses = [
            f" and {CLOSING_FIELD} = {selected_closing}",
            f' and {CLOSING_FIELD} = "{selected_closing}"',
            "",
        ]

    matched_base_query = ""
    first_batch: list[dict] = []

    for base_q in candidate_queries:
        for c_clause in closing_clauses:
            test_q = f"{base_q}{c_clause} limit 100 offset 0"
            resp = requests.get(url, headers=headers, params={"query": test_q}, timeout=25)
            if resp.status_code == 200:
                batch = _parse_response_records(resp.json(), base_url=clean_base)
                if batch:
                    matched_base_query = f"{base_q}{c_clause}"
                    first_batch = batch
                    break
        if matched_base_query:
            break

    if not matched_base_query:
        for fb_q in ["order by Id desc", ""]:
            test_q = f"{fb_q} limit 100 offset 0".strip()
            resp = requests.get(url, headers=headers, params={"query": test_q}, timeout=25)
            if resp.status_code == 200:
                batch = _parse_response_records(resp.json(), base_url=clean_base)
                if batch:
                    matched_base_query = fb_q
                    first_batch = batch
                    break

    if not matched_base_query:
        return [], "", False

    collected: list[dict] = []
    limit = 100
    offset = 0
    hit_limit = False
    current_batch = first_batch

    while len(collected) < max_records:
        if offset > 0:
            paged_q = f"{matched_base_query} limit {limit} offset {offset}".strip()
            resp = requests.get(url, headers=headers, params={"query": paged_q}, timeout=25)
            if resp.status_code != 200:
                break
            current_batch = _parse_response_records(resp.json(), base_url=clean_base)

        if not current_batch:
            break

        for r in current_batch:
            if _has_subtable_rows(r):
                collected.append(r)
                if len(collected) >= max_records:
                    hit_limit = True
                    break

        if hit_limit or len(current_batch) < limit:
            break

        offset += limit
        if offset >= max_records:
            hit_limit = True
            break

    return collected[:max_records], matched_base_query, hit_limit


def fetch_filtered_order_records(
    start_date: date,
    end_date: date,
    selected_closing: int | None = None,
    buffer_days: int = DEFAULT_BUFFER_DAYS,
    max_records: int = MAX_QUERY_RECORDS,
) -> tuple[list[dict], str, bool]:
    """
    毎回最新 st.secrets から API キーとベース URL を取得して呼び出すラッパー。
    """
    api_key, base_url = _get_pocket_config()
    return _fetch_filtered_order_records_cached(
        api_key=api_key,
        base_url=base_url,
        start_date=start_date,
        end_date=end_date,
        selected_closing=selected_closing,
        buffer_days=buffer_days,
        max_records=max_records,
    )


def combine_item_name(book_title: str, sub_item_name: str) -> str:
    b = clean_val(book_title)
    s = clean_val(sub_item_name)
    if b and s:
        if b == s:
            return b
        return f"{b} / {s}"
    return b or s


def build_customer_invoices(
    records: list[dict],
    start_date: date,
    end_date: date,
    selected_closing: int | None,
) -> dict[str, dict]:
    """
    【タブ1用】期間（start_date〜end_date）と締日グループ（field-106）に基づいて、
    区分（field-76_8）に「売上」を含む明細を顧客（field-11）単位で集計する。
    """
    invoices: dict[str, dict] = {}

    for rec in records:
        rows = _get_subtable_rows(rec)
        if not rows:
            continue

        customer = clean_val(rec.get("field-11", ""))
        if not customer:
            continue

        closing_code = parse_closing_code(rec.get(CLOSING_FIELD, ""))
        if selected_closing is not None and closing_code != selected_closing:
            continue

        book1 = clean_val(rec.get("field-16", ""))
        order_no = clean_val(rec.get("field-2", ""))

        for r_body in rows:
            kubun = clean_val(r_body.get(TARGET_KUBUN_FIELD, "")).strip().strip("\u3000")
            if TARGET_KUBUN_VALUE not in kubun:
                continue

            d_raw = clean_val(r_body.get("field-76_1", ""))
            d_obj = parse_item_date(d_raw)
            if d_obj is None:
                continue
            if not (start_date <= d_obj <= end_date):
                continue

            amt_int = calc_row_amount_int(r_body)
            note_val = clean_val(r_body.get("field-76_3", ""))
            if not note_val and order_no:
                note_val = f"受注:{order_no}"

            if customer not in invoices:
                invoices[customer] = {
                    "customer": customer,
                    "closing_code": closing_code,
                    "items": [],
                    "subtotal": 0,
                    "tax": 0,
                    "total": 0,
                }

            invoices[customer]["items"].append(
                {
                    "date_obj": d_obj,
                    "date": d_obj.strftime("%Y/%m/%d"),
                    "item_name": combine_item_name(book1, r_body.get("field-76_2", "")),
                    "copies": clean_val(r_body.get("field-76_4", "")),
                    "unit_price": clean_val(r_body.get("field-76_5", "")),
                    "amount_num": amt_int,
                    "note": note_val,
                }
            )
            invoices[customer]["subtotal"] += amt_int

    for cust_name, inv in invoices.items():
        inv["items"].sort(key=lambda x: (x["date_obj"], x["item_name"]))
        tax_val, total_val = calc_tax_and_total(inv["subtotal"])
        inv["tax"] = tax_val
        inv["total"] = total_val

    return dict(sorted(invoices.items(), key=lambda kv: kv[0]))


def build_profit_loss_summary(
    records: list[dict],
    start_date: date,
    end_date: date,
    selected_closing: int | None,
    strict_period_for_cost: bool = False,
) -> tuple[list[dict], list[dict], list[dict]]:
    """
    【タブ2用】期間と締日グループに基づき、区分「売上」「外注」「仕入」を集計する。
    ※売上は期間内（field-76_1）、外注・仕入は既定で日付空欄や期間外も拾う（strict_period_for_cost=True で期間内限定）。
    """
    by_customer: dict[str, dict] = {}
    by_vendor: dict[str, dict] = {}
    by_dest: dict[str, dict] = {}

    for rec in records:
        rows = _get_subtable_rows(rec)
        if not rows:
            continue

        customer = clean_val(rec.get("field-11", "")) or "（得意先未設定）"
        closing_code = parse_closing_code(rec.get(CLOSING_FIELD, ""))
        if selected_closing is not None and closing_code != selected_closing:
            continue

        for r_body in rows:
            kubun = clean_val(r_body.get(TARGET_KUBUN_FIELD, "")).strip().strip("\u3000")
            is_sales = TARGET_KUBUN_VALUE in kubun
            is_outsource = OUTSOURCE_KUBUN_VALUE in kubun
            is_purchase = PURCHASE_KUBUN_VALUE in kubun

            if not (is_sales or is_outsource or is_purchase):
                continue

            d_raw = clean_val(r_body.get("field-76_1", ""))
            d_obj = parse_item_date(d_raw)
            in_period = (d_obj is not None) and (start_date <= d_obj <= end_date)

            if is_sales and not in_period:
                continue
            if (is_outsource or is_purchase) and strict_period_for_cost and not in_period:
                continue

            amt_int = calc_row_amount_int(r_body)
            vendor_name = clean_val(r_body.get(VENDOR_FIELD, "")) or "（外注/仕入先未設定）"
            dest_name = clean_val(r_body.get(DEST_FIELD, "")) or "（納品先未設定）"

            if customer not in by_customer:
                by_customer[customer] = {
                    "得意先": customer,
                    "売上": 0,
                    "外注費": 0,
                    "仕入高": 0,
                    "明細件数": 0,
                }
            if is_sales:
                by_customer[customer]["売上"] += amt_int
            if is_outsource:
                by_customer[customer]["外注費"] += amt_int
            if is_purchase:
                by_customer[customer]["仕入高"] += amt_int
            by_customer[customer]["明細件数"] += 1

            if is_outsource or is_purchase:
                if vendor_name not in by_vendor:
                    by_vendor[vendor_name] = {
                        "外注/仕入先": vendor_name,
                        "外注費": 0,
                        "仕入高": 0,
                        "合計": 0,
                        "件数": 0,
                    }
                if is_outsource:
                    by_vendor[vendor_name]["外注費"] += amt_int
                if is_purchase:
                    by_vendor[vendor_name]["仕入高"] += amt_int
                by_vendor[vendor_name]["合計"] = (
                    by_vendor[vendor_name]["外注費"] + by_vendor[vendor_name]["仕入高"]
                )
                by_vendor[vendor_name]["件数"] += 1

            if dest_name not in by_dest:
                by_dest[dest_name] = {
                    "納品先": dest_name,
                    "売上": 0,
                    "外注費": 0,
                    "仕入高": 0,
                    "件数": 0,
                }
            if is_sales:
                by_dest[dest_name]["売上"] += amt_int
            if is_outsource:
                by_dest[dest_name]["外注費"] += amt_int
            if is_purchase:
                by_dest[dest_name]["仕入高"] += amt_int
            by_dest[dest_name]["件数"] += 1

    customer_rows = []
    for cust_name in sorted(by_customer.keys()):
        d = by_customer[cust_name]
        sales = d["売上"]
        out_cost = d["外注費"]
        pur_cost = d["仕入高"]
        total_cost = out_cost + pur_cost
        gross_profit = sales - total_cost
        margin_pct = round((gross_profit / sales) * 100, 1) if sales > 0 else 0.0
        customer_rows.append(
            {
                "得意先": cust_name,
                "売上": sales,
                "外注費": out_cost,
                "仕入高": pur_cost,
                "外注＋仕入計": total_cost,
                "粗利": gross_profit,
                "粗利率(%)": margin_pct,
                "明細件数": d["明細件数"],
            }
        )

    vendor_rows = [by_vendor[k] for k in sorted(by_vendor.keys())]
    dest_rows = [by_dest[k] for k in sorted(by_dest.keys())]

    return customer_rows, vendor_rows, dest_rows


def build_unbilled_delivery_checks(
    records: list[dict],
    start_date: date | None,
    end_date: date | None,
    selected_closing: int | None,
    filter_by_period: bool = True,
) -> list[dict]:
    """
    【タブ3用】区分「納品」の明細があるのに、同一レコード（および同一品名）に
    区分「売上」の明細が見当たらないものを抽出する。
    """
    unbilled_list: list[dict] = []

    for rec in records:
        rows = _get_subtable_rows(rec)
        if not rows:
            continue

        closing_code = parse_closing_code(rec.get(CLOSING_FIELD, ""))
        if selected_closing is not None and closing_code != selected_closing:
            continue

        customer = clean_val(rec.get("field-11", "")) or "（得意先未設定）"
        order_no = clean_val(rec.get("field-2", ""))
        book1 = clean_val(rec.get("field-16", ""))
        detail_url = rec.get("_detail_url", "")

        sales_names = set()
        has_any_sales = False
        delivery_rows = []

        for r_body in rows:
            kubun = clean_val(r_body.get(TARGET_KUBUN_FIELD, "")).strip().strip("\u3000")
            sub_item = clean_val(r_body.get("field-76_2", ""))
            full_item = combine_item_name(book1, sub_item)

            if TARGET_KUBUN_VALUE in kubun:
                has_any_sales = True
                if full_item:
                    sales_names.add(full_item)
                if sub_item:
                    sales_names.add(sub_item)

            if DELIVERY_KUBUN_VALUE in kubun:
                d_raw = clean_val(r_body.get("field-76_1", ""))
                d_obj = parse_item_date(d_raw)
                if filter_by_period and start_date and end_date:
                    if d_obj is None or not (start_date <= d_obj <= end_date):
                        continue
                delivery_rows.append(
                    {
                        "date_obj": d_obj,
                        "date_str": d_obj.strftime("%Y/%m/%d") if d_obj else (d_raw or "日付未入力"),
                        "full_item": full_item or "（品名未設定）",
                        "sub_item": sub_item,
                        "copies": clean_val(r_body.get("field-76_4", "")),
                        "amount_num": calc_row_amount_int(r_body),
                        "dest_name": clean_val(r_body.get(DEST_FIELD, "")),
                        "note": clean_val(r_body.get("field-76_3", "")),
                    }
                )

        for d_row in delivery_rows:
            matched_sales = (d_row["full_item"] in sales_names) or (
                d_row["sub_item"] and d_row["sub_item"] in sales_names
            )
            if not matched_sales:
                reason = (
                    "同レコード内に「売上」明細なし"
                    if not has_any_sales
                    else "同レコードに別品名の「売上」あり／該当品名の「売上」なし"
                )
                unbilled_list.append(
                    {
                        "納品日": d_row["date_str"],
                        "得意先": customer,
                        "受注番号": order_no,
                        "品名": d_row["full_item"],
                        "部数": d_row["copies"],
                        "納品行金額": d_row["amount_num"],
                        "納品先": d_row["dest_name"],
                        "摘要": d_row["note"],
                        "判定メモ": reason,
                        "詳細URL": detail_url,
                        "_sort_date": d_row["date_obj"] or date.min,
                    }
                )

    unbilled_list.sort(key=lambda x: (x["_sort_date"], x["得意先"], x["受注番号"]), reverse=True)
    return unbilled_list


def generate_summary_excel_bytes(
    customer_rows: list[dict],
    vendor_rows: list[dict],
    dest_rows: list[dict],
    period_str: str,
    closing_label: str,
) -> bytes:
    """
    【タブ2用】外注/仕入・収支集計表を Excel（.xlsx）で出力する。
    """
    wb = openpyxl.Workbook()

    font_title = Font(name="Meiryo UI", size=13, bold=True, color="1E3A8A")
    font_sub = Font(name="Meiryo UI", size=9, bold=True, color="334155")
    font_hdr = Font(name="Meiryo UI", size=9, bold=True, color="FFFFFF")
    font_data = Font(name="Meiryo UI", size=9, bold=False, color="0F172A")
    font_tot = Font(name="Meiryo UI", size=9.5, bold=True, color="1E3A8A")

    fill_hdr = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
    fill_tot = PatternFill(start_color="DBEAFE", end_color="DBEAFE", fill_type="solid")
    thin = Side(border_style="thin", color="CBD5E1")
    med = Side(border_style="medium", color="1E3A8A")

    def write_table_sheet(ws, sheet_title: str, rows: list[dict], col_widths: dict[str, float]):
        ws.title = sheet_title
        ws.views.sheetView[0].showGridLines = True
        for col_l, w in col_widths.items():
            ws.column_dimensions[col_l].width = w

        ws.cell(1, 1, f"{sheet_title}（締日：{closing_label} ／ 期間：{period_str}）").font = font_title
        ws.row_dimensions[1].height = 22
        ws.cell(2, 1, "※金額は税抜集計ベース").font = font_sub
        ws.row_dimensions[2].height = 16

        if not rows:
            ws.cell(4, 1, "該当データがありません。").font = font_data
            return

        headers = list(rows[0].keys())
        hdr_row = 4
        ws.row_dimensions[hdr_row].height = 20
        for c_i, h_name in enumerate(headers, start=1):
            c = ws.cell(hdr_row, c_i, h_name)
            c.font = font_hdr
            c.fill = fill_hdr
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.border = Border(top=med, bottom=med, left=thin, right=thin)

        for r_offset, r_dict in enumerate(rows):
            r_idx = hdr_row + 1 + r_offset
            ws.row_dimensions[r_idx].height = 18
            for c_i, h_name in enumerate(headers, start=1):
                val = r_dict[h_name]
                cell = ws.cell(r_idx, c_i, val)
                cell.font = font_data
                cell.border = Border(top=thin, bottom=thin, left=thin, right=thin)
                if isinstance(val, int) and h_name != "明細件数" and h_name != "件数":
                    cell.number_format = "#,##0"
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                elif isinstance(val, float):
                    cell.number_format = "0.0"
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                elif isinstance(val, int):
                    cell.number_format = "#,##0"
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                else:
                    cell.alignment = Alignment(horizontal="left", vertical="center")

        tot_row = hdr_row + 1 + len(rows)
        ws.row_dimensions[tot_row].height = 20
        for c_i, h_name in enumerate(headers, start=1):
            if c_i == 1:
                val_t = "合計"
            elif h_name == "粗利率(%)":
                tot_sales = sum(int(x.get("売上", 0)) for x in rows)
                tot_gp = sum(int(x.get("粗利", 0)) for x in rows)
                val_t = round((tot_gp / tot_sales) * 100, 1) if tot_sales > 0 else 0.0
            elif all(isinstance(x.get(h_name), (int, float)) for x in rows):
                s_val = sum(x.get(h_name, 0) for x in rows)
                val_t = int(round(s_val)) if isinstance(s_val, float) and h_name != "粗利率(%)" else s_val
            else:
                val_t = ""

            cell = ws.cell(tot_row, c_i, val_t)
            cell.font = font_tot
            cell.fill = fill_tot
            cell.border = Border(top=med, bottom=med, left=thin, right=thin)
            if isinstance(val_t, int):
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif isinstance(val_t, float):
                cell.number_format = "0.0"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left" if c_i == 1 else "center", vertical="center")

    ws1 = wb.active
    write_table_sheet(
        ws1,
        "顧客別収支集計表",
        customer_rows,
        {"A": 30, "B": 14, "C": 14, "D": 14, "E": 15, "F": 14, "G": 12, "H": 10},
    )

    ws2 = wb.create_sheet()
    write_table_sheet(
        ws2,
        "外注仕入先別集計",
        vendor_rows,
        {"A": 28, "B": 14, "C": 14, "D": 15, "E": 10},
    )

    ws3 = wb.create_sheet()
    write_table_sheet(
        ws3,
        "納品先別集計",
        dest_rows,
        {"A": 28, "B": 14, "C": 14, "D": 14, "E": 10},
    )

    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    return out.getvalue()


# ==========================================
# 5. PDF 生成（ReportLab：A4縦 1面 請求書・1得意先＝1請求書）
# ==========================================
def fmt_num_display(val_str):
    num = parse_number(val_str)
    if num is None:
        return clean_val(val_str)
    if isinstance(num, int):
        return f"{num:,}"
    return f"{num:,.2f}".rstrip("0").rstrip(".")


def draw_single_invoice_page(
    c,
    inv_data: dict,
    billing_date_str: str,
    period_str: str,
    bank_info: str,
    remarks: str,
    page_idx: int,
    total_pages: int,
    page_items: list[dict],
    show_subtotal_on_page: bool,
):
    page_w, page_h = A4
    margin_x = 28
    top_y = page_h - 32
    bot_y = 32
    usable_w = page_w - margin_x * 2

    navy = colors.HexColor("#1E3A8A")
    royal_blue = colors.HexColor("#1D4ED8")
    soft_blue_bg = colors.HexColor("#DBEAFE")
    zebra_bg = colors.HexColor("#F8FAFC")
    ink_dark = colors.HexColor("#0F172A")

    c.setFillColor(navy)
    c.setFont(BOLD_FONT_NAME, 18)
    c.drawCentredString(page_w / 2, top_y - 16, "請 求 書")
    c.setStrokeColor(royal_blue)
    c.setLineWidth(1.5)
    c.line(page_w / 2 - 75, top_y - 21, page_w / 2 + 75, top_y - 21)

    c.setFillColor(ink_dark)
    c.setFont(BOLD_FONT_NAME, 8.5)
    c.drawRightString(page_w - margin_x, top_y - 10, f"請求日：{billing_date_str}")
    c.setFont(BOLD_FONT_NAME, 7.5)
    c.drawRightString(page_w - margin_x, top_y - 21, f"Page {page_idx} / {total_pages}")

    c.setFillColor(ink_dark)
    c.setFont(BOLD_FONT_NAME, 13)
    c.drawString(margin_x, top_y - 44, f"{inv_data['customer']} 御中")
    c.setStrokeColor(navy)
    c.setLineWidth(1.1)
    c.line(margin_x, top_y - 48, margin_x + 290, top_y - 48)

    c.setFont(BOLD_FONT_NAME, 8.5)
    c.drawString(margin_x, top_y - 62, "下記の通りご請求いたします。")
    c.setFillColor(navy)
    c.drawString(margin_x, top_y - 75, f"対象期間：{period_str}")

    box_w, box_h = 260, 32
    box_x = margin_x
    box_y = top_y - 114
    c.setFillColor(soft_blue_bg)
    c.rect(box_x, box_y, box_w, box_h, fill=1, stroke=0)
    c.setStrokeColor(navy)
    c.setLineWidth(1.0)
    c.rect(box_x, box_y, box_w, box_h)

    c.setFillColor(navy)
    c.setFont(BOLD_FONT_NAME, 9.0)
    c.drawString(box_x + 10, box_y + 11, "ご請求金額（税込）")
    c.setFont(BOLD_FONT_NAME, 13.5)
    c.drawRightString(box_x + box_w - 10, box_y + 9, f"¥ {inv_data['total']:,}")

    comp_x = page_w - margin_x - 215
    c.setFillColor(navy)
    c.setFont(BOLD_FONT_NAME, 10.5)
    c.drawString(comp_x, top_y - 44, COMPANY_INFO["name"])
    c.setFillColor(ink_dark)
    c.setFont(BOLD_FONT_NAME, 8.0)
    c.drawString(comp_x, top_y - 57, f"{COMPANY_INFO['zip']} {COMPANY_INFO['address']}")
    c.drawString(comp_x, top_y - 69, COMPANY_INFO["tel"])

    table_top = box_y - 14
    hdr_h = 18
    row_h = 21

    col_w = [62, 205, 52, 62, 72, usable_w - (62 + 205 + 52 + 62 + 72)]
    col_x = [margin_x]
    for w in col_w:
        col_x.append(col_x[-1] + w)

    headers = ["日付", "品名", "部数", "単価", "金額", "備考"]
    c.setFillColor(navy)
    c.rect(margin_x, table_top - hdr_h, usable_w, hdr_h, fill=1, stroke=0)
    c.setStrokeColor(navy)
    c.setLineWidth(0.9)
    c.rect(margin_x, table_top - hdr_h, usable_w, hdr_h)

    c.setFillColor(colors.white)
    c.setFont(BOLD_FONT_NAME, 8.0)
    for i, h_txt in enumerate(headers):
        if i > 0:
            c.setStrokeColor(colors.HexColor("#60A5FA"))
            c.line(col_x[i], table_top, col_x[i], table_top - hdr_h)
        c.drawCentredString(col_x[i] + col_w[i] / 2, table_top - hdr_h + 5.5, h_txt)

    curr_y = table_top - hdr_h
    for r_idx in range(ITEMS_PER_PAGE):
        y_bot = curr_y - row_h
        if r_idx % 2 == 1:
            c.setFillColor(zebra_bg)
            c.rect(margin_x, y_bot, usable_w, row_h, fill=1, stroke=0)

        c.setStrokeColor(navy)
        c.setLineWidth(0.6)
        c.rect(margin_x, y_bot, usable_w, row_h)

        c.setStrokeColor(colors.HexColor("#93C5FD"))
        c.setLineWidth(0.4)
        for i in range(1, len(col_w)):
            c.line(col_x[i], curr_y, col_x[i], y_bot)

        if r_idx < len(page_items):
            it = page_items[r_idx]
            c.setFillColor(ink_dark)
            c.setFont(BOLD_FONT_NAME, 7.8)
            c.drawCentredString(col_x[0] + col_w[0] / 2, y_bot + 6.5, it["date"])
            c.drawString(col_x[1] + 4, y_bot + 6.5, it["item_name"][:34])
            c.drawRightString(col_x[2] + col_w[2] - 4, y_bot + 6.5, fmt_num_display(it["copies"]))
            c.drawRightString(col_x[3] + col_w[3] - 4, y_bot + 6.5, fmt_num_display(it["unit_price"]))
            c.setFillColor(navy)
            c.drawRightString(col_x[4] + col_w[4] - 4, y_bot + 6.5, f"{it['amount_num']:,}")
            c.setFillColor(ink_dark)
            c.setFont(BOLD_FONT_NAME, 7.3)
            c.drawString(col_x[5] + 4, y_bot + 6.5, it["note"][:22])

        curr_y = y_bot

    sum_top = curr_y - 8
    sum_row_h = 18
    sum_box_w = 240
    sum_box_x = margin_x + usable_w - sum_box_w

    sum_rows = [
        ("税抜き合計", f"¥ {inv_data['subtotal']:,}" if show_subtotal_on_page else "（次頁へ続く）"),
        ("消費税（10%・四捨五入）", f"¥ {inv_data['tax']:,}" if show_subtotal_on_page else "—"),
        ("請求金額（税込）", f"¥ {inv_data['total']:,}" if show_subtotal_on_page else "—"),
    ]

    for idx_s, (label_s, val_s) in enumerate(sum_rows):
        sy_bot = sum_top - (idx_s + 1) * sum_row_h
        is_grand = idx_s == 2
        if is_grand:
            c.setFillColor(soft_blue_bg)
            c.rect(sum_box_x, sy_bot, sum_box_w, sum_row_h, fill=1, stroke=0)

        c.setStrokeColor(navy)
        c.setLineWidth(0.9 if is_grand else 0.6)
        c.rect(sum_box_x, sy_bot, sum_box_w, sum_row_h)
        c.line(sum_box_x + 125, sy_bot + sum_row_h, sum_box_x + 125, sy_bot)

        c.setFillColor(navy if is_grand else ink_dark)
        c.setFont(BOLD_FONT_NAME, 8.2 if is_grand else 7.8)
        c.drawString(sum_box_x + 6, sy_bot + 5.5, label_s)
        c.setFont(BOLD_FONT_NAME, 9.5 if is_grand else 8.2)
        c.drawRightString(sum_box_x + sum_box_w - 6, sy_bot + 5.5, val_s)

    left_sec_w = usable_w - sum_box_w - 10
    left_top = sum_top
    left_h = sum_row_h * 3
    left_bot = left_top - left_h

    c.setStrokeColor(navy)
    c.setLineWidth(0.7)
    c.rect(margin_x, left_bot, left_sec_w, left_h)

    c.setFillColor(navy)
    c.setFont(BOLD_FONT_NAME, 7.5)
    c.drawString(margin_x + 6, left_top - 11, "【振込先】")
    c.setFillColor(ink_dark)
    c.setFont(BOLD_FONT_NAME, 7.2)
    c.drawString(margin_x + 8, left_top - 22, bank_info[:62])

    c.setFillColor(navy)
    c.setFont(BOLD_FONT_NAME, 7.5)
    c.drawString(margin_x + 6, left_top - 34, "【備考】")
    c.setFillColor(ink_dark)
    c.setFont(BOLD_FONT_NAME, 7.2)
    rem_lines = remarks.splitlines() or [""]
    for idx_r, r_line in enumerate(rem_lines[:2]):
        c.drawString(margin_x + 8, left_top - 44 - idx_r * 8.5, r_line[:62])

    _ = bot_y


def generate_invoices_pdf_bytes(
    invoices_list: list[dict],
    billing_date_str: str,
    period_str: str,
    bank_info: str,
    remarks: str,
) -> bytes:
    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=A4)

    for inv in invoices_list:
        items = inv["items"]
        chunks = [items[i : i + ITEMS_PER_PAGE] for i in range(0, len(items), ITEMS_PER_PAGE)] or [[]]
        total_pages = len(chunks)
        for p_idx, chunk in enumerate(chunks, start=1):
            draw_single_invoice_page(
                c=c,
                inv_data=inv,
                billing_date_str=billing_date_str,
                period_str=period_str,
                bank_info=bank_info,
                remarks=remarks,
                page_idx=p_idx,
                total_pages=total_pages,
                page_items=chunk,
                show_subtotal_on_page=(p_idx == total_pages),
            )
            c.showPage()

    c.save()
    buf.seek(0)
    return buf.getvalue()


# ==========================================
# 6. Excel 生成（OpenPyXL：A4縦 1面 請求書・1得意先＝1請求書）
# ==========================================
def build_excel_invoice_block(
    ws,
    start_row: int,
    inv_data: dict,
    billing_date_str: str,
    period_str: str,
    bank_info: str,
    remarks: str,
    page_idx: int,
    total_pages: int,
    page_items: list[dict],
    show_subtotal_on_page: bool,
) -> int:
    font_title = Font(name="Meiryo UI", size=16, bold=True, color="1E3A8A")
    font_bold = Font(name="Meiryo UI", size=9, bold=True, color="1E3A8A")
    font_reg = Font(name="Meiryo UI", size=8.5, bold=True, color="0F172A")
    font_small = Font(name="Meiryo UI", size=7.8, bold=True, color="0F172A")
    font_total = Font(name="Meiryo UI", size=10.5, bold=True, color="1E3A8A")
    font_hdr_w = Font(name="Meiryo UI", size=8, bold=True, color="FFFFFF")

    fill_hdr = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
    fill_soft = PatternFill(start_color="DBEAFE", end_color="DBEAFE", fill_type="solid")
    fill_zebra = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")

    thin = Side(border_style="thin", color="60A5FA")
    med = Side(border_style="medium", color="1E3A8A")

    def set_cell_safe(r_i, c_i, val=None, font=None, fill=None, border=None, alignment=None, num_format=None):
        cell = ws.cell(row=r_i, column=c_i)
        if val is not None and not isinstance(cell, MergedCell):
            cell.value = val
        if font is not None:
            cell.font = font
        if fill is not None:
            cell.fill = fill
        if border is not None:
            cell.border = border
        if alignment is not None:
            cell.alignment = alignment
        if num_format is not None and not isinstance(cell, MergedCell):
            cell.number_format = num_format
        return cell

    r = start_row
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5)
    set_cell_safe(r, 1, val="請 求 書", font=font_title, alignment=Alignment(horizontal="center", vertical="center"))
    set_cell_safe(r, 6, val=f"請求日：{billing_date_str}", font=font_reg, alignment=Alignment(horizontal="right", vertical="center"))
    ws.row_dimensions[r].height = 24

    r += 1
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
    set_cell_safe(r, 1, val=f"{inv_data['customer']} 御中", font=Font(name="Meiryo UI", size=11.5, bold=True, color="0F172A"))
    for c_i in range(1, 4):
        set_cell_safe(r, c_i, border=Border(bottom=med))

    ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=6)
    set_cell_safe(r, 5, val=COMPANY_INFO["name"], font=font_bold, alignment=Alignment(horizontal="left", vertical="center"))
    ws.row_dimensions[r].height = 20

    r += 1
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
    set_cell_safe(r, 1, val="下記の通りご請求いたします。", font=font_reg)
    ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=6)
    set_cell_safe(r, 5, val=f"{COMPANY_INFO['zip']} {COMPANY_INFO['address']}", font=font_small)
    ws.row_dimensions[r].height = 16

    r += 1
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
    set_cell_safe(r, 1, val=f"対象期間：{period_str}", font=font_bold)
    ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=6)
    set_cell_safe(r, 5, val=f"{COMPANY_INFO['tel']} (Page {page_idx}/{total_pages})", font=font_small)
    ws.row_dimensions[r].height = 16

    r += 1
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=4)
    set_cell_safe(r, 1, val="ご請求金額（税込）", font=font_bold, fill=fill_soft, alignment=Alignment(horizontal="center", vertical="center"))
    set_cell_safe(
        r, 3,
        val=inv_data["total"] if show_subtotal_on_page else None,
        font=font_total,
        fill=fill_soft,
        num_format="¥#,##0",
        alignment=Alignment(horizontal="right", vertical="center"),
    )
    for c_i in range(1, 5):
        set_cell_safe(r, c_i, border=Border(top=med, bottom=med, left=med if c_i == 1 else thin, right=med if c_i == 4 else thin))
    ws.row_dimensions[r].height = 22

    r += 1
    ws.row_dimensions[r].height = 8

    r += 1
    hdr_titles = ["日付", "品名", "部数", "単価", "金額", "備考"]
    for c_i, h_t in enumerate(hdr_titles, start=1):
        set_cell_safe(
            r, c_i,
            val=h_t,
            font=font_hdr_w,
            fill=fill_hdr,
            alignment=Alignment(horizontal="center", vertical="center"),
            border=Border(top=med, bottom=med, left=med if c_i == 1 else thin, right=med if c_i == 6 else thin),
        )
    ws.row_dimensions[r].height = 18

    for idx_row in range(ITEMS_PER_PAGE):
        r += 1
        ws.row_dimensions[r].height = 18
        row_fill = fill_zebra if idx_row % 2 == 1 else None

        for c_i in range(1, 7):
            set_cell_safe(
                r, c_i,
                font=font_reg,
                fill=row_fill,
                border=Border(top=thin, bottom=thin, left=med if c_i == 1 else thin, right=med if c_i == 6 else thin),
            )

        if idx_row < len(page_items):
            it = page_items[idx_row]
            set_cell_safe(r, 1, val=it["date"], alignment=Alignment(horizontal="center", vertical="center"))
            set_cell_safe(r, 2, val=it["item_name"], alignment=Alignment(horizontal="left", vertical="center"))

            for col_idx, key_name in [(3, "copies"), (4, "unit_price")]:
                num_v = parse_number(it[key_name])
                set_cell_safe(
                    r, col_idx,
                    val=num_v if num_v is not None else it[key_name],
                    num_format="#,##0" if isinstance(num_v, (int, float)) else None,
                    alignment=Alignment(horizontal="right", vertical="center"),
                )

            set_cell_safe(r, 5, val=it["amount_num"], num_format="#,##0", alignment=Alignment(horizontal="right", vertical="center"))
            set_cell_safe(r, 6, val=it["note"], font=font_small, alignment=Alignment(horizontal="left", vertical="center"))

    r += 1
    ws.row_dimensions[r].height = 8

    s1 = r + 1
    s2 = s1 + 1
    s3 = s1 + 2
    ws.row_dimensions[s1].height = 18
    ws.row_dimensions[s2].height = 18
    ws.row_dimensions[s3].height = 20

    ws.merge_cells(start_row=s1, start_column=1, end_row=s1, end_column=3)
    ws.merge_cells(start_row=s2, start_column=1, end_row=s3, end_column=3)
    ws.merge_cells(start_row=s1, start_column=4, end_row=s1, end_column=5)
    ws.merge_cells(start_row=s2, start_column=4, end_row=s2, end_column=5)
    ws.merge_cells(start_row=s3, start_column=4, end_row=s3, end_column=5)

    set_cell_safe(s1, 1, val=f"振込先：{bank_info}", font=font_small, alignment=Alignment(horizontal="left", vertical="center", wrap_text=True))
    set_cell_safe(s2, 1, val=f"【備考】{remarks}", font=font_small, alignment=Alignment(horizontal="left", vertical="top", wrap_text=True))

    set_cell_safe(s1, 4, val="税抜き合計", font=font_bold, alignment=Alignment(horizontal="center", vertical="center"))
    set_cell_safe(
        s1, 6,
        val=inv_data["subtotal"] if show_subtotal_on_page else None,
        font=font_reg,
        num_format="¥#,##0",
        alignment=Alignment(horizontal="right", vertical="center"),
    )

    set_cell_safe(s2, 4, val="消費税（10%・四捨五入）", font=font_bold, alignment=Alignment(horizontal="center", vertical="center"))
    set_cell_safe(
        s2, 6,
        val=inv_data["tax"] if show_subtotal_on_page else None,
        font=font_reg,
        num_format="¥#,##0",
        alignment=Alignment(horizontal="right", vertical="center"),
    )

    set_cell_safe(s3, 4, val="請求金額（税込）", font=font_bold, fill=fill_soft, alignment=Alignment(horizontal="center", vertical="center"))
    set_cell_safe(
        s3, 6,
        val=inv_data["total"] if show_subtotal_on_page else None,
        font=font_total,
        fill=fill_soft,
        num_format="¥#,##0",
        alignment=Alignment(horizontal="right", vertical="center"),
    )

    for rr in (s1, s2, s3):
        for cc in range(1, 7):
            set_cell_safe(
                rr, cc,
                border=Border(
                    top=med if rr == s1 else thin,
                    bottom=med if rr == s3 else thin,
                    left=med if cc in (1, 4) else thin,
                    right=med if cc in (3, 6) else thin,
                ),
            )

    return s3


def generate_invoices_excel_bytes(
    invoices_list: list[dict],
    billing_date_str: str,
    period_str: str,
    bank_info: str,
    remarks: str,
) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "請求書"
    ws.views.sheetView[0].showGridLines = True

    col_widths = {
        "A": 13,
        "B": 34,
        "C": 10,
        "D": 12,
        "E": 14,
        "F": 24,
    }
    for col_letter, w in col_widths.items():
        ws.column_dimensions[col_letter].width = w

    page_blocks = []
    for inv in invoices_list:
        items = inv["items"]
        chunks = [items[i : i + ITEMS_PER_PAGE] for i in range(0, len(items), ITEMS_PER_PAGE)] or [[]]
        total_pages = len(chunks)
        for p_idx, chunk in enumerate(chunks, start=1):
            page_blocks.append((inv, chunk, p_idx, total_pages, p_idx == total_pages))

    curr_row = 1
    total_sheets = max(1, len(page_blocks))

    for idx_b, (inv, chunk, p_idx, total_pages, is_last_p) in enumerate(page_blocks):
        end_r = build_excel_invoice_block(
            ws=ws,
            start_row=curr_row,
            inv_data=inv,
            billing_date_str=billing_date_str,
            period_str=period_str,
            bank_info=bank_info,
            remarks=remarks,
            page_idx=p_idx,
            total_pages=total_pages,
            page_items=chunk,
            show_subtotal_on_page=is_last_p,
        )
        if idx_b < len(page_blocks) - 1:
            ws.row_breaks.append(Break(id=end_r))
            curr_row = end_r + 1
        else:
            curr_row = end_r

    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = ws.ORIENTATION_PORTRAIT
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = total_sheets
    ws.print_area = f"A1:F{curr_row}"
    ws.page_margins = PageMargins(left=0.35, right=0.35, top=0.4, bottom=0.4, header=0.1, footer=0.1)

    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    return out.getvalue()


# ==========================================
# 7. メイン UI（タブ1・タブ2・タブ3）
# ==========================================
def main():
    if not check_password():
        return

    st.title("🧾 期間集計 請求書・収支管理システム（APPID: 48）")

    today_d = date.today()
    default_start, default_end = compute_closing_period(today_d.year, today_d.month, 99)

    if "inv_start_date" not in st.session_state:
        st.session_state["inv_start_date"] = default_start
    if "inv_end_date" not in st.session_state:
        st.session_state["inv_end_date"] = default_end

    with st.sidebar:
        st.header("🗓️ 締日グループ・期間指定")
        closing_labels = [lbl for lbl, _ in CLOSING_OPTIONS]
        closing_map = {lbl: code for lbl, code in CLOSING_OPTIONS}
        selected_closing_label = st.selectbox("締日グループ（field-106）", closing_labels, index=0)
        selected_closing_code = closing_map[selected_closing_label]

        col_ym1, col_ym2 = st.columns(2)
        with col_ym1:
            ref_year = st.number_input("対象年", min_value=2020, max_value=2035, value=today_d.year, step=1)
        with col_ym2:
            ref_month = st.number_input("対象月", min_value=1, max_value=12, value=today_d.month, step=1)

        if st.button("📅 締日・対象月から期間を自動セット", use_container_width=True):
            auto_s, auto_e = compute_closing_period(int(ref_year), int(ref_month), selected_closing_code)
            st.session_state["inv_start_date"] = auto_s
            st.session_state["inv_end_date"] = auto_e
            st.rerun()

        start_date_val = st.date_input("集計開始日（field-76_1）", key="inv_start_date")
        end_date_val = st.date_input("集計終了日（field-76_1）", key="inv_end_date")

        buffer_days_val = st.number_input(
            "納期（field-46）検索バッファ（±日）",
            min_value=0,
            max_value=90,
            value=DEFAULT_BUFFER_DAYS,
            step=1,
        )

        if st.button("🔄 データ再取得（キャッシュ更新）", type="primary", use_container_width=True):
            st.cache_data.clear()

        st.divider()
        st.header("📝 請求書設定")
        billing_date_val = st.date_input("請求日", value=today_d)
        billing_date_str = billing_date_val.strftime("%Y年%m月%d日")
        bank_info_input = st.text_input("振込先（暫定）", value=BANK_INFO_PROVISIONAL)
        remarks_input = st.text_area("備考（フリー入力）", height=80, placeholder="自由入力")

    if start_date_val > end_date_val:
        st.error("集計開始日が集計終了日より後になっています。期間を確認してください。")
        return

    try:
        with st.spinner("＠ポケットから期間内の受注・明細データを取得中..."):
            all_records, used_query, hit_limit = fetch_filtered_order_records(
                start_date=start_date_val,
                end_date=end_date_val,
                selected_closing=selected_closing_code,
                buffer_days=int(buffer_days_val),
                max_records=MAX_QUERY_RECORDS,
            )
    except Exception as e:
        st.error(f"データ取得に失敗しました：{e}")
        return

    if hit_limit:
        st.warning(
            f"取得件数が上限（{MAX_QUERY_RECORDS} 件）に達しました。対象期間を短くするか、締日グループ・検索バッファを調整してください。"
        )

    period_str = f"{start_date_val.strftime('%Y/%m/%d')} 〜 {end_date_val.strftime('%Y/%m/%d')}"

    tab1, tab2, tab3 = st.tabs(
        [
            "📄 タブ1：請求書発行",
            "📊 タブ2：外注/仕入・収支集計表",
            "🔍 タブ3：納品済・未請求チェック",
        ]
    )

    # ------------------------------------------
    # タブ1：請求書発行
    # ------------------------------------------
    with tab1:
        invoices_dict = build_customer_invoices(
            records=all_records,
            start_date=start_date_val,
            end_date=end_date_val,
            selected_closing=selected_closing_code,
        )

        if not invoices_dict:
            st.warning(
                f"指定条件（締日: {selected_closing_label} / 期間: {period_str} / 区分: {TARGET_KUBUN_VALUE}）に該当する請求対象データがありません。"
            )
        else:
            customer_names = list(invoices_dict.keys())
            output_mode = st.radio(
                "出力対象",
                ["選択した1得意先のみ", f"この締日グループの全得意先一括（{len(customer_names)} 社）"],
                horizontal=True,
                key="tab1_output_mode",
            )

            selected_customer = st.selectbox("得意先を選択", customer_names, key="tab1_selected_customer")

            if output_mode.startswith("選択した1得意先のみ"):
                target_invoices = [invoices_dict[selected_customer]]
                file_suffix = selected_customer
            else:
                target_invoices = list(invoices_dict.values())
                file_suffix = f"一括_{selected_closing_label}_{start_date_val.strftime('%Y%m%d')}_{end_date_val.strftime('%Y%m%d')}"

            cur_inv = invoices_dict[selected_customer]
            st.subheader(f"📋 請求プレビュー：{selected_customer} 御中")
            st.caption(f"対象期間：{period_str} ／ 下記の通りご請求いたします。")

            m1, m2, m3, m4 = st.columns(4)
            m1.metric("売上明細件数", f"{len(cur_inv['items'])} 件")
            m2.metric("税抜き合計", f"¥ {cur_inv['subtotal']:,}")
            m3.metric("消費税（10%・四捨五入）", f"¥ {cur_inv['tax']:,}")
            m4.metric("請求金額（税込）", f"¥ {cur_inv['total']:,}")

            st.dataframe(
                [
                    {
                        "日付": it["date"],
                        "品名": it["item_name"],
                        "部数": it["copies"],
                        "単価": it["unit_price"],
                        "金額": it["amount_num"],
                        "備考": it["note"],
                    }
                    for it in cur_inv["items"]
                ],
                use_container_width=True,
                hide_index=True,
            )

            st.divider()
            col_pdf, col_xlsx = st.columns(2)
            safe_base = f"請求書_{file_suffix}".replace("/", "_").replace("\\", "_")

            with col_pdf:
                pdf_bytes = generate_invoices_pdf_bytes(
                    invoices_list=target_invoices,
                    billing_date_str=billing_date_str,
                    period_str=period_str,
                    bank_info=bank_info_input,
                    remarks=remarks_input,
                )
                st.download_button(
                    label=f"📕 請求書 PDF をダウンロード（{len(target_invoices)} 社分・A4縦）",
                    data=pdf_bytes,
                    file_name=f"{safe_base}.pdf",
                    mime="application/pdf",
                    use_container_width=True,
                    type="primary",
                )

            with col_xlsx:
                xlsx_bytes = generate_invoices_excel_bytes(
                    invoices_list=target_invoices,
                    billing_date_str=billing_date_str,
                    period_str=period_str,
                    bank_info=bank_info_input,
                    remarks=remarks_input,
                )
                st.download_button(
                    label=f"📗 請求書 Excel をダウンロード（{len(target_invoices)} 社分・A4縦）",
                    data=xlsx_bytes,
                    file_name=f"{safe_base}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                )

    # ------------------------------------------
    # タブ2：外注/仕入・収支集計表
    # ------------------------------------------
    with tab2:
        st.subheader(f"📊 外注/仕入・収支集計表（締日: {selected_closing_label} ／ 期間: {period_str}）")
        st.caption("区分「売上」「外注」「仕入」を対象に、得意先（field-11）別の収支および外注/仕入先（field-76_12）・納品先（field-76_10）を集計します（税抜）。")

        strict_cost_period = st.checkbox(
            f"外注・仕入も集計期間（{period_str}）内の日付（field-76_1）に絞る（外す場合は日付空欄・期間外も集計）",
            value=False,
            key="tab2_strict_cost_period",
        )

        with st.expander("🔧 外注・仕入の切り分け（取得データの区分 field-76_8 と日付状況）", expanded=False):
            kubun_counts: dict[str, int] = {}
            empty_date_cost: dict[str, int] = {}
            out_of_period_cost: dict[str, int] = {}

            for rec in all_records:
                for r_body in _get_subtable_rows(rec):
                    kb = clean_val(r_body.get(TARGET_KUBUN_FIELD, "")) or "（空欄）"
                    kubun_counts[kb] = kubun_counts.get(kb, 0) + 1
                    if OUTSOURCE_KUBUN_VALUE in kb or PURCHASE_KUBUN_VALUE in kb:
                        d_raw = clean_val(r_body.get("field-76_1", ""))
                        d_obj = parse_item_date(d_raw)
                        if d_obj is None:
                            empty_date_cost[kb] = empty_date_cost.get(kb, 0) + 1
                        elif not (start_date_val <= d_obj <= end_date_val):
                            out_of_period_cost[kb] = out_of_period_cost.get(kb, 0) + 1

            st.write("取得レコード内の区分（field-76_8）内訳:", kubun_counts)
            st.write("外注/仕入のうち field-76_1 が空欄の件数:", empty_date_cost)
            st.write(f"外注/仕入のうち field-76_1 が期間外（{period_str}）の件数:", out_of_period_cost)

        customer_rows, vendor_rows, dest_rows = build_profit_loss_summary(
            records=all_records,
            start_date=start_date_val,
            end_date=end_date_val,
            selected_closing=selected_closing_code,
            strict_period_for_cost=strict_cost_period,
        )

        if not customer_rows and not vendor_rows:
            st.warning("指定条件に該当する「売上」「外注」「仕入」の明細データがありません。")
        else:
            tot_sales = sum(r["売上"] for r in customer_rows)
            tot_out = sum(r["外注費"] for r in customer_rows)
            tot_pur = sum(r["仕入高"] for r in customer_rows)
            tot_cost = tot_out + tot_pur
            tot_gp = tot_sales - tot_cost
            tot_margin = round((tot_gp / tot_sales) * 100, 1) if tot_sales > 0 else 0.0

            k1, k2, k3, k4, k5 = st.columns(5)
            k1.metric("合計 売上", f"¥ {tot_sales:,}")
            k2.metric("合計 外注費", f"¥ {tot_out:,}")
            k3.metric("合計 仕入高", f"¥ {tot_pur:,}")
            k4.metric("合計 粗利", f"¥ {tot_gp:,}")
            k5.metric("全体 粗利率", f"{tot_margin:.1f}%")

            st.markdown("#### 1. 顧客別 収支計算表（得意先：field-11）")
            st.dataframe(customer_rows, use_container_width=True, hide_index=True)

            sub_t1, sub_t2 = st.tabs(["外注/仕入先別 集計（field-76_12）", "納品先別 集計（field-76_10）"])
            with sub_t1:
                if vendor_rows:
                    st.dataframe(vendor_rows, use_container_width=True, hide_index=True)
                else:
                    st.info("該当する「外注」「仕入」明細がありません。")
            with sub_t2:
                if dest_rows:
                    st.dataframe(dest_rows, use_container_width=True, hide_index=True)
                else:
                    st.info("該当する納品先明細がありません。")

            sum_xlsx_bytes = generate_summary_excel_bytes(
                customer_rows=customer_rows,
                vendor_rows=vendor_rows,
                dest_rows=dest_rows,
                period_str=period_str,
                closing_label=selected_closing_label,
            )
            sum_fname = f"収支集計表_{selected_closing_label}_{start_date_val.strftime('%Y%m%d')}_{end_date_val.strftime('%Y%m%d')}.xlsx"
            st.download_button(
                label="📗 収支集計表 Excel をダウンロード（顧客別・外注仕入先別・納品先別）",
                data=sum_xlsx_bytes,
                file_name=sum_fname,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                type="primary",
            )

    # ------------------------------------------
    # タブ3：納品済・未請求チェック
    # ------------------------------------------
    with tab3:
        st.subheader("🔍 納品済・未請求チェック")
        st.caption("区分「納品」の明細があるにもかかわらず、同一レコード（および同一品名）に区分「売上」が見当たらない明細を抽出します。")

        filter_by_period_chk = st.checkbox(
            f"集計期間（{period_str}）内の納品日（field-76_1）に絞る",
            value=True,
            key="tab3_period_filter",
        )

        unbilled_rows = build_unbilled_delivery_checks(
            records=all_records,
            start_date=start_date_val,
            end_date=end_date_val,
            selected_closing=selected_closing_code,
            filter_by_period=filter_by_period_chk,
        )

        if not unbilled_rows:
            st.success("納品済にもかかわらず「売上」明細が見つからない要確認データは 0 件です。")
        else:
            u1, u2 = st.columns(2)
            u1.metric("未請求候補 件数", f"{len(unbilled_rows)} 件")
            u2.metric("納品行 金額合計（参考）", f"¥ {sum(r['納品行金額'] for r in unbilled_rows):,}")

            st.dataframe(
                [
                    {
                        "納品日": r["納品日"],
                        "得意先": r["得意先"],
                        "受注番号": r["受注番号"],
                        "品名": r["品名"],
                        "部数": r["部数"],
                        "納品行金額": r["納品行金額"],
                        "納品先": r["納品先"],
                        "摘要": r["摘要"],
                        "判定メモ": r["判定メモ"],
                    }
                    for r in unbilled_rows
                ],
                use_container_width=True,
                hide_index=True,
            )

            links_with_url = [r for r in unbilled_rows if r["詳細URL"]]
            if links_with_url:
                st.markdown("#### ＠ポケット対象レコードリンク")
                for r in links_with_url[:20]:
                    st.markdown(
                        f"- [{r['受注番号'] or 'レコード'}｜{r['得意先']}｜{r['品名']}（{r['納品日']}）]({r['詳細URL']})"
                    )


if __name__ == "__main__":
    main()