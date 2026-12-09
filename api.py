import io
import os
import re
import json
import calendar
import requests
import pandas as pd
from datetime import datetime, timedelta, date
import streamlit as st
import copy
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ReportLab関連（PDF出力用）
from reportlab.lib.pagesizes import A4, landscape
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, PageBreak
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib import colors
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont

# ==========================================
# 0. 定数・日本語フォント（NotoSansJP / NotoSansJP-Bold）の登録関数
# ==========================================
FIXED_PUBLISHER = "株式会社 岩波書店"  # 全角スペース表記（全角・半角スペースを吸収）
NOUKU_OPTIONS = ["すべて", "上急", "上", "中急", "中", "下急", "下"]
INVALID_89_KEYS = {"field-89_5", "field-89_6"}  # 自動計算フィールド除外

EDITABLE_COMPARE_COLS = [
    "納区", "判型", "書名", "刷数", "印刷部数", "受注数量",
    "納品部数", "見本数", "納品実数", "納品総数", "納品日", "見本日",
    "単価", "預在庫", "在庫納品", "摘要", "PL数", "伝票番号"
]

DISPLAY_COLUMN_ORDER = [
    "詳細", "納期", "納区", "受番号", "ISBN", "判型", "書名",
    "刷数", "刷回", "定価", "印刷部数", "受注数量",
    "納品部数", "見本数", "納品実数", "納品総数",
    "納品日", "見本日", "単価", "預在庫", "在庫納品",
    "摘要", "PL数", "伝票番号"
]

def normalize_space(text):
    """全角・半角スペースの揺れを吸収して正規化する"""
    if text is None:
        return ""
    s = str(text).replace("\u3000", " ")
    s = re.sub(r"\s+", " ", s).strip()
    return s

def is_same_publisher(val, target=FIXED_PUBLISHER):
    return normalize_space(val) == normalize_space(target)

def match_isbn_exact(val, query_isbn):
    """ISBNの完全一致判定（空白揺れを正規化）"""
    q = normalize_space(query_isbn)
    if not q:
        return True
    return normalize_space(val) == q

def match_title_partial(val, query_title):
    """書名の部分一致判定（空白揺れを正規化）"""
    q = normalize_space(query_title)
    if not q:
        return True
    return q in normalize_space(val)

def get_current_month_range():
    today = date.today()
    first_day = today.replace(day=1)
    last_day_num = calendar.monthrange(today.year, today.month)[1]
    last_day = today.replace(day=last_day_num)
    return first_day, last_day

def register_jp_fonts():
    regular_paths = [
        "NotoSansJP-Regular.ttf",
        "fonts/NotoSansJP-Regular.ttf",
        "/usr/share/fonts/opentype/noto/NotoSansJP-Regular.ttf",
        "/usr/share/fonts/truetype/noto/NotoSansJP-Regular.ttf",
    ]
    bold_paths = [
        "NotoSansJP-Bold.ttf",
        "fonts/NotoSansJP-Bold.ttf",
        "/usr/share/fonts/opentype/noto/NotoSansJP-Bold.ttf",
        "/usr/share/fonts/truetype/noto/NotoSansJP-Bold.ttf",
    ]

    reg_font = "Helvetica"
    for path in regular_paths:
        if os.path.exists(path):
            try:
                pdfmetrics.registerFont(TTFont("NotoSansJP", path))
                reg_font = "NotoSansJP"
                break
            except Exception:
                pass

    bold_font = reg_font
    for path in bold_paths:
        if os.path.exists(path):
            try:
                pdfmetrics.registerFont(TTFont("NotoSansJP-Bold", path))
                bold_font = "NotoSansJP-Bold"
                break
            except Exception:
                pass

    if reg_font == "NotoSansJP":
        try:
            pdfmetrics.registerFontFamily(
                "NotoSansJP",
                normal="NotoSansJP",
                bold=bold_font,
                italic="NotoSansJP",
                boldItalic=bold_font,
            )
        except Exception:
            pass

    return reg_font, bold_font

JP_FONT, JP_FONT_BOLD = register_jp_fonts()

# ==========================================
# 1. ページ基本設定
# ==========================================
st.set_page_config(page_title="製本・納品管理システム", layout="wide")
st.title("📊 岩波書店様 納品管理帳・専用伝票")

# ==========================================
# 2. Secrets設定
# ==========================================
if "pocket" in st.secrets:
    POCKET_API_KEY = st.secrets["pocket"].get("api_key", "XZtsg3OrDFOh0VayOI83j84Oc3YIzm7oujbI0T08")
    POCKET_BASE_URL = st.secrets["pocket"].get("base_url", "https://app070.at-pocket.com/arkf05_bb")
else:
    POCKET_API_KEY = "XZtsg3OrDFOh0VayOI83j84Oc3YIzm7oujbI0T08"
    POCKET_BASE_URL = "https://app070.at-pocket.com/arkf05_bb"

APP_ID = 34  # @pocket対象アプリID

# ==========================================
# 3. ヘルパー・日付(MM/DD)・APIデータ取得関数
# ==========================================
def parse_date_safe(val):
    if not val or str(val).lower() in ["nan", "none", "nat", ""]:
        return None
    if isinstance(val, datetime):
        return val.date()
    if isinstance(val, date):
        return val
    try:
        return datetime.strptime(str(val)[:10].replace("/", "-"), "%Y-%m-%d").date()
    except ValueError:
        return None

def format_to_mmdd(val):
    """日付・YYYY-MM-DD・MM/DD などを 'MM/DD' 手入力表示用文字列へ変換する"""
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    if isinstance(val, (datetime, date)):
        return val.strftime("%m/%d")
    s = str(val).strip()
    if not s or s.lower() in ["nan", "none", "nat"]:
        return ""
    d = parse_date_safe(s)
    if d is not None:
        return d.strftime("%m/%d")
    m = re.match(r"^(\d{1,2})[/\-／](\d{1,2})$", s)
    if m:
        mm_i, dd_i = int(m.group(1)), int(m.group(2))
        if 1 <= mm_i <= 12 and 1 <= dd_i <= 31:
            return f"{mm_i:02d}/{dd_i:02d}"
    return s

def mmdd_to_date(val, default_year=None):
    """'MM/DD'（または 'YYYY-MM-DD'）手入力文字列を date オブジェクトに変換する"""
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return None
    if isinstance(val, datetime):
        return val.date()
    if isinstance(val, date):
        return val
    s = str(val).strip().replace("／", "/").replace("-", "/")
    if not s or s.lower() in ["nan", "none", "nat"]:
        return None
    if re.match(r"^\d{4}/\d{1,2}/\d{1,2}$", s):
        try:
            parts = [int(x) for x in s.split("/")]
            return date(parts[0], parts[1], parts[2])
        except ValueError:
            return None
    m = re.match(r"^(\d{1,2})/(\d{1,2})$", s)
    if m:
        yr = default_year or date.today().year
        try:
            return date(yr, int(m.group(1)), int(m.group(2)))
        except ValueError:
            return None
    return None

def mmdd_to_api_str(val, default_year=None):
    """'MM/DD' 手入力を DB 保存用の 'YYYY-MM-DD' 文字列に変換する"""
    d = mmdd_to_date(val, default_year=default_year)
    return d.strftime("%Y-%m-%d") if d is not None else ""

def safe_float(val):
    try:
        if val is None or str(val).strip() == "" or str(val).lower() in ["nan", "none"]:
            return 0.0
        return float(str(val).replace(",", ""))
    except ValueError:
        return 0.0

def _norm_cell(val):
    if val is None or pd.isna(val):
        return ""
    s = str(val).strip()
    if s.lower() in ["nan", "none", "nat"]:
        return ""
    return s

def pick_by_priority(sources, priority_keys):
    """priority_keys の順に空でない最初の値を返す"""
    for key in priority_keys:
        val = sources.get(key)
        if val is not None and str(val).strip() != "" and str(val).lower() not in ["nan", "none", "nat"]:
            return val
    return ""

def extract_sub_id(sub_item):
    """サブテーブル要素から既存ID（recordSubId / Id）を取得する"""
    if not isinstance(sub_item, dict):
        return ""
    for key in ["recordSubId", "Id", "id", "subRecordId"]:
        val = sub_item.get(key)
        if val is not None and str(val).strip() != "" and str(val).lower() != "none":
            return str(val).strip()
    rec = sub_item.get("record")
    if isinstance(rec, dict):
        for key in ["recordSubId", "Id", "id"]:
            val = rec.get(key)
            if val is not None and str(val).strip() != "" and str(val).lower() != "none":
                return str(val).strip()
    return ""

def has_existing_sub_values(rec_88, rec_89):
    """サブテーブルにすでに意味のある値が入っているか判定する"""
    check_keys_88 = ["field-88_2", "field-88_4", "field-88_8", "field-88_15"]
    check_keys_89 = ["field-89_2", "field-89_3", "field-89_4", "field-89_12", "field-89_13"]
    if isinstance(rec_88, dict):
        for k in check_keys_88:
            v = rec_88.get(k)
            if v is not None and str(v).strip() not in ["", "None", "nan", "0", "0.0"]:
                return True
    if isinstance(rec_89, dict):
        for k in check_keys_89:
            v = rec_89.get(k)
            if v is not None and str(v).strip() not in ["", "None", "nan", "0", "0.0"]:
                return True
    return False

def build_updated_sub_item(orig_sub_list, sub_i, extracted_sub_id, updated_fields, drop_keys=None):
    """既存サブテーブルID（recordSubId / Id）を保持したまま、指定フィールドを更新した要素を返す"""
    if isinstance(orig_sub_list, list) and 0 <= sub_i < len(orig_sub_list) and isinstance(orig_sub_list[sub_i], dict):
        item = copy.deepcopy(orig_sub_list[sub_i])
    else:
        item = {}

    rec = item.get("record")
    if not isinstance(rec, dict):
        rec = {}

    if drop_keys:
        for dk in drop_keys:
            rec.pop(dk, None)

    sub_id = extracted_sub_id or extract_sub_id(item)
    if sub_id:
        if "recordSubId" in item:
            item["recordSubId"] = sub_id
        elif "Id" in item:
            item["Id"] = sub_id
        else:
            item["recordSubId"] = sub_id

    for k, v in updated_fields.items():
        rec[k] = v

    item["record"] = rec
    return item

def fetch_pocket_records(
    start_date=None,
    end_date=None,
    target_order_no=None,
    target_publisher=FIXED_PUBLISHER,
    target_nouku=None,
    target_isbn=None,
    target_title=None,
    date_field="field-52",
):
    url = f"{POCKET_BASE_URL}/api/apps/{APP_ID}/records"
    headers = {"X-At-Pocket-API-Key": POCKET_API_KEY, "Accept": "application/json"}

    query_parts = []
    if target_order_no:
        query_parts.append(f'field-2 = "{target_order_no}"')
    else:
        if start_date and end_date and date_field in ["field-1", "field-52"]:
            start_str = start_date.strftime("%Y-%m-%d")
            end_str = end_date.strftime("%Y-%m-%d")
            query_parts.append(f'{date_field} >= "{start_str}" and {date_field} <= "{end_str}"')
        if target_publisher:
            norm_pub = normalize_space(target_publisher)
            search_word = norm_pub.split(" ")[-1] if " " in norm_pub else norm_pub
            query_parts.append(f'field-8 like "{search_word}"')
        if target_nouku and target_nouku != "すべて":
            query_parts.append(f'field-102 = "{target_nouku}"')
        norm_isbn = normalize_space(target_isbn)
        if norm_isbn:
            query_parts.append(f'field-93 = "{norm_isbn}"')
        norm_title = normalize_space(target_title)
        if norm_title:
            query_parts.append(f'field-13 like "{norm_title}"')

    query_str = " and ".join(query_parts)

    parsed_records = []
    limit = 500
    offset = 0

    try:
        while True:
            params = {"limit": limit, "offset": offset}
            if query_str:
                params["query"] = query_str

            response = requests.get(url, headers=headers, params=params, timeout=20)

            if response.status_code != 200:
                st.error(f"❌ APIエラー (ステータスコード {response.status_code}): query={query_str} / {response.text}")
                break

            result = response.json()
            raw_items = result.get("records", result.get("Data", result.get("Records", [])))
            if not isinstance(raw_items, list) or len(raw_items) == 0:
                break

            for item in raw_items:
                if not isinstance(item, dict):
                    continue
                rec_body = item.get("record", {})
                if not isinstance(rec_body, dict):
                    rec_body = {}

                merged_body = {**item, **rec_body}
                merged_body["_recordId"] = str(
                    item.get("Id", item.get("recordId", item.get("ResultId", rec_body.get("Id", ""))))
                )

                if not target_order_no and start_date and end_date and date_field in ["field-1", "field-52"]:
                    d_val = parse_date_safe(merged_body.get(date_field))
                    if d_val is None or not (start_date <= d_val <= end_date):
                        continue

                if target_publisher and not is_same_publisher(merged_body.get("field-8", ""), target_publisher):
                    continue

                if target_nouku and target_nouku != "すべて":
                    if str(merged_body.get("field-102", "")).strip() != target_nouku:
                        continue

                if not match_isbn_exact(merged_body.get("field-93", ""), target_isbn):
                    continue

                if not match_title_partial(merged_body.get("field-13", ""), target_title):
                    continue

                parsed_records.append(merged_body)

            if len(raw_items) < limit:
                break
            offset += limit

        return parsed_records

    except Exception as e:
        st.error(f"🚨 通信例外エラー: {e}")

    return []

# ==========================================
# フラットデータ（明細行展開）の構築・差分検知
# ==========================================
def build_flat_data(records):
    flat = []
    for record_idx, r in enumerate(records):
        record_id = str(r.get("_recordId", ""))
        pocket_url = f"{POCKET_BASE_URL}/apps/{APP_ID}/records/{record_id}/edit" if record_id and record_id != "None" else ""

        h_ord_no = str(r.get("field-2", ""))
        h_ord_date = format_to_mmdd(r.get("field-1"))
        h_due_date = format_to_mmdd(r.get("field-52"))
        h_nouku = str(r.get("field-102", ""))
        h_pub = str(r.get("field-8", ""))
        h_title = str(r.get("field-13", ""))
        h_format = str(r.get("field-23", ""))
        h_isbn = str(r.get("field-93", ""))

        h_print_qty = str(r.get("field-3", ""))
        h_qty = str(r.get("field-4", ""))
        h_tanka = str(r.get("field-5", ""))
        h_price = str(r.get("field-20", ""))
        h_shusu = str(r.get("field-28", ""))
        h_shukai = str(r.get("field-96", ""))
        h_deposit = str(r.get("field-81", ""))
        h_mihon_date_parent = r.get("field-54", "")  # ①親データ 見本日

        if h_nouku.lower() in ["nan", "none", ""]:
            h_nouku = ""
        if h_tanka.lower() in ["nan", "none", ""]:
            h_tanka = "0"
        if h_shusu.lower() in ["nan", "none", ""]:
            h_shusu = ""
        if h_shukai.lower() in ["nan", "none", ""]:
            h_shukai = ""

        sub_90 = r.get("field-90", [])
        sub_88 = r.get("field-88", [])
        sub_89 = r.get("field-89", [])

        max_len = max(
            len(sub_90) if isinstance(sub_90, list) else 0,
            len(sub_88) if isinstance(sub_88, list) else 0,
            len(sub_89) if isinstance(sub_89, list) else 0,
            1
        )

        for i in range(max_len):
            item_90 = sub_90[i] if isinstance(sub_90, list) and len(sub_90) > i else {}
            sub_id_90 = extract_sub_id(item_90)
            rec_90 = item_90.get("record", item_90) if isinstance(item_90, dict) else {}

            item_88 = sub_88[i] if isinstance(sub_88, list) and len(sub_88) > i else {}
            sub_id_88 = extract_sub_id(item_88)
            rec_88 = item_88.get("record", item_88) if isinstance(item_88, dict) else {}

            item_89 = sub_89[i] if isinstance(sub_89, list) and len(sub_89) > i else {}
            sub_id_89 = extract_sub_id(item_89)
            rec_89 = item_89.get("record", item_89) if isinstance(item_89, dict) else {}

            existing_sub_flag = has_existing_sub_values(rec_88, rec_89)

            # 見本日取得優先順位: ② field-88_15 -> ① field-54
            mihon_date_raw = pick_by_priority(
                {
                    "field-88_15": rec_88.get("field-88_15") if isinstance(rec_88, dict) else "",
                    "field-54": h_mihon_date_parent,
                },
                ["field-88_15", "field-54"]
            )

            # 見本数取得優先順位: ② field-88_8 -> ③ field-89_12
            m_raw = pick_by_priority(
                {
                    "field-88_8": rec_88.get("field-88_8") if isinstance(rec_88, dict) else "",
                    "field-89_12": rec_89.get("field-89_12") if isinstance(rec_89, dict) else "",
                },
                ["field-88_8", "field-89_12"]
            )
            m_qty_val = int(safe_float(m_raw))

            # 納品部数（② field-88_4 納品予定値）
            nouhin_busu_str = str(rec_88.get("field-88_4", "") if isinstance(rec_88, dict) else "")
            if nouhin_busu_str.lower() in ["nan", "none"]:
                nouhin_busu_str = ""

            # 納品実数（③ field-89_13）と請求数量／納品総数（③ field-89_3 = 実数 + 見本数）
            raw_89_13 = rec_89.get("field-89_13") if isinstance(rec_89, dict) else None
            raw_89_3 = rec_89.get("field-89_3") if isinstance(rec_89, dict) else None
            if raw_89_13 is not None and str(raw_89_13).strip() not in ["", "None", "nan"]:
                jitsusu_int = int(safe_float(raw_89_13))
            elif raw_89_3 is not None and str(raw_89_3).strip() not in ["", "None", "nan"]:
                jitsusu_int = max(0, int(safe_float(raw_89_3)) - m_qty_val)
            else:
                jitsusu_int = 0

            total_delivered = int(jitsusu_int + m_qty_val)

            haisha_val = str(rec_88.get("field-88_10", "") if isinstance(rec_88, dict) else "")
            if not haisha_val or haisha_val.lower() in ["nan", "none", ""]:
                haisha_val = ""

            flat.append({
                "詳細": pocket_url,
                "_record_idx": record_idx,
                "_sub_idx": i,
                "_id_90": sub_id_90,
                "_id_88": sub_id_88,
                "_id_89": sub_id_89,
                "_has_existing_sub": existing_sub_flag,
                "受注日": h_ord_date,
                "納期": h_due_date,
                "納区": h_nouku,
                "受番号": h_ord_no,
                "ISBN": h_isbn,
                "判型": h_format,
                "書名": h_title,
                "刷数": h_shusu,
                "刷回": h_shukai,
                "定価": h_price,
                "印刷部数": h_print_qty,
                "受注数量": h_qty,
                "納品部数": nouhin_busu_str,
                "見本数": str(m_qty_val if m_raw is not None and str(m_raw).strip() != "" else 0),
                "納品実数": jitsusu_int,
                "納品総数": total_delivered,
                "予定日": format_to_mmdd(rec_90.get("field-90_8") if isinstance(rec_90, dict) else None),
                "入品日": format_to_mmdd(rec_90.get("field-90_10") if isinstance(rec_90, dict) else None),
                "納品日": format_to_mmdd(rec_88.get("field-88_2") if isinstance(rec_88, dict) else None),
                "見本日": format_to_mmdd(mihon_date_raw),
                "単価": h_tanka,
                "預在庫": h_deposit,
                "在庫納品": bool(rec_88.get("field-88_6", False) if isinstance(rec_88, dict) else False),
                "摘要": str(rec_88.get("field-88_5", "") if isinstance(rec_88, dict) else ""),
                "PL数": str(rec_88.get("field-88_7", "") if isinstance(rec_88, dict) else ""),
                "伝票番号": str(rec_88.get("field-88_9", "") if isinstance(rec_88, dict) else ""),
                "配車区分": haisha_val,
                "出版社名": h_pub,
            })
    return flat

def sync_total_delivered(df):
    """画面上の 納品実数 + 見本数 から 納品総数（請求数量）を自動算出して反映する"""
    if df is None or df.empty:
        return df
    out = df.copy()
    for idx, row in out.iterrows():
        jitsusu_val = int(safe_float(row.get("納品実数", 0)))
        mihon_val = int(safe_float(row.get("見本数", 0)))
        out.at[idx, "納品実数"] = jitsusu_val
        out.at[idx, "納品総数"] = jitsusu_val + mihon_val
    return out

def get_changed_rows_df(edited_df, base_df):
    """初期基準データ(base_df)と比較し、変更があった行だけを含むDataFrameを返す"""
    if edited_df is None or edited_df.empty:
        return pd.DataFrame()
    if base_df is None or base_df.empty:
        return edited_df.copy()

    base_lookup = {}
    for _, brow in base_df.iterrows():
        key = (int(brow["_record_idx"]), int(brow["_sub_idx"]))
        base_lookup[key] = brow

    changed_indices = []
    for idx, row in edited_df.iterrows():
        key = (int(row["_record_idx"]), int(row["_sub_idx"]))
        brow = base_lookup.get(key)
        if brow is None:
            changed_indices.append(idx)
            continue

        row_changed = False
        for col in EDITABLE_COMPARE_COLS:
            if col in row and col in brow:
                if _norm_cell(row[col]) != _norm_cell(brow[col]):
                    row_changed = True
                    break
        if row_changed:
            changed_indices.append(idx)

    if not changed_indices:
        return pd.DataFrame()
    return edited_df.loc[changed_indices].copy()

# ==========================================
# 4. 初期データロード
# ==========================================
def reload_initial_data(
    start_date=None,
    end_date=None,
    target_nouku="すべて",
    target_isbn=None,
    target_title=None,
    date_field="field-52",
):
    if start_date is None or end_date is None:
        start_date, end_date = get_current_month_range()
    records = fetch_pocket_records(
        start_date=start_date,
        end_date=end_date,
        target_publisher=FIXED_PUBLISHER,
        target_nouku=target_nouku,
        target_isbn=target_isbn,
        target_title=target_title,
        date_field=date_field,
    )
    st.session_state["api_records"] = records
    base_df = pd.DataFrame(build_flat_data(records))
    st.session_state["base_flat_df"] = base_df

if "api_records" not in st.session_state:
    reload_initial_data()

api_records = st.session_state.get("api_records", [])
df_flat = pd.DataFrame(build_flat_data(api_records))
if "base_flat_df" not in st.session_state:
    st.session_state["base_flat_df"] = df_flat.copy()

# ==========================================
# 5. タブ構成の定義
# ==========================================
tab1, tab2 = st.tabs([
    "📋 タブ1: 納品管理帳作成準備", 
    "📦 タブ2: 納品管理帳/専用伝票発行"
])

# ==========================================
# 共通の保存処理ヘルパー関数（①親・②納品・③請求へ同時書き戻し）
# ==========================================
def save_group_to_pocket(group_df, original_rec, record_id):
    update_url = f"{POCKET_BASE_URL}/api/apps/{APP_ID}/records/{record_id}"
    calc_df = sync_total_delivered(group_df)
    first_row = calc_df.iloc[0]

    # 見本日（① field-54 にも書き込み）
    mihon_date_str = mmdd_to_api_str(first_row.get("見本日", ""))
    tanka_str = str(first_row.get("単価", "")).strip()
    parent_title_str = str(first_row.get("書名", original_rec.get("field-13", "")) or "")

    record_payload = {
        "field-1": mmdd_to_api_str(first_row.get("受注日", "")),
        "field-2": str(first_row.get("受番号", "")),
        "field-3": str(first_row.get("印刷部数", "")),
        "field-4": str(first_row.get("受注数量", "")),
        "field-5": tanka_str,  # ①親データ 単価
        "field-20": str(first_row.get("定価", "")),
        "field-23": str(first_row.get("判型", "")),
        "field-28": str(first_row.get("刷数", "")),
        "field-54": mihon_date_str,  # ①親データ 見本日
        "field-81": str(first_row.get("預在庫", "")),
        "field-93": str(first_row.get("ISBN", "")),
        "field-102": str(first_row.get("納区", "") or ""),
    }

    # サブテーブル field-90（既存サブテーブルIDを保持して更新）
    orig_sub_90 = original_rec.get("field-90", [])
    sub90_list = []
    for _, row in calc_df.iterrows():
        sub_i = int(row["_sub_idx"])
        sub_id_90 = str(row.get("_id_90", "") or "")
        sub90_list.append(
            build_updated_sub_item(
                orig_sub_90,
                sub_i,
                sub_id_90,
                {
                    "field-90_8": mmdd_to_api_str(row.get("予定日", "")),
                    "field-90_10": mmdd_to_api_str(row.get("入品日", "")),
                }
            )
        )
    record_payload["field-90"] = sub90_list

    # サブテーブル field-88（②納品書データ：既存サブテーブルIDを保持して更新）
    orig_sub_88 = original_rec.get("field-88", [])
    sub88_list = []
    for _, row in calc_df.iterrows():
        sub_i = int(row["_sub_idx"])
        sub_id_88 = str(row.get("_id_88", "") or "")
        h_val = row.get("配車区分", "")
        haisha_clean = "" if (pd.isna(h_val) or str(h_val).lower() in ["nan", "none", ""]) else str(h_val)
        m_date_row_str = mmdd_to_api_str(row.get("見本日", ""))

        sub88_list.append(
            build_updated_sub_item(
                orig_sub_88,
                sub_i,
                sub_id_88,
                {
                    "field-88_2": mmdd_to_api_str(row.get("納品日", "")),
                    "field-88_4": str(row.get("納品部数", "")),
                    "field-88_5": str(row.get("摘要", "")),
                    "field-88_6": bool(row.get("在庫納品", False)),
                    "field-88_7": str(row.get("PL数", "")),
                    "field-88_8": str(row.get("見本数", "")),      # ②見本数量
                    "field-88_9": str(row.get("伝票番号", "")),
                    "field-88_10": haisha_clean,
                    "field-88_15": m_date_row_str,               # ②見本日
                }
            )
        )
    record_payload["field-88"] = sub88_list

    # サブテーブル field-89（③請求書データ：品名 field-89_2 / 実数 field-89_13 / 請求数量 field-89_3）
    orig_sub_89 = original_rec.get("field-89", [])
    sub89_list = []
    for _, row in calc_df.iterrows():
        sub_i = int(row["_sub_idx"])
        sub_id_89 = str(row.get("_id_89", "") or "")
        jitsusu_val = int(row.get("納品実数", 0))
        mihon_val = int(safe_float(row.get("見本数", 0)))
        seikyu_qty = int(jitsusu_val + mihon_val)
        row_tanka = str(row.get("単価", tanka_str)).strip()
        row_hinmei = str(row.get("書名", parent_title_str) or parent_title_str)

        sub89_list.append(
            build_updated_sub_item(
                orig_sub_89,
                sub_i,
                sub_id_89,
                {
                    "field-89_2": row_hinmei,               # ③品名（書き戻し）
                    "field-89_13": str(jitsusu_val),        # ③実数
                    "field-89_3": str(seikyu_qty),          # ③請求数量（実数+見本数）
                    "field-89_4": row_tanka,                # ③単価
                    "field-89_12": str(mihon_val),          # ③見本数量
                },
                drop_keys=INVALID_89_KEYS,
            )
        )
    record_payload["field-89"] = sub89_list

    payload = {"apiVersion": 1.1, "record": record_payload}
    headers = {
        "X-At-Pocket-API-Key": POCKET_API_KEY,
        "Accept": "application/json",
        "Content-Type": "application/json"
    }

    try:
        res = requests.put(update_url, headers=headers, json=payload, timeout=15)
        return res.status_code in [200, 204], res.text
    except Exception as ex:
        return False, str(ex)

# ==========================================
# 帳票バイト生成関数（納品管理帳 PDF / Excel 1クリック出力用）
# ==========================================
def build_schedule_pdf_bytes(df_flat_target, target_mmdd_str, target_date_str):
    buffer_sch = io.BytesIO()
    doc_sch = SimpleDocTemplate(
        buffer_sch,
        pagesize=landscape(A4),
        rightMargin=8*mm,
        leftMargin=8*mm,
        topMargin=14*mm,
        bottomMargin=14*mm
    )
    story_sch = []

    styles = getSampleStyleSheet()
    title_style = ParagraphStyle('JpTitle', parent=styles['Heading1'], fontName=JP_FONT_BOLD, fontSize=14, leading=18, alignment=1)
    header_cell_style = ParagraphStyle('JpHeaderBold', parent=styles['Normal'], fontName=JP_FONT_BOLD, fontSize=7.0, leading=8.5, alignment=1)
    cell_bold_left = ParagraphStyle('JpCellBL', parent=styles['Normal'], fontName=JP_FONT_BOLD, fontSize=8.5, leading=11, alignment=0)
    cell_bold_center = ParagraphStyle('JpCellBC', parent=styles['Normal'], fontName=JP_FONT_BOLD, fontSize=8.5, leading=11, alignment=1)
    cell_bold_right = ParagraphStyle('JpCellBR', parent=styles['Normal'], fontName=JP_FONT_BOLD, fontSize=8.5, leading=11, alignment=2)
    footer_left_style = ParagraphStyle('FooterLeft', parent=styles['Normal'], fontName=JP_FONT_BOLD, fontSize=8.0, leading=10.5, alignment=0)

    story_sch.append(Paragraph(f"納品管理帳 【納品日: {target_mmdd_str}（{target_date_str}）】", title_style))
    story_sch.append(Spacer(1, 4*mm))

    # 納品日の次に「見本日」を追加し、「単価」は帳票に残す（全17列）
    header_labels = [
        "納品日", "見本日", "判型", "ISBN", "書名", "印回", "定価",
        "印刷部数", "納品部数", "納品実績", "見本", "総部数",
        "単価", "預り在庫", "売上", "納品金額", "在庫金額"
    ]

    groups = list(df_flat_target.groupby(["出版社名", "配車区分"]))
    for idx, ((pub, vehicle), group) in enumerate(groups):
        header_row = [Paragraph(h, header_cell_style) for h in header_labels]
        table_data = [header_row]

        sum_print_qty = 0
        sum_delivery_qty = 0
        sum_actual_qty = 0
        sum_total_qty = 0
        sum_uriage = 0

        row_count = 0
        for _, row in group.iterrows():
            row_count += 1
            n_qty = safe_float(row.get("納品部数", 0))
            m_qty = safe_float(row.get("見本数", 0))
            actual_qty = int(safe_float(row.get("納品実数", n_qty)))
            tanka = safe_float(row.get("単価", 0))
            total_qty = int(actual_qty + m_qty)
            uriage = int(total_qty * tanka)

            sum_print_qty += safe_float(row.get("印刷部数", 0))
            sum_delivery_qty += n_qty
            sum_actual_qty += actual_qty
            sum_total_qty += total_qty
            sum_uriage += uriage

            shusu_val = str(row.get("刷数", ""))
            shukai_val = str(row.get("刷回", ""))
            inkai_str = f"{shusu_val}-{shukai_val}" if (shusu_val or shukai_val) else ""
            n_date_str = format_to_mmdd(row.get("納品日", ""))
            m_date_str = format_to_mmdd(row.get("見本日", ""))

            table_data.append([
                Paragraph(n_date_str, cell_bold_center),
                Paragraph(m_date_str, cell_bold_center),
                Paragraph(str(row.get('判型', '')), cell_bold_center),
                Paragraph(str(row.get('ISBN', '')), cell_bold_center),
                Paragraph(str(row.get('書名', '')), cell_bold_left),
                Paragraph(inkai_str, cell_bold_center),
                Paragraph(str(row.get('定価', '')), cell_bold_right),
                Paragraph(str(row.get('印刷部数', '')), cell_bold_right),
                Paragraph(str(row.get('納品部数', '')), cell_bold_right),
                Paragraph(str(actual_qty), cell_bold_right),
                Paragraph(str(row.get('見本数', '')), cell_bold_right),
                Paragraph(str(total_qty), cell_bold_right),
                Paragraph(str(row.get('単価', '')), cell_bold_right),
                Paragraph(str(row.get('預在庫', '')), cell_bold_right),
                Paragraph(f"{uriage:,}", cell_bold_right),
                Paragraph(f"{uriage:,}", cell_bold_right),
                Paragraph("0", cell_bold_right),
            ])

        while row_count < 20:
            row_count += 1
            table_data.append([Paragraph("", cell_bold_left) for _ in range(17)])

        footer_row = [
            Paragraph("合計", cell_bold_center),
            Paragraph("", cell_bold_left),
            Paragraph("", cell_bold_left),
            Paragraph("", cell_bold_left),
            Paragraph("", cell_bold_left),
            Paragraph("", cell_bold_left),
            Paragraph("", cell_bold_left),
            Paragraph(f"{sum_print_qty:,.0f}", cell_bold_right),
            Paragraph(f"{sum_delivery_qty:,.0f}", cell_bold_right),
            Paragraph(f"{sum_actual_qty:,.0f}", cell_bold_right),
            Paragraph("", cell_bold_left),
            Paragraph(f"{sum_total_qty:,.0f}", cell_bold_right),
            Paragraph("", cell_bold_left),
            Paragraph("", cell_bold_left),
            Paragraph(f"{sum_uriage:,.0f}", cell_bold_right),
            Paragraph(f"{sum_uriage:,.0f}", cell_bold_right),
            Paragraph("", cell_bold_left),
        ]
        table_data.append(footer_row)

        col_widths = [
            16*mm, 16*mm, 11*mm, 15*mm, 41*mm, 13*mm, 11.5*mm,
            16.5*mm, 16.5*mm, 16.5*mm, 11.5*mm, 15*mm, 12.5*mm,
            16.5*mm, 15.5*mm, 16.5*mm, 16.5*mm
        ]
        row_heights = [7.5*mm] + [6.5*mm] * (len(table_data) - 1)

        schedule_table = Table(table_data, colWidths=col_widths, rowHeights=row_heights)
        schedule_table.setStyle(TableStyle([
            ('GRID', (0,0), (-1,-1), 0.5, colors.grey),
            ('BACKGROUND', (0,0), (-1,0), colors.lightgrey),
            ('BACKGROUND', (0,-1), (-1,-1), colors.whitesmoke),
            ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
            ('TOPPADDING', (0,0), (-1,-1), 0.5),
            ('BOTTOMPADDING', (0,0), (-1,-1), 0.5),
        ]))

        story_sch.append(schedule_table)
        story_sch.append(Spacer(1, 1.5*mm))
        story_sch.append(Paragraph("(株)中永製本所", footer_left_style))
        story_sch.append(Spacer(1, 3*mm))

        if idx < len(groups) - 1:
            story_sch.append(PageBreak())

    doc_sch.build(story_sch)
    return buffer_sch.getvalue()

def build_schedule_xlsx_bytes(df_flat_target, target_mmdd_str, target_date_str):
    wb = openpyxl.Workbook()
    default_ws = wb.active
    wb.remove(default_ws)

    groups = list(df_flat_target.groupby(["出版社名", "配車区分"]))

    thin_border = Border(
        left=Side(style='thin', color='888888'),
        right=Side(style='thin', color='888888'),
        top=Side(style='thin', color='888888'),
        bottom=Side(style='thin', color='888888')
    )
    header_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    footer_fill = PatternFill(start_color="EDEDED", end_color="EDEDED", fill_type="solid")

    font_title = Font(name="Meiryo", size=14, bold=True, color="1F4E78")
    font_sub = Font(name="Meiryo", size=9.5, bold=True, color="222222")
    font_header = Font(name="Meiryo", size=9.0, bold=True, color="1F4E78")
    font_cell = Font(name="Meiryo", size=9.5, bold=True)
    font_footer = Font(name="Meiryo", size=9.5, bold=True)
    font_corp = Font(name="Meiryo", size=8.5, bold=True, color="444444")

    align_center = Alignment(horizontal="center", vertical="center", wrap_text=False)
    align_right = Alignment(horizontal="right", vertical="center", wrap_text=False)
    align_left = Alignment(horizontal="left", vertical="center", wrap_text=False)

    for (pub, vehicle), group in groups:
        v_label = vehicle if vehicle else "指定なし"
        sheet_name = f"{pub}_{v_label}"
        sheet_name = "".join(c for c in sheet_name if c not in ['\\', '/', '?', '*', '[', ':', ']'])[:31]
        ws = wb.create_sheet(title=sheet_name)
        ws.views.sheetView[0].showGridLines = True
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0

        ws.cell(row=1, column=1, value=f"納品管理帳 【納品日: {target_mmdd_str}（{target_date_str}）】").font = font_title
        ws.row_dimensions[1].height = 25
        ws.cell(row=2, column=1, value=f"出版社: {pub}  /  配車区分: {v_label}").font = font_sub
        ws.row_dimensions[2].height = 19

        # 納品日の次に「見本日」を追加し、「単価」は帳票に残す（全17列）
        headers = [
            "納品日", "見本日", "判型", "ISBN", "書名", "印回", "定価",
            "印刷部数", "納品部数", "納品実績", "見本", "総部数",
            "単価", "預り在庫", "売上", "納品金額", "在庫金額"
        ]
        header_row_idx = 4
        ws.row_dimensions[header_row_idx].height = 23
        for col_idx, h_text in enumerate(headers, start=1):
            cell = ws.cell(row=header_row_idx, column=col_idx, value=h_text)
            cell.font = font_header
            cell.fill = header_fill
            cell.border = thin_border
            cell.alignment = align_center

        ws.freeze_panes = "A5"

        current_row = 5
        sum_print_qty = 0
        sum_delivery_qty = 0
        sum_actual_qty = 0
        sum_total_qty = 0
        sum_uriage = 0

        row_count = 0
        for _, row in group.iterrows():
            row_count += 1
            n_qty = safe_float(row.get("納品部数", 0))
            m_qty = safe_float(row.get("見本数", 0))
            actual_qty = int(safe_float(row.get("納品実数", n_qty)))
            tanka = safe_float(row.get("単価", 0))
            total_qty = int(actual_qty + m_qty)
            uriage = int(total_qty * tanka)

            sum_print_qty += safe_float(row.get("印刷部数", 0))
            sum_delivery_qty += n_qty
            sum_actual_qty += actual_qty
            sum_total_qty += total_qty
            sum_uriage += uriage

            shusu_val = str(row.get("刷数", ""))
            shukai_val = str(row.get("刷回", ""))
            inkai_str = f"{shusu_val}-{shukai_val}" if (shusu_val or shukai_val) else ""
            n_date_str = format_to_mmdd(row.get("納品日", ""))
            m_date_str = format_to_mmdd(row.get("見本日", ""))

            row_data = [
                n_date_str,
                m_date_str,
                row.get("判型", ""),
                row.get("ISBN", ""),
                row.get("書名", ""),
                inkai_str,
                safe_float(row.get("定価", 0)),
                safe_float(row.get("印刷部数", 0)),
                n_qty,
                actual_qty,
                m_qty,
                total_qty,
                tanka,
                safe_float(row.get("預在庫", 0)),
                uriage,
                uriage,
                0
            ]

            for col_idx, val in enumerate(row_data, start=1):
                cell = ws.cell(row=current_row, column=col_idx, value=val)
                cell.font = font_cell
                cell.border = thin_border
                if col_idx in [1, 2, 3, 4, 6]:
                    cell.alignment = align_center
                elif col_idx == 5:
                    cell.alignment = align_left
                elif col_idx in [7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17]:
                    cell.alignment = align_right
                    cell.number_format = '#,##0'
            ws.row_dimensions[current_row].height = 20
            current_row += 1

        while row_count < 20:
            row_count += 1
            for col_idx in range(1, 18):
                cell = ws.cell(row=current_row, column=col_idx, value="")
                cell.border = thin_border
            ws.row_dimensions[current_row].height = 20
            current_row += 1

        footer_data = [
            "合計", "", "", "", "", "", "",
            sum_print_qty,
            sum_delivery_qty,
            sum_actual_qty,
            "",
            sum_total_qty,
            "",
            "",
            sum_uriage,
            sum_uriage,
            ""
        ]
        ws.row_dimensions[current_row].height = 22
        for col_idx, val in enumerate(footer_data, start=1):
            cell = ws.cell(row=current_row, column=col_idx, value=val)
            cell.font = font_footer
            cell.fill = footer_fill
            cell.border = thin_border
            if col_idx == 1:
                cell.alignment = align_center
            elif col_idx in [8, 9, 10, 12, 15, 16]:
                cell.alignment = align_right
                cell.number_format = '#,##0'
            else:
                cell.alignment = align_center

        current_row += 2
        ws.cell(row=current_row, column=1, value="(株)中永製本所").font = font_corp

        col_widths_list = [13, 13, 10, 17, 36, 12, 11, 15, 15, 15, 11, 13, 11, 15, 15, 15, 15]
        for i, w in enumerate(col_widths_list, start=1):
            ws.column_dimensions[get_column_letter(i)].width = w

    excel_buffer = io.BytesIO()
    wb.save(excel_buffer)
    return excel_buffer.getvalue()

# ==========================================
# タブ1：納品管理帳準備
# ==========================================
with tab1:
    st.header("📋 納品管理帳準備")
    
    with st.expander("🔍 検索条件の変更・絞り込み", expanded=True):
        search_date_type = st.radio(
            "📅 期間検索の基準を選択",
            ["納期（field-52）", "受注日（field-1）"],
            index=0,
            horizontal=True
        )
        target_date_field = "field-52" if "納期" in search_date_type else "field-1"

        default_start_date, default_end_date = get_current_month_range()

        col_s1, col_s2, col_s3, col_s4, col_s5 = st.columns([1.2, 1.2, 1.2, 1.5, 1.3])
        with col_s1:
            t1_s_str = st.text_input("期間（開始）月/日", value=format_to_mmdd(default_start_date), placeholder="12/01", key="t1_s")
        with col_s2:
            t1_e_str = st.text_input("期間（終了）月/日", value=format_to_mmdd(default_end_date), placeholder="12/31", key="t1_e")
        with col_s3:
            selected_nouku = st.selectbox("📦 納区（field-102）", options=NOUKU_OPTIONS, index=0, key="nouku_sel")
        with col_s4:
            st.text_input("📖 対象出版社（固定）", value=FIXED_PUBLISHER, disabled=True, key="pub_ord")
        with col_s5:
            st.markdown("<br>", unsafe_allow_html=True)
            only_nyuhin = st.checkbox("💡 入品日ありのみ", value=False)

        col_f1, col_f2 = st.columns([1.5, 2.5])
        with col_f1:
            search_isbn = st.text_input("🔢 ISBN検索（完全一致）", value="", placeholder="例: 9784000...", key="search_isbn_input")
        with col_f2:
            search_title = st.text_input("📚 書名検索（部分一致）", value="", placeholder="書名の一部を入力", key="search_title_input")

        t1_start = mmdd_to_date(t1_s_str) or default_start_date
        t1_end = mmdd_to_date(t1_e_str) or default_end_date
        
        if st.button("🔄 検索実行", type="primary", key="btn_s1"):
            with st.spinner("@ポケットからデータを取得中..."):
                reload_initial_data(
                    start_date=t1_start,
                    end_date=t1_end,
                    target_nouku=selected_nouku,
                    target_isbn=search_isbn,
                    target_title=search_title,
                    date_field=target_date_field,
                )
            st.rerun()

    df_flat_filtered = df_flat.copy()
    if not df_flat_filtered.empty:
        df_flat_filtered = df_flat_filtered[df_flat_filtered["出版社名"].apply(lambda v: is_same_publisher(v, FIXED_PUBLISHER))]
        if selected_nouku != "すべて":
            df_flat_filtered = df_flat_filtered[df_flat_filtered["納区"] == selected_nouku]
        if normalize_space(search_isbn):
            df_flat_filtered = df_flat_filtered[df_flat_filtered["ISBN"].apply(lambda v: match_isbn_exact(v, search_isbn))]
        if normalize_space(search_title):
            df_flat_filtered = df_flat_filtered[df_flat_filtered["書名"].apply(lambda v: match_title_partial(v, search_title))]
        if only_nyuhin:
            df_flat_filtered = df_flat_filtered[df_flat_filtered["入品日"].astype(str).str.strip() != ""]

    if not df_flat_filtered.empty:
        existing_sub_count = int(df_flat_filtered["_has_existing_sub"].sum()) if "_has_existing_sub" in df_flat_filtered.columns else 0
        if existing_sub_count > 0:
            st.warning(f"⚠️ サブテーブル（field-88 / field-89）に既存データが入っている行が **{existing_sub_count} 行** あります。保存時はサブテーブルID（recordSubId / Id）を保持して更新します。")

        save_clicked_t1 = st.button("💾 変更があった行だけをDBへ自動上書き保存する", type="primary", key="btn_save_changed_t1")

        st.markdown(
            """
            <style>
            [data-testid="stDataFrame"] {
                font-size: 11px;
            }
            [data-testid="stDataFrame"] th,
            [data-testid="stDataFrame"] td {
                padding-left: 2px !important;
                padding-right: 2px !important;
            }
            </style>
            """,
            unsafe_allow_html=True,
        )

        # 画面上でも納品実数＋見本数から納品総数を即座に計算して表示
        df_t1_display_input = sync_total_delivered(df_flat_filtered)

        edited_flat_df = st.data_editor(
            df_t1_display_input,
            num_rows="fixed",
            key="grid_flat_main",
            use_container_width=False,
            height=1200,
            column_order=DISPLAY_COLUMN_ORDER,
            column_config={
                "詳細": st.column_config.LinkColumn("詳細", display_text="開", width=36),
                "_record_idx": None, "_sub_idx": None, "_id_90": None, "_id_88": None, "_id_89": None,
                "_has_existing_sub": None,
                "受注日": None, "予定日": None, "入品日": None, "配車区分": None, "出版社名": None,
                "納期": st.column_config.TextColumn("納期", disabled=True, width=42),
                "納区": st.column_config.SelectboxColumn("納区", options=["", "上急", "上", "中急", "中", "下急", "下"], width=38),
                "受番号": st.column_config.TextColumn("受番", disabled=True, width=42),
                "ISBN": st.column_config.TextColumn("ISBN", disabled=True, width=44),
                "判型": st.column_config.TextColumn("判型", width=36),
                "書名": st.column_config.TextColumn("書名", disabled=True, width=105),
                "刷数": st.column_config.TextColumn("刷数", width=34),
                "刷回": st.column_config.TextColumn("刷回", disabled=True, width=34),
                "定価": st.column_config.TextColumn("定価", disabled=True, width=38),
                "印刷部数": st.column_config.TextColumn("印部", width=40),
                "受注数量": st.column_config.TextColumn("受数", width=40),
                "納品部数": st.column_config.TextColumn("納部", width=40),
                "見本数": st.column_config.TextColumn("見数", width=36),
                "納品実数": st.column_config.NumberColumn("納実", format="%d", width=40),
                "納品総数": st.column_config.NumberColumn("納総", format="%d", disabled=True, width=40),
                "納品日": st.column_config.TextColumn("納日", width=42),
                "見本日": st.column_config.TextColumn("見日", width=42),
                "単価": st.column_config.TextColumn("単価", width=38),
                "預在庫": st.column_config.TextColumn("預在", width=38),
                "在庫納品": st.column_config.CheckboxColumn("在納", disabled=True, width=34),
                "摘要": st.column_config.TextColumn("摘要", width=44),
                "PL数": st.column_config.TextColumn("PL", width=34),
                "伝票番号": st.column_config.TextColumn("伝番", width=42),
            }
        )

        st.session_state["latest_t1_df"] = sync_total_delivered(edited_flat_df)

        if save_clicked_t1:
            recalc_df = sync_total_delivered(edited_flat_df)
            changed_rows = get_changed_rows_df(recalc_df, st.session_state.get("base_flat_df"))
            if changed_rows.empty:
                st.info("ℹ️ 変更が検知された行はありません。")
            else:
                changed_rec_indices = sorted(changed_rows["_record_idx"].astype(int).unique())
                target_save_df = recalc_df[recalc_df["_record_idx"].astype(int).isin(changed_rec_indices)]
                
                success_count = 0
                for r_idx, group_df in target_save_df.groupby("_record_idx"):
                    r_idx = int(r_idx)
                    original_rec = api_records[r_idx]
                    record_id = original_rec.get("_recordId")
                    if not record_id:
                        continue
                    
                    success, err_msg = save_group_to_pocket(group_df, original_rec, record_id)
                    if success:
                        success_count += 1
                    else:
                        st.error(f"❌ 書き戻しエラー (ID: {record_id}): {err_msg}")
                
                if success_count > 0:
                    st.success(f"✅ 変更があった {len(changed_rows)} 行（{success_count} 件のレコード）を上書き保存しました！")
                    reload_initial_data(
                        start_date=t1_start,
                        end_date=t1_end,
                        target_nouku=selected_nouku,
                        target_isbn=search_isbn,
                        target_title=search_title,
                        date_field=target_date_field,
                    )
                    st.rerun()
    else:
        st.session_state["latest_t1_df"] = pd.DataFrame()
        st.info("ℹ️ 表示するデータがありません。")

# ==========================================
# タブ2：納品日一致抽出 → 納品管理帳（PDF/Excel）＆ 専用伝票
# ==========================================
with tab2:
    st.header("📦 納品管理帳・専用伝票出力")

    source_t1_df = st.session_state.get("latest_t1_df", df_flat)

    col_t2_1, col_t2_2 = st.columns(2)
    with col_t2_1:
        t2_date_input_str = st.text_input(
            "納品管理帳対象の納品日を指定 月/日",
            value=format_to_mmdd(date.today()),
            placeholder="12/02",
            key="target_nouhin_date_mmdd"
        )
    with col_t2_2:
        auto_copy_delivery = st.checkbox("💡 納品日が空の行へ指定の納品日を自動セットする", value=False)

    target_nouhin_date = mmdd_to_date(t2_date_input_str) or date.today()
    target_mmdd_str = format_to_mmdd(target_nouhin_date)
    target_date_str = target_nouhin_date.strftime("%Y-%m-%d")

    if source_t1_df is not None and not source_t1_df.empty:
        df_t2_base = source_t1_df[
            source_t1_df["出版社名"].apply(lambda v: is_same_publisher(v, FIXED_PUBLISHER))
        ].copy()
        if auto_copy_delivery:
            for idx, row in df_t2_base.iterrows():
                if format_to_mmdd(row.get("納品日", "")) == "":
                    df_t2_base.at[idx, "納品日"] = target_mmdd_str

        df_t2_raw = df_t2_base[
            df_t2_base["納品日"].apply(lambda v: format_to_mmdd(v) == target_mmdd_str)
        ].copy()
    else:
        df_t2_raw = pd.DataFrame()

    if not df_t2_raw.empty:
        st.success(f"✨ 納品日【 {target_mmdd_str} 】に一致する明細データが **{len(df_t2_raw)} 件** 抽出されました（納品管理帳・専用伝票の対象データ）。")

        df_t2_display_input = sync_total_delivered(df_t2_raw)

        edited_t2_df = st.data_editor(
            df_t2_display_input,
            num_rows="fixed",
            key="grid_t2_edit",
            use_container_width=True,
            column_config={
                "詳細": st.column_config.LinkColumn("詳細", display_text="開く"),
                "_record_idx": None, "_sub_idx": None, "_id_90": None, "_id_88": None, "_id_89": None,
                "_has_existing_sub": None,
                "受番号": st.column_config.TextColumn("受番号", disabled=True),
                "受注日": st.column_config.TextColumn("受注日", disabled=True),
                "納期": st.column_config.TextColumn("納期", disabled=True),
                "納区": st.column_config.SelectboxColumn("納区", options=["", "上急", "上", "中急", "中", "下急", "下"]),
                "出版社名": st.column_config.TextColumn("出版社名", disabled=True),
                "書名": st.column_config.TextColumn("書名", disabled=True),
                "判型": st.column_config.TextColumn("判型"),
                "ISBN": st.column_config.TextColumn("ISBN", disabled=True),
                "印刷部数": st.column_config.TextColumn("印刷部数"),
                "受注数量": st.column_config.TextColumn("受注数量"),
                "定価": st.column_config.TextColumn("定価", disabled=True),
                "予定日": st.column_config.TextColumn("予定日"),
                "入品日": st.column_config.TextColumn("入品日"),
                "納品日": st.column_config.TextColumn("納品日"),
                "見本日": st.column_config.TextColumn("見本日"),
                "刷数": st.column_config.TextColumn("刷数"),
                "刷回": st.column_config.TextColumn("刷回", disabled=True),
                "預在庫": st.column_config.TextColumn("預在庫"),
                "納品部数": st.column_config.TextColumn("納品部数"),
                "見本数": st.column_config.TextColumn("見本数"),
                "納品実数": st.column_config.NumberColumn("納品実数", format="%d"),
                "納品総数": st.column_config.NumberColumn("納品総数", disabled=True, format="%d"),
                "在庫納品": st.column_config.CheckboxColumn("在庫納品", disabled=True),
                "PL数": st.column_config.TextColumn("PL数"),
                "単価": st.column_config.TextColumn("単価"),
                "配車区分": st.column_config.SelectboxColumn("配車区分", options=["", "A便", "B便", "C便", "自社便", "宅配便"]),
                "摘要": st.column_config.TextColumn("摘要"),
                "伝票番号": st.column_config.TextColumn("伝票番号"),
            }
        )

        if st.button("💾 変更があった行だけをDBへ自動上書き保存する", type="primary", key="btn_save_changed_t2"):
            recalc_t2 = sync_total_delivered(edited_t2_df)
            changed_t2 = get_changed_rows_df(recalc_t2, st.session_state.get("base_flat_df"))
            if changed_t2.empty:
                st.info("ℹ️ 変更が検知された行はありません。")
            else:
                changed_rec_t2 = sorted(changed_t2["_record_idx"].astype(int).unique())
                target_save_t2 = recalc_t2[recalc_t2["_record_idx"].astype(int).isin(changed_rec_t2)]
                
                success_count = 0
                for r_idx, group_df in target_save_t2.groupby("_record_idx"):
                    r_idx = int(r_idx)
                    original_rec = api_records[r_idx]
                    record_id = original_rec.get("_recordId")
                    if not record_id:
                        continue
                    
                    success, err_msg = save_group_to_pocket(group_df, original_rec, record_id)
                    if success:
                        success_count += 1
                    else:
                        st.error(f"❌ タブ2書き戻しエラー (ID: {record_id}): {err_msg}")
                
                if success_count > 0:
                    st.success(f"✅ 変更があった {len(changed_t2)} 行（{success_count} 件のレコード）をDBへ正常に書き戻しました！")
                    reload_initial_data(
                        start_date=t1_start,
                        end_date=t1_end,
                        target_nouku=selected_nouku,
                        target_isbn=search_isbn,
                        target_title=search_title,
                        date_field=target_date_field,
                    )
                    st.rerun()

        df_t2_flat = sync_total_delivered(edited_t2_df)

        st.divider()
        st.subheader("🖨️ 納品管理帳（PDF / Excel）＆ 専用伝票 出力")
        
        output_format = st.radio("納品管理帳の出力形式を選択してください", ["PDFで出力する", "Excel (.xlsx) で出力する"], horizontal=True, key="out_fmt_select")
        
        col_out1, col_out2 = st.columns(2)
        
        with col_out1:
            cache_key = f"{target_date_str}_{len(df_t2_flat)}_{df_t2_flat.to_json(force_ascii=False)}"
            if st.session_state.get("sch_cache_key") != cache_key:
                st.session_state["sch_cache_key"] = cache_key
                st.session_state["sch_pdf_bytes"] = build_schedule_pdf_bytes(df_t2_flat, target_mmdd_str, target_date_str)
                st.session_state["sch_xlsx_bytes"] = build_schedule_xlsx_bytes(df_t2_flat, target_mmdd_str, target_date_str)

            if output_format == "PDFで出力する":
                st.download_button(
                    label="📥 納品管理帳PDFを出力 [A4横 / 1クリック]",
                    data=st.session_state["sch_pdf_bytes"],
                    file_name=f"納品管理帳_{target_date_str}.pdf",
                    mime="application/pdf",
                    key="dl_sch_pdf_1click"
                )
            else:
                st.download_button(
                    label="📥 納品管理帳Excelを出力 [.xlsx / 1クリック]",
                    data=st.session_state["sch_xlsx_bytes"],
                    file_name=f"納品管理帳_{target_date_str}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key="dl_sch_xlsx_1click"
                )

        with col_out2:
            st.markdown("##### 🖨️ 専用伝票出力（182×130mm・0mm基準・8pt）")
            print_mode = st.radio(
                "印刷モードを選択してください（182×130mm・倍率100%で印刷）", 
                ["【本番用】182×130mm 座標固定・枠線なし（単票差し込み）", "【テスト用】182×130mm 座標固定・赤枠グリッド付き（普通紙テスト用）"], 
                horizontal=False, 
                key="slip_print_mode"
            )

            col_adj1, col_adj2 = st.columns(2)
            with col_adj1:
                slip_offset_x = st.number_input(
                    "↔ 左右位置微調整 (mm) [+で右 / -で左]",
                    value=4.0,
                    step=0.5,
                    format="%.1f",
                    key="slip_offset_x_mm"
                )
            with col_adj2:
                slip_offset_y = st.number_input(
                    "↕ 上下位置微調整 (mm) [+で下 / -で上]",
                    value=-1.0,
                    step=0.5,
                    format="%.1f",
                    key="slip_offset_y_mm"
                )
            
            if st.button("🚀 【専用伝票】PDFを生成する", type="primary", key="btn_generate_slips"):
                grouped = df_t2_flat.groupby(["出版社名", "配車区分"])
                
                for (pub, vehicle), group in grouped:
                    max_slip_no = 0
                    for r in df_flat.to_dict(orient="records"):
                        if is_same_publisher(r["出版社名"], pub) and r["配車区分"] == vehicle:
                            s_no = str(r["伝票番号"])
                            if s_no.isdigit():
                                max_slip_no = max(max_slip_no, int(s_no))
                    
                    current_no = max(1, max_slip_no + 1)
                    
                    for idx, row in group.iterrows():
                        if not str(row["伝票番号"]).isdigit():
                            df_t2_flat.at[idx, "伝票番号"] = str(current_no)
                
                for r_idx, group_df in df_t2_flat.groupby("_record_idx"):
                    r_idx = int(r_idx)
                    original_rec = api_records[r_idx]
                    record_id = original_rec.get("_recordId")
                    if not record_id:
                        continue
                    save_group_to_pocket(group_df, original_rec, record_id)

                st.success("🔒 番号死守ガード適用 ＆ DB自動保存完了")
                
                is_test_mode = "テスト用" in print_mode
                buffer_slip = io.BytesIO()

                # 用紙サイズ: 182mm × 130mm（0mmベース + 微調整オフセット）
                # 左余白: 10mm、右余白: 7mm（明細テーブル幅 165mm + 余白 17mm = 182mm）
                # 納品日ヘッダー上端: 用紙上から 28.0mm（用紙左端 0mm 基準）
                # 明細1行目開始位置: 用紙上から 42.0mm（28.0mm + 6.5mm[日付行高] + 7.5mm[間隔] = 42.0mm）
                SLIP_PAGE_SIZE = (182 * mm, 130 * mm)
                LEFT_MARGIN_MM = 10.0
                RIGHT_MARGIN_MM = 7.0
                DATE_TOP_MM = 27.0
                DATE_ROW_H_MM = 6.5
                DETAIL_TOP_MM = 42.0
                GAP_BEFORE_DETAIL_MM = max(0.0, DETAIL_TOP_MM - (DATE_TOP_MM + DATE_ROW_H_MM))

                doc_slip = SimpleDocTemplate(
                    buffer_slip,
                    pagesize=SLIP_PAGE_SIZE,
                    leftMargin=(LEFT_MARGIN_MM + slip_offset_x) * mm,
                    rightMargin=RIGHT_MARGIN_MM * mm,
                    topMargin=(DATE_TOP_MM + slip_offset_y) * mm,
                    bottomMargin=0 * mm,
                )
                story_slip = []
                
                styles = getSampleStyleSheet()
                slip_cell_style = ParagraphStyle(
                    'SlipCellCustom',
                    parent=styles['Normal'],
                    fontName=JP_FONT_BOLD,
                    fontSize=8.0,
                    leading=10.0,
                )
                slip_cell_right = ParagraphStyle(
                    'SlipCellCustomR',
                    parent=slip_cell_style,
                    alignment=2,
                )
                date_cell_center = ParagraphStyle(
                    'SlipDateCenter',
                    parent=styles['Normal'],
                    fontName=JP_FONT_BOLD,
                    fontSize=8.0,
                    leading=10.0,
                    alignment=1,
                )

                year_str = f"{target_nouhin_date.year:04d}"
                month_str = f"{target_nouhin_date.month:02d}"
                day_str = f"{target_nouhin_date.day:02d}"

                # 日付エリア（用紙左端 0mm 基準なので、左余白 LEFT_MARGIN_MM を差し引いた幅で配置）:
                # 0〜135mm: 135 - 10 = 125mm
                # 年: 135〜145mm (幅10mm), 空白: 145〜150mm (幅5mm),
                # 月: 150〜155mm (幅5mm),  空白: 155〜165mm (幅10mm),
                # 日: 165〜170mm (幅5mm)
                date_col_widths = [
                    (135.0 - LEFT_MARGIN_MM) * mm,
                    10 * mm,
                    5 * mm,
                    5 * mm,
                    10 * mm,
                    5 * mm,
                ]
                
                for (pub, vehicle), group in df_t2_flat.groupby(["出版社名", "配車区分"]):
                    items = group.to_dict(orient="records")
                    
                    CHUNK_SIZE = 6
                    for i in range(0, len(items), CHUNK_SIZE):
                        chunk = items[i:i + CHUNK_SIZE]

                        # 上部：納品日（上から28mm、数値のみ・中央揃え）
                        date_row = [[
                            Paragraph("", slip_cell_style),
                            Paragraph(year_str, date_cell_center),
                            Paragraph("", slip_cell_style),
                            Paragraph(month_str, date_cell_center),
                            Paragraph("", slip_cell_style),
                            Paragraph(day_str, date_cell_center),
                        ]]
                        date_table = Table(date_row, colWidths=date_col_widths, rowHeights=[DATE_ROW_H_MM * mm])
                        date_style_list = [
                            ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
                            ('TOPPADDING', (0, 0), (-1, -1), 0.5),
                            ('BOTTOMPADDING', (0, 0), (-1, -1), 0.5),
                            ('LEFTPADDING', (0, 0), (-1, -1), 0),
                            ('RIGHTPADDING', (0, 0), (-1, -1), 0),
                        ]
                        if is_test_mode:
                            # 年(col 1), 月(col 3), 日(col 5) の3枠に赤枠を表示
                            date_style_list.append(('BOX', (1, 0), (1, 0), 1, colors.red))
                            date_style_list.append(('BOX', (3, 0), (3, 0), 1, colors.red))
                            date_style_list.append(('BOX', (5, 0), (5, 0), 1, colors.red))
                        date_table.setStyle(TableStyle(date_style_list))
                        story_slip.append(date_table)

                        if GAP_BEFORE_DETAIL_MM > 0:
                            story_slip.append(Spacer(1, GAP_BEFORE_DETAIL_MM * mm))

                        # 下部：明細6行×9列（上から42mm開始、左余白10mm、列幅[16,60,16,11,16,15,8,16,9]mm）
                        page_rows = []
                        for item in chunk:
                            isbn_val = item.get('ISBN', '')
                            format_val = item.get('判型', '')
                            col1_text = f"{isbn_val}<br/>{format_val}"
                            title_val = item.get('書名', '')
                            
                            row_cells = [
                                Paragraph(col1_text, slip_cell_style),                 
                                Paragraph(str(title_val), slip_cell_style),             
                                Paragraph(str(item.get('定価', '')), slip_cell_right),  
                                Paragraph(str(item.get('刷数', '')), slip_cell_right),  
                                Paragraph("", slip_cell_style),                         
                                Paragraph(str(item.get('納品部数', '')), slip_cell_right),
                                Paragraph(str(item.get('PL数', '')), slip_cell_right),  
                                Paragraph("", slip_cell_style),                         
                                Paragraph(str(item.get('見本数', '')), slip_cell_right),  
                            ]
                            page_rows.append(row_cells)
                        
                        while len(page_rows) < 6:
                            empty_row = [Paragraph("", slip_cell_style) for _ in range(9)]
                            page_rows.append(empty_row)
                        
                        col_widths = [16 * mm, 60 * mm, 16 * mm, 11 * mm, 16 * mm, 15 * mm, 8 * mm, 16 * mm, 9 * mm]
                        
                        slip_table = Table(page_rows, colWidths=col_widths, rowHeights=[10 * mm] * 6)
                        table_style_list = [
                            ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
                            ('TOPPADDING', (0, 0), (-1, -1), 1),
                            ('BOTTOMPADDING', (0, 0), (-1, -1), 1),
                            ('LEFTPADDING', (0, 0), (-1, -1), 2),
                            ('RIGHTPADDING', (0, 0), (-1, -1), 2),
                        ]
                        if is_test_mode:
                            table_style_list.append(('BOX', (0, 0), (-1, -1), 1, colors.red)) 
                            table_style_list.append(('INNERGRID', (0, 0), (-1, -1), 0.25, colors.lightgrey))
                        
                        slip_table.setStyle(TableStyle(table_style_list))
                        story_slip.append(slip_table)
                        story_slip.append(PageBreak())
                
                doc_slip.build(story_slip)
                buffer_slip.seek(0)
                
                label_name = (
                    f"📥 専用伝票PDFをダウンロード [182×130mm テスト枠あり / X:{slip_offset_x:.1f}mm, Y:{slip_offset_y:.1f}mm]"
                    if is_test_mode
                    else f"📥 専用伝票PDFをダウンロード [182×130mm 本番枠なし / X:{slip_offset_x:.1f}mm, Y:{slip_offset_y:.1f}mm]"
                )
                st.download_button(
                    label=label_name,
                    data=buffer_slip,
                    file_name=f"納品専用伝票_{target_date_str}.pdf",
                    mime="application/pdf",
                    key="dl_slip_pdf"
                )
    else:
        st.info(f"ℹ️ タブ1の明細に、納品日【 {target_mmdd_str} 】と一致するデータはありません。")