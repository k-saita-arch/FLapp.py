import streamlit as st
import pandas as pd
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import datetime
import calendar
import io
import random
import gspread
from lunardate import LunarDate

# ==========================================
# 設定：スプレッドシートID
# ==========================================
SPREADSHEET_ID = "1CIQ2DPWS3r1dStBrxdEGPXdeb_sdcFyWaXHWeJGmGek"
CONFIRMED_SHEET_NAME = "確定シフト"

# ページ設定
st.set_page_config(page_title="シフト自動作成・労務管理システム", layout="wide")

# ==========================================
# Googleスプレッドシート読み込み・書き込み処理
# ==========================================
@st.cache_resource
def get_spreadsheet():
    creds_dict = dict(st.secrets["gcp_service_account"])
    client = gspread.service_account_from_dict(creds_dict)
    return client.open_by_key(SPREADSHEET_ID)

def load_branch_names():
    try:
        sh = get_spreadsheet()
        return [ws.title for ws in sh.worksheets() if ws.title != CONFIRMED_SHEET_NAME]
    except Exception as e:
        st.error(f"スプレッドシートの接続に失敗しました。Secrets設定と共有権限を確認してください。\n詳細: {e}")
        return []

def load_dropdown_options(sheet_name, columns):
    """スプレッドシートのデータ入力規則（プルダウン）を読み取って列ごとの選択肢辞書を返す"""
    dropdowns = {}
    try:
        sh = get_spreadsheet()
        # シートのグリッドデータ（入力規則のみ）を取得
        meta = sh.fetch_sheet_metadata({
            "ranges": [f"'{sheet_name}'!A1:Z100"],
            "fields": "sheets.data.rowData.values(dataValidation,formattedValue)"
        })
        sheets_data = meta.get("sheets", [])
        if not sheets_data:
            return dropdowns
        row_data = sheets_data[0].get("data", [{}])[0].get("rowData", [])
        if len(row_data) < 2:
            return dropdowns

        # 1行目（ヘッダー）の列名を取得
        header_vals = [
            cell.get("formattedValue", "").strip()
            for cell in row_data[0].get("values", [])
        ]

        # 2行目以降のセルから dataValidation のプルダウン選択肢を抽出
        for col_idx, col_name in enumerate(header_vals):
            if col_name not in columns:
                continue
            for r_idx in range(1, len(row_data)):
                cells = row_data[r_idx].get("values", [])
                if col_idx >= len(cells):
                    continue
                dv = cells[col_idx].get("dataValidation", {})
                cond = dv.get("condition", {})
                if cond.get("type") == "ONE_OF_LIST":
                    opts = [
                        v.get("userEnteredValue", "")
                        for v in cond.get("values", [])
                        if v.get("userEnteredValue", "") != ""
                    ]
                    if opts:
                        dropdowns[col_name] = opts
                        break
    except Exception:
        # 取得に失敗した場合は通常のテキスト入力として継続
        pass
    return dropdowns

def load_staff_data(sheet_name):
    sh = get_spreadsheet()
    ws = sh.worksheet(sheet_name)
    records = ws.get_all_records()
    df = pd.DataFrame(records)

    expected_cols = ["氏名", "ステータス", "区分", "公休数", "役割", "担当顧客", "遅番対応", "固定休曜日", "勤務条件"]
    for col in expected_cols:
        if col not in df.columns:
            df[col] = ""

    # 氏名が空の行を除外
    df = df[df["氏名"].astype(str).str.strip() != ""].copy()

    inactive_keywords = ["育休", "産休", "休職", "休業", "退職", "休み"]
    def is_active(status):
        s = str(status).strip()
        if s == "" or s == "通常":
            return True
        return not any(k in s for k in inactive_keywords)

    df_active = df[df["ステータス"].apply(is_active)].reset_index(drop=True)
    df_inactive = df[~df["ステータス"].apply(is_active)].reset_index(drop=True)
    return df, df_active, df_inactive

def save_staff_data(sheet_name, df_updated):
    """スプレッドシートのデータ入力規則（プルダウン）を消さないよう、値のみをクリア・上書きする"""
    sh = get_spreadsheet()
    ws = sh.worksheet(sheet_name)
    df_save = df_updated.fillna("").copy()
    if "氏名" in df_save.columns:
        df_save = df_save[df_save["氏名"].astype(str).str.strip() != ""]

    new_values = [df_save.columns.tolist()] + df_save.astype(str).values.tolist()
    old_values = ws.get_all_values()

    # 以前の行数の方が多かった場合は、余った行を空文字で上書き（入力規則は保持される）
    max_rows = max(len(old_values), len(new_values))
    num_cols = len(new_values[0]) if new_values else 0
    if max_rows > len(new_values):
        for _ in range(max_rows - len(new_values)):
            new_values.append([""] * num_cols)

    ws.update("A1", new_values)

def ensure_confirmed_sheet():
    sh = get_spreadsheet()
    try:
        ws = sh.worksheet(CONFIRMED_SHEET_NAME)
    except gspread.WorksheetNotFound:
        ws = sh.add_worksheet(title=CONFIRMED_SHEET_NAME, rows=2000, cols=10)
        ws.append_row(["年月", "支社", "日付", "氏名", "区分", "シフト", "更新日時"])
    return ws

def load_confirmed_df():
    ws = ensure_confirmed_sheet()
    records = ws.get_all_records()
    if not records:
        return pd.DataFrame(columns=["年月", "支社", "日付", "氏名", "区分", "シフト", "更新日時"])
    return pd.DataFrame(records)

def save_confirmed_shift(year, month, branch_name, staff_list, shift_dict):
    ws = ensure_confirmed_sheet()
    ym_str = f"{year}-{month:02d}"
    now_str = datetime.datetime.now().strftime("%Y-%m-%d %H:%M")

    target_names = {s["name"] for s in staff_list}

    all_values = ws.get_all_values()
    header = ["年月", "支社", "日付", "氏名", "区分", "シフト", "更新日時"]
    kept_rows = []
    if len(all_values) > 1:
        for row in all_values[1:]:
            if len(row) >= 4:
                is_same_target = (row[0] == ym_str and row[1] == branch_name and row[3] in target_names)
                if not is_same_target:
                    kept_rows.append(row)

    days_in_month = calendar.monthrange(year, month)[1]
    new_rows = []
    for s in staff_list:
        name = s["name"]
        kubun = s["kubun"]
        for d in range(1, days_in_month + 1):
            val = shift_dict[name][d]
            date_str = f"{year}-{month:02d}-{d:02d}"
            new_rows.append([ym_str, branch_name, date_str, name, kubun, val, now_str])

    ws.clear()
    ws.update("A1", [header] + kept_rows + new_rows)

# ==========================================
# 六曜の正確な計算（旧暦変換）
# ==========================================
def get_rokuyo_list(year, month):
    rokuyo_names = ["大安", "赤口", "先勝", "友引", "先負", "仏滅"]
    days_in_month = calendar.monthrange(year, month)[1]
    res = {}
    for d in range(1, days_in_month + 1):
        lunar = LunarDate.fromSolarDate(year, month, d)
        idx = (lunar.month + lunar.day) % 6
        res[d] = rokuyo_names
