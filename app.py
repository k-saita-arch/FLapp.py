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

# ページ設定
st.set_page_config(page_title="シフト自動作成システム（葬儀支社向け）", layout="wide")
st.title("葬儀支社向け シフト自動作成システム")

# ==========================================
# Googleスプレッドシート読み込み処理
# ==========================================
@st.cache_resource
def get_spreadsheet():
    creds_dict = dict(st.secrets["gcp_service_account"])
    client = gspread.service_account_from_dict(creds_dict)
    return client.open_by_key(SPREADSHEET_ID)

def load_branch_names():
    try:
        sh = get_spreadsheet()
        return [ws.title for ws in sh.worksheets()]
    except Exception as e:
        st.error(f"スプレッドシートの接続に失敗しました。Secrets設定と共有権限を確認してください。\n詳細: {e}")
        return []

def load_staff_data(sheet_name):
    sh = get_spreadsheet()
    ws = sh.worksheet(sheet_name)
    records = ws.get_all_records()
    df = pd.DataFrame(records)

    # 必須列の補完・整形
    expected_cols = ["氏名", "ステータス", "区分", "公休数", "役割", "担当顧客", "遅番対応", "固定休曜日", "勤務条件"]
    for col in expected_cols:
        if col not in df.columns:
            df[col] = ""

    # 氏名が空の行を除外
    df = df[df["氏名"].astype(str).str.strip() != ""].copy()

    # パターンA: ステータスが育休・産休・休職などのスタッフを除外
    inactive_keywords = ["育休", "産休", "休職", "休業", "退職", "休み"]
    def is_active(status):
        s = str(status).strip()
        if s == "" or s == "通常":
            return True
        return not any(k in s for k in inactive_keywords)

    df_active = df[df["ステータス"].apply(is_active)].reset_index(drop=True)
    df_inactive = df[~df["ステータス"].apply(is_active)].reset_index(drop=True)
    return df_active, df_inactive

# ==========================================
# 六曜の正確な計算（旧暦変換）
# ==========================================
def get_rokuyo_list(year, month):
    rokuyo_names = ["大安", "赤口", "先勝", "友引", "先負", "仏滅"]
    days_in_month = calendar.monthrange(year, month)[1]
    res = {}
    for d in range(1, days_in_month + 1):
        lunar = LunarDate.fromSolarDate(year, month, d)
        # (旧暦の月 + 旧暦の日) を 6 で割った余りから算出
        idx = (lunar.month + lunar.day) % 6
        res[d] = rokuyo_names[idx]
    return res

# ==========================================
# シフト自動生成ロジック
# ==========================================
WEEKDAY_MAP = {0: "月", 1: "火", 2: "水", 3: "木", 4: "金", 5: "土", 6: "日"}

def parse_csv_set(val):
    if pd.isna(val) or str(val).strip() == "":
        return set()
    s = str(val).replace("、", ",").replace(" ", "").replace(" ", "")
    return {x for x in s.split(",") if x}

def is_true(val):
    return str(val).strip().upper() in ["TRUE", "1", "YES", "○", "可", "有"]

def generate_shift(year, month, staff_df, pre_schedule, tomobiki_days):
    days_in_month = calendar.monthrange(year, month)[1]
    days = list(range(1, days_in_month + 1))

    staff_list = []
    for _, row in staff_df.iterrows():
        name = str(row["氏名"]).strip()
        kubun = str(row["区分"]).strip()
        try:
            target_off = int(row["公休数"])
        except Exception:
            target_off = 9 if kubun == "社員" else 15
        roles = parse_csv_set(row["役割"])
        customers = parse_csv_set(row["担当顧客"])
        customers.discard("共通")
        can_late = is_true(row["遅番対応"])
        fixed_offs = parse_csv_set(row["固定休曜日"])
        note = str(row["勤務条件"]).strip()

        staff_list.append({
            "name": name,
            "kubun": kubun,
            "target_off": target_off,
            "roles": roles,
            "customers": customers,
            "can_late": can_late,
            "fixed_offs": fixed_offs,
            "note": note,
        })

    # 顧客ごとの担当者マップ
    customer_members = {}
    for s in staff_list:
        for c in s["customers"]:
            customer_members.setdefault(c, []).append(s["name"])

    # ベストなシフトを探索
    best_shift = None
    best_score = -10**9

    for attempt in range(200):
        # 初期化
        shift = {s["name"]: {d: "" for d in days} for s in staff_list}
        off_count = {s["name"]: 0 for s in staff_list}
        late_count = {s["name"]: 0 for s in staff_list}

        # 1. 事前予定 & 固定休曜日を反映
        for s in staff_list:
            name = s["name"]
            for d in days:
                wd = WEEKDAY_MAP[datetime.date(year, month, d).weekday()]
                pre = pre_schedule.get((name, d), "")
                if pre:
                    shift[name][d] = pre
                    if pre in ["休", "公休", "希望休", "健診"]:
                        off_count[name] += 1
                elif wd in s["fixed_offs"]:
                    shift[name][d] = "休"
                    off_count[name] += 1

        # 2. 遅番の自動割り当て（1日1名・翌日休み・均等化）
        late_candidates = [s["name"] for s in staff_list if s["can_late"]]
        if late_candidates:
            days_shuffled = days[:]
            for d in days_shuffled:
                if any(shift[n][d] == "遅" for n in late_candidates):
                    continue
                valid = []
                for n in late_candidates:
                    if shift[n][d] != "":
                        continue
                    if d + 1 <= days_in_month and shift[n][d + 1] not in ["", "休", "希望休", "公休", "有給"]:
                        continue
                    if off_count[n] >= next(x["target_off"] for x in staff_list if x["name"] == n):
                        continue
                    valid.append(n)
                if valid:
                    valid.sort(key=lambda x: (late_count[x], random.random()))
                    chosen = valid[0]
                    shift[chosen][d] = "遅"
                    late_count[chosen] += 1
                    if d + 1 <= days_in_month and shift[chosen][d + 1] == "":
                        shift[chosen][d + 1] = "休"
                        off_count[chosen] += 1

        # 3. 残りの公休を割り当て（友引の日や制約を考慮）
        for s in staff_list:
            name = s["name"]
            need = s["target_off"] - off_count[name]
            if need <= 0:
                continue
            available_days = [d for d in days if shift[name][d] == ""]
            available_days.sort(key=lambda d: (0 if d in tomobiki_days else 1, random.random()))
            for d in available_days[:need]:
                shift[name][d] = "休"
                off_count[name] += 1

        # 4. 空欄を出勤("出")にする
        for s in staff_list:
            name = s["name"]
            for d in days
