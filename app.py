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

def load_staff_data(sheet_name):
    sh = get_spreadsheet()
    ws = sh.worksheet(sheet_name)
    records = ws.get_all_records()
    df = pd.DataFrame(records)

    expected_cols = ["氏名", "ステータス", "区分", "公休数", "役割", "担当顧客", "遅番対応", "固定休曜日", "勤務条件"]
    for col in expected_cols:
        if col not in df.columns:
            df[col] = ""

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
    """スプレッドシートのデータ入力規則（プルダウン）を消さないよう、値のみを上書きする"""
    sh = get_spreadsheet()
    ws = sh.worksheet(sheet_name)
    df_save = df_updated.fillna("").copy()
    if "氏名" in df_save.columns:
        df_save = df_save[df_save["氏名"].astype(str).str.strip() != ""]

    new_values = [df_save.columns.tolist()] + df_save.astype(str).values.tolist()
    old_values = ws.get_all_values()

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

def is_syain(kubun_str):
    return "社員" in str(kubun_str)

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
            target_off = 9 if is_syain(kubun) else 15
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

    customer_members = {}
    for s in staff_list:
        for c in s["customers"]:
            customer_members.setdefault(c, []).append(s["name"])

    has_syain = sum(1 for s in staff_list if is_syain(s["kubun"]))
    has_shiji = any("指示者" in s["roles"] for s in staff_list)
    has_sakusei = any("作成責任者" in s["roles"] for s in staff_list)

    best_shift = None
    best_score = -10**9

    for attempt in range(200):
        shift = {s["name"]: {d: "" for d in days} for s in staff_list}
        off_count = {s["name"]: 0 for s in staff_list}
        late_count = {s["name"]: 0 for s in staff_list}

        for s in staff_list:
            name = s["name"]
            for d in days:
                wd = WEEKDAY_MAP[datetime.date(year, month, d).weekday()]
                pre = pre_schedule.get((name, d), "")
                if pre:
                    shift[name][d] = pre
                    if pre in ["休", "公休", "希望休", "健診", "振休"]:
                        off_count[name] += 1
                elif wd in s["fixed_offs"]:
                    shift[name][d] = "休"
                    off_count[name] += 1

        late_candidates = [s["name"] for s in staff_list if s["can_late"]]
        if late_candidates:
            for d in days:
                if any(shift[n][d] == "遅" for n in late_candidates):
                    continue
                valid = []
                for n in late_candidates:
                    if shift[n][d] != "":
                        continue
                    if d + 1 <= days_in_month and shift[n][d + 1] not in ["", "休", "希望休", "公休", "有給", "振休"]:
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

        for s in staff_list:
            name = s["name"]
            for d in days:
                if shift[name][d] == "":
                    shift[name][d] = "出"

        score = 0
        for d in days:
            working = [s for s in staff_list if shift[s["name"]][d] in ["出", "遅", "希出", "休出"]]
            if has_syain >= 2:
                syain_work = sum(1 for s in working if is_syain(s["kubun"]))
                if syain_work < 2:
                    score -= 50 * (2 - syain_work)
            elif has_syain == 1:
                syain_work = sum(1 for s in working if is_syain(s["kubun"]))
                if syain_work < 1:
                    score -= 50

            if has_shiji and not any("指示者" in s["roles"] for s in working):
                score -= 40
            if has_sakusei and not any("作成責任者" in s["roles"] for s in working):
                score -= 40

            working_names = {s["name"] for s in working}
            for cust, members in customer_members.items():
                if len(members) >= 2 and not any(m in working_names for m in members):
                    score -= 30

        for s in staff_list:
            name = s["name"]
            streak = 0
            for d in days:
                if shift[name][d] in ["出", "遅", "希出", "休出"]:
                    streak += 1
                    if streak >= 6:
                        score -= 25
                else:
                    streak = 0

        if score > best_score:
            best_score = score
            best_shift = shift
            if score == 0:
                break

    return best_shift, staff_list, best_score

# ==========================================
# Excel出力処理
# ==========================================
def export_to_excel(year, month, branch_name, staff_list, shift, tomobiki_days, label_suffix=""):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"{year}年{month}月シフト"

    days_in_month = calendar.monthrange(year, month)[1]
    days = list(range(1, days_in_month + 1))

    thin = Side(style="thin", color="000000")
    thick = Side(style="medium", color="000000")
    fill_tomobiki = PatternFill(start_color="D9EAD3", end_color="D9EAD3", fill_type="solid")
    fill_tomobiki_prev = PatternFill(start_color="EFF7EC", end_color="EFF7EC", fill_type="solid")
    fill_header = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
    fill_off = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
    fill_late = PatternFill(start_color="DDEBF7", end_color="DDEBF7", fill_type="solid")
    fill_hol_work = PatternFill(start_color="F4CCCC", end_color="F4CCCC", fill_type="solid")
    font_bold = Font(bold=True, name="Meiryo UI", size=10)
    font_norm = Font(name="Meiryo UI", size=9)
    align_c = Alignment(horizontal="center", vertical="center", wrap_text=True)
    align_l = Alignment(horizontal="left", vertical="center", wrap_text=True)

    title_text = f"{branch_name} {year}年{month}月 シフト表"
    if label_suffix:
        title_text += f"（{label_suffix}）"
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=days_in_month + 4)
    title_cell = ws.cell(row=1, column=1, value=title_text)
    title_cell.font = Font(bold=True, name="Meiryo UI", size=14)
    title_cell.alignment = align_l

    ws.cell(row=3, column=1, value="氏名").font = font_bold
    ws.cell(row=3, column=2, value="区分").font = font_bold
    ws.cell(row=3, column=3, value="公休").font = font_bold
    for c in range(1, 4):
        ws.merge_cells(start_row=3, start_column=c, end_row=4, end_column=c)
        ws.cell(row=3, column=c).fill = fill_header
        ws.cell(row=3, column=c).alignment = align_c

    for i, d in enumerate(days):
        col = 4 + i
        wd = WEEKDAY_MAP[datetime.date(year, month, d).weekday()]
        c_d = ws.cell(row=3, column=col, value=d)
        c_w = ws.cell(row=4, column=col, value=wd)
        c_d.font = font_bold
        c_w.font = font_norm
        c_d.alignment = align_c
        c_w.alignment = align_c

        if d in tomobiki_days:
            c_d.fill = fill_tomobiki
            c_w.fill = fill_tomobiki
        elif (d + 1) in tomobiki_days:
            c_d.fill = fill_tomobiki_prev
            c_w.fill = fill_tomobiki_prev
        else:
            c_d.fill = fill_header
            c_w.fill = fill_header

    note_col = 4 + days_in_month
    ws.merge_cells(start_row=3, start_column=note_col, end_row=4, end_column=note_col)
    nc = ws.cell(row=3, column=note_col, value="勤務条件・備考")
    nc.font = font_bold
    nc.fill = fill_header
    nc.alignment = align_c

    for idx, s in enumerate(staff_list):
        r = 5 + idx
        name = s["name"]
        ws.cell(row=r, column=1, value=name).font = font_norm
        ws.cell(row=r, column=1).alignment = align_c
        ws.cell(row=r, column=2, value=s["kubun"]).font = font_norm
        ws.cell(row=r, column=2).alignment = align_c

        off_actual = sum(1 for d in days if shift[name][d] in ["休", "希望休", "公休", "健診", "振休"])
        ws.cell(row=r, column=3, value=off_actual).font = font_norm
        ws.cell(row=r, column=3).alignment = align_c

        for i, d in enumerate(days):
            col = 4 + i
            val = shift[name][d]
            disp = "" if val == "出" else val
            cell = ws.cell(row=r, column=col, value=disp)
            cell.font = font_norm
            cell.alignment = align_c

            if val == "休出":
                cell.fill = fill_hol_work
            elif val in ["休", "希望休", "公休", "有給", "健診", "振休"]:
                cell.fill = fill_off
            elif val == "遅":
                cell.fill = fill_late
            elif d in tomobiki_days:
                cell.fill = fill_tomobiki
            elif (d + 1) in tomobiki_days:
                cell.fill = fill_tomobiki_prev

        ws.cell(row=r, column=note_col, value=s.get("note", "")).font = font_norm
        ws.cell(row=r, column=note_col).alignment = align_l

    max_row = max(24, 4 + len(staff_list))
    for r in range(3, max_row + 1):
        for c in range(1, note_col + 1):
            right_side = thin
            if 4 <= c < note_col:
                d_val = c - 3
                if datetime.date(year, month, d_val).weekday() == 6:
                    right_side = thick
            ws.cell(row=r, column=c).border = Border(left=thin, right=right_side, top=thin, bottom=thin)

    ws.column_dimensions["A"].width = 12
    ws.column_dimensions["B"].width = 14
    ws.column_dimensions["C"].width = 6
    for i in range(days_in_month):
        ws.column_dimensions[get_column_letter(4 + i)].width = 4.2
    ws.column_dimensions[get_column_letter(note_col)].width = 24

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output

# ==========================================
# サイドバー：メニュー切り替え
# ==========================================
st.sidebar.title("メニュー")
menu = st.sidebar.radio(
    "画面を選択",
    ["① シフト作成（支社用）", "② 確定シフト（修正・休出入力）", "③ 労務確認（全支社まとめ）"],
)

branches = load_branch_names()
if not branches:
    st.stop()

# ==========================================
# 画面①：シフト作成（支社用）
# ==========================================
if menu == "① シフト作成（支社用）":
    st.title("シフト作成（支社用）")

    col1, col2, col3 = st.columns(3)
    with col1:
        selected_branch = st.selectbox("支社（シート名）を選択", branches)
    with col2:
        target_year = st.number_input("年", min_value=2025, max_value=2030, value=datetime.date.today().year)
    with col3:
        target_month = st.number_input("月", min_value=1, max_value=12, value=datetime.date.today().month)

    df_all_staff, staff_active_all, staff_inactive = load_staff_data(selected_branch)

    # 対象スタッフ編集（安定動作版）
    with st.expander("対象スタッフ一覧を確認・編集（スプレッドシートへ直接保存）"):
        st.caption("※セルを直接編集・行の追加/削除ができます。保存時はスプレッドシート側の入力規則（プルダウン）を維持して値のみ上書きします。")

        base_kubuns = ["", "社員（業務）", "パート（業務）", "社員（事務）", "パート（事務）"]
        exist_kubuns = [str(v).strip() for v in df_all_staff["区分"].dropna().unique().tolist() if str(v).strip() != ""]
        merged_kubuns = list(dict.fromkeys(base_kubuns + exist_kubuns))

        base_status = ["", "通常", "育休", "産休", "休職", "休業", "退職"]
        exist_status = [str(v).strip() for v in df_all_staff["ステータス"].dropna().unique().tolist() if str(v).strip() != ""]
        merged_status = list(dict.fromkeys(base_status + exist_status))

        staff_col_config = {
            "区分": st.column_config.SelectboxColumn("区分", options=merged_kubuns, default=""),
            "ステータス": st.column_config.SelectboxColumn("ステータス", options=merged_status, default="通常"),
        }

        edited_staff_df = st.data_editor(
            df_all_staff,
            column_config=staff_col_config,
            num_rows="dynamic",
            use_container_width=True,
            key=f"staff_editor_{selected_branch}",
        )
        if st.button("スタッフ一覧をスプレッドシートに保存"):
            with st.spinner("スプレッドシートを更新しています..."):
                save_staff_data(selected_branch, edited_staff_df)
            st.success("スタッフ一覧を保存しました！再読み込みして反映します。")
            st.rerun()

    # 区分フィルター
    available_kubuns = sorted(
        [str(k).strip() for k in staff_active_all["区分"].unique() if str(k).strip() != ""]
    )
    if not available_kubuns:
        available_kubuns = ["未設定"]

    st.subheader("シフト作成の対象区分を選択")
    st.caption("名古屋支社など人数が少ない支社は、すべての区分を選択したまま作成できます。分けたい場合は不要な区分を外してください。")
    selected_kubuns = st.multiselect(
        "今回シフトを作成する区分",
        options=available_kubuns,
        default=available_kubuns,
        key=f"kubun_sel_{selected_branch}",
    )

    staff_active = staff_active_all[
        staff_active_all["区分"].astype(str).str.strip().isin(selected_kubuns)
    ].reset_index(drop=True)

    st.write(f"**今回の作成対象：{len(staff_active)}名**（稼働全体: {len(staff_active_all)}名 / 育休・休職除外: {len(staff_inactive)}名）")
    st.dataframe(staff_active, use_container_width=True)

    if len(staff_inactive) > 0:
        with st.expander("除外されたスタッフ（育休・休職など）を確認"):
            st.dataframe(staff_inactive[["氏名", "ステータス", "区分", "勤務条件"]], use_container_width=True)

    if staff_active.empty:
        st.warning("対象のスタッフがいません。上の「今回シフトを作成する区分」を1つ以上選択してください。")
        st.stop()

    days_in_month = calendar.monthrange(target_year, target_month)[1]
    days = list(range(1, days_in_month + 1))

    st.subheader("友引の日を指定")
    rokuyo_default = get_rokuyo_list(target_year, target_month)
    default_tomobiki = [d for d, r in rokuyo_default.items() if r == "友引"]
    tomobiki_days = st.multiselect("友引の日（薄緑で色分けされます）", days, default=default_tomobiki)

    st.subheader("事前予定入力（カレンダー式）")
    st.caption("各マスをクリックして、「希望休」「有給」「健診」「希出」「遅」を選択できます。空欄のままにすると自動割り当てになります。")

    day_labels = {}
    for d in days:
        wd = WEEKDAY_MAP[datetime.date(target_year, target_month, d).weekday()]
        mark = "友" if d in tomobiki_days else ""
        day_labels[d] = f"{d}({wd}){mark}"

    kubun_sig = "_".join(sorted(selected_kubuns))
    cal_key = f"pre_cal_{selected_branch}_{target_year}_{target_month}_{kubun_sig}"
    active_names = staff_active["氏名"].astype(str).str.strip().tolist()

    if (
        "pre_cal_key" not in st.session_state
        or st.session_state.pre_cal_key != cal_key
        or list(st.session_state.pre_cal_df["氏名"]) != active_names
    ):
        init_data = {"氏名": active_names}
        for d in days:
            init_data[day_labels[d]] = [""] * len(active_names)
        st.session_state.pre_cal_df = pd.DataFrame(init_data)
        st.session_state.pre_cal_key = cal_key

    column_config = {"氏名": st.column_config.TextColumn("氏名", disabled=True, width="small")}
    for d in days:
        lbl = day_labels[d]
        column_config[lbl] = st.column_config.SelectboxColumn(
            lbl,
            options=["", "希望休", "有給", "健診", "希出", "遅"],
            default="",
            width="small",
        )

    edited_cal = st.data_editor(
        st.session_state.pre_cal_df,
        column_config=column_config,
        hide_index=True,
        use_container_width=True,
        key=f"editor_{cal_key}",
    )

    pre_schedule = {}
    for _, row in edited_cal.iterrows():
        name = str(row["氏名"]).strip()
        for d in days:
            val = row[day_labels[d]]
            if pd.notna(val) and str(val).strip() != "":
                pre_schedule[(name, d)] = str(val).strip()

    if st.button("事前予定をすべてクリア"):
        init_data = {"氏名": active_names}
        for d in days:
            init_data[day_labels[d]] = [""] * len(active_names)
        st.session_state.pre_cal_df = pd.DataFrame(init_data)
        st.rerun()

    if st.button("シフトを自動生成する", type="primary"):
        with st.spinner("条件をチェックしながらシフトを作成しています..."):
            shift, staff_list, score = generate_shift(target_year, target_month, staff_active, pre_schedule, set(tomobiki_days))
            st.session_state.generated_shift = shift
            st.session_state.generated_staff_list = staff_list
            st.session_state.generated_score = score
            st.session_state.generated_meta = (selected_branch, target_year, target_month, list(tomobiki_days), kubun_sig)

    if (
        "generated_shift" in st.session_state
        and st.session_state.get("generated_meta", (None, None, None, None, None))[:3] == (selected_branch, target_year, target_month)
        and st.session_state.generated_meta[4] == kubun_sig
    ):
        shift = st.session_state.generated_shift
        staff_list = st.session_state.generated_staff_list
        score = st.session_state.generated_score
        tomo_saved = set(st.session_state.generated_meta[3])

        if score == 0:
            st.success("すべての制約を満たすシフトが作成できました！")
        else:
            st.warning(f"一部制約を満たせなかった箇所があります（スコア: {score}）。")

        preview_rows = []
        for s in staff_list:
            row = {"氏名": s["name"], "区分": s["kubun"]}
            for d in days:
                val = shift[s["name"]][d]
                row[f"{d}日"] = "" if val == "出" else val
            preview_rows.append(row)
        st.dataframe(pd.DataFrame(preview_rows), use_container_width=True)

        c1, c2 = st.columns(2)
        with c1:
            if st.button("このシフトを確定・スプレッドシートへ保存", type="primary"):
                with st.spinner("スプレッドシートへ保存しています..."):
                    save_confirmed_shift(target_year, target_month, selected_branch, staff_list, shift)
                st.success(f"「{selected_branch}（{target_year}年{target_month}月）」の対象区分を確定シフトとして保存しました！別区分の保存済みデータは保持されます。")
        with c2:
            excel_label = "全員" if len(selected_kubuns) == len(available_kubuns) else "・".join(selected_kubuns)
            excel_file = export_to_excel(target_year, target_month, selected_branch, staff_list, shift, tomo_saved, label_suffix=excel_label)
            st.download_button(
                label="Excel形式でダウンロード",
                data=excel_file,
                file_name=f"シフト_{selected_branch}_{excel_label}_{target_year}年{target_month}月.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )

# ==========================================
# 画面②：確定シフト（修正・休出入力）
# ==========================================
elif menu == "② 確定シフト（修正・休出入力）":
    st.title("確定シフトの確認・修正（休出・振休入力）")
    st.caption("急な休日出勤が発生したら、該当日のマスを「休出」に変更して「変更を保存」を押してください。即座に労務確認画面へ反映されます。")

    col1, col2, col3 = st.columns(3)
    with col1:
        selected_branch = st.selectbox("支社を選択", branches, key="conf_branch")
    with col2:
        target_year = st.number_input("年", min_value=2025, max_value=2030, value=datetime.date.today().year, key="conf_year")
    with col3:
        target_month = st.number_input("月", min_value=1, max_value=12, value=datetime.date.today().month, key="conf_month")

    ym_str = f"{target_year}-{target_month:02d}"
    df_all = load_confirmed_df()
    df_target = df_all[(df_all["年月"] == ym_str) & (df_all["支社"] == selected_branch)].copy()

    if df_target.empty:
        st.info("この支社・年月の確定シフトはまだ保存されていません。「① シフト作成」画面からシフトを確定・保存してください。")
    else:
        conf_kubuns = sorted([str(k).strip() for k in df_target["区分"].unique() if str(k).strip() != ""])
        sel_conf_kubuns = st.multiselect("表示する区分で絞り込み", options=conf_kubuns, default=conf_kubuns, key="conf_kubun_filter")
        df_target = df_target[df_target["区分"].astype(str).str.strip().isin(sel_conf_kubuns)].copy()

        days_in_month = calendar.monthrange(target_year, target_month)[1]
        days = list(range(1, days_in_month + 1))

        staff_order = []
        staff_kubun = {}
        pivot = {}
        for _, row in df_target.iterrows():
            name = str(row["氏名"]).strip()
            kubun = str(row["区分"]).strip()
            d_str = str(row["日付"]).strip()
            val = str(row["シフト"]).strip()
            try:
                d_num = int(d_str.split("-")[2])
            except Exception:
                continue
            if name not in staff_kubun:
                staff_order.append(name)
                staff_kubun[name] = kubun
                pivot[name] = {d: "出" for d in days}
            pivot[name][d_num] = val if val != "" else "出"

        day_labels = {d: f"{d}({WEEKDAY_MAP[datetime.date(target_year, target_month, d).weekday()]})" for d in days}
        rows_for_edit = []
        for name in staff_order:
            r = {"氏名": name, "区分": staff_kubun[name]}
            for d in days:
                r[day_labels[d]] = pivot[name][d]
            rows_for_edit.append(r)

        df_edit = pd.DataFrame(rows_for_edit)

        options = ["出", "休", "遅", "休出", "振休", "希望休", "有給", "健診", "希出"]
        col_cfg = {
            "氏名": st.column_config.TextColumn("氏名", disabled=True, width="small"),
            "区分": st.column_config.TextColumn("区分", disabled=True, width="small"),
        }
        for d in days:
            lbl = day_labels[d]
            col_cfg[lbl] = st.column_config.SelectboxColumn(lbl, options=options, width="small")

        edited_conf = st.data_editor(
            df_edit,
            column_config=col_cfg,
            hide_index=True,
            use_container_width=True,
            key=f"conf_editor_{selected_branch}_{ym_str}_{'_'.join(sel_conf_kubuns)}",
        )

        updated_staff_list = []
        updated_shift = {}
        for _, row in edited_conf.iterrows():
            name = str(row["氏名"]).strip()
            kubun = str(row["区分"]).strip()
            updated_staff_list.append({"name": name, "kubun": kubun, "note": ""})
            updated_shift[name] = {}
            for d in days:
                updated_shift[name][d] = str(row[day_labels[d]]).strip()

        c1, c2 = st.columns(2)
        with c1:
            if st.button("変更を保存する（労務確認へ反映）", type="primary"):
                with st.spinner("保存しています..."):
                    save_confirmed_shift(target_year, target_month, selected_branch, updated_staff_list, updated_shift)
                st.success("確定シフトを更新しました！")
        with c2:
            rokuyo_default = get_rokuyo_list(target_year, target_month)
            tomobiki_set = {d for d, r in rokuyo_default.items() if r == "友引"}
            excel_file = export_to_excel(target_year, target_month, selected_branch, updated_staff_list, updated_shift, tomobiki_set)
            st.download_button(
                label="表示中の確定シフトをExcel出力",
                data=excel_file,
                file_name=f"確定シフト_{selected_branch}_{target_year}年{target_month}月.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )

# ==========================================
# 画面③：労務確認（全支社まとめ）
# ==========================================
elif menu == "③ 労務確認（全支社まとめ）":
    st.title("労務確認（全支社の休日出勤・振休把握）")
    st.caption("各支社が確定・更新したシフトから「休出」「振休」をリアルタイムに自動集計しています。")

    df_all = load_confirmed_df()
    if df_all.empty:
        st.info("まだ確定シフトのデータがありません。")
        st.stop()

    col1, col2, col3 = st.columns(3)
    ym_options = sorted(df_all["年月"].astype(str).unique().tolist(), reverse=True)
    with col1:
        sel_ym = st.selectbox("対象年月", ym_options)
    branch_options = ["全支社"] + sorted(df_all["支社"].astype(str).unique().tolist())
    with col2:
        sel_branch = st.selectbox("支社で絞り込み", branch_options)
    kubun_options = ["全区分"] + sorted([str(k).strip() for k in df_all["区分"].unique() if str(k).strip() != ""])
    with col3:
        sel_kubun = st.selectbox("区分で絞り込み", kubun_options)

    df_ym = df_all[df_all["年月"].astype(str) == sel_ym].copy()
    if sel_branch != "全支社":
        df_ym = df_ym[df_ym["支社"].astype(str) == sel_branch]
    if sel_kubun != "全区分":
        df_ym = df_ym[df_ym["区分"].astype(str).str.strip() == sel_kubun]

    df_kyushutsu = df_ym[df_ym["シフト"] == "休出"].sort_values(["日付", "支社", "氏名"])
    df_furikyu = df_ym[df_ym["シフト"] == "振休"].sort_values(["日付", "支社", "氏名"])

    m1, m2, m3 = st.columns(3)
    m1.metric("休日出勤（休出）合計", f"{len(df_kyushutsu)} 件")
    m2.metric("振替休日（振休）取得済み", f"{len(df_furikyu)} 件")
    m3.metric("差引（要振替の目安）", f"{max(0, len(df_kyushutsu) - len(df_furikyu))} 件")

    st.divider()

    st.subheader("個人別の休出・振休回数（振替誘導用）")
    if df_kyushutsu.empty and df_furikyu.empty:
        st.success("この期間に「休出」「振休」は登録されていません。")
    else:
        g_k = df_kyushutsu.groupby(["支社", "氏名", "区分"]).size().reset_index(name="休出回数")
        g_f = df_furikyu.groupby(["支社", "氏名", "区分"]).size().reset_index(name="振休回数")
        summary_df = pd.merge(g_k, g_f, on=["支社", "氏名", "区分"], how="outer").fillna(0)
        summary_df["休出回数"] = summary_df["休出回数"].astype(int)
        summary_df["振休回数"] = summary_df["振休回数"].astype(int)
        summary_df["未振替（差引）"] = summary_df["休出回数"] - summary_df["振休回数"]
        summary_df = summary_df.sort_values(["未振替（差引）", "休出回数"], ascending=False)
        st.dataframe(summary_df, use_container_width=True, hide_index=True)

    st.subheader("休日出勤（休出）の詳細一覧")
    if not df_kyushutsu.empty:
        disp_cols = ["日付", "支社", "氏名", "区分", "シフト", "更新日時"]
        st.dataframe(df_kyushutsu[disp_cols], use_container_width=True, hide_index=True)

        csv_data = df_kyushutsu[disp_cols].to_csv(index=False).encode("utf-8-sig")
        st.download_button(
            label="休出一覧をCSVでダウンロード",
            data=csv_data,
            file_name=f"休日出勤一覧_{sel_ym}_{sel_branch}_{sel_kubun}.csv",
            mime="text/csv",
        )
    else:
        st.write("該当する休日出勤はありません。")
