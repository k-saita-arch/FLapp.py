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
            for d in days:
                if shift[name][d] == "":
                    shift[name][d] = "出"

        # 5. スコアリング（制約チェック）
        score = 0
        for d in days:
            working = [s for s in staff_list if shift[s["name"]][d] in ["出", "遅", "希出"]]
            # 社員最低2名出勤
            syain_work = sum(1 for s in working if s["kubun"] == "社員")
            if syain_work < 2:
                score -= 50 * (2 - syain_work)
            # 指示者 最低1名
            if not any("指示者" in s["roles"] for s in working):
                score -= 40
            # 作成責任者 最低1名
            if not any("作成責任者" in s["roles"] for s in working):
                score -= 40
            # 同一顧客の担当者全員同時休み防止
            working_names = {s["name"] for s in working}
            for cust, members in customer_members.items():
                if len(members) >= 2 and not any(m in working_names for m in members):
                    score -= 30

        # 最大5連勤チェック
        for s in staff_list:
            name = s["name"]
            streak = 0
            for d in days:
                if shift[name][d] in ["出", "遅", "希出"]:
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
def export_to_excel(year, month, branch_name, staff_list, shift, tomobiki_days):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"{year}年{month}月シフト"

    days_in_month = calendar.monthrange(year, month)[1]
    days = list(range(1, days_in_month + 1))

    # スタイル定義
    thin = Side(style="thin", color="000000")
    thick = Side(style="medium", color="000000")
    fill_tomobiki = PatternFill(start_color="D9EAD3", end_color="D9EAD3", fill_type="solid")
    fill_tomobiki_prev = PatternFill(start_color="EFF7EC", end_color="EFF7EC", fill_type="solid")
    fill_header = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
    fill_off = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
    fill_late = PatternFill(start_color="DDEBF7", end_color="DDEBF7", fill_type="solid")
    font_bold = Font(bold=True, name="Meiryo UI", size=10)
    font_norm = Font(name="Meiryo UI", size=9)
    align_c = Alignment(horizontal="center", vertical="center", wrap_text=True)
    align_l = Alignment(horizontal="left", vertical="center", wrap_text=True)

    # タイトル
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=days_in_month + 4)
    title_cell = ws.cell(row=1, column=1, value=f"{branch_name} {year}年{month}月 シフト表")
    title_cell.font = Font(bold=True, name="Meiryo UI", size=14)
    title_cell.alignment = align_l

    # ヘッダー行 (3行目: 日付, 4行目: 曜日)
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

    # スタッフ行 (5行目から上から詰めて出力：パターンA)
    for idx, s in enumerate(staff_list):
        r = 5 + idx
        name = s["name"]
        ws.cell(row=r, column=1, value=name).font = font_norm
        ws.cell(row=r, column=1).alignment = align_c
        ws.cell(row=r, column=2, value=s["kubun"]).font = font_norm
        ws.cell(row=r, column=2).alignment = align_c

        off_actual = sum(1 for d in days if shift[name][d] in ["休", "希望休", "公休", "健診"])
        ws.cell(row=r, column=3, value=off_actual).font = font_norm
        ws.cell(row=r, column=3).alignment = align_c

        for i, d in enumerate(days):
            col = 4 + i
            val = shift[name][d]
            disp = "" if val == "出" else val
            cell = ws.cell(row=r, column=col, value=disp)
            cell.font = font_norm
            cell.alignment = align_c

            if val in ["休", "希望休", "公休", "有給", "健診"]:
                cell.fill = fill_off
            elif val == "遅":
                cell.fill = fill_late
            elif d in tomobiki_days:
                cell.fill = fill_tomobiki
            elif (d + 1) in tomobiki_days:
                cell.fill = fill_tomobiki_prev

        ws.cell(row=r, column=note_col, value=s["note"]).font = font_norm
        ws.cell(row=r, column=note_col).alignment = align_l

    # 罫線（24行目まで統一・週区切り太線）
    max_row = max(24, 4 + len(staff_list))
    for r in range(3, max_row + 1):
        for c in range(1, note_col + 1):
            right_side = thin
            if 4 <= c < note_col:
                d_val = c - 3
                if datetime.date(year, month, d_val).weekday() == 6:  # 日曜の右を太線
                    right_side = thick
            ws.cell(row=r, column=c).border = Border(left=thin, right=right_side, top=thin, bottom=thin)

    # 列幅調整
    ws.column_dimensions["A"].width = 12
    ws.column_dimensions["B"].width = 8
    ws.column_dimensions["C"].width = 6
    for i in range(days_in_month):
        ws.column_dimensions[get_column_letter(4 + i)].width = 4.2
    ws.column_dimensions[get_column_letter(note_col)].width = 24

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output

# ==========================================
# メイン画面UI
# ==========================================
branches = load_branch_names()
if not branches:
    st.stop()

col1, col2, col3 = st.columns(3)
with col1:
    selected_branch = st.selectbox("支社（シート名）を選択", branches)
with col2:
    target_year = st.number_input("年", min_value=2025, max_value=2030, value=datetime.date.today().year)
with col3:
    target_month = st.number_input("月", min_value=1, max_value=12, value=datetime.date.today().month)

staff_active, staff_inactive = load_staff_data(selected_branch)

st.subheader(f"対象スタッフ一覧（稼働: {len(staff_active)}名 / 育休・休職除外: {len(staff_inactive)}名）")
st.dataframe(staff_active, use_container_width=True)
if len(staff_inactive) > 0:
    with st.expander("除外されたスタッフ（育休・休職など）を確認"):
        st.dataframe(staff_inactive[["氏名", "ステータス", "勤務条件"]], use_container_width=True)

days_in_month = calendar.monthrange(target_year, target_month)[1]
days = list(range(1, days_in_month + 1))

# 友引日の指定
st.subheader("友引の日を指定")
rokuyo_default = get_rokuyo_list(target_year, target_month)
default_tomobiki = [d for d, r in rokuyo_default.items() if r == "友引"]
tomobiki_days = st.multiselect("友引の日（薄緑で色分けされます）", days, default=default_tomobiki)

# 事前予定入力（カレンダー式・表エディタ）
st.subheader("事前予定入力（カレンダー式）")
st.caption("各マスをクリックして、「希望休」「有給」「健診」「希出」「遅」を選択できます。空欄のままにすると自動割り当てになります。")

# 日付ラベル（例: "1(火)"）を作成
day_labels = {}
for d in days:
    wd = WEEKDAY_MAP[datetime.date(target_year, target_month, d).weekday()]
    mark = "友" if d in tomobiki_days else ""
    day_labels[d] = f"{d}({wd}){mark}"

# 支社・年月が変わったときにカレンダー表を初期化
cal_key = f"pre_cal_{selected_branch}_{target_year}_{target_month}"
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

# 列の設定（プルダウン化）
column_config = {
    "氏名": st.column_config.TextColumn("氏名", disabled=True, width="small")
}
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

# 入力内容を辞書に変換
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

# 生成ボタン
if st.button("シフトを自動生成する", type="primary"):
    with st.spinner("条件をチェックしながらシフトを作成しています..."):
        shift, staff_list, score = generate_shift(target_year, target_month, staff_active, pre_schedule, set(tomobiki_days))

    if score == 0:
        st.success("すべての制約（社員2名以上・指示者/作成責任者確保・顧客重複防止・5連勤以内）を満たすシフトが作成できました！")
    else:
        st.warning(f"一部制約を満たせなかった箇所があります（スコア: {score}）。出力されたExcelで微調整してください。")

    # 画面プレビュー
    preview_rows = []
    for s in staff_list:
        row = {"氏名": s["name"], "区分": s["kubun"]}
        for d in days:
            val = shift[s["name"]][d]
            row[f"{d}日"] = "" if val == "出" else val
        preview_rows.append(row)
    st.dataframe(pd.DataFrame(preview_rows), use_container_width=True)

    # Excelダウンロード
    excel_file = export_to_excel(target_year, target_month, selected_branch, staff_list, shift, set(tomobiki_days))
    st.download_button(
        label="Excel形式でダウンロード",
        data=excel_file,
        file_name=f"シフト_{selected_branch}_{target_year}年{target_month}月.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
