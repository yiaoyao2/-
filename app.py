import streamlit as st
import pandas as pd
import sqlite3
import hashlib
import io
import os
import re
import traceback
from datetime import datetime

from openpyxl import load_workbook
from openpyxl.styles import Font, Border, Side, Alignment, PatternFill
from openpyxl.utils import get_column_letter
import msoffcrypto

# ============================================================
# 1. 页面配置
# ============================================================
st.set_page_config(
    page_title="备案配方表输出系统",
    page_icon="📋",
    layout="wide",
    initial_sidebar_state="collapsed",
)

APP_VERSION = "v2.2"

# ============================================================
# 2. 档案纸样式（牛皮纸 · 墨蓝主色 · 无印章）
# ============================================================
def load_css():
    st.markdown("""
    <style>
    .stApp {
        background: #d9c8a9;
        background-image: repeating-linear-gradient(0deg, transparent 0px, transparent 27px, rgba(115,90,55,.07) 27px, rgba(115,90,55,.07) 28px);
    }
    .stApp, .stApp p, .stApp span, .stApp li, .stApp label {
        color: #352c1f;
        font-family: "SimSun", "Songti SC", "Noto Serif SC", serif;
    }
    section.main > div { max-width: 1080px; margin: 0 auto; }

    .folder-wrap { max-width: 480px; margin: 52px auto 0; }
    .folder-tab {
        width: 200px; margin: 0 auto; background: #dccaa6; border: 1px solid #c2af89;
        border-bottom: none; border-radius: 6px 6px 0 0; text-align: center;
        padding: 6px 0 0; font-size: 13px; letter-spacing: 3px; color: #7a6c4f;
    }
    .paper {
        background: #eee0c2; border: 1px solid #c9b48d;
        box-shadow: 2px 3px 0 rgba(100,75,40,.10);
        padding: 26px 30px 22px; margin-top: 0; position: relative;
    }
    .paper .ptab {
        display: inline-block; background: #e6d6b5; border: 1px solid #c9b48d;
        border-bottom: none; border-radius: 4px 4px 0 0; font-size: 12px;
        color: #7a6c4f; padding: 3px 16px 0; margin-left: -12px;
    }
    .doc-org { text-align: center; font-size: 12px; letter-spacing: 6px; color: #85765a; margin: 0 0 8px; }
    .doc-title { text-align: center; font-size: 26px; letter-spacing: 8px; color: #1f2f4d; font-weight: 700; margin: 0 0 6px; }
    .doc-no { text-align: center; font-size: 12px; color: #85765a; margin: 0 0 18px; }
    .doc-no b { color: #1f2f4d; font-weight: 600; }
    .doc-hr { border: none; border-top: 1px solid #c9b48d; margin: 0 0 20px; }

    .doc-head {
        display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 8px;
        padding: 20px 26px 14px; border-bottom: 2px solid #1f2f4d; background: #eee0c2; margin-bottom: 0;
    }
    .doc-head .dh-left { display: flex; gap: 12px; align-items: center; }
    .dh-mark {
        width: 42px; height: 42px; border: 2px solid #1f2f4d; color: #1f2f4d;
        font-size: 19px; display: flex; align-items: center; justify-content: center; font-weight: 700;
    }
    .doc-head h1 { font-size: 20px; letter-spacing: 4px; color: #1f2f4d; margin: 0; font-weight: 700; }
    .doc-head .dh-sub { font-size: 11px; color: #85765a; margin: 2px 0 0; }
    .doc-head .dh-right { font-size: 12px; color: #6f6146; text-align: right; line-height: 1.8; }

    .flow { display: flex; justify-content: center; flex-wrap: wrap; background: #eee0c2; padding: 14px 0 0; }
    .fstep {
        display: flex; gap: 8px; align-items: center; padding: 0 22px 12px;
        font-size: 14px; color: #a3956f; border-bottom: 3px solid transparent;
    }
    .fstep.on { color: #1f2f4d; font-weight: 700; border-bottom-color: #1f2f4d; }
    .fstep.done { color: #6f6146; }
    .fstep .sq { width: 20px; height: 20px; border: 1.5px solid currentColor; font-size: 11px; display: flex; align-items: center; justify-content: center; }
    .body-wrap { padding-top: 26px; }

    .muted { font-size: 11px; color: #a3956f; text-align: center; line-height: 1.9; letter-spacing: 1px; }
    .pt-h { font-size: 15px; color: #1f2f4d; letter-spacing: 2px; margin: 0 0 10px; font-weight: 700; }

    .stTextInput > div > div > input {
        background: transparent; border: none; border-bottom: 1px solid #b09a72;
        border-radius: 0; color: #352c1f; font-family: "SimSun", "Songti SC", serif;
    }
    .stTextInput > div > div > input:focus { box-shadow: none; border-bottom: 1.5px solid #1f2f4d; }
    .stTextInput label, .stFileUploader label, .stRadio label {
        color: #4c4030 !important; font-family: "SimSun", "Songti SC", serif; font-size: 14px;
    }
    .stButton > button {
        background: #1f2f4d; color: #f0e6cf; border: 1px solid #1f2f4d;
        border-radius: 2px; letter-spacing: 4px; font-family: "SimSun", "Songti SC", serif;
    }
    .stButton > button:hover { background: #2c4468; color: #ffffff; }
    .stButton > button[kind="secondary"] { background: transparent; color: #1f2f4d; }
    .stFileUploader {
        border: 1.5px dashed #b09a72; border-radius: 4px;
        padding: 6px 10px 0; background: rgba(255,250,235,.4);
    }
    .stFileUploader > div > small, .stFileUploader section[data-testid="stFileUploaderDropzone"] {
        color: #a3956f !important;
    }
    .stTabs [data-baseweb="tab"] { font-family: "SimSun", "Songti SC", serif; color: #6f6146; }
    .stTabs [aria-selected="true"] { color: #1f2f4d !important; }
    div[data-testid="stDataFrame"] { border: 1px solid #c9b48d; }
    </style>
    """, unsafe_allow_html=True)

# ============================================================
# 3. 会话状态
# ============================================================
def init_session_state():
    defaults = {
        "user": None,
        "guest_authorized": False,
        "guest_remaining": 3,
        "extraction_result": None,
        "result_title": "",
        "extraction_success": False,
        "master_uploaded": False,
        "recipe_uploaded": False,
        "show_help": False,
        "show_master_input": False,
        "reset_counter": 0,
        "archive_no": f"PB-{datetime.now().strftime('%Y%m%d')}-{hashlib.md5(str(datetime.now().timestamp()).encode()).hexdigest()[:4].upper()}",
    }
    for key, value in defaults.items():
        if key not in st.session_state:
            st.session_state[key] = value

# ============================================================
# 4. 账户数据库（sqlite，随容器生命周期）
# ============================================================
def init_db():
    conn = sqlite3.connect("users.db")
    conn.execute("""
        CREATE TABLE IF NOT EXISTS users (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            username TEXT UNIQUE NOT NULL,
            password TEXT NOT NULL,
            remaining_uses INTEGER DEFAULT 0,
            is_permanent BOOLEAN DEFAULT 0,
            is_free_used BOOLEAN DEFAULT 0,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
    """)
    conn.commit()
    conn.close()

def hash_pwd(pwd):
    return hashlib.sha256(pwd.encode()).hexdigest()

def get_user(username):
    conn = sqlite3.connect("users.db")
    row = conn.execute(
        "SELECT id, username, password, remaining_uses, is_permanent, is_free_used FROM users WHERE username = ?",
        (username,),
    ).fetchone()
    conn.close()
    return row

def create_user(username, password):
    conn = sqlite3.connect("users.db")
    try:
        conn.execute(
            "INSERT INTO users (username, password, remaining_uses, is_free_used) VALUES (?, ?, 0, 0)",
            (username, hash_pwd(password)),
        )
        conn.commit()
        conn.close()
        return True
    except sqlite3.IntegrityError:
        conn.close()
        return False

def grant_free_uses(username):
    conn = sqlite3.connect("users.db")
    row = conn.execute("SELECT is_free_used FROM users WHERE username = ?", (username,)).fetchone()
    if row and row[0] == 0:
        conn.execute(
            "UPDATE users SET remaining_uses = remaining_uses + 3, is_free_used = 1 WHERE username = ?",
            (username,),
        )
        conn.commit()
        conn.close()
        return True
    conn.close()
    return False

def deduct_use(username):
    conn = sqlite3.connect("users.db")
    conn.execute(
        "UPDATE users SET remaining_uses = remaining_uses - 1 WHERE username = ? AND remaining_uses > 0",
        (username,),
    )
    conn.commit()
    conn.close()

def add_permanent(username):
    conn = sqlite3.connect("users.db")
    conn.execute("UPDATE users SET is_permanent = 1 WHERE username = ?", (username,))
    conn.commit()
    conn.close()

# ============================================================
# 5. 使用码
# ============================================================
MASTER_CODES = ["YVIP888", "Y1006"]

# ============================================================
# 6. 列定义（母表 / 配方表）
# ============================================================
MASTER_COL_KEYWORDS = {
    "id": ["编码", "编号"],
    "name": ["中文名称", "中文名"],
    "inci": ["INCI", "INCE"],
    "content": ["含量", "金额"],
    "report": ["报送码", "备案号", "注册号"],
    "product": ["商品名称", "商品名"],
    "supplier": ["生产商"],
    "purpose": ["原料属性", "类别", "主要使用目的"],
}
RECIPE_CODE_KWS = ["原料代码", "代码", "物料代码", "原料编号", "编号", "编码", "code", "Code"]
RECIPE_RATIO_KWS = ["配比", "比例", "含量%", "添加量", "用量", "含量", "ratio", "Ratio"]
RECIPE_SHORT_KWS = ["原料简称", "原料简名", "简名", "简称", "名称", "原料名", "name", "Name"]

# ============================================================
# 7. 读取与解析（全部在内存中，不落盘）
# ============================================================
def decrypt_file(file_obj, password):
    decrypted = io.BytesIO()
    office_file = msoffcrypto.OfficeFile(file_obj)
    office_file.load_key(password=password)
    office_file.decrypt(decrypted)
    decrypted.seek(0)
    return decrypted

def read_recipe_table(decrypted_data):
    return pd.read_excel(decrypted_data, engine="openpyxl", header=None)

def process_merged_cells_from_bytes(decrypted_data):
    decrypted_data.seek(0)
    wb = load_workbook(decrypted_data, data_only=True)
    all_rows, all_columns = [], set()
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        data = [list(row) for row in ws.iter_rows(values_only=True)]
        if not data or len(data) < 2:
            continue
        for mr in list(ws.merged_cells.ranges):
            top_left_value = data[mr.min_row - 1][mr.min_col - 1]
            for r in range(mr.min_row - 1, mr.max_row):
                for c in range(mr.min_col - 1, mr.max_col):
                    data[r][c] = top_left_value
        header, rows = data[0], data[1:]
        clean_header, header_count = [], {}
        for col in header:
            col_str = str(col).strip() if col is not None else ""
            if col_str == "" or col_str == "nan":
                col_str = f"Unnamed_{len(clean_header)}"
            if col_str in header_count:
                header_count[col_str] += 1
                col_str = f"{col_str}_{header_count[col_str]}"
            else:
                header_count[col_str] = 1
            clean_header.append(col_str)
            all_columns.add(col_str)
        for row in rows:
            if not row or all(v is None for v in row):
                continue
            row_dict = {"来源工作表": sheet_name}
            for i, col_name in enumerate(clean_header):
                if i < len(row):
                    value = row[i] if row[i] is not None else ""
                    if isinstance(value, str):
                        value = value.replace("\r\n", "\n").replace("\r", "\n")
                    row_dict[col_name] = value
                else:
                    row_dict[col_name] = ""
            all_rows.append(row_dict)
    if not all_rows:
        return pd.DataFrame()
    columns = ["来源工作表"] + sorted(all_columns)
    df = pd.DataFrame([[r.get(c, "") for c in columns] for r in all_rows], columns=columns)
    return df

def find_column_by_keywords(df, keywords):
    for col in df.columns:
        col_str = str(col).strip()
        for keyword in keywords:
            if keyword in col_str:
                return col
    return None

def find_all_matching_columns(df, keywords, row_idx):
    if row_idx is None or row_idx >= len(df):
        return []
    matches = []
    for col_idx, val in enumerate(df.iloc[row_idx]):
        if pd.isna(val):
            continue
        val_str = str(val).strip()
        for keyword in keywords:
            if keyword in val_str:
                matches.append((col_idx, val_str))
                break
    return matches

def find_header_row(df, code_kws, ratio_kws):
    """优先找同时含代码与配比关键词的行，退化到仅含代码关键词的行。"""
    for idx, row in df.iterrows():
        row_text = " ".join([str(v) for v in row if pd.notna(v)])
        if any(kw in row_text for kw in code_kws) and any(kw in row_text for kw in ratio_kws):
            return idx
    for idx, row in df.iterrows():
        row_text = " ".join([str(v) for v in row if pd.notna(v)])
        if any(kw in row_text for kw in code_kws):
            return idx
    return None

def load_master(master_file, master_pwd):
    """读取母表，返回 (列映射, 错误提示)；成功时错误提示为 None。"""
    raw = master_file.read()
    master_file.seek(0)
    try:
        data = decrypt_file(io.BytesIO(raw), master_pwd) if master_pwd else io.BytesIO(raw)
    except Exception:
        return None, "附件一（母表）解密失败：请确认打开密码是否正确，或文件是否已损坏"
    df_master = process_merged_cells_from_bytes(data)
    if df_master.empty:
        return None, "附件一（母表）数据为空，请检查文件"
    cols = {key: find_column_by_keywords(df_master, kws) for key, kws in MASTER_COL_KEYWORDS.items()}
    if cols["id"] is None:
        return None, "附件一（母表）中未找到「编码」或「编号」列，请检查表头"
    return {"df": df_master, "cols": cols}, None

def load_recipe(recipe_file, recipe_pwd):
    """读取配方表，返回 (解析结果, 错误提示)；成功时错误提示为 None。"""
    raw = recipe_file.read()
    recipe_file.seek(0)
    try:
        data = decrypt_file(io.BytesIO(raw), recipe_pwd) if recipe_pwd else io.BytesIO(raw)
    except Exception:
        return None, "附件二（配方表）解密失败：请确认打开密码是否正确，或文件是否已损坏"
    df = read_recipe_table(data)
    header_row = find_header_row(df, RECIPE_CODE_KWS, RECIPE_RATIO_KWS)
    if header_row is None:
        return None, "附件二（配方表）中未找到表头行：表头需包含「原料代码」与「配比」"
    code_matches = find_all_matching_columns(df, RECIPE_CODE_KWS, header_row)
    ratio_matches = find_all_matching_columns(df, RECIPE_RATIO_KWS, header_row)
    short_matches = find_all_matching_columns(df, RECIPE_SHORT_KWS, header_row)
    if not code_matches:
        return None, "附件二（配方表）中未找到「原料代码」列，请检查表头"
    if not ratio_matches:
        return None, "附件二（配方表）中未找到「配比」列，请检查表头是否同时包含「原料代码」与「配比」"
    return {
        "df": df,
        "code_col": code_matches[0][0],
        "ratio_col": ratio_matches[0][0],
        "short_name_col": short_matches[0][0] if short_matches else None,
        "start_row": header_row + 1,
    }, None

# ============================================================
# 8. 提取核心
# ============================================================
def collect_ratios(recipe):
    """合并相同原料代码的配比，并单独收集无代码行。"""
    df = recipe["df"]
    raw_records = []
    for idx in range(recipe["start_row"], len(df)):
        code = df.iloc[idx, recipe["code_col"]]
        ratio = df.iloc[idx, recipe["ratio_col"]]
        if not (pd.notna(code) and str(code).strip() != ""):
            if recipe["short_name_col"] is not None:
                sn = df.iloc[idx, recipe["short_name_col"]]
                if pd.notna(sn) and str(sn).strip():
                    raw_records.append({
                        "code": f"NOCODE_{sn}_{idx}",
                        "ratio": float(ratio) if pd.notna(ratio) else 0,
                        "short_name": str(sn).strip(),
                        "is_nocode": True,
                    })
            continue
        sn = ""
        if recipe["short_name_col"] is not None:
            sn_val = df.iloc[idx, recipe["short_name_col"]]
            if pd.notna(sn_val):
                sn = str(sn_val).strip()
        raw_records.append({
            "code": str(code).strip(),
            "ratio": float(ratio) if pd.notna(ratio) else 0,
            "short_name": sn,
            "is_nocode": False,
        })

    code_ratio_map, code_short_name_map = {}, {}
    for rec in raw_records:
        if rec["is_nocode"]:
            continue
        if rec["code"] not in code_ratio_map:
            code_ratio_map[rec["code"]] = 0
            code_short_name_map[rec["code"]] = rec["short_name"]
        code_ratio_map[rec["code"]] += rec["ratio"]
    nocode_records = [rec for rec in raw_records if rec["is_nocode"]]
    return code_ratio_map, code_short_name_map, nocode_records

def build_result_rows(master, code_ratio_map, code_short_name_map, nocode_records, new_material_codes):
    """逐个原料代码匹配母表，生成结果行（含内部 _group_id 分组号）。"""
    df_master, cols = master["df"], master["cols"]
    id_col = cols["id"]
    results = []
    group_id = 1

    def _row(total_ratio, name_val, inci_val, content_val, actual_val,
             purpose_val, report_val, product_val, supplier_val, is_new, code, gid):
        return {
            "原料序号": None,
            "标准中文名称": name_val,
            "INCI名称": inci_val,
            "原料含量 (%)": format_number(total_ratio),
            "原料中成分含量 (%)": format_number(content_val) if content_val is not None else "",
            "实际成分含量 (%)": format_number(actual_val) if actual_val is not None else "",
            "主要使用目的": purpose_val,
            "备注": "",
            "是否新原料": "是" if is_new else "否",
            "注册号/备案号": report_val,
            "商品名": product_val,
            "生产商": supplier_val,
            "_code": code,
            "_group_id": gid,
        }

    for code, total_ratio in code_ratio_map.items():
        is_new = new_material_codes is not None and code in new_material_codes
        match = df_master[df_master[id_col].astype(str).str.strip() == str(code).strip()]
        if match.empty:
            display_name = code_short_name_map.get(code, "") or code
            results.append(_row(total_ratio, display_name, "", None, None, "", "", display_name, "",
                                is_new, code, group_id))
            group_id += 1
            continue

        first_row = match.iloc[0]
        purpose_val = first_row.get(cols["purpose"], "") if cols["purpose"] else ""
        report_val = first_row.get(cols["report"], "") if cols["report"] else ""
        product_val = first_row.get(cols["product"], "") if cols["product"] else ""
        supplier_val = first_row.get(cols["supplier"], "") if cols["supplier"] else ""

        for _, master_row in match.iterrows():
            name_val = master_row.get(cols["name"], "") if cols["name"] else ""
            if pd.isna(name_val):
                name_val = ""
            if isinstance(name_val, str):
                name_val = name_val.replace("\r\n", "\n").replace("\r", "\n")

            inci_val = master_row.get(cols["inci"], "") if cols["inci"] else ""
            if pd.isna(inci_val):
                inci_val = ""
            if isinstance(inci_val, str):
                inci_val = inci_val.replace("\r\n", "\n").replace("\r", "\n")

            content_val = master_row.get(cols["content"], None) if cols["content"] else None
            if pd.isna(content_val):
                content_val = None
            else:
                try:
                    content_val = float(content_val)
                except (ValueError, TypeError):
                    content_val = None

            actual_val = (total_ratio * content_val) / 100 if content_val is not None else None
            results.append(_row(total_ratio, name_val, inci_val, content_val, actual_val,
                                purpose_val, report_val, product_val, supplier_val,
                                is_new, code, group_id))
        group_id += 1

    for rec in nocode_records:
        results.append(_row(rec["ratio"], rec["short_name"], "", None, None, "", "",
                            rec["short_name"], "", False, rec["code"], group_id))
        group_id += 1
    return results

def assemble_result_df(results):
    """按配比降序排列并生成原料序号；返回 (df, 分组号列表)。"""
    df = pd.DataFrame(results)
    df["_sort_key"] = pd.to_numeric(df["原料含量 (%)"], errors="coerce")
    df = df.sort_values(by=["_sort_key", "_group_id"], ascending=[False, True], na_position="last")
    df = df.drop(columns=["_sort_key"])
    group_ids = df["_group_id"].unique()
    seq_map = {gid: idx + 1 for idx, gid in enumerate(group_ids)}
    df["原料序号"] = df["_group_id"].map(seq_map)
    sorted_group_ids = df["_group_id"].tolist()
    df = df.drop(columns=["_group_id", "_code"])
    return df, sorted_group_ids

def write_formulas(ws, header_row, sorted_group_ids):
    col_map = {}
    for c in range(1, ws.max_column + 1):
        v = ws.cell(header_row, c).value
        if v:
            col_map[v] = c
    ratio_c = col_map.get("原料含量 (%)")
    content_c = col_map.get("原料中成分含量 (%)")
    actual_c = col_map.get("实际成分含量 (%)")
    if not (ratio_c and content_c and actual_c):
        return
    r_letter, c_letter = get_column_letter(ratio_c), get_column_letter(content_c)

    group_first_row_map = {}
    row, group_idx = header_row + 1, 0
    while row <= ws.max_row and group_idx < len(sorted_group_ids):
        current_group = sorted_group_ids[group_idx]
        first_row_of_group, group_count = row, 1
        while group_idx + group_count < len(sorted_group_ids) and sorted_group_ids[group_idx + group_count] == current_group:
            group_count += 1
        for i in range(group_count):
            group_first_row_map[row + i] = first_row_of_group
        row += group_count
        group_idx += group_count

    for row in range(header_row + 1, ws.max_row + 1):
        rv = ws.cell(row, ratio_c).value
        cv = ws.cell(row, content_c).value
        try:
            if rv is not None and rv != "":
                float(rv)
                ws.cell(row, ratio_c).number_format = "0.00000"
        except (ValueError, TypeError):
            pass
        try:
            if cv is not None and cv != "":
                float(cv)
                ws.cell(row, content_c).number_format = "0.00000"
        except (ValueError, TypeError):
            pass
        try:
            if rv is not None and cv is not None and rv != "" and cv != "":
                float(rv)
                float(cv)
                ratio_ref_row = group_first_row_map.get(row, row)
                cell = ws.cell(row, actual_c)
                cell.value = f"={r_letter}{ratio_ref_row}*{c_letter}{row}/100"
                cell.number_format = "0.00000"
        except (ValueError, TypeError):
            pass

def merge_group_rows(ws, header_row, sorted_group_ids):
    merge_cols = [1, 4, 7, 10, 11, 12]
    row, group_idx = header_row + 1, 0
    while row <= ws.max_row:
        if group_idx >= len(sorted_group_ids):
            break
        current_group = sorted_group_ids[group_idx]
        start_row, group_count = row, 1
        while group_idx + group_count < len(sorted_group_ids) and sorted_group_ids[group_idx + group_count] == current_group:
            group_count += 1
        end_row = start_row + group_count - 1
        if group_count > 1:
            for col_idx in merge_cols:
                ws.merge_cells(start_row=start_row, start_column=col_idx, end_row=end_row, end_column=col_idx)
                ws.cell(row=start_row, column=col_idx).alignment = Alignment(
                    horizontal="center", vertical="center", wrap_text=True)
        row = end_row + 1
        group_idx += group_count

def find_ws_col(ws, header_row, keywords):
    for c in range(1, ws.max_column + 1):
        val = ws.cell(header_row, c).value
        if val:
            for kw in keywords:
                if kw in str(val):
                    return c
    return None

def detect_red_rows(ws, header_row):
    """信息不完整的原料组，首行标红（第 1 序号为"水"时豁免）。"""
    spec = [
        (["标准中文名称", "中文名称"], "标准中文名称"),
        (["INCI名称", "INCI"], "INCI名称"),
        (["原料中成分含量", "含量"], "原料中成分含量"),
        (["主要使用目的", "目的"], "主要使用目的"),
        (["注册号/备案号", "报送码", "备案号", "注册号"], "注册号/备案号"),
        (["商品名", "商品名称"], "商品名"),
        (["生产商"], "生产商"),
    ]
    required_cols, col_names = [], []
    for kws, name in spec:
        col = find_ws_col(ws, header_row, kws)
        if col is not None:
            required_cols.append(col)
            col_names.append(name)
    name_c = find_ws_col(ws, header_row, ["标准中文名称", "中文名称"])

    data_rows = [
        (r, [ws.cell(r, c).value for c in range(1, ws.max_column + 1)])
        for r in range(header_row + 1, ws.max_row + 1)
    ]
    red_rows, row_index = set(), 0
    while row_index < len(data_rows):
        excel_row, row_data = data_rows[row_index]
        current_seq = row_data[0]
        if current_seq is None or str(current_seq).strip() == "":
            row_index += 1
            continue
        group_rows = []
        while row_index < len(data_rows):
            next_seq = data_rows[row_index][1][0]
            if next_seq is not None and str(next_seq).strip() == str(current_seq).strip():
                group_rows.append(data_rows[row_index])
                row_index += 1
            else:
                break
        if not group_rows:
            continue
        group_has_missing = False
        for _, data in group_rows:
            for col_idx in required_cols:
                val = data[col_idx - 1]
                if val is None or (isinstance(val, str) and val.strip() == ""):
                    group_has_missing = True
        first_excel_row, first_data = group_rows[0]
        first_name = first_data[name_c - 1] if name_c is not None else ""
        first_seq = first_data[0]
        is_first_water = (
            first_seq is not None and str(first_seq).strip() == "1"
            and first_name is not None and str(first_name).strip() == "水"
        )
        if is_first_water:
            pass
        elif group_has_missing:
            red_rows.add(first_excel_row)
    return red_rows

def format_sheet(ws, header_row, red_rows):
    header_font = Font(name="宋体", size=11, bold=True)
    content_font = Font(name="宋体", size=11, bold=False)
    red_fill = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")
    red_font = Font(name="宋体", size=11, bold=False, color="FFFFFF")
    border = Border(left=Side(style="thin"), right=Side(style="thin"),
                    top=Side(style="thin"), bottom=Side(style="thin"))
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left = Alignment(horizontal="left", vertical="center", wrap_text=True)

    max_col, max_row = ws.max_column, ws.max_row
    for row in range(1, max_row + 1):
        for col in range(1, max_col + 1):
            ws.cell(row=row, column=col).border = border
    for col in range(1, max_col + 1):
        cell = ws.cell(row=header_row, column=col)
        cell.font = header_font
        cell.alignment = center
    ws.row_dimensions[header_row].height = 30

    for row in range(header_row + 1, max_row + 1):
        ws.row_dimensions[row].height = None
        is_red = row in red_rows
        for col in range(1, max_col + 1):
            cell = ws.cell(row=row, column=col)
            if is_red:
                cell.fill = red_fill
                cell.font = red_font
            else:
                cell.font = content_font
                cell.fill = PatternFill(fill_type=None)
            if col == 1:
                cell.alignment = center
            elif isinstance(cell.value, str) and "\n" in cell.value:
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            elif col in [2, 3, 6, 7, 8, 9, 11, 12]:
                cell.alignment = left
            else:
                cell.alignment = center

    for col in range(1, max_col + 1):
        max_len = 0
        col_letter = get_column_letter(col)
        for row in range(1, max_row + 1):
            v = ws.cell(row=row, column=col).value
            if v is not None:
                max_len = max(max_len, len(str(v)))
        ws.column_dimensions[col_letter].width = min(max(max_len + 4, 14), 60)

def style_workbook(df_result, title_text, sorted_group_ids):
    """在内存中完成标题行、公式、合并、标红与全部格式，返回 xlsx 字节流。"""
    buffer = io.BytesIO()
    df_result.to_excel(buffer, index=False)
    buffer.seek(0)
    wb = load_workbook(buffer)
    ws = wb.active

    if title_text:
        ws.insert_rows(1)
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ws.max_column)
        cell = ws.cell(1, 1)
        cell.value = title_text
        cell.font = Font(name="宋体", size=18, bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 40

    header_row = 2 if title_text else 1
    write_formulas(ws, header_row, sorted_group_ids)
    merge_group_rows(ws, header_row, sorted_group_ids)
    red_rows = detect_red_rows(ws, header_row)
    format_sheet(ws, header_row, red_rows)

    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    return out.getvalue()

def run_extraction(master_file, recipe_file, title_text, new_material_codes, master_pwd, recipe_pwd):
    """
    返回: (success, 结果表字节流 或 错误提示)
    母表、配方表、结果表全程在内存中处理，不写入磁盘。
    """
    try:
        master, err = load_master(master_file, master_pwd)
        if master is None:
            return False, err
        recipe, err = load_recipe(recipe_file, recipe_pwd)
        if recipe is None:
            return False, err
        code_ratio_map, code_short_name_map, nocode_records = collect_ratios(recipe)
        results = build_result_rows(master, code_ratio_map, code_short_name_map,
                                    nocode_records, new_material_codes)
        df_result, sorted_group_ids = assemble_result_df(results)
        return True, style_workbook(df_result, title_text, sorted_group_ids)
    except Exception:
        traceback.print_exc()
        return False, "处理失败：请检查表格是否包含「原料代码」「配比」「编码」等必需列后重试"

# ============================================================
# 9. 工具函数
# ============================================================
def format_number(value):
    if value is None or value == "" or pd.isna(value):
        return ""
    try:
        num = float(value)
        if abs(num) < 0.000005:
            return 0.0
        return round(num, 5)
    except (ValueError, TypeError):
        return value

def build_output_filename(title):
    """将用户标题清洗为安全的下载文件名，避免路径字符与注入。"""
    base = re.sub(r'[\\/:*?"<>|\r\n\t]+', "_", (title or "").strip()) or "提取结果"
    return f"{base}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"

def render_flow(files_in, archived):
    """收件 → 登记 → 处理 → 归档 的公文式步骤条。"""
    if archived:
        states = [("✓", "收件", "done"), ("✓", "登记", "done"), ("✓", "处理", "done"), ("4", "归档", "on")]
    elif files_in:
        states = [("✓", "收件", "done"), ("✓", "登记", "done"), ("3", "处理", "on"), ("4", "归档", "")]
    else:
        states = [("1", "收件", "on"), ("2", "登记", ""), ("3", "处理", ""), ("4", "归档", "")]
    html = '<div class="flow">'
    for sq, label, cls in states:
        html += f'<div class="fstep {cls}"><span class="sq">{sq}</span>{label}</div>'
    html += "</div>"
    st.markdown(html, unsafe_allow_html=True)

# ============================================================
# 10. 登录页（档案袋封面）
# ============================================================
def auth_page():
    init_session_state()
    load_css()

    today = datetime.now().strftime("%Y-%m-%d")
    st.markdown(
        f"""
        <div class="folder-wrap">
            <div class="folder-tab">卷 宗 · 保 密</div>
            <div class="paper">
                <p class="doc-org">配方备案资料专用</p>
                <div class="doc-title">备案配方表输出系统</div>
                <p class="doc-no">档案编号 <b>{st.session_state.archive_no}</b> · 经办人 ______ · 日期 {today}</p>
                <hr class="doc-hr">
        """,
        unsafe_allow_html=True,
    )
    tab1, tab2 = st.tabs(["登 录", "注 册"])
    with tab1:
        username = st.text_input("用户名", key="login_user", placeholder="请输入用户名")
        password = st.text_input("密码", type="password", key="login_pwd", placeholder="请输入密码")
        if st.button("登 录", use_container_width=True):
            user = get_user(username)
            if user and user[2] == hash_pwd(password):
                st.session_state.user = username
                grant_free_uses(username)
                st.rerun()
            else:
                st.error("用户名或密码错误")
    with tab2:
        new_user = st.text_input("设置用户名", key="reg_user", placeholder="请设置用户名")
        new_pwd = st.text_input("设置密码", type="password", key="reg_pwd", placeholder="至少4位")
        confirm_pwd = st.text_input("确认密码", type="password", key="reg_confirm", placeholder="再次输入")
        if st.button("注 册", use_container_width=True):
            if not new_user or not new_pwd:
                st.warning("请填写完整信息")
            elif new_pwd != confirm_pwd:
                st.warning("两次密码不一致")
            elif len(new_pwd) < 4:
                st.warning("密码至少4位")
            elif create_user(new_user, new_pwd):
                st.success("注册成功，请登录")
            else:
                st.error("用户名已存在")

    st.markdown('<hr class="doc-hr">', unsafe_allow_html=True)
    if st.button("以游客身份体验（免费 3 次）", use_container_width=True):
        st.session_state.user = "guest"
        st.session_state.guest_remaining = 3
        st.rerun()
    st.markdown(
        """
        <p class="muted">附注：上传文件仅在处理期间存在于服务器内存，完成或失败即释放；<br>
        不存储、不转发、无人工查看。本页即档案袋封面，不作他用。</p>
        </div></div>
        """,
        unsafe_allow_html=True,
    )

# ============================================================
# 11. 工作台（卷宗处理页）
# ============================================================
def main_page():
    init_session_state()
    load_css()

    is_guest = st.session_state.user == "guest"
    if is_guest:
        remaining = max(st.session_state.guest_remaining, 0)
        is_permanent = st.session_state.get("guest_authorized", False)
    else:
        user = get_user(st.session_state.user)
        if user is None:
            st.error("用户不存在，请重新登录")
            st.session_state.clear()
            st.rerun()
        remaining = user[3]
        is_permanent = user[4]

    # ---- 卷宗抬头 ----
    today = datetime.now().strftime("%Y年%m月%d日")
    st.markdown(
        f"""
        <div class="doc-head">
            <div class="dh-left">
                <div class="dh-mark">配</div>
                <div>
                    <h1>备案配方表输出系统</h1>
                    <p class="dh-sub">配方表 → 备案标准表 · 卷宗编号 {st.session_state.archive_no}</p>
                </div>
            </div>
            <div class="dh-right">经办人：{st.session_state.user}<br>{today} · 内部资料</div>
        </div>
        """,
        unsafe_allow_html=True,
    )
    files_in = st.session_state.get("master_uploaded", False) and st.session_state.get("recipe_uploaded", False)
    render_flow(files_in, st.session_state.get("extraction_success", False))

    col_btn1, col_btn2, col_btn3 = st.columns([1, 1, 5])
    with col_btn1:
        if st.button("使用码", key="master_btn"):
            st.session_state.show_master_input = not st.session_state.show_master_input
    with col_btn2:
        if st.button("退 出", key="logout_btn"):
            if is_guest:
                st.session_state.user = None
            else:
                st.session_state.clear()
                st.session_state.guest_remaining = 3
            st.query_params.clear()
            st.rerun()
    with col_btn3:
        st.markdown(f'<p class="muted" style="text-align:right;margin-top:6px;">剩余次数：{remaining} / 3</p>',
                    unsafe_allow_html=True)

    if st.session_state.get("show_master_input", False):
        master_code = st.text_input("请输入使用码", type="password")
        if st.button("确认解锁"):
            if master_code.strip().upper() in [c.upper() for c in MASTER_CODES]:
                if is_guest:
                    st.session_state.guest_authorized = True
                    st.success("游客授权成功")
                else:
                    add_permanent(st.session_state.user)
                    st.success("解锁成功，已获得永久授权")
                st.rerun()
            else:
                st.error("使用码无效")

    st.markdown('<div class="body-wrap">', unsafe_allow_html=True)

    # ---- 附件一 / 附件二 ----
    reset_suffix = st.session_state.get("reset_counter", 0)
    col1, col2 = st.columns(2)
    with col1:
        st.markdown('<div class="paper"><span class="ptab">附件一 · 母表</span><p class="pt-h">收件：母表（物料信息表）</p>', unsafe_allow_html=True)
        master_file = st.file_uploader("母表", type=["xlsx", "xls"], key=f"master_upload_{reset_suffix}", label_visibility="collapsed")
        if master_file:
            st.session_state.master_uploaded = True
        st.caption("需包含「编码 / 编号」列 · 支持多工作表与合并单元格")
        master_pwd = st.text_input("母表打开密码（如无则留空）", type="password", key="master_pwd")
        st.markdown("</div>", unsafe_allow_html=True)
    with col2:
        st.markdown('<div class="paper"><span class="ptab">附件二 · 配方表</span><p class="pt-h">收件：配方表（原料代码 + 配比）</p>', unsafe_allow_html=True)
        recipe_file = st.file_uploader("配方表", type=["xlsx", "xls"], key=f"recipe_upload_{reset_suffix}", label_visibility="collapsed")
        if recipe_file:
            st.session_state.recipe_uploaded = True
        st.caption("需包含「原料代码」「配比」列 · 相同代码配比自动合并")
        recipe_pwd = st.text_input("配方表打开密码（如无则留空）", type="password", key="recipe_pwd")
        st.markdown("</div>", unsafe_allow_html=True)

    # ---- 登记栏 ----
    st.markdown('<div class="paper"><span class="ptab">登记栏</span><p class="pt-h">登记：提取参数</p>', unsafe_allow_html=True)
    colA, colB = st.columns(2)
    with colA:
        title_text = st.text_input("表格标题（将作为文件名）", placeholder="例如：如微胶原抗皱面霜配方", key="title_text")
    with colB:
        new_material_option = st.radio("是否存在新原料？", ["否", "是"], horizontal=True)
        new_material_codes = None
        if new_material_option == "是":
            codes = st.text_input("输入新原料代码（逗号分隔）", placeholder="例如：YG001,YG002")
            if codes:
                new_material_codes = [c.strip().upper() for c in codes.split(",") if c.strip()]
    st.markdown("</div>", unsafe_allow_html=True)

    # ---- 处理结果（成功后置顶展示）----
    if st.session_state.get("extraction_success", False):
        file_data = st.session_state.get("extraction_result")
        if isinstance(file_data, (bytes, bytearray)) and len(file_data) > 0:
            st.markdown('<div class="paper"><span class="ptab">处理结果 · 归档</span>', unsafe_allow_html=True)
            try:
                preview_df = pd.read_excel(io.BytesIO(file_data), nrows=5)
                st.markdown('<p class="pt-h">结果预览（前 5 行）</p>', unsafe_allow_html=True)
                st.dataframe(preview_df, use_container_width=True)
            except Exception:
                pass
            st.success("提取完成，可下载归档")
            st.download_button(
                label="下载结果 .xlsx",
                data=file_data,
                file_name=build_output_filename(st.session_state.get("result_title")),
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )
            st.markdown("</div>", unsafe_allow_html=True)

    # ---- 权限检查 ----
    if not is_permanent and remaining <= 0:
        st.markdown(
            """
            <div class="paper"><span class="ptab">批注</span>
            <p class="pt-h">本卷宗可用次数已用完</p>
            <p class="muted" style="text-align:left;">请注册 / 登录获取新次数，或输入使用码解锁永久授权。</p>
            </div>
            """,
            unsafe_allow_html=True,
        )
        if os.path.exists("wechat_qr.png"):
            st.image("wechat_qr.png", caption="微信收款码", width=250)
        else:
            st.info("请将收款码图片命名为 wechat_qr.png 放在本程序同目录下")
        st.markdown("</div>", unsafe_allow_html=True)
        return

    # ---- 处理 ----
    st.markdown('<div class="paper"><span class="ptab">处理</span>', unsafe_allow_html=True)
    colX, colY, colZ = st.columns([2, 1, 1])
    with colX:
        if st.button("开 始 提 取", type="primary", use_container_width=True):
            if not master_file or not recipe_file:
                st.error("请先上传附件一（母表）与附件二（配方表）")
            else:
                with st.spinner("正在处理，请稍候…"):
                    success, result = run_extraction(
                        master_file, recipe_file, title_text,
                        new_material_codes, master_pwd, recipe_pwd,
                    )
                if success:
                    if is_guest:
                        st.session_state.guest_remaining -= 1
                        if is_permanent:
                            st.session_state.guest_remaining += 1
                    elif not is_permanent:
                        deduct_use(st.session_state.user)
                    st.session_state.extraction_result = result
                    st.session_state.result_title = title_text
                    st.session_state.extraction_success = True
                    st.rerun()
                else:
                    st.error(result)
    with colY:
        if st.button("使用说明", use_container_width=True):
            st.session_state.show_help = not st.session_state.get("show_help", False)
    with colZ:
        if st.button("重 置", use_container_width=True):
            st.session_state.master_uploaded = False
            st.session_state.recipe_uploaded = False
            st.session_state.extraction_success = False
            st.session_state.extraction_result = None
            st.session_state.result_title = ""
            st.session_state.show_help = False
            st.session_state.reset_counter = st.session_state.get("reset_counter", 0) + 1
            for key in ["title_text", "master_pwd", "recipe_pwd"]:
                if key in st.session_state:
                    del st.session_state[key]
            st.success("已重置：文件、密码、标题均已清空")
            st.rerun()
    st.markdown("</div>", unsafe_allow_html=True)

    if st.session_state.get("show_help", False):
        with st.expander("使用说明", expanded=True):
            st.markdown("""
            **收件**：上传母表（需含「编码/编号」列，支持多工作表）与配方表（需含「原料代码」「配比」列）。
            **登记**：填写表格标题；如有新原料请标记并填写代码。
            **处理**：点击开始提取，相同代码配比自动合并，实际成分含量自动计算。
            **归档**：下载结果表格；文件仅存于内存，服务器不留副本。
            **次数**：游客免费 3 次（浏览器会话）；注册用户免费 3 次；使用码解锁永久授权。
            """)

    st.markdown(
        f"""
        <p class="muted">{APP_VERSION} · 文件仅存于内存，处理完即释放 · 用毕归档，不留底稿</p>
        </div>
        """,
        unsafe_allow_html=True,
    )

# ============================================================
# 12. 程序入口
# ============================================================
def main():
    init_db()
    init_session_state()
    if "logout" in st.query_params:
        st.session_state.clear()
        st.query_params.clear()
        st.rerun()
    if st.session_state.user:
        main_page()
    else:
        auth_page()

if __name__ == "__main__":
    main()
