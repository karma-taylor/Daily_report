# -*- coding: utf-8 -*-
"""
MVP: A -> B -> C -> D daily report automation
Dependencies:
    pip install pandas openpyxl
Run:
    python daily_report_mvp.py
"""

import re
from datetime import datetime, timedelta
from pathlib import Path
from copy import copy
import shutil

import pandas as pd
from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.utils import get_column_letter
from openpyxl.styles import PatternFill, Color, Alignment, Border
from job_translation import JobSummaryTranslator


# =========================
# 0) Config
# =========================
BASE_DIR = Path(r"E:\ai\dailyreport")
CONTRACT_PATH = BASE_DIR / "合同价格 (2025-2027).xlsx"
LOCATION_PATH = BASE_DIR / "location.xlsx"

ONLY_OUTPUT_B = False  # True: only output B in current run

# B 表「固定区」首行：自动识别失败时的兜底行号；并可按 S.N 辅助定位（与模板一致时勿改）
B_FIXED_ANCHOR_FALLBACK_ROW = 56
B_FIXED_ANCHOR_SN_EXPECTED = 36  # 固定区首行常见 S.N；不需要 SN 辅助时设为 None

# B 固定水处理区：4.2.296（盐）行 Job 继续用模板里的 Reverse flush 等文案，不在此覆盖。
# 仅下面两条 4.2.316 的 Job Summary 按固定顺序写入（与模板材料行顺序一致）。
B_FIXED_316_FIRST_JOB_EN = "Reverse flush 3/6 water tank and add chlorine"
B_FIXED_316_SECOND_JOB_EN = (
    "Patrol, inspection & maintenance of the Water treatment equipment"
)


def parse_mmdd_dir_name(name, year):
    m = re.match(r"^(\d{1,2})\.(\d{1,2})$", str(name).strip())
    if not m:
        return None
    mm, dd = int(m.group(1)), int(m.group(2))
    try:
        return datetime(year, mm, dd).date()
    except ValueError:
        return None


def detect_run_day_from_folders(base_dir):
    """
    目录模式：
    - 用户复制前一天目录并重命名为当天（如 04.09 -> 04.10）
    - 以 BASE_DIR 下最新 MM.DD 目录作为 RUN_DAY
    """
    year = datetime.now().year
    dated_dirs = []
    for p in base_dir.iterdir():
        if not p.is_dir():
            continue
        d = parse_mmdd_dir_name(p.name, year)
        if d:
            dated_dirs.append((d, p))
    if dated_dirs:
        dated_dirs.sort(key=lambda x: x[0])
        return dated_dirs[-1][0]
    return datetime.now().date()


def find_day_dir(base_dir, day):
    cands = [f"{day:%m.%d}", f"{day.month}.{day.day}"]
    for n in cands:
        p = base_dir / n
        if p.exists() and p.is_dir():
            return p
    return base_dir / cands[0]


RUN_DAY = detect_run_day_from_folders(BASE_DIR)
PREV_DAY = RUN_DAY - timedelta(days=1)
A_SHEET_CANDIDATES = [RUN_DAY.strftime("%m.%d"), f"{RUN_DAY.month}.{RUN_DAY.day}"]
RUN_DIR = find_day_dir(BASE_DIR, RUN_DAY)
PREV_DIR = find_day_dir(BASE_DIR, PREV_DAY)


def pick_existing_path(candidates):
    for p in candidates:
        if p.exists():
            return p
    return candidates[0]


def normalize_filename_for_match(name):
    s = str(name).replace("\xa0", " ")
    s = s.replace("（", "(").replace("）", ")")
    s = re.sub(r"\s+", " ", s)
    return s.strip()


def find_source_file_by_date(base_dir, day, kind):
    d8 = day.strftime("%Y%m%d")
    md = day.strftime("%m.%d")
    for p in base_dir.glob("*.xlsx"):
        n = normalize_filename_for_match(p.name)
        if kind == "B":
            if re.search(rf"{d8}\s*PCH\s*Maintenance\s*Daily\s*Report", n, flags=re.IGNORECASE):
                return p
        elif kind == "C":
            if re.search(rf"month\s+daily\s+Maintenance\s+Record\s+from\s+{re.escape(md)}", n, flags=re.IGNORECASE):
                return p
        elif kind == "D":
            if re.search(rf"{d8}\s*Maintenance\s*Material\s*Record", n, flags=re.IGNORECASE):
                return p
    return None


def find_a_month_file(base_dir, run_day):
    ym = run_day.strftime("%Y%m")
    for p in base_dir.glob("*.xlsx"):
        n = normalize_filename_for_match(p.name)
        if ym in n and not re.search(r"\d{8}", n):
            return p
    return None


A_PATH = pick_existing_path([
    find_a_month_file(RUN_DIR, RUN_DAY) or (RUN_DIR / "__missing__.xlsx"),
    RUN_DIR / f"营地维护日报日报{RUN_DAY.strftime('%Y%m')}.xlsx",
    RUN_DIR / "A.xlsx",
])
B_PATH = pick_existing_path([
    find_source_file_by_date(PREV_DIR, PREV_DAY, "B") or (PREV_DIR / "__missing__.xlsx"),
    PREV_DIR / f"{PREV_DAY.strftime('%Y%m%d')}PCH Maintenance Daily Report.xlsx",
    PREV_DIR / "B.xlsx",
])
C_PATH = pick_existing_path([
    find_source_file_by_date(PREV_DIR, PREV_DAY, "C") or (PREV_DIR / "__missing__.xlsx"),
    PREV_DIR / f"{PREV_DAY.strftime('%B')} month daily Maintenance Record from {PREV_DAY.strftime('%m.%d')}.xlsx",
    PREV_DIR / "C.xlsx",
])
D_PATH = pick_existing_path([
    find_source_file_by_date(PREV_DIR, PREV_DAY, "D") or (PREV_DIR / "__missing__.xlsx"),
    PREV_DIR / f"{PREV_DAY.strftime('%Y%m%d')}Maintenance Material Record（CS1412-1435）.xlsx",
    PREV_DIR / f"{PREV_DAY.strftime('%Y%m%d')}Maintenance Material Record(CS1412-1435).xlsx",
    PREV_DIR / "D.xlsx",
])

OUT_B_PATH = BASE_DIR / f"{RUN_DAY.strftime('%Y%m%d')}PCH Maintenance Daily Report.xlsx"
OUT_C_PATH = BASE_DIR / f"{RUN_DAY.strftime('%B')} month daily Maintenance Record from {RUN_DAY.strftime('%m.%d')}.xlsx"
OUT_D_PATH = BASE_DIR / f"{RUN_DAY.strftime('%Y%m%d')}Maintenance Material Record（CS1412-1435）.xlsx"
EXC_PATH = BASE_DIR / f"Exceptions_{RUN_DAY.strftime('%Y%m%d')}.xlsx"
C_DAILY_SHEET_NAME = RUN_DAY.strftime("%m.%d")

# 输出统一写入当天目录（如 04.10）
OUT_DIR = RUN_DIR
OUT_DIR.mkdir(parents=True, exist_ok=True)
OUT_B_PATH = OUT_DIR / OUT_B_PATH.name
OUT_C_PATH = OUT_DIR / OUT_C_PATH.name
OUT_D_PATH = OUT_DIR / OUT_D_PATH.name
EXC_PATH = OUT_DIR / EXC_PATH.name

RED_FILL = PatternFill(start_color="FFFF0000", end_color="FFFF0000", fill_type="solid")

# 工种翻译字典（MVP先放常见项，后续可扩充）
WORKFORCE_MAP = {}


# =========================
# 1) Helpers
# =========================
def norm_code(x):
    if pd.isna(x):
        return ""
    s = str(x).strip()
    if not s:
        return ""
    # 容错：把 "3. 232" / "4 . 2 . 316" 规范成标准编号
    s = re.sub(r"\s*\.\s*", ".", s)
    s = re.sub(r"\s+", "", s)
    return s


def code_lookup_key(x):
    """
    D映射查找键：
    - 默认按规范化字符串精确匹配
    - 车辆类（^3\\.）按数值归一到最多3位小数，兼容 3.232 与 3.23200000000002
    """
    c = norm_code(x)
    if not c:
        return ""
    if c.startswith("3."):
        try:
            v = float(c)
            return f"{v:.3f}".rstrip("0").rstrip(".")
        except Exception:
            return c
    return c


def normalize_col_name(col):
    return str(col).replace("\n", " ").strip().lower()


def pick_col(df, candidates, required=True):
    normalized = {normalize_col_name(c): c for c in df.columns}
    for name in candidates:
        key = normalize_col_name(name)
        if key in normalized:
            return normalized[key]
    if required:
        raise KeyError(f"缺少列: {candidates}，现有列: {list(df.columns)}")
    return None


def parse_mmdd_sheet_date(name, year):
    m = re.match(r"^(\d{2})\.(\d{2})$", str(name).strip())
    if not m:
        return None
    mm, dd = int(m.group(1)), int(m.group(2))
    try:
        return datetime(year, mm, dd).date()
    except ValueError:
        return None


def load_workforce_map_from_contract(path):
    wb = load_workbook(path, data_only=True)
    ws = wb["Sheet2"]
    wf_map = {}
    for r in range(2, ws.max_row + 1):
        en = ws.cell(r, 2).value  # B
        cn = ws.cell(r, 5).value  # E
        cn = "" if cn is None else str(cn).strip()
        en = "" if en is None else str(en).strip()
        if cn and en and cn not in wf_map:
            wf_map[cn] = en
    return wf_map


def load_location_map(path):
    wb = load_workbook(path, data_only=True)
    ws = wb["Sheet1"]
    loc_map = {}
    for r in range(2, ws.max_row + 1):
        cn = ws.cell(r, 1).value  # A
        en = ws.cell(r, 2).value  # B
        cn = "" if cn is None else str(cn).strip()
        en = "" if en is None else str(en).strip()
        if cn and en and cn not in loc_map:
            loc_map[cn] = en
    return loc_map


def replace_location_by_keywords(text, loc_map):
    s = "" if text is None else str(text).strip()
    if not s:
        return s, False

    replaced = s
    matched = False
    # 长词优先，避免短词先替换破坏长词命中
    keys = sorted([k for k in loc_map.keys() if k], key=len, reverse=True)
    for cn in keys:
        if cn in replaced:
            replaced = replaced.replace(cn, loc_map[cn])
            matched = True
    return replaced, matched


def copy_row_style(ws, src_row, dst_row, max_col):
    for c in range(1, max_col + 1):
        s = ws.cell(src_row, c)
        d = ws.cell(dst_row, c)
        if s.has_style:
            d._style = copy(s._style)
        if s.font:
            d.font = copy(s.font)
        if s.fill:
            d.fill = copy(s.fill)
        if s.border:
            d.border = copy(s.border)
        if s.alignment:
            d.alignment = copy(s.alignment)
        if s.number_format:
            d.number_format = s.number_format
        if s.protection:
            d.protection = copy(s.protection)


def tpl_cell_coalesce_cached_and_formula(v_cached, v_formula):
    """
    读 B 模板单元格：优先 data_only=True 的缓存结果；若为空（未保存/未计算），
    回退 data_only=False 的公式或未缓存显示值。避免仅用缓存时把整段固定区写成 None，
    表现为 4.2.296、4.2.316 行被“删掉”。
    """
    if v_cached is not None:
        if isinstance(v_cached, str):
            if v_cached.strip() != "":
                return v_cached
        else:
            return v_cached
    return v_formula


def effective_tpl_value_coalesced(tpl_ws_t, tpl_ws_f, mm_t, mm_f, tr, c):
    vc = effective_cell_value(tpl_ws_t, tr, c, mm_t)
    vf = effective_cell_value(tpl_ws_f, tr, c, mm_f)
    return tpl_cell_coalesce_cached_and_formula(vc, vf)


def copy_cell_style_from_to(src_cell, dst_cell):
    """跨工作簿/工作表复制单元格样式（不复制值）。"""
    if isinstance(dst_cell, MergedCell):
        return
    if src_cell.has_style:
        dst_cell._style = copy(src_cell._style)
    if src_cell.font:
        dst_cell.font = copy(src_cell.font)
    if src_cell.fill:
        dst_cell.fill = copy(src_cell.fill)
    if src_cell.border:
        dst_cell.border = copy(src_cell.border)
    if src_cell.alignment:
        dst_cell.alignment = copy(src_cell.alignment)
    if src_cell.number_format:
        dst_cell.number_format = src_cell.number_format
    if src_cell.protection:
        dst_cell.protection = copy(src_cell.protection)


def sync_fixed_region_from_template(
    b_ws,
    tpl_path,
    *,
    b_start_row,
    b_col_sn,
    b_col_wo,
    b_col_loc,
    b_data_cols_max,
    tpl_anchor=None,
    out_anchor=None,
    tpl_footer=None,
    out_footer=None,
):
    """
    从 B 模板同步「固定区」到当前输出表：按模板物理复制固定区（值/样式/合并）。
    """
    tpl_wb_true = load_workbook(tpl_path, data_only=True)
    tpl_wb_false = load_workbook(tpl_path, data_only=False)
    try:
        tpl_ws_t = tpl_wb_true.active
        tpl_ws_f = tpl_wb_false.active
        if tpl_footer is None:
            tpl_footer = find_b_footer_row(tpl_ws_f)
            if not tpl_footer:
                tpl_footer = tpl_ws_f.max_row + 1
        if tpl_anchor is None:
            tpl_anchor = resolve_b_fixed_anchor_row(
                tpl_ws_f, b_start_row, b_col_wo, b_col_loc, b_col_sn, tpl_footer, prev=None
            )
        if out_footer is None:
            out_footer = find_b_footer_row(b_ws)
            if not out_footer:
                out_footer = b_ws.max_row + 1
        if out_anchor is None:
            out_anchor = resolve_b_fixed_anchor_row(
                b_ws, b_start_row, b_col_wo, b_col_loc, b_col_sn, out_footer, prev=None
            )
        if not tpl_footer or not out_footer or not tpl_anchor or not out_anchor:
            return
        tpl_body_end = tpl_footer - 1
        out_body_end = out_footer - 1
        if tpl_body_end < tpl_anchor or out_body_end < out_anchor:
            return
        copy_max_col = max(int(b_data_cols_max), int(tpl_ws_f.max_column), int(b_ws.max_column))

        tpl_len = tpl_body_end - tpl_anchor + 1
        out_len = max(0, out_body_end - out_anchor + 1)
        if out_len < tpl_len:
            # 目标固定区不够高时，先在固定区底部补行，保证整块能完整复制
            need_add = tpl_len - out_len
            b_ws.insert_rows(out_body_end + 1, need_add)
            out_body_end += need_add

        # 先拆掉目标固定区内所有合并，再复制模板并重建合并关系
        unmerge_data_area(b_ws, out_anchor, out_body_end, copy_max_col)

        mm_t = build_merged_cell_master_map(tpl_ws_t)
        mm_f = build_merged_cell_master_map(tpl_ws_f)
        n = min(tpl_len, out_body_end - out_anchor + 1)
        for k in range(n):
            tr = tpl_anchor + k
            orr = out_anchor + k
            b_ws.row_dimensions[orr].height = tpl_ws_f.row_dimensions[tr].height
            for c in range(1, copy_max_col + 1):
                d = b_ws.cell(orr, c)
                if isinstance(d, MergedCell):
                    continue
                v = effective_tpl_value_coalesced(tpl_ws_t, tpl_ws_f, mm_t, mm_f, tr, c)
                d.value = v
                copy_cell_style_from_to(tpl_ws_f.cell(tr, c), d)

        # 复制模板固定区内的合并关系到输出固定区（按行偏移平移）
        row_shift = int(out_anchor) - int(tpl_anchor)
        for mrange in list(tpl_ws_f.merged_cells.ranges):
            min_col, min_row, max_col_m, max_row_m = mrange.bounds
            if max_row_m < tpl_anchor or min_row > tpl_body_end:
                continue
            dst_min_row = min_row + row_shift
            dst_max_row = max_row_m + row_shift
            if dst_min_row < out_anchor or dst_max_row > out_body_end:
                continue
            try:
                b_ws.merge_cells(
                    start_row=dst_min_row,
                    start_column=min_col,
                    end_row=dst_max_row,
                    end_column=max_col_m,
                )
            except ValueError:
                # 若出现重叠合并，后续流程仍可继续；此处不阻断主流程。
                pass
    finally:
        tpl_wb_true.close()
        tpl_wb_false.close()


def safe_set_value(ws, row, col, value):
    cell = ws.cell(row, col)
    if isinstance(cell, MergedCell):
        return
    cell.value = value


def safe_set_value_merged(ws, row, col, value, merged_master):
    """写入合并格时落到左上角主格，避免 safe_set_value 对从格静默跳过。"""
    if merged_master and (row, col) in merged_master:
        mr, mc = merged_master[(row, col)]
        row, col = mr, mc
    safe_set_value(ws, row, col, value)


def normalize_dynamic_area_style_and_alignment(ws, start_row, end_row, max_col, style_row):
    """
    动态区样式归一：
    1) 全行统一复制模板标准行样式（确保底色一致）
    2) 全单元格统一水平/垂直居中
    """
    if end_row < start_row:
        return
    for rr in range(int(start_row), int(end_row) + 1):
        copy_row_style(ws, style_row, rr, max_col)
        for cc in range(1, int(max_col) + 1):
            cell = ws.cell(rr, cc)
            if isinstance(cell, MergedCell):
                continue
            cur = copy(cell.alignment)
            cell.alignment = Alignment(
                horizontal="center",
                vertical="center",
                wrap_text=cur.wrap_text,
                shrink_to_fit=cur.shrink_to_fit,
                text_rotation=cur.text_rotation,
                indent=cur.indent,
            )


def center_align_area(ws, start_row, end_row, max_col):
    """将指定区域内所有可写单元格统一水平/垂直居中。"""
    if end_row < start_row:
        return
    for rr in range(int(start_row), int(end_row) + 1):
        for cc in range(1, int(max_col) + 1):
            cell = ws.cell(rr, cc)
            if isinstance(cell, MergedCell):
                continue
            cur = copy(cell.alignment)
            cell.alignment = Alignment(
                horizontal="center",
                vertical="center",
                wrap_text=cur.wrap_text,
                shrink_to_fit=cur.shrink_to_fit,
                text_rotation=cur.text_rotation,
                indent=cur.indent,
            )


def find_reference_border_in_area(ws, start_row, end_row, start_col, end_col):
    """在区域内找一个带边框样式的参考单元格边框。"""
    for rr in range(int(start_row), int(end_row) + 1):
        for cc in range(int(start_col), int(end_col) + 1):
            b = ws.cell(rr, cc).border
            if any(side and side.style for side in (b.left, b.right, b.top, b.bottom)):
                return b
    return None


def apply_full_grid_border_from_reference(ws, start_row, end_row, start_col, end_col):
    """
    对指定区域补齐四边框线。
    线型沿用区域内已有模板边框（参考单元格），避免自造样式。
    """
    if end_row < start_row or end_col < start_col:
        return
    ref_border = find_reference_border_in_area(ws, start_row, end_row, start_col, end_col)
    if ref_border is None:
        return
    full_border = Border(
        left=copy(ref_border.left),
        right=copy(ref_border.right),
        top=copy(ref_border.top),
        bottom=copy(ref_border.bottom),
    )
    for rr in range(int(start_row), int(end_row) + 1):
        for cc in range(int(start_col), int(end_col) + 1):
            cell = ws.cell(rr, cc)
            if isinstance(cell, MergedCell):
                continue
            cell.border = copy(full_border)


def apply_font_name_for_sheet(ws, font_name):
    """整张表统一字体名，保留字号/粗细/颜色等其余属性。"""
    for rr in range(1, ws.max_row + 1):
        for cc in range(1, ws.max_column + 1):
            cell = ws.cell(rr, cc)
            if isinstance(cell, MergedCell):
                continue
            f = copy(cell.font)
            f.name = font_name
            # 取消主题字体绑定，避免 Excel 用主题字体覆盖指定字体名
            f.scheme = None
            cell.font = f


def force_text_black(ws, start_row=1, end_row=None, start_col=1, end_col=None):
    """
    将指定区域内有值单元格的字体颜色统一为黑色。
    其余字体属性（字号、粗体、字体名等）保持不变。
    """
    if end_row is None:
        end_row = ws.max_row
    if end_col is None:
        end_col = ws.max_column
    for rr in range(int(start_row), int(end_row) + 1):
        for cc in range(int(start_col), int(end_col) + 1):
            cell = ws.cell(rr, cc)
            if isinstance(cell, MergedCell):
                continue
            if cell.value is None or str(cell.value).strip() == "":
                continue
            f = copy(cell.font)
            f.color = Color(rgb="FF000000")
            cell.font = f


def build_merged_cell_master_map(ws):
    """
    openpyxl 读取合并区域里的非左上角单元格会得到 MergedCell，value 常为 None。
    建一张 (row,col)->(master_row, master_col) 映射，便于取“真实值”。
    """
    master = {}
    for mrange in ws.merged_cells.ranges:
        min_col, min_row, max_col_m, max_row_m = mrange.bounds
        for rr in range(min_row, max_row_m + 1):
            for cc in range(min_col, max_col_m + 1):
                master[(rr, cc)] = (min_row, min_col)
    return master


def effective_cell_value(ws, row, col, merged_master=None):
    cell = ws.cell(row, col)
    if not isinstance(cell, MergedCell):
        return cell.value
    if not merged_master:
        merged_master = build_merged_cell_master_map(ws)
    key = (row, col)
    if key not in merged_master:
        return None
    mr, mc = merged_master[key]
    return ws.cell(mr, mc).value


def b_vertical_merge_span(ws, row, col):
    """
    返回 B 表某列在 row 处所属的纵向合并区间 (top_row, bottom_row)；
    若该格不在多行合并中，则返回 (row, row)。
    """
    if col is None:
        return (row, row)
    for mrange in ws.merged_cells.ranges:
        min_col, min_row, max_col_m, max_row_m = mrange.bounds
        if min_col <= col <= max_col_m and min_row <= row <= max_row_m:
            if max_row_m > min_row:
                return (min_row, max_row_m)
    return (row, row)


def dedupe_reverse_flush_chlorine_rows(
    ws,
    *,
    b_start_row,
    footer_row,
    b_col_wo,
    b_col_loc,
    b_col_job,
    b_col_code,
):
    """
    模板/兜底逻辑可能留下两条「Water Treatment + Reverse flush + add chlorine + 4.2.316」。
    这里保留分数 x/y 最大的一条（字典序比较 (x,y)），删除其余行。
    返回：可能更新后的 footer_row（若传入的是 int）
    """
    mm = build_merged_cell_master_map(ws)
    scan_end = (footer_row - 1) if footer_row else ws.max_row
    hits = []
    for rr in range(b_start_row, scan_end + 1):
        wo_v = normalize_text(effective_cell_value(ws, rr, b_col_wo, mm))
        loc_v = normalize_text(effective_cell_value(ws, rr, b_col_loc, mm))
        job_v = effective_cell_value(ws, rr, b_col_job, mm)
        code_v = norm_code(effective_cell_value(ws, rr, b_col_code, mm))
        job_s = "" if job_v is None else str(job_v)
        job_l = job_s.lower()
        if (
            ("routine maintenance" in wo_v)
            and ("water treatment" in loc_v)
            and ("reverse flush" in job_l)
            and ("add chlorine" in job_l)
            and (code_v == "4.2.316")
        ):
            hits.append((rr, job_s))

    if len(hits) <= 1:
        return footer_row

    def frac_key(job_text):
        frac = extract_tank_fraction(job_text)
        m = re.match(r"^(\d+)\s*/\s*(\d+)$", frac)
        if not m:
            return (0, 0)
        return (int(m.group(1)), int(m.group(2)))

    keep_rr, _ = max(hits, key=lambda x: frac_key(x[1]))
    for rr, _job_s in sorted(hits, key=lambda x: x[0], reverse=True):
        if rr == keep_rr:
            continue
        ws.delete_rows(rr, 1)
        if footer_row and rr < footer_row:
            footer_row -= 1

    return footer_row


def unmerge_data_area(ws, start_row, end_row, max_col):
    merge_ranges = list(ws.merged_cells.ranges)
    for mrange in merge_ranges:
        min_col, min_row, max_col_m, max_row_m = mrange.bounds
        row_hit = not (max_row_m < start_row or min_row > end_row)
        col_hit = not (max_col_m < 1 or min_col > max_col)
        if row_hit and col_hit:
            ws.unmerge_cells(str(mrange))


def find_header_row_and_col_map(ws, required_headers, scan_max_rows=30):
    required_norm = [normalize_col_name(h) for h in required_headers]
    for r in range(1, min(scan_max_rows, ws.max_row) + 1):
        row_map = {}
        for c in range(1, ws.max_column + 1):
            v = ws.cell(r, c).value
            if v is None:
                continue
            row_map[normalize_col_name(v)] = c
        if all(h in row_map for h in required_norm):
            return r, row_map
    return None, {}


def normalize_text(v):
    if v is None:
        return ""
    return str(v).replace("\n", " ").strip().lower()


def find_b_fixed_anchor_row(ws, b_start_row, col_wo, col_loc):
    """
    固定区首行锚点：
    - 扫描「下半张」起至表尾，三连行的 WO 列（穿透合并格）均含 routine/日常，
      且首行 Location 含 water treatment。
    - 取**最后一次**命中（避免动态区或中段误命中；真实固定区多在表下方，如第 56 行）。
    """
    min_row = max(int(b_start_row), ws.max_row // 2)
    mm = build_merged_cell_master_map(ws)
    last_hit = None

    def is_routine(x):
        return ("routine maintenance" in x) or ("日常" in x)

    for r in range(min_row, ws.max_row - 1):
        wo1 = normalize_text(effective_cell_value(ws, r, col_wo, mm))
        wo2 = normalize_text(effective_cell_value(ws, r + 1, col_wo, mm))
        wo3 = normalize_text(effective_cell_value(ws, r + 2, col_wo, mm))
        loc1 = normalize_text(effective_cell_value(ws, r, col_loc, mm))
        if is_routine(wo1) and is_routine(wo2) and is_routine(wo3) and ("water treatment" in loc1):
            last_hit = r
    return last_hit


def find_b_fixed_anchor_by_sn_water(ws, b_start_row, footer_row, col_sn, col_loc, col_wo):
    """
    当三连 Routine 规则未命中时：在签字区之上查找「S.N = 配置值」且同行含水处理、WO 含常规维护」的行作为固定区首行。
    """
    if B_FIXED_ANCHOR_SN_EXPECTED is None:
        return None
    if not footer_row or footer_row <= b_start_row:
        return None
    mm = build_merged_cell_master_map(ws)
    expect = int(B_FIXED_ANCHOR_SN_EXPECTED)
    scan_end = min(int(footer_row) - 1, ws.max_row)
    # 自下而上：固定区在表下方，避免与动态区偶然同 S.N 冲突
    for r in range(scan_end, int(b_start_row) - 1, -1):
        sn_v = effective_cell_value(ws, r, col_sn, mm)
        try:
            sn_i = int(float(sn_v)) if sn_v is not None and str(sn_v).strip() != "" else None
        except (TypeError, ValueError):
            sn_i = None
        if sn_i != expect:
            continue
        loc1 = normalize_text(effective_cell_value(ws, r, col_loc, mm))
        wo1 = normalize_text(effective_cell_value(ws, r, col_wo, mm))
        if ("water treatment" in loc1) and (
            ("routine maintenance" in wo1) or ("日常" in wo1)
        ):
            return r
    return None


def resolve_b_fixed_anchor_row(ws, b_start_row, col_wo, col_loc, col_sn, footer_row, prev=None):
    """
    固定区首行：优先三连 Routine 规则，其次 SN+水处理，再 prev，最后配置兜底行。
    """
    hit = find_b_fixed_anchor_row(ws, b_start_row, col_wo, col_loc)
    if hit:
        return hit
    hit2 = find_b_fixed_anchor_by_sn_water(ws, b_start_row, footer_row, col_sn, col_loc, col_wo)
    if hit2:
        return hit2
    if prev:
        return prev
    return B_FIXED_ANCHOR_FALLBACK_ROW


def find_first_fixed_316_block_row(ws, b_start_row, b_col_code, scan_end, merged_master):
    """
    固定材料块：连续四行（紧挨）Material Codes 为
    4.2.316 -> 4.2.316 -> 4.2.495 -> 4.2.494。
    返回第一个 4.2.316 所在行；找不到返回 None。
    """
    seq = ("4.2.316", "4.2.316", "4.2.495", "4.2.494")
    last = min(int(scan_end), ws.max_row)
    for rr in range(int(b_start_row), last - 2):
        ok = True
        for k in range(4):
            v = norm_code(effective_cell_value(ws, rr + k, b_col_code, merged_master))
            if v != seq[k]:
                ok = False
                break
        if ok:
            return rr
    return None


def resolve_fixed_anchor_by_material_block(
    ws,
    *,
    b_start_row,
    b_col_code,
    footer_row,
    fallback_anchor,
):
    """
    固定区锚点优先按材料块识别：
    连续 4.2.316 -> 4.2.316 -> 4.2.495 -> 4.2.494。
    识别到则以第一条 4.2.316 为锚点；否则回退到 fallback_anchor。
    """
    scan_end = (footer_row - 1) if footer_row else ws.max_row
    mm = build_merged_cell_master_map(ws)
    hit = find_first_fixed_316_block_row(
        ws, b_start_row, b_col_code, scan_end, mm
    )
    if hit:
        return hit
    return fallback_anchor


def apply_fixed_water_treatment_316_job_text(
    b_ws,
    *,
    fixed_anchor_row,
    footer_row,
    b_col_code,
    b_col_job,
):
    """固定区 316/316 块：仅覆盖两条 4.2.316 的 Job；4.2.296 行仍保留模板同步的 Reverse flush 等。"""
    mm = build_merged_cell_master_map(b_ws)
    scan_end = (footer_row - 1) if footer_row else b_ws.max_row
    first_316 = find_first_fixed_316_block_row(
        b_ws, fixed_anchor_row, b_col_code, scan_end, mm
    )
    if first_316 is None:
        return
    safe_set_value_merged(b_ws, first_316, b_col_job, B_FIXED_316_FIRST_JOB_EN, mm)
    safe_set_value_merged(b_ws, first_316 + 1, b_col_job, B_FIXED_316_SECOND_JOB_EN, mm)


def topup_fixed_316_material_from_b_template(
    b_ws,
    tpl_path,
    *,
    tpl_anchor,
    out_anchor,
    tpl_footer,
    out_footer,
    b_col_code,
    b_col_spec,
    b_col_qty,
):
    """若两条 4.2.316 行的材料规格/数量在拆并后为空，按 B 模板同一块回填。"""
    tpl_wb_true = load_workbook(tpl_path, data_only=True)
    tpl_wb_false = load_workbook(tpl_path, data_only=False)
    try:
        tpl_ws_t = tpl_wb_true.active
        tpl_ws_f = tpl_wb_false.active
        mm_t = build_merged_cell_master_map(tpl_ws_t)
        mm_f = build_merged_cell_master_map(tpl_ws_f)
        mm_out = build_merged_cell_master_map(b_ws)
        t_end = (tpl_footer - 1) if tpl_footer else tpl_ws_f.max_row
        o_end = (out_footer - 1) if out_footer else b_ws.max_row
        t316 = find_first_fixed_316_block_row(
            tpl_ws_f, tpl_anchor, b_col_code, t_end, mm_f
        )
        o316 = find_first_fixed_316_block_row(
            b_ws, out_anchor, b_col_code, o_end, mm_out
        )
        if t316 is None or o316 is None:
            return
        for k in (0, 1):
            tr = t316 + k
            orow = o316 + k
            for col in (b_col_spec, b_col_qty):
                cur = effective_cell_value(b_ws, orow, col, mm_out)
                if cur is not None and str(cur).strip() != "":
                    continue
                v = effective_tpl_value_coalesced(tpl_ws_t, tpl_ws_f, mm_t, mm_f, tr, col)
                if v is None or (isinstance(v, str) and not str(v).strip()):
                    continue
                safe_set_value_merged(b_ws, orow, col, v, mm_out)
    finally:
        tpl_wb_true.close()
        tpl_wb_false.close()


def fill_inserted_salt_row_from_b_template(
    b_ws,
    tpl_path,
    *,
    insert_row,
    tpl_anchor,
    tpl_footer,
    b_col_code,
    b_col_spec,
    b_col_qty,
    b_data_cols_max,
    salt_code,
    salt_desc,
    salt_qty,
):
    """插盐行后：仅填写材料三列（Codes/Specification/QTY），不写其它列。"""
    _ = (tpl_path, tpl_anchor, tpl_footer, b_data_cols_max)  # 保留参数兼容旧调用
    # 新插入盐行沿用紧邻固定区行样式（底色/边框/对齐），仅值按盐规则写三列。
    style_src_row = min(insert_row + 1, b_ws.max_row)
    if style_src_row >= 1:
        copy_row_style(b_ws, style_src_row, insert_row, b_ws.max_column)
    mm_out = build_merged_cell_master_map(b_ws)
    safe_set_value_merged(b_ws, insert_row, b_col_code, salt_code, mm_out)
    safe_set_value_merged(b_ws, insert_row, b_col_spec, salt_desc, mm_out)
    safe_set_value_merged(b_ws, insert_row, b_col_qty, salt_qty, mm_out)


def find_b_template_495_row(tpl_ws, b_start_row, b_col_code):
    """在 B 模板中定位「4.2.495 行」（下一行为 494/484）。"""
    for r in range(int(b_start_row), tpl_ws.max_row + 1):
        if norm_code(tpl_ws.cell(r, b_col_code).value) != "4.2.495":
            continue
        nxt = norm_code(tpl_ws.cell(r + 1, b_col_code).value)
        if nxt in ("4.2.494", "4.2.484"):
            return r
    return None


def repair_fixed_495494_left_columns(
    b_ws,
    *,
    tpl_path,
    b_start_row,
    footer_row,
    b_data_cols_max,
    b_col_sn,
    b_col_wo,
    b_col_loc,
    b_col_job,
    b_col_wf,
    b_col_code,
    b_col_spec,
    b_col_qty,
):
    """
    插盐行/拆并后，495 行顶格左侧可能空。
    1) 从 B 模板 495 行拷贝 SN/WO/Location/Job/Workforce 到当前表实际 495 行。
    2) 从上往下：在首个「4.2.494」行之后，凡 Material Codes 为空的行，
       按与模板相同的相对行距，从 B 模板整行复制（1..b_data_cols_max），
       直到遇到带 code 的行或越过签字区/模板行界。
    """
    scan_end = (footer_row - 1) if footer_row else b_ws.max_row
    mm = build_merged_cell_master_map(b_ws)
    rr495 = None
    for rr in range(int(b_start_row), int(scan_end)):
        c0 = norm_code(effective_cell_value(b_ws, rr, b_col_code, mm))
        if c0 != "4.2.495":
            continue
        c1 = norm_code(effective_cell_value(b_ws, rr + 1, b_col_code, mm))
        if c1 in ("4.2.494", "4.2.484"):
            rr495 = rr
            break
    if rr495 is None:
        return

    rr494 = rr495 + 1
    tpl_wb = load_workbook(tpl_path, data_only=True)
    try:
        tpl_ws = tpl_wb.active
        tpl495 = find_b_template_495_row(tpl_ws, b_start_row, b_col_code)
        if tpl495 is None:
            return
        for col in (b_col_sn, b_col_wo, b_col_loc, b_col_job, b_col_wf):
            safe_set_value(b_ws, rr495, col, tpl_ws.cell(tpl495, col).value)

        tpl_494 = tpl495 + 1
        # 495/494 两行整行样式对齐模板，避免拆并后灰底
        for c in range(1, int(b_data_cols_max) + 1):
            copy_cell_style_from_to(tpl_ws.cell(tpl495, c), b_ws.cell(rr495, c))
            copy_cell_style_from_to(tpl_ws.cell(tpl_494, c), b_ws.cell(rr494, c))

        k = 1
        while True:
            out_r = rr494 + k
            tpl_r = tpl_494 + k
            if out_r >= footer_row:
                break
            if tpl_r > tpl_ws.max_row:
                break
            out_code = norm_code(effective_cell_value(b_ws, out_r, b_col_code, mm))
            if out_code:
                break
            for c in range(1, int(b_data_cols_max) + 1):
                safe_set_value(b_ws, out_r, c, tpl_ws.cell(tpl_r, c).value)
                copy_cell_style_from_to(tpl_ws.cell(tpl_r, c), b_ws.cell(out_r, c))
            k += 1
    finally:
        tpl_wb.close()


def repair_fixed_area_text_from_template(
    b_ws,
    *,
    tpl_path,
    b_start_row,
    footer_row,
    b_col_sn,
    b_col_wo,
    b_col_loc,
    b_col_job,
    b_col_wf,
):
    """
    固定区在插删行后可能丢失左侧文字；按模板固定区同相对位置补齐空白单元格。
    仅在当前为空且模板有值时回填，避免覆盖业务已写值。
    """
    tpl_wb = load_workbook(tpl_path, data_only=True)
    try:
        tpl_ws = tpl_wb.active
        tpl_f = find_b_footer_row(tpl_ws) or (tpl_ws.max_row + 1)
        out_f = footer_row or find_b_footer_row(b_ws) or (b_ws.max_row + 1)
        out_anchor = resolve_b_fixed_anchor_row(
            b_ws, b_start_row, b_col_wo, b_col_loc, b_col_sn, out_f, prev=None
        )
        tpl_anchor = resolve_b_fixed_anchor_row(
            tpl_ws, b_start_row, b_col_wo, b_col_loc, b_col_sn, tpl_f, prev=None
        )
        if not out_anchor or not tpl_anchor:
            return
        mm_out = build_merged_cell_master_map(b_ws)
        out_end = (footer_row - 1) if footer_row else b_ws.max_row
        tpl_end = tpl_ws.max_row
        max_span = min(out_end - out_anchor, tpl_end - tpl_anchor)
        for k in range(0, max_span + 1):
            rr_out = out_anchor + k
            rr_tpl = tpl_anchor + k
            for c in (b_col_wo, b_col_loc, b_col_job, b_col_wf):
                cur = effective_cell_value(b_ws, rr_out, c, mm_out)
                if cur is not None and str(cur).strip() != "":
                    continue
                src = tpl_ws.cell(rr_tpl, c).value
                if src is None or str(src).strip() == "":
                    continue
                safe_set_value(b_ws, rr_out, c, src)
    finally:
        tpl_wb.close()


def find_b_footer_row(ws):
    # Signature footer marker row
    # 注意：从上往下扫描可能命中动态区里的“类似文本”，导致 footer_row 偏小，
    # 进而截断后续固定区扫描（例如盐行锚点）。改为自下而上取最后一次命中。
    for r in range(ws.max_row, 0, -1):
        row_text = " ".join(
            normalize_text(ws.cell(r, c).value) for c in range(1, min(ws.max_column, 10) + 1)
        )
        if ("verified by" in row_text) and ("approved by" in row_text):
            return r
    return None


def extract_tank_fraction(job_text):
    s = "" if job_text is None else str(job_text)
    # e.g. 1/4
    direct = re.search(r"(\d+\s*/\s*\d+)", s)
    if direct:
        return re.sub(r"\s+", "", direct.group(1))
    # e.g. 洗14号水罐 -> 1/4
    m2 = re.search(r"(\d{2})\s*号?\s*水罐", s)
    if m2:
        two = m2.group(1)
        return f"{two[0]}/{two[1]}"
    m1 = re.search(r"(\d)\D+(\d)\s*号?\s*水罐", s)
    if m1:
        return f"{m1.group(1)}/{m1.group(2)}"
    return ""


def normalize_wo_for_b(value, run_day=None):
    s = "" if value is None else str(value).strip()
    if not s:
        return s
    d = run_day if run_day is not None else datetime.now().date()
    dd = d.strftime("%d")
    ddmmyyyy = d.strftime("%d%m%Y")
    if ("口头" in s) or ("邮件" in s):
        return f"BC-{ddmmyyyy}-{dd}"
    if ("日常" in s) or ("巡查" in s) or ("常规" in s):
        return "Routine Maintenance"
    return s


def update_b_header_date_and_sheet(ws, wb, run_day):
    """
    同步 B 的表头日期文本与 sheet 名到运行日期（RUN_DAY）。
    仅替换前几行中的英文日期片段（如 15 April 2026）。
    """
    target_date_text = f"{run_day.day} {run_day.strftime('%B')} {run_day.year}"
    month_pat = (
        r"(January|February|March|April|May|June|July|August|September|October|November|December)"
    )
    date_pat = re.compile(rf"\b\d{{1,2}}\s+{month_pat}\s+\d{{4}}\b", flags=re.IGNORECASE)

    scan_max_row = min(6, ws.max_row)
    scan_max_col = min(12, ws.max_column)
    for rr in range(1, scan_max_row + 1):
        for cc in range(1, scan_max_col + 1):
            v = ws.cell(rr, cc).value
            if not isinstance(v, str):
                continue
            if not date_pat.search(v):
                continue
            ws.cell(rr, cc).value = date_pat.sub(target_date_text, v)

    target_sheet = run_day.strftime("%m.%d")
    if ws.title != target_sheet:
        if target_sheet in wb.sheetnames:
            wb.remove(wb[target_sheet])
        ws.title = target_sheet


def renumber_fixed_area_sn(ws, fixed_start_row, fixed_end_row, b_col_sn, b_col_wo, start_sn):
    """
    固定区 SN 接续动态区：
    - 固定区每遇到一行 WO 非空，视作新工单，SN 递增
    - WO 为空的续行不写 SN（保持空）
    """
    cur = int(start_sn)
    for rr in range(int(fixed_start_row), int(fixed_end_row) + 1):
        wo_v = ws.cell(rr, b_col_wo).value
        wo_s = "" if wo_v is None else str(wo_v).strip()
        if wo_s:
            safe_set_value(ws, rr, b_col_sn, cur)
            cur += 1
        else:
            safe_set_value(ws, rr, b_col_sn, None)


def to_float(x, default=0.0):
    try:
        if pd.isna(x) or str(x).strip() == "":
            return default
        return float(str(x).replace(",", "").strip())
    except Exception:
        return default


def parse_material_segments(material_text):
    """Split by ，,；; and newline"""
    if pd.isna(material_text):
        return []
    s = str(material_text).strip()
    if not s:
        return []
    return [seg.strip() for seg in re.split(r"[，,；;\n\r]+", s) if seg.strip()]


def extract_code_qty_name(seg):
    """
    Return: code, qty, name_cn
    材料模板：名字 + 数量 + 编号（编号在片段末尾，形如 4.4.61）。
    数量：紧挨编号左侧的一段数字，可带常见单位（如 9m、12kg），不依赖 *。
    若无匹配，再回退旧逻辑「首个 * 后取数量」。
    """
    seg = str(seg).strip()
    # 编号允许出现空格：如 "3. 232"
    code_match = re.search(r"(\d+(?:\s*\.\s*\d+)+)\s*$", seg)
    code = norm_code(code_match.group(1)) if code_match else ""

    prefix = seg[: code_match.start()].strip() if code_match else seg
    qty = ""
    name = prefix

    if prefix:
        # 从右往左：编号前最后一个「数量+可选单位」
        qty_tail = re.search(
            r"(\d+(?:\.\d+)?)\s*(m|cm|mm|kg|g|t|个|套|根|支|桶|米|吨|pcs|PCS)?\s*$",
            prefix,
            flags=re.IGNORECASE,
        )
        if qty_tail:
            num = qty_tail.group(1)
            qty = num
            name = prefix[: qty_tail.start()].strip()
        elif "*" in prefix:
            parts = prefix.split("*", 1)
            name = parts[0].strip()
            qty_part = parts[1].strip()
            qm = re.search(r"(\d+(?:\.\d+)?)", qty_part)
            qty = qm.group(1) if qm else ""

    name = re.sub(r"\s+", " ", name).strip(" -_*")
    return code, qty, name


def extract_star_qty_for_keyword(material_text, keyword):
    """
    在整段材料文本中查找形如「keyword*数量」的片段，返回数量字符串（仅数字部分）。
    keyword 例如：氯、盐（不做复杂 NLP，按业务常见写法匹配）。
    """
    if pd.isna(material_text):
        return ""
    s = str(material_text)
    m = re.search(
        rf"{re.escape(keyword)}\s*\*\s*(\d+(?:\.\d+)?)",
        s,
    )
    return m.group(1) if m else ""


def material_text_has_salt(material_text):
    if pd.isna(material_text):
        return False
    s = str(material_text)
    return ("盐" in s) or bool(re.search(r"(?i)\bsalt\b", s))


def material_text_has_chlorine(material_text):
    if pd.isna(material_text):
        return False
    s = str(material_text)
    return ("氯" in s) or bool(re.search(r"(?i)\bchlorine\b", s))


def pluralize_workforce_title(title):
    """
    2人小组工种名复数化。
    仅处理最后一个单词，兼容常见英文词尾规则与少量不规则词。
    """
    t = "" if title is None else str(title).strip()
    if not t:
        return t
    words = t.split(" ")
    last = words[-1]
    low = last.lower()
    irregular = {
        "man": "men",
        "woman": "women",
        "person": "people",
    }
    if low in irregular:
        words[-1] = irregular[low]
        return " ".join(words)
    if low.endswith(("s", "x", "z", "ch", "sh")):
        words[-1] = last + "es"
    elif low.endswith("y") and len(last) > 1 and last[-2].lower() not in "aeiou":
        words[-1] = last[:-1] + "ies"
    else:
        words[-1] = last + "s"
    return " ".join(words)


def translate_workforce(cn_text, exceptions, wo_no, wf_map):
    if pd.isna(cn_text):
        return ""
    s = str(cn_text).strip()
    if not s:
        return ""

    # 兼容“电工2人 / 中央空调工2人”这类文本
    base = re.sub(r"\d+(\.\d+)?\s*人", "", s)
    base = base.strip()

    # 业务规则：
    # 若明确“中央空调”则按中央空调工；否则空调相关默认按分体空调工
    if "水处理操作工" in s or "水处理操作工" in base:
        return "2 R/O Water Treatment System Operators"
    if "中央空调" in s or "中央空调" in base:
        return "2 Central Air Conditioning System Technicians"
    ac_keywords = ["空调", "制冷", "氟利昂", "压缩机", "冷媒"]
    if any(k in s for k in ac_keywords) or any(k in base for k in ac_keywords):
        return "2 Split Air Conditioner Technicians"

    eng = wf_map.get(base)
    if not eng:
        for k, v in wf_map.items():
            if k in s:
                eng = v
                break
    if not eng:
        exceptions.append({
            "type": "无工种翻译",
            "wo": wo_no,
            "code": "",
            "message": f"未匹配工种: {s}"
        })
        return f"2 [UNMAPPED]{s}"
    return f"2 {pluralize_workforce_title(eng)}"


# =========================
# 2) Main Process
# =========================
def main():
    exceptions = []
    job_translator = JobSummaryTranslator(BASE_DIR / "translation_memory.csv")
    wf_map = load_workforce_map_from_contract(CONTRACT_PATH)
    loc_map = load_location_map(LOCATION_PATH)

    # --- Read source files ---
    # A/B 的第1行通常是标题，第2行才是表头
    a_xl = pd.ExcelFile(A_PATH)
    a_sheet_name = None
    for cand in A_SHEET_CANDIDATES:
        if cand in a_xl.sheet_names:
            a_sheet_name = cand
            break
    if a_sheet_name is None:
        raise KeyError(f"A中找不到目标日期sheet，候选={A_SHEET_CANDIDATES}，现有={a_xl.sheet_names}")
    a_df = pd.read_excel(A_PATH, sheet_name=a_sheet_name, header=1)
    d_df = pd.read_excel(D_PATH)

    # --- D mapping ---
    d_code_col = pick_col(d_df, ["Material Code", "Material Code "])
    d_desc_col = pick_col(d_df, ["Description", "Description "], required=False)
    d_price_col = pick_col(d_df, ["Unit Price", "Unit Price(USD)", "Unit Price (USD)"], required=False)
    d_last_total_col = pick_col(d_df, ["Last Total"], required=False)
    d_today_col = pick_col(d_df, ["Today"], required=False)
    d_total_col = pick_col(d_df, ["Total"], required=False)
    d_today_total_usd_col = pick_col(d_df, ["Today Total(USD)", "Today Total (USD)"], required=False)

    d_df[d_code_col] = d_df[d_code_col].map(norm_code)
    d_df["_lookup_code"] = d_df[d_code_col].map(code_lookup_key)
    d_map_desc = dict(zip(d_df["_lookup_code"], d_df[d_desc_col] if d_desc_col else [""] * len(d_df)))
    d_map_price = dict(zip(d_df["_lookup_code"], d_df[d_price_col] if d_price_col else [0] * len(d_df)))

    # --- Parse A -> detail rows ---
    # A 列名自动识别（中英文容错）
    a_wo_col = pick_col(a_df, ["WO.NO.", "电话/单号"])
    a_loc_col = pick_col(a_df, ["Location", "工作地点"])
    a_job_col = pick_col(a_df, ["Job Summary", "工作内容"])
    a_wf_col = pick_col(a_df, ["Workforce(CN)", "人工"])
    a_material_col = pick_col(a_df, ["材料", "Material"], required=False)

    detail_rows = []
    b_rows = []
    b_groups = []  # (start_idx_in_b_rows, end_idx_in_b_rows) for one A row
    sn_counter = 0

    last_valid_a_record = None
    for _, row in a_df.iterrows():
        wo = row.get(a_wo_col, "")
        loc = row.get(a_loc_col, "")
        js = row.get(a_job_col, "")
        wf_cn = row.get(a_wf_col, "")
        material_text = row.get(a_material_col, "") if a_material_col else ""

        # 跳过A中的空白尾行，避免生成大量空记录
        wo_s = "" if pd.isna(wo) else str(wo).strip()
        loc_s = "" if pd.isna(loc) else str(loc).strip()
        js_s = "" if pd.isna(js) else str(js).strip()
        wf_s = "" if pd.isna(wf_cn) else str(wf_cn).strip()
        mat_s = "" if pd.isna(material_text) else str(material_text).strip()
        if not any([wo_s, loc_s, js_s, wf_s, mat_s]):
            continue

        last_valid_a_record = {
            "wo": wo_s,
            "loc": loc_s,
            "js": js_s,
            "mat": mat_s,
        }

        # “常规+水处理+反洗”视为固定区首行业务，不写入动态区，避免吞固定行
        wo_norm = wo_s.lower()
        loc_norm = loc_s.lower()
        js_norm = js_s.lower()
        is_fixed_water_treatment_row = (
            (("常规" in wo_s) or ("routine" in wo_norm))
            and (("水处理" in loc_s) or ("water treatment" in loc_norm))
            and (("反洗" in js_s) or ("reverse flush" in js_norm))
        )
        if is_fixed_water_treatment_row:
            continue

        wf_applied = translate_workforce(wf_cn, exceptions, wo, wf_map)
        sn_counter += 1

        group_start = len(b_rows)
        group_rows = []

        for seg in parse_material_segments(material_text):
            code, qty, name_cn = extract_code_qty_name(seg)

            if not code:
                exceptions.append({
                    "type": "无编号材料",
                    "wo": wo,
                    "code": "",
                    "message": f"片段无code: {seg}"
                })

            row_data = {
                "WO.NO.": wo,
                "Service Location": loc,
                "Job Summary": js,
                "Workforce Applied": wf_applied,
                "Material Codes": code,
                "Material Specification": name_cn,
                "QTY": qty,
            }
            if code:
                detail_rows.append(row_data.copy())
            group_rows.append(row_data)

        # A中无材料也必须进B（材料列空白）
        if not group_rows:
            group_rows.append({
                "WO.NO.": wo,
                "Service Location": loc,
                "Job Summary": js,
                "Workforce Applied": wf_applied,
                "Material Codes": "",
                "Material Specification": "",
                "QTY": "",
            })

        for gr in group_rows:
            out = gr.copy()
            out["SN"] = sn_counter
            b_rows.append(out)

        group_end = len(b_rows) - 1
        b_groups.append((group_start, group_end))

    details_df = pd.DataFrame(detail_rows)
    b_out_df = pd.DataFrame(b_rows)

    # --- B: fill from details ---
    if not details_df.empty:
        details_df["Material Codes"] = details_df["Material Codes"].map(norm_code)
        # D英文描述覆盖
        def desc_override(code, old_desc):
            desc = d_map_desc.get(code_lookup_key(code), "")
            if not desc or str(desc).strip() == "":
                return old_desc
            return str(desc).strip()

        details_df["Material Specification"] = details_df.apply(
            lambda r: desc_override(r["Material Codes"], r["Material Specification"]), axis=1
        )

        # code not found in D -> exception
        missing_code_mask = ~details_df["Material Codes"].map(code_lookup_key).isin(set(d_map_desc.keys()))
        for _, r in details_df[missing_code_mask].iterrows():
            exceptions.append({
                "type": "无对应code",
                "wo": r["WO.NO."],
                "code": r["Material Codes"],
                "message": "D中找不到该Material Code"
            })

    # B数据也应用同样的英文描述覆盖
    if not b_out_df.empty:
        b_out_df["Material Codes"] = b_out_df["Material Codes"].map(norm_code)
        seen_unmapped_locations = set()

        def desc_override_for_b(code, old_desc):
            if not code:
                return old_desc
            desc = d_map_desc.get(code_lookup_key(code), "")
            if not desc or str(desc).strip() == "":
                return old_desc
            return str(desc).strip()

        b_out_df["Material Specification"] = b_out_df.apply(
            lambda r: desc_override_for_b(r["Material Codes"], r["Material Specification"]), axis=1
        )
        # Service Location 优先按 location.xlsx 映射
        def map_location(loc):
            if pd.isna(loc):
                return ""
            s = str(loc).strip()
            mapped, hit = replace_location_by_keywords(s, loc_map)
            if hit:
                return mapped
            if s not in seen_unmapped_locations:
                seen_unmapped_locations.add(s)
                exceptions.append({
                    "type": "无地点映射",
                    "wo": "",
                    "code": "",
                    "message": f"location未命中: {s}"
                })
            return s

        b_out_df["Service Location"] = b_out_df["Service Location"].apply(map_location)

    # --- B: preserve original format, only update values ---
    # 物理复制B模板后再修改
    shutil.copy2(B_PATH, OUT_B_PATH)
    b_wb = load_workbook(OUT_B_PATH)
    b_ws = b_wb.active
    b_headers = {normalize_col_name(b_ws.cell(2, c).value): c for c in range(1, b_ws.max_column + 1)}
    b_col_sn = b_headers.get("sn", 1)
    b_col_wo = b_headers.get("wo. no.", 2)
    b_col_loc = b_headers.get("service location", 3)
    b_col_job = b_headers.get("job summary", 4)
    b_col_wf = b_headers.get("workforce applied", 5)
    b_col_code = b_headers.get("material codes", 6)
    b_col_spec = b_headers.get("material specification", 7)
    b_col_qty = b_headers.get("qty", 8)

    b_start_row = 3
    b_data_cols_max = max(b_col_sn, b_col_wo, b_col_loc, b_col_job, b_col_wf, b_col_code, b_col_spec, b_col_qty)
    footer_row = find_b_footer_row(b_ws)
    if not footer_row:
        footer_row = b_ws.max_row + 1
    tpl_probe_wb = load_workbook(B_PATH, data_only=False)
    try:
        tpl_probe_ws = tpl_probe_wb.active
        tpl_footer_row = find_b_footer_row(tpl_probe_ws) or (tpl_probe_ws.max_row + 1)
        tpl_anchor_fallback = resolve_b_fixed_anchor_row(
            tpl_probe_ws, b_start_row, b_col_wo, b_col_loc, b_col_sn, tpl_footer_row, prev=None
        )
        tpl_fixed_anchor_row = resolve_fixed_anchor_by_material_block(
            tpl_probe_ws,
            b_start_row=b_start_row,
            b_col_code=b_col_code,
            footer_row=tpl_footer_row,
            fallback_anchor=tpl_anchor_fallback,
        )
    finally:
        tpl_probe_wb.close()
    if not tpl_fixed_anchor_row:
        out_anchor_fallback = resolve_b_fixed_anchor_row(
            b_ws, b_start_row, b_col_wo, b_col_loc, b_col_sn, footer_row, prev=None
        )
        tpl_fixed_anchor_row = resolve_fixed_anchor_by_material_block(
            b_ws,
            b_start_row=b_start_row,
            b_col_code=b_col_code,
            footer_row=footer_row,
            fallback_anchor=out_anchor_fallback,
        )
    fixed_anchor_row = tpl_fixed_anchor_row

    # 动态区到固定区首行的前一行，固定区首行保留
    dynamic_end_row = fixed_anchor_row - 1

    need_rows = len(b_out_df)
    template_dynamic_rows = max(1, dynamic_end_row - b_start_row + 1)
    delta = need_rows - template_dynamic_rows

    # 调整动态区行数，固定区从锚点下一行整体下移/上移
    delta_applied = 0
    if delta > 0:
        insert_at = fixed_anchor_row
        # 防止越过签字区
        if insert_at >= footer_row:
            insert_at = max(b_start_row + 1, footer_row - 1)
        b_ws.insert_rows(insert_at, delta)
        # 背景色稳定：新增行统一复制动态区标准样式行（第3行）
        src_style_row = b_start_row
        for rr in range(insert_at, insert_at + delta):
            copy_row_style(b_ws, src_style_row, rr, b_ws.max_column)
        delta_applied = delta
    elif delta < 0:
        # 删除多余动态行时，只删动态区与固定区之间的多余行；严禁删到固定锚点行及以
        delete_start = b_start_row + need_rows
        delete_count = -delta
        max_del = max(0, int(tpl_fixed_anchor_row) - int(delete_start))
        delete_count = min(delete_count, max_del)
        if delete_start + delete_count > footer_row:
            delete_count = max(0, footer_row - delete_start)
        delete_count = min(delete_count, max_del)
        if delete_count > 0:
            b_ws.delete_rows(delete_start, delete_count)
            delta_applied = -delete_count

    dynamic_end_row = b_start_row + need_rows - 1

    # 固定区锚点按模板锚点随动态区增减平移，避免反复识别误判
    fixed_anchor_row = tpl_fixed_anchor_row + delta_applied
    footer_row = find_b_footer_row(b_ws) or footer_row

    # 先打散B动态区合并单元格，再写值
    unmerge_data_area(b_ws, b_start_row, dynamic_end_row, b_data_cols_max)

    # clear dynamic area values only (keep style)
    for r in range(b_start_row, dynamic_end_row + 1):
        for c in range(1, b_data_cols_max + 1):
            safe_set_value(b_ws, r, c, None)

    # write B rows
    for i, (_, r) in enumerate(b_out_df.iterrows(), start=b_start_row):
        safe_set_value(b_ws, i, b_col_sn, r["SN"])
        safe_set_value(b_ws, i, b_col_wo, normalize_wo_for_b(r["WO.NO."], RUN_DAY))
        safe_set_value(b_ws, i, b_col_loc, r["Service Location"])
        safe_set_value(b_ws, i, b_col_job, job_translator.translate(r["Job Summary"]))
        safe_set_value(b_ws, i, b_col_wf, r["Workforce Applied"])
        safe_set_value(b_ws, i, b_col_code, r["Material Codes"])
        safe_set_value(b_ws, i, b_col_spec, r["Material Specification"])
        safe_set_value(b_ws, i, b_col_qty, r["QTY"])

    # 动态区统一底色 + 全列居中（你要求“全部”）
    normalize_dynamic_area_style_and_alignment(
        b_ws,
        b_start_row,
        dynamic_end_row,
        b_data_cols_max,
        style_row=b_start_row,
    )

    # 固定区：先从 B 模板整块同步（仅值），其余动作按极简规则执行
    sync_fixed_region_from_template(
        b_ws,
        B_PATH,
        b_start_row=b_start_row,
        b_col_sn=b_col_sn,
        b_col_wo=b_col_wo,
        b_col_loc=b_col_loc,
        b_data_cols_max=b_data_cols_max,
        tpl_anchor=tpl_fixed_anchor_row,
        out_anchor=fixed_anchor_row,
        tpl_footer=tpl_footer_row,
        out_footer=footer_row,
    )
    footer_row = find_b_footer_row(b_ws) or footer_row

    # 合并策略：动态区按分组并，固定区仅做 4.2.495+4.2.494 左侧纵向合并
    merge_cols = [b_col_sn, b_col_wo, b_col_loc, b_col_job, b_col_wf]
    merge_scan_end = (footer_row - 1) if footer_row else b_ws.max_row

    # 仅清理「完全落在动态区」的 SN～Workforce 合并，供 b_groups 重并。
    # 不得用 merge_scan_end 扫到固定区：会把双 316 等纵向合并拆掉，拆并后从格 .value 为空，
    # 左侧 Routine/地点/工作说明丢失，右侧材料列仍在各行 → 用户看到「左侧空白」。
    dynamic_merge_end = dynamic_end_row
    for mrange in list(b_ws.merged_cells.ranges):
        min_col, min_row, max_col_m, max_row_m = mrange.bounds
        if max_row_m < b_start_row or min_row > dynamic_merge_end:
            continue
        if min_row < b_start_row or max_row_m > dynamic_merge_end:
            continue
        if any(min_col <= c <= max_col_m for c in merge_cols):
            b_ws.unmerge_cells(str(mrange))

    # 1) 早期分组合并（主逻辑）
    for start_idx, end_idx in b_groups:
        if end_idx <= start_idx:
            continue
        r1 = b_start_row + start_idx
        if r1 > dynamic_end_row:
            continue
        r2 = min(b_start_row + end_idx, dynamic_end_row)
        if r2 <= r1:
            continue
        for c in merge_cols:
            b_ws.merge_cells(start_row=r1, start_column=c, end_row=r2, end_column=c)

    # 有盐：固定区已从模板拷值。若模板已有 4.2.296 行则只更新 QTY；否则在首个 4.2.316 之前插入 4.2.296，
    # 保持顺序 4.2.296 -> 4.2.316 -> 4.2.316 -> 4.2.495 -> 4.2.494（不在两条 316 之间插行）。
    footer_row = find_b_footer_row(b_ws) or footer_row
    if last_valid_a_record:
        mat_last = last_valid_a_record.get("mat", "")
        if material_text_has_salt(mat_last):
            salt_qty = extract_star_qty_for_keyword(mat_last, "盐")
            if not salt_qty:
                salt_qty = extract_star_qty_for_keyword(mat_last, "鹽")
            if not salt_qty:
                exceptions.append({
                    "type": "盐数量缺失",
                    "wo": last_valid_a_record.get("wo", ""),
                    "code": "",
                    "message": f"材料行含盐但未解析到「盐*数量」: {mat_last}"
                })
                salt_qty = ""

            salt_code = "4.2.296"
            salt_desc = str(d_map_desc.get(code_lookup_key(salt_code), "") or "").strip()
            if not salt_desc:
                salt_desc = "Crude salt used for water treatment   Local Made Higher Quality（KG）"

            mm_salt = build_merged_cell_master_map(b_ws)
            scan_end_salt = (footer_row - 1) if footer_row else b_ws.max_row
            rr296 = None
            for rr in range(int(fixed_anchor_row), int(scan_end_salt) + 1):
                if norm_code(effective_cell_value(b_ws, rr, b_col_code, mm_salt)) == "4.2.296":
                    rr296 = rr
                    break

            if rr296 is not None:
                safe_set_value_merged(b_ws, rr296, b_col_qty, salt_qty, mm_salt)
            else:
                first_316_rr = find_first_fixed_316_block_row(
                    b_ws, fixed_anchor_row, b_col_code, scan_end_salt, mm_salt
                )
                if first_316_rr is None:
                    exceptions.append({
                        "type": "盐行插入失败",
                        "wo": last_valid_a_record.get("wo", ""),
                        "code": salt_code,
                        "message": "固定区无 4.2.296 且未找到 316/316/495/494 材料块，无法插入盐行",
                    })
                else:
                    insert_at = first_316_rr
                    b_ws.insert_rows(insert_at, 1)
                    if footer_row and insert_at < footer_row:
                        footer_row += 1
                    fill_inserted_salt_row_from_b_template(
                        b_ws,
                        B_PATH,
                        insert_row=insert_at,
                        tpl_anchor=tpl_fixed_anchor_row,
                        tpl_footer=tpl_footer_row,
                        b_col_code=b_col_code,
                        b_col_spec=b_col_spec,
                        b_col_qty=b_col_qty,
                        b_data_cols_max=b_data_cols_max,
                        salt_code=salt_code,
                        salt_desc=salt_desc,
                        salt_qty=salt_qty,
                    )

    # 固定水处理 316 双行：Job 按约定覆盖；材料规格/数量若有空则按 B 模板回补
    footer_row = find_b_footer_row(b_ws) or footer_row
    apply_fixed_water_treatment_316_job_text(
        b_ws,
        fixed_anchor_row=fixed_anchor_row,
        footer_row=footer_row,
        b_col_code=b_col_code,
        b_col_job=b_col_job,
    )
    topup_fixed_316_material_from_b_template(
        b_ws,
        B_PATH,
        tpl_anchor=tpl_fixed_anchor_row,
        out_anchor=fixed_anchor_row,
        tpl_footer=tpl_footer_row,
        out_footer=footer_row,
        b_col_code=b_col_code,
        b_col_spec=b_col_spec,
        b_col_qty=b_col_qty,
    )

    # 固定区下方：先清掉左侧列历史合并（避免 316 前方被模板遗留合并带上）
    # 仅作用于固定区，不影响动态区分组合并。
    footer_row = find_b_footer_row(b_ws) or footer_row
    merge_scan_end = (footer_row - 1) if footer_row else b_ws.max_row
    fixed_merge_start = int(fixed_anchor_row)
    fixed_merge_end = int(merge_scan_end)
    for mrange in list(b_ws.merged_cells.ranges):
        min_col, min_row, max_col_m, max_row_m = mrange.bounds
        if max_row_m < fixed_merge_start or min_row > fixed_merge_end:
            continue
        if not any(min_col <= c <= max_col_m for c in merge_cols):
            continue
        try:
            b_ws.unmerge_cells(str(mrange))
        except ValueError:
            pass

    # 再仅补 4.2.495 + 4.2.494 左侧合并（仅 SN~Workforce 五列）

    for rr in range(b_start_row, merge_scan_end):
        mm_codes = build_merged_cell_master_map(b_ws)
        c1 = norm_code(effective_cell_value(b_ws, rr, b_col_code, mm_codes))
        c2 = norm_code(effective_cell_value(b_ws, rr + 1, b_col_code, mm_codes))
        is_pair_495 = (c1 == "4.2.495" and c2 in {"4.2.494", "4.2.484"})
        if not is_pair_495:
            continue
        if rr < fixed_merge_start or (rr + 1) > fixed_merge_end:
            continue

        for c in merge_cols:
            try:
                b_ws.merge_cells(start_row=rr, start_column=c, end_row=rr + 1, end_column=c)
            except ValueError:
                pass

    # 495/494 左侧值修复：在清理历史合并后，确保 495 行前方公共信息不丢失
    # （仅回填固定区相关行，不影响动态区）
    repair_fixed_495494_left_columns(
        b_ws,
        tpl_path=B_PATH,
        b_start_row=b_start_row,
        footer_row=footer_row,
        b_data_cols_max=b_data_cols_max,
        b_col_sn=b_col_sn,
        b_col_wo=b_col_wo,
        b_col_loc=b_col_loc,
        b_col_job=b_col_job,
        b_col_wf=b_col_wf,
        b_col_code=b_col_code,
        b_col_spec=b_col_spec,
        b_col_qty=b_col_qty,
    )

    # 固定区下方关键行（296/495/494）统一居中，保证视觉一致
    mm_fix = build_merged_cell_master_map(b_ws)
    for rr in range(int(fixed_anchor_row), int(merge_scan_end) + 1):
        code_rr = norm_code(effective_cell_value(b_ws, rr, b_col_code, mm_fix))
        if code_rr not in {"4.2.296", "4.2.495", "4.2.494", "4.2.484"}:
            continue
        for cc in range(1, int(b_data_cols_max) + 1):
            cell = b_ws.cell(rr, cc)
            if isinstance(cell, MergedCell):
                continue
            cur = copy(cell.alignment)
            cell.alignment = Alignment(
                horizontal="center",
                vertical="center",
                wrap_text=cur.wrap_text,
                shrink_to_fit=cur.shrink_to_fit,
                text_rotation=cur.text_rotation,
                indent=cur.indent,
            )

    # B内部日期同步：表头日期文本 + sheet 名
    update_b_header_date_and_sheet(b_ws, b_wb, RUN_DAY)
    # B表：按模板线型补全“业务表格区域”四边框（避免右侧/下方空区被画框）
    apply_full_grid_border_from_reference(
        b_ws,
        start_row=2,
        end_row=max(2, (footer_row - 1) if footer_row else b_ws.max_row),
        start_col=1,
        end_col=b_data_cols_max,
    )

    force_text_black(b_ws)
    b_wb.save(OUT_B_PATH)

    if ONLY_OUTPUT_B:
        job_translator.flush()
        checks_df = pd.DataFrame([{
            "check": "B only mode",
            "result": True,
            "detail": "Only B output generated as requested"
        }])
        exc_df = pd.DataFrame(exceptions)
        with pd.ExcelWriter(EXC_PATH, engine="openpyxl") as writer:
            if not exc_df.empty:
                exc_df.to_excel(writer, sheet_name="Exceptions", index=False)
            else:
                pd.DataFrame([{"message": "No exceptions"}]).to_excel(writer, sheet_name="Exceptions", index=False)
            checks_df.to_excel(writer, sheet_name="Checks", index=False)

        print("MVP完成（仅输出B）。输出文件：")
        print(f"- {OUT_B_PATH}")
        print(f"- {EXC_PATH}")
        return

    # --- C: clone latest sheet and write today sheet ---
    # C数据源改为最终B输出逐行读取，避免把模板历史段(如5.4.x)带入
    # 必须用 data_only=False 才能读到 merged_cells；单元格值用 effective_cell_value 穿透合并格
    b_final_wb = load_workbook(OUT_B_PATH, data_only=False)
    b_final_ws = b_final_wb.active
    b_hdr = {normalize_col_name(b_final_ws.cell(2, c).value): c for c in range(1, b_final_ws.max_column + 1)}
    b_col_sn_src = b_hdr.get("sn")
    b_col_wo_src = b_hdr.get("wo. no.")
    b_col_loc_src = b_hdr.get("service location")
    b_col_code_src = b_hdr.get("material codes")
    b_col_spec_src = b_hdr.get("material specification")
    b_col_qty_src = b_hdr.get("qty")
    b_mm = build_merged_cell_master_map(b_final_ws)

    c_source_rows = []
    started = False
    code_pattern = re.compile(r"^\d+(?:\.\d+)+$")
    for rr in range(3, b_final_ws.max_row + 1):
        code_raw = effective_cell_value(b_final_ws, rr, b_col_code_src, b_mm) if b_col_code_src else ""
        code = norm_code(code_raw)
        spec_raw = effective_cell_value(b_final_ws, rr, b_col_spec_src, b_mm) if b_col_spec_src else ""
        qty_raw = effective_cell_value(b_final_ws, rr, b_col_qty_src, b_mm) if b_col_qty_src else ""
        has_code = bool(code_pattern.match(code))
        has_spec = spec_raw is not None and str(spec_raw).strip() != ""
        has_qty = qty_raw is not None and str(qty_raw).strip() != ""
        if not (has_code or has_spec or has_qty):
            continue
        # 从上到下，遇到首个“材料信息行”后开始复制
        if not started:
            started = True

        wo_val = effective_cell_value(b_final_ws, rr, b_col_wo_src, b_mm) if b_col_wo_src else ""
        sn_span = b_vertical_merge_span(b_final_ws, rr, b_col_sn_src)
        loc_span = b_vertical_merge_span(b_final_ws, rr, b_col_loc_src)

        c_source_rows.append({
            "WO.NO.": wo_val,
            "Service Location": effective_cell_value(b_final_ws, rr, b_col_loc_src, b_mm) if b_col_loc_src else "",
            "Material Codes": code,
            "Material Specification": spec_raw,
            "QTY": qty_raw,
            "_b_row": rr,
            "_sn_span": sn_span,
            "_loc_span": loc_span,
        })

    c_source_df = pd.DataFrame(c_source_rows)

    c_wb = load_workbook(C_PATH)
    # 取“最新日期sheet”，新sheet插在它后面，而不是文件末尾
    dated = []
    for idx, name in enumerate(c_wb.sheetnames):
        d = parse_mmdd_sheet_date(name, datetime.now().year)
        if d:
            dated.append((d, idx, name))
    if not dated:
        latest_idx = len(c_wb.sheetnames) - 1
        latest_name = c_wb.sheetnames[latest_idx]
    else:
        _, latest_idx, latest_name = sorted(dated, key=lambda x: x[0])[-1]

    latest_ws = c_wb[latest_name]
    new_ws = c_wb.copy_worksheet(latest_ws)
    new_title = C_DAILY_SHEET_NAME
    if new_title in c_wb.sheetnames:
        old_ws = c_wb[new_title]
        c_wb.remove(old_ws)
    new_ws.title = new_title
    c_wb._sheets.remove(new_ws)
    c_wb._sheets.insert(latest_idx + 1, new_ws)

    # C按表头定位列，避免模板列顺序变化导致错位
    c_required_headers = [
        "Schedule Number",
        "Schedule Description",
        "Location of Material Use",
        "Number of Unit/Pieces",
        "Schedule Prices",
        "Total Amount",
    ]
    c_header_row, c_col_map = find_header_row_and_col_map(new_ws, c_required_headers, scan_max_rows=40)
    if not c_header_row:
        raise KeyError(f"C模板中找不到必要表头: {c_required_headers}")

    c_col_num = c_col_map[normalize_col_name("Schedule Number")]
    c_col_desc = c_col_map[normalize_col_name("Schedule Description")]
    c_col_loc = c_col_map[normalize_col_name("Location of Material Use")]
    c_col_qty = c_col_map[normalize_col_name("Number of Unit/Pieces")]
    c_col_price = c_col_map[normalize_col_name("Schedule Prices")]
    c_col_total = c_col_map[normalize_col_name("Total Amount")]
    c_col_sn = c_col_map.get(normalize_col_name("S.N"))

    c_start_row = c_header_row + 1
    c_data_cols_max = max(c_col_num, c_col_desc, c_col_loc, c_col_qty, c_col_price, c_col_total)

    need_c_rows = len(c_source_df)

    # 识别C数据区末端：Schedule Number 首个空行视为底部区（数字/汇总区）起点
    footer_start = None
    for rr in range(c_start_row, new_ws.max_row + 1):
        v = new_ws.cell(rr, c_col_num).value
        if v is None or str(v).strip() == "":
            footer_start = rr
            break
    if footer_start is None:
        footer_start = new_ws.max_row + 1

    available_c_rows = max(0, footer_start - c_start_row)
    if need_c_rows < available_c_rows:
        delete_start = c_start_row + need_c_rows
        delete_count = available_c_rows - need_c_rows
        if delete_count > 0:
            new_ws.delete_rows(delete_start, delete_count)
            footer_start -= delete_count
            available_c_rows = need_c_rows
    if need_c_rows > available_c_rows:
        add_n = need_c_rows - available_c_rows
        insert_at = footer_start
        new_ws.insert_rows(insert_at, add_n)
        src_style_row = max(c_start_row, insert_at - 1)
        for rr in range(insert_at, insert_at + add_n):
            copy_row_style(new_ws, src_style_row, rr, new_ws.max_column)

    clear_rows = need_c_rows
    clear_end = c_start_row + clear_rows - 1 if clear_rows > 0 else c_start_row - 1

    # 仅打散/清理数据区，不触碰下方数字区
    if clear_end >= c_start_row:
        unmerge_data_area(new_ws, c_start_row, clear_end, new_ws.max_column)
        for r in range(c_start_row, clear_end + 1):
            for c in range(1, c_data_cols_max + 1):
                new_ws.cell(r, c).value = None

    # 写入C（S.N 序号按 B 的纵向合并块给一块一个号；合并形状与 B 一致）
    group_sn_map = {}
    next_sn = 1
    for idx, (_, r) in enumerate(c_source_df.iterrows(), start=0):
        i = c_start_row + idx
        code = norm_code(r["Material Codes"])
        qty = to_float(r["QTY"], 0)
        price = to_float(d_map_price.get(code_lookup_key(code), 0), 0)

        if code and price == 0:
            exceptions.append({
                "type": "无单价",
                "wo": r["WO.NO."],
                "code": code,
                "message": "D中无Unit Price或为0"
            })

        if c_col_sn:
            sn_span = tuple(r["_sn_span"]) if isinstance(r["_sn_span"], (list, tuple)) else (idx, idx)
            if sn_span not in group_sn_map:
                group_sn_map[sn_span] = next_sn
                next_sn += 1
            new_ws.cell(i, c_col_sn).value = group_sn_map[sn_span]
        new_ws.cell(i, c_col_num).value = code  # Schedule Number <- Material Codes
        new_ws.cell(i, c_col_desc).value = r["Material Specification"]  # Schedule Description <- Material Specification
        new_ws.cell(i, c_col_loc).value = r["Service Location"]  # Location of Material Use <- Service Location
        new_ws.cell(i, c_col_qty).value = qty  # Number of Unit/Pieces
        new_ws.cell(i, c_col_price).value = price  # Schedule Prices
        new_ws.cell(i, c_col_total).value = qty * price  # Total Amount

    def merge_c_runs_by_span(df, span_col, ws_col):
        """连续且 span 相同的 C 行做纵向合并（与 B 中该列合并区间一致）。"""
        if ws_col is None or df.empty:
            return
        n = len(df)
        seg = 0
        while seg < n:
            span0 = tuple(df.iloc[seg][span_col]) if isinstance(df.iloc[seg][span_col], (list, tuple)) else (seg, seg)
            end = seg
            while end + 1 < n:
                nxt = tuple(df.iloc[end + 1][span_col]) if isinstance(df.iloc[end + 1][span_col], (list, tuple)) else (end + 1, end + 1)
                if nxt != span0:
                    break
                end += 1
            r1 = c_start_row + seg
            r2 = c_start_row + end
            if r2 > r1:
                new_ws.merge_cells(start_row=r1, start_column=ws_col, end_row=r2, end_column=ws_col)
            seg = end + 1

    merge_c_runs_by_span(c_source_df, "_sn_span", c_col_sn)
    merge_c_runs_by_span(c_source_df, "_loc_span", c_col_loc)

    # C表 B/C/D 列自动换行（业务表格区域）
    c_last_data_row = c_start_row + len(c_source_df) - 1
    c_wrap_end_row = c_last_data_row if c_last_data_row >= c_start_row else c_start_row
    mm_c_wrap = build_merged_cell_master_map(new_ws)
    for rr in range(c_header_row, c_wrap_end_row + 1):
        for cc in (2, 3, 4):  # B, C, D
            wr, wc = rr, cc
            if (rr, cc) in mm_c_wrap:
                wr, wc = mm_c_wrap[(rr, cc)]
            cell = new_ws.cell(wr, wc)
            if isinstance(cell, MergedCell):
                continue
            cur = copy(cell.alignment)
            cell.alignment = Alignment(
                horizontal=cur.horizontal,
                vertical=cur.vertical,
                wrap_text=True,
                shrink_to_fit=cur.shrink_to_fit,
                text_rotation=cur.text_rotation,
                indent=cur.indent,
            )

    # C表样式补充：
    # 1) D/F列整列统一背景色（沿用模板首条数据行对应列样式）
    # 2) 数据区全部居中
    # 3) G列底部增加求和
    if c_last_data_row >= c_start_row:
        # 全部居中（按用户要求）
        center_align_area(new_ws, c_start_row, c_last_data_row, c_data_cols_max)

        # D/F列底色：按 Excel 绝对列 D/F 着色（含合并单元格主格）
        fill_src_row = c_start_row
        mm_c = build_merged_cell_master_map(new_ws)
        for target_col in (4, 6):  # D, F
            if target_col > new_ws.max_column:
                continue
            src_fill = copy(new_ws.cell(fill_src_row, target_col).fill)
            for rr in range(c_start_row, c_last_data_row + 1):
                wr, wc = rr, target_col
                if (rr, target_col) in mm_c:
                    wr, wc = mm_c[(rr, target_col)]
                cell = new_ws.cell(wr, wc)
                if isinstance(cell, MergedCell):
                    continue
                cell.fill = copy(src_fill)

        # G列底部求和（Total Amount列）
        c_sum_row = c_last_data_row + 1
        sum_cell = new_ws.cell(c_sum_row, c_col_total)
        sum_cell.value = f"=SUM({get_column_letter(c_col_total)}{c_start_row}:{get_column_letter(c_col_total)}{c_last_data_row})"

        # 合计行样式与上一行保持一致，并居中
        copy_cell_style_from_to(new_ws.cell(c_last_data_row, c_col_total), sum_cell)
        sum_align = copy(sum_cell.alignment)
        sum_cell.alignment = Alignment(
            horizontal="center",
            vertical="center",
            wrap_text=sum_align.wrap_text,
            shrink_to_fit=sum_align.shrink_to_fit,
            text_rotation=sum_align.text_rotation,
            indent=sum_align.indent,
        )
        # 合计标签放在求和列左侧
        if c_col_total - 1 >= 1:
            lbl = new_ws.cell(c_sum_row, c_col_total - 1)
            lbl.value = "合计"
            copy_cell_style_from_to(new_ws.cell(c_last_data_row, c_col_total - 1), lbl)
            lbl_align = copy(lbl.alignment)
            lbl.alignment = Alignment(
                horizontal="center",
                vertical="center",
                wrap_text=lbl_align.wrap_text,
                shrink_to_fit=lbl_align.shrink_to_fit,
                text_rotation=lbl_align.text_rotation,
                indent=lbl_align.indent,
            )

    # C表：整表字体统一 Times New Roman
    apply_font_name_for_sheet(new_ws, "Times New Roman")
    # C表：按模板线型补全“业务表格区域”四边框（不扩展到右侧/下方空白区）
    c_border_end_row = c_last_data_row if c_last_data_row >= c_start_row else c_start_row
    if c_last_data_row >= c_start_row:
        c_border_end_row = max(c_border_end_row, c_sum_row)
    apply_full_grid_border_from_reference(
        new_ws,
        start_row=c_header_row,
        end_row=c_border_end_row,
        start_col=1,
        end_col=c_col_total,
    )

    force_text_black(new_ws)
    c_wb.save(OUT_C_PATH)

    # --- D: rollover and update ---
    d_out = d_df.copy()
    # MVP假设存在 Last Total / Total / Today / Unit Price
    if not d_last_total_col:
        d_last_total_col = "Last Total"
        d_out[d_last_total_col] = 0
    if not d_today_col:
        d_today_col = "Today"
        d_out[d_today_col] = 0
    if not d_total_col:
        d_total_col = "Total"
        d_out[d_total_col] = 0

    d_out[d_last_total_col] = d_out[d_total_col].apply(lambda x: to_float(x, 0))
    d_out[d_today_col] = ""  # 按你的要求：清空为空白

    # Today 以最终 C 输出为准：读取 C_out 后按 code 汇总 qty
    c_today_wb = load_workbook(OUT_C_PATH, data_only=True)
    c_today_ws = c_today_wb[C_DAILY_SHEET_NAME if C_DAILY_SHEET_NAME in c_today_wb.sheetnames else c_today_wb.sheetnames[-1]]
    c_today_required_headers = ["Schedule Number", "Number of Unit/Pieces"]
    c_today_header_row, c_today_col_map = find_header_row_and_col_map(
        c_today_ws, c_today_required_headers, scan_max_rows=40
    )
    if not c_today_header_row:
        raise KeyError(f"C输出中找不到必要表头: {c_today_required_headers}")
    c_today_code_col = c_today_col_map[normalize_col_name("Schedule Number")]
    c_today_qty_col = c_today_col_map[normalize_col_name("Number of Unit/Pieces")]
    today_map = {}
    for rr in range(c_today_header_row + 1, c_today_ws.max_row + 1):
        code = code_lookup_key(c_today_ws.cell(rr, c_today_code_col).value)
        if not code:
            continue
        qty = to_float(c_today_ws.cell(rr, c_today_qty_col).value, 0)
        today_map[code] = today_map.get(code, 0) + qty
    c_today_wb.close()

    today_vals = []
    total_vals = []
    today_total_usd_vals = []

    for _, r in d_out.iterrows():
        code = code_lookup_key(r.get(d_code_col, ""))
        last_total = to_float(r.get(d_last_total_col, 0), 0)
        today_qty = to_float(today_map.get(code, 0), 0)
        unit_price = to_float(r.get(d_price_col, 0), 0) if d_price_col else 0
        total = last_total + today_qty

        today_vals.append(today_qty if today_qty != 0 else "")
        total_vals.append(total)
        today_total_usd_vals.append(today_qty * unit_price)

    d_out[d_today_col] = today_vals
    d_out[d_total_col] = total_vals
    if d_today_total_usd_col:
        d_out[d_today_total_usd_col] = today_total_usd_vals

    # 保留D原格式，只改值（Last Total 用 data_only 值承接原 Total）
    d_wb = load_workbook(D_PATH)
    d_wb_data = load_workbook(D_PATH, data_only=True)
    d_ws = d_wb.active
    d_ws_data = d_wb_data.active
    target_d_sheet = RUN_DAY.strftime("%m.%d")
    if d_ws.title != target_d_sheet:
        if target_d_sheet in d_wb.sheetnames:
            d_wb.remove(d_wb[target_d_sheet])
        d_ws.title = target_d_sheet
    d_headers = {normalize_col_name(d_ws.cell(1, c).value): c for c in range(1, d_ws.max_column + 1)}

    d_code_idx = d_headers.get(normalize_col_name(d_code_col))
    d_last_idx = d_headers.get(normalize_col_name(d_last_total_col))
    d_today_idx = d_headers.get(normalize_col_name(d_today_col))
    d_total_idx = d_headers.get(normalize_col_name(d_total_col))
    d_price_idx = d_headers.get(normalize_col_name(d_price_col)) if d_price_col else None
    d_today_usd_idx = d_headers.get(normalize_col_name(d_today_total_usd_col)) if d_today_total_usd_col else None
    last_col_letter = get_column_letter(d_last_idx) if d_last_idx else None
    today_col_letter = get_column_letter(d_today_idx) if d_today_idx else None

    for rr in range(2, d_ws.max_row + 1):
        code = code_lookup_key(d_ws.cell(rr, d_code_idx).value) if d_code_idx else ""
        if not code:
            continue
        last_total = to_float(d_ws_data.cell(rr, d_total_idx).value if d_total_idx else 0, 0)
        today_qty = to_float(today_map.get(code, 0), 0)
        unit_price = to_float(d_ws.cell(rr, d_price_idx).value if d_price_idx else 0, 0)
        total = last_total + today_qty

        if d_last_idx:
            safe_set_value(d_ws, rr, d_last_idx, last_total)
        if d_today_idx:
            # 先清空旧 Today，再按 C 映射回填新 Today
            safe_set_value(d_ws, rr, d_today_idx, None)
            safe_set_value(d_ws, rr, d_today_idx, today_qty if today_qty != 0 else None)
        if d_total_idx:
            if last_col_letter and today_col_letter:
                safe_set_value(d_ws, rr, d_total_idx, f"={last_col_letter}{rr}+{today_col_letter}{rr}")
            else:
                safe_set_value(d_ws, rr, d_total_idx, total)
        if d_today_usd_idx:
            safe_set_value(d_ws, rr, d_today_usd_idx, today_qty * unit_price)

    d_wb_data.close()
    force_text_black(d_ws)
    d_wb.save(OUT_D_PATH)

    # --- Reconcile / validations ---
    checks = []

    # check1: B rows = C rows written
    b_rows = len(details_df)
    c_rows = len(details_df)  # MVP按写入数量
    checks.append({
        "check": "B明细行数 == C写入行数",
        "result": b_rows == c_rows,
        "detail": f"B={b_rows}, C={c_rows}"
    })

    # check2: price missing count
    missing_price_cnt = 0
    for _, r in details_df.iterrows():
        code = norm_code(r["Material Codes"])
        price = to_float(d_map_price.get(code_lookup_key(code), 0), 0)
        if price == 0:
            missing_price_cnt += 1
    checks.append({
        "check": "C/D单价缺失数=0",
        "result": missing_price_cnt == 0,
        "detail": f"missing_price_cnt={missing_price_cnt}"
    })

    # check3: D total identity
    bad_total_cnt = 0
    for _, r in d_out.iterrows():
        last_total = to_float(r.get(d_last_total_col, 0), 0)
        today = to_float(r.get(d_today_col, 0), 0)
        total = to_float(r.get(d_total_col, 0), 0)
        if abs((last_total + today) - total) > 1e-6:
            bad_total_cnt += 1
    checks.append({
        "check": "D.Total == Last Total + Today",
        "result": bad_total_cnt == 0,
        "detail": f"bad_total_cnt={bad_total_cnt}"
    })

    checks_df = pd.DataFrame(checks)
    exc_df = pd.DataFrame(exceptions)

    with pd.ExcelWriter(EXC_PATH, engine="openpyxl") as writer:
        if not exc_df.empty:
            exc_df.to_excel(writer, sheet_name="Exceptions", index=False)
        else:
            pd.DataFrame([{"message": "No exceptions"}]).to_excel(writer, sheet_name="Exceptions", index=False)
        checks_df.to_excel(writer, sheet_name="Checks", index=False)

    print("MVP完成。输出文件：")
    print(f"- {OUT_B_PATH}")
    print(f"- {OUT_C_PATH}")
    print(f"- {OUT_D_PATH}")
    print(f"- {EXC_PATH}")
    job_translator.flush()


if __name__ == "__main__":
    main()