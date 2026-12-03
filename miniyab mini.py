import hashlib
import io
import os
import re
import zipfile

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.font_manager import FontProperties
from matplotlib.patches import Rectangle
import numpy as np
import pandas as pd
from scipy import stats
import streamlit as st

st.set_page_config(
    page_title="Online Inspection SPC & Process Capability System",
    layout="wide",
)

# ==================== 字体与配色配置 ====================
def _resolve_cjk_font():
    candidates = [
        "C:/Windows/Fonts/msyh.ttc",
        "C:/Windows/Fonts/simhei.ttf",
        "C:/Windows/Fonts/simsun.ttc",
        "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
        "/usr/share/fonts/truetype/wqy/wqy-microhei.ttc",
        "/System/Library/Fonts/PingFang.ttc",
    ]
    for path in candidates:
        if os.path.exists(path):
            plt.rcParams["font.sans-serif"] = ["Microsoft YaHei", "SimHei", "Noto Sans CJK SC", "DejaVu Sans"]
            plt.rcParams["axes.unicode_minus"] = False
            return FontProperties(fname=path)
    plt.rcParams["font.sans-serif"] = ["DejaVu Sans"]
    plt.rcParams["axes.unicode_minus"] = False
    return FontProperties()

FONT_PROP = _resolve_cjk_font()

BATCH_COLORS = [
    "#2563EB", "#EA580C", "#059669", "#7C3AED",
    "#DB2777", "#0891B2", "#CA8A04", "#4F46E5",
]
BATCH_EDGE_COLORS = [
    "#1D4ED8", "#C2410C", "#047857", "#6D28D9",
    "#BE185D", "#0E7490", "#A16207", "#4338CA",
]

# ==================== 中英文文案字典 ====================
I18N = {
    "zh": {
        "app_title": "在线检测 SPC 与过程能力分析系统",
        "app_subtitle": "单批堆叠分析与多批次对比分析并行工作台 Developed by xu",
        "lang_label": "界面语言 / Language",
        "v1_badge": "模式 V1.0",
        "v1_card_title": "单批 / 多同表头批次纵向堆叠分析",
        "v1_card_desc": "适用于同一工位或同表头多批次数据纵向合并后的完整 SPC 能力与趋势分析。",
        "v1_card_b1": "支持单文件或多同表头文件纵向堆叠合并",
        "v1_card_b2": "涵盖过程能力图、箱线图、时序图、散点图与行均值趋势图",
        "v1_card_b3": "支持异常点屏蔽、西格玛校准、自定义比例与 Excel / ZIP 导出",
        "v1_btn": "进入 V1.0 堆叠分析",
        "v2_badge": "模式 V2.0",
        "v2_card_title": "多批次横向对比与分布对齐分析",
        "v2_card_desc": "适用于两个及以上批次之间的 CPK/PPK 指数对比、分布重叠直方图与均值趋势对比。",
        "v2_card_b1": "支持多文件/多 Sheet 批次独立清洗与样本对齐",
        "v2_card_b2": "提供 CPK/PPK 对比图、含组直方图与多批次均值趋势图",
        "v2_card_b3": "支持单批次下钻查看能力图与箱线图，并导出多 Sheet 表格",
        "v2_btn": "进入 V2.0 多批对比",
        "cur_mode_v1": "当前模式：V1.0 堆叠分析",
        "cur_mode_v2": "当前模式：V2.0 多批对比",
        "btn_home": "返回首页",
        "btn_to_v2": "切换 V2.0",
        "btn_to_v1": "切换 V1.0",
        "sec1_v1": "1. 数据上传与项目选择",
        "sec1_v2": "1. 多批次数据上传与项目选择",
        "up_v1": "上传 Excel/CSV 文件（支持多文件纵向堆叠）",
        "up_v2": "上传至少 2 个 Excel/CSV 批次文件",
        "hint_v1": "请在左侧边栏上传 Excel 或 CSV 数据文件以开始分析。",
        "hint_v2_empty": "请在左侧边栏上传至少 2 个数据文件进行多批次对比。",
        "hint_v2_one": "当前仅上传了 1 个文件，请再上传至少 1 个文件以进行多批次对比。",
        "sheet_sel": "选择工作表 (Sheet)",
        "proj_sel_v1": "选择分析项目组",
        "proj_sel_v2": "选择对比项目组",
        "exp_cols": "微调项目通道列 / 新增项目组",
        "btn_gen": "生成 / 更新所选项目图表",
        "sec2_v1": "2. 规格限设定 (SPEC)",
        "sec2_v2": "2. 对比规格限设定 (SPEC)",
        "spec_tip": "修改后需点击上方「生成 / 更新所选项目图表」生效",
        "focus_proj": "当前聚焦设置 SPEC 的项目",
        "reest_btn": "按当前数据重新估算 SPEC",
        "sec3_title": "3. 异常点与数据范围过滤",
        "spike_label": "单点异常值屏蔽",
        "excl_rows": "排除原始行号（如 1-50, 120）",
        "filter_label": "行均值范围过滤",
        "range_align": "多批次样本对齐方式",
        "border_chk": "导出/显示图表浅灰外边框",
        "zip_btn_v1": "打包生成全部项目图表 ZIP",
        "zip_btn_v2": "打包生成多批次对比图表 ZIP",
        "zip_dl": "下载图表压缩包 (.zip)",
        "dl_btn": "导出筛选后数据 (.xlsx)",
        "dl_png": "下载 PNG 图片",
        "tab_cap": "过程能力图",
        "tab_box": "箱线图",
        "tab_ts": "时序图",
        "tab_sc": "散点图",
        "tab_mean": "行均值趋势图",
        "tab_data": "明细数据与导出",
        "v2_tab_cmp": "多批次对比视图",
        "v2_tab_single": "单批次明细视图",
        "v2_tab_data": "各批次数据与导出",
    },
    "en": {
        "app_title": "Online Inspection SPC & Process Capability System",
        "app_subtitle": "Parallel Workbench for Single/Stacked Analysis and Multi-Batch Comparison - Developed by xu",
        "lang_label": "Language / 界面语言",
        "v1_badge": "MODE V1.0",
        "v1_card_title": "Single / Stacked Same-Header Analysis",
        "v1_card_desc": "Designed for single files or vertically stacked batches sharing the same structure for full SPC & trend analysis.",
        "v1_card_b1": "Vertical stacking for single or multiple same-schema files",
        "v1_card_b2": "Capability report, box plot, time series, scatter plot & row mean trend",
        "v1_card_b3": "Spike masking, sigma tuning, custom aspect ratios & Excel/ZIP export",
        "v1_btn": "Open V1.0 Stacked Mode",
        "v2_badge": "MODE V2.0",
        "v2_card_title": "Multi-Batch Comparison & Alignment",
        "v2_card_desc": "Designed for comparing CPK/PPK capability, distribution histograms, and mean trends across two or more batches.",
        "v2_card_b1": "Independent cleaning and sample range alignment across batches",
        "v2_card_b2": "CPK/PPK comparison chart, grouped histogram & multi-batch mean trend",
        "v2_card_b3": "Drill down into single-batch capability & box plots with multi-sheet export",
        "v2_btn": "Open V2.0 Comparison Mode",
        "cur_mode_v1": "Active Mode: V1.0 Stacked",
        "cur_mode_v2": "Active Mode: V2.0 Comparison",
        "btn_home": "Home",
        "btn_to_v2": "Switch V2.0",
        "btn_to_v1": "Switch V1.0",
        "sec1_v1": "1. Data Upload & Group Selection",
        "sec1_v2": "1. Multi-Batch Upload & Group Selection",
        "up_v1": "Upload Excel/CSV files (supports vertical stacking)",
        "up_v2": "Upload at least 2 Excel/CSV batch files",
        "hint_v1": "Upload Excel or CSV files in the sidebar to begin.",
        "hint_v2_empty": "Upload at least 2 batch files in the sidebar for comparison.",
        "hint_v2_one": "Only 1 file uploaded. Upload at least 1 more file to compare batches.",
        "sheet_sel": "Select Sheet",
        "proj_sel_v1": "Select Analysis Groups",
        "proj_sel_v2": "Select Comparison Groups",
        "exp_cols": "Adjust Channels / Add Group",
        "btn_gen": "Generate / Update Charts",
        "sec2_v1": "2. Specification Limits (SPEC)",
        "sec2_v2": "2. Comparison SPEC Limits",
        "spec_tip": "Click 'Generate / Update Charts' above after editing SPEC",
        "focus_proj": "Focus Group for SPEC",
        "reest_btn": "Re-estimate SPEC from Data",
        "sec3_title": "3. Outlier & Range Filtering",
        "spike_label": "Single-Point Spike Masking",
        "excl_rows": "Exclude Row Indices (e.g. 1-50, 120)",
        "filter_label": "Row Mean Range Filter",
        "range_align": "Multi-Batch Sample Alignment",
        "border_chk": "Show light gray chart border",
        "zip_btn_v1": "Build All-Groups Chart ZIP",
        "zip_btn_v2": "Build Multi-Batch Chart ZIP",
        "zip_dl": "Download Charts (.zip)",
        "dl_btn": "Export Filtered Data (.xlsx)",
        "dl_png": "Download PNG",
        "tab_cap": "Capability",
        "tab_box": "Box Plot",
        "tab_ts": "Time Series",
        "tab_sc": "Scatter Plot",
        "tab_mean": "Row Mean Trend",
        "tab_data": "Data & Export",
        "v2_tab_cmp": "Batch Comparison",
        "v2_tab_single": "Single Batch Detail",
        "v2_tab_data": "Batch Data & Export",
    },
}


def t(key):
    lang = st.session_state.get("ui_lang", "zh")
    return I18N.get(lang, I18N["zh"]).get(key, key)


# ==================== 文件读取与字段推断辅助函数 ====================
@st.cache_data(show_spinner=False)
def load_workbook_sheets(file_bytes, file_name):
    ext = os.path.splitext(file_name)[1].lower()
    bio = io.BytesIO(file_bytes)
    if ext == ".csv":
        for enc in ("utf-8-sig", "utf-8", "gbk", "gb18030", "latin1"):
            try:
                bio.seek(0)
                df = pd.read_csv(bio, encoding=enc)
                return {"Sheet1": df}
            except Exception:
                continue
        bio.seek(0)
        return {"Sheet1": pd.read_csv(bio)}
    elif ext == ".xls":
        excel_file = pd.ExcelFile(bio, engine="xlrd")
    else:
        excel_file = pd.ExcelFile(bio, engine="openpyxl")

    sheets = {}
    for sh_name in excel_file.sheet_names:
        sheets[sh_name] = excel_file.parse(sh_name)
    return sheets


def detect_spec_from_columns(df, cols):
    lsl_val, target_val, usl_val = None, None, None
    spec_cols = set()
    for c in cols:
        name = str(c).strip().lower()
        series_num = pd.to_numeric(df[c], errors="coerce").dropna()
        if series_num.empty:
            continue
        val = float(series_num.iloc[0])
        if name in ("lsl", "lower_spec", "spec_low", "规格下限"):
            lsl_val = val
            spec_cols.add(c)
        elif name in ("usl", "upper_spec", "spec_high", "规格上限"):
            usl_val = val
            spec_cols.add(c)
        elif name in ("target", "nominal", "中心值", "目标值"):
            target_val = val
            spec_cols.add(c)
    return {
        "lsl": lsl_val,
        "target": target_val,
        "usl": usl_val,
        "spec_cols": spec_cols,
    }


def is_likely_non_measurement(group_name):
    low = str(group_name).strip().lower()
    keywords = (
        "id", "no", "num", "index", "idx", "time", "date", "lot",
        "batch", "sn", "serial", "row", "seq", "序号", "编号", "时间", "日期", "批次",
    )
    return low in keywords or any(low.startswith(k + "_") or low.endswith("_" + k) for k in ("id", "no", "time", "date"))


def infer_parameter_groups(cols):
    groups = {}
    order = []
    for c in cols:
        s = str(c).strip()
        prefix = re.sub(r"[\s_\-#]*\d+$", "", s).strip()
        if not prefix:
            prefix = s
        if prefix not in groups:
            groups[prefix] = []
            order.append(prefix)
        groups[prefix].append(c)
    return order, groups


def render_chart_action_bar(png_bytes, file_name, key_prefix):
    st.download_button(
        label=t("dl_png"),
        data=png_bytes,
        file_name=file_name,
        mime="image/png",
        key=f"{key_prefix}_dl_png",
    )


@st.cache_data(show_spinner=False)
def parse_exclude_indices(range_text, max_row):
    excluded = set()
    if not range_text or not str(range_text).strip():
        return excluded
    parts = re.split(r"[,，;；\s]+", str(range_text).strip())
    for part in parts:
        if not part:
            continue
        if "-" in part:
            bounds = part.split("-", 1)
            try:
                start_r = max(1, int(bounds[0]))
                end_r = min(max_row, int(bounds[1]))
                if start_r <= end_r:
                    excluded.update(range(start_r, end_r + 1))
            except ValueError:
                pass
        else:
            try:
                r = int(part)
                if 1 <= r <= max_row:
                    excluded.add(r)
            except ValueError:
                pass
    return excluded


def compute_within_std(mat, flat_vals):
    s_ov = float(np.std(flat_vals, ddof=1)) if len(flat_vals) >= 2 else 0.0
    if mat.shape[1] >= 2:
        r_counts = np.sum(~np.isnan(mat), axis=1)
        v_rows = r_counts >= 2
        if np.any(v_rows):
            s_val = mat[v_rows]
            r_means = np.nanmean(s_val, axis=1, keepdims=True)
            ss_w = np.nansum((s_val - r_means) ** 2)
            df_w = int(np.sum(r_counts[v_rows] - 1))
            if df_w > 0:
                return float(np.sqrt(ss_w / df_w))
        return s_ov
    if len(flat_vals) >= 2:
        mr_arr = np.abs(np.diff(flat_vals))
        m_mr = float(np.mean(mr_arr)) if len(mr_arr) > 0 else 0.0
        if m_mr > 0:
            return m_mr / 1.12838
    return s_ov


def _compute_spc_metrics_from_clean(
    df_c,
    df_r,
    cell_cnt,
    valid_cols,
    p_lsl,
    p_target,
    p_usl,
    apply_tuning,
    center_align_pct,
    tuning_mode,
    manual_target_sigma,
    target_cpk_goal,
    extra_meta=None,
):
    df_c = df_c.copy()
    df_r = df_r.copy()
    s_mat_raw = df_c[valid_cols].to_numpy(dtype=float)
    v_vals_raw = s_mat_raw[~np.isnan(s_mat_raw)]
    if len(v_vals_raw) < 2:
        return None

    orig_m = float(np.mean(v_vals_raw))
    orig_wi = compute_within_std(s_mat_raw, v_vals_raw)

    if apply_tuning and orig_wi > 0:
        adj_mean = orig_m + (p_target - orig_m) * (center_align_pct / 100.0)
        if tuning_mode == "直接指定目标西格玛 (σ)" and manual_target_sigma is not None:
            tgt_wi = float(manual_target_sigma)
        else:
            min_dist = min(p_usl - adj_mean, adj_mean - p_lsl)
            tgt_wi = min_dist / (3.0 * target_cpk_goal) if min_dist > 0 else orig_wi
        ratio = tgt_wi / orig_wi
        for c_name in valid_cols:
            df_c[c_name] = adj_mean + (df_c[c_name] - orig_m) * ratio
        df_c["_Row_Mean_"] = df_c[valid_cols].mean(axis=1)
    elif "_Row_Mean_" not in df_c.columns:
        df_c["_Row_Mean_"] = df_c[valid_cols].mean(axis=1)

    s_mat = df_c[valid_cols].to_numpy(dtype=float)
    v_vals = s_mat[~np.isnan(s_mat)]
    if len(v_vals) < 2:
        return None

    s_mean = float(np.mean(v_vals))
    s_ov = float(np.std(v_vals, ddof=1))
    s_wi = compute_within_std(s_mat, v_vals)
    tot_n = int(len(v_vals))

    cp_v = (p_usl - p_lsl) / (6.0 * s_wi) if s_wi > 0 else np.nan
    cpl_v = (s_mean - p_lsl) / (3.0 * s_wi) if s_wi > 0 else np.nan
    cpu_v = (p_usl - s_mean) / (3.0 * s_wi) if s_wi > 0 else np.nan
    cpk_v = min(cpl_v, cpu_v) if (np.isfinite(cpl_v) and np.isfinite(cpu_v)) else np.nan

    pp_v = (p_usl - p_lsl) / (6.0 * s_ov) if s_ov > 0 else np.nan
    ppl_v = (s_mean - p_lsl) / (3.0 * s_ov) if s_ov > 0 else np.nan
    ppu_v = (p_usl - s_mean) / (3.0 * s_ov) if s_ov > 0 else np.nan
    ppk_v = min(ppl_v, ppu_v) if (np.isfinite(ppl_v) and np.isfinite(ppu_v)) else np.nan

    obs_lt = float(np.sum(v_vals < p_lsl)) / tot_n * 1e6
    obs_gt = float(np.sum(v_vals > p_usl)) / tot_n * 1e6
    obs_tot = obs_lt + obs_gt

    exp_ov_lt = float(stats.norm.cdf((p_lsl - s_mean) / s_ov) * 1e6) if s_ov > 0 else 0.0
    exp_ov_gt = float((1.0 - stats.norm.cdf((p_usl - s_mean) / s_ov)) * 1e6) if s_ov > 0 else 0.0
    exp_ov_tot = exp_ov_lt + exp_ov_gt

    exp_wi_lt = float(stats.norm.cdf((p_lsl - s_mean) / s_wi) * 1e6) if s_wi > 0 else 0.0
    exp_wi_gt = float((1.0 - stats.norm.cdf((p_usl - s_mean) / s_wi)) * 1e6) if s_wi > 0 else 0.0
    exp_wi_tot = exp_wi_lt + exp_wi_gt

    out = {
        "cols": list(valid_cols),
        "lsl": float(p_lsl),
        "target": float(p_target),
        "usl": float(p_usl),
        "df_clean": df_c,
        "df_removed": df_r,
        "masked_cells": int(cell_cnt),
        "all_valid_vals": v_vals,
        "total_n": tot_n,
        "sample_mean": s_mean,
        "std_overall": s_ov,
        "std_within": s_wi,
        "cp": cp_v,
        "cpl": cpl_v,
        "cpu": cpu_v,
        "cpk": cpk_v,
        "pp": pp_v,
        "ppl": ppl_v,
        "ppu": ppu_v,
        "ppk": ppk_v,
        "obs_lt_lsl": obs_lt,
        "obs_gt_usl": obs_gt,
        "obs_total": obs_tot,
        "exp_ov_lt_lsl": exp_ov_lt,
        "exp_ov_gt_usl": exp_ov_gt,
        "exp_ov_total": exp_ov_tot,
        "exp_wi_lt_lsl": exp_wi_lt,
        "exp_wi_gt_usl": exp_wi_gt,
        "exp_wi_total": exp_wi_tot,
    }
    if extra_meta:
        out.update(extra_meta)
    return out


def _apply_spike_and_row_filter(
    df_src,
    valid_cols,
    p_lsl,
    p_target,
    p_usl,
    spike_mode,
    spike_param_val,
    spike_action,
    pt_min_val,
    pt_max_val,
    exclude_ranges_str,
    filter_mode,
    custom_min,
    custom_max,
):
    excl_set = parse_exclude_indices(exclude_ranges_str, len(df_src))
    df_w = df_src.copy()
    sub_raw = df_w[valid_cols].to_numpy(dtype=float)
    sp_mask = np.zeros_like(sub_raw, dtype=bool)

    if spike_mode != "不启用单点屏蔽":
        if spike_mode == "智能抗差识别（偏离中位数 N 倍 MAD）":
            v_flat = sub_raw[~np.isnan(sub_raw)]
            if len(v_flat) > 0:
                med_v = float(np.median(v_flat))
                mad_v = float(np.median(np.abs(v_flat - med_v)))
                r_sig = mad_v * 1.4826
                if r_sig <= 1e-12:
                    q75, q25 = np.percentile(v_flat, [75, 25])
                    r_sig = max((q75 - q25) / 1.349, (p_usl - p_lsl) / 6.0, 1e-6)
                low_b = med_v - spike_param_val * r_sig
                high_b = med_v + spike_param_val * r_sig
                sp_mask = (~np.isnan(sub_raw)) & ((sub_raw < low_b) | (sub_raw > high_b))
        elif spike_mode == "按各项目 SPEC 公差倍数识别":
            sp_span = p_usl - p_lsl
            low_b = p_target - spike_param_val * sp_span
            high_b = p_target + spike_param_val * sp_span
            sp_mask = (~np.isnan(sub_raw)) & ((sub_raw < low_b) | (sub_raw > high_b))
        elif spike_mode == "自定义单点有效数值区间" and pt_min_val is not None and pt_max_val is not None:
            sp_mask = (~np.isnan(sub_raw)) & ((sub_raw < pt_min_val) | (sub_raw > pt_max_val))

    cell_cnt = int(np.sum(sp_mask))
    row_has_sp = np.any(sp_mask, axis=1)

    if cell_cnt > 0 and spike_action == "置空该单元格（保留行内其他列）":
        cleaned = sub_raw.copy()
        cleaned[sp_mask] = np.nan
        for idx_c, c_name in enumerate(valid_cols):
            df_w[c_name] = cleaned[:, idx_c]

    df_w["_Row_Mean_"] = df_w[valid_cols].mean(axis=1)

    m_not_nan = df_w["_Row_Mean_"].notna()
    m_not_rng = ~df_w["Row_Index"].isin(excl_set)
    m_no_sp_row = (
        pd.Series(~row_has_sp, index=df_w.index)
        if (cell_cnt > 0 and spike_action == "剔除包含异常点的整行")
        else pd.Series(True, index=df_w.index)
    )
    m_val_ok = pd.Series(True, index=df_w.index)

    if filter_mode == "按各项目 SPEC 范围过滤":
        m_val_ok = (df_w["_Row_Mean_"] >= p_lsl) & (df_w["_Row_Mean_"] <= p_usl)
    elif filter_mode == "按自定义范围过滤（超出设定区间屏蔽）" and custom_min is not None and custom_max is not None:
        m_val_ok = (df_w["_Row_Mean_"] >= custom_min) & (df_w["_Row_Mean_"] <= custom_max)

    v_mask = m_not_nan & m_not_rng & m_no_sp_row & m_val_ok
    df_c = df_w[v_mask].copy().reset_index(drop=True)
    df_r = df_src[~v_mask].copy().reset_index(drop=True)
    return df_c, df_r, cell_cnt


@st.cache_data(show_spinner=False)
def cached_build_v1_bundle(
    df_raw,
    proj_cols,
    p_lsl,
    p_target,
    p_usl,
    spike_mode,
    spike_param_val,
    spike_action,
    pt_min_val,
    pt_max_val,
    exclude_ranges_str,
    filter_mode,
    custom_min,
    custom_max,
    apply_tuning,
    center_align_pct,
    tuning_mode,
    manual_target_sigma,
    target_cpk_goal,
):
    valid_cols = [c for c in proj_cols if c in df_raw.columns]
    if not valid_cols:
        return None
    df_c, df_r, cell_cnt = _apply_spike_and_row_filter(
        df_raw,
        valid_cols,
        p_lsl,
        p_target,
        p_usl,
        spike_mode,
        spike_param_val,
        spike_action,
        pt_min_val,
        pt_max_val,
        exclude_ranges_str,
        filter_mode,
        custom_min,
        custom_max,
    )
    return _compute_spc_metrics_from_clean(
        df_c,
        df_r,
        cell_cnt,
        valid_cols,
        p_lsl,
        p_target,
        p_usl,
        apply_tuning,
        center_align_pct,
        tuning_mode,
        manual_target_sigma,
        target_cpk_goal,
    )


@st.cache_data(show_spinner=False)
def cached_prefilter_v2_batch(
    df_src,
    batch_label,
    proj_cols,
    p_lsl,
    p_target,
    p_usl,
    spike_mode,
    spike_param_val,
    spike_action,
    pt_min_val,
    pt_max_val,
    exclude_ranges_str,
    filter_mode,
    custom_min,
    custom_max,
):
    valid_cols = [c for c in proj_cols if c in df_src.columns]
    if not valid_cols:
        return None
    df_c, df_r, cell_cnt = _apply_spike_and_row_filter(
        df_src,
        valid_cols,
        p_lsl,
        p_target,
        p_usl,
        spike_mode,
        spike_param_val,
        spike_action,
        pt_min_val,
        pt_max_val,
        exclude_ranges_str,
        filter_mode,
        custom_min,
        custom_max,
    )
    if len(df_c) < 2:
        return None
    return {
        "batch_label": batch_label,
        "valid_cols": valid_cols,
        "df_clean": df_c,
        "df_removed": df_r,
        "masked_cells": cell_cnt,
    }


def save_fig_with_border(fig, show_outer_border=True, use_tight=False):
    fig.patch.set_facecolor("white")
    buf = io.BytesIO()
    try:
        if use_tight:
            if show_outer_border:
                fig.canvas.draw()
                renderer = getattr(fig.canvas, "get_renderer", lambda: None)()
                fig_w_in, fig_h_in = fig.get_size_inches()
                pad_in = 0.14
                if renderer is not None:
                    bbox_in = fig.get_tightbbox(renderer)
                    if (
                        bbox_in is not None
                        and bbox_in.width > 0
                        and bbox_in.height > 0
                        and fig_w_in > 0
                        and fig_h_in > 0
                    ):
                        x0 = (bbox_in.x0 - pad_in) / fig_w_in
                        y0 = (bbox_in.y0 - pad_in) / fig_h_in
                        w_norm = (bbox_in.width + 2 * pad_in) / fig_w_in
                        h_norm = (bbox_in.height + 2 * pad_in) / fig_h_in
                        border_rect = Rectangle(
                            (x0, y0),
                            w_norm,
                            h_norm,
                            transform=fig.transFigure,
                            fill=False,
                            edgecolor="#A6A6A6",
                            linewidth=1.2,
                            zorder=100,
                            clip_on=False,
                        )
                        fig.patches.append(border_rect)
                fig.savefig(buf, format="png", dpi=170, bbox_inches="tight", pad_inches=pad_in)
            else:
                fig.savefig(buf, format="png", dpi=170, bbox_inches="tight", pad_inches=0.14)
        else:
            if show_outer_border:
                fig.patch.set_edgecolor("#A6A6A6")
                fig.patch.set_linewidth(2.2)
            fig.savefig(
                buf,
                format="png",
                dpi=170,
                facecolor=fig.get_facecolor(),
                edgecolor=fig.get_edgecolor(),
            )
    except Exception:
        buf = io.BytesIO()
        fig.savefig(buf, format="png", dpi=150)
    plt.close(fig)
    return buf.getvalue()


def _bundle_fingerprint(b):
    h = hashlib.md5()
    h.update(
        f"{b['total_n']}|{b['sample_mean']:.6f}|{b['std_overall']:.6f}|{b['std_within']:.6f}|"
        f"{b['lsl']:.6f}|{b['target']:.6f}|{b['usl']:.6f}|{','.join(map(str, b['cols']))}".encode("utf-8")
    )
    if len(b["all_valid_vals"]) > 0:
        arr = b["all_valid_vals"]
        h.update(
            f"{float(arr[0]):.6f}|{float(arr[-1]):.6f}|{float(np.sum(arr[: min(200, len(arr))])):.6f}".encode("utf-8")
        )
    return h.hexdigest()


# ==================== 首页版本模式入口（对等并行双卡片 + 语言切换） ====================
if "app_mode" not in st.session_state:
    st.session_state["app_mode"] = "home"
if "ui_lang" not in st.session_state:
    st.session_state["ui_lang"] = "zh"


def render_language_selector(key_suffix, in_sidebar=False):
    options = ["zh", "en"]
    labels = {"zh": "中文", "en": "English"}
    cur_idx = 0 if st.session_state.get("ui_lang", "zh") == "zh" else 1
    target = st.sidebar if in_sidebar else st
    chosen = target.selectbox(
        t("lang_label"),
        options=options,
        index=cur_idx,
        format_func=lambda x: labels[x],
        key=f"lang_sel_{key_suffix}",
    )
    if chosen != st.session_state.get("ui_lang"):
        st.session_state["ui_lang"] = chosen
        st.rerun()


def render_landing_page():
    top_l, top_r = st.columns([5.2, 1.0])
    with top_l:
        st.title(t("app_title"))
        st.caption(t("app_subtitle"))
    with top_r:
        st.markdown("<div style='height:12px;'></div>", unsafe_allow_html=True)
        render_language_selector("landing", in_sidebar=False)

    st.markdown("---")

    st.markdown(
        """
        <style>
        .mode-card-equal {
            border: 1px solid rgba(148, 163, 184, 0.35);
            border-radius: 12px;
            padding: 24px 26px;
            background: rgba(148, 163, 184, 0.04);
            height: 295px;
            display: flex;
            flex-direction: column;
            justify-content: space-between;
            box-sizing: border-box;
        }
        .mode-card-badge {
            display: inline-block;
            background: rgba(100, 116, 139, 0.22);
            color: inherit;
            border: 1px solid rgba(148, 163, 184, 0.4);
            font-size: 12px;
            font-weight: 600;
            padding: 3px 11px;
            border-radius: 999px;
            width: fit-content;
        }
        .mode-card-title {
            margin: 14px 0 10px 0;
            font-size: 20px;
            font-weight: 700;
            line-height: 1.35;
        }
        .mode-card-desc {
            font-size: 14px;
            line-height: 1.65;
            opacity: 0.9;
            margin-bottom: 10px;
        }
        .mode-card-list {
            font-size: 13.5px;
            line-height: 1.75;
            padding-left: 18px;
            margin: 0;
            opacity: 0.92;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )

    col_v1, col_v2 = st.columns(2, gap="large")

    with col_v1:
        st.markdown(
            f"""
            <div class="mode-card-equal">
              <div>
                <div class="mode-card-badge">{t("v1_badge")}</div>
                <div class="mode-card-title">{t("v1_card_title")}</div>
                <div class="mode-card-desc">{t("v1_card_desc")}</div>
                <ul class="mode-card-list">
                  <li>{t("v1_card_b1")}</li>
                  <li>{t("v1_card_b2")}</li>
                  <li>{t("v1_card_b3")}</li>
                </ul>
              </div>
            </div>
            """,
            unsafe_allow_html=True,
        )
        st.markdown("<div style='height:12px;'></div>", unsafe_allow_html=True)
        if st.button(
            t("v1_btn"),
            key="enter_v1_btn",
            use_container_width=True,
        ):
            st.session_state["app_mode"] = "v1"
            st.rerun()

    with col_v2:
        st.markdown(
            f"""
            <div class="mode-card-equal">
              <div>
                <div class="mode-card-badge">{t("v2_badge")}</div>
                <div class="mode-card-title">{t("v2_card_title")}</div>
                <div class="mode-card-desc">{t("v2_card_desc")}</div>
                <ul class="mode-card-list">
                  <li>{t("v2_card_b1")}</li>
                  <li>{t("v2_card_b2")}</li>
                  <li>{t("v2_card_b3")}</li>
                </ul>
              </div>
            </div>
            """,
            unsafe_allow_html=True,
        )
        st.markdown("<div style='height:12px;'></div>", unsafe_allow_html=True)
        if st.button(
            t("v2_btn"),
            key="enter_v2_btn",
            use_container_width=True,
        ):
            st.session_state["app_mode"] = "v2"
            st.rerun()


def render_sidebar_mode_switcher(current_mode):
    with st.sidebar:
        render_language_selector(f"sb_{current_mode}", in_sidebar=False)
        badge_txt = t("cur_mode_v1") if current_mode == "v1" else t("cur_mode_v2")
        st.markdown(
            f"<div style='border:1px solid rgba(148,163,184,0.4);"
            f"background:rgba(148,163,184,0.12);font-size:12px;font-weight:600;"
            f"padding:5px 10px;border-radius:6px;text-align:center;margin-bottom:8px;'>"
            f"{badge_txt}</div>",
            unsafe_allow_html=True,
        )
        nav1, nav2 = st.columns(2)
        if nav1.button(t("btn_home"), key=f"go_home_{current_mode}", use_container_width=True):
            st.session_state["app_mode"] = "home"
            st.rerun()
        target_m = "v2" if current_mode == "v1" else "v1"
        target_lbl = t("btn_to_v2") if current_mode == "v1" else t("btn_to_v1")
        if nav2.button(target_lbl, key=f"switch_to_{target_m}", use_container_width=True):
            st.session_state["app_mode"] = target_m
            st.rerun()
        st.markdown("---")


# ==================== 缓存版绘图函数（v1.0 & v2.0 共用） ====================
@st.cache_data(show_spinner=False)
def cached_capability_png(data_fp, b, title_str, w_in, h_in, show_outer_border):
    fig = plt.figure(figsize=(w_in, h_in), dpi=170)
    scale_f = min(w_in / 9.6, h_in / 7.2)
    font_panel = max(7.2, 8.3 * scale_f)
    font_title = max(11.5, 13.5 * scale_f)

    gs = fig.add_gridspec(
        2,
        3,
        width_ratios=[1.05, 2.35, 0.95],
        height_ratios=[3.6, 1.15],
        wspace=0.06,
        hspace=0.22,
    )
    ax_left = fig.add_subplot(gs[0, 0])
    ax_mid = fig.add_subplot(gs[0, 1])
    ax_right = fig.add_subplot(gs[0, 2])
    ax_bot_left = fig.add_subplot(gs[1, 0])
    ax_bot_mid = fig.add_subplot(gs[1, 1])
    ax_bot_right = fig.add_subplot(gs[1, 2])
    for ax_tmp in (ax_left, ax_right, ax_bot_left, ax_bot_mid, ax_bot_right):
        ax_tmp.axis("off")

    all_v = b["all_valid_vals"]
    tot_n = b["total_n"]
    s_mean = b["sample_mean"]
    s_ov = b["std_overall"]
    s_wi = b["std_within"]
    p_lsl, p_target, p_usl = b["lsl"], b["target"], b["usl"]

    bins_count = min(38, max(14, int(np.sqrt(tot_n) * 0.55)))
    counts, _, _ = ax_mid.hist(
        all_v,
        bins=bins_count,
        density=True,
        color="#78A2CC",
        edgecolor="#3A5F85",
        linewidth=0.55,
        alpha=0.92,
    )

    span = max(p_usl - p_lsl, 1e-6)
    x_min_c = min(p_lsl - 0.18 * span, float(np.min(all_v)) - 0.08 * span)
    x_max_c = max(p_usl + 0.18 * span, float(np.max(all_v)) + 0.08 * span)
    x_grid = np.linspace(x_min_c, x_max_c, 500)

    line_ov, line_wi = None, None
    if s_ov > 1e-12:
        (line_ov,) = ax_mid.plot(
            x_grid,
            stats.norm.pdf(x_grid, s_mean, s_ov),
            color="#B91C1C",
            lw=1.8,
            label="Overall",
        )
    if s_wi > 1e-12:
        (line_wi,) = ax_mid.plot(
            x_grid,
            stats.norm.pdf(x_grid, s_mean, s_wi),
            color="#374151",
            lw=1.6,
            ls="--",
            label="Within",
        )

    ax_mid.axvline(p_lsl, color="#DC2626", ls="--", lw=1.15)
    ax_mid.axvline(p_usl, color="#DC2626", ls="--", lw=1.15)
    ax_mid.axvline(p_target, color="#16A34A", ls=":", lw=1.1)

    y_peak = max(
        float(np.max(counts)) if len(counts) else 1.0,
        float(np.max(stats.norm.pdf(x_grid, s_mean, s_wi))) if s_wi > 1e-12 else 1.0,
        1e-6,
    )
    ax_mid.set_ylim(0, y_peak * 1.14)
    ax_mid.set_yticks([])
    ax_mid.tick_params(axis="x", labelsize=max(7.5, 8.8 * scale_f))
    ax_mid.grid(True, axis="x", ls=":", alpha=0.45)

    lbl_sz = max(7.5, 8.5 * scale_f)
    ax_mid.text(
        p_lsl, y_peak * 1.16, f"LSL\n{p_lsl:.2f}",
        color="#B91C1C", ha="center", va="bottom", fontsize=lbl_sz, fontweight="bold",
    )
    ax_mid.text(
        p_usl, y_peak * 1.16, f"USL\n{p_usl:.2f}",
        color="#B91C1C", ha="center", va="bottom", fontsize=lbl_sz, fontweight="bold",
    )
    ax_mid.text(
        p_target, y_peak * 1.16, f"Target\n{p_target:.2f}",
        color="#15803D", ha="center", va="bottom", fontsize=lbl_sz,
    )

    left_text = (
        f"Process Data\n----------------------\n"
        f"LSL          {p_lsl:.4f}\nTarget       {p_target:.4f}\nUSL          {p_usl:.4f}\n"
        f"Mean         {s_mean:.4f}\nSample N     {tot_n}\nValid Rows   {len(b['df_clean'])}\n"
        f"Subgroup     {len(b['cols'])}\nStDev(Ov)    {s_ov:.5f}\nStDev(Wi)    {s_wi:.5f}"
    )
    ax_left.text(
        0.95, 0.96, left_text,
        transform=ax_left.transAxes, va="top", ha="right",
        fontsize=font_panel, fontfamily="monospace", color="#1E293B",
    )

    right_text = (
        f"Overall Capability\n------------------\n"
        f"Pp        {b['pp']:.2f}\nPPL       {b['ppl']:.2f}\nPPU       {b['ppu']:.2f}\nPpk       {b['ppk']:.2f}\n\n"
        f"Potential (Within)\n------------------\n"
        f"Cp        {b['cp']:.2f}\nCPL       {b['cpl']:.2f}\nCPU       {b['cpu']:.2f}\nCpk       {b['cpk']:.2f}"
    )
    ax_right.text(
        0.06, 0.96, right_text,
        transform=ax_right.transAxes, va="top", ha="left",
        fontsize=font_panel, fontfamily="monospace", color="#1E293B",
    )

    handles_leg = [h for h in (line_ov, line_wi) if h is not None]
    if handles_leg:
        ax_bot_right.legend(
            handles=handles_leg,
            loc="upper left",
            bbox_to_anchor=(0.04, 0.98),
            fontsize=font_panel,
        )

    ppm_text = (
        f"Performance (PPM)        Observed    Exp. Overall    Exp. Within\n"
        f"----------------------------------------------------------------\n"
        f"PPM < LSL               {b['obs_lt_lsl']:9.2f}       {b['exp_ov_lt_lsl']:9.2f}      {b['exp_wi_lt_lsl']:9.2f}\n"
        f"PPM > USL               {b['obs_gt_usl']:9.2f}       {b['exp_ov_gt_usl']:9.2f}      {b['exp_wi_gt_usl']:9.2f}\n"
        f"Total PPM               {b['obs_total']:9.2f}       {b['exp_ov_total']:9.2f}      {b['exp_wi_total']:9.2f}"
    )
    ax_bot_mid.text(
        0.5, 0.92, ppm_text,
        transform=ax_bot_mid.transAxes, va="top", ha="center",
        fontsize=max(7.0, font_panel * 0.96), fontfamily="monospace", color="#1E293B",
        bbox=dict(boxstyle="round,pad=0.4", facecolor="#F8FAFC", edgecolor="#E2E8F0"),
    )

    fig.suptitle(
        title_str,
        fontsize=font_title,
        fontweight="bold",
        y=0.96,
        fontproperties=FONT_PROP,
    )
    plt.subplots_adjust(left=0.025, right=0.975, top=0.835, bottom=0.045)
    return save_fig_with_border(fig, show_outer_border, use_tight=False)


@st.cache_data(show_spinner=False)
def cached_box_png(
    data_fp,
    b,
    title_str,
    w_in,
    h_in,
    show_outliers,
    show_median_val,
    show_mean_val,
    decimals,
    show_outer_border,
):
    fig, ax = plt.subplots(figsize=(w_in, h_in), dpi=170)
    df_c = b["df_clean"]
    p_cols = b["cols"]
    p_lsl, p_target, p_usl = b["lsl"], b["target"], b["usl"]

    box_data = [
        arr if len(arr) > 0 else np.array([p_target], dtype=float)
        for arr in (df_c[c].dropna().to_numpy(dtype=float) for c in p_cols)
    ]
    box_labels = [str(c) for c in p_cols]
    n_boxes = len(box_data)
    box_width = 0.42 if n_boxes <= 15 else 0.36

    ax.boxplot(
        box_data,
        tick_labels=box_labels,
        patch_artist=True,
        showfliers=show_outliers,
        widths=box_width,
        boxprops=dict(facecolor="#78A2CC", edgecolor="#2B4C7E", linewidth=1.0),
        medianprops=dict(color="#111827", linewidth=1.3),
        whiskerprops=dict(color="#2B4C7E", linewidth=1.0),
        capprops=dict(color="#2B4C7E", linewidth=1.0),
    )

    ax.axhline(p_usl, color="#DC2626", ls="--", lw=1.2)
    ax.axhline(p_target, color="#DC2626", ls="--", lw=1.0, alpha=0.75)
    ax.axhline(p_lsl, color="#DC2626", ls="--", lw=1.2)

    width_scale = min(w_in / 11.0, 1.15)
    if show_median_val or show_mean_val:
        label_font_size = (
            (8.2 if n_boxes <= 12 else (7.0 if n_boxes <= 22 else 6.0))
            * width_scale
        )
        x_offset = box_width * 0.54
        fmt_str = f"{{:.{decimals}f}}"

        y_min_cur, y_max_cur = ax.get_ylim()
        y_span_cur = max(y_max_cur - y_min_cur, 1e-6)

        for idx, arr in enumerate(box_data):
            x_pos = (idx + 1) + x_offset
            med_v = float(np.median(arr)) if show_median_val else None
            mean_v = float(np.mean(arr)) if show_mean_val else None

            if show_median_val and show_mean_val:
                min_gap = y_span_cur * 0.032
                y_med_txt, y_mean_txt = med_v, mean_v
                if abs(y_mean_txt - y_med_txt) < min_gap:
                    if y_mean_txt >= y_med_txt:
                        y_mean_txt = med_v + min_gap * 0.6
                        y_med_txt = med_v - min_gap * 0.6
                    else:
                        y_mean_txt = med_v - min_gap * 0.6
                        y_med_txt = med_v + min_gap * 0.6
                ax.text(
                    x_pos, y_med_txt, f"Med:{fmt_str.format(med_v)}",
                    va="center", ha="left", fontsize=label_font_size, color="#1F2937",
                )
                ax.text(
                    x_pos, y_mean_txt, f"Avg:{fmt_str.format(mean_v)}",
                    va="center", ha="left", fontsize=label_font_size, color="#1D4ED8",
                )
            elif show_median_val:
                ax.text(
                    x_pos, med_v, fmt_str.format(med_v),
                    va="center", ha="left", fontsize=label_font_size, color="#1F2937",
                )
            elif show_mean_val:
                ax.text(
                    x_pos, mean_v, fmt_str.format(mean_v),
                    va="center", ha="left", fontsize=label_font_size, color="#1D4ED8",
                )

        ax.set_xlim(0.4, n_boxes + 1.05)

    ax_r = ax.twinx()
    ax_r.set_ylim(ax.get_ylim())
    ax_r.set_yticks([p_lsl, p_target, p_usl])
    ax_r.set_yticklabels(
        [f"{p_lsl}", f"{p_target}", f"{p_usl}"],
        color="#B91C1C", fontsize=8.8, fontweight="bold",
    )

    ax.set_title(
        title_str,
        fontsize=max(11.5, 13.5 * width_scale),
        fontweight="bold", pad=12, fontproperties=FONT_PROP,
    )
    ax.set_ylabel("Value", fontsize=10)
    ax.tick_params(axis="x", rotation=45 if len(box_labels) > 5 else 0, labelsize=8.8)
    for lbl in ax.get_xticklabels():
        lbl.set_fontproperties(FONT_PROP)
    ax.grid(True, ls=":", alpha=0.45)
    plt.tight_layout(pad=1.2)
    return save_fig_with_border(fig, show_outer_border, use_tight=False)


@st.cache_data(show_spinner=False)
def cached_time_series_png(
    data_fp,
    b,
    title_str,
    w_in,
    h_in,
    x_mode_opt,
    y_mode_opt,
    ymin_val,
    ymax_val,
    show_outer_border,
):
    fig, ax = plt.subplots(figsize=(w_in, h_in), dpi=170)
    df_c = b["df_clean"]
    p_cols = b["cols"]
    p_lsl, p_target, p_usl = b["lsl"], b["target"], b["usl"]

    if "Row Index" in x_mode_opt and "Row_Index" in df_c.columns:
        x_seq = df_c["Row_Index"].to_numpy(dtype=int)
        x_label_text = "Original Row Index"
    else:
        x_seq = np.arange(1, len(df_c) + 1)
        x_label_text = "Filtered Sequence Index (1..N)"

    markers = ["o", "s", "D", "^", "v", "<", ">", "p", "*", "h"]
    cmap = plt.get_cmap("tab20")
    step_mark = max(1, len(x_seq) // 250)

    for idx, col_name in enumerate(p_cols):
        y_col = df_c[col_name].to_numpy(dtype=float)
        ax.plot(
            x_seq,
            y_col,
            color=cmap(idx % 20),
            lw=1.1,
            marker=markers[idx % len(markers)],
            markersize=3.2,
            markevery=step_mark,
            alpha=0.85,
            label=str(col_name),
        )

    ax.axhline(p_usl, color="#DC2626", ls="--", lw=1.2)
    ax.axhline(p_target, color="#DC2626", ls="--", lw=1.0, alpha=0.75)
    ax.axhline(p_lsl, color="#DC2626", ls="--", lw=1.2)

    if (
        "Manual" in y_mode_opt
        and ymin_val is not None
        and ymax_val is not None
        and ymin_val < ymax_val
    ):
        ax.set_ylim(ymin_val, ymax_val)

    width_scale = min(w_in / 11.0, 1.15)
    ax.set_title(
        title_str,
        fontsize=max(11.5, 13.5 * width_scale),
        fontweight="bold", pad=12, fontproperties=FONT_PROP,
    )
    ax.set_xlabel(x_label_text, fontsize=10)
    ax.set_ylabel("Value", fontsize=10)
    ax.grid(True, ls=":", alpha=0.45)

    handles, labels_ts = ax.get_legend_handles_labels()
    if w_in / h_in < 1.55:
        n_cols_leg = min(5, max(3, len(handles[:20]) // 3))
        ax.legend(
            handles[:20], labels_ts[:20],
            loc="upper center", bbox_to_anchor=(0.5, -0.15),
            ncol=n_cols_leg, prop=FONT_PROP, fontsize=7.6, frameon=True,
        )
    else:
        leg = ax.legend(
            handles[:20], labels_ts[:20],
            title="Variables" if len(handles) <= 20 else "Variables (Top 20)",
            bbox_to_anchor=(1.02, 1), loc="upper left",
            prop=FONT_PROP, fontsize=8.0,
        )
        leg.get_title().set_fontsize(8.8)

    plt.tight_layout(pad=1.0)
    return save_fig_with_border(fig, show_outer_border, use_tight=True)


@st.cache_data(show_spinner=False)
def cached_scatter_series_png(
    data_fp,
    b,
    title_str,
    w_in,
    h_in,
    x_mode_opt,
    y_mode_opt,
    ymin_val,
    ymax_val,
    point_size,
    show_outer_border,
):
    fig, ax = plt.subplots(figsize=(w_in, h_in), dpi=170)
    df_c = b["df_clean"]
    p_cols = b["cols"]
    p_lsl, p_target, p_usl = b["lsl"], b["target"], b["usl"]

    if "Row Index" in x_mode_opt and "Row_Index" in df_c.columns:
        x_seq = df_c["Row_Index"].to_numpy(dtype=int)
        x_label_text = "Original Row Index"
    else:
        x_seq = np.arange(1, len(df_c) + 1)
        x_label_text = "Filtered Sequence Index (1..N)"

    n_pts = len(x_seq)
    if point_size is None:
        pt_s = 4.5 if n_pts > 5000 else (7.0 if n_pts > 1500 else 11.0)
    else:
        pt_s = float(point_size)

    markers = ["o", "s", "D", "^", "v", "<", ">", "p", "*", "h"]
    cmap = plt.get_cmap("tab20")

    for idx, col_name in enumerate(p_cols):
        y_col = df_c[col_name].to_numpy(dtype=float)
        ax.scatter(
            x_seq, y_col,
            color=cmap(idx % 20), marker=markers[idx % len(markers)],
            s=pt_s, alpha=0.72, edgecolors="none", label=str(col_name),
        )

    ax.axhline(p_usl, color="#DC2626", ls="--", lw=1.2)
    ax.axhline(p_target, color="#DC2626", ls="--", lw=1.0, alpha=0.75)
    ax.axhline(p_lsl, color="#DC2626", ls="--", lw=1.2)

    if (
        "Manual" in y_mode_opt
        and ymin_val is not None
        and ymax_val is not None
        and ymin_val < ymax_val
    ):
        ax.set_ylim(ymin_val, ymax_val)

    width_scale = min(w_in / 11.0, 1.15)
    ax.set_title(
        title_str,
        fontsize=max(11.5, 13.5 * width_scale),
        fontweight="bold", pad=12, fontproperties=FONT_PROP,
    )
    ax.set_xlabel(x_label_text, fontsize=10)
    ax.set_ylabel("Value", fontsize=10)
    ax.grid(True, ls=":", alpha=0.45)

    handles, labels_sc = ax.get_legend_handles_labels()
    if w_in / h_in < 1.55:
        n_cols_leg = min(5, max(3, len(handles[:20]) // 3))
        ax.legend(
            handles[:20], labels_sc[:20],
            loc="upper center", bbox_to_anchor=(0.5, -0.15),
            ncol=n_cols_leg, prop=FONT_PROP, fontsize=7.6, frameon=True,
        )
    else:
        leg = ax.legend(
            handles[:20], labels_sc[:20],
            title="Variables" if len(handles) <= 20 else "Variables (Top 20)",
            bbox_to_anchor=(1.02, 1), loc="upper left",
            prop=FONT_PROP, fontsize=8.0,
        )
        leg.get_title().set_fontsize(8.8)

    plt.tight_layout(pad=1.0)
    return save_fig_with_border(fig, show_outer_border, use_tight=True)


@st.cache_data(show_spinner=False)
def cached_row_mean_png(
    data_fp,
    b,
    title_str,
    w_in,
    h_in,
    x_mode_opt,
    y_mode_opt,
    ymin_val,
    ymax_val,
    show_outer_border,
    lang="zh",
):
    fig, ax = plt.subplots(figsize=(w_in, h_in), dpi=170)
    ax.set_facecolor("white")
    df_c = b["df_clean"]
    p_lsl, p_target, p_usl = b["lsl"], b["target"], b["usl"]

    if "Row Index" in x_mode_opt and "Row_Index" in df_c.columns:
        x_seq = df_c["Row_Index"].to_numpy(dtype=int)
    else:
        x_seq = np.arange(1, len(df_c) + 1)

    y_mean_series = df_c["_Row_Mean_"].to_numpy(dtype=float)

    lbls = (
        ("目标值", "规格上限", "规格下限", "平均值")
        if lang == "zh"
        else ("Target", "USL", "LSL", "Row Mean")
    )

    ax.plot(x_seq, np.full_like(x_seq, p_target, dtype=float), color="#4472C4", lw=2.5, label=lbls[0])
    ax.plot(x_seq, np.full_like(x_seq, p_usl, dtype=float), color="#ED7D31", lw=2.5, label=lbls[1])
    ax.plot(x_seq, np.full_like(x_seq, p_lsl, dtype=float), color="#A5A5A5", lw=2.5, label=lbls[2])
    ax.plot(x_seq, y_mean_series, color="#FFC000", lw=2.2, label=lbls[3])

    if (
        "Manual" in y_mode_opt
        and ymin_val is not None
        and ymax_val is not None
        and ymin_val < ymax_val
    ):
        ax.set_ylim(ymin_val, ymax_val)
    else:
        spec_span = max(p_usl - p_lsl, 1e-6)
        y_low = min(p_lsl - 0.5 * spec_span, float(np.min(y_mean_series)) - 0.15 * spec_span)
        y_high = max(p_usl + 0.25 * spec_span, float(np.max(y_mean_series)) + 0.15 * spec_span)
        ax.set_ylim(y_low, y_high)

    if len(x_seq) >= 2 and x_seq[-1] > x_seq[0]:
        ax.set_xlim(x_seq[0], x_seq[-1])

    if len(x_seq) > 1:
        n_ticks = max(12, int(w_in * 2.1))
        tick_step = max(1, len(x_seq) // n_ticks)
        tick_positions = x_seq[::tick_step]
        ax.set_xticks(tick_positions)
        ax.set_xticklabels(
            [str(v) for v in tick_positions],
            rotation=90, fontsize=9.0, color="#595959",
        )

    ax.tick_params(axis="y", labelsize=9.5, colors="#595959", length=0)
    ax.tick_params(axis="x", length=0, pad=5)
    ax.yaxis.grid(True, linestyle="-", linewidth=0.8, color="#D9D9D9")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_visible(False)

    width_scale = min(w_in / 10.5, 1.15)
    ax.set_title(
        title_str,
        fontsize=max(13.5, 16.5 * width_scale),
        fontweight="normal", color="#595959", pad=16, fontproperties=FONT_PROP,
    )

    leg = ax.legend(
        loc="upper center", bbox_to_anchor=(0.5, -0.14),
        ncol=4, frameon=False, prop=FONT_PROP, fontsize=10.5,
        handlelength=2.2, columnspacing=1.8,
    )
    for text in leg.get_texts():
        text.set_color("#595959")

    plt.tight_layout(pad=1.0)
    return save_fig_with_border(fig, show_outer_border, use_tight=True)


@st.cache_data(show_spinner=False)
def cached_grouped_histogram_png(
    batch_labels_all,
    p_batch_dict,
    title_str,
    bins_num,
    y_metric,
    show_normal_fit,
    show_spec_lines,
    show_outer_border,
    lang="zh",
):
    active_labels = [lbl for lbl in batch_labels_all if lbl in p_batch_dict]
    first_b = p_batch_dict[active_labels[0]]
    p_lsl, p_target, p_usl = first_b["lsl"], first_b["target"], first_b["usl"]

    fig, ax = plt.subplots(figsize=(11.5, 5.8), dpi=170)
    ax.set_facecolor("white")

    all_concat = np.concatenate([p_batch_dict[lbl]["all_valid_vals"] for lbl in active_labels])
    x_min_d, x_max_d = float(np.min(all_concat)), float(np.max(all_concat))
    if x_max_d <= x_min_d:
        x_max_d = x_min_d + 1.0
    bin_edges = np.linspace(x_min_d, x_max_d, int(bins_num) + 1)
    bin_width = bin_edges[1] - bin_edges[0]
    is_density = "Density" in y_metric or "密度" in y_metric

    max_y_val = 1.0
    x_curve = np.linspace(
        min(x_min_d, p_lsl if show_spec_lines else x_min_d) - 0.5 * bin_width,
        max(x_max_d, p_usl if show_spec_lines else x_max_d) + 0.5 * bin_width,
        400,
    )

    for idx, lbl in enumerate(active_labels):
        b = p_batch_dict[lbl]
        vals = b["all_valid_vals"]
        col_fill = BATCH_COLORS[idx % len(BATCH_COLORS)]
        col_edge = BATCH_EDGE_COLORS[idx % len(BATCH_EDGE_COLORS)]

        counts_arr, _, _ = ax.hist(
            vals,
            bins=bin_edges,
            density=is_density,
            color=col_fill,
            edgecolor=col_edge,
            linewidth=0.75,
            alpha=0.46,
            label=f"{lbl} (N={len(vals)}, μ={b['sample_mean']:.3f})",
        )
        if len(counts_arr) > 0:
            max_y_val = max(max_y_val, float(np.max(counts_arr)))

        if show_normal_fit and len(vals) >= 2:
            mu_v = float(np.mean(vals))
            sd_v = float(np.std(vals, ddof=1))
            if sd_v > 1e-12:
                pdf_y = stats.norm.pdf(x_curve, mu_v, sd_v)
                curve_y = pdf_y if is_density else pdf_y * len(vals) * bin_width
                max_y_val = max(max_y_val, float(np.max(curve_y)))
                fit_tag = "正态拟合" if lang == "zh" else "Normal Fit"
                ax.plot(
                    x_curve, curve_y,
                    color=col_edge, lw=1.8, ls="-", alpha=0.92,
                    label=f"{lbl} {fit_tag} (σ={sd_v:.4f})",
                )

    if show_spec_lines:
        ax.axvline(p_lsl, color="#DC2626", ls="--", lw=1.25, label=f"LSL ({p_lsl})")
        ax.axvline(p_target, color="#16A34A", ls="-.", lw=1.1, label=f"Target ({p_target})")
        ax.axvline(p_usl, color="#DC2626", ls="--", lw=1.25, label=f"USL ({p_usl})")

    ax.set_ylim(0, max_y_val * 1.12)
    ax.set_title(title_str, fontsize=13, fontweight="bold", pad=12, fontproperties=FONT_PROP)
    ax.set_xlabel("测量值" if lang == "zh" else "Value", fontsize=10, fontproperties=FONT_PROP)
    ax.set_ylabel(
        ("概率密度" if is_density else "频数") if lang == "zh" else ("Density" if is_density else "Count"),
        fontsize=10, fontproperties=FONT_PROP,
    )
    ax.tick_params(axis="both", labelsize=9, colors="#475569")
    ax.grid(True, ls=":", alpha=0.45, color="#CBD5E1")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)

    ax.legend(
        prop=FONT_PROP, fontsize=8.2, loc="upper right",
        frameon=True, facecolor="white", edgecolor="#E2E8F0",
    )
    plt.tight_layout()
    return save_fig_with_border(fig, show_outer_border, use_tight=True)


@st.cache_data(show_spinner=False)
def cached_multi_batch_comparison_png(
    batch_labels_all, p_batch_dict, title_str, show_outer_border, lang="zh"
):
    active_labels = [lbl for lbl in batch_labels_all if lbl in p_batch_dict]
    first_b = p_batch_dict[active_labels[0]]
    p_lsl, p_target, p_usl = first_b["lsl"], first_b["target"], first_b["usl"]

    fig = plt.figure(figsize=(12.2, 6.2), dpi=170)
    gs = fig.add_gridspec(1, 2, width_ratios=[2.2, 1.25], wspace=0.25)
    ax_dist = fig.add_subplot(gs[0, 0])
    ax_kpi = fig.add_subplot(gs[0, 1])

    span = max(p_usl - p_lsl, 1e-6)
    all_concat = np.concatenate([p_batch_dict[lbl]["all_valid_vals"] for lbl in active_labels])
    x_min = min(p_lsl - 0.15 * span, float(np.min(all_concat)) - 0.05 * span)
    x_max = max(p_usl + 0.15 * span, float(np.max(all_concat)) + 0.05 * span)
    x_grid = np.linspace(x_min, x_max, 400)

    for idx, lbl in enumerate(active_labels):
        b = p_batch_dict[lbl]
        col = BATCH_COLORS[idx % len(BATCH_COLORS)]
        s_ov = b["std_overall"]
        if s_ov > 1e-12:
            ax_dist.plot(
                x_grid,
                stats.norm.pdf(x_grid, b["sample_mean"], s_ov),
                color=col, lw=2.0,
                label=f"{lbl} (CPK={b['cpk']:.2f}, μ={b['sample_mean']:.3f})",
            )
        ax_dist.axvline(b["sample_mean"], color=col, ls=":", lw=1.1, alpha=0.8)

    ax_dist.axvline(p_lsl, color="#DC2626", ls="--", lw=1.3)
    ax_dist.axvline(p_usl, color="#DC2626", ls="--", lw=1.3)
    ax_dist.axvline(p_target, color="#16A34A", ls="-.", lw=1.1)

    y_top = ax_dist.get_ylim()[1]
    ax_dist.text(p_lsl, y_top * 0.98, f"LSL {p_lsl}", color="#B91C1C", ha="center", va="top", fontsize=8.2, fontweight="bold")
    ax_dist.text(p_usl, y_top * 0.98, f"USL {p_usl}", color="#B91C1C", ha="center", va="top", fontsize=8.2, fontweight="bold")
    ax_dist.text(p_target, y_top * 0.98, f"Tgt {p_target}", color="#15803D", ha="center", va="top", fontsize=8.2)

    ax_dist.set_title(
        "各批次正态分布与中心偏移对比" if lang == "zh" else "Normal Distribution & Centering Comparison",
        fontsize=10.5, fontproperties=FONT_PROP,
    )
    ax_dist.set_xlabel("测量值" if lang == "zh" else "Value", fontsize=9.5, fontproperties=FONT_PROP)
    ax_dist.set_ylabel("概率密度" if lang == "zh" else "Density", fontsize=9.5, fontproperties=FONT_PROP)
    ax_dist.legend(prop=FONT_PROP, fontsize=8.0, loc="upper left")
    ax_dist.grid(True, ls=":", alpha=0.45)

    x_pos = np.arange(len(active_labels))
    bar_w = 0.34
    cpk_vals = [p_batch_dict[lbl]["cpk"] for lbl in active_labels]
    ppk_vals = [p_batch_dict[lbl]["ppk"] for lbl in active_labels]

    bars1 = ax_kpi.bar(
        x_pos - bar_w / 2, cpk_vals, width=bar_w, color="#2563EB",
        label="CPK (Within)" if lang == "en" else "CPK (组内)",
    )
    bars2 = ax_kpi.bar(
        x_pos + bar_w / 2, ppk_vals, width=bar_w, color="#93C5FD", edgecolor="#1D4ED8",
        label="PPK (Overall)" if lang == "en" else "PPK (整体)",
    )
    ax_kpi.axhline(1.33, color="#16A34A", ls="--", lw=1.1, label="Target 1.33" if lang == "en" else "基准 1.33")
    ax_kpi.axhline(1.00, color="#DC2626", ls=":", lw=1.0, label="Min 1.00" if lang == "en" else "警戒 1.00")

    for br in list(bars1) + list(bars2):
        h_val = br.get_height()
        if np.isfinite(h_val):
            ax_kpi.text(
                br.get_x() + br.get_width() / 2, h_val + 0.03, f"{h_val:.2f}",
                ha="center", va="bottom", fontsize=7.8,
            )

    ax_kpi.set_xticks(x_pos)
    ax_kpi.set_xticklabels(
        [lbl.split(":")[0] for lbl in active_labels],
        fontsize=8.8, fontproperties=FONT_PROP,
    )
    valid_bars = [v for v in (cpk_vals + ppk_vals) if np.isfinite(v)]
    top_bar_y = max(1.8, (max(valid_bars) * 1.22) if valid_bars else 1.8)
    ax_kpi.set_ylim(0, top_bar_y)
    ax_kpi.set_title(
        "各批次过程能力指数对比" if lang == "zh" else "CPK / PPK Index Comparison",
        fontsize=10.5, fontproperties=FONT_PROP,
    )
    ax_kpi.legend(prop=FONT_PROP, fontsize=7.6, loc="upper right")
    ax_kpi.grid(True, axis="y", ls=":", alpha=0.45)

    fig.suptitle(title_str, fontsize=13, fontweight="bold", y=0.98, fontproperties=FONT_PROP)
    plt.tight_layout(rect=[0, 0, 1, 0.93])
    return save_fig_with_border(fig, show_outer_border, use_tight=True)


@st.cache_data(show_spinner=False)
def cached_multi_batch_mean_trend_png(
    batch_labels_all, p_batch_dict, title_str, show_outer_border, lang="zh"
):
    active_labels = [lbl for lbl in batch_labels_all if lbl in p_batch_dict]
    first_b = p_batch_dict[active_labels[0]]
    p_lsl, p_target, p_usl = first_b["lsl"], first_b["target"], first_b["usl"]

    fig, ax = plt.subplots(figsize=(12.8, 5.4), dpi=170)
    max_len = 1
    for idx, lbl in enumerate(active_labels):
        y_m = p_batch_dict[lbl]["df_clean"]["_Row_Mean_"].to_numpy(dtype=float)
        x_s = np.arange(1, len(y_m) + 1)
        max_len = max(max_len, len(y_m))
        ax.plot(x_s, y_m, color=BATCH_COLORS[idx % len(BATCH_COLORS)], lw=1.8, alpha=0.88, label=lbl)

    ax.axhline(p_usl, color="#DC2626", ls="--", lw=1.2, label=f"USL ({p_usl})")
    ax.axhline(p_target, color="#16A34A", ls="-.", lw=1.1, label=f"Target ({p_target})")
    ax.axhline(p_lsl, color="#DC2626", ls="--", lw=1.2, label=f"LSL ({p_lsl})")

    ax.set_xlim(1, max(2, max_len))
    ax.set_title(title_str, fontsize=12.5, fontweight="bold", fontproperties=FONT_PROP)
    ax.set_xlabel("区间内样本序号 (1..N)" if lang == "zh" else "Sample Index (1..N)", fontsize=9.5, fontproperties=FONT_PROP)
    ax.set_ylabel("行均值" if lang == "zh" else "Row Mean", fontsize=9.5, fontproperties=FONT_PROP)
    ax.grid(True, ls=":", alpha=0.45)
    ax.legend(prop=FONT_PROP, fontsize=8.2, ncol=min(5, len(active_labels) + 3))
    plt.tight_layout()
    return save_fig_with_border(fig, show_outer_border, use_tight=True)


# ==============================================================================
#                   版本 1.0：单批 / 多同表头批次纵向堆叠分析
# ==============================================================================
def run_v1_app():
    render_sidebar_mode_switcher("v1")
    lang = st.session_state.get("ui_lang", "zh")

    def render_v1_header(stacked_info_text=None):
        st.markdown(
            f"<span style='border:1px solid rgba(148,163,184,0.4);"
            f"background:rgba(148,163,184,0.12);font-size:11px;font-weight:600;"
            f"padding:2px 10px;border-radius:999px;'>{t('v1_badge')}</span>",
            unsafe_allow_html=True,
        )
        st.title(t("app_title"))
        st.caption("Created by xu")
        if stacked_info_text:
            st.markdown(
                f"<div style='border-left:4px solid #64748B;background:rgba(100,116,139,0.08);"
                f"padding:8px 13px;border-radius:0 8px 8px 0;margin:6px 0 12px 0;font-size:13px;'>"
                f"{stacked_info_text}</div>",
                unsafe_allow_html=True,
            )

    st.sidebar.header(t("sec1_v1"))
    uploaded_files = st.sidebar.file_uploader(
        t("up_v1"),
        type=["xlsx", "xls", "csv"],
        accept_multiple_files=True,
        key="v1_uploader",
    )

    if not uploaded_files:
        render_v1_header()
        st.info(t("hint_v1"))
        st.stop()

    file_sheets_list = []
    for f_idx, up_f in enumerate(uploaded_files):
        try:
            s_dict = load_workbook_sheets(up_f.getvalue(), up_f.name)
        except Exception as exc:
            st.error(f"[{up_f.name}] Error: {exc}")
            st.stop()
        file_sheets_list.append({
            "idx": f_idx,
            "name": up_f.name,
            "sheets": s_dict,
        })

    common_sheet_names = [
        sh
        for sh in file_sheets_list[0]["sheets"].keys()
        if all(sh in item["sheets"] for item in file_sheets_list[1:])
    ]
    sheet_options = (
        common_sheet_names
        if common_sheet_names
        else list(file_sheets_list[0]["sheets"].keys())
    )

    selected_sheet = st.sidebar.selectbox(
        t("sheet_sel"), sheet_options, key="v1_sheet_sel"
    )

    stacked_parts = []
    used_sources = []
    for item in file_sheets_list:
        s_map = item["sheets"]
        if selected_sheet in s_map:
            part_df = s_map[selected_sheet].copy()
            actual_sh = selected_sheet
        else:
            fallback_sh = list(s_map.keys())[0]
            part_df = s_map[fallback_sh].copy()
            actual_sh = fallback_sh

        part_df = part_df.dropna(how="all").reset_index(drop=True)
        if part_df.empty:
            continue

        src_label = (
            item["name"]
            if len(s_map) == 1
            else f"{item['name']} [{actual_sh}]"
        )
        part_df.insert(0, "File_Row", np.arange(1, len(part_df) + 1))
        part_df.insert(0, "Source_Batch", src_label)
        stacked_parts.append(part_df)
        used_sources.append(f"{src_label} ({len(part_df)})")

    if not stacked_parts:
        st.error("No valid data found in selected sheet.")
        st.stop()

    df_raw = pd.concat(stacked_parts, ignore_index=True)
    df_raw = df_raw.dropna(how="all").reset_index(drop=True)
    df_raw.insert(0, "Row_Index", np.arange(1, len(df_raw) + 1))

    stacked_banner = None
    if len(stacked_parts) > 1:
        if lang == "zh":
            stacked_banner = (
                f"<strong>多批次堆叠合并状态：</strong>已将 <strong>{len(stacked_parts)} 个文件</strong> 纵向堆叠，"
                f"合计 <strong>{len(df_raw)} 行</strong>（{' → '.join(used_sources)}）。"
            )
        else:
            stacked_banner = (
                f"<strong>Stacked Files:</strong> Merged <strong>{len(stacked_parts)} files</strong> vertically, "
                f"total <strong>{len(df_raw)} rows</strong> ({' → '.join(used_sources)})."
            )

    numeric_cols_all = []
    for col in df_raw.columns:
        if col in ("Row_Index", "File_Row", "Source_Batch"):
            continue
        converted = pd.to_numeric(df_raw[col], errors="coerce")
        non_null = df_raw[col].notna().sum()
        if non_null > 0 and converted.notna().sum() / non_null >= 0.3:
            df_raw[col] = converted
            numeric_cols_all.append(col)

    if not numeric_cols_all:
        st.error("No numeric measurement columns detected.")
        st.stop()

    spec_info = detect_spec_from_columns(df_raw, df_raw.columns)
    measurement_candidates = [
        c for c in numeric_cols_all if c not in spec_info["spec_cols"]
    ]
    if not measurement_candidates:
        measurement_candidates = numeric_cols_all

    group_order, inferred_groups = infer_parameter_groups(measurement_candidates)
    suggested_default_groups = [
        g for g in group_order if not is_likely_non_measurement(g)
    ]

    files_sig = "||".join(
        f"{it['name']}:{len(it['sheets'])}" for it in file_sheets_list
    )
    dataset_key = f"{files_sig}::{selected_sheet}::{len(df_raw)}"

    if st.session_state.get("v1_active_dataset_key") != dataset_key:
        st.session_state["v1_active_dataset_key"] = dataset_key
        st.session_state["v1_project_groups_map"] = {
            k: list(v) for k, v in inferred_groups.items()
        }
        st.session_state["v1_draft_projects"] = list(suggested_default_groups)
        st.session_state["v1_confirmed_projects"] = list(suggested_default_groups)
        st.session_state["v1_confirmed_groups_snapshot"] = {
            k: list(v) for k, v in inferred_groups.items()
        }
        st.session_state["v1_selection_dirty"] = False
        st.session_state["v1_project_specs_map"] = {}
        st.session_state["v1_draft_specs_map"] = {}
        st.session_state["v1_spec_dirty"] = False

    proj_map = st.session_state.setdefault(
        "v1_project_groups_map", {k: list(v) for k, v in inferred_groups.items()}
    )
    available_proj_names = list(proj_map.keys())

    draft_default = [
        p
        for p in st.session_state.get("v1_draft_projects", suggested_default_groups)
        if p in available_proj_names
    ]

    selected_projects = st.sidebar.multiselect(
        t("proj_sel_v1"),
        options=available_proj_names,
        default=draft_default,
        key=f"v1_ms_draft_projects_{dataset_key}",
    )
    st.session_state["v1_draft_projects"] = selected_projects

    cols_changed_in_expander = False
    with st.sidebar.expander(t("exp_cols"), expanded=False):
        for p_name in available_proj_names:
            updated_cols = st.multiselect(
                f"[{p_name}]",
                options=numeric_cols_all,
                default=[c for c in proj_map[p_name] if c in numeric_cols_all],
                key=f"v1_cols_for_{dataset_key}_{p_name}",
            )
            if updated_cols and updated_cols != proj_map[p_name]:
                proj_map[p_name] = updated_cols
                cols_changed_in_expander = True

        new_grp_name = st.text_input(
            "新增项目组" if lang == "zh" else "New Group Name",
            value="",
            key=f"v1_new_grp_name_{dataset_key}",
        )
        new_grp_cols = st.multiselect(
            "选择通道列" if lang == "zh" else "Select Channels",
            options=numeric_cols_all,
            default=[],
            key=f"v1_new_grp_cols_{dataset_key}",
        )
        if st.button(
            "添加项目组" if lang == "zh" else "Add Group",
            key=f"v1_btn_add_grp_{dataset_key}",
            use_container_width=True,
        ):
            if new_grp_name.strip() and new_grp_cols:
                g_clean = new_grp_name.strip()
                proj_map[g_clean] = list(new_grp_cols)
                if g_clean not in st.session_state["v1_draft_projects"]:
                    st.session_state["v1_draft_projects"].append(g_clean)
                st.session_state["v1_selection_dirty"] = True
                st.rerun()

    prev_confirmed = st.session_state.get("v1_confirmed_projects", [])
    prev_snapshot = st.session_state.get("v1_confirmed_groups_snapshot", {})
    current_selected_non_empty = [
        p for p in selected_projects if len(proj_map.get(p, [])) > 0
    ]
    current_snapshot = {
        p: list(proj_map.get(p, [])) for p in current_selected_non_empty
    }

    if (
        current_selected_non_empty != prev_confirmed
        or current_snapshot != prev_snapshot
        or cols_changed_in_expander
    ):
        st.session_state["v1_selection_dirty"] = True

    def compute_recommended_spec(df_src, cols_sel, s_info):
        vals = df_src[list(cols_sel)].to_numpy(dtype=float)
        valid_v = vals[~np.isnan(vals)]
        if len(valid_v) > 0:
            mid = float(np.median(valid_v))
            mad = float(np.median(np.abs(valid_v - mid)))
            robust_std = mad * 1.4826 if mad > 0 else float(np.std(valid_v, ddof=1))
            half_tol = max(round(robust_std * 4.5, 4), 0.2) if robust_std > 0 else 1.0
        else:
            mid, half_tol = 0.0, 1.0

        rec_lsl = (
            s_info["lsl"] if s_info["lsl"] is not None else round(mid - half_tol, 4)
        )
        rec_usl = (
            s_info["usl"] if s_info["usl"] is not None else round(mid + half_tol, 4)
        )
        if s_info["target"] is not None:
            rec_target = s_info["target"]
        elif s_info["lsl"] is not None and s_info["usl"] is not None:
            rec_target = round((s_info["lsl"] + s_info["usl"]) / 2.0, 4)
        else:
            rec_target = round(mid, 4)
        if rec_lsl >= rec_usl:
            rec_lsl, rec_usl = round(mid - 1.0, 4), round(mid + 1.0, 4)
        return float(rec_lsl), float(rec_target), float(rec_usl)

    specs_map = st.session_state.setdefault("v1_project_specs_map", {})
    draft_specs_map = st.session_state.setdefault("v1_draft_specs_map", {})

    for p_name in current_selected_non_empty:
        p_key = f"{dataset_key}::{p_name}"
        if p_key not in specs_map:
            rl, rt, ru = compute_recommended_spec(df_raw, proj_map[p_name], spec_info)
            specs_map[p_key] = {"lsl": rl, "target": rt, "usl": ru}
        if p_key not in draft_specs_map:
            draft_specs_map[p_key] = dict(specs_map[p_key])

    def _sync_draft_spec(p_key, field_name, widget_key):
        draft_specs_map.setdefault(p_key, dict(specs_map.get(p_key, {})))
        draft_specs_map[p_key][field_name] = float(st.session_state[widget_key])
        st.session_state["v1_spec_dirty"] = True

    def _reestimate_v1_spec_callback(
        f_key, l_key, t_key, u_key, df_ref, cols_ref, sp_ref
    ):
        rl, rt, ru = compute_recommended_spec(df_ref, cols_ref, sp_ref)
        draft_specs_map[f_key] = {"lsl": rl, "target": rt, "usl": ru}
        st.session_state[l_key] = rl
        st.session_state[t_key] = rt
        st.session_state[u_key] = ru
        st.session_state["v1_spec_dirty"] = True

    generate_clicked = st.sidebar.button(
        t("btn_gen"),
        key=f"v1_btn_gen_charts_{dataset_key}",
        type="primary",
        use_container_width=True,
    )
    if generate_clicked:
        st.session_state["v1_confirmed_projects"] = list(current_selected_non_empty)
        st.session_state["v1_confirmed_groups_snapshot"] = {
            p: list(proj_map.get(p, [])) for p in current_selected_non_empty
        }
        st.session_state["v1_selection_dirty"] = False
        for p_name in current_selected_non_empty:
            p_key = f"{dataset_key}::{p_name}"
            if p_key in draft_specs_map:
                cand = draft_specs_map[p_key]
                if cand.get("lsl", 0.0) < cand.get("usl", 0.0):
                    specs_map[p_key] = {
                        "lsl": float(cand["lsl"]),
                        "target": float(cand["target"]),
                        "usl": float(cand["usl"]),
                    }
        st.session_state["v1_spec_dirty"] = False

    if st.session_state.get("v1_selection_dirty", False):
        render_v1_header(stacked_banner)
        if not current_selected_non_empty:
            st.info(
                "当前未选择任何项目，请在左侧选择后点击「生成 / 更新所选项目图表」。"
                if lang == "zh"
                else "No groups selected. Select groups on the left and click 'Generate / Update Charts'."
            )
        else:
            st.warning(
                f"项目或通道列已变更（已选 {len(current_selected_non_empty)} 项），请点击左侧「{t('btn_gen')}」应用更改。"
                if lang == "zh"
                else f"Selection changed ({len(current_selected_non_empty)} selected). Click '{t('btn_gen')}' on the left to update."
            )
        st.stop()

    confirmed_projects = [
        p
        for p in st.session_state.get("v1_confirmed_projects", [])
        if p in available_proj_names and len(proj_map.get(p, [])) > 0
    ]

    if not confirmed_projects:
        render_v1_header(stacked_banner)
        st.info(t("hint_v1"))
        st.stop()

    st.sidebar.header(t("sec2_v1"))
    st.sidebar.caption(t("spec_tip"))

    current_focus_proj = st.sidebar.selectbox(
        t("focus_proj"),
        options=confirmed_projects,
        index=0,
        key=f"v1_focus_spec_proj_{dataset_key}",
    )
    focus_key = f"{dataset_key}::{current_focus_proj}"
    cur_draft_spec = draft_specs_map.setdefault(
        focus_key, dict(specs_map[focus_key])
    )

    sc1, sc2, sc3 = st.sidebar.columns(3)
    lsl_w_key = f"v1_num_lsl_{focus_key}"
    tgt_w_key = f"v1_num_target_{focus_key}"
    usl_w_key = f"v1_num_usl_{focus_key}"

    st.session_state.setdefault(lsl_w_key, float(cur_draft_spec["lsl"]))
    st.session_state.setdefault(tgt_w_key, float(cur_draft_spec["target"]))
    st.session_state.setdefault(usl_w_key, float(cur_draft_spec["usl"]))

    sc1.number_input(
        "LSL",
        format="%.4f",
        key=lsl_w_key,
        on_change=_sync_draft_spec,
        args=(focus_key, "lsl", lsl_w_key),
    )
    sc2.number_input(
        "Target",
        format="%.4f",
        key=tgt_w_key,
        on_change=_sync_draft_spec,
        args=(focus_key, "target", tgt_w_key),
    )
    sc3.number_input(
        "USL",
        format="%.4f",
        key=usl_w_key,
        on_change=_sync_draft_spec,
        args=(focus_key, "usl", usl_w_key),
    )

    if float(draft_specs_map[focus_key]["lsl"]) >= float(
        draft_specs_map[focus_key]["usl"]
    ):
        st.sidebar.warning(f"[{current_focus_proj}] LSL must be less than USL.")

    if st.session_state.get("v1_spec_dirty", False):
        st.sidebar.info(
            "SPEC 已修改待生效，请点上方更新按钮"
            if lang == "zh"
            else "Pending SPEC changes: click 'Generate / Update Charts' above."
        )

    st.sidebar.button(
        t("reest_btn"),
        key=f"v1_btn_reest_spec_{focus_key}",
        on_click=_reestimate_v1_spec_callback,
        args=(
            focus_key,
            lsl_w_key,
            tgt_w_key,
            usl_w_key,
            df_raw,
            proj_map[current_focus_proj],
            spec_info,
        ),
        use_container_width=True,
    )

    if len(confirmed_projects) > 1:
        with st.sidebar.expander(
            "批量查看/修改全部项目 SPEC" if lang == "zh" else "Batch Edit All Project SPECs",
            expanded=False,
        ):
            for p_name in confirmed_projects:
                pk = f"{dataset_key}::{p_name}"
                d_sp = draft_specs_map.setdefault(pk, dict(specs_map[pk]))
                st.caption(f"**{p_name}**")
                b1, b2, b3 = st.columns(3)
                bl_k = f"v1_batch_lsl_{pk}"
                bt_k = f"v1_batch_tgt_{pk}"
                bu_k = f"v1_batch_usl_{pk}"
                st.session_state.setdefault(bl_k, float(d_sp["lsl"]))
                st.session_state.setdefault(bt_k, float(d_sp["target"]))
                st.session_state.setdefault(bu_k, float(d_sp["usl"]))
                b1.number_input(
                    "LSL", format="%.4f", key=bl_k,
                    on_change=_sync_draft_spec, args=(pk, "lsl", bl_k),
                )
                b2.number_input(
                    "Target", format="%.4f", key=bt_k,
                    on_change=_sync_draft_spec, args=(pk, "target", bt_k),
                )
                b3.number_input(
                    "USL", format="%.4f", key=bu_k,
                    on_change=_sync_draft_spec, args=(pk, "usl", bu_k),
                )

    st.sidebar.header(t("sec3_title"))
    active_ref_lsl = float(specs_map[focus_key]["lsl"])
    active_ref_usl = float(specs_map[focus_key]["usl"])

    spike_mode = st.sidebar.selectbox(
        t("spike_label"),
        options=[
            "智能抗差识别（偏离中位数 N 倍 MAD）",
            "按各项目 SPEC 公差倍数识别",
            "自定义单点有效数值区间",
            "不启用单点屏蔽",
        ],
        index=0,
        key=f"v1_spike_mode_{dataset_key}",
    )

    spike_param_val = 15.0
    pt_min_val, pt_max_val = None, None
    if spike_mode == "智能抗差识别（偏离中位数 N 倍 MAD）":
        sp_c1, sp_c2 = st.sidebar.columns([1.15, 1.35])
        spike_param_val = sp_c1.number_input(
            "MAD 倍数", min_value=3.0, max_value=200.0, value=15.0, step=1.0,
            key=f"v1_mad_mult_{dataset_key}",
        )
        spike_action = sp_c2.selectbox(
            "异常点处理",
            options=["置空该单元格（保留行内其他列）", "剔除包含异常点的整行"],
            index=0, key=f"v1_sp_act_mad_{dataset_key}",
        )
    elif spike_mode == "按各项目 SPEC 公差倍数识别":
        sp_c1, sp_c2 = st.sidebar.columns([1.15, 1.35])
        spike_param_val = sp_c1.number_input(
            "公差倍数", min_value=1.0, max_value=50.0, value=3.0, step=0.5,
            key=f"v1_tol_mult_{dataset_key}",
        )
        spike_action = sp_c2.selectbox(
            "异常点处理",
            options=["置空该单元格（保留行内其他列）", "剔除包含异常点的整行"],
            index=0, key=f"v1_sp_act_tol_{dataset_key}",
        )
    elif spike_mode == "自定义单点有效数值区间":
        sp_c1, sp_c2 = st.sidebar.columns(2)
        pt_min_val = sp_c1.number_input(
            "单点最小值",
            value=float(active_ref_lsl - (active_ref_usl - active_ref_lsl)),
            format="%.4f", key=f"v1_pt_min_{dataset_key}",
        )
        pt_max_val = sp_c2.number_input(
            "单点最大值",
            value=float(active_ref_usl + (active_ref_usl - active_ref_lsl)),
            format="%.4f", key=f"v1_pt_max_{dataset_key}",
        )
        spike_action = st.sidebar.selectbox(
            "异常点处理",
            options=["置空该单元格（保留行内其他列）", "剔除包含异常点的整行"],
            index=0, key=f"v1_sp_act_rng_{dataset_key}",
        )
    else:
        spike_action = "置空该单元格（保留行内其他列）"

    exclude_ranges_str = st.sidebar.text_input(
        t("excl_rows"), value="", placeholder="1-250, 600-630",
        key=f"v1_excl_rows_{dataset_key}",
    )

    filter_mode = st.sidebar.selectbox(
        t("filter_label"),
        options=[
            "不屏蔽（保留全部行）",
            "按各项目 SPEC 范围过滤",
            "按自定义范围过滤（超出设定区间屏蔽）",
        ],
        index=1, key=f"v1_filter_mode_{dataset_key}",
    )

    custom_min, custom_max = None, None
    if filter_mode == "按自定义范围过滤（超出设定区间屏蔽）":
        c_min, c_max = st.sidebar.columns(2)
        custom_min = c_min.number_input(
            "允许最小值", value=float(active_ref_lsl), format="%.4f",
            key=f"v1_c_min_{dataset_key}",
        )
        custom_max = c_max.number_input(
            "允许最大值", value=float(active_ref_usl), format="%.4f",
            key=f"v1_c_max_{dataset_key}",
        )
        if custom_min >= custom_max:
            st.sidebar.error("Min must be less than Max.")
            st.stop()

    st.sidebar.markdown("---")
    with st.sidebar.expander(
        "西格玛 / CPK 波动校准" if lang == "zh" else "Sigma / CPK Tuning",
        expanded=False,
    ):
        sigma_target_proj = st.selectbox(
            "校准作用项目" if lang == "zh" else "Target Group",
            options=["当前聚焦项目"] + confirmed_projects,
            index=0, key=f"v1_sig_proj_{dataset_key}",
        )
        enable_sigma_tuning = st.checkbox(
            "启用西格玛校准" if lang == "zh" else "Enable Sigma Tuning",
            value=False, key=f"v1_en_sig_{dataset_key}",
        )
        tuning_mode = st.radio(
            "校准方式" if lang == "zh" else "Mode",
            options=["直接指定目标西格玛 (σ)", "按目标 CPK 自动推算西格玛"],
            index=0, key=f"v1_tun_mode_{dataset_key}",
        )
        center_align_pct = st.slider(
            "均值向 Target 居中比例 (%)" if lang == "zh" else "Centering (%)",
            min_value=0, max_value=100, value=0, step=5,
            key=f"v1_ctr_pct_{dataset_key}",
        )
        if tuning_mode == "直接指定目标西格玛 (σ)":
            manual_target_sigma = st.number_input(
                "目标组内西格玛 (Target Within σ)",
                min_value=0.000001, value=0.020000, format="%.6f",
                key=f"v1_man_sig_{dataset_key}",
            )
            target_cpk_goal = 1.33
        else:
            manual_target_sigma = None
            target_cpk_goal = st.selectbox(
                "目标 CPK 标准", options=[1.33, 1.50, 1.67, 2.00],
                index=0, key=f"v1_tgt_cpk_{dataset_key}",
            )

    project_bundles = {}
    for p_name in confirmed_projects:
        pk = f"{dataset_key}::{p_name}"
        sp = specs_map[pk]
        if sp["lsl"] >= sp["usl"]:
            continue
        apply_tun_p = enable_sigma_tuning and (
            (sigma_target_proj == "当前聚焦项目" and p_name == current_focus_proj)
            or sigma_target_proj == p_name
        )
        b_data = cached_build_v1_bundle(
            df_raw,
            tuple(proj_map[p_name]),
            sp["lsl"],
            sp["target"],
            sp["usl"],
            spike_mode,
            float(spike_param_val),
            spike_action,
            pt_min_val,
            pt_max_val,
            exclude_ranges_str,
            filter_mode,
            custom_min,
            custom_max,
            apply_tun_p,
            int(center_align_pct),
            tuning_mode,
            manual_target_sigma,
            float(target_cpk_goal),
        )
        if b_data is not None:
            b_data["fp"] = _bundle_fingerprint(b_data)
            project_bundles[p_name] = b_data

    if not project_bundles:
        st.error("Insufficient valid data points under current filter settings.")
        st.stop()

    ready_projects = list(project_bundles.keys())
    render_v1_header(stacked_banner)

    def default_titles_for_project(p_name):
        return (
            f"{p_name} — Process Capability Report",
            f"{p_name} — Box Plot",
            f"{p_name} — Time Series Plot",
            f"{p_name} — Scatter Series Plot",
            f"{p_name}均值" if lang == "zh" else f"{p_name} — Row Mean Trend",
        )

    def ensure_project_title_keys(p_name):
        d_cap, d_box, d_ts, d_sc, d_mean = default_titles_for_project(p_name)
        k_cap = f"v1_t_cap_{dataset_key}_{p_name}"
        k_box = f"v1_t_box_{dataset_key}_{p_name}"
        k_ts = f"v1_t_ts_{dataset_key}_{p_name}"
        k_sc = f"v1_t_sc_{dataset_key}_{p_name}"
        k_mean = f"v1_t_mean_{dataset_key}_{p_name}"
        st.session_state.setdefault(k_cap, d_cap)
        st.session_state.setdefault(k_box, d_box)
        st.session_state.setdefault(k_ts, d_ts)
        st.session_state.setdefault(k_sc, d_sc)
        st.session_state.setdefault(k_mean, d_mean)
        return k_cap, k_box, k_ts, k_sc, k_mean

    top_bar1, top_bar2 = st.columns([3.5, 1.2])
    with top_bar1:
        with st.expander(
            "自定义各项目图表主标题" if lang == "zh" else "Customize Chart Titles",
            expanded=False,
        ):
            title_target_proj = st.selectbox(
                "选择项目" if lang == "zh" else "Select Group",
                options=ready_projects,
                key=f"v1_title_proj_sel_{dataset_key}",
            )
            k_cap, k_box, k_ts, k_sc, k_mean = ensure_project_title_keys(title_target_proj)
            t_c1, t_c2 = st.columns(2)
            t_c1.text_input("Capability Title", key=k_cap)
            t_c2.text_input("Box Plot Title", key=k_box)
            t_c3, t_c4 = st.columns(2)
            t_c3.text_input("Time Series Title", key=k_ts)
            t_c4.text_input("Scatter Series Title", key=k_sc)
            st.text_input("Row Mean Title", key=k_mean)

    with top_bar2:
        show_outer_border = st.checkbox(
            t("border_chk"), value=True, key=f"v1_show_border_{dataset_key}"
        )

    def get_project_titles(p_name):
        d_cap, d_box, d_ts, d_sc, d_mean = default_titles_for_project(p_name)
        k_cap, k_box, k_ts, k_sc, k_mean = ensure_project_title_keys(p_name)
        return (
            str(st.session_state.get(k_cap, "")).strip() or d_cap,
            str(st.session_state.get(k_box, "")).strip() or d_box,
            str(st.session_state.get(k_ts, "")).strip() or d_ts,
            str(st.session_state.get(k_sc, "")).strip() or d_sc,
            str(st.session_state.get(k_mean, "")).strip() or d_mean,
        )

    ASPECT_OPTIONS = ["4 : 3", "3 : 2", "16 : 9", "2.2 : 1", "Custom"]

    def render_aspect_selector(container_col, key_prefix, default_idx=0):
        preset = container_col.selectbox(
            "比例 / Aspect",
            options=ASPECT_OPTIONS,
            index=default_idx,
            key=f"v1_{key_prefix}_{dataset_key}_aspect_preset",
        )
        if preset == "4 : 3":
            fw, fh = 9.6, 7.2
        elif preset == "3 : 2":
            fw, fh = 10.5, 7.0
        elif preset == "16 : 9":
            fw, fh = 12.8, 7.2
        elif preset == "2.2 : 1":
            fw, fh = 13.6, 6.2
        else:
            sub_c1, sub_c2 = container_col.columns(2)
            rw = sub_c1.number_input(
                "W", min_value=1.0, max_value=30.0, value=4.0, step=0.5,
                key=f"v1_{key_prefix}_{dataset_key}_rw",
            )
            rh = sub_c2.number_input(
                "H", min_value=1.0, max_value=30.0, value=3.0, step=0.5,
                key=f"v1_{key_prefix}_{dataset_key}_rh",
            )
            fh = 7.0
            fw = float(np.clip(fh * (rw / max(rh, 1e-6)), 6.5, 16.0))

        px_w = int(min(1150, max(620, fw * 85)))
        return fw, fh, px_w

    summary_rows = []
    for p_name in ready_projects:
        b = project_bundles[p_name]
        summary_rows.append({
            "Group" if lang == "en" else "项目组": p_name,
            "Channels" if lang == "en" else "通道数": len(b["cols"]),
            "Valid Rows" if lang == "en" else "有效行数": len(b["df_clean"]),
            "Sample N" if lang == "en" else "总样本 N": b["total_n"],
            "Masked Pts" if lang == "en" else "屏蔽单点": b["masked_cells"],
            "LSL": b["lsl"],
            "Target": b["target"],
            "USL": b["usl"],
            "Mean" if lang == "en" else "均值": round(b["sample_mean"], 4),
            "StDev(Wi)" if lang == "en" else "组内σ": round(b["std_within"], 5),
            "CPK": round(b["cpk"], 2) if np.isfinite(b["cpk"]) else None,
            "PPK": round(b["ppk"], 2) if np.isfinite(b["ppk"]) else None,
        })
    st.dataframe(pd.DataFrame(summary_rows), width="stretch", hide_index=True)

    if len(ready_projects) > 1:
        zip_state_key = f"v1_zip_bytes_{dataset_key}"
        zip_sig_key = f"v1_zip_sig_{dataset_key}"
        cur_zip_sig = (
            "|".join(f"{pn}:{project_bundles[pn]['fp']}" for pn in ready_projects)
            + f"|border={show_outer_border}|lang={lang}"
        )
        if st.button(t("zip_btn_v1"), key=f"v1_prep_zip_{dataset_key}"):
            zip_buf = io.BytesIO()
            with zipfile.ZipFile(zip_buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
                for p_name in ready_projects:
                    b = project_bundles[p_name]
                    t_cap, t_box, t_ts, t_sc, t_mean = get_project_titles(p_name)
                    safe_p = re.sub(r'[\\/*?:"<>|]', "_", p_name)
                    zf.writestr(
                        f"{safe_p}/{safe_p}_CPK.png",
                        cached_capability_png(b["fp"], b, t_cap, 9.6, 7.2, show_outer_border),
                    )
                    zf.writestr(
                        f"{safe_p}/{safe_p}_BoxPlot.png",
                        cached_box_png(
                            b["fp"], b, t_box, 9.6, 7.2,
                            False, False, False, 4, show_outer_border,
                        ),
                    )
                    zf.writestr(
                        f"{safe_p}/{safe_p}_TimeSeries.png",
                        cached_time_series_png(
                            b["fp"], b, t_ts, 13.6, 6.2,
                            "Sequence (1..N)", "Auto", None, None, show_outer_border,
                        ),
                    )
                    zf.writestr(
                        f"{safe_p}/{safe_p}_ScatterSeries.png",
                        cached_scatter_series_png(
                            b["fp"], b, t_sc, 13.6, 6.2,
                            "Sequence (1..N)", "Auto", None, None, None, show_outer_border,
                        ),
                    )
                    zf.writestr(
                        f"{safe_p}/{safe_p}_RowMean_Trend.png",
                        cached_row_mean_png(
                            b["fp"], b, t_mean, 13.6, 6.2,
                            "Sequence (1..N)", "Auto", None, None, show_outer_border, lang=lang,
                        ),
                    )
            st.session_state[zip_state_key] = zip_buf.getvalue()
            st.session_state[zip_sig_key] = cur_zip_sig

        if st.session_state.get(zip_state_key) and st.session_state.get(zip_sig_key) == cur_zip_sig:
            safe_sheet = re.sub(r'[\\/*?:"<>|]', "_", str(selected_sheet))
            st.download_button(
                t("zip_dl"),
                data=st.session_state[zip_state_key],
                file_name=f"{safe_sheet}_SPC_Charts.zip",
                mime="application/zip",
                key=f"v1_dl_zip_{dataset_key}",
            )

    proj_tabs = st.tabs([f"{p_name}" for p_name in ready_projects])
    for p_tab, p_name in zip(proj_tabs, ready_projects):
        with p_tab:
            b = project_bundles[p_name]
            bfp = b["fp"]
            t_cap, t_box, t_ts, t_sc, t_mean = get_project_titles(p_name)
            safe_prefix = re.sub(r'[\\/*?:"<>|]', "_", p_name)
            all_v = b["all_valid_vals"]
            p_lsl, p_usl = b["lsl"], b["usl"]

            tab_cap, tab_box, tab_ts, tab_sc, tab_mean, tab_data = st.tabs([
                t("tab_cap"), t("tab_box"), t("tab_ts"),
                t("tab_sc"), t("tab_mean"), t("tab_data"),
            ])

            with tab_cap:
                cc1, _ = st.columns([1.8, 3.2])
                cap_w, cap_h, cap_px = render_aspect_selector(cc1, f"cap_{p_name}", default_idx=0)
                png_cap = cached_capability_png(bfp, b, t_cap, cap_w, cap_h, show_outer_border)
                st.image(png_cap, width=cap_px)
                render_chart_action_bar(png_cap, f"{safe_prefix}_CPK.png", f"v1_cap_{dataset_key}_{p_name}")

            with tab_box:
                bc1, bc2, bc3, bc4, bc5 = st.columns([1.2, 1.2, 1.3, 0.9, 1.6])
                show_box_median = bc1.checkbox("Median", value=False, key=f"v1_bmed_{dataset_key}_{p_name}")
                show_box_mean = bc2.checkbox("Mean", value=False, key=f"v1_bmean_{dataset_key}_{p_name}")
                show_box_outliers = bc3.checkbox("Outliers", value=False, key=f"v1_bout_{dataset_key}_{p_name}")
                box_decimals = bc4.selectbox("Decimals", options=[2, 3, 4, 5, 6], index=2, key=f"v1_bdec_{dataset_key}_{p_name}")
                box_w, box_h, box_px = render_aspect_selector(bc5, f"box_{p_name}", default_idx=0)

                png_box = cached_box_png(
                    bfp, b, t_box, box_w, box_h,
                    show_box_outliers, show_box_median, show_box_mean, box_decimals, show_outer_border,
                )
                st.image(png_box, width=box_px)
                render_chart_action_bar(png_box, f"{safe_prefix}_BoxPlot.png", f"v1_box_{dataset_key}_{p_name}")

            with tab_ts:
                tc1, tc2, tc3, tc4, tc5 = st.columns([1.6, 1.4, 0.9, 0.9, 1.5])
                ts_x_mode = tc1.selectbox("X-Axis", options=["Sequence (1..N)", "Row Index"], index=0, key=f"v1_ts_x_{dataset_key}_{p_name}")
                ts_y_mode = tc2.selectbox("Y-Axis", options=["Auto", "Manual"], index=0, key=f"v1_ts_y_{dataset_key}_{p_name}")
                d_ymin, d_ymax = float(np.min(all_v)), float(np.max(all_v))
                pad = max((d_ymax - d_ymin) * 0.1, 0.02)
                ts_ymin, ts_ymax = None, None
                if ts_y_mode == "Manual":
                    ts_ymin = tc3.number_input("Y-Min", value=round(d_ymin - pad, 4), format="%.4f", key=f"v1_ts_ymin_{dataset_key}_{p_name}")
                    ts_ymax = tc4.number_input("Y-Max", value=round(d_ymax + pad, 4), format="%.4f", key=f"v1_ts_ymax_{dataset_key}_{p_name}")
                ts_w, ts_h, ts_px = render_aspect_selector(tc5, f"ts_{p_name}", default_idx=3)

                png_ts = cached_time_series_png(
                    bfp, b, t_ts, ts_w, ts_h, ts_x_mode, ts_y_mode, ts_ymin, ts_ymax, show_outer_border,
                )
                st.image(png_ts, width=ts_px)
                render_chart_action_bar(png_ts, f"{safe_prefix}_TimeSeries.png", f"v1_ts_{dataset_key}_{p_name}")

            with tab_sc:
                sc1, sc2, sc3, sc4, sc5, sc6 = st.columns([1.5, 1.3, 0.85, 0.85, 0.9, 1.4])
                sc_x_mode = sc1.selectbox("X-Axis", options=["Sequence (1..N)", "Row Index"], index=0, key=f"v1_sc_x_{dataset_key}_{p_name}")
                sc_y_mode = sc2.selectbox("Y-Axis", options=["Auto", "Manual"], index=0, key=f"v1_sc_y_{dataset_key}_{p_name}")
                d_ymin, d_ymax = float(np.min(all_v)), float(np.max(all_v))
                pad = max((d_ymax - d_ymin) * 0.1, 0.02)
                sc_ymin, sc_ymax = None, None
                if sc_y_mode == "Manual":
                    sc_ymin = sc3.number_input("Y-Min", value=round(d_ymin - pad, 4), format="%.4f", key=f"v1_sc_ymin_{dataset_key}_{p_name}")
                    sc_ymax = sc4.number_input("Y-Max", value=round(d_ymax + pad, 4), format="%.4f", key=f"v1_sc_ymax_{dataset_key}_{p_name}")
                sc_pt_size = sc5.number_input(
                    "Size", min_value=1.0, max_value=40.0,
                    value=6.0 if len(all_v) > 3000 else 10.0, step=1.0,
                    key=f"v1_sc_pt_{dataset_key}_{p_name}",
                )
                sc_w, sc_h, sc_px = render_aspect_selector(sc6, f"sc_{p_name}", default_idx=3)

                png_sc = cached_scatter_series_png(
                    bfp, b, t_sc, sc_w, sc_h, sc_x_mode, sc_y_mode, sc_ymin, sc_ymax, sc_pt_size, show_outer_border,
                )
                st.image(png_sc, width=sc_px)
                render_chart_action_bar(png_sc, f"{safe_prefix}_ScatterSeries.png", f"v1_sc_{dataset_key}_{p_name}")

            with tab_mean:
                mc1, mc2, mc3, mc4, mc5 = st.columns([1.6, 1.4, 0.9, 0.9, 1.5])
                mean_x_mode = mc1.selectbox("X-Axis", options=["Sequence (1..N)", "Row Index"], index=0, key=f"v1_mean_x_{dataset_key}_{p_name}")
                mean_y_mode = mc2.selectbox("Y-Axis", options=["Auto", "Manual"], index=0, key=f"v1_mean_y_{dataset_key}_{p_name}")
                mean_ymin, mean_ymax = None, None
                if mean_y_mode == "Manual":
                    spec_span = p_usl - p_lsl
                    mean_ymin = mc3.number_input("Y-Min", value=round(p_lsl - 0.5 * spec_span, 4), format="%.4f", key=f"v1_mean_ymin_{dataset_key}_{p_name}")
                    mean_ymax = mc4.number_input("Y-Max", value=round(p_usl + 0.25 * spec_span, 4), format="%.4f", key=f"v1_mean_ymax_{dataset_key}_{p_name}")
                mean_w, mean_h, mean_px = render_aspect_selector(mc5, f"mean_{p_name}", default_idx=3)

                png_mean = cached_row_mean_png(
                    bfp, b, t_mean, mean_w, mean_h,
                    mean_x_mode, mean_y_mode, mean_ymin, mean_ymax, show_outer_border, lang=lang,
                )
                st.image(png_mean, width=mean_px)
                render_chart_action_bar(png_mean, f"{safe_prefix}_RowMean_Trend.png", f"v1_mean_{dataset_key}_{p_name}")

            with tab_data:
                df_clean_export = b["df_clean"].drop(columns=["_Row_Mean_"], errors="ignore")
                df_removed_export = b["df_removed"].drop(columns=["_Row_Mean_"], errors="ignore")
                excel_buf = io.BytesIO()
                with pd.ExcelWriter(excel_buf, engine="openpyxl") as writer:
                    df_clean_export.to_excel(writer, sheet_name="Valid_Data", index=False)
                    df_removed_export.to_excel(writer, sheet_name="Filtered_Out_Rows", index=False)
                excel_buf.seek(0)
                st.download_button(
                    t("dl_btn"),
                    data=excel_buf,
                    file_name=f"{safe_prefix}_Filtered.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key=f"v1_dl_xlsx_{dataset_key}_{p_name}",
                )
                sub_t1, sub_t2 = st.tabs(["Valid Data", "Filtered Out Rows"])
                with sub_t1:
                    st.dataframe(df_clean_export, width="stretch")
                with sub_t2:
                    st.dataframe(df_removed_export, width="stretch")


# ==============================================================================
#                               版本 2.0：多批次对比分析
# ==============================================================================
def run_v2_app():
    render_sidebar_mode_switcher("v2")
    lang = st.session_state.get("ui_lang", "zh")

    def render_v2_header():
        st.markdown(
            f"<span style='border:1px solid rgba(148,163,184,0.4);"
            f"background:rgba(148,163,184,0.12);font-size:11px;font-weight:600;"
            f"padding:2px 10px;border-radius:999px;'>{t('v2_badge')}</span>",
            unsafe_allow_html=True,
        )
        st.title(t("app_title"))
        st.caption("Created by xu")

    @st.cache_data(show_spinner=False)
    def prepare_clean_raw_df(raw_sheet_df):
        df_w = raw_sheet_df.dropna(how="all").reset_index(drop=True).copy()
        if df_w.empty:
            return None, []
        df_w.insert(0, "Row_Index", np.arange(1, len(df_w) + 1))
        num_cols = []
        for col in df_w.columns:
            if col == "Row_Index":
                continue
            converted = pd.to_numeric(df_w[col], errors="coerce")
            non_null = df_w[col].notna().sum()
            if non_null > 0 and converted.notna().sum() / non_null >= 0.3:
                df_w[col] = converted
                num_cols.append(col)
        return df_w, num_cols

    st.sidebar.header(t("sec1_v2"))
    uploaded_files = st.sidebar.file_uploader(
        t("up_v2"),
        type=["xlsx", "xls", "csv"],
        accept_multiple_files=True,
        key="v2_uploader",
    )

    if not uploaded_files or len(uploaded_files) < 2:
        render_v2_header()
        if not uploaded_files:
            st.info(t("hint_v2_empty"))
        else:
            st.warning(t("hint_v2_one"))
        st.stop()

    batch_entries = []
    for f_idx, up_file in enumerate(uploaded_files):
        try:
            s_dict = load_workbook_sheets(up_file.getvalue(), up_file.name)
        except Exception as exc:
            st.error(f"[{up_file.name}] Error: {exc}")
            st.stop()
        sheet_names = list(s_dict.keys())
        chosen_sheet = st.sidebar.selectbox(
            f"Batch {f_idx + 1} Sheet ({up_file.name})",
            options=sheet_names,
            index=0,
            key=f"v2_sheet_{f_idx}_{up_file.name}",
        )
        df_clean_raw, num_cols = prepare_clean_raw_df(s_dict[chosen_sheet])
        if df_clean_raw is None or not num_cols:
            st.error(f"[{up_file.name} - {chosen_sheet}] No numeric columns found.")
            st.stop()

        prefix_b = "批次" if lang == "zh" else "Batch "
        batch_label = f"{prefix_b}{f_idx + 1}: {os.path.splitext(up_file.name)[0]}"
        if any(b["label"] == batch_label for b in batch_entries):
            batch_label = f"{batch_label} (#{f_idx + 1})"

        batch_entries.append({
            "idx": f_idx,
            "file_name": up_file.name,
            "sheet": chosen_sheet,
            "label": batch_label,
            "df_raw": df_clean_raw,
            "numeric_cols": num_cols,
            "spec_info": detect_spec_from_columns(df_clean_raw, df_clean_raw.columns),
        })

    common_numeric_cols = [
        c
        for c in batch_entries[0]["numeric_cols"]
        if all(c in b["numeric_cols"] for b in batch_entries[1:])
    ]
    union_numeric_cols = []
    for b in batch_entries:
        for c in b["numeric_cols"]:
            if c not in union_numeric_cols:
                union_numeric_cols.append(c)

    shared_pool_cols = common_numeric_cols if common_numeric_cols else union_numeric_cols

    merged_spec_info = {"lsl": None, "target": None, "usl": None, "spec_cols": set()}
    for b in batch_entries:
        for k_sp in ("lsl", "target", "usl"):
            if merged_spec_info[k_sp] is None and b["spec_info"][k_sp] is not None:
                merged_spec_info[k_sp] = b["spec_info"][k_sp]
        merged_spec_info["spec_cols"].update(b["spec_info"]["spec_cols"])

    measurement_candidates = [
        c for c in shared_pool_cols if c not in merged_spec_info["spec_cols"]
    ]
    if not measurement_candidates:
        measurement_candidates = shared_pool_cols

    group_order, inferred_groups = infer_parameter_groups(measurement_candidates)
    suggested_default_groups = [
        g for g in group_order if not is_likely_non_measurement(g)
    ]

    dataset_key = "||".join(f"{b['file_name']}::{b['sheet']}" for b in batch_entries)

    if st.session_state.get("v2_active_dataset_key") != dataset_key:
        st.session_state["v2_active_dataset_key"] = dataset_key
        st.session_state["v2_project_groups_map"] = {
            k: list(v) for k, v in inferred_groups.items()
        }
        st.session_state["v2_draft_projects"] = list(suggested_default_groups)
        st.session_state["v2_confirmed_projects"] = list(suggested_default_groups)
        st.session_state["v2_confirmed_groups_snapshot"] = {
            k: list(v) for k, v in inferred_groups.items()
        }
        st.session_state["v2_selection_dirty"] = False
        st.session_state["v2_project_specs_map"] = {}
        st.session_state["v2_draft_specs_map"] = {}
        st.session_state["v2_spec_dirty"] = False

    proj_map = st.session_state.setdefault(
        "v2_project_groups_map", {k: list(v) for k, v in inferred_groups.items()}
    )
    available_proj_names = list(proj_map.keys())

    draft_default = [
        p
        for p in st.session_state.get("v2_draft_projects", suggested_default_groups)
        if p in available_proj_names
    ]

    selected_projects = st.sidebar.multiselect(
        t("proj_sel_v2"),
        options=available_proj_names,
        default=draft_default,
        key=f"v2_ms_draft_projects_{dataset_key}",
    )
    st.session_state["v2_draft_projects"] = selected_projects

    cols_changed_in_expander = False
    with st.sidebar.expander(t("exp_cols"), expanded=False):
        for p_name in available_proj_names:
            updated_cols = st.multiselect(
                f"[{p_name}]",
                options=shared_pool_cols,
                default=[c for c in proj_map[p_name] if c in shared_pool_cols],
                key=f"v2_cols_for_{dataset_key}_{p_name}",
            )
            if updated_cols and updated_cols != proj_map[p_name]:
                proj_map[p_name] = updated_cols
                cols_changed_in_expander = True

    prev_confirmed = st.session_state.get("v2_confirmed_projects", [])
    prev_snapshot = st.session_state.get("v2_confirmed_groups_snapshot", {})
    current_selected_non_empty = [
        p for p in selected_projects if len(proj_map.get(p, [])) > 0
    ]
    current_snapshot = {
        p: list(proj_map.get(p, [])) for p in current_selected_non_empty
    }

    if (
        current_selected_non_empty != prev_confirmed
        or current_snapshot != prev_snapshot
        or cols_changed_in_expander
    ):
        st.session_state["v2_selection_dirty"] = True

    def compute_recommended_spec_multi(b_list, cols_sel, s_info):
        all_pieces = []
        for b in b_list:
            valid_cols = [c for c in cols_sel if c in b["df_raw"].columns]
            if valid_cols:
                arr = b["df_raw"][valid_cols].to_numpy(dtype=float)
                vv = arr[~np.isnan(arr)]
                if len(vv) > 0:
                    all_pieces.append(vv)

        if all_pieces:
            valid_v = np.concatenate(all_pieces)
            mid = float(np.median(valid_v))
            mad = float(np.median(np.abs(valid_v - mid)))
            robust_std = mad * 1.4826 if mad > 0 else float(np.std(valid_v, ddof=1))
            half_tol = max(round(robust_std * 4.5, 4), 0.2) if robust_std > 0 else 1.0
        else:
            mid, half_tol = 0.0, 1.0

        rec_lsl = (
            s_info["lsl"] if s_info["lsl"] is not None else round(mid - half_tol, 4)
        )
        rec_usl = (
            s_info["usl"] if s_info["usl"] is not None else round(mid + half_tol, 4)
        )
        if s_info["target"] is not None:
            rec_target = s_info["target"]
        elif s_info["lsl"] is not None and s_info["usl"] is not None:
            rec_target = round((s_info["lsl"] + s_info["usl"]) / 2.0, 4)
        else:
            rec_target = round(mid, 4)
        if rec_lsl >= rec_usl:
            rec_lsl, rec_usl = round(mid - 1.0, 4), round(mid + 1.0, 4)
        return float(rec_lsl), float(rec_target), float(rec_usl)

    specs_map = st.session_state.setdefault("v2_project_specs_map", {})
    draft_specs_map = st.session_state.setdefault("v2_draft_specs_map", {})

    for p_name in current_selected_non_empty:
        p_key = f"{dataset_key}::{p_name}"
        if p_key not in specs_map:
            rl, rt, ru = compute_recommended_spec_multi(
                batch_entries, proj_map[p_name], merged_spec_info
            )
            specs_map[p_key] = {"lsl": rl, "target": rt, "usl": ru}
        if p_key not in draft_specs_map:
            draft_specs_map[p_key] = dict(specs_map[p_key])

    def _sync_v2_draft_spec(p_key, field_name, widget_key):
        draft_specs_map.setdefault(p_key, dict(specs_map.get(p_key, {})))
        draft_specs_map[p_key][field_name] = float(st.session_state[widget_key])
        st.session_state["v2_spec_dirty"] = True

    def _reestimate_v2_spec_callback(
        f_key, l_key, t_key, u_key, b_list_ref, cols_ref, sp_ref
    ):
        rl, rt, ru = compute_recommended_spec_multi(b_list_ref, cols_ref, sp_ref)
        draft_specs_map[f_key] = {"lsl": rl, "target": rt, "usl": ru}
        st.session_state[l_key] = rl
        st.session_state[t_key] = rt
        st.session_state[u_key] = ru
        st.session_state["v2_spec_dirty"] = True

    generate_clicked = st.sidebar.button(
        t("btn_gen"),
        key=f"v2_btn_gen_charts_{dataset_key}",
        type="primary",
        use_container_width=True,
    )
    if generate_clicked:
        st.session_state["v2_confirmed_projects"] = list(current_selected_non_empty)
        st.session_state["v2_confirmed_groups_snapshot"] = {
            p: list(proj_map.get(p, [])) for p in current_selected_non_empty
        }
        st.session_state["v2_selection_dirty"] = False
        for p_name in current_selected_non_empty:
            p_key = f"{dataset_key}::{p_name}"
            if p_key in draft_specs_map:
                cand = draft_specs_map[p_key]
                if cand.get("lsl", 0.0) < cand.get("usl", 0.0):
                    specs_map[p_key] = {
                        "lsl": float(cand["lsl"]),
                        "target": float(cand["target"]),
                        "usl": float(cand["usl"]),
                    }
        st.session_state["v2_spec_dirty"] = False

    if st.session_state.get("v2_selection_dirty", False):
        render_v2_header()
        st.warning(
            f"选择已变更，请点击左侧「{t('btn_gen')}」应用。"
            if lang == "zh"
            else f"Selection changed. Click '{t('btn_gen')}' on the left to apply."
        )
        st.stop()

    confirmed_projects = [
        p
        for p in st.session_state.get("v2_confirmed_projects", [])
        if p in available_proj_names and len(proj_map.get(p, [])) > 0
    ]

    if not confirmed_projects:
        render_v2_header()
        st.info(t("hint_v2_empty"))
        st.stop()

    st.sidebar.header(t("sec2_v2"))
    st.sidebar.caption(t("spec_tip"))

    current_focus_proj = st.sidebar.selectbox(
        t("focus_proj"),
        options=confirmed_projects,
        index=0,
        key=f"v2_focus_spec_proj_{dataset_key}",
    )
    focus_key = f"{dataset_key}::{current_focus_proj}"
    cur_draft_spec = draft_specs_map.setdefault(
        focus_key, dict(specs_map[focus_key])
    )

    sc1, sc2, sc3 = st.sidebar.columns(3)
    lsl_w_key = f"v2_num_lsl_{focus_key}"
    tgt_w_key = f"v2_num_target_{focus_key}"
    usl_w_key = f"v2_num_usl_{focus_key}"

    st.session_state.setdefault(lsl_w_key, float(cur_draft_spec["lsl"]))
    st.session_state.setdefault(tgt_w_key, float(cur_draft_spec["target"]))
    st.session_state.setdefault(usl_w_key, float(cur_draft_spec["usl"]))

    sc1.number_input(
        "LSL", format="%.4f", key=lsl_w_key,
        on_change=_sync_v2_draft_spec, args=(focus_key, "lsl", lsl_w_key),
    )
    sc2.number_input(
        "Target", format="%.4f", key=tgt_w_key,
        on_change=_sync_v2_draft_spec, args=(focus_key, "target", tgt_w_key),
    )
    sc3.number_input(
        "USL", format="%.4f", key=usl_w_key,
        on_change=_sync_v2_draft_spec, args=(focus_key, "usl", usl_w_key),
    )

    if st.session_state.get("v2_spec_dirty", False):
        st.sidebar.info(
            "SPEC 已修改待生效，请点上方更新按钮"
            if lang == "zh"
            else "Pending SPEC changes: click 'Generate / Update Charts' above."
        )

    st.sidebar.button(
        t("reest_btn"),
        key=f"v2_btn_reest_spec_{focus_key}",
        on_click=_reestimate_v2_spec_callback,
        args=(
            focus_key,
            lsl_w_key,
            tgt_w_key,
            usl_w_key,
            batch_entries,
            proj_map[current_focus_proj],
            merged_spec_info,
        ),
        use_container_width=True,
    )

    st.sidebar.header(t("sec3_title"))
    active_ref_lsl = float(specs_map[focus_key]["lsl"])
    active_ref_usl = float(specs_map[focus_key]["usl"])

    spike_mode = st.sidebar.selectbox(
        t("spike_label"),
        options=[
            "智能抗差识别（偏离中位数 N 倍 MAD）",
            "按各项目 SPEC 公差倍数识别",
            "自定义单点有效数值区间",
            "不启用单点屏蔽",
        ],
        index=0, key=f"v2_spike_mode_{dataset_key}",
    )

    spike_param_val = 15.0
    pt_min_val, pt_max_val = None, None
    if spike_mode == "智能抗差识别（偏离中位数 N 倍 MAD）":
        sp_c1, sp_c2 = st.sidebar.columns([1.15, 1.35])
        spike_param_val = sp_c1.number_input(
            "MAD 倍数", min_value=3.0, max_value=200.0, value=15.0, step=1.0,
            key=f"v2_mad_mult_{dataset_key}",
        )
        spike_action = sp_c2.selectbox(
            "异常点处理",
            options=["置空该单元格（保留行内其他列）", "剔除包含异常点的整行"],
            index=0, key=f"v2_sp_act_mad_{dataset_key}",
        )
    elif spike_mode == "按各项目 SPEC 公差倍数识别":
        sp_c1, sp_c2 = st.sidebar.columns([1.15, 1.35])
        spike_param_val = sp_c1.number_input(
            "公差倍数", min_value=1.0, max_value=50.0, value=3.0, step=0.5,
            key=f"v2_tol_mult_{dataset_key}",
        )
        spike_action = sp_c2.selectbox(
            "异常点处理",
            options=["置空该单元格（保留行内其他列）", "剔除包含异常点的整行"],
            index=0, key=f"v2_sp_act_tol_{dataset_key}",
        )
    elif spike_mode == "自定义单点有效数值区间":
        sp_c1, sp_c2 = st.sidebar.columns(2)
        pt_min_val = sp_c1.number_input(
            "单点最小值",
            value=float(active_ref_lsl - (active_ref_usl - active_ref_lsl)),
            format="%.4f", key=f"v2_pt_min_{dataset_key}",
        )
        pt_max_val = sp_c2.number_input(
            "单点最大值",
            value=float(active_ref_usl + (active_ref_usl - active_ref_lsl)),
            format="%.4f", key=f"v2_pt_max_{dataset_key}",
        )
        spike_action = st.sidebar.selectbox(
            "异常点处理",
            options=["置空该单元格（保留行内其他列）", "剔除包含异常点的整行"],
            index=0, key=f"v2_sp_act_rng_{dataset_key}",
        )
    else:
        spike_action = "置空该单元格（保留行内其他列）"

    exclude_ranges_str = st.sidebar.text_input(
        t("excl_rows"), value="", placeholder="1-250, 600-630",
        key=f"v2_excl_rows_{dataset_key}",
    )

    filter_mode = st.sidebar.selectbox(
        t("filter_label"),
        options=[
            "不屏蔽（保留全部行）",
            "按各项目 SPEC 范围过滤",
            "按自定义范围过滤（超出设定区间屏蔽）",
        ],
        index=1, key=f"v2_filter_mode_{dataset_key}",
    )

    custom_min, custom_max = None, None
    if filter_mode == "按自定义范围过滤（超出设定区间屏蔽）":
        c_min, c_max = st.sidebar.columns(2)
        custom_min = c_min.number_input(
            "允许最小值", value=float(active_ref_lsl), format="%.4f",
            key=f"v2_c_min_{dataset_key}",
        )
        custom_max = c_max.number_input(
            "允许最大值", value=float(active_ref_usl), format="%.4f",
            key=f"v2_c_max_{dataset_key}",
        )
        if custom_min >= custom_max:
            st.sidebar.error("Min must be less than Max.")
            st.stop()

    sample_range_mode = st.sidebar.selectbox(
        t("range_align"),
        options=[
            "全部有效样本（默认）",
            "对齐最短批次样本数（截断到 Min N）",
            "自定义有效样本序号区间 (Start..End)",
        ],
        index=0, key=f"v2_sample_range_mode_{dataset_key}",
    )

    custom_seq_start, custom_seq_end = 1, 500
    if sample_range_mode == "自定义有效样本序号区间 (Start..End)":
        sr1, sr2 = st.sidebar.columns(2)
        custom_seq_start = int(
            sr1.number_input("Start", min_value=1, value=1, step=10, key=f"v2_seq_start_{dataset_key}")
        )
        custom_seq_end = int(
            sr2.number_input("End", min_value=1, value=500, step=50, key=f"v2_seq_end_{dataset_key}")
        )
        if custom_seq_start > custom_seq_end:
            st.sidebar.error("Start must be <= End.")
            st.stop()

    st.sidebar.markdown("---")
    with st.sidebar.expander(
        "西格玛 / CPK 波动校准" if lang == "zh" else "Sigma / CPK Tuning",
        expanded=False,
    ):
        sigma_target_proj = st.selectbox(
            "校准作用项目" if lang == "zh" else "Target Group",
            options=["当前聚焦项目"] + confirmed_projects,
            index=0, key=f"v2_sig_proj_{dataset_key}",
        )
        sigma_target_batch = st.selectbox(
            "校准作用批次" if lang == "zh" else "Target Batch",
            options=["全部对比批次"] + [b["label"] for b in batch_entries],
            index=0, key=f"v2_sig_batch_{dataset_key}",
        )
        enable_sigma_tuning = st.checkbox(
            "启用西格玛校准" if lang == "zh" else "Enable Sigma Tuning",
            value=False, key=f"v2_en_sig_{dataset_key}",
        )
        tuning_mode = st.radio(
            "校准方式" if lang == "zh" else "Mode",
            options=["直接指定目标西格玛 (σ)", "按目标 CPK 自动推算西格玛"],
            index=0, key=f"v2_tun_mode_{dataset_key}",
        )
        center_align_pct = st.slider(
            "均值向 Target 居中比例 (%)" if lang == "zh" else "Centering (%)",
            min_value=0, max_value=100, value=0, step=5,
            key=f"v2_ctr_pct_{dataset_key}",
        )
        if tuning_mode == "直接指定目标西格玛 (σ)":
            manual_target_sigma = st.number_input(
                "目标组内西格玛 (Target Within σ)",
                min_value=0.000001, value=0.020000, format="%.6f",
                key=f"v2_man_sig_{dataset_key}",
            )
            target_cpk_goal = 1.33
        else:
            manual_target_sigma = None
            target_cpk_goal = st.selectbox(
                "目标 CPK 标准", options=[1.33, 1.50, 1.67, 2.00],
                index=0, key=f"v2_tgt_cpk_{dataset_key}",
            )

    bundles_by_project = {}
    for p_name in confirmed_projects:
        pk = f"{dataset_key}::{p_name}"
        sp = specs_map[pk]
        if sp["lsl"] >= sp["usl"]:
            continue

        stage1_map = {}
        for b_entry in batch_entries:
            pre = cached_prefilter_v2_batch(
                b_entry["df_raw"],
                b_entry["label"],
                tuple(proj_map[p_name]),
                sp["lsl"],
                sp["target"],
                sp["usl"],
                spike_mode,
                float(spike_param_val),
                spike_action,
                pt_min_val,
                pt_max_val,
                exclude_ranges_str,
                filter_mode,
                custom_min,
                custom_max,
            )
            if pre is not None:
                stage1_map[b_entry["label"]] = pre

        if not stage1_map:
            continue

        min_valid_len = min(len(v["df_clean"]) for v in stage1_map.values())
        p_batch_map = {}
        for b_lbl, pre in stage1_map.items():
            df_c_sub = pre["df_clean"].copy()
            n_cur = len(df_c_sub)

            if sample_range_mode == "对齐最短批次样本数（截断到 Min N）":
                keep_mask = np.arange(n_cur) < min_valid_len
            elif sample_range_mode == "自定义有效样本序号区间 (Start..End)":
                seq_1based = np.arange(1, n_cur + 1)
                keep_mask = (seq_1based >= custom_seq_start) & (seq_1based <= custom_seq_end)
            else:
                keep_mask = np.ones(n_cur, dtype=bool)

            df_c_final = df_c_sub[keep_mask].copy().reset_index(drop=True)
            df_r_extra = df_c_sub[~keep_mask].drop(columns=["_Row_Mean_"], errors="ignore")
            df_r_final = pd.concat([pre["df_removed"], df_r_extra], ignore_index=True)

            proj_match = (
                (sigma_target_proj == "当前聚焦项目" and p_name == current_focus_proj)
                or (sigma_target_proj == p_name)
            )
            batch_match = (sigma_target_batch == "全部对比批次") or (sigma_target_batch == b_lbl)
            apply_tun_b = bool(enable_sigma_tuning and proj_match and batch_match)

            b_obj = _compute_spc_metrics_from_clean(
                df_c_final,
                df_r_final,
                pre["masked_cells"],
                pre["valid_cols"],
                sp["lsl"],
                sp["target"],
                sp["usl"],
                apply_tun_b,
                int(center_align_pct),
                tuning_mode,
                manual_target_sigma,
                float(target_cpk_goal),
                extra_meta={"batch_label": b_lbl},
            )
            if b_obj is not None:
                b_obj["fp"] = _bundle_fingerprint(b_obj)
                p_batch_map[b_lbl] = b_obj

        if p_batch_map:
            bundles_by_project[p_name] = p_batch_map

    if not bundles_by_project:
        st.error("Insufficient valid data points across batches.")
        st.stop()

    ready_projects = list(bundles_by_project.keys())
    batch_labels_all = tuple(b["label"] for b in batch_entries)
    render_v2_header()

    top_bar1, top_bar2 = st.columns([3.5, 1.2])
    with top_bar1:
        with st.expander(
            "自定义对比图主标题" if lang == "zh" else "Customize Chart Titles",
            expanded=False,
        ):
            title_proj_sel = st.selectbox(
                "选择项目" if lang == "zh" else "Select Group",
                options=ready_projects,
                key=f"v2_t_proj_{dataset_key}",
            )
            k_cmp = f"v2_t_cmp_{dataset_key}_{title_proj_sel}"
            k_hist = f"v2_t_hist_{dataset_key}_{title_proj_sel}"
            k_mean = f"v2_t_mean_{dataset_key}_{title_proj_sel}"
            k_cap = f"v2_t_cap_{dataset_key}_{title_proj_sel}"
            k_box = f"v2_t_box_{dataset_key}_{title_proj_sel}"

            st.session_state.setdefault(
                k_cmp,
                f"{title_proj_sel} — 多批次过程分布与 CPK 对比"
                if lang == "zh"
                else f"{title_proj_sel} — Multi-Batch CPK Comparison",
            )
            st.session_state.setdefault(
                k_hist,
                f"{title_proj_sel} — 多批次含组直方图"
                if lang == "zh"
                else f"{title_proj_sel} — Grouped Histogram",
            )
            st.session_state.setdefault(
                k_mean,
                f"{title_proj_sel}均值对比"
                if lang == "zh"
                else f"{title_proj_sel} — Mean Trend Comparison",
            )
            st.session_state.setdefault(k_cap, f"{title_proj_sel} — Process Capability Report")
            st.session_state.setdefault(k_box, f"{title_proj_sel} — Box Plot")

            c_t1, c_t2 = st.columns(2)
            c_t1.text_input("Comparison Title", key=k_cmp)
            c_t2.text_input("Histogram Title", key=k_hist)
            c_t3, c_t4 = st.columns(2)
            c_t3.text_input("Mean Trend Title", key=k_mean)
            c_t4.text_input("Capability Title Prefix", key=k_cap)
            st.text_input("Box Plot Title Prefix", key=k_box)

    with top_bar2:
        show_outer_border = st.checkbox(
            t("border_chk"), value=True, key=f"v2_show_border_{dataset_key}"
        )

    cmp_rows = []
    for p_name in ready_projects:
        for b_lbl in batch_labels_all:
            b = bundles_by_project[p_name].get(b_lbl)
            if b is None:
                continue
            cmp_rows.append({
                "Group" if lang == "en" else "项目组": p_name,
                "Batch" if lang == "en" else "批次": b_lbl,
                "Valid Rows" if lang == "en" else "有效行数": len(b["df_clean"]),
                "Sample N" if lang == "en" else "总样本 N": b["total_n"],
                "Masked" if lang == "en" else "屏蔽单点": b["masked_cells"],
                "LSL": b["lsl"],
                "Target": b["target"],
                "USL": b["usl"],
                "Mean" if lang == "en" else "均值": round(b["sample_mean"], 4),
                "StDev(Wi)" if lang == "en" else "组内σ": round(b["std_within"], 5),
                "CPK": round(b["cpk"], 2) if np.isfinite(b["cpk"]) else None,
                "PPK": round(b["ppk"], 2) if np.isfinite(b["ppk"]) else None,
                "Obs PPM" if lang == "en" else "实测PPM": round(b["obs_total"], 1),
            })

    st.dataframe(pd.DataFrame(cmp_rows), width="stretch", hide_index=True)

    v2_zip_state_key = f"v2_zip_bytes_{dataset_key}"
    v2_zip_sig_key = f"v2_zip_sig_{dataset_key}"
    v2_cur_zip_sig = (
        "|".join(
            f"{pn}:{','.join(bundles_by_project[pn][bl]['fp'] for bl in bundles_by_project[pn])}"
            for pn in ready_projects
        )
        + f"|border={show_outer_border}|lang={lang}"
    )
    if st.button(t("zip_btn_v2"), key=f"v2_prep_zip_{dataset_key}"):
        zip_buf = io.BytesIO()
        with zipfile.ZipFile(zip_buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            for p_name in ready_projects:
                safe_p = re.sub(r'[\\/*?:"<>|]', "_", p_name)
                t_cmp = str(
                    st.session_state.get(f"v2_t_cmp_{dataset_key}_{p_name}", f"{p_name} — Compare")
                )
                t_hist_z = str(
                    st.session_state.get(f"v2_t_hist_{dataset_key}_{p_name}", f"{p_name} — Histogram")
                )
                zf.writestr(
                    f"{safe_p}/{safe_p}_Compare.png",
                    cached_multi_batch_comparison_png(
                        batch_labels_all, bundles_by_project[p_name], t_cmp, show_outer_border, lang=lang
                    ),
                )
                zf.writestr(
                    f"{safe_p}/{safe_p}_Histogram.png",
                    cached_grouped_histogram_png(
                        batch_labels_all, bundles_by_project[p_name], t_hist_z,
                        22, "Count", True, True, show_outer_border, lang=lang,
                    ),
                )
                for b_lbl, b_obj in bundles_by_project[p_name].items():
                    safe_b = re.sub(r'[\\/*?:"<>|]', "_", b_lbl)
                    zf.writestr(
                        f"{safe_p}/{safe_b}/{safe_p}_{safe_b}_CPK.png",
                        cached_capability_png(
                            b_obj["fp"], b_obj, f"{p_name} [{b_lbl}] — Process Capability Report",
                            9.6, 7.2, show_outer_border,
                        ),
                    )
        st.session_state[v2_zip_state_key] = zip_buf.getvalue()
        st.session_state[v2_zip_sig_key] = v2_cur_zip_sig

    if st.session_state.get(v2_zip_state_key) and st.session_state.get(v2_zip_sig_key) == v2_cur_zip_sig:
        st.download_button(
            t("zip_dl"),
            data=st.session_state[v2_zip_state_key],
            file_name="v2.0_MultiBatch_SPC_Charts.zip",
            mime="application/zip",
            key=f"v2_dl_zip_{dataset_key}",
        )

    proj_tabs = st.tabs([f"{p_name}" for p_name in ready_projects])
    for p_tab, p_name in zip(proj_tabs, ready_projects):
        with p_tab:
            p_batch_map = bundles_by_project[p_name]
            available_b_labels = [lbl for lbl in batch_labels_all if lbl in p_batch_map]
            safe_p = re.sub(r'[\\/*?:"<>|]', "_", p_name)

            t_cmp_default = (
                f"{p_name} — 多批次过程分布与 CPK 对比"
                if lang == "zh"
                else f"{p_name} — Multi-Batch CPK Comparison"
            )
            t_hist_default = (
                f"{p_name} — 多批次含组直方图"
                if lang == "zh"
                else f"{p_name} — Grouped Histogram"
            )
            t_cap_default = f"{p_name} — Process Capability Report"
            t_box_default = f"{p_name} — Box Plot"
            t_mean_default = (
                f"{p_name}均值对比"
                if lang == "zh"
                else f"{p_name} — Mean Trend Comparison"
            )

            t_cmp = str(st.session_state.get(f"v2_t_cmp_{dataset_key}_{p_name}", "")).strip() or t_cmp_default
            t_hist = str(st.session_state.get(f"v2_t_hist_{dataset_key}_{p_name}", "")).strip() or t_hist_default
            t_cap_prefix = str(st.session_state.get(f"v2_t_cap_{dataset_key}_{p_name}", "")).strip() or t_cap_default
            t_box_prefix = str(st.session_state.get(f"v2_t_box_{dataset_key}_{p_name}", "")).strip() or t_box_default
            t_mean_title = str(st.session_state.get(f"v2_t_mean_{dataset_key}_{p_name}", "")).strip() or t_mean_default

            sub_cmp, sub_single, sub_data = st.tabs([
                t("v2_tab_cmp"), t("v2_tab_single"), t("v2_tab_data"),
            ])

            with sub_cmp:
                png_cmp = cached_multi_batch_comparison_png(
                    batch_labels_all, p_batch_map, t_cmp, show_outer_border, lang=lang
                )
                st.image(png_cmp, width=980)
                render_chart_action_bar(png_cmp, f"{safe_p}_MultiBatch_Compare.png", f"v2_cmp_{dataset_key}_{p_name}")

                st.markdown("---")
                hc1, hc2, hc3, hc4 = st.columns([1.2, 1.3, 1.2, 1.2])
                hist_bins = hc1.slider("Bins", min_value=8, max_value=60, value=22, step=1, key=f"v2_hbins_{dataset_key}_{p_name}")
                hist_y_metric = hc2.selectbox("Y-Axis", options=["Count", "Density"], index=0, key=f"v2_hym_{dataset_key}_{p_name}")
                show_fit_line = hc3.checkbox(
                    "Normal Fit" if lang == "en" else "叠加正态拟合线",
                    value=True, key=f"v2_hfit_{dataset_key}_{p_name}",
                )
                show_h_spec = hc4.checkbox(
                    "SPEC Lines" if lang == "en" else "显示规格线",
                    value=True, key=f"v2_hspec_{dataset_key}_{p_name}",
                )

                png_hist = cached_grouped_histogram_png(
                    batch_labels_all, p_batch_map, t_hist,
                    hist_bins, hist_y_metric, show_fit_line, show_h_spec, show_outer_border, lang=lang,
                )
                st.image(png_hist, width=980)
                render_chart_action_bar(png_hist, f"{safe_p}_Grouped_Histogram.png", f"v2_hist_{dataset_key}_{p_name}")

                st.markdown("---")
                png_mt = cached_multi_batch_mean_trend_png(
                    batch_labels_all, p_batch_map, t_mean_title, show_outer_border, lang=lang
                )
                st.image(png_mt, width=1020)
                render_chart_action_bar(png_mt, f"{safe_p}_MultiBatch_MeanTrend.png", f"v2_mt_{dataset_key}_{p_name}")

            with sub_single:
                chosen_b_lbl = st.selectbox(
                    "Batch" if lang == "en" else "选择批次",
                    options=available_b_labels,
                    key=f"v2_pick_batch_{dataset_key}_{p_name}",
                )
                b_cur = p_batch_map[chosen_b_lbl]
                b_cur_fp = b_cur["fp"]
                safe_b = re.sub(r'[\\/*?:"<>|]', "_", chosen_b_lbl)

                sc_left, sc_right = st.columns(2)
                with sc_left:
                    png_b_cap = cached_capability_png(
                        b_cur_fp, b_cur, f"{t_cap_prefix} [{chosen_b_lbl}]",
                        9.6, 7.2, show_outer_border,
                    )
                    st.image(png_b_cap, width=640)
                    render_chart_action_bar(png_b_cap, f"{safe_p}_{safe_b}_CPK.png", f"v2_bcap_{dataset_key}_{p_name}_{chosen_b_lbl}")
                with sc_right:
                    show_out_b = st.checkbox(
                        "Outliers" if lang == "en" else "显示异常点",
                        value=False, key=f"v2_bout_{dataset_key}_{p_name}_{chosen_b_lbl}",
                    )
                    png_b_box = cached_box_png(
                        b_cur_fp, b_cur, f"{t_box_prefix} [{chosen_b_lbl}]",
                        9.6, 6.4, show_out_b, False, False, 4, show_outer_border,
                    )
                    st.image(png_b_box, width=640)
                    render_chart_action_bar(png_b_box, f"{safe_p}_{safe_b}_Box.png", f"v2_bbox_{dataset_key}_{p_name}_{chosen_b_lbl}")

            with sub_data:
                excel_buf = io.BytesIO()
                used_sh_names = set()
                with pd.ExcelWriter(excel_buf, engine="openpyxl") as writer:
                    for b_lbl in available_b_labels:
                        base_sh = re.sub(r'[\\/*?:\[\]]', "_", b_lbl)[:28] or "Batch"
                        sh_name = base_sh
                        cnt_sh = 1
                        while sh_name in used_sh_names:
                            suffix = f"_{cnt_sh}"
                            sh_name = f"{base_sh[:31 - len(suffix)]}{suffix}"
                            cnt_sh += 1
                        used_sh_names.add(sh_name)
                        df_exp = p_batch_map[b_lbl]["df_clean"].drop(columns=["_Row_Mean_"], errors="ignore")
                        df_exp.to_excel(writer, sheet_name=sh_name, index=False)
                excel_buf.seek(0)
                st.download_button(
                    t("dl_btn"),
                    data=excel_buf,
                    file_name=f"{safe_p}_Valid_Batches.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key=f"v2_dl_xlsx_{dataset_key}_{p_name}",
                )
                for b_lbl in available_b_labels:
                    df_disp = p_batch_map[b_lbl]["df_clean"].drop(columns=["_Row_Mean_"], errors="ignore")
                    st.caption(f"**{b_lbl}** (N={len(df_disp)})")
                    st.dataframe(df_disp, width="stretch")


# ==================== 路由分发 ====================
mode = st.session_state.get("app_mode", "home")
if mode == "v1":
    run_v1_app()
elif mode == "v2":
    run_v2_app()
else:
    render_landing_page()