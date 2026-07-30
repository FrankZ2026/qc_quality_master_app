import io
import math
import zipfile
from itertools import combinations
from collections import Counter

import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
import streamlit as st
from scipy import stats
from scipy.stats import f as f_dist


# ============================================================
# App setup
# ============================================================

st.set_page_config(
    page_title="QC Quality Master App V4",
    page_icon="📊",
    layout="wide",
)

APP_TITLE = "QC Unified Quality Analyzer V3 Enhanced"
APP_SUBTITLE = (
    "CPK + Non-normal Capability + SPC Rules + MSA Gage R&R + Kappa/Fleiss/Kendall "
    "/ 过程能力 + SPC 控制图 + MSA 测量系统分析 + Kappa 一致性分析"
)

PAGES = [
    "0. Home / 首页",
    "1. Upload Data / 上传数据",
    "2. CPK / Capability / 过程能力分析",
    "3. SPC Control Charts / SPC 控制图",
    "4. MSA Gage R&R / 计量型 MSA",
    "5. Attribute Kappa / 计数型 Kappa",
    "6. Dashboard / 综合仪表盘",
    "7. Download Reports / 下载报告",
    "8. Data Templates / 数据模板",
]


def init_state():
    defaults = {
        "sheets": {},
        "current_df": None,
        "current_sheet": None,
        "raw_file_name": None,
        "capability_result": None,
        "capability_normality": None,
        "capability_nonnormal": None,
        "capability_charts": {},
        "spc_summary": None,
        "spc_details": {},
        "spc_capability": None,
        "spc_charts": {},
        "msa_cleaned": None,
        "msa_anova": None,
        "msa_variance": None,
        "msa_conclusion": None,
        "msa_charts": {},
        "kappa_cleaned": None,
        "kappa_summary": None,
        "kappa_pairwise": None,
        "kappa_vs_standard": None,
        "kappa_repeatability": None,
        "kappa_multirater": None,
        "kappa_charts": {},
    }
    for key, val in defaults.items():
        if key not in st.session_state:
            st.session_state[key] = val


# ============================================================
# General helpers
# ============================================================

def safe_numeric(s):
    return pd.to_numeric(s, errors="coerce")


def numeric_columns(df):
    cols = []
    for col in df.columns:
        converted = safe_numeric(df[col])
        valid_ratio = converted.notna().mean() if len(df) else 0
        if converted.notna().sum() >= 2 and valid_ratio >= 0.3:
            cols.append(col)
    return cols


def safe_name(name):
    text = str(name)
    out = "".join(ch if ch.isalnum() else "_" for ch in text).strip("_")
    return out[:80] or "item"


def clean_sheet_name(name):
    text = str(name)
    for ch in ["[", "]", ":", "*", "?", "/", "\\"]:
        text = text.replace(ch, " ")
    return (text.strip() or "Sheet")[:31]


def fig_to_png_bytes(fig):
    buffer = io.BytesIO()
    fig.savefig(buffer, format="png", dpi=180, bbox_inches="tight")
    buffer.seek(0)
    return buffer.getvalue()


def autosize_excel(writer, sheet_name, df):
    try:
        ws = writer.sheets[sheet_name]
        for idx, col in enumerate(df.columns):
            max_len = len(str(col))
            for value in df[col].dropna().head(2000).tolist():
                max_len = max(max_len, len(str(value)))
            ws.set_column(idx, idx, min(max(max_len + 2, 10), 55))
    except Exception:
        pass


def write_df(writer, sheet_name, df):
    sheet = clean_sheet_name(sheet_name)
    if df is None or not isinstance(df, pd.DataFrame) or df.empty:
        df = pd.DataFrame({"Message / 提示": ["No data available / 暂无数据"]})
    df.to_excel(writer, sheet_name=sheet, index=False)
    try:
        workbook = writer.book
        ws = writer.sheets[sheet]
        header_format = workbook.add_format(
            {
                "bold": True,
                "bg_color": "#1F4E79",
                "font_color": "#FFFFFF",
                "border": 1,
                "text_wrap": True,
            }
        )
        for col_idx, col in enumerate(df.columns):
            ws.write(0, col_idx, str(col), header_format)
        ws.freeze_panes(1, 0)
        ws.autofilter(0, 0, len(df), max(len(df.columns) - 1, 0))
        autosize_excel(writer, sheet, df)
    except Exception:
        pass


def excel_bytes(sheets, chart_dict=None):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
        for name, df in sheets.items():
            write_df(writer, name, df)

        # Embed chart images into Excel, not only ZIP export.
        if chart_dict:
            workbook = writer.book
            chart_sheet = workbook.add_worksheet("Embedded Charts")
            chart_sheet.write(0, 0, "Embedded charts / 内嵌图表")
            row = 2
            for name, payload in chart_dict.items():
                try:
                    chart_sheet.write(row, 0, str(name))
                    chart_sheet.insert_image(
                        row + 1,
                        0,
                        str(name),
                        {"image_data": io.BytesIO(payload), "x_scale": 0.75, "y_scale": 0.75},
                    )
                    row += 30
                except Exception:
                    chart_sheet.write(row, 0, f"Failed to embed chart: {name}")
                    row += 2
    return output.getvalue()


def charts_zip_bytes(chart_dict):
    output = io.BytesIO()
    with zipfile.ZipFile(output, "w", zipfile.ZIP_DEFLATED) as zf:
        for file_name, payload in chart_dict.items():
            if isinstance(payload, bytes):
                zf.writestr(file_name, payload)
    return output.getvalue()


def read_uploaded_file(uploaded):
    name = uploaded.name.lower()
    if name.endswith(".csv"):
        try:
            df = pd.read_csv(uploaded)
        except UnicodeDecodeError:
            uploaded.seek(0)
            df = pd.read_csv(uploaded, encoding="gbk")
        return {"CSV": df}
    if name.endswith(".xlsx") or name.endswith(".xls"):
        return pd.read_excel(uploaded, sheet_name=None)
    raise ValueError("Unsupported file format / 不支持的文件格式")


def render_current_data_status():
    df = st.session_state.current_df
    if df is None:
        st.warning("No active data. Please upload data first. / 当前没有数据，请先上传。")
        return False
    st.caption(
        f"Active sheet / 当前工作表: {st.session_state.current_sheet} | "
        f"Rows / 行数: {df.shape[0]} | Columns / 列数: {df.shape[1]}"
    )
    return True


def judgement_capability(cpk):
    if pd.isna(cpk):
        return "No judgement / 无法判断"
    if cpk >= 1.67:
        return "Excellent / 优秀"
    if cpk >= 1.33:
        return "Capable / 能力充足"
    if cpk >= 1.00:
        return "Marginal / 勉强可接受"
    return "Not capable / 能力不足"


def safe_div(n, d):
    if d is None or d == 0 or pd.isna(d):
        return np.nan
    return n / d


# ============================================================
# Capability / CPK
# ============================================================

def capability_metrics(values, lsl=None, usl=None, target=None):
    x = pd.Series(values).dropna().astype(float)
    n = len(x)
    if n == 0:
        return {}
    mean = float(x.mean())
    std_s = float(x.std(ddof=1)) if n > 1 else np.nan
    std_p = float(x.std(ddof=0)) if n > 1 else np.nan
    var_s = float(x.var(ddof=1)) if n > 1 else np.nan
    data_range = float(x.max() - x.min())

    cp = cpk = pp = ppk = cpu = cpl = ppu = ppl = np.nan
    if lsl is not None and usl is not None and usl > lsl and std_s and std_s > 0:
        cp = (usl - lsl) / (6 * std_s)
        cpu = (usl - mean) / (3 * std_s)
        cpl = (mean - lsl) / (3 * std_s)
        cpk = min(cpu, cpl)
    if lsl is not None and usl is not None and usl > lsl and std_p and std_p > 0:
        pp = (usl - lsl) / (6 * std_p)
        ppu = (usl - mean) / (3 * std_p)
        ppl = (mean - lsl) / (3 * std_p)
        ppk = min(ppu, ppl)

    out_spec = np.nan
    observed_ppm = np.nan
    if lsl is not None and usl is not None:
        out_spec = int(((x < lsl) | (x > usl)).sum())
        observed_ppm = out_spec / n * 1000000 if n else np.nan

    return {
        "Sample Size / 样本量": n,
        "Mean / 平均值": mean,
        "Range / 极差": data_range,
        "StdDev.S / 样本标准差": std_s,
        "StdDev.P / 总体标准差": std_p,
        "Variance.S / 样本方差": var_s,
        "Min / 最小值": float(x.min()),
        "Max / 最大值": float(x.max()),
        "Target / 目标值": target,
        "LSL / 下规格限": lsl,
        "USL / 上规格限": usl,
        "Cp": cp,
        "Cpk": cpk,
        "CPU": cpu,
        "CPL": cpl,
        "Pp": pp,
        "Ppk": ppk,
        "PPU": ppu,
        "PPL": ppl,
        "Out of Spec / 超规格数": out_spec,
        "Observed PPM / 实际PPM": observed_ppm,
        "Capability Judgement / 能力判断": judgement_capability(cpk),
    }


def normality_metrics(values):
    x = pd.Series(values).dropna().astype(float)
    n = len(x)
    result = {
        "Sample Size / 样本量": n,
        "Shapiro W": np.nan,
        "Shapiro P-value": np.nan,
        "Anderson Statistic": np.nan,
        "Skewness / 偏度": np.nan,
        "Kurtosis / 峰度": np.nan,
        "Normality Conclusion / 正态性结论": "Not enough data / 数据不足",
    }
    if n < 3:
        return result

    sample = x.sample(5000, random_state=42) if n > 5000 else x
    try:
        w, p = stats.shapiro(sample)
        result["Shapiro W"] = float(w)
        result["Shapiro P-value"] = float(p)
    except Exception:
        pass

    try:
        ad = stats.anderson(sample, dist="norm")
        result["Anderson Statistic"] = float(ad.statistic)
    except Exception:
        pass

    try:
        result["Skewness / 偏度"] = float(stats.skew(sample))
        result["Kurtosis / 峰度"] = float(stats.kurtosis(sample))
    except Exception:
        pass

    if not pd.isna(result["Shapiro P-value"]):
        if result["Shapiro P-value"] >= 0.05:
            result["Normality Conclusion / 正态性结论"] = "Likely normal / 可能符合正态"
        else:
            result["Normality Conclusion / 正态性结论"] = "May not be normal; capability should be used carefully / 可能不符合正态，能力结果需谨慎参考"
    return result



def clamp_prob(p, n=None):
    if pd.isna(p):
        return np.nan
    lower = 1e-9
    upper = 1 - 1e-9
    if n and n > 0:
        lower = max(lower, 0.5 / (n + 1))
        upper = min(upper, 1 - 0.5 / (n + 1))
    return min(max(float(p), lower), upper)


def empirical_nonnormal_capability(values, lsl=None, usl=None):
    x = pd.Series(values).dropna().astype(float)
    n = len(x)
    if n < 5 or lsl is None or usl is None or usl <= lsl:
        return {"Non-normal Method / 非正态方法": "Empirical percentile / 经验分位数", "Non-normal Pp": np.nan, "Non-normal Ppk": np.nan}
    q_low = float(np.percentile(x, 0.135))
    q_high = float(np.percentile(x, 99.865))
    p_low = clamp_prob((x < lsl).mean(), n)
    p_high = clamp_prob((x > usl).mean(), n)
    z_lower = stats.norm.isf(p_low)
    z_upper = stats.norm.isf(p_high)
    return {
        "Non-normal Method / 非正态方法": "Empirical percentile / 经验分位数",
        "Non-normal Pp": safe_div(usl - lsl, q_high - q_low),
        "Non-normal Ppk": min(z_lower, z_upper) / 3,
        "Lower Sigma Z / 下侧Z": z_lower,
        "Upper Sigma Z / 上侧Z": z_upper,
        "Estimated PPM / 估计PPM": (p_low + p_high) * 1000000,
        "P0.135 / 0.135分位": q_low,
        "P99.865 / 99.865分位": q_high,
        "Median / 中位数": float(np.median(x)),
    }


def boxcox_capability(values, lsl=None, usl=None):
    x = pd.Series(values).dropna().astype(float)
    if len(x) < 20 or lsl is None or usl is None or lsl <= 0 or usl <= 0 or (x <= 0).any():
        return {"Non-normal Method / 非正态方法": "Box-Cox transformed / Box-Cox转换", "BoxCox Lambda": np.nan, "BoxCox Cp": np.nan, "BoxCox Cpk": np.nan, "Note / 备注": "Requires positive data and positive specs / 需要数据和规格均为正数"}
    try:
        transformed, lam = stats.boxcox(x)
        def tx(v):
            return math.log(v) if abs(lam) < 1e-12 else (v ** lam - 1) / lam
        cap = capability_metrics(transformed, tx(lsl), tx(usl), None)
        return {"Non-normal Method / 非正态方法": "Box-Cox transformed / Box-Cox转换", "BoxCox Lambda": lam, "BoxCox Cp": cap.get("Cp", np.nan), "BoxCox Cpk": cap.get("Cpk", np.nan), "Note / 备注": "Capability calculated after transformation / 基于转换后计算"}
    except Exception as exc:
        return {"Non-normal Method / 非正态方法": "Box-Cox transformed / Box-Cox转换", "BoxCox Lambda": np.nan, "BoxCox Cp": np.nan, "BoxCox Cpk": np.nan, "Note / 备注": f"Failed: {exc}"}


def distribution_fit_capability(values, lsl=None, usl=None):
    x = pd.Series(values).dropna().astype(float)
    n = len(x)
    if n < 20 or lsl is None or usl is None or usl <= lsl:
        return []
    sample = x.sample(20000, random_state=42) if n > 20000 else x
    defs = [("Normal / 正态", stats.norm, {}), ("Lognormal / 对数正态", stats.lognorm, {"floc": 0} if (sample > 0).all() and lsl > 0 else None), ("Weibull / 威布尔", stats.weibull_min, {"floc": 0} if (sample > 0).all() and lsl > 0 else None), ("Gamma / Gamma", stats.gamma, {"floc": 0} if (sample > 0).all() and lsl > 0 else None)]
    rows = []
    for name, dist, kwargs in defs:
        if kwargs is None:
            continue
        try:
            params = dist.fit(sample, **kwargs)
            logpdf = dist.logpdf(sample, *params)
            logpdf = logpdf[np.isfinite(logpdf)]
            if len(logpdf) == 0:
                continue
            aic = 2 * len(params) - 2 * float(logpdf.sum())
            p_low = clamp_prob(dist.cdf(lsl, *params), n)
            p_high = clamp_prob(1 - dist.cdf(usl, *params), n)
            z_lower = stats.norm.isf(p_low)
            z_upper = stats.norm.isf(p_high)
            p00135 = float(dist.ppf(0.00135, *params))
            p99865 = float(dist.ppf(0.99865, *params))
            rows.append({"Distribution / 分布": name, "AIC": aic, "Estimated PPM / 估计PPM": (p_low + p_high) * 1000000, "Lower Sigma Z / 下侧Z": z_lower, "Upper Sigma Z / 上侧Z": z_upper, "Non-normal Pp": safe_div(usl - lsl, p99865 - p00135), "Non-normal Ppk": min(z_lower, z_upper) / 3, "P0.135 / 0.135分位": p00135, "P99.865 / 99.865分位": p99865})
        except Exception:
            continue
    return sorted(rows, key=lambda r: r["AIC"])


def make_hist_normal(values, title, lsl=None, usl=None, target=None):
    x = pd.Series(values).dropna().astype(float)
    fig, ax = plt.subplots(figsize=(9, 4.8))
    if len(x) == 0:
        ax.set_title(title)
        return fig
    ax.hist(x, bins="auto", density=True, alpha=0.65, label="Histogram")
    mean = x.mean()
    std = x.std(ddof=1)
    if std > 0:
        xs = np.linspace(x.min(), x.max(), 200)
        ax.plot(xs, stats.norm.pdf(xs, mean, std), linewidth=2, label="Normal curve")
    for val, label in [(lsl, "LSL"), (usl, "USL"), (target, "Target")]:
        if val is not None and not pd.isna(val):
            ax.axvline(val, linestyle="--", linewidth=1.5, label=label)
    ax.set_title(title)
    ax.set_xlabel("Measurement")
    ax.set_ylabel("Density")
    ax.grid(alpha=0.3)
    ax.legend()
    return fig


def make_boxplot(values, title, lsl=None, usl=None, target=None):
    x = pd.Series(values).dropna().astype(float)
    fig, ax = plt.subplots(figsize=(5.5, 4.8))
    if len(x) > 0:
        ax.boxplot(x, vert=True, showmeans=True)
    for val, label in [(lsl, "LSL"), (usl, "USL"), (target, "Target")]:
        if val is not None and not pd.isna(val):
            ax.axhline(val, linestyle="--", linewidth=1.2, label=label)
    ax.set_title(title)
    ax.set_ylabel("Measurement")
    ax.grid(axis="y", alpha=0.3)
    ax.legend(loc="best")
    return fig


def make_qqplot(values, title):
    x = pd.Series(values).dropna().astype(float)
    fig, ax = plt.subplots(figsize=(5.5, 4.8))
    if len(x) >= 3:
        stats.probplot(x, dist="norm", plot=ax)
    ax.set_title(title)
    ax.grid(alpha=0.3)
    return fig


def build_spec_table(measurement_cols, key_prefix):
    default = pd.DataFrame({
        "Measurement / 测量项目": measurement_cols,
        "Target / 目标值": [np.nan] * len(measurement_cols),
        "LSL / 下规格限": [np.nan] * len(measurement_cols),
        "USL / 上规格限": [np.nan] * len(measurement_cols),
    })
    edited = st.data_editor(
        default,
        num_rows="fixed",
        use_container_width=True,
        key=f"{key_prefix}_spec_table",
    )
    specs = {}
    for _, row in edited.iterrows():
        m = row["Measurement / 测量项目"]
        specs[m] = {
            "target": None if pd.isna(row["Target / 目标值"]) else float(row["Target / 目标值"]),
            "lsl": None if pd.isna(row["LSL / 下规格限"]) else float(row["LSL / 下规格限"]),
            "usl": None if pd.isna(row["USL / 上规格限"]) else float(row["USL / 上规格限"]),
        }
    return specs, edited


def render_capability_page():
    st.header("Page 2: CPK / Capability / 过程能力分析")
    if not render_current_data_status():
        return

    df = st.session_state.current_df
    num_cols = numeric_columns(df)
    if not num_cols:
        st.error("No numeric columns detected. / 未识别到数值列。")
        return

    st.subheader("1) Select measurements / 选择测量项目")
    selected_cols = st.multiselect("Measurement columns / 测量列", num_cols, default=num_cols[: min(3, len(num_cols))])
    group_cols = st.multiselect("Optional group columns / 可选分组列", [c for c in df.columns if c not in selected_cols])
    if not selected_cols:
        st.warning("Please select at least one measurement column. / 请至少选择一个测量列。")
        return

    st.subheader("2) Input specification / 输入规格")
    specs, spec_table = build_spec_table(selected_cols, "capability_v3")
    c1, c2, c3 = st.columns(3)
    with c1:
        run_nonnormal = st.checkbox("Run non-normal capability / 运行非正态能力", value=True)
    with c2:
        fit_distributions = st.checkbox("Fit Normal/Lognormal/Weibull/Gamma / 拟合分布", value=True)
    with c3:
        max_plot_n = st.number_input("Max chart sample / 图表最多样本", min_value=100, max_value=50000, value=5000, step=100)

    if st.button("Run Capability Analysis / 运行过程能力分析"):
        rows, normality_rows, nn_rows, fit_rows = [], [], [], []
        chart_pngs = {}
        iterable = []
        if group_cols:
            for group_key, g in df.groupby(group_cols, dropna=False):
                group_label = group_key if isinstance(group_key, tuple) else (group_key,)
                iterable.append((group_label, g))
        else:
            iterable = [(("All / 全部",), df)]

        for group_key, g in iterable:
            group_name = " | ".join(str(v) for v in group_key)
            for col in selected_cols:
                x = safe_numeric(g[col]).dropna()
                spec = specs[col]
                metrics = capability_metrics(x, spec["lsl"], spec["usl"], spec["target"])
                metrics["Measurement / 测量项目"] = col
                metrics["Group / 分组"] = group_name
                rows.append(metrics)

                nm = normality_metrics(x)
                nm["Measurement / 测量项目"] = col
                nm["Group / 分组"] = group_name
                normality_rows.append(nm)

                if run_nonnormal:
                    emp = empirical_nonnormal_capability(x, spec["lsl"], spec["usl"])
                    emp["Measurement / 测量项目"] = col
                    emp["Group / 分组"] = group_name
                    nn_rows.append(emp)
                    bc = boxcox_capability(x, spec["lsl"], spec["usl"])
                    bc["Measurement / 测量项目"] = col
                    bc["Group / 分组"] = group_name
                    nn_rows.append(bc)
                    if fit_distributions:
                        for fit in distribution_fit_capability(x, spec["lsl"], spec["usl"]):
                            fit["Measurement / 测量项目"] = col
                            fit["Group / 分组"] = group_name
                            fit_rows.append(fit)

                plot_x = x.tail(int(max_plot_n)) if len(x) > int(max_plot_n) else x
                base = safe_name(f"{group_name}_{col}")
                figs = [
                    (f"capability_{base}_hist.png", make_hist_normal(plot_x, f"Histogram + Normal Curve - {col}", spec["lsl"], spec["usl"], spec["target"])),
                    (f"capability_{base}_box.png", make_boxplot(plot_x, f"Box Plot - {col}", spec["lsl"], spec["usl"], spec["target"])),
                    (f"capability_{base}_qq.png", make_qqplot(plot_x, f"Q-Q Plot - {col}")),
                ]
                for name, fig in figs:
                    chart_pngs[name] = fig_to_png_bytes(fig)
                    plt.close(fig)

        st.session_state.capability_result = pd.DataFrame(rows)
        st.session_state.capability_normality = pd.DataFrame(normality_rows)
        st.session_state.capability_nonnormal = pd.concat([pd.DataFrame(nn_rows), pd.DataFrame(fit_rows)], ignore_index=True, sort=False) if (nn_rows or fit_rows) else None
        st.session_state.capability_charts = chart_pngs

    if st.session_state.capability_result is not None:
        result_df = st.session_state.capability_result
        st.subheader("Capability Dashboard / 过程能力仪表盘")
        st.markdown("### Core CPK Result / 核心 CPK 结果")
        c1, c2, c3, c4, c5 = st.columns(5)
        c1.metric("Items", result_df["Measurement / 测量项目"].nunique())
        c2.metric("Worst Cp", f"{result_df['Cp'].min():.3f}" if result_df["Cp"].notna().any() else "NA")
        c3.metric("Worst Cpk", f"{result_df['Cpk'].min():.3f}" if result_df["Cpk"].notna().any() else "NA")
        c4.metric("Worst Ppk", f"{result_df['Ppk'].min():.3f}" if result_df["Ppk"].notna().any() else "NA")
        c5.metric("Out of Spec", f"{int(result_df['Out of Spec / 超规格数'].fillna(0).sum())}")
        show_cols = ["Group / 分组", "Measurement / 测量项目", "Sample Size / 样本量", "Mean / 平均值", "StdDev.S / 样本标准差", "LSL / 下规格限", "USL / 上规格限", "Cp", "Cpk", "Pp", "Ppk", "Observed PPM / 实际PPM", "Capability Judgement / 能力判断"]
        st.dataframe(result_df[[c for c in show_cols if c in result_df.columns]], use_container_width=True)
        with st.expander("Normality Test / 正态性检验", expanded=True):
            st.dataframe(st.session_state.capability_normality, use_container_width=True)
        with st.expander("Non-normal Capability / 非正态能力", expanded=True):
            if st.session_state.capability_nonnormal is not None:
                st.dataframe(st.session_state.capability_nonnormal, use_container_width=True)
            else:
                st.info("No non-normal capability result. / 暂无非正态能力结果。")
        st.info("Charts will be embedded in Excel and available as ZIP. / 图表会嵌入Excel，也可通过ZIP下载。")


# ============================================================
# SPC
# ============================================================

XBAR_R_CONSTANTS = {
    2: {"A2": 1.880, "D3": 0.000, "D4": 3.267},
    3: {"A2": 1.023, "D3": 0.000, "D4": 2.574},
    4: {"A2": 0.729, "D3": 0.000, "D4": 2.282},
    5: {"A2": 0.577, "D3": 0.000, "D4": 2.114},
    6: {"A2": 0.483, "D3": 0.000, "D4": 2.004},
    7: {"A2": 0.419, "D3": 0.076, "D4": 1.924},
    8: {"A2": 0.373, "D3": 0.136, "D4": 1.864},
    9: {"A2": 0.337, "D3": 0.184, "D4": 1.816},
    10: {"A2": 0.308, "D3": 0.223, "D4": 1.777},
}


def detect_runs(values, center, run_len=9):
    vals = np.asarray(values, dtype=float)
    side = np.where(vals > center, 1, np.where(vals < center, -1, 0))
    flags = np.zeros(len(vals), dtype=bool)
    count = 1
    for i in range(1, len(vals)):
        if side[i] != 0 and side[i] == side[i - 1]:
            count += 1
        else:
            count = 1
        if count >= run_len:
            flags[i - run_len + 1:i + 1] = True
    return flags


def detect_trend(values, trend_len=6):
    vals = np.asarray(values, dtype=float)
    flags = np.zeros(len(vals), dtype=bool)
    if len(vals) < trend_len:
        return flags
    diffs = np.diff(vals)
    for end in range(trend_len - 1, len(vals)):
        window = diffs[end - trend_len + 1:end]
        if len(window) == trend_len - 1 and (np.all(window > 0) or np.all(window < 0)):
            flags[end - trend_len + 1:end + 1] = True
    return flags


def detect_alternating(values, length=14):
    vals = np.asarray(values, dtype=float)
    flags = np.zeros(len(vals), dtype=bool)
    if len(vals) < length:
        return flags
    signs = np.sign(np.diff(vals))
    for end in range(length - 1, len(vals)):
        w = signs[end - length + 1:end]
        if len(w) == length - 1 and np.all(w != 0) and np.all(w[1:] == -w[:-1]):
            flags[end - length + 1:end + 1] = True
    return flags


def detect_m_of_n_beyond(values, center, sigma, threshold, m, n):
    y = np.asarray(values, dtype=float)
    c = np.asarray(center, dtype=float)
    s = np.maximum(np.asarray(sigma, dtype=float), 1e-12)
    flags = np.zeros(len(y), dtype=bool)
    for end in range(n - 1, len(y)):
        idx = np.arange(end - n + 1, end + 1)
        upper = y[idx] > c[idx] + threshold * s[idx]
        lower = y[idx] < c[idx] - threshold * s[idx]
        if upper.sum() >= m or lower.sum() >= m:
            flags[idx] = True
    return flags


def detect_within_one_sigma(values, center, sigma, length=15):
    y = np.asarray(values, dtype=float)
    c = np.asarray(center, dtype=float)
    s = np.maximum(np.asarray(sigma, dtype=float), 1e-12)
    flags = np.zeros(len(y), dtype=bool)
    inside = np.abs(y - c) < s
    for end in range(length - 1, len(y)):
        idx = np.arange(end - length + 1, end + 1)
        if inside[idx].all():
            flags[idx] = True
    return flags


def detect_outside_one_sigma(values, center, sigma, length=8):
    y = np.asarray(values, dtype=float)
    c = np.asarray(center, dtype=float)
    s = np.maximum(np.asarray(sigma, dtype=float), 1e-12)
    flags = np.zeros(len(y), dtype=bool)
    outside = np.abs(y - c) > s
    for end in range(length - 1, len(y)):
        idx = np.arange(end - length + 1, end + 1)
        if outside[idx].all() and np.any(y[idx] > c[idx]) and np.any(y[idx] < c[idx]):
            flags[idx] = True
    return flags


def apply_spc_rules(df, value_col, cl_col, ucl_col, lcl_col, ruleset="Nelson + Western Electric"):
    out = df.copy()
    y = out[value_col].astype(float).values
    cl = out[cl_col].astype(float).values
    ucl = out[ucl_col].astype(float).values
    lcl = out[lcl_col].astype(float).values
    sigma = np.maximum((ucl - cl) / 3, 1e-12)
    center = float(np.nanmean(cl))

    out["Rule 1 Beyond 3 Sigma / 超出3Sigma控制限"] = (y > ucl) | (y < lcl)
    out["Nelson 2: 9 same side / 连续9点同侧"] = detect_runs(y, center, 9)
    out["Nelson 3: 6 trend / 连续6点趋势"] = detect_trend(y, 6)
    out["Nelson 4: 14 alternating / 连续14点交替"] = detect_alternating(y, 14)
    out["Nelson 5: 2 of 3 beyond 2 sigma / 3点中2点超过2Sigma"] = detect_m_of_n_beyond(y, cl, sigma, 2, 2, 3)
    out["Nelson 6: 4 of 5 beyond 1 sigma / 5点中4点超过1Sigma"] = detect_m_of_n_beyond(y, cl, sigma, 1, 4, 5)
    out["Nelson 7: 15 within 1 sigma / 连续15点在1Sigma内"] = detect_within_one_sigma(y, cl, sigma, 15)
    out["Nelson 8: 8 outside 1 sigma / 连续8点在1Sigma外"] = detect_outside_one_sigma(y, cl, sigma, 8)
    out["WE 2: 2 of 3 beyond 2 sigma / WE规则2"] = out["Nelson 5: 2 of 3 beyond 2 sigma / 3点中2点超过2Sigma"]
    out["WE 3: 4 of 5 beyond 1 sigma / WE规则3"] = out["Nelson 6: 4 of 5 beyond 1 sigma / 5点中4点超过1Sigma"]
    out["WE 4: 8 same side / 连续8点同侧"] = detect_runs(y, center, 8)

    if ruleset == "Rule 1 only / 仅超控制限":
        rule_cols = ["Rule 1 Beyond 3 Sigma / 超出3Sigma控制限"]
    elif ruleset == "Western Electric / 西电规则":
        rule_cols = ["Rule 1 Beyond 3 Sigma / 超出3Sigma控制限", "WE 2: 2 of 3 beyond 2 sigma / WE规则2", "WE 3: 4 of 5 beyond 1 sigma / WE规则3", "WE 4: 8 same side / 连续8点同侧"]
    elif ruleset == "Nelson / Nelson规则":
        rule_cols = [c for c in out.columns if c.startswith("Rule 1") or c.startswith("Nelson")]
    else:
        rule_cols = [c for c in out.columns if c.startswith("Rule 1") or c.startswith("Nelson") or c.startswith("WE")]
    out["Any SPC Signal / 任一SPC信号"] = out[rule_cols].any(axis=1)
    out["SPC Rule Count / 规则触发数"] = out[rule_cols].sum(axis=1)
    return out


def draw_control_chart(chart_df, value_col, cl_col, ucl_col, lcl_col, title, max_points=1000, lsl=None, usl=None, target=None):
    plot_df = chart_df.tail(max_points).copy() if len(chart_df) > max_points else chart_df.copy()
    x = np.arange(1, len(plot_df) + 1)
    y = plot_df[value_col].astype(float).values
    cl = plot_df[cl_col].astype(float).values
    ucl = plot_df[ucl_col].astype(float).values
    lcl = plot_df[lcl_col].astype(float).values
    signal = plot_df["Any SPC Signal / 任一SPC信号"].values if "Any SPC Signal / 任一SPC信号" in plot_df.columns else ((y > ucl) | (y < lcl))
    fig, ax = plt.subplots(figsize=(11.5, 5.2))
    ax.plot(x, y, marker="o", markersize=3, linewidth=1.0, label=value_col)
    ax.plot(x, cl, linestyle="--", linewidth=1.2, label="CL")
    ax.plot(x, ucl, linestyle="--", linewidth=1.2, label="UCL")
    ax.plot(x, lcl, linestyle="--", linewidth=1.2, label="LCL")
    if lsl is not None: ax.axhline(lsl, linestyle=":", linewidth=1.2, label="LSL")
    if usl is not None: ax.axhline(usl, linestyle=":", linewidth=1.2, label="USL")
    if target is not None: ax.axhline(target, linestyle=":", linewidth=1.2, label="Target")
    if signal.any(): ax.scatter(x[signal], y[signal], s=55, marker="x", label="SPC signal")
    ax.set_title(title); ax.set_xlabel("Point order"); ax.set_ylabel("Value"); ax.grid(alpha=0.3); ax.legend(loc="best")
    return fig


def auto_subgroup_dataframe(df, measurement_col, subgroup_size, order_col=None):
    data = df.copy()
    if order_col and order_col in data.columns:
        data = data.sort_values(order_col)
    data = data[[measurement_col]].copy()
    data[measurement_col] = safe_numeric(data[measurement_col])
    data = data.dropna().reset_index(drop=True)
    data["Auto_Subgroup"] = (np.arange(len(data)) // subgroup_size) + 1
    counts = data.groupby("Auto_Subgroup").size()
    complete = counts[counts == subgroup_size].index
    return data[data["Auto_Subgroup"].isin(complete)].copy()


def imr_analysis(df, measurement_col, order_col=None, manual_limits=None, ruleset="Nelson + Western Electric"):
    data = df.copy()
    if order_col and order_col in data.columns:
        data = data.sort_values(order_col)
    x = safe_numeric(data[measurement_col]).dropna().reset_index(drop=True)
    if len(x) < 2:
        raise ValueError("I-MR requires at least 2 numeric values. / I-MR 至少需要2个数值。")

    mean = float(x.mean())
    mr = x.diff().abs()
    mrbar = float(mr.dropna().mean())
    i_ucl = mean + 2.66 * mrbar
    i_lcl = mean - 2.66 * mrbar
    i_cl = mean

    if manual_limits:
        i_cl = manual_limits.get("cl", i_cl)
        i_ucl = manual_limits.get("ucl", i_ucl)
        i_lcl = manual_limits.get("lcl", i_lcl)

    i_df = pd.DataFrame({
        "Point / 点": np.arange(1, len(x) + 1),
        "Individual / 单值": x,
        "CL": i_cl,
        "UCL": i_ucl,
        "LCL": i_lcl,
    })
    i_df = apply_spc_rules(i_df, "Individual / 单值", "CL", "UCL", "LCL", ruleset)

    mr_values = mr.iloc[1:].reset_index(drop=True)
    mr_ucl = 3.267 * mrbar
    mr_df = pd.DataFrame({
        "Point / 点": np.arange(2, len(x) + 1),
        "Moving Range / 移动极差": mr_values,
        "CL": mrbar,
        "UCL": mr_ucl,
        "LCL": 0.0,
    })
    mr_df = apply_spc_rules(mr_df, "Moving Range / 移动极差", "CL", "UCL", "LCL", "Rule 1 only / 仅超控制限")

    summary = pd.DataFrame([{
        "Chart Type / 控制图类型": "I-MR",
        "Measurement / 测量项目": measurement_col,
        "Points / 点数": len(x),
        "Mean / 平均值": mean,
        "MRbar / 平均移动极差": mrbar,
        "I CL": i_cl,
        "I UCL": i_ucl,
        "I LCL": i_lcl,
        "MR CL": mrbar,
        "MR UCL": mr_ucl,
        "MR LCL": 0.0,
        "Rule 1 Count / 超限点数": int(i_df["Rule 1 Beyond 3 Sigma / 超出3Sigma控制限"].sum() + mr_df["Rule 1 Beyond 3 Sigma / 超出3Sigma控制限"].sum()),
        "Total SPC Signals / SPC信号总数": int(i_df["Any SPC Signal / 任一SPC信号"].sum() + mr_df["Any SPC Signal / 任一SPC信号"].sum()),
    }])
    return summary, {"I Chart": i_df, "MR Chart": mr_df}, x


def xbar_r_analysis(df, subgroup_col, measurement_col, manual_limits=None, ruleset="Nelson + Western Electric"):
    data = df[[subgroup_col, measurement_col]].copy()
    data[measurement_col] = safe_numeric(data[measurement_col])
    data = data.dropna()
    grouped = data.groupby(subgroup_col)[measurement_col]
    sizes = grouped.size()
    if len(sizes) < 2:
        raise ValueError("Xbar-R requires at least 2 subgroups. / Xbar-R 至少需要2个子组。")
    if sizes.nunique() != 1:
        raise ValueError("This version requires constant subgroup size. / 当前版本要求子组样本量固定。")
    n = int(sizes.iloc[0])
    if n not in XBAR_R_CONSTANTS:
        raise ValueError("Subgroup size must be 2 to 10. / 子组样本量必须为2到10。")

    const = XBAR_R_CONSTANTS[n]
    xbar_i = grouped.mean()
    r_i = grouped.max() - grouped.min()
    xbarbar = float(xbar_i.mean())
    rbar = float(r_i.mean())

    x_cl = xbarbar
    x_ucl = xbarbar + const["A2"] * rbar
    x_lcl = xbarbar - const["A2"] * rbar
    if manual_limits:
        x_cl = manual_limits.get("cl", x_cl)
        x_ucl = manual_limits.get("ucl", x_ucl)
        x_lcl = manual_limits.get("lcl", x_lcl)

    x_df = pd.DataFrame({
        "Subgroup / 子组": list(xbar_i.index),
        "Xbar / 子组均值": xbar_i.values,
        "CL": x_cl,
        "UCL": x_ucl,
        "LCL": x_lcl,
    })
    x_df = apply_spc_rules(x_df, "Xbar / 子组均值", "CL", "UCL", "LCL", ruleset)

    r_df = pd.DataFrame({
        "Subgroup / 子组": list(r_i.index),
        "Range / 极差": r_i.values,
        "CL": rbar,
        "UCL": const["D4"] * rbar,
        "LCL": const["D3"] * rbar,
    })
    r_df = apply_spc_rules(r_df, "Range / 极差", "CL", "UCL", "LCL", "Rule 1 only / 仅超控制限")

    summary = pd.DataFrame([{
        "Chart Type / 控制图类型": "Xbar-R",
        "Measurement / 测量项目": measurement_col,
        "Subgroup / 子组列": subgroup_col,
        "Subgroup Size / 子组样本量": n,
        "Points / 点数": len(x_df),
        "Xbarbar / 均值均值": xbarbar,
        "Rbar / 平均极差": rbar,
        "Xbar CL": x_cl,
        "Xbar UCL": x_ucl,
        "Xbar LCL": x_lcl,
        "R CL": rbar,
        "R UCL": const["D4"] * rbar,
        "R LCL": const["D3"] * rbar,
        "Rule 1 Count / 超限点数": int(x_df["Rule 1 Beyond 3 Sigma / 超出3Sigma控制限"].sum() + r_df["Rule 1 Beyond 3 Sigma / 超出3Sigma控制限"].sum()),
        "Total SPC Signals / SPC信号总数": int(x_df["Any SPC Signal / 任一SPC信号"].sum() + r_df["Any SPC Signal / 任一SPC信号"].sum()),
    }])
    return summary, {"Xbar Chart": x_df, "R Chart": r_df}, safe_numeric(data[measurement_col]).dropna()


def p_chart_analysis(df, defect_col, sample_col):
    data = df[[defect_col, sample_col]].copy()
    data[defect_col] = safe_numeric(data[defect_col])
    data[sample_col] = safe_numeric(data[sample_col])
    data = data.dropna()
    data = data[data[sample_col] > 0]
    if len(data) < 2:
        raise ValueError("p chart requires at least 2 rows. / p图至少需要2行。")

    defects = data[defect_col].astype(float)
    n = data[sample_col].astype(float)
    p_i = defects / n
    pbar = float(defects.sum() / n.sum())
    ucl = pbar + 3 * np.sqrt(pbar * (1 - pbar) / n)
    lcl = np.maximum(pbar - 3 * np.sqrt(pbar * (1 - pbar) / n), 0)

    result = pd.DataFrame({
        "Point / 点": np.arange(1, len(data) + 1),
        "Defects / 不良数": defects.values,
        "Sample Size / 样本量": n.values,
        "p / 不良率": p_i.values,
        "CL": pbar,
        "UCL": ucl.values,
        "LCL": lcl,
    })
    result = apply_spc_rules(result, "p / 不良率", "CL", "UCL", "LCL")
    summary = pd.DataFrame([{
        "Chart Type / 控制图类型": "p Chart",
        "Points / 点数": len(result),
        "pbar / 平均不良率": pbar,
        "Rule 1 Count / 超限点数": int(result["Rule 1 Beyond 3 Sigma / 超出3Sigma控制限"].sum()),
        "Total SPC Signals / SPC信号总数": int(result["Any SPC Signal / 任一SPC信号"].sum()),
    }])
    return summary, {"p Chart": result}, result["p / 不良率"]


def np_chart_analysis(df, defect_col, sample_col):
    data = df[[defect_col, sample_col]].copy()
    data[defect_col] = safe_numeric(data[defect_col])
    data[sample_col] = safe_numeric(data[sample_col])
    data = data.dropna()
    if data[sample_col].nunique() != 1:
        raise ValueError("np chart requires constant sample size. Use p chart for variable sample size. / np图要求样本量固定。")
    n = float(data[sample_col].iloc[0])
    defects = data[defect_col].astype(float)
    pbar = float(defects.sum() / (n * len(defects)))
    npbar = n * pbar
    ucl = npbar + 3 * math.sqrt(n * pbar * (1 - pbar))
    lcl = max(npbar - 3 * math.sqrt(n * pbar * (1 - pbar)), 0)
    result = pd.DataFrame({
        "Point / 点": np.arange(1, len(data) + 1),
        "Defects / 不良数": defects.values,
        "CL": npbar,
        "UCL": ucl,
        "LCL": lcl,
    })
    result = apply_spc_rules(result, "Defects / 不良数", "CL", "UCL", "LCL")
    summary = pd.DataFrame([{
        "Chart Type / 控制图类型": "np Chart",
        "Points / 点数": len(result),
        "npbar / 平均不良件数": npbar,
        "Rule 1 Count / 超限点数": int(result["Rule 1 Beyond 3 Sigma / 超出3Sigma控制限"].sum()),
        "Total SPC Signals / SPC信号总数": int(result["Any SPC Signal / 任一SPC信号"].sum()),
    }])
    return summary, {"np Chart": result}, result["Defects / 不良数"]


def c_chart_analysis(df, defect_col):
    defects = safe_numeric(df[defect_col]).dropna()
    cbar = float(defects.mean())
    ucl = cbar + 3 * math.sqrt(cbar)
    lcl = max(cbar - 3 * math.sqrt(cbar), 0)
    result = pd.DataFrame({
        "Point / 点": np.arange(1, len(defects) + 1),
        "Defects / 缺陷数": defects.values,
        "CL": cbar,
        "UCL": ucl,
        "LCL": lcl,
    })
    result = apply_spc_rules(result, "Defects / 缺陷数", "CL", "UCL", "LCL")
    summary = pd.DataFrame([{
        "Chart Type / 控制图类型": "c Chart",
        "Points / 点数": len(result),
        "cbar / 平均缺陷数": cbar,
        "Rule 1 Count / 超限点数": int(result["Rule 1 Beyond 3 Sigma / 超出3Sigma控制限"].sum()),
        "Total SPC Signals / SPC信号总数": int(result["Any SPC Signal / 任一SPC信号"].sum()),
    }])
    return summary, {"c Chart": result}, result["Defects / 缺陷数"]


def u_chart_analysis(df, defect_col, unit_col):
    data = df[[defect_col, unit_col]].copy()
    data[defect_col] = safe_numeric(data[defect_col])
    data[unit_col] = safe_numeric(data[unit_col])
    data = data.dropna()
    data = data[data[unit_col] > 0]
    defects = data[defect_col].astype(float)
    units = data[unit_col].astype(float)
    u_i = defects / units
    ubar = float(defects.sum() / units.sum())
    ucl = ubar + 3 * np.sqrt(ubar / units)
    lcl = np.maximum(ubar - 3 * np.sqrt(ubar / units), 0)
    result = pd.DataFrame({
        "Point / 点": np.arange(1, len(data) + 1),
        "Defects / 缺陷数": defects.values,
        "Units / 单位数": units.values,
        "u / 单位缺陷数": u_i.values,
        "CL": ubar,
        "UCL": ucl.values,
        "LCL": lcl,
    })
    result = apply_spc_rules(result, "u / 单位缺陷数", "CL", "UCL", "LCL")
    summary = pd.DataFrame([{
        "Chart Type / 控制图类型": "u Chart",
        "Points / 点数": len(result),
        "ubar / 平均单位缺陷数": ubar,
        "Rule 1 Count / 超限点数": int(result["Rule 1 Beyond 3 Sigma / 超出3Sigma控制限"].sum()),
        "Total SPC Signals / SPC信号总数": int(result["Any SPC Signal / 任一SPC信号"].sum()),
    }])
    return summary, {"u Chart": result}, result["u / 单位缺陷数"]


def render_spc_page():
    st.header("Page 3: SPC Control Charts / SPC 控制图")
    if not render_current_data_status():
        return

    df = st.session_state.current_df
    cols = list(df.columns)
    num_cols = numeric_columns(df)
    chart_type = st.selectbox("Chart type / 控制图类型", ["I-MR", "Xbar-R", "p Chart", "np Chart", "c Chart", "u Chart"])
    ruleset = st.selectbox("SPC rules / SPC判异规则", ["Nelson + Western Electric", "Nelson / Nelson规则", "Western Electric / 西电规则", "Rule 1 only / 仅超控制限"])

    st.subheader("Chart settings / 图表设置")
    max_points = st.slider("Max plotted points / 图表最多显示点数", 100, 20000, 1500, 100)
    use_specs = st.checkbox("Add LSL / USL and calculate Cp/Cpk/Pp/Ppk for continuous charts / 输入规格并计算过程能力", value=False)
    lsl = usl = target = None
    if use_specs:
        c1, c2, c3 = st.columns(3)
        with c1: lsl = st.number_input("LSL / 下规格限", value=0.0, format="%.6f")
        with c2: usl = st.number_input("USL / 上规格限", value=1.0, format="%.6f")
        with c3: target = st.number_input("Target / 目标值", value=(lsl + usl) / 2 if usl > lsl else 0.0, format="%.6f")

    manual_limits = None
    if chart_type in ["I-MR", "Xbar-R"]:
        if st.checkbox("Use manual CL/UCL/LCL for main chart / 手动输入主图 CL/UCL/LCL", value=False):
            c1, c2, c3 = st.columns(3)
            with c1: cl_val = st.number_input("Manual CL", value=0.0, format="%.6f")
            with c2: ucl_val = st.number_input("Manual UCL", value=1.0, format="%.6f")
            with c3: lcl_val = st.number_input("Manual LCL", value=-1.0, format="%.6f")
            manual_limits = {"cl": cl_val, "ucl": ucl_val, "lcl": lcl_val}

    try:
        if chart_type == "I-MR":
            measurement_col = st.selectbox("Measurement column / 测量列", num_cols)
            order_col = st.selectbox("Optional order/time column / 可选顺序或时间列", ["None / 无"] + cols)
            order_col = None if order_col == "None / 无" else order_col
            if st.button("Run SPC / 运行SPC"):
                summary, details, values_for_capability = imr_analysis(df, measurement_col, order_col, manual_limits, ruleset)
                save_show_spc(summary, details, values_for_capability, max_points, lsl, usl, target)

        elif chart_type == "Xbar-R":
            subgroup_mode = st.radio("Subgroup mode / 子组模式", ["Existing subgroup column / 使用已有子组列", "Auto subgroup every N rows / 每N行自动分组"])
            measurement_col = st.selectbox("Measurement column / 测量列", num_cols)
            if subgroup_mode.startswith("Existing"):
                subgroup_col = st.selectbox("Subgroup column / 子组列", cols)
                analysis_df = df
            else:
                order_col = st.selectbox("Optional order column / 可选顺序列", ["None / 无"] + cols)
                order_col = None if order_col == "None / 无" else order_col
                auto_n = st.slider("Auto subgroup size / 自动子组样本量", 2, 10, 5)
                analysis_df = auto_subgroup_dataframe(df, measurement_col, auto_n, order_col)
                subgroup_col = "Auto_Subgroup"
                st.caption(f"Complete auto subgroups / 完整自动子组数: {analysis_df[subgroup_col].nunique() if not analysis_df.empty else 0}")
            if st.button("Run SPC / 运行SPC"):
                summary, details, values_for_capability = xbar_r_analysis(analysis_df, subgroup_col, measurement_col, manual_limits, ruleset)
                save_show_spc(summary, details, values_for_capability, max_points, lsl, usl, target)

        elif chart_type == "p Chart":
            defect_col = st.selectbox("Defect count column / 不良数列", num_cols)
            sample_col = st.selectbox("Sample size column / 样本量列", num_cols)
            if st.button("Run SPC / 运行SPC"):
                summary, details, values_for_capability = p_chart_analysis(df, defect_col, sample_col)
                save_show_spc(summary, details, values_for_capability, max_points)
        elif chart_type == "np Chart":
            defect_col = st.selectbox("Defect count column / 不良数列", num_cols)
            sample_col = st.selectbox("Sample size column / 样本量列", num_cols)
            if st.button("Run SPC / 运行SPC"):
                summary, details, values_for_capability = np_chart_analysis(df, defect_col, sample_col)
                save_show_spc(summary, details, values_for_capability, max_points)
        elif chart_type == "c Chart":
            defect_col = st.selectbox("Defect count column / 缺陷数列", num_cols)
            if st.button("Run SPC / 运行SPC"):
                summary, details, values_for_capability = c_chart_analysis(df, defect_col)
                save_show_spc(summary, details, values_for_capability, max_points)
        elif chart_type == "u Chart":
            defect_col = st.selectbox("Defect count column / 缺陷数列", num_cols)
            unit_col = st.selectbox("Unit/opportunity column / 单位或机会数列", num_cols)
            if st.button("Run SPC / 运行SPC"):
                summary, details, values_for_capability = u_chart_analysis(df, defect_col, unit_col)
                save_show_spc(summary, details, values_for_capability, max_points)
    except Exception as exc:
        st.error(f"SPC analysis failed / SPC 分析失败: {exc}")


def save_show_spc(summary, details, values_for_capability, max_points=1000, lsl=None, usl=None, target=None):
    st.session_state.spc_summary = summary
    st.session_state.spc_details = details
    cap_df = None

    if lsl is not None and usl is not None and usl > lsl:
        cap_df = pd.DataFrame([capability_metrics(values_for_capability, lsl, usl, target)])
        st.session_state.spc_capability = cap_df
    else:
        st.session_state.spc_capability = None

    charts = {}
    st.subheader("SPC Dashboard / SPC 仪表盘")
    row = summary.iloc[0]
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Chart / 控制图", row["Chart Type / 控制图类型"])
    c2.metric("Points / 点数", int(row["Points / 点数"]))
    c3.metric("Rule 1 / 超限点", int(row["Rule 1 Count / 超限点数"]))
    c4.metric("All Signals / 总信号", int(row["Total SPC Signals / SPC信号总数"]))

    if int(row["Total SPC Signals / SPC信号总数"]) == 0:
        st.success("No SPC signals detected by basic rules. / 基础规则未发现SPC异常信号。")
    else:
        st.warning("SPC signals detected. Please investigate special causes. / 发现SPC异常信号，建议调查特殊原因。")

    st.dataframe(summary, use_container_width=True)

    if cap_df is not None:
        st.subheader("Capability within SPC / SPC中的过程能力")
        c1, c2, c3, c4 = st.columns(4)
        cap_row = cap_df.iloc[0]
        c1.metric("Cp", f"{cap_row['Cp']:.3f}" if not pd.isna(cap_row["Cp"]) else "NA")
        c2.metric("Cpk", f"{cap_row['Cpk']:.3f}" if not pd.isna(cap_row["Cpk"]) else "NA")
        c3.metric("Pp", f"{cap_row['Pp']:.3f}" if not pd.isna(cap_row["Pp"]) else "NA")
        c4.metric("Ppk", f"{cap_row['Ppk']:.3f}" if not pd.isna(cap_row["Ppk"]) else "NA")
        st.dataframe(cap_df, use_container_width=True)

    for name, table in details.items():
        st.subheader(name)
        st.dataframe(table.head(5000), use_container_width=True)
        if "I Chart" in name:
            value_col = "Individual / 单值"
        elif "MR Chart" in name:
            value_col = "Moving Range / 移动极差"
        elif "Xbar Chart" in name:
            value_col = "Xbar / 子组均值"
        elif "R Chart" in name:
            value_col = "Range / 极差"
        elif "p Chart" in name:
            value_col = "p / 不良率"
        elif "np Chart" in name:
            value_col = "Defects / 不良数"
        elif "c Chart" in name:
            value_col = "Defects / 缺陷数"
        elif "u Chart" in name:
            value_col = "u / 单位缺陷数"
        else:
            value_col = table.columns[1]

        fig = draw_control_chart(table, value_col, "CL", "UCL", "LCL", name, max_points=max_points, lsl=lsl, usl=usl, target=target)
        if lsl is not None and usl is not None and value_col in ["Individual / 单值", "Xbar / 子组均值"]:
            ax = fig.axes[0]
            ax.axhline(lsl, linewidth=1.2, linestyle=":", label="LSL")
            ax.axhline(usl, linewidth=1.2, linestyle=":", label="USL")
            if target is not None:
                ax.axhline(target, linewidth=1.2, linestyle=":", label="Target")
            ax.legend()
        st.pyplot(fig)
        charts[f"spc_{safe_name(name)}.png"] = fig_to_png_bytes(fig)
        plt.close(fig)

    st.session_state.spc_charts = charts


# ============================================================
# MSA Gage R&R
# ============================================================

def msa_judgement(grr_pct, ndc_reported):
    if pd.isna(grr_pct):
        grr_text = "Not Available / 不适用"
    elif grr_pct <= 10:
        grr_text = "Acceptable / 可接受"
    elif grr_pct <= 30:
        grr_text = "Marginal / 勉强可接受"
    else:
        grr_text = "Not Acceptable / 不可接受"

    if pd.isna(ndc_reported):
        ndc_text = "Not Available / 不适用"
    elif ndc_reported >= 5:
        ndc_text = f"{int(ndc_reported)} - Resolution acceptable / 分辨力基本可接受"
    else:
        ndc_text = f"{int(ndc_reported)} - Resolution not enough / 分辨力不足"

    return grr_text, ndc_text


def auto_convert_msa_wide(df, part_col):
    rows = []
    for _, row in df.iterrows():
        part = row[part_col]
        counters = {}
        for col in df.columns:
            if col == part_col:
                continue
            value = pd.to_numeric(row[col], errors="coerce")
            if pd.isna(value):
                continue
            base = str(col)
            if "." in base and base.split(".")[-1].isdigit():
                operator = ".".join(base.split(".")[:-1])
            else:
                operator = base
            counters[operator] = counters.get(operator, 0) + 1
            rows.append({
                "Part": part,
                "Operator": operator,
                "Trial": counters[operator],
                "Measurement": float(value),
            })
    return pd.DataFrame(rows)


def run_msa_crossed_anova(df, part_col, operator_col, trial_col, measurement_col, tolerance=None):
    data = df[[part_col, operator_col, trial_col, measurement_col]].copy()
    data = data.rename(columns={part_col: "Part", operator_col: "Operator", trial_col: "Trial", measurement_col: "Measurement"})
    data["Measurement"] = safe_numeric(data["Measurement"])
    data = data.dropna(subset=["Part", "Operator", "Trial", "Measurement"])

    p = data["Part"].nunique()
    o = data["Operator"].nunique()
    r = data["Trial"].nunique()
    n_total = len(data)

    if p < 2 or o < 2 or r < 2:
        raise ValueError("MSA requires at least 2 parts, 2 operators and 2 trials. / MSA 至少需要2个零件、2个检验员、2次重复。")

    balance_counts = data.groupby(["Part", "Operator"]).size()
    balanced = balance_counts.nunique() == 1
    r_effective = int(balance_counts.mode().iloc[0]) if not balance_counts.empty else r

    grand = float(data["Measurement"].mean())
    part_mean = data.groupby("Part")["Measurement"].mean()
    op_mean = data.groupby("Operator")["Measurement"].mean()
    po_mean = data.groupby(["Part", "Operator"])["Measurement"].mean()

    ss_part = o * r_effective * float(((part_mean - grand) ** 2).sum())
    ss_operator = p * r_effective * float(((op_mean - grand) ** 2).sum())

    ss_po = 0.0
    for (part, op), mean_po in po_mean.items():
        ss_po += (mean_po - part_mean.loc[part] - op_mean.loc[op] + grand) ** 2
    ss_po *= r_effective

    ss_repeat = 0.0
    for _, row in data.iterrows():
        ss_repeat += (row["Measurement"] - po_mean.loc[(row["Part"], row["Operator"])]) ** 2

    df_part = p - 1
    df_operator = o - 1
    df_po = (p - 1) * (o - 1)
    df_repeat = max(n_total - p * o, 1)
    df_total = max(n_total - 1, 1)

    ms_part = safe_div(ss_part, df_part)
    ms_operator = safe_div(ss_operator, df_operator)
    ms_po = safe_div(ss_po, df_po)
    ms_repeat = safe_div(ss_repeat, df_repeat)

    f_part = safe_div(ms_part, ms_po)
    f_operator = safe_div(ms_operator, ms_po)
    f_po = safe_div(ms_po, ms_repeat)

    p_part = f_dist.sf(f_part, df_part, df_po) if not pd.isna(f_part) else np.nan
    p_operator = f_dist.sf(f_operator, df_operator, df_po) if not pd.isna(f_operator) else np.nan
    p_po = f_dist.sf(f_po, df_po, df_repeat) if not pd.isna(f_po) else np.nan

    anova = pd.DataFrame({
        "Source / 来源": ["Part / 零件", "Operator / 检验员", "Part*Operator / 交互作用", "Repeatability / 重复性", "Total / 合计"],
        "DF": [df_part, df_operator, df_po, df_repeat, df_total],
        "SS": [ss_part, ss_operator, ss_po, ss_repeat, ss_part + ss_operator + ss_po + ss_repeat],
        "MS": [ms_part, ms_operator, ms_po, ms_repeat, np.nan],
        "F": [f_part, f_operator, f_po, np.nan, np.nan],
        "P-value": [p_part, p_operator, p_po, np.nan, np.nan],
    })

    ev_var = max(ms_repeat, 0)
    po_var = max((ms_po - ms_repeat) / r_effective, 0) if not pd.isna(ms_po) else 0
    op_var = max((ms_operator - ms_po) / (p * r_effective), 0) if not pd.isna(ms_operator) and not pd.isna(ms_po) else 0
    av_var = op_var + po_var
    grr_var = ev_var + av_var
    part_var = max((ms_part - ms_po) / (o * r_effective), 0) if not pd.isna(ms_part) and not pd.isna(ms_po) else 0
    total_var = grr_var + part_var

    ev_sd = math.sqrt(ev_var)
    av_sd = math.sqrt(av_var)
    grr_sd = math.sqrt(grr_var)
    pv_sd = math.sqrt(part_var)
    tv_sd = math.sqrt(total_var)

    components = [
        ("Total Gage R&R / 总量具R&R", grr_var, grr_sd),
        ("Repeatability / 重复性 EV", ev_var, ev_sd),
        ("Reproducibility / 再现性 AV", av_var, av_sd),
        ("Operator / 检验员", op_var, math.sqrt(op_var)),
        ("Part*Operator / 交互作用", po_var, math.sqrt(po_var)),
        ("Part-To-Part / 零件间", part_var, pv_sd),
        ("Total Variation / 总变差", total_var, tv_sd),
    ]

    rows = []
    for comp, var, sd in components:
        sv = 6 * sd
        rows.append({
            "Component / 组成": comp,
            "Variance Component / 方差分量": var,
            "StdDev / 标准差": sd,
            "Study Var (6*SD) / 研究变差": sv,
            "%Contribution / %贡献": safe_div(var, total_var) * 100,
            "%Study Var / %研究变差": safe_div(sv, 6 * tv_sd) * 100,
            "%Tolerance / %公差": safe_div(sv, tolerance) * 100 if tolerance and tolerance > 0 else np.nan,
        })

    variance = pd.DataFrame(rows)
    grr_pct = variance.loc[variance["Component / 组成"] == "Total Gage R&R / 总量具R&R", "%Study Var / %研究变差"].iloc[0]

    ndc_raw = safe_div(1.41 * pv_sd, grr_sd)
    if pd.isna(ndc_raw):
        ndc_floor = np.nan
        ndc_reported = np.nan
    else:
        ndc_floor = math.floor(ndc_raw)
        ndc_reported = max(1, ndc_floor)

    grr_text, ndc_text = msa_judgement(grr_pct, ndc_reported)

    conclusion = pd.DataFrame([{
        "Parts / 零件数": p,
        "Operators / 检验员数": o,
        "Trials / 重复次数": r_effective,
        "Balanced Data / 平衡数据": "Yes / 是" if balanced else "No / 否",
        "%GRR": grr_pct,
        "NDC Raw / 原始ndc": ndc_raw,
        "NDC Floor / 取整ndc": ndc_floor,
        "NDC Reported / 显示ndc": ndc_reported,
        "GRR Judgement / GRR 判断": grr_text,
        "ndc Judgement / ndc 判断": ndc_text,
        "Conclusion EN / 英文结论": f"%GRR is {grr_pct:.2f}%. Measurement system judgement: {grr_text}. Reported ndc: {ndc_reported}.",
        "Conclusion CN / 中文结论": f"%GRR 为 {grr_pct:.2f}%。测量系统判断：{grr_text}。显示 ndc：{ndc_reported}。",
    }])
    return anova, variance, conclusion, data


def make_msa_component_chart(variance):
    plot_df = variance[variance["Component / 组成"].isin(["Total Gage R&R / 总量具R&R", "Repeatability / 重复性 EV", "Reproducibility / 再现性 AV", "Part-To-Part / 零件间"])].copy()
    plot_df["Short"] = ["Total Gage R&R", "Repeatability", "Reproducibility", "Part-To-Part"]
    fig, ax = plt.subplots(figsize=(9, 4.8))
    ax.bar(plot_df["Short"], plot_df["%Study Var / %研究变差"])
    ax.axhline(10, linestyle="--", linewidth=1, label="10%")
    ax.axhline(30, linestyle="--", linewidth=1, label="30%")
    ax.set_title("Components of Variation")
    ax.set_ylabel("% Study Variation")
    ax.set_ylim(0, max(105, float(plot_df["%Study Var / %研究变差"].max()) * 1.15))
    ax.grid(axis="y", alpha=0.3)
    ax.legend()
    return fig


def make_boxplot_by_group(data, group_col, title):
    groups, tick_labels = [], []
    for label, grp in data.groupby(group_col):
        vals = grp["Measurement"].dropna().values
        if len(vals):
            groups.append(vals)
            tick_labels.append(str(label))
    fig, ax = plt.subplots(figsize=(10, 4.8))
    if groups:
        try:
            ax.boxplot(groups, tick_labels=tick_labels, showmeans=True)
        except TypeError:
            ax.boxplot(groups, labels=tick_labels, showmeans=True)
    ax.set_title(title)
    ax.set_ylabel("Measurement")
    ax.tick_params(axis="x", rotation=30)
    ax.grid(axis="y", alpha=0.3)
    return fig


def make_interaction_plot(data):
    pivot = data.groupby(["Part", "Operator"])["Measurement"].mean().unstack("Operator")
    fig, ax = plt.subplots(figsize=(11, 5))
    x = np.arange(1, len(pivot.index) + 1)
    for op in pivot.columns:
        ax.plot(x, pivot[op].values, marker="o", linewidth=1.4, label=str(op))
    ax.set_title("Part * Operator Interaction")
    ax.set_xlabel("Part")
    ax.set_ylabel("Mean Measurement")
    ax.set_xticks(x)
    ax.set_xticklabels([str(v) for v in pivot.index], rotation=30)
    ax.grid(alpha=0.3)
    ax.legend(title="Operator")
    return fig


def make_range_by_operator_chart(data):
    range_df = data.groupby(["Operator", "Part"])["Measurement"].agg(lambda x: x.max() - x.min()).reset_index()
    fig, ax = plt.subplots(figsize=(11, 5))
    for op, grp in range_df.groupby("Operator"):
        ax.plot(np.arange(1, len(grp) + 1), grp["Measurement"].values, marker="o", linewidth=1.4, label=str(op))
    ax.set_title("Range by Operator")
    ax.set_xlabel("Part order")
    ax.set_ylabel("Range")
    ax.grid(alpha=0.3)
    ax.legend(title="Operator")
    return fig



def make_gage_run_chart(data):
    d = data.sort_values(["Part", "Operator", "Trial"]).copy()
    d["RunOrder"] = np.arange(1, len(d) + 1)
    fig, ax = plt.subplots(figsize=(12, 5))
    for op, grp in d.groupby("Operator"):
        ax.plot(grp["RunOrder"], grp["Measurement"], marker="o", linewidth=1.2, label=str(op))
    ax.set_title("Gage Run Chart")
    ax.set_xlabel("Run order")
    ax.set_ylabel("Measurement")
    ax.grid(alpha=0.3)
    ax.legend(title="Operator")
    return fig

def render_msa_page():
    st.header("Page 4: MSA Gage R&R / 计量型 MSA")
    if not render_current_data_status():
        return

    df = st.session_state.current_df
    use_wide = st.checkbox("My MSA data is wide format / 我的MSA数据是宽表格式", value=False)

    if use_wide:
        part_col = st.selectbox("Part column in wide table / 宽表中的零件列", list(df.columns))
        preview = auto_convert_msa_wide(df, part_col)
        st.caption("Auto-converted preview / 自动转换预览")
        st.dataframe(preview.head(50), use_container_width=True)
        analysis_df = preview
        part_col, operator_col, trial_col, measurement_col = "Part", "Operator", "Trial", "Measurement"
    else:
        analysis_df = df
        cols = list(df.columns)
        num_cols = numeric_columns(df)
        part_col = st.selectbox("Part column / 零件列", cols)
        operator_col = st.selectbox("Operator/Appraiser column / 检验员列", cols)
        trial_col = st.selectbox("Trial column / 重复次数列", cols)
        measurement_col = st.selectbox("Measurement column / 测量值列", num_cols if num_cols else cols)

    st.subheader("Tolerance / 公差")
    use_tol = st.checkbox("Use LSL/USL for %Tolerance / 使用LSL/USL计算%公差", value=False)
    tolerance = None
    if use_tol:
        c1, c2 = st.columns(2)
        with c1:
            lsl = st.number_input("LSL", value=0.0, format="%.6f")
        with c2:
            usl = st.number_input("USL", value=1.0, format="%.6f")
        if usl > lsl:
            tolerance = usl - lsl
            st.info(f"Tolerance width / 公差宽度: {tolerance:.6f}")

    if st.button("Run MSA Gage R&R / 运行MSA"):
        try:
            anova, variance, conclusion, clean_data = run_msa_crossed_anova(
                analysis_df, part_col, operator_col, trial_col, measurement_col, tolerance=tolerance
            )
            st.session_state.msa_anova = anova
            st.session_state.msa_variance = variance
            st.session_state.msa_conclusion = conclusion
            st.session_state.msa_cleaned = clean_data

            row = conclusion.iloc[0]
            c1, c2, c3, c4 = st.columns(4)
            c1.metric("%GRR", f"{row['%GRR']:.2f}%")
            c2.metric("NDC Reported", f"{int(row['NDC Reported / 显示ndc']) if not pd.isna(row['NDC Reported / 显示ndc']) else 'NA'}")
            c3.metric("NDC Raw", f"{row['NDC Raw / 原始ndc']:.3f}" if not pd.isna(row["NDC Raw / 原始ndc"]) else "NA")
            c4.metric("Judgement", row["GRR Judgement / GRR 判断"])

            if row["%GRR"] > 30:
                st.error("%GRR > 30%. Measurement system is not acceptable. / %GRR > 30%，测量系统不可接受。")
            elif row["%GRR"] > 10:
                st.warning("10% < %GRR <= 30%. Measurement system is marginal. / 测量系统勉强可接受。")
            else:
                st.success("%GRR <= 10%. Measurement system is acceptable. / 测量系统可接受。")

            if row["NDC Reported / 显示ndc"] < 5:
                st.warning("ndc < 5. Resolution is not enough. / ndc < 5，分辨力不足。")

            st.subheader("Minitab-style MSA Report / Minitab风格MSA报告")
            st.subheader("ANOVA Table / 方差分析表")
            st.dataframe(anova, use_container_width=True)
            st.subheader("Variance Components / 方差组成")
            st.dataframe(variance, use_container_width=True)
            st.subheader("Conclusion / 结论")
            st.dataframe(conclusion, use_container_width=True)

            tabs = st.tabs(["Components", "By Part", "By Operator", "Interaction", "Range", "Gage Run"])
            charts = {}
            with tabs[0]:
                fig = make_msa_component_chart(variance)
                st.pyplot(fig)
                charts["msa_components.png"] = fig_to_png_bytes(fig)
            with tabs[1]:
                fig = make_boxplot_by_group(clean_data, "Part", "Measurement by Part")
                st.pyplot(fig)
                charts["msa_by_part.png"] = fig_to_png_bytes(fig)
            with tabs[2]:
                fig = make_boxplot_by_group(clean_data, "Operator", "Measurement by Operator")
                st.pyplot(fig)
                charts["msa_by_operator.png"] = fig_to_png_bytes(fig)
            with tabs[3]:
                fig = make_interaction_plot(clean_data)
                st.pyplot(fig)
                charts["msa_interaction.png"] = fig_to_png_bytes(fig)
            with tabs[4]:
                fig = make_range_by_operator_chart(clean_data)
                st.pyplot(fig)
                charts["msa_range.png"] = fig_to_png_bytes(fig)
            with tabs[5]:
                fig = make_gage_run_chart(clean_data)
                st.pyplot(fig)
                charts["msa_gage_run.png"] = fig_to_png_bytes(fig)

            st.session_state.msa_charts = charts
        except Exception as exc:
            st.error(f"MSA failed / MSA失败: {exc}")


# ============================================================
# Attribute Agreement / Kappa
# ============================================================

def cohen_kappa(a, b):
    s = pd.DataFrame({"a": a, "b": b}).dropna()
    if s.empty:
        return np.nan, np.nan, np.nan
    categories = sorted(set(s["a"].astype(str)).union(set(s["b"].astype(str))))
    n = len(s)
    po = (s["a"].astype(str) == s["b"].astype(str)).mean()
    pe = 0.0
    for c in categories:
        pe += (s["a"].astype(str).eq(c).mean()) * (s["b"].astype(str).eq(c).mean())
    k = safe_div(po - pe, 1 - pe)
    return float(k), float(po), float(pe)


def kappa_grade(k):
    if pd.isna(k):
        return "NA"
    if k >= 0.90:
        return "Excellent / 优秀"
    if k >= 0.75:
        return "Good / 良好"
    if k >= 0.40:
        return "Moderate / 一般"
    return "Poor / 较差"


def mode_value(x):
    vals = [str(v) for v in x.dropna().tolist()]
    if not vals:
        return np.nan
    return Counter(vals).most_common(1)[0][0]



def fleiss_kappa_from_counts(counts):
    counts = np.asarray(counts, dtype=float)
    if counts.ndim != 2 or counts.shape[0] < 2:
        return np.nan
    n_i = counts.sum(axis=1)
    if np.any(n_i <= 1):
        return np.nan
    p_j = counts.sum(axis=0) / counts.sum()
    P_i = (np.sum(counts * counts, axis=1) - n_i) / (n_i * (n_i - 1))
    return safe_div(P_i.mean() - np.sum(p_j * p_j), 1 - np.sum(p_j * p_j))


def kendall_w_from_matrix(matrix):
    arr = np.asarray(matrix, dtype=float)
    if arr.ndim != 2:
        return np.nan
    n, m = arr.shape
    if n < 2 or m < 2:
        return np.nan
    ranks = np.apply_along_axis(lambda x: stats.rankdata(x), 0, arr)
    R = ranks.sum(axis=1)
    S = np.sum((R - R.mean()) ** 2)
    return safe_div(12 * S, m * m * (n**3 - n))

def render_kappa_page():
    st.header("Page 5: Attribute Kappa / 计数型 Kappa")
    if not render_current_data_status():
        return

    df = st.session_state.current_df
    cols = list(df.columns)

    part_col = st.selectbox("Sample/Part column / 样本或零件列", cols)
    appraiser_col = st.selectbox("Appraiser/Inspector column / 检验员列", cols)
    trial_col = st.selectbox("Trial column / 重复次数列", ["None / 无"] + cols)
    rating_col = st.selectbox("Rating/Result column / 判定结果列", cols)
    standard_col = st.selectbox("Reference/Standard column / 标准答案列", ["None / 无"] + cols)

    if st.button("Run Kappa / 运行Kappa"):
        try:
            data = df[[part_col, appraiser_col, rating_col] + ([] if trial_col == "None / 无" else [trial_col]) + ([] if standard_col == "None / 无" else [standard_col])].copy()
            data = data.rename(columns={part_col: "Sample", appraiser_col: "Appraiser", rating_col: "Rating"})
            if trial_col != "None / 无":
                data = data.rename(columns={trial_col: "Trial"})
            else:
                data["Trial"] = 1
            if standard_col != "None / 无":
                data = data.rename(columns={standard_col: "Standard"})
            data["Rating"] = data["Rating"].astype(str)
            st.session_state.kappa_cleaned = data

            vs_rows = []
            if "Standard" in data.columns:
                for app, grp in data.groupby("Appraiser"):
                    k, po, pe = cohen_kappa(grp["Rating"], grp["Standard"].astype(str))
                    vs_rows.append({
                        "Appraiser / 检验员": app,
                        "Kappa vs Standard / 与标准Kappa": k,
                        "Observed Agreement / 观察一致率": po,
                        "Expected Agreement / 期望一致率": pe,
                        "Grade / 等级": kappa_grade(k),
                    })
            vs_df = pd.DataFrame(vs_rows)

            # Pairwise appraiser kappa using majority result by sample
            majority = data.groupby(["Sample", "Appraiser"])["Rating"].agg(mode_value).reset_index()
            pair_rows = []
            apps = sorted(majority["Appraiser"].unique())
            for a, b in combinations(apps, 2):
                pa = majority[majority["Appraiser"] == a][["Sample", "Rating"]].rename(columns={"Rating": "A"})
                pb = majority[majority["Appraiser"] == b][["Sample", "Rating"]].rename(columns={"Rating": "B"})
                merged = pa.merge(pb, on="Sample", how="inner")
                k, po, pe = cohen_kappa(merged["A"], merged["B"])
                pair_rows.append({
                    "Appraiser A / 检验员A": a,
                    "Appraiser B / 检验员B": b,
                    "Pairwise Kappa / 两两Kappa": k,
                    "Observed Agreement / 观察一致率": po,
                    "Grade / 等级": kappa_grade(k),
                })
            pair_df = pd.DataFrame(pair_rows)

            # Repeatability by appraiser: same rating across trials for each sample
            rep_rows = []
            if data["Trial"].nunique() >= 2:
                for app, grp in data.groupby("Appraiser"):
                    stable = []
                    for sample, sg in grp.groupby("Sample"):
                        stable.append(sg["Rating"].nunique() == 1)
                    repeatability = np.mean(stable) if stable else np.nan
                    rep_rows.append({
                        "Appraiser / 检验员": app,
                        "Repeatability / 重复一致率": repeatability,
                        "Stable Samples / 稳定样本数": int(np.sum(stable)) if stable else 0,
                        "Total Samples / 总样本数": len(stable),
                    })
            rep_df = pd.DataFrame(rep_rows)

            # Multi-rater overall agreement: Fleiss Kappa and Kendall W.
            cats = sorted(data["Rating"].astype(str).unique())
            sample_counts = []
            for sample, grp in majority.groupby("Sample"):
                sample_counts.append([grp["Rating"].astype(str).eq(c).sum() for c in cats])
            fleiss = fleiss_kappa_from_counts(sample_counts) if sample_counts else np.nan

            code_map = {c: i + 1 for i, c in enumerate(cats)}
            pivot = majority.copy()
            pivot["Code"] = pivot["Rating"].astype(str).map(code_map)
            mat = pivot.pivot(index="Sample", columns="Appraiser", values="Code").dropna()
            kendall_w = kendall_w_from_matrix(mat.values) if not mat.empty else np.nan

            multi_df = pd.DataFrame([{
                "Fleiss Kappa / 多检验员Fleiss Kappa": fleiss,
                "Fleiss Grade / Fleiss等级": kappa_grade(fleiss),
                "Kendall W / Kendall协调系数": kendall_w,
                "Kendall Note / Kendall备注": "Approximate for ordered categories / 对有序分类近似适用",
                "Categories / 分类": ", ".join(cats),
            }])

            avg_vs = vs_df["Kappa vs Standard / 与标准Kappa"].mean() if not vs_df.empty else np.nan
            avg_pair = pair_df["Pairwise Kappa / 两两Kappa"].mean() if not pair_df.empty else np.nan
            avg_rep = rep_df["Repeatability / 重复一致率"].mean() if not rep_df.empty else np.nan
            summary = pd.DataFrame([{
                "Samples / 样本数": data["Sample"].nunique(),
                "Appraisers / 检验员数": data["Appraiser"].nunique(),
                "Trials / 次数": data["Trial"].nunique(),
                "Avg Kappa vs Standard / 平均对标准Kappa": avg_vs,
                "Avg Pairwise Kappa / 平均两两Kappa": avg_pair,
                "Fleiss Kappa / Fleiss Kappa": fleiss,
                "Kendall W / Kendall W": kendall_w,
                "Avg Repeatability / 平均重复一致率": avg_rep,
                "Overall Judgement / 总体判断": kappa_grade(avg_vs if not pd.isna(avg_vs) else (fleiss if not pd.isna(fleiss) else avg_pair)),
            }])

            st.session_state.kappa_summary = summary
            st.session_state.kappa_vs_standard = vs_df
            st.session_state.kappa_pairwise = pair_df
            st.session_state.kappa_repeatability = rep_df
            st.session_state.kappa_multirater = multi_df

            c1, c2, c3, c4 = st.columns(4)
            c1.metric("Samples", int(summary.iloc[0]["Samples / 样本数"]))
            c2.metric("Appraisers", int(summary.iloc[0]["Appraisers / 检验员数"]))
            c3.metric("Fleiss Kappa", f"{fleiss:.3f}" if not pd.isna(fleiss) else "NA")
            c4.metric("Judgement", summary.iloc[0]["Overall Judgement / 总体判断"])

            st.subheader("Summary / 汇总")
            st.dataframe(summary, use_container_width=True)
            st.subheader("Multi-rater Agreement / 多检验员综合一致性")
            st.dataframe(multi_df, use_container_width=True)
            if not vs_df.empty:
                st.subheader("Kappa vs Standard / 与标准一致性")
                st.dataframe(vs_df, use_container_width=True)
            st.subheader("Pairwise Kappa / 检验员两两一致性")
            st.dataframe(pair_df, use_container_width=True)
            if not rep_df.empty:
                st.subheader("Repeatability / 重复一致性")
                st.dataframe(rep_df, use_container_width=True)

            charts = {}
            if not vs_df.empty:
                fig, ax = plt.subplots(figsize=(8, 4.6))
                ax.bar(vs_df["Appraiser / 检验员"].astype(str), vs_df["Kappa vs Standard / 与标准Kappa"])
                ax.axhline(0.75, linestyle="--", linewidth=1, label="0.75")
                ax.axhline(0.90, linestyle="--", linewidth=1, label="0.90")
                ax.set_title("Kappa vs Standard")
                ax.set_ylabel("Kappa")
                ax.grid(axis="y", alpha=0.3)
                ax.legend()
                st.pyplot(fig)
                charts["kappa_vs_standard.png"] = fig_to_png_bytes(fig)
                plt.close(fig)
            st.session_state.kappa_charts = charts

        except Exception as exc:
            st.error(f"Kappa analysis failed / Kappa分析失败: {exc}")


# ============================================================
# Pages
# ============================================================

def render_home():
    st.header("Home / 首页")
    st.markdown(
        """
This V3 app combines strengthened QC analysis workflows in one Streamlit tool:

这个工具把 4 类 QC / 质量工程分析合并在一起：

1. **Capability CPK / 过程能力**：Cp, Cpk, Pp, Ppk, normality test, non-normal capability, distribution fitting, Box-Cox, histogram, box plot, Q-Q plot  
2. **SPC / 控制图**：I-MR, Xbar-R, p, np, c, u charts, Nelson rules, Western Electric rules, auto subgroup, manual CL/UCL/LCL, optional LSL/USL  
3. **MSA Gage R&R / 计量型 MSA**：ANOVA GRR, EV, AV, PV, TV, %GRR, ndc, Minitab-style charts  
4. **Attribute Kappa / 计数型 Kappa**：appraiser vs standard, pairwise kappa, Fleiss Kappa, Kendall W, repeatability  

Recommended workflow / 推荐流程：

Upload data → choose analysis page → select columns → run → check dashboard → download report.
        """
    )


def render_upload_page():
    st.header("Page 1: Upload Data / 上传数据")
    uploaded = st.file_uploader("Upload Excel or CSV / 上传 Excel 或 CSV", type=["xlsx", "xls", "csv"])

    if uploaded is not None:
        try:
            sheets = read_uploaded_file(uploaded)
            st.session_state.sheets = sheets
            st.session_state.raw_file_name = uploaded.name
            st.success("File uploaded successfully. / 文件上传成功。")
        except Exception as exc:
            st.error(f"Failed to read file / 文件读取失败: {exc}")
            return

    if st.session_state.sheets:
        sheet_names = list(st.session_state.sheets.keys())
        selected = st.selectbox("Select Sheet / 选择工作表", sheet_names)
        df = st.session_state.sheets[selected].copy()
        st.session_state.current_df = df
        st.session_state.current_sheet = selected

        st.write(f"Rows / 行数: {df.shape[0]}, Columns / 列数: {df.shape[1]}")
        st.dataframe(df.head(100), use_container_width=True)

        profile = pd.DataFrame({
            "Column / 列": df.columns,
            "Dtype / 类型": [str(df[c].dtype) for c in df.columns],
            "Non-null / 非空": [df[c].notna().sum() for c in df.columns],
            "Numeric-valid / 可转数值": [safe_numeric(df[c]).notna().sum() for c in df.columns],
        })
        st.subheader("Column Profile / 列信息")
        st.dataframe(profile, use_container_width=True)


def render_dashboard_page():
    st.header("Dashboard / 综合仪表盘")
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Capability", "Done" if st.session_state.capability_result is not None else "No")
    c2.metric("SPC", "Done" if st.session_state.spc_summary is not None else "No")
    c3.metric("MSA GRR", "Done" if st.session_state.msa_conclusion is not None else "No")
    c4.metric("Kappa", "Done" if st.session_state.kappa_summary is not None else "No")

    if st.session_state.capability_result is not None:
        st.subheader("Capability Summary / 过程能力摘要")
        st.dataframe(st.session_state.capability_result, use_container_width=True)
    if st.session_state.spc_summary is not None:
        st.subheader("SPC Summary / SPC摘要")
        st.dataframe(st.session_state.spc_summary, use_container_width=True)
    if st.session_state.msa_conclusion is not None:
        st.subheader("MSA Summary / MSA摘要")
        st.dataframe(st.session_state.msa_conclusion, use_container_width=True)
    if st.session_state.kappa_summary is not None:
        st.subheader("Kappa Summary / Kappa摘要")
        st.dataframe(st.session_state.kappa_summary, use_container_width=True)


def render_download_page():
    st.header("Download Reports / 下载报告")

    sheets = {
        "Raw Data": st.session_state.current_df,
        "Capability Results": st.session_state.capability_result,
        "Capability Normality": st.session_state.capability_normality,
        "Capability Non-normal": st.session_state.capability_nonnormal,
        "SPC Summary": st.session_state.spc_summary,
        "SPC Capability": st.session_state.spc_capability,
        "MSA Cleaned": st.session_state.msa_cleaned,
        "MSA ANOVA": st.session_state.msa_anova,
        "MSA Variance": st.session_state.msa_variance,
        "MSA Conclusion": st.session_state.msa_conclusion,
        "Kappa Cleaned": st.session_state.kappa_cleaned,
        "Kappa Summary": st.session_state.kappa_summary,
        "Kappa Multi-rater": st.session_state.kappa_multirater,
        "Kappa Vs Standard": st.session_state.kappa_vs_standard,
        "Kappa Pairwise": st.session_state.kappa_pairwise,
        "Kappa Repeatability": st.session_state.kappa_repeatability,
    }
    if st.session_state.spc_details:
        for name, df in st.session_state.spc_details.items():
            sheets[f"SPC {name}"] = df

    all_charts = {}
    all_charts.update({f"capability/{k}": v for k, v in st.session_state.capability_charts.items()})
    all_charts.update({f"spc/{k}": v for k, v in st.session_state.spc_charts.items()})
    all_charts.update({f"msa/{k}": v for k, v in st.session_state.msa_charts.items()})
    all_charts.update({f"kappa/{k}": v for k, v in st.session_state.kappa_charts.items()})

    st.download_button(
        "Download Combined Excel Report with Embedded Charts / 下载带内嵌图表的综合Excel报告",
        data=excel_bytes(sheets, all_charts),
        file_name="qc_quality_master_report_v4.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

    if all_charts:
        st.download_button(
            "Download All Charts ZIP / 下载全部图表ZIP",
            data=charts_zip_bytes(all_charts),
            file_name="qc_quality_master_charts_v4.zip",
            mime="application/zip",
        )
    else:
        st.info("No charts generated yet. / 暂无已生成图表。")


def render_templates_page():
    st.header("Data Templates / 数据模板")
    st.markdown("Use these template structures for your data. / 可参考以下数据格式。")

    cpk = pd.DataFrame({"Sample": range(1, 11), "Length": [10.01, 10.04, 9.99, 10.03, 10.02, 10.05, 9.98, 10.01, 10.03, 10.00]})
    spc = pd.DataFrame({"Order": range(1, 11), "Measurement": [10.01, 10.04, 9.99, 10.03, 10.02, 10.05, 9.98, 10.01, 10.03, 10.00], "Subgroup_5": [1,1,1,1,1,2,2,2,2,2]})
    msa = pd.DataFrame({
        "Part": ["P1","P1","P1","P1","P2","P2","P2","P2"],
        "Operator": ["A","A","B","B","A","A","B","B"],
        "Trial": [1,2,1,2,1,2,1,2],
        "Measurement": [10.01,10.02,10.03,10.01,10.40,10.38,10.42,10.41],
    })
    kappa = pd.DataFrame({
        "Sample": ["S1","S1","S2","S2","S3","S3"],
        "Appraiser": ["A","B","A","B","A","B"],
        "Trial": [1,1,1,1,1,1],
        "Rating": ["Pass","Pass","Fail","Fail","Pass","Fail"],
        "Standard": ["Pass","Pass","Fail","Fail","Pass","Pass"],
    })

    tabs = st.tabs(["CPK", "SPC", "MSA GRR", "Kappa"])
    for tab, data, name in zip(tabs, [cpk, spc, msa, kappa], ["cpk_template.csv", "spc_template.csv", "msa_grr_template.csv", "kappa_template.csv"]):
        with tab:
            st.dataframe(data, use_container_width=True)
            st.download_button(f"Download {name}", data=data.to_csv(index=False).encode("utf-8-sig"), file_name=name, mime="text/csv")


def main():
    init_state()
    st.title(APP_TITLE)
    st.caption(APP_SUBTITLE)

    with st.sidebar:
        st.header("Navigation / 页面")
        page = st.radio("Go to / 跳转", PAGES)
        st.markdown("---")
        if st.session_state.current_df is not None:
            st.caption(f"Active: {st.session_state.current_sheet}")
            st.caption(f"{st.session_state.current_df.shape[0]} rows × {st.session_state.current_df.shape[1]} cols")
        else:
            st.caption("Please upload data first. / 请先上传数据。")

    if page == PAGES[0]:
        render_home()
    elif page == PAGES[1]:
        render_upload_page()
    elif page == PAGES[2]:
        render_capability_page()
    elif page == PAGES[3]:
        render_spc_page()
    elif page == PAGES[4]:
        render_msa_page()
    elif page == PAGES[5]:
        render_kappa_page()
    elif page == PAGES[6]:
        render_dashboard_page()
    elif page == PAGES[7]:
        render_download_page()
    elif page == PAGES[8]:
        render_templates_page()


if __name__ == "__main__":
    main()
