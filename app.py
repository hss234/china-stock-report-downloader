"""
财报批量下载工具 — Streamlit 前端
======================================
功能：
  - 上传公司名单 Excel（股票代码、股票名称）
  - 选择报告类型：招股书 / 年报 / 季度报（可多选）
  - 设置日期范围
  - 一键执行下载，实时显示进度和日志

启动：
  streamlit run app.py
"""

import os
import re
import time
import requests
import pandas as pd
import streamlit as st
from datetime import datetime, date
from pathlib import Path

# ──────────────────────────────────────────────
# 配置
# ──────────────────────────────────────────────
BASE_DIR = r"F:\采购AI\供应商知识库"
RETRY_TIMES = 3
RETRY_DELAY = 3
REQUEST_INTERVAL = 0.8

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                  "Chrome/124.0.0.0 Safari/537.36",
    "Referer": "https://data.eastmoney.com/",
    "Accept": "application/json, text/plain, */*",
}

TYPE_LABEL = {
    "年度报告全文": "年报",
    "半年度报告全文": "半年报",
    "一季度报告全文": "一季报",
    "三季度报告全文": "三季报",
}

DEFAULT_TEMPLATE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "chem_stock_list.xlsx")

# ──────────────────────────────────────────────
# 工具函数（复用 step4 逻辑）
# ──────────────────────────────────────────────

def pad_code(code: str) -> str:
    code = str(code).strip()
    if code.endswith(".0"):
        code = code[:-2]
    return code.zfill(6)

def safe_filename(name: str) -> str:
    return re.sub(r'[\\/:*?"<>|]', "_", str(name)).strip()

def extract_infocode(url: str) -> str:
    m = re.search(r'(AN\d{18,20})', url)
    return m.group(1) if m else ""

def build_pdf_url(infocode: str) -> str:
    return f"https://pdf.dfcfw.com/pdf/H2_{infocode}_1.pdf"

def download_pdf(url: str, save_path: str) -> bool:
    if os.path.exists(save_path) and os.path.getsize(save_path) > 10240:
        return True
    for attempt in range(RETRY_TIMES):
        try:
            r = requests.get(url, headers=HEADERS, stream=True, timeout=60)
            r.raise_for_status()
            ct = r.headers.get("Content-Type", "")
            if "pdf" not in ct.lower() and "octet" not in ct.lower():
                return False
            os.makedirs(os.path.dirname(save_path), exist_ok=True)
            with open(save_path, "wb") as f:
                for chunk in r.iter_content(chunk_size=65536):
                    if chunk:
                        f.write(chunk)
            if os.path.getsize(save_path) > 10240:
                return True
            else:
                if os.path.exists(save_path):
                    os.remove(save_path)
        except Exception:
            if attempt < RETRY_TIMES - 1:
                time.sleep(RETRY_DELAY)
    return False

@st.cache_resource(show_spinner="正在连接东方财富接口...")
def get_announcements(stock_code: str, begin_date: str, end_date: str):
    import akshare as ak
    try:
        df = ak.stock_individual_notice_report(
            security=stock_code,
            symbol="财务报告",
            begin_date=begin_date,
            end_date=end_date,
        )
        return df
    except Exception as e:
        return None

@st.cache_resource(show_spinner="正在获取全部公告...")
def get_all_announcements(stock_code: str):
    import akshare as ak
    try:
        df = ak.stock_individual_notice_report(
            security=stock_code,
            symbol="全部",
            begin_date="2000-01-01",
            end_date=datetime.today().strftime("%Y-%m-%d"),
        )
        return df
    except Exception:
        return None

def load_stock_list(source) -> list:
    """从 Excel 文件或路径加载股票列表"""
    if isinstance(source, str):
        df = pd.read_excel(source)
    else:
        df = pd.read_excel(source)
    # 自动识别列
    code_col = None
    name_col = None
    for col in df.columns:
        c = str(col).lower()
        if any(kw in c for kw in ["代码", "code"]):
            code_col = col
        if any(kw in c for kw in ["名称", "name"]) and col != code_col:
            name_col = col
    if code_col is None:
        code_col = df.columns[0]
    if name_col is None:
        for col in df.columns:
            if col != code_col:
                name_col = col
                break

    stocks = []
    for _, row in df.iterrows():
        code = pad_code(str(row[code_col]))
        name = str(row[name_col]).strip() if name_col else code
        if code and code != "nan":
            stocks.append((code, name))
    return stocks

# ──────────────────────────────────────────────
# 下载核心逻辑
# ──────────────────────────────────────────────

def do_download(stocks: list, report_types: list, begin_date, end_date,
                progress_bar, status_text, log_placeholder):
    """
    stocks: [(code, name), ...]
    report_types: ['ipo', 'annual', 'quarterly']
    """
    results = []
    total = len(stocks)
    log_lines = []

    for idx, (stock_code, stock_name) in enumerate(stocks):
        pct = int((idx / total) * 100)
        progress_bar.progress(pct, text=f"正在处理 {stock_code} {stock_name} ({idx+1}/{total})")
        status_text.text(f"当前：{stock_code} {stock_name}")

        result = {"code": stock_code, "name": stock_name,
                  "downloaded": [], "skipped": [], "failed": []}

        # ── 招股书 ──
        if "ipo" in report_types:
            status_text.text(f"{stock_code} 获取招股书...")
            df_all = get_all_announcements(stock_code)
            time.sleep(REQUEST_INTERVAL)
            if df_all is not None and not df_all.empty and "公告标题" in df_all.columns:
                mask = df_all["公告标题"].str.contains("招股说明书|招股书", na=False)
                exclude = df_all["公告标题"].str.contains("问询|回复|补充法律|更正|修订", na=False)
                ipo_df = df_all[mask & ~exclude]
                out_dir = os.path.join(BASE_DIR, "招股书", safe_filename(f"{stock_code}_{stock_name}"))
                os.makedirs(out_dir, exist_ok=True)
                for _, row in ipo_df.head(2).iterrows():
                    title = str(row.get("公告标题", "招股书"))
                    ann_date = str(row.get("公告日期", ""))[:10]
                    url = str(row.get("网址", ""))
                    infocode = extract_infocode(url)
                    if not infocode:
                        result["failed"].append("[招股书] 无infocode")
                        continue
                    raw = title.split(":", 1)[1].strip() if ":" in title else title
                    fname = safe_filename(f"[招股书]{ann_date}_{raw[:60]}.pdf")
                    spath = os.path.join(out_dir, fname)
                    ok = download_pdf(build_pdf_url(infocode), spath)
                    if ok:
                        result["downloaded"].append(f"[招股书] {fname}")
                    else:
                        result["failed"].append(f"[招股书] {fname}")
                    time.sleep(REQUEST_INTERVAL)

        # ── 年报 ──
        if "annual" in report_types:
            status_text.text(f"{stock_code} 获取年报...")
            end_str = end_date.strftime("%Y-%m-%d") if end_date else datetime.today().strftime("%Y-%m-%d")
            begin_str = begin_date.strftime("%Y-%m-%d") if begin_date else "2023-01-01"
            df = get_announcements(stock_code, begin_str, end_str)
            time.sleep(REQUEST_INTERVAL)
            if df is not None and not df.empty and "公告类型" in df.columns:
                annual_df = df[df["公告类型"] == "年度报告全文"]
                out_dir = os.path.join(BASE_DIR, "年报", safe_filename(f"{stock_code}_{stock_name}"))
                os.makedirs(out_dir, exist_ok=True)
                for _, row in annual_df.iterrows():
                    title = str(row.get("公告标题", "年报"))
                    ann_date = str(row.get("公告日期", ""))[:10]
                    url = str(row.get("网址", ""))
                    infocode = extract_infocode(url)
                    if not infocode:
                        result["failed"].append("[年报] 无infocode")
                        continue
                    raw = title.split(":", 1)[1].strip() if ":" in title else title
                    fname = safe_filename(f"[年报]{ann_date}_{raw[:60]}.pdf")
                    spath = os.path.join(out_dir, fname)
                    ok = download_pdf(build_pdf_url(infocode), spath)
                    if ok:
                        result["downloaded"].append(f"[年报] {fname}")
                    else:
                        result["failed"].append(f"[年报] {fname}")
                    time.sleep(REQUEST_INTERVAL)

        # ── 季度报 ──
        if "quarterly" in report_types:
            status_text.text(f"{stock_code} 获取季度报...")
            end_str = end_date.strftime("%Y-%m-%d") if end_date else datetime.today().strftime("%Y-%m-%d")
            begin_str = begin_date.strftime("%Y-%m-%d") if begin_date else "2025-01-01"
            df = get_announcements(stock_code, begin_str, end_str)
            time.sleep(REQUEST_INTERVAL)
            if df is not None and not df.empty and "公告类型" in df.columns:
                q_types = ["一季度报告全文", "半年度报告全文", "三季度报告全文"]
                q_df = df[df["公告类型"].isin(q_types)]
                out_dir = os.path.join(BASE_DIR, "季度报", safe_filename(f"{stock_code}_{stock_name}"))
                os.makedirs(out_dir, exist_ok=True)
                for _, row in q_df.iterrows():
                    title = str(row.get("公告标题", "季度报"))
                    ann_date = str(row.get("公告日期", ""))[:10]
                    ann_type = str(row.get("公告类型", ""))
                    url = str(row.get("网址", ""))
                    infocode = extract_infocode(url)
                    if not infocode:
                        result["failed"].append(f"[{ann_type}] 无infocode")
                        continue
                    tag = TYPE_LABEL.get(ann_type, ann_type[:4])
                    raw = title.split(":", 1)[1].strip() if ":" in title else title
                    fname = safe_filename(f"[{tag}]{ann_date}_{raw[:60]}.pdf")
                    spath = os.path.join(out_dir, fname)
                    ok = download_pdf(build_pdf_url(infocode), spath)
                    if ok:
                        result["downloaded"].append(f"[{tag}] {fname}")
                    else:
                        result["failed"].append(f"[{tag}] {fname}")
                    time.sleep(REQUEST_INTERVAL)

        results.append(result)
        n = len(result["downloaded"])
        f = len(result["failed"])
        if n or f:
            line = f"  {stock_code} {stock_name}  新增 {n} | 失败 {f}"
            log_lines.append(line)
            log_placeholder.text("\n".join(log_lines[-50:]))  # 只显示最近50行

    progress_bar.progress(100, text="下载完成！")
    status_text.text("全部完成 ✅")

    # 汇总
    total_new  = sum(len(r["downloaded"]) for r in results)
    total_fail = sum(len(r["failed"])    for r in results)
    summary = f"\n{'='*50}\n完成！新增: {total_new} | 失败: {total_fail}\n"
    log_lines.append(summary)
    log_placeholder.text("\n".join(log_lines[-50:]))

    # 保存日志
    log_path = os.path.join(BASE_DIR, f"download_log_{datetime.today().strftime('%Y%m%d_%H%M%S')}.xlsx")
    rows = []
    for r in results:
        rows.append({
            "股票代码": r["code"],
            "公司名称": r["name"],
            "新下载数": len(r["downloaded"]),
            "失败数":   len(r["failed"]),
            "失败明细": "; ".join(r["failed"][:5]),
        })
    pd.DataFrame(rows).to_excel(log_path, index=False)
    st.success(f"日志已保存：{log_path}")

    return results

# ──────────────────────────────────────────────
# Streamlit 页面
# ──────────────────────────────────────────────

def main():
    st.set_page_config(
        page_title="财报批量下载工具",
        page_icon="📊",
        layout="wide",
    )

    # ---- 自定义 CSS ----
    st.markdown("""
    <style>
    .block-container { padding-top: 1.5rem; }
    h1 { color: #1f77b4; }
    .stButton>button {
        background: linear-gradient(90deg, #1f77b4, #17a2b8);
        color: white;
        border: none;
        border-radius: 8px;
        padding: 0.6rem 2rem;
        font-size: 1.1rem;
        font-weight: bold;
    }
    .stButton>button:hover {
        background: linear-gradient(90deg, #1565a0, #138496);
    }
    </style>
    """, unsafe_allow_html=True)

    # ---- 标题 ----
    st.title("📊 上市公司财报批量下载工具")
    st.caption("数据来源：东方财富  |  支持招股书 / 年报 / 季度报 批量下载")

    # ---- 侧边栏 ----
    with st.sidebar:
        st.header("⚙️ 下载设置")

        st.subheader("① 上传公司名单")
        uploaded_file = st.file_uploader(
            "选择 Excel 文件（含股票代码、股票名称列）",
            type=["xlsx", "xls"],
            help="Excel 需包含「股票代码」和「股票名称」两列"
        )

        # 默认模板
        use_default = False
        if not uploaded_file:
            if os.path.exists(DEFAULT_TEMPLATE):
                use_default = st.checkbox(
                    f"📋 使用默认模板（chem_stock_list.xlsx）",
                    value=True,
                    help="项目中预置的化工/材料供应商名单模板"
                )

        if uploaded_file:
            try:
                preview_df = pd.read_excel(uploaded_file)
                st.success(f"已加载 {len(preview_df)} 家公司（自定义文件）")
                st.dataframe(preview_df.head(5), use_container_width=True, hide_index=True)
            except Exception as e:
                st.error(f"读取失败：{e}")
        elif use_default and os.path.exists(DEFAULT_TEMPLATE):
            try:
                preview_df = pd.read_excel(DEFAULT_TEMPLATE)
                st.success(f"已加载 {len(preview_df)} 家公司（默认模板）")
                st.dataframe(preview_df.head(5), use_container_width=True, hide_index=True)
            except Exception as e:
                st.error(f"读取默认模板失败：{e}")
                use_default = False

        st.divider()

        st.subheader("② 选择报告类型")
        cb_ipo       = st.checkbox("📋 招股书",    value=True, help="首次公开发行招股说明书")
        cb_annual    = st.checkbox("📅 年报",      value=True, help="年度报告全文")
        cb_quarterly = st.checkbox("📈 季度报",    value=True, help="一季报 / 半年报 / 三季报")

        st.divider()

        st.subheader("③ 日期范围")
        col1, col2 = st.columns(2)
        with col1:
            date_begin = st.date_input(
                "开始日期",
                value=date(2023, 1, 1),
                min_value=date(2000, 1, 1),
                max_value=date.today(),
            )
        with col2:
            date_end = st.date_input(
                "结束日期",
                value=date.today(),
                min_value=date(2000, 1, 1),
                max_value=date.today(),
            )

        st.divider()

        st.subheader("④ 输出目录")
        output_dir = st.text_input(
            "PDF 保存路径",
            value=BASE_DIR,
            help="PDF 将按类型分目录保存到该路径下"
        )

        st.divider()
        st.caption("ℹ️ 已存在的 PDF 会自动跳过（断点续传）")
        st.caption("⏱️ 预计速度：约 0.8 秒/次请求")

    # ---- 主区域 ----
    data_source = None
    data_label = ""
    if uploaded_file:
        data_source = uploaded_file
        data_label = "自定义文件"
    elif use_default and os.path.exists(DEFAULT_TEMPLATE):
        data_source = DEFAULT_TEMPLATE
        data_label = "默认模板"
    else:
        st.info("👈 请先在左侧上传公司名单 Excel 文件，或勾选「使用默认模板」")
        st.stop()

    # 确认设置
    selected_types = []
    if cb_ipo:       selected_types.append("ipo")
    if cb_annual:    selected_types.append("annual")
    if cb_quarterly: selected_types.append("quarterly")

    if not selected_types:
        st.warning("请至少选择一种报告类型")
        st.stop()

    # 显示设置摘要
    col_a, col_b, col_c = st.columns(3)
    with col_a:
        count = len(pd.read_excel(data_source))
        st.metric("公司数量", count)
    with col_b:
        type_names = {"ipo": "招股书", "annual": "年报", "quarterly": "季度报"}
        st.metric("报告类型", " + ".join([type_names[t] for t in selected_types]))
    with col_c:
        st.metric("日期范围", f"{date_begin} ~ {date_end}")

    st.caption(f"名单来源：{data_label}")

    st.divider()

    # ---- 执行按钮 ----
    if st.button("🚀 一键开始下载", use_container_width=True, type="primary"):
        stocks = load_stock_list(data_source)

        if not stocks:
            st.error("无法解析公司名单，请检查 Excel 格式")
            st.stop()

        st.info(f"即将下载 {len(stocks)} 家公司的报告，预计需要 {len(stocks)*3//4} ~ {len(stocks)*5//4} 分钟...")

        progress_bar   = st.progress(0, text="准备中...")
        status_text    = st.empty()
        log_placeholder = st.empty()

        # 执行下载
        results = do_download(
            stocks, selected_types,
            date_begin, date_end,
            progress_bar, status_text, log_placeholder
        )
        st.balloons()

    # ---- 底部说明 ----
    st.divider()
    with st.expander("📖 使用说明"):
        st.markdown("""
        **Excel 文件格式要求**
        - 必须包含「股票代码」列（支持 420 / 000420 / 600309 等格式）
        - 建议包含「股票名称」列（否则用代码代替）

        **报告类型说明**
        - **招股书**：首次公开发行时的招股说明书（每家通常 1~2 份）
        - **年报**：年度报告全文（每年 1 份，12 月 31 日截止，次年 4 月 30 日前披露）
        - **季度报**：一季度报 / 半年报 / 三季度报（一季报 4 月 30 日前，半年报 8 月 31 日前，三季报 10 月 31 日前）

        **日期范围**
        - 年报建议：2023-01-01 起
        - 季度报建议：2025-01-01 起（2025 年之前的季度报已包含在年报中）

        **断点续传**
        - 已下载的 PDF（>10KB）会自动跳过，可随时中断、重新运行

        **输出目录结构**
        ```
        F:\采购AI\供应商知识库\
        ├── 招股书\\{代码}_{名称}\\*.pdf
        ├── 年报\\{代码}_{名称}\\*.pdf
        └── 季度报\\{代码}_{名称}\\*.pdf
        ```
        """)

if __name__ == "__main__":
    main()
