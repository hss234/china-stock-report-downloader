"""
Step 4: 批量下载招股书 + 近三年年报 + 近一年季度报 PDF
====================================================
数据源：东方财富个股公告接口 → PDF CDN (pdf.dfcfw.com)
输入：chem_stock_list.xlsx（股票代码、股票名称两列）
输出目录结构：
  F:\采购AI\供应商知识库\
    ├── 招股书\{股票代码}_{股票名称}/
    ├── 年报\{股票代码}_{股票名称}/
    └── 季度报\{股票代码}_{股票名称}/

用法：
    python step4_download_all.py                  # 全量运行
    python step4_download_all.py --stocks 000420,600309  # 测试
    python step4_download_all.py --limit 5        # 只跑前5家
"""

import os
import re
import time
import argparse
import requests
import pandas as pd
from tqdm import tqdm
from datetime import datetime

# ──────────────────────────────────────────────
# 配置
# ──────────────────────────────────────────────
STOCK_LIST_FILE = r"C:\Users\huangshanshan\WorkBuddy\2026-06-02-20-28-39\chem_stock_list.xlsx"
BASE_DIR = r"F:\采购AI\供应商知识库"

# 年报：近3年（2023、2024、2025）
ANNUAL_BEGIN = "2023-01-01"
# 季度报：近1年
QUARTERLY_BEGIN = "2025-01-01"

RETRY_TIMES = 3
RETRY_DELAY = 3
REQUEST_INTERVAL = 0.8

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                  "Chrome/124.0.0.0 Safari/537.36",
    "Referer": "https://data.eastmoney.com/",
    "Accept": "application/json, text/plain, */*",
}

# 报告类型关键词
ANNUAL_KEYWORDS   = ["年度报告全文"]
QUARTERLY_KEYWORDS = ["一季度报告全文", "半年度报告全文", "三季度报告全文"]
IPO_KEYWORDS       = ["招股说明书", "招股书"]

TYPE_LABEL = {
    "年度报告全文":  "年报",
    "半年度报告全文": "半年报",
    "一季度报告全文": "一季报",
    "三季度报告全文": "三季报",
}

# ──────────────────────────────────────────────
# 工具函数
# ──────────────────────────────────────────────

def safe_filename(name: str) -> str:
    return re.sub(r'[\\/:*?"<>|]', "_", str(name)).strip()

def pad_code(code: str) -> str:
    """股票代码补零到6位"""
    code = str(code).strip()
    if code.endswith(".0"):
        code = code[:-2]
    return code.zfill(6)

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

def fetch_announcements(stock_code: str, begin_date: str, end_date: str) -> pd.DataFrame:
    import akshare as ak
    try:
        df = ak.stock_individual_notice_report(
            security=stock_code,
            symbol="财务报告",
            begin_date=begin_date,
            end_date=end_date,
        )
        return df
    except Exception:
        return pd.DataFrame()

def fetch_all_announcements(stock_code: str) -> pd.DataFrame:
    """获取全部公告（用于找招股书）"""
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
        return pd.DataFrame()

def load_stock_list(file_path: str) -> list:
    df = pd.read_excel(file_path)
    # 找代码列
    code_col = None
    for col in df.columns:
        c = str(col).lower()
        if any(kw in c for kw in ["代码", "code"]):
            code_col = col
            break
    if code_col is None:
        code_col = df.columns[0]
    # 找名称列
    name_col = None
    for col in df.columns:
        c = str(col).lower()
        if any(kw in c for kw in ["名称", "name"]) and col != code_col:
            name_col = col
            break
    if name_col is None:
        for col in df.columns:
            if col != code_col:
                name_col = col
                break

    stocks = []
    for _, row in df.iterrows():
        code = pad_code(str(row[code_col]))
        name = str(row[name_col]).strip() if name_col and name_col in df.columns else code
        stocks.append((code, name))
    return stocks

# ──────────────────────────────────────────────
# 核心下载逻辑
# ──────────────────────────────────────────────

def download_ipo(stock_code: str, stock_name: str, result: dict):
    """下载招股书"""
    out_dir = os.path.join(BASE_DIR, "招股书", safe_filename(f"{stock_code}_{stock_name}"))
    os.makedirs(out_dir, exist_ok=True)

    df = fetch_all_announcements(stock_code)
    time.sleep(REQUEST_INTERVAL)

    if df.empty or "公告标题" not in df.columns:
        return

    # 找招股书
    mask = df["公告标题"].str.contains("招股说明书|招股书", na=False)
    # 排除问询函等
    exclude = df["公告标题"].str.contains("问询|回复|补充法律|更正|修订", na=False)
    ipo_df = df[mask & ~exclude]

    for _, row in ipo_df.head(2).iterrows():
        title = str(row.get("公告标题", "招股书"))
        ann_date = str(row.get("公告日期", ""))[:10]
        url = str(row.get("网址", ""))
        infocode = extract_infocode(url)
        if not infocode:
            result["failed"].append(f"[招股书] {title} (无infocode)")
            continue

        raw = title.split(":", 1)[1].strip() if ":" in title else title
        fname = safe_filename(f"[招股书]{ann_date}_{raw[:60]}.pdf")
        spath = os.path.join(out_dir, fname)

        ok = download_pdf(build_pdf_url(infocode), spath)
        if ok:
            tag = "已存在" if os.path.getsize(spath) > 10240 and fname in result.get("_existing", []) else "新增"
            result["downloaded"].append(f"[招股书] {fname}")
        else:
            result["failed"].append(f"[招股书] {fname}")
        time.sleep(REQUEST_INTERVAL)


def download_annual(stock_code: str, stock_name: str, result: dict):
    """下载近三年年报"""
    out_dir = os.path.join(BASE_DIR, "年报", safe_filename(f"{stock_code}_{stock_name}"))
    os.makedirs(out_dir, exist_ok=True)

    end_date = datetime.today().strftime("%Y-%m-%d")
    df = fetch_announcements(stock_code, ANNUAL_BEGIN, end_date)
    time.sleep(REQUEST_INTERVAL)

    if df.empty or "公告类型" not in df.columns:
        return

    annual_df = df[df["公告类型"].isin(ANNUAL_KEYWORDS)]
    for _, row in annual_df.iterrows():
        title = str(row.get("公告标题", "年报"))
        ann_date = str(row.get("公告日期", ""))[:10]
        url = str(row.get("网址", ""))
        infocode = extract_infocode(url)
        if not infocode:
            result["failed"].append(f"[年报] {title} (无infocode)")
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


def download_quarterly(stock_code: str, stock_name: str, result: dict):
    """下载近一年季度报"""
    out_dir = os.path.join(BASE_DIR, "季度报", safe_filename(f"{stock_code}_{stock_name}"))
    os.makedirs(out_dir, exist_ok=True)

    end_date = datetime.today().strftime("%Y-%m-%d")
    df = fetch_announcements(stock_code, QUARTERLY_BEGIN, end_date)
    time.sleep(REQUEST_INTERVAL)

    if df.empty or "公告类型" not in df.columns:
        return

    q_df = df[df["公告类型"].isin(QUARTERLY_KEYWORDS)]
    for _, row in q_df.iterrows():
        title = str(row.get("公告标题", "季度报"))
        ann_date = str(row.get("公告日期", ""))[:10]
        ann_type = str(row.get("公告类型", ""))
        url = str(row.get("网址", ""))
        infocode = extract_infocode(url)
        if not infocode:
            result["failed"].append(f"[季度] {title} (无infocode)")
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


def process_one_stock(stock_code: str, stock_name: str) -> dict:
    result = {"code": stock_code, "name": stock_name,
              "downloaded": [], "skipped": [], "failed": []}

    download_ipo(stock_code, stock_name, result)
    download_annual(stock_code, stock_name, result)
    download_quarterly(stock_code, stock_name, result)

    return result


def save_log(results: list, log_path: str):
    rows = []
    for r in results:
        rows.append({
            "股票代码": r["code"],
            "公司名称": r["name"],
            "新下载数": len(r["downloaded"]),
            "已跳过数": len(r["skipped"]),
            "失败数":   len(r["failed"]),
            "失败文件": "; ".join(r["failed"][:5]),
        })
    pd.DataFrame(rows).to_excel(log_path, index=False)
    print(f"日志已保存: {log_path}")

# ──────────────────────────────────────────────
# 主程序
# ──────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(description="批量下载化工企业 招股书+年报+季度报 PDF")
    parser.add_argument("--stocks", type=str, default="",
                        help="手动指定股票代码，逗号分隔")
    parser.add_argument("--limit", type=int, default=0,
                        help="只处理前N家（0=全部）")
    args = parser.parse_args()

    print("=" * 65)
    print("东方财富 — 化工企业 招股书 + 近三年年报 + 近一年季度报 批量下载")
    print("=" * 65)
    print(f"年报范围: {ANNUAL_BEGIN} ~ 今天")
    print(f"季度范围: {QUARTERLY_BEGIN} ~ 今天")
    print(f"输出根目录: {BASE_DIR}\n")

    if args.stocks:
        stocks = [(pad_code(c), pad_code(c))
                  for c in args.stocks.split(",") if c.strip()]
        print(f"手动指定 {len(stocks)} 只股票")
    elif os.path.exists(STOCK_LIST_FILE):
        stocks = load_stock_list(STOCK_LIST_FILE)
        print(f"从名单加载 {len(stocks)} 家公司")
    else:
        print(f"未找到名单: {STOCK_LIST_FILE}")
        return

    if args.limit > 0:
        stocks = stocks[:args.limit]
        print(f"(调试模式: 只处理前 {args.limit} 家)")

    os.makedirs(BASE_DIR, exist_ok=True)

    all_results = []
    for stock_code, stock_name in tqdm(stocks, desc="整体进度", unit="家"):
        result = process_one_stock(stock_code, stock_name)
        all_results.append(result)

        n = len(result["downloaded"])
        f = len(result["failed"])
        if n or f:
            tqdm.write(f"  {stock_code} {stock_name:<10} 新增 {n} | 失败 {f}")

    total_new  = sum(len(r["downloaded"]) for r in all_results)
    total_fail = sum(len(r["failed"])    for r in all_results)

    print("\n" + "=" * 65)
    print(f"完成！新增: {total_new} | 失败: {total_fail}")

    save_log(all_results, os.path.join(BASE_DIR, "download_log_all.xlsx"))

    if total_fail > 0:
        failed_codes = [r["code"] for r in all_results if r["failed"]]
        print(f"\n失败 {len(failed_codes)} 家，重试命令：")
        print("  python step4_download_all.py --stocks " + ",".join(failed_codes[:30]))

if __name__ == "__main__":
    main()
