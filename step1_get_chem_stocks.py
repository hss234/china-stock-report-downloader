"""
Step 1: 获取 A 股材料/化工相关上市公司名单（修正版）
=====================================================
数据源：申万行业分类（akshare index_component_sw）
覆盖：化学纤维、化学原料、化学制品、橡胶、农化、
      电子化学品、新材料、油漆涂料等细分板块
输出：chem_stock_list.xlsx

用法：
    python step1_get_chem_stocks.py
"""

import akshare as ak
import pandas as pd
import time
import os

# ──────────────────────────────────────────────
# 化工/材料相关的申万二级行业代码（2021版）
# 代码 → 名称
# ──────────────────────────────────────────────
CHEM_INDUSTRIES = {
    "801032": "化学纤维",
    "801033": "化学原料",
    "801034": "化学制品",
    "801036": "橡胶",
    "801037": "塑料",
    "801038": "农化产品",     # 农药/化肥
    "801039": "非金属新材料",
    "801051": "通用设备化工",  # 部分化工设备
    "801086": "电子化学品",
    # 石油石化（如需要可加入）
    # "801962": "油气开采",
    # "801963": "炼化及贸易",
}

OUTPUT_FILE = "chem_stock_list.xlsx"

def get_stocks_by_sw_code(code: str, name: str) -> pd.DataFrame:
    """用申万行业代码获取成分股"""
    try:
        df = ak.index_component_sw(symbol=code)
        if df.empty:
            return pd.DataFrame()
        
        # 统一列名
        cols = df.columns.tolist()
        rename = {}
        for col in cols:
            if "证券代码" in col or col in ("code", "股票代码"):
                rename[col] = "股票代码"
            elif "证券名称" in col or col in ("name", "股票名称"):
                rename[col] = "股票名称"
        df = df.rename(columns=rename)
        df["申万行业代码"] = code
        df["申万行业名称"] = name
        return df
    except Exception as e:
        print(f"  ✗ {code} {name} 失败: {e}")
        return pd.DataFrame()

def enrich_with_basic_info(stock_df: pd.DataFrame) -> pd.DataFrame:
    """补充上市日期、主营等基本信息"""
    print("\n正在获取 A 股基本信息...")
    try:
        info = ak.stock_info_a_code_name()
        # info 列：code, name
        info = info.rename(columns={"code": "股票代码", "name": "股票名称_全"})
        
        # 合并
        if "股票代码" in stock_df.columns:
            # akshare 返回的代码可能无前导零，统一6位
            stock_df["股票代码"] = stock_df["股票代码"].astype(str).str.zfill(6)
            info["股票代码"] = info["股票代码"].astype(str).str.zfill(6)
            stock_df = stock_df.merge(info, on="股票代码", how="left")
    except Exception as e:
        print(f"  获取基本信息失败（跳过）: {e}")
    return stock_df

def main():
    print("=" * 60)
    print("A股材料/化工上市公司名单整理 — 申万行业分类版")
    print("=" * 60)
    print(f"\n目标行业：{len(CHEM_INDUSTRIES)} 个申万二级行业\n")
    
    all_stocks = []
    
    for i, (code, name) in enumerate(CHEM_INDUSTRIES.items()):
        print(f"[{i+1}/{len(CHEM_INDUSTRIES)}] 获取 {code} {name}...", end="", flush=True)
        df = get_stocks_by_sw_code(code, name)
        if not df.empty:
            print(f" {len(df)} 家")
            all_stocks.append(df)
        else:
            print(" 无数据")
        time.sleep(0.8)
    
    if not all_stocks:
        print("\n未获取到任何数据，请检查网络连接")
        return
    
    # 合并
    combined = pd.concat(all_stocks, ignore_index=True)
    
    # 按股票代码去重，合并板块标签
    if "股票代码" in combined.columns:
        combined["股票代码"] = combined["股票代码"].astype(str).str.zfill(6)
        
        # 同一公司可能在多个板块，合并板块信息
        agg_funcs = {}
        for col in combined.columns:
            if col == "股票代码":
                continue
            elif col in ("申万行业代码", "申万行业名称"):
                agg_funcs[col] = lambda x: " | ".join(x.dropna().unique().astype(str))
            else:
                agg_funcs[col] = "first"
        
        result = combined.groupby("股票代码", as_index=False).agg(agg_funcs)
        result = result.sort_values("股票代码").reset_index(drop=True)
    else:
        result = combined.drop_duplicates().reset_index(drop=True)
    
    # 补充基本信息
    result = enrich_with_basic_info(result)
    
    # 选取关键列输出
    key_cols = ["股票代码", "股票名称", "申万行业名称", "申万行业代码"]
    # 加入权重列（如有）
    for col in result.columns:
        if "权重" in col or "weight" in col.lower():
            key_cols.append(col)
    
    out_cols = [c for c in key_cols if c in result.columns]
    extra_cols = [c for c in result.columns if c not in out_cols]
    final_df = result[out_cols + extra_cols]
    
    # 保存
    final_df.to_excel(OUTPUT_FILE, index=False)
    
    print("\n" + "=" * 60)
    print(f"汇总完成！共 {len(final_df)} 家化工/材料相关上市公司")
    print(f"输出文件: {os.path.abspath(OUTPUT_FILE)}")
    
    # 各板块分布
    if "申万行业名称" in final_df.columns:
        print("\n各板块公司数量：")
        from collections import Counter
        counts = Counter()
        for v in final_df["申万行业名称"].dropna():
            for part in str(v).split(" | "):
                counts[part.strip()] += 1
        for k, v in sorted(counts.items(), key=lambda x: -x[1]):
            print(f"  {k:<20} {v:>4} 家")
    
    print(f"\n下一步: 运行 step2_download_reports.py 批量下载年报和招股书")
    print("=" * 60)

if __name__ == "__main__":
    main()
