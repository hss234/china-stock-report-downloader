# A股财报批量下载工具

[![Python](https://img.shields.io/badge/Python-3.9%2B-blue)](https://www.python.org/)
[![Streamlit](https://img.shields.io/badge/Streamlit-1.35%2B-red)](https://streamlit.io/)
[![License](https://img.shields.io/badge/License-MIT-green)](LICENSE)

一键批量下载 A 股上市公司**招股书**、**年报**、**季度报** PDF，基于东方财富数据源，提供可视化 Web 操作界面。

> China A-Share Financial Report Batch Downloader — IPO prospectus, annual reports, quarterly reports in PDF.

---

## 功能特性

| 功能 | 说明 |
|------|------|
| 🌐 Web 前端 | Streamlit 页面，浏览器直接操作 |
| 📋 默认模板 | 预置化工/材料行业 462 家公司名单 |
| 📂 自定义名单 | 支持上传 Excel，自动识别股票代码/名称列 |
| 📊 三种报告 | 招股书、年报（年度报告全文）、季度报（一季报/半年报/三季报） |
| 📅 日期筛选 | 自由设置日期范围，精准获取目标年份报告 |
| ⚡ 断点续传 | 已下载的 PDF 自动跳过，中断可随时重跑 |
| 📁 分类存储 | 按「招股书/年报/季度报」自动分目录 |

---

## 快速开始

### 1. 安装依赖

```bash
pip install -r requirements.txt
```

### 2. 启动前端

```bash
streamlit run app.py
```

浏览器自动打开 http://127.0.0.1:8501

### 3. Windows 用户

双击 `start_app.bat` 一键启动。

---

## 使用流程

```
① 确认公司名单              ② 勾选报告类型             ③ 设置日期范围             ④ 一键下载
┌────────────────┐       ┌──────────────┐         ┌──────────────┐         ┌──────────────┐
│ 默认模板 462 家  │  ──▶  │ ☑ 招股书     │  ──▶   │ 2023-01-01   │  ──▶   │  🚀 开始下载  │
│ 或上传自定义 Excel│       │ ☑ 年报       │         │ 2026-06-30   │         │              │
└────────────────┘       │ ☑ 季度报     │         └──────────────┘         └──────────────┘
                         └──────────────┘
```

---

## 目录结构

```
项目根目录/
├── app.py                     # Streamlit 前端主入口
├── step1_get_chem_stocks.py   # 步骤 1：生成化工企业名单
├── step4_download_all.py      # 步骤 4：命令行批量下载
├── chem_stock_list.xlsx       # 默认公司名单模板
├── start_app.bat              # Windows 一键启动脚本
├── requirements.txt           # Python 依赖
├── .streamlit/
│   └── config.toml            # Streamlit 配置
└── .gitignore
```

---

## 命令行脚本

除了 Web 前端，也提供命令行脚本供自动化调度：

### 生成化工/材料企业名单

```bash
python step1_get_chem_stocks.py
```

输出 `chem_stock_list.xlsx`，覆盖申万化工/材料全板块（化学制品、橡胶、农化、电子化学品等）。

### 批量下载命令行版

```bash
# 全量下载（招股书 + 近三年年报 + 近一年季度报）
python step4_download_all.py

# 测试 2 家
python step4_download_all.py --stocks 600309,002648

# 仅前 10 家（调试用）
python step4_download_all.py --limit 10
```

---

## 输出目录

```
{输出目录}/
├── 招股书/
│   ├── 000420_吉林化纤/[招股书]1996-07-23_招股说明书.pdf
│   └── ...
├── 年报/
│   ├── 600309_万华化学/[年报]2024-03-19_2023年年度报告.pdf
│   └── ...
└── 季度报/
    ├── 000420_吉林化纤/[一季报]2025-04-25_2025年一季度报告.pdf
    └── ...
```

---

## 季度更新

| 报告类型 | 截止披露 | 建议更新 |
|---------|---------|---------|
| 年报 | 次年 4 月 30 日 | 每年 5 月 1 日 |
| 一季报 | 4 月 30 日 | 5 月 1 日 |
| 半年报 | 8 月 31 日 | 9 月 1 日 |
| 三季报 | 10 月 31 日 | 11 月 1 日 |

每次更新只需运行 `python step4_download_all.py`，已有文件自动跳过。

---

## 数据来源

- 东方财富网 (data.eastmoney.com)
- 申万行业分类指数 (SW Index)
- akshare 金融数据接口

---

## License

MIT License
