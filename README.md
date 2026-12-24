# FinTax & Commercial Bank Risk Analytics Suite
### 企业财税自动化勾稽与区域城商行量化风控系统

[![Live Portfolio](https://img.shields.io/badge/Live_Dashboard-GitHub_Pages-1B365D?logo=github)](https://elara410.github.io/fin-ai-portfolio/)
[![Python 3.12](https://img.shields.io/badge/Python-3.12-2563EB?logo=python&logoColor=white)](./src/)
[![Audit Rules](https://img.shields.io/badge/FinTax_Audit-6_Core_Operators-15803D)](./src/fintax_reconcile_agent.py)
[![Banking Model](https://img.shields.io/badge/CAMELS_Model-5_JZS_Listed_Banks-0D9488)](./src/bank_fundamental_radar.py)

> **在线交互看板 (Live Interactive Dashboard)**: **[https://elara410.github.io/fin-ai-portfolio/](https://elara410.github.io/fin-ai-portfolio/)**  
> **Author**: 徐婷婷 (Tingting Xu) · 南京财经大学 金融学院 · 金融工程（2027届本科）  
> **Contact**: `xttdeemail@gmail.com`

---

## 📌 项目简介 (Overview)

本仓库汇集两项面向**企业微观财税内控核查**与**二级市场商业银行基本面风控评价**的数据工程与自动化分析实践，配套可在线交互的 Web 分析看板与 Python 自动化生成的标准多表制 Excel 工作底稿：

1. **Module 01 · `FinTax-Audit-Agent`（财税凭证台账 × 银行流水智能勾稽审计引擎）**
   - **业务背景**：针对税务师事务所及企业财务月末人工逐笔核对增值税发票、记账凭证与银行对账单耗时且易漏检的痛点，构建规则驱动的自动化审计管线。
   - **核心算子**：内置 **电子发票哈希查重**、**专票税率与价税恒等式核验**、**会计“除9法”邻位数字颠倒识别（$\text{round}(100|\Delta|) \equiv 0 \pmod 9$）**、**审批阈值拆单聚类预警**、**缺票对外付款筛查（企业所得税税前扣除风险）** 及 **月末跨期未达账项分离** 6 类审计算子。
   - **自动化交付**：一键编译生成四表制《银行存款余额调节表与财税审计底稿》（[`data/output_fintax_audit_working_paper.xlsx`](./data/output_fintax_audit_working_paper.xlsx)），将测试账期调前 `-¥50,615.00` 账银差额闭环调节配平至 `¥0.00`（真实可用资金 `¥599,656.20`）。

2. **Module 02 · `JZS-Bank-Radar`（江浙沪五大上市城商行 CAMELS 基本面与风控对标系统）**
   - **研究标的**：覆盖长三角核心上市城商行——**江苏银行 (`600919.SH`)、宁波银行 (`002142.SZ`)、南京银行 (`601009.SH`)、杭州银行 (`600926.SH`)、上海银行 (`601229.SH`)**。
   - **指标与模型**：严格基于公开披露之《2026年第三季度报告》《2025年年度报告》及 2026 年 12 月市场估值数据，从 **盈利能力（ROE/NIM）、成长动能（营收/归母净利同比）、资产质量（不良贷款率/拨备覆盖率）、资本充足度（核心一级资本充足率）与分红估值性价比（PB/股息率）** 五个维度进行极性归一化加权评分，并构建卖方经典的 **`ROE × PB` 估值-盈利回归象限图**。
   - **自动化交付**：输出 19 项监管指标全景对标矩阵与六段式投研速览底稿（[`data/output_jzs_banks_camels_benchmark.xlsx`](./data/output_jzs_banks_camels_benchmark.xlsx)）。

---

## 📂 仓库目录结构 (Repository Structure)

```text
├── index.html                                    # GitHub Pages 交互式可视化看板（支持深/浅色终端切换、实时核验沙盒与动态图表）
├── src/
│   ├── fintax_reconcile_agent.py                 # Module 01: 财税凭证与银行流水六规则勾稽及审计底稿生成引擎
│   └── bank_fundamental_radar.py                 # Module 02: 江浙沪城商行 CAMELS 五维量化评分与投研底稿生成脚本
└── data/
    ├── input_voucher_ledger_202508.xlsx          # 模拟企业 2025 年 8 月发票与记账凭证原始台账
    ├── input_bank_statement_202508.xlsx          # 模拟企业 2025 年 8 月对公银行流水单
    ├── output_fintax_audit_working_paper.xlsx    # 自动生成的标准四表制财税审计与余额调节底稿
    └── output_jzs_banks_camels_benchmark.xlsx    # 自动生成的江浙沪五大上市城商行基本面与风控对标底稿
```

---

## 🚀 本地复现运行 (Quick Start)

```bash
pip install xlsxwriter
python src/fintax_reconcile_agent.py
python src/bank_fundamental_radar.py
```
