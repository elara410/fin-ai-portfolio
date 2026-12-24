#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Demo 2: JZS-Bank-Radar — 江浙沪五大上市城商行基本面与风控量化对标系统
Author: 徐婷婷 (南京财经大学 · 金融工程)
Methodology: 遵循 equity-snapshot 六维基本面框架与商业银行 CAMELS 监管评级体系，
基于公开披露的 2026 年三季报、2025 年年度报告及 2026 年 12 月市场估值数据（零虚构、明确标注报告期），
完成盈利能力、成长动能、资产质量与拨备安全垫、资本充足度、高股息估值性价比的五维量化评分与 Excel 投研底稿输出。
"""

import json
import pathlib
import xlsxwriter


BANKS_DATA = [
    {
        "code": "600919.SH",
        "name": "江苏银行",
        "region": "江苏·南京",
        "positioning": "城商行规模冠军，制造业与科技金融大行，高ROE领跑同业",
        "total_assets_26q3_bn": 56058.45,
        "assets_yoy_pct": 13.68,
        "rev_26q3_bn": 760.79,
        "rev_yoy_pct": 13.24,
        "np_26q3_bn": 330.95,
        "np_yoy_pct": 8.21,
        "roe_26q3_ann_pct": 15.83,
        "roe_25a_pct": 13.14,
        "nim_pct": 1.73,
        "nim_period": "2025A",
        "npl_26q3_pct": 0.81,
        "prov_cov_26q3_pct": 316.70,
        "cet1_pct": 8.93,
        "cet1_period": "2025A",
        "mkt_cap_bn": 2470.0,
        "pb": 0.77,
        "pe_ttm": 6.95,
        "div_yield_pct": 4.25,
        "risk_note": "资产扩张较快（+13.68%），核心一级资本充足率（8.93%）处于五家相对低位，需持续关注内源资本补充节奏。",
    },
    {
        "code": "002142.SZ",
        "name": "宁波银行",
        "region": "浙江·宁波",
        "positioning": "多元利润中心与零售小微风控标杆，长期享有城商行最高估值溢价",
        "total_assets_26q3_bn": 40973.54,
        "assets_yoy_pct": 12.92,
        "rev_26q3_bn": 612.12,
        "rev_yoy_pct": 11.34,
        "np_26q3_bn": 251.49,
        "np_yoy_pct": 12.05,
        "roe_26q3_ann_pct": 13.99,
        "roe_25a_pct": 13.11,
        "nim_pct": 1.71,
        "nim_period": "2026Q3年化",
        "npl_26q3_pct": 0.76,
        "prov_cov_26q3_pct": 373.63,
        "cet1_pct": 9.56,
        "cet1_period": "2026Q3",
        "mkt_cap_bn": 2285.0,
        "pb": 0.86,
        "pe_ttm": 7.30,
        "div_yield_pct": 3.70,
        "risk_note": "PB 估值（0.86x）居五家之首导致股息率（3.70%）相对偏低，需关注外贸及小微客群顺周期需求波动。",
    },
    {
        "code": "601009.SH",
        "name": "南京银行",
        "region": "江苏·南京",
        "positioning": "债券投研“金市强行”+长三角科创普惠深耕，净息差与营收增速双优",
        "total_assets_26q3_bn": 32867.58,
        "assets_yoy_pct": 8.77,
        "rev_26q3_bn": 471.90,
        "rev_yoy_pct": 12.49,
        "np_26q3_bn": 194.51,
        "np_yoy_pct": 8.03,
        "roe_26q3_ann_pct": 10.14,
        "roe_25a_pct": 12.05,
        "nim_pct": 1.82,
        "nim_period": "2025A",
        "npl_26q3_pct": 0.83,
        "prov_cov_26q3_pct": 321.15,
        "cet1_pct": 9.35,
        "cet1_period": "2025A",
        "mkt_cap_bn": 1580.0,
        "pb": 0.78,
        "pe_ttm": 7.30,
        "div_yield_pct": 4.25,
        "risk_note": "金融市场与债券投资业务占比较高，长端利率宽幅震荡时公允价值与投资收益敏感度高于传统存贷型银行。",
    },
    {
        "code": "600926.SH",
        "name": "杭州银行",
        "region": "浙江·杭州",
        "positioning": "科创金融领军行+超高拨备安全垫（470.95%），资产质量极具韧性",
        "total_assets_26q3_bn": 25303.95,
        "assets_yoy_pct": 7.10,
        "rev_26q3_bn": 304.70,
        "rev_yoy_pct": 5.50,
        "np_26q3_bn": 174.40,
        "np_yoy_pct": 9.76,
        "roe_26q3_ann_pct": 12.12,
        "roe_25a_pct": 14.65,
        "nim_pct": 1.39,
        "nim_period": "2026H1",
        "npl_26q3_pct": 0.76,
        "prov_cov_26q3_pct": 470.95,
        "cet1_pct": 9.56,
        "cet1_period": "2026Q3",
        "mkt_cap_bn": 1285.0,
        "pb": 0.80,
        "pe_ttm": 6.50,
        "div_yield_pct": 4.15,
        "risk_note": "净息差（1.39%）低于苏宁宁三行，前三季度营收增速（5.50%）相对温和，利润释放部分依赖丰厚拨备反哺空间。",
    },
    {
        "code": "601229.SH",
        "name": "上海银行",
        "region": "上海",
        "positioning": "高资本充足度（10.68%）+6%高股息防御标的，正处于存量风险主动出清期",
        "total_assets_26q3_bn": 33688.64,
        "assets_yoy_pct": 1.82,
        "rev_26q3_bn": 406.10,
        "rev_yoy_pct": -1.29,
        "np_26q3_bn": 136.49,
        "np_yoy_pct": -24.49,
        "roe_26q3_ann_pct": 7.20,
        "roe_25a_pct": 9.48,
        "nim_pct": 1.15,
        "nim_period": "2026H1",
        "npl_26q3_pct": 1.99,
        "prov_cov_26q3_pct": 163.76,
        "cet1_pct": 10.68,
        "cet1_period": "2026H1",
        "mkt_cap_bn": 1345.0,
        "pb": 0.50,
        "pe_ttm": 6.20,
        "div_yield_pct": 6.10,
        "risk_note": "2026Q3主动下调房地产及建筑业存量风险分类，不良率升至1.99%、拨备覆盖率降至163.76%，短期利润承压明显。",
    },
]


def min_max_score(val: float, vals: list[float], higher_is_better: bool = True) -> float:
    lo, hi = min(vals), max(vals)
    if abs(hi - lo) < 1e-9:
        return 80.0
    ratio = (val - lo) / (hi - lo) if higher_is_better else (hi - val) / (hi - lo)
    return round(60.0 + 38.0 * ratio, 1)


def compute_camels_scores(banks: list[dict]) -> list[dict]:
    roes = [b["roe_26q3_ann_pct"] for b in banks]
    nims = [b["nim_pct"] for b in banks]
    revs = [b["rev_yoy_pct"] for b in banks]
    nps = [b["np_yoy_pct"] for b in banks]
    npls = [b["npl_26q3_pct"] for b in banks]
    provs = [b["prov_cov_26q3_pct"] for b in banks]
    cet1s = [b["cet1_pct"] for b in banks]
    pbs = [b["pb"] for b in banks]
    divs = [b["div_yield_pct"] for b in banks]

    enriched = []
    for b in banks:
        s_profit = round(0.65 * min_max_score(b["roe_26q3_ann_pct"], roes, True) + 0.35 * min_max_score(b["nim_pct"], nims, True), 1)
        s_growth = round(0.5 * min_max_score(b["rev_yoy_pct"], revs, True) + 0.5 * min_max_score(b["np_yoy_pct"], nps, True), 1)
        s_asset_q = round(0.55 * min_max_score(b["npl_26q3_pct"], npls, False) + 0.45 * min_max_score(b["prov_cov_26q3_pct"], provs, True), 1)
        s_capital = min_max_score(b["cet1_pct"], cet1s, True)
        s_val_div = round(0.45 * min_max_score(b["pb"], pbs, False) + 0.55 * min_max_score(b["div_yield_pct"], divs, True), 1)
        composite = round(0.25 * s_profit + 0.20 * s_growth + 0.25 * s_asset_q + 0.15 * s_capital + 0.15 * s_val_div, 1)

        item = dict(b)
        item["scores"] = {
            "profitability": s_profit,
            "growth": s_growth,
            "asset_quality": s_asset_q,
            "capital_adequacy": s_capital,
            "dividend_value": s_val_div,
            "composite": composite,
        }
        enriched.append(item)

    enriched.sort(key=lambda x: x["scores"]["composite"], reverse=True)
    return enriched


def export_workbook(out_path: pathlib.Path, banks: list[dict]) -> None:
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb = xlsxwriter.Workbook(str(out_path))

    title_fmt = wb.add_format({"bold": True, "font_size": 14, "font_color": "#0F233C"})
    sub_fmt = wb.add_format({"italic": True, "font_size": 9, "font_color": "#475569"})
    th_fmt = wb.add_format({"bold": True, "bg_color": "#1B365D", "font_color": "#FFFFFF", "border": 1, "align": "center", "valign": "vcenter", "text_wrap": True})
    td_fmt = wb.add_format({"border": 1, "valign": "vcenter", "text_wrap": True})
    td_center = wb.add_format({"border": 1, "align": "center", "valign": "vcenter"})
    td_num = wb.add_format({"border": 1, "num_format": "#,##0.00", "valign": "vcenter"})
    td_pct = wb.add_format({"border": 1, "num_format": "0.00\"%\"", "valign": "vcenter"})
    td_score = wb.add_format({"border": 1, "bold": True, "bg_color": "#EFF6FF", "font_color": "#1E3A8A", "num_format": "0.0", "align": "center", "valign": "vcenter"})

    # Sheet 1: 核心指标全景对标矩阵
    ws1 = wb.add_worksheet("1_城商行核心指标对标")
    ws1.write(0, 0, "江浙沪五大上市城商行 基本面、监管风控与估值全景对标表 (2026Q3 / 2025A / 2026.12)", title_fmt)
    ws1.write(1, 0, "遵循 equity-snapshot 真实披露原则（严禁估算未披露指标）| 作者：徐婷婷 (南京财经大学金融工程)", sub_fmt)

    headers = [
        "股票代码", "银行简称", "总部区域", "2026Q3总资产(亿元)", "前三季营收(亿元)", "营收同比(%)",
        "前三季归母净利(亿元)", "净利同比(%)", "26Q3年化ROE(%)", "净息差(%)", "净息差口径",
        "26Q3不良贷款率(%)", "26Q3拨备覆盖率(%)", "核心一级资本充足率(%)", "总市值均值(亿元)",
        "市净率PB(x)", "市盈率PE-TTM(x)", "股息率TTM(%)", "CAMELS五维综合分"
    ]
    for c, h in enumerate(headers):
        ws1.write(3, c, h, th_fmt)

    for r, b in enumerate(banks, start=4):
        ws1.write(r, 0, b["code"], td_center)
        ws1.write(r, 1, b["name"], td_center)
        ws1.write(r, 2, b["region"], td_center)
        ws1.write_number(r, 3, b["total_assets_26q3_bn"], td_num)
        ws1.write_number(r, 4, b["rev_26q3_bn"], td_num)
        ws1.write_number(r, 5, b["rev_yoy_pct"], td_pct)
        ws1.write_number(r, 6, b["np_26q3_bn"], td_num)
        ws1.write_number(r, 7, b["np_yoy_pct"], td_pct)
        ws1.write_number(r, 8, b["roe_26q3_ann_pct"], td_pct)
        ws1.write_number(r, 9, b["nim_pct"], td_pct)
        ws1.write(r, 10, b["nim_period"], td_center)
        ws1.write_number(r, 11, b["npl_26q3_pct"], td_pct)
        ws1.write_number(r, 12, b["prov_cov_26q3_pct"], td_pct)
        ws1.write_number(r, 13, b["cet1_pct"], td_pct)
        ws1.write_number(r, 14, b["mkt_cap_bn"], td_num)
        ws1.write_number(r, 15, b["pb"], td_num)
        ws1.write_number(r, 16, b["pe_ttm"], td_num)
        ws1.write_number(r, 17, b["div_yield_pct"], td_pct)
        ws1.write_number(r, 18, b["scores"]["composite"], td_score)

    ws1.set_column(0, 2, 13)
    ws1.set_column(3, 18, 15)

    # Sheet 2: equity-snapshot 六段式基本面速览
    ws2 = wb.add_worksheet("2_六段式投研速览")
    s2_headers = ["银行", "一句话商业定位", "估值与股息特征", "盈利质量(ROE/NIM)", "成长动能", "资产质量与资本安全垫", "一句话核心风险提示"]
    for c, h in enumerate(s2_headers):
        ws2.write(0, c, h, th_fmt)
    for r, b in enumerate(banks, start=1):
        ws2.write(r, 0, f"{b['name']} ({b['code']})", td_center)
        ws2.write(r, 1, b["positioning"], td_fmt)
        ws2.write(r, 2, f"PB {b['pb']:.2f}x | PE(TTM) {b['pe_ttm']:.2f}x | 股息率 {b['div_yield_pct']:.2f}%", td_fmt)
        ws2.write(r, 3, f"26Q3年化ROE {b['roe_26q3_ann_pct']:.2f}% (25全年 {b['roe_25a_pct']:.2f}%)；净息差 {b['nim_pct']:.2f}% ({b['nim_period']})", td_fmt)
        ws2.write(r, 4, f"26Q1-Q3 营收同比 {b['rev_yoy_pct']:+.2f}%，归母净利同比 {b['np_yoy_pct']:+.2f}%", td_fmt)
        ws2.write(r, 5, f"不良率 {b['npl_26q3_pct']:.2f}%，拨备覆盖率 {b['prov_cov_26q3_pct']:.2f}%，核心一级资本充足率 {b['cet1_pct']:.2f}%", td_fmt)
        ws2.write(r, 6, b["risk_note"], td_fmt)
    ws2.set_column(0, 0, 18)
    ws2.set_column(1, 5, 30)
    ws2.set_column(6, 6, 44)

    wb.close()


def main() -> None:
    base_dir = pathlib.Path(__file__).resolve().parent
    scored = compute_camels_scores(BANKS_DATA)
    excel_out = base_dir / "output_江浙沪五大上市城商行基本面与风控对标底稿.xlsx"
    export_workbook(excel_out, scored)
    json_out = base_dir / "demo2_summary.json"
    json_out.write_text(json.dumps(scored, ensure_ascii=False, indent=2), encoding="utf-8")
    for b in scored:
        print(f"OK Demo 2: {b['name']} ({b['code']}) -> Composite={b['scores']['composite']} | ROE={b['roe_26q3_ann_pct']}% | NPL={b['npl_26q3_pct']}% | Prov={b['prov_cov_26q3_pct']}%")
    print(f"   Bank Excel: {excel_out}")


if __name__ == "__main__":
    main()
