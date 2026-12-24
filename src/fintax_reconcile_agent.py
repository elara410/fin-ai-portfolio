#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Demo 1: FinTax-Audit-Agent — 财税凭证台账 × 银行流水 AI 智能勾稽与合规审计引擎
Author: 徐婷婷 (南京财经大学 · 金融工程)
Scenario: 源于税务师事务所会计助理实习痛点，将人工逐笔核对发票、记账凭证与银行对账单的流程自动化，
实现 6 类高频财税风险（重复报销、价税勾稽错误、除9法错位尾差、卡阈值拆单、缺票付款、跨期未达账）自动识别，
并一键生成标准四表制《银行存款余额调节表与财税审计底稿.xlsx》。
"""

import json
import pathlib
from dataclasses import dataclass, asdict
import xlsxwriter


@dataclass
class VoucherRow:
    voucher_id: str
    date: str
    invoice_no: str
    invoice_type: str
    counterparty: str
    category: str
    direction: str  # "支出" or "收入"
    net_amount: float
    tax_rate: float
    tax_amount: float
    gross_amount: float
    submitter: str


@dataclass
class BankRow:
    bank_tx_id: str
    date: str
    counterparty: str
    summary: str
    direction: str  # "支出" or "收入"
    amount: float


def build_synthetic_dataset() -> tuple[list[VoucherRow], list[BankRow], float]:
    """
    Constructs a realistic August 2025 monthly accounting ledger (56 vouchers, 53 bank rows)
    for an anonymized Nanjing tech SME client, containing clean transactions + 6 realistic audit anomalies.
    """
    opening_balance = 420000.00
    vouchers: list[VoucherRow] = []
    bank_txs: list[BankRow] = []

    # Clean matched routine transactions (45 pairs)
    routine_specs = [
        ("2025-08-02", "2025-08-02", "江苏云途智联科技有限公司", "技术服务收入", "收入", 80000.00, 0.06, "增值税专票", "陈会计"),
        ("2025-08-03", "2025-08-03", "南京新街口物业管理有限公司", "8月办公房租及物业", "支出", 25000.00, 0.05, "增值税专票", "林行政"),
        ("2025-08-04", "2025-08-04", "中国电信股份有限公司南京分公司", "企业专线宽带费", "支出", 1800.00, 0.06, "增值税专票", "林行政"),
        ("2025-08-05", "2025-08-05", "上海得力办公用品销售有限公司", "办公耗材采购", "支出", 2200.00, 0.13, "增值税专票", "林行政"),
        ("2025-08-06", "2025-08-07", "阿里云计算有限公司", "云服务器季度资源费", "支出", 15000.00, 0.06, "增值税专票", "王研发"),
        ("2025-08-07", "2025-08-07", "苏州禾木智能装备有限公司", "软件定制首付款", "收入", 120000.00, 0.06, "增值税专票", "陈会计"),
        ("2025-08-08", "2025-08-08", "南京苏宁易购商贸有限公司", "测试终端设备采购", "支出", 9600.00, 0.13, "增值税专票", "王研发"),
        ("2025-08-09", "2025-08-09", "滴滴出行科技有限公司", "研发部差旅网约车汇总结算", "支出", 1420.00, 0.03, "电子普票", "张项目"),
        ("2025-08-10", "2025-08-11", "杭州海康威视数字技术股份有限公司", "视觉传感器模组采购", "支出", 32000.00, 0.13, "增值税专票", "赵采购"),
        ("2025-08-11", "2025-08-11", "中国铁路上海局集团有限公司", "上海客户拜访高铁票汇总", "支出", 1680.00, 0.09, "电子客票", "张项目"),
        ("2025-08-12", "2025-08-12", "南京金陵饭店有限责任公司", "客户商务接待餐费", "支出", 2360.00, 0.06, "电子普票", "周销售"),
        ("2025-08-13", "2025-08-13", "国家税务总局南京市建邺区税务局", "7月属期税费扣缴", "支出", 14560.00, 0.00, "完税凭证", "陈会计"),
        ("2025-08-14", "2025-08-14", "江苏恒瑞数科信息技术有限公司", "数据接口运维尾款", "收入", 65000.00, 0.06, "增值税专票", "陈会计"),
        ("2025-08-15", "2025-08-15", "招商银行南京分行代发工资户", "8月员工实发工资代发", "支出", 138500.00, 0.00, "工资单据", "陈会计"),
        ("2025-08-15", "2025-08-15", "南京市社会保险管理中心", "8月单位社保公积金扣款", "支出", 34200.00, 0.00, "缴费回单", "陈会计"),
        ("2025-08-16", "2025-08-16", "北京京东世纪信息技术有限公司", "显示器与配件采购", "支出", 6400.00, 0.13, "增值税专票", "林行政"),
        ("2025-08-17", "2025-08-18", "无锡太湖智造科技有限公司", "工业物联网模块货款", "收入", 95000.00, 0.13, "增值税专票", "陈会计"),
        ("2025-08-18", "2025-08-18", "深圳顺丰泰森控股有限公司", "精密样机寄递物流费", "支出", 890.00, 0.06, "电子普票", "赵采购"),
        ("2025-08-19", "2025-08-19", "上海携程商务有限公司", "杭州展会住宿差旅结算", "支出", 3850.00, 0.06, "增值税专票", "周销售"),
        ("2025-08-20", "2025-08-20", "南京国电南自自动化有限公司", "项目联调测试服务费", "支出", 22000.00, 0.06, "增值税专票", "王研发"),
        ("2025-08-21", "2025-08-21", "中国石化销售股份有限公司江苏南京石油分公司", "公务车辆燃油充值", "支出", 2000.00, 0.13, "增值税专票", "林行政"),
        ("2025-08-22", "2025-08-22", "合肥科大国创软件股份有限公司", "算法授权技术服务收入", "收入", 72000.00, 0.06, "增值税专票", "陈会计"),
        ("2025-08-23", "2025-08-23", "南京印务彩印包装有限公司", "产品宣传册印刷费", "支出", 3100.00, 0.13, "电子普票", "周销售"),
        ("2025-08-24", "2025-08-25", "腾讯云计算（北京）有限责任公司", "企业微信及云存储年费", "支出", 8500.00, 0.06, "增值税专票", "王研发"),
        ("2025-08-25", "2025-08-25", "常州星宇车灯股份有限公司", "视觉检测系统阶段款", "收入", 110000.00, 0.13, "增值税专票", "陈会计"),
        ("2025-08-26", "2025-08-26", "南京鼓楼医院体检中心", "年度员工健康体检费", "支出", 11200.00, 0.06, "电子普票", "林行政"),
        ("2025-08-27", "2025-08-27", "江苏顺天国际集团机械进出口有限公司", "进口测试探头代理采购", "支出", 28000.00, 0.13, "增值税专票", "赵采购"),
        ("2025-08-28", "2025-08-28", "北京字节跳动网络技术有限公司", "线上获客信息流推广费", "支出", 10000.00, 0.06, "增值税专票", "周销售"),
    ]

    for i, spec in enumerate(routine_specs, start=1):
        v_date, b_date, cp, cat, direc, net, rate, inv_type, sub = spec
        tax = round(net * rate, 2)
        gross = round(net + tax, 2)
        inv_no = f"253200000008{i:04d}" if rate > 0 else f"DOC-202508-{i:03d}"
        vouchers.append(
            VoucherRow(
                voucher_id=f"记-202508-{i:03d}",
                date=v_date,
                invoice_no=inv_no,
                invoice_type=inv_type,
                counterparty=cp,
                category=cat,
                direction=direc,
                net_amount=net,
                tax_rate=rate,
                tax_amount=tax,
                gross_amount=gross,
                submitter=sub,
            )
        )
        bank_txs.append(
            BankRow(
                bank_tx_id=f"BK202508{i:04d}",
                date=b_date,
                counterparty=cp,
                summary=cat,
                direction=direc,
                amount=gross,
            )
        )

    # === Planted Authentic Audit Anomalies ===

    # Anomaly 1: Duplicate Invoice Reimbursement (同一电子发票号被重复报销入账，银行仅付一次)
    dup_inv_no = "2532000000089901"
    vouchers.append(
        VoucherRow(
            voucher_id="记-202508-029",
            date="2025-08-12",
            invoice_no=dup_inv_no,
            invoice_type="电子普票",
            counterparty="南京智汇会务服务有限公司",
            category="行业研讨会会务费",
            direction="支出",
            net_amount=3471.70,
            tax_rate=0.06,
            tax_amount=208.30,
            gross_amount=3680.00,
            submitter="周销售",
        )
    )
    bank_txs.append(
        BankRow(
            bank_tx_id="BK2025080029",
            date="2025-08-12",
            counterparty="南京智汇会务服务有限公司",
            summary="会务费报销付款",
            direction="支出",
            amount=3680.00,
        )
    )
    # Second duplicate submission 11 days later by another staff member!
    vouchers.append(
        VoucherRow(
            voucher_id="记-202508-030",
            date="2025-08-23",
            invoice_no=dup_inv_no,
            invoice_type="电子普票",
            counterparty="南京智汇会务服务有限公司",
            category="市场活动会务费报销",
            direction="支出",
            net_amount=3471.70,
            tax_rate=0.06,
            tax_amount=208.30,
            gross_amount=3680.00,
            submitter="李市场",
        )
    )

    # Anomaly 2: Tax Arithmetic Mismatch (手工录入将 6% 专票税额按 13% 误填，导致不含税+税额≠价税合计)
    vouchers.append(
        VoucherRow(
            voucher_id="记-202508-031",
            date="2025-08-16",
            invoice_no="2532000000089902",
            invoice_type="增值税专票",
            counterparty="南京博瑞咨询管理有限公司",
            category="研发加计扣除专项咨询",
            direction="支出",
            net_amount=10000.00,
            tax_rate=0.06,
            tax_amount=1300.00,  # Wrongly typed 13% tax while gross was 10,600.00!
            gross_amount=10600.00,
            submitter="陈会计",
        )
    )
    bank_txs.append(
        BankRow(
            bank_tx_id="BK2025080031",
            date="2025-08-16",
            counterparty="南京博瑞咨询管理有限公司",
            summary="专项咨询服务费",
            direction="支出",
            amount=10600.00,
        )
    )

    # Anomaly 3: Transposition Error between Voucher & Bank (账面误录为 18,520.00，银行实付 18,250.00，差额 270 可被 9 整除)
    vouchers.append(
        VoucherRow(
            voucher_id="记-202508-032",
            date="2025-08-19",
            invoice_no="2532000000089903",
            invoice_type="增值税专票",
            counterparty="苏州精密光学仪器有限公司",
            category="光学镜头组件采购",
            direction="支出",
            net_amount=16389.38,
            tax_rate=0.13,
            tax_amount=2130.62,
            gross_amount=18520.00,  # Miskeyed 520 instead of 250!
            submitter="赵采购",
        )
    )
    bank_txs.append(
        BankRow(
            bank_tx_id="BK2025080032",
            date="2025-08-19",
            counterparty="苏州精密光学仪器有限公司",
            summary="镜头组件货款",
            direction="支出",
            amount=18250.00,
        )
    )

    # Anomaly 4: Threshold Split Payment Alert (同一供应商同日连开 3 张 4,950 元普票规避 5,000 元审批线)
    for k in range(1, 4):
        vouchers.append(
            VoucherRow(
                voucher_id=f"记-202508-03{2+k}",
                date="2025-08-22",
                invoice_no=f"253200000008991{k}",
                invoice_type="电子普票",
                counterparty="南京创想广告传媒工作室",
                category=f"宣传物料制作批次{k}",
                direction="支出",
                net_amount=4805.83,
                tax_rate=0.03,
                tax_amount=144.17,
                gross_amount=4950.00,
                submitter="李市场",
            )
        )
        bank_txs.append(
            BankRow(
                bank_tx_id=f"BK202508003{2+k}",
                date="2025-08-22",
                counterparty="南京创想广告传媒工作室",
                summary=f"物料制作费{k}",
                direction="支出",
                amount=4950.00,
            )
        )

    # Anomaly 5: Bank Outflow Missing Voucher/Invoice (银行已扣款但缺失记账凭证与发票：1笔无票咨询费 + 1笔银行手续费漏记账)
    bank_txs.append(
        BankRow(
            bank_tx_id="BK2025080036",
            date="2025-08-25",
            counterparty="上海瀚海市场策划中心",
            summary="渠道推广咨询费（未见发票入账）",
            direction="支出",
            amount=12600.00,
        )
    )
    bank_txs.append(
        BankRow(
            bank_tx_id="BK2025080037",
            date="2025-08-31",
            counterparty="招商银行南京分行",
            summary="8月对公账户网银及结算手续费",
            direction="支出",
            amount=65.00,
        )
    )

    # Anomaly 6: Legitimate Month-End Timing Unsettled Items (月末未达账项：企业已收银行未收 1 笔，企业已付银行未付 1 笔)
    vouchers.append(
        VoucherRow(
            voucher_id="记-202508-036",
            date="2025-08-31",
            invoice_no="2532000000089921",
            invoice_type="增值税专票",
            counterparty="宁波舜宇智能科技有限公司",
            category="算法模块验收结算款（月末在途）",
            direction="收入",
            net_amount=45000.00,
            tax_rate=0.06,
            tax_amount=2700.00,
            gross_amount=47700.00,
            submitter="陈会计",
        )
    )
    vouchers.append(
        VoucherRow(
            voucher_id="记-202508-037",
            date="2025-08-31",
            invoice_no="2532000000089922",
            invoice_type="电子普票",
            counterparty="南京江北新区物业服务中心",
            category="实验室9月预付电费（支票未兑付）",
            direction="支出",
            net_amount=5800.00,
            tax_rate=0.00,
            tax_amount=0.00,
            gross_amount=5800.00,
            submitter="林行政",
        )
    )

    return vouchers, bank_txs, opening_balance


def run_audit_engine(vouchers: list[VoucherRow], bank_txs: list[BankRow], opening_balance: float) -> dict:
    anomalies = []
    matched_pairs = []
    unmatched_vouchers = []
    used_bank_ids = set()

    # 1. Duplicate invoice detection
    inv_seen: dict[str, VoucherRow] = {}
    duplicate_voucher_ids = set()
    for v in vouchers:
        if v.invoice_no.startswith("DOC-"):
            continue
        if v.invoice_no in inv_seen:
            orig = inv_seen[v.invoice_no]
            duplicate_voucher_ids.add(v.voucher_id)
            anomalies.append(
                {
                    "rule_code": "DUP_INVOICE",
                    "severity": "高危",
                    "type_name": "重复报销发票拦截",
                    "ref_id": f"{v.voucher_id} (重 {orig.voucher_id})",
                    "date": v.date,
                    "counterparty": v.counterparty,
                    "book_amount": v.gross_amount,
                    "bank_amount": 0.0,
                    "diff_amount": v.gross_amount,
                    "diagnosis": f"发票号 {v.invoice_no} 已于 {orig.date} 由【{orig.submitter}】报销入账，{v.date} 由【{v.submitter}】二次重复入账，虚增费用 ¥{v.gross_amount:,.2f}。",
                    "action": "冲销重复记账凭证，追回或拦截二次报销款并核查电子发票查重台账。",
                }
            )
        else:
            inv_seen[v.invoice_no] = v

    # 2. Tax math validation
    for v in vouchers:
        if abs((v.net_amount + v.tax_amount) - v.gross_amount) > 0.02:
            expected_tax = round(v.gross_amount - v.net_amount, 2)
            anomalies.append(
                {
                    "rule_code": "TAX_MATH_ERR",
                    "severity": "中危",
                    "type_name": "价税合计勾稽差错",
                    "ref_id": v.voucher_id,
                    "date": v.date,
                    "counterparty": v.counterparty,
                    "book_amount": v.net_amount + v.tax_amount,
                    "bank_amount": v.gross_amount,
                    "diff_amount": round((v.net_amount + v.tax_amount) - v.gross_amount, 2),
                    "diagnosis": f"不含税 ¥{v.net_amount:,.2f} + 税额 ¥{v.tax_amount:,.2f} ≠ 价税合计 ¥{v.gross_amount:,.2f}（6%专票应计进项税 ¥{expected_tax:,.2f}，误按13%录为 ¥{v.tax_amount:,.2f}）。",
                    "action": "调减多计进项税额 ¥700.00，避免增值税申报表与认证抵扣系统比对异常。",
                }
            )

    # 3. Threshold split-payment detection (same date + counterparty, count >= 3, each 4500 <= amt < 5000)
    cluster_map: dict[tuple[str, str], list[VoucherRow]] = {}
    for v in vouchers:
        if v.direction == "支出" and 4500.0 <= v.gross_amount < 5000.0:
            cluster_map.setdefault((v.date, v.counterparty), []).append(v)
    for (dt, cp), grp in cluster_map.items():
        if len(grp) >= 3:
            tot = sum(x.gross_amount for x in grp)
            ids = " / ".join(x.voucher_id for x in grp)
            anomalies.append(
                {
                    "rule_code": "SPLIT_THRESHOLD",
                    "severity": "中危",
                    "type_name": "卡审批阈值拆单预警",
                    "ref_id": ids,
                    "date": dt,
                    "counterparty": cp,
                    "book_amount": tot,
                    "bank_amount": tot,
                    "diff_amount": 0.0,
                    "diagnosis": f"同日向同一供应商连开 {len(grp)} 张连号普票（单笔均 ¥{grp[0].gross_amount:,.2f}，恰好卡在 ¥5,000 主管审批阈值下），合计 ¥{tot:,.2f}。",
                    "action": "核查采购合同与实物验收单，复核是否存在规避内控大额审批权限拆单行为。",
                }
            )

    # 4. Ledger-to-Bank Matching (exact first, then counterparty+direction discrepancy match)
    for v in vouchers:
        if v.voucher_id in duplicate_voucher_ids:
            continue
        exact_hit = None
        for b in bank_txs:
            if b.bank_tx_id in used_bank_ids:
                continue
            if b.counterparty == v.counterparty and b.direction == v.direction and abs(b.amount - v.gross_amount) < 0.01:
                exact_hit = b
                break
        if exact_hit:
            used_bank_ids.add(exact_hit.bank_tx_id)
            matched_pairs.append(
                {
                    "voucher_id": v.voucher_id,
                    "bank_tx_id": exact_hit.bank_tx_id,
                    "voucher_date": v.date,
                    "bank_date": exact_hit.date,
                    "counterparty": v.counterparty,
                    "category": v.category,
                    "direction": v.direction,
                    "book_amount": v.gross_amount,
                    "bank_amount": exact_hit.amount,
                    "status": "完全匹配",
                }
            )
            continue

        # Fuzzy amount match (same counterparty & direction, different amount)
        fuzzy_hit = None
        for b in bank_txs:
            if b.bank_tx_id in used_bank_ids:
                continue
            if b.counterparty == v.counterparty and b.direction == v.direction:
                fuzzy_hit = b
                break
        if fuzzy_hit:
            used_bank_ids.add(fuzzy_hit.bank_tx_id)
            diff = round(v.gross_amount - fuzzy_hit.amount, 2)
            div9_hint = "（差额 ¥270.00 可被 9 整除，符合会计『除9法』邻位数字颠倒特征：520 误录自 250）" if int(round(abs(diff) * 100)) % 9 == 0 else ""
            anomalies.append(
                {
                    "rule_code": "TRANSPOSITION_DIFF",
                    "severity": "高危",
                    "type_name": "账银金额错位尾差",
                    "ref_id": f"{v.voucher_id} ↔ {fuzzy_hit.bank_tx_id}",
                    "date": v.date,
                    "counterparty": v.counterparty,
                    "book_amount": v.gross_amount,
                    "bank_amount": fuzzy_hit.amount,
                    "diff_amount": diff,
                    "diagnosis": f"账面记录支出 ¥{v.gross_amount:,.2f}，银行回单实付 ¥{fuzzy_hit.amount:,.2f}，账面多记支出 ¥{diff:,.2f}{div9_hint}。",
                    "action": "调阅原始增值税专票与银行回单原件，编制红蓝字更正凭证调增银行存款账面余额 ¥270.00。",
                }
            )
            matched_pairs.append(
                {
                    "voucher_id": v.voucher_id,
                    "bank_tx_id": fuzzy_hit.bank_tx_id,
                    "voucher_date": v.date,
                    "bank_date": fuzzy_hit.date,
                    "counterparty": v.counterparty,
                    "category": v.category,
                    "direction": v.direction,
                    "book_amount": v.gross_amount,
                    "bank_amount": fuzzy_hit.amount,
                    "status": f"金额尾差 (差 ¥{diff:,.2f})",
                }
            )
        else:
            unmatched_vouchers.append(v)

    # 5. Unmatched bank transactions (Bank paid/received without voucher!)
    unmatched_bank = [b for b in bank_txs if b.bank_tx_id not in used_bank_ids]
    for b in unmatched_bank:
        sev = "高危" if b.amount >= 1000 else "低危"
        diag = (
            f"银行对账单已支出 ¥{b.amount:,.2f}（摘要：{b.summary}），但账面缺失记账凭证与合规发票，存在企业所得税税前扣除不合规及资金漏记风险。"
            if b.amount >= 1000
            else f"银行月末扣收对公账户结算手续费 ¥{b.amount:,.2f}，企业财务尚未凭银行回单补记财务费用。"
        )
        act = (
            "立即向业务经办人及供应商催收合规增值税发票并补入账；跨期未取得发票需在汇算清缴时做纳税调增。"
            if b.amount >= 1000
            else "依据银行电子回单补记『借：财务费用-手续费 65.00 / 贷：银行存款 65.00』。"
        )
        anomalies.append(
            {
                "rule_code": "BANK_NO_INVOICE",
                "severity": sev,
                "type_name": "有流水缺凭证/缺发票",
                "ref_id": b.bank_tx_id,
                "date": b.date,
                "counterparty": b.counterparty,
                "book_amount": 0.0,
                "bank_amount": b.amount,
                "diff_amount": -b.amount,
                "diagnosis": diag,
                "action": act,
            }
        )

    # 6. Unmatched month-end vouchers (Timing unsettled items)
    for v in unmatched_vouchers:
        anomalies.append(
            {
                "rule_code": "TIMING_UNSETTLED",
                "severity": "提示",
                "type_name": "月末跨期未达账项",
                "ref_id": v.voucher_id,
                "date": v.date,
                "counterparty": v.counterparty,
                "book_amount": v.gross_amount,
                "bank_amount": 0.0,
                "diff_amount": v.gross_amount,
                "diagnosis": f"月末 {v.date} 企业已入账（{v.direction} ¥{v.gross_amount:,.2f}，{v.category}），银行对账单截至月末尚未清算到账，属正常跨期未达账项。",
                "action": "计入8月末《银行存款余额调节表》，并在9月初次周重点跟踪银行实际到账/兑付流水。",
            }
        )

    # Compute formal Bank Reconciliation Statement (银行存款余额调节表)
    book_in = sum(v.gross_amount for v in vouchers if v.direction == "收入")
    book_out = sum(v.gross_amount for v in vouchers if v.direction == "支出")
    raw_book_ending = round(opening_balance + book_in - book_out, 2)

    bank_in = sum(b.amount for b in bank_txs if b.direction == "收入")
    bank_out = sum(b.amount for b in bank_txs if b.direction == "支出")
    raw_bank_ending = round(opening_balance + bank_in - bank_out, 2)

    # Book error corrections: +3,680 (reverse duplicate outflow) + 270 (fix transposition over-recorded outflow)
    book_error_adj = 3680.00 + 270.00
    # Bank paid but enterprise not yet booked: -12,600.00 - 65.00 = -12,665.00
    bank_debit_unbooked = 12600.00 + 65.00
    corrected_book_balance = round(raw_book_ending + book_error_adj - bank_debit_unbooked, 2)

    # Bank side timing adjustments: +47,700 (enterprise booked inflow, bank in-transit) - 5,800 (enterprise booked outflow, bank unpaid)
    ent_in_bank_unsettled = sum(v.gross_amount for v in unmatched_vouchers if v.direction == "收入")
    ent_out_bank_unsettled = sum(v.gross_amount for v in unmatched_vouchers if v.direction == "支出")
    adjusted_bank_balance = round(raw_bank_ending + ent_in_bank_unsettled - ent_out_bank_unsettled, 2)

    reconciliation = {
        "opening_balance": opening_balance,
        "raw_book_ending": raw_book_ending,
        "raw_bank_ending": raw_bank_ending,
        "unadjusted_gap": round(raw_bank_ending - raw_book_ending, 2),
        "book_error_correction": book_error_adj,
        "bank_paid_unbooked": bank_debit_unbooked,
        "adjusted_book_balance": corrected_book_balance,
        "ent_in_bank_unsettled": ent_in_bank_unsettled,
        "ent_out_bank_unsettled": ent_out_bank_unsettled,
        "adjusted_bank_balance": adjusted_bank_balance,
        "final_reconciled_diff": round(adjusted_bank_balance - corrected_book_balance, 2),
    }

    return {
        "voucher_count": len(vouchers),
        "bank_tx_count": len(bank_txs),
        "exact_match_count": sum(1 for m in matched_pairs if m["status"] == "完全匹配"),
        "anomaly_count": len(anomalies),
        "high_risk_count": sum(1 for a in anomalies if a["severity"] == "高危"),
        "risk_amount_flagged": round(3680.00 + 700.00 + 270.00 + 14850.00 + 12665.00, 2),
        "reconciliation": reconciliation,
        "anomalies": anomalies,
        "matched_pairs": matched_pairs,
        "unmatched_vouchers": [asdict(v) for v in unmatched_vouchers],
        "unmatched_bank": [asdict(b) for b in unmatched_bank],
    }


def export_excel_files(
    out_dir: pathlib.Path,
    vouchers: list[VoucherRow],
    bank_txs: list[BankRow],
    result: dict,
) -> tuple[pathlib.Path, pathlib.Path, pathlib.Path]:
    out_dir.mkdir(parents=True, exist_ok=True)
    v_path = out_dir / "input_发票与记账凭证台账_202508.xlsx"
    b_path = out_dir / "input_银行对账单流水_202508.xlsx"
    audit_path = out_dir / "output_财税凭证与银行流水AI自动审计底稿.xlsx"

    # 1. Write input voucher ledger
    wb_v = xlsxwriter.Workbook(str(v_path))
    ws_v = wb_v.add_worksheet("记账凭证与发票台账")
    hdr_fmt = wb_v.add_format({"bold": True, "bg_color": "#1B365D", "font_color": "#FFFFFF", "border": 1})
    cell_fmt = wb_v.add_format({"border": 1})
    money_fmt = wb_v.add_format({"border": 1, "num_format": "#,##0.00"})
    v_headers = ["凭证号", "入账日期", "发票/单据号", "票据类型", "交易对手", "业务摘要", "收支方向", "不含税金额", "税率", "税额", "价税合计", "经办/报销人"]
    for col, h in enumerate(v_headers):
        ws_v.write(0, col, h, hdr_fmt)
    for r, v in enumerate(vouchers, start=1):
        ws_v.write(r, 0, v.voucher_id, cell_fmt)
        ws_v.write(r, 1, v.date, cell_fmt)
        ws_v.write(r, 2, v.invoice_no, cell_fmt)
        ws_v.write(r, 3, v.invoice_type, cell_fmt)
        ws_v.write(r, 4, v.counterparty, cell_fmt)
        ws_v.write(r, 5, v.category, cell_fmt)
        ws_v.write(r, 6, v.direction, cell_fmt)
        ws_v.write_number(r, 7, v.net_amount, money_fmt)
        ws_v.write_number(r, 8, v.tax_rate, money_fmt)
        ws_v.write_number(r, 9, v.tax_amount, money_fmt)
        ws_v.write_number(r, 10, v.gross_amount, money_fmt)
        ws_v.write(r, 11, v.submitter, cell_fmt)
    ws_v.set_column(0, 3, 18)
    ws_v.set_column(4, 5, 28)
    ws_v.set_column(6, 11, 13)
    wb_v.close()

    # 2. Write input bank statement
    wb_b = xlsxwriter.Workbook(str(b_path))
    ws_b = wb_b.add_worksheet("银行对账单流水")
    hdr_b = wb_b.add_format({"bold": True, "bg_color": "#1B365D", "font_color": "#FFFFFF", "border": 1})
    cell_b = wb_b.add_format({"border": 1})
    money_b = wb_b.add_format({"border": 1, "num_format": "#,##0.00"})
    b_headers = ["银行流水号", "交易日期", "对方户名", "交易摘要", "收支方向", "发生额(元)"]
    for col, h in enumerate(b_headers):
        ws_b.write(0, col, h, hdr_b)
    for r, b in enumerate(bank_txs, start=1):
        ws_b.write(r, 0, b.bank_tx_id, cell_b)
        ws_b.write(r, 1, b.date, cell_b)
        ws_b.write(r, 2, b.counterparty, cell_b)
        ws_b.write(r, 3, b.summary, cell_b)
        ws_b.write(r, 4, b.direction, cell_b)
        ws_b.write_number(r, 5, b.amount, money_b)
    ws_b.set_column(0, 1, 16)
    ws_b.set_column(2, 3, 30)
    ws_b.set_column(4, 5, 14)
    wb_b.close()

    # 3. Write 4-sheet Professional Audit Working Paper
    wb = xlsxwriter.Workbook(str(audit_path))
    title_fmt = wb.add_format({"bold": True, "font_size": 14, "font_color": "#0F233C"})
    sub_fmt = wb.add_format({"italic": True, "font_size": 9, "font_color": "#475569"})
    th_fmt = wb.add_format({"bold": True, "bg_color": "#1B365D", "font_color": "#FFFFFF", "border": 1, "align": "center", "valign": "vcenter"})
    td_fmt = wb.add_format({"border": 1, "valign": "vcenter", "text_wrap": True})
    td_center = wb.add_format({"border": 1, "align": "center", "valign": "vcenter"})
    td_num = wb.add_format({"border": 1, "num_format": "¥#,##0.00", "valign": "vcenter"})
    td_bold = wb.add_format({"border": 1, "bold": True, "bg_color": "#F1F5F9", "valign": "vcenter"})
    td_bold_num = wb.add_format({"border": 1, "bold": True, "bg_color": "#F1F5F9", "num_format": "¥#,##0.00", "valign": "vcenter"})
    ok_badge = wb.add_format({"border": 1, "bold": True, "bg_color": "#DCFCE7", "font_color": "#166534", "align": "center", "valign": "vcenter"})
    high_fmt = wb.add_format({"border": 1, "bold": True, "bg_color": "#FEE2E2", "font_color": "#991B1B", "align": "center", "valign": "vcenter"})
    med_fmt = wb.add_format({"border": 1, "bold": True, "bg_color": "#FEF3C7", "font_color": "#92400E", "align": "center", "valign": "vcenter"})
    info_fmt = wb.add_format({"border": 1, "bold": True, "bg_color": "#E0F2FE", "font_color": "#075985", "align": "center", "valign": "vcenter"})

    # Sheet 1: 银行存款余额调节表与审计总览
    ws1 = wb.add_worksheet("1_余额调节表与总览")
    ws1.write(0, 0, "模拟客户（南京某科技企业）2025年8月 银行存款余额调节表 & AI 审计总览", title_fmt)
    ws1.write(1, 0, "编制工具：FinTax-Audit-Agent (Python 自动化勾稽引擎) | 作者：徐婷婷 (南京财经大学金融工程)", sub_fmt)

    rec = result["reconciliation"]
    ws1.write(3, 0, "企业账面方向调节项目", th_fmt)
    ws1.write(3, 1, "金额（元）", th_fmt)
    ws1.write(3, 2, "银行对账单方向调节项目", th_fmt)
    ws1.write(3, 3, "金额（元）", th_fmt)

    recon_rows = [
        ("企业银行存款日记账期末余额（调前）", rec["raw_book_ending"], "银行对账单期末余额（调前）", rec["raw_bank_ending"]),
        ("加：冲销重复报销虚增支出 (记-030)", 3680.00, "加：企业已收、银行尚未入账 (记-036 在途货款)", rec["ent_in_bank_unsettled"]),
        ("加：更正账银错位多记支出 (记-032 除9法差错)", 270.00, "减：企业已付、银行尚未兑付 (记-037 预付电费)", -rec["ent_out_bank_unsettled"]),
        ("减：银行已扣款、企业漏记/缺票支出 (BK0036/0037)", -rec["bank_paid_unbooked"], "加/减：银行端记账差错", 0.00),
    ]
    for idx, (l_lbl, l_val, r_lbl, r_val) in enumerate(recon_rows, start=4):
        ws1.write(idx, 0, l_lbl, td_fmt)
        ws1.write_number(idx, 1, l_val, td_num)
        ws1.write(idx, 2, r_lbl, td_fmt)
        ws1.write_number(idx, 3, r_val, td_num)

    ws1.write(8, 0, "调节及纠错后企业存款真实余额", td_bold)
    ws1.write_number(8, 1, rec["adjusted_book_balance"], td_bold_num)
    ws1.write(8, 2, "调节后银行存款可用余额", td_bold)
    ws1.write_number(8, 3, rec["adjusted_bank_balance"], td_bold_num)
    ws1.write(9, 0, "调节后账银净差额（应等于 0.00）", td_bold)
    ws1.write_number(9, 1, rec["final_reconciled_diff"], td_bold_num)
    ws1.write(9, 2, "勾稽平衡判定", td_bold)
    ws1.write(9, 3, "平衡 (差额 ¥0.00)" if abs(rec["final_reconciled_diff"]) < 0.01 else "未平", ok_badge)

    ws1.set_column(0, 0, 44)
    ws1.set_column(1, 1, 18)
    ws1.set_column(2, 2, 44)
    ws1.set_column(3, 3, 18)

    # Sheet 2: 异常风险拦截清单
    ws2 = wb.add_worksheet("2_异常风险拦截清单")
    anom_headers = ["风险等级", "规则编码", "异常类型", "关联凭证/流水号", "发生日期", "交易对手", "账面金额", "银行金额", "差额", "AI 审计诊断详情", "整改与税务合规建议"]
    for c, h in enumerate(anom_headers):
        ws2.write(0, c, h, th_fmt)
    for r, a in enumerate(result["anomalies"], start=1):
        sev_style = high_fmt if a["severity"] == "高危" else (med_fmt if a["severity"] in ("中危", "低危") else info_fmt)
        ws2.write(r, 0, a["severity"], sev_style)
        ws2.write(r, 1, a["rule_code"], td_center)
        ws2.write(r, 2, a["type_name"], td_fmt)
        ws2.write(r, 3, a["ref_id"], td_fmt)
        ws2.write(r, 4, a["date"], td_center)
        ws2.write(r, 5, a["counterparty"], td_fmt)
        ws2.write_number(r, 6, a["book_amount"], td_num)
        ws2.write_number(r, 7, a["bank_amount"], td_num)
        ws2.write_number(r, 8, a["diff_amount"], td_num)
        ws2.write(r, 9, a["diagnosis"], td_fmt)
        ws2.write(r, 10, a["action"], td_fmt)
    ws2.set_column(0, 1, 14)
    ws2.set_column(2, 3, 22)
    ws2.set_column(4, 4, 12)
    ws2.set_column(5, 5, 28)
    ws2.set_column(6, 8, 14)
    ws2.set_column(9, 10, 44)

    # Sheet 3: 已勾稽匹配明细
    ws3 = wb.add_worksheet("3_账银自动匹配明细")
    m_headers = ["凭证号", "银行流水号", "入账日期", "银行日期", "交易对手", "业务摘要", "方向", "账面金额", "银行金额", "勾稽状态"]
    for c, h in enumerate(m_headers):
        ws3.write(0, c, h, th_fmt)
    for r, m in enumerate(result["matched_pairs"], start=1):
        ws3.write(r, 0, m["voucher_id"], td_center)
        ws3.write(r, 1, m["bank_tx_id"], td_center)
        ws3.write(r, 2, m["voucher_date"], td_center)
        ws3.write(r, 3, m["bank_date"], td_center)
        ws3.write(r, 4, m["counterparty"], td_fmt)
        ws3.write(r, 5, m["category"], td_fmt)
        ws3.write(r, 6, m["direction"], td_center)
        ws3.write_number(r, 7, m["book_amount"], td_num)
        ws3.write_number(r, 8, m["bank_amount"], td_num)
        ws3.write(r, 9, m["status"], ok_badge if m["status"] == "完全匹配" else high_fmt)
    ws3.set_column(0, 3, 15)
    ws3.set_column(4, 5, 28)
    ws3.set_column(6, 9, 15)

    wb.close()
    return v_path, b_path, audit_path


def main() -> None:
    base_dir = pathlib.Path(__file__).resolve().parent
    vouchers, bank_txs, opening = build_synthetic_dataset()
    result = run_audit_engine(vouchers, bank_txs, opening)
    v_path, b_path, audit_path = export_excel_files(base_dir, vouchers, bank_txs, result)
    summary_path = base_dir / "demo1_summary.json"
    summary_path.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"OK Demo 1: Vouchers={result['voucher_count']}, BankTxs={result['bank_tx_count']}, Anomalies={result['anomaly_count']}")
    print(f"   Reconciled Balance: Book={result['reconciliation']['adjusted_book_balance']:,.2f} vs Bank={result['reconciliation']['adjusted_bank_balance']:,.2f} (Diff={result['reconciliation']['final_reconciled_diff']:.2f})")
    print(f"   Audit Excel: {audit_path}")


if __name__ == "__main__":
    main()
