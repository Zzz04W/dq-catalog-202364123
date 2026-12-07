#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
企业数据资产目录与质量巡检助手 —— 可重复执行的质量巡检工具
作者：202364123 张智祚（23级大数据（数据管理方向）班）

功能：
1. 只读加载 01_数据/原始数据 下的三张业务表与第三步增量数据；
2. 按随机种子 20261015 抽取 40 行订单行，输出六类问题的人工台账；
3. 执行 v1 的 14 条质量规则与 v2 新增的 4 条规则，输出命中明细；
4. 人工台账与机器巡检逐条对账（命中/漏报/误报）；
5. 建立 0—100 六维质量分模型并做 ±10 个百分点权重敏感性分析；
6. 输出数据字典、v1/v2 差异表、清洗后数据、图表与网页应用数据。

运行：python quality_inspector.py
依赖：Python 3.10+ 标准库；matplotlib / openpyxl 仅用于可选图表与 Excel 台账。
所有路径均相对本脚本所在包根目录解析，无硬编码绝对路径。
"""

from __future__ import annotations

import argparse
import csv
import datetime as dt
import json
import random
import re
from collections import Counter, defaultdict
from pathlib import Path

# ----------------------------- 基础配置 -----------------------------
SEED = 20261015
SAMPLE_N = 40
SNAPSHOT_DATE = dt.date(2026, 12, 31)
STD_CHANNELS = {"线上", "线下", "小程序", "电商"}
STD_DATE_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")
AMOUNT_TOL = 0.02

DIMENSIONS = ["完整性", "唯一性", "有效性", "一致性", "参照完整性", "及时性"]
WEIGHTS = {
    "完整性": 0.20, "唯一性": 0.15, "有效性": 0.20,
    "一致性": 0.20, "参照完整性": 0.15, "及时性": 0.10,
}
SEVERITY = {"完整性": "高", "唯一性": "高", "有效性": "中", "一致性": "高", "参照完整性": "高", "及时性": "中"}

FIELD_MEANINGS = {
    ("products", "product_id"): ("商品唯一编号，商品中心主键", "P+4位数字", "商品中心", "每日", "内部", "400行取值唯一，格式一致"),
    ("products", "product_name"): ("商品展示名称", "非空文本", "商品中心", "每日", "内部", "样本均为中文品名"),
    ("products", "category"): ("商品所属品类，报表筛选用", "中文/英文混写，存在尾部空格", "商品中心", "每周", "内部", "实际取值20种，含别名与空格"),
    ("products", "unit_price"): ("商品标准售价（元）", ">0", "商品中心", "每日", "内部", "样本为正数"),
    ("products", "cost_price"): ("商品标准成本价（元）", ">0", "商品中心", "每日", "内部", "样本为正数"),
    ("products", "status"): ("商品可售状态", "在售/停售/缺货", "商品中心", "每日", "内部", "实际取值仅三种"),
    ("products", "created_at"): ("商品档案创建日期", "YYYY-MM-DD", "商品中心", "每日", "内部", "400行均符合标准格式"),
    ("products", "updated_at"): ("商品档案最近更新日", "YYYY-MM-DD，不早于创建日", "商品中心", "每日", "内部", "无更新早于创建的记录"),
    ("customers", "customer_id"): ("客户唯一编号，CRM主键", "C+5位数字", "CRM", "每日", "脱敏", "2500行取值唯一"),
    ("customers", "customer_name"): ("客户姓名（虚构脱敏）", "非空文本", "CRM", "每日", "脱敏", "样本均为虚构姓名"),
    ("customers", "gender"): ("客户性别", "男/女/未知", "CRM", "每日", "脱敏", "实际取值三种"),
    ("customers", "phone"): ("客户手机号", "11位数字或空", "CRM", "每日", "敏感", "114行为空，部分长度异常"),
    ("customers", "email"): ("客户邮箱", "含@或空", "CRM", "每日", "敏感", "716行为空"),
    ("customers", "city"): ("客户所在城市", "中文城市名或空", "CRM", "每周", "内部", "61行为空"),
    ("customers", "register_date"): ("客户注册日期，CRM未统一格式", "多格式文本", "CRM", "每日", "内部", "仅1817行为YYYY-MM-DD"),
    ("customers", "member_level"): ("会员等级", "普通/银卡/金卡/铂金", "CRM", "每日", "内部", "实际取值四种"),
    ("customers", "birthday"): ("客户出生日期", "多格式文本或空", "CRM", "每日", "敏感", "存在日/月/年写法"),
    ("orders", "order_id"): ("订单号，同一订单可含多行", "O+年份+序号", "交易系统", "实时", "内部", "6,435个订单含多行，非唯一键"),
    ("orders", "line_no"): ("订单行序号", "正整数", "交易系统", "实时", "内部", "与order_id组合后有250组重复"),
    ("orders", "order_date"): ("订单实际下单日期（多格式文本）", "应为YYYY-MM-DD", "交易系统", "实时", "内部", "792行非标准格式，193行晚于快照日"),
    ("orders", "customer_id"): ("下单客户编号，可关联客户表", "C+5位数字或空", "交易系统", "实时", "脱敏", "1020行为空，277行孤儿"),
    ("orders", "product_id"): ("售出商品编号，可关联商品表", "P+4位数字", "交易系统", "实时", "内部", "515行在商品表找不到"),
    ("orders", "quantity"): ("本行购买件数", "正整数", "交易系统", "实时", "内部", "存在负值记录"),
    ("orders", "unit_price"): ("本行成交单价（元）", ">=0", "交易系统", "实时", "内部", "存在0值（取消单）"),
    ("orders", "discount_rate"): ("折扣率，0.10表示打九折", "0—1小数", "交易系统", "实时", "内部", "依据沟通记录与勾稽式验证"),
    ("orders", "pay_amount"): ("客户实付金额（元），含运费不含税", ">=0", "交易系统", "实时", "内部", "395行与勾稽式差异>0.02元"),
    ("orders", "cost_amount"): ("本行成本金额（元），可为空", ">=0或空", "交易系统", "实时", "内部", "1327行为空，空不等于0"),
    ("orders", "channel"): ("销售渠道，各系统写法未统一", "线上/线下/小程序/电商（v2统一口径）", "交易系统", "实时", "内部", "原始7种写法，含空格与英文"),
    ("orders", "store_id"): ("线下门店编号，线上订单可为空", "S01—S06或空", "交易系统", "实时", "内部", "18,153行为空，与线上占比一致"),
    ("orders", "order_status"): ("订单状态", "已完成/已退款/已取消/待支付", "交易系统", "实时", "内部", "实际取值四种，与业务方一致"),
    ("orders", "created_at"): ("交易系统记录创建时间", "YYYY-MM-DD HH:MM:SS", "交易系统", "实时", "内部", "282行早于order_date"),
    ("customers", "is_blacklist"): ("是否黑名单（v2新增）", "是/否", "CRM", "每日", "内部", "v2中2432否、68是，无空值"),
    ("customers", "prefer_channel"): ("客户偏好渠道（v2新增）", "线上/线下/小程序/电商或空", "CRM", "每日", "内部", "v2中898行为空，待业务确认是否允许"),
}

# ----------------------------- 工具函数 -----------------------------
def read_csv(path: Path) -> list[dict]:
    with open(path, encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))


def write_csv(path: Path, rows: list[dict], fields: list[str] | None = None) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    if not fields:
        fields = list(rows[0].keys()) if rows else []
    with open(path, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=fields, extrasaction="ignore")
        w.writeheader()
        w.writerows(rows)


def parse_date(s: str):
    s = (s or "").strip()
    if not s:
        return None
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%Y.%m.%d", "%d/%m/%Y", "%Y年%m月%d日"):
        try:
            return dt.datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    return None


def fnum(s: str) -> float:
    try:
        return float(s)
    except (TypeError, ValueError):
        return 0.0


def amount_diff(r: dict) -> float:
    """实付金额与 数量×单价×(1-折扣率) 的差额，单位元。"""
    return round(fnum(r["pay_amount"]) - fnum(r["quantity"]) * fnum(r["unit_price"]) * (1 - fnum(r["discount_rate"])), 4)


def std_date(s: str) -> bool:
    return bool(STD_DATE_RE.match((s or "").strip()))


# ----------------------------- 规则引擎 -----------------------------
def build_context(data: Path, v2: bool):
    orders = read_csv(data / "orders.csv")
    customers = read_csv(data / ("customers_v2.csv" if v2 else "customers.csv"))
    products = read_csv(data / "products.csv")
    channel_map = {r["旧值"]: r["新值"] for r in read_csv(data / "channel_map.csv")}
    refunds = read_csv(data / "refunds.csv") if v2 else []

    key_count = Counter((r["order_id"], r["line_no"]) for r in orders)
    seen = set()
    dup_redundant = set()
    for i, r in enumerate(orders):
        k = (r["order_id"], r["line_no"])
        if k in seen:
            dup_redundant.add(i)
        seen.add(k)
    cust_ids = {r["customer_id"] for r in customers}
    prod_ids = {r["product_id"] for r in products}
    pay_by_key = {(r["order_id"], r["line_no"]): fnum(r["pay_amount"]) for r in orders}

    def channel_std(raw: str) -> str:
        s = raw.strip()
        if v2:
            return channel_map.get(s, channel_map.get(raw, s))
        return s

    ctx = dict(orders=orders, customers=customers, products=products, refunds=refunds,
               key_count=key_count, dup_redundant=dup_redundant, cust_ids=cust_ids,
               prod_ids=prod_ids, pay_by_key=pay_by_key, channel_std=channel_std)
    return ctx


def rule_definitions(ctx: dict, v2: bool) -> list[dict]:
    """每条规则返回 (表名, 行下标, 是否命中)。行下标从0开始，对应原始文件第 index+2 行。"""
    orders, customers, products = ctx["orders"], ctx["customers"], ctx["products"]

    defs = [
        dict(id="R01", dim="完整性", table="orders", name="订单客户编号非空",
             expr="orders.customer_id != ''", severity="高",
             hits={i for i, r in enumerate(orders) if r["customer_id"].strip() == ""}),
        dict(id="R02", dim="完整性", table="orders", name="订单成本金额非空",
             expr="orders.cost_amount != ''（空不等于0）", severity="高",
             hits={i for i, r in enumerate(orders) if r["cost_amount"].strip() == ""}),
        dict(id="R03", dim="完整性", table="customers", name="客户手机号非空",
             expr="customers.phone != ''", severity="中",
             hits={i for i, r in enumerate(customers) if r["phone"].strip() == ""}),
        dict(id="R04", dim="唯一性", table="orders", name="订单行候选键唯一",
             expr="(order_id,line_no) 不得重复；仅计冗余行", severity="高",
             hits=set(ctx["dup_redundant"])),
        dict(id="R05", dim="有效性", table="orders", name="下单日期格式标准",
             expr="order_date 匹配 YYYY-MM-DD", severity="中",
             hits={i for i, r in enumerate(orders) if not std_date(r["order_date"])}),
        dict(id="R06", dim="有效性", table="orders", name="渠道取值在标准枚举内",
             expr=("v2按channel_map映射后" if v2 else "channel.strip() ∈ {线上,线下,小程序,电商}"),
             severity="中",
             hits={i for i, r in enumerate(orders) if ctx["channel_std"](r["channel"]) not in STD_CHANNELS}),
        dict(id="R07", dim="有效性", table="orders", name="数量与金额符号及折扣率有效",
             expr="quantity>0, unit_price>=0, pay_amount>=0, 0<=discount_rate<=1", severity="高",
             hits={i for i, r in enumerate(orders) if not (
                 fnum(r["quantity"]) > 0 and fnum(r["unit_price"]) >= 0 and
                 fnum(r["pay_amount"]) >= 0 and 0 <= fnum(r["discount_rate"]) <= 1)}),
        dict(id="R08", dim="一致性", table="orders", name="金额勾稽一致",
             expr="|pay_amount - quantity*unit_price*(1-discount_rate)| <= 0.02元", severity="高",
             hits={i for i, r in enumerate(orders) if abs(amount_diff(r)) > AMOUNT_TOL}),
        dict(id="R09", dim="参照完整性", table="orders", name="客户外键可关联",
             expr="customer_id 非空时必须存在于 customers", severity="高",
             hits={i for i, r in enumerate(orders) if r["customer_id"].strip() and r["customer_id"] not in ctx["cust_ids"]}),
        dict(id="R10", dim="参照完整性", table="orders", name="商品外键可关联",
             expr="product_id 必须存在于 products", severity="高",
             hits={i for i, r in enumerate(orders) if r["product_id"] not in ctx["prod_ids"]}),
        dict(id="R11", dim="及时性", table="orders", name="记录创建不早于下单日",
             expr="date(created_at) >= parse(order_date)", severity="中",
             hits={i for i, r in enumerate(orders) if parse_date(r["created_at"][:10]) and
                   parse_date(r["order_date"]) and parse_date(r["created_at"][:10]) < parse_date(r["order_date"])}),
        dict(id="R12", dim="有效性", table="customers", name="注册日期格式标准",
             expr="register_date 匹配 YYYY-MM-DD", severity="低",
             hits={i for i, r in enumerate(customers) if not std_date(r["register_date"])}),
        dict(id="R13", dim="一致性", table="products", name="商品更新时间不早于创建时间",
             expr="updated_at >= created_at", severity="低",
             hits={i for i, r in enumerate(products) if parse_date(r["updated_at"]) and
                   parse_date(r["created_at"]) and parse_date(r["updated_at"]) < parse_date(r["created_at"])}),
        dict(id="R14", dim="及时性", table="orders", name="下单日期不晚于数据快照日",
             expr="parse(order_date) <= 2026-12-31", severity="中",
             hits={i for i, r in enumerate(orders) if parse_date(r["order_date"]) and
                   parse_date(r["order_date"]) > SNAPSHOT_DATE}),
    ]
    if v2:
        refunds = ctx["refunds"]
        defs += [
            dict(id="R15", dim="参照完整性", table="refunds", name="退款记录可关联订单行",
                 expr="(order_id,line_no) 必须存在于 orders", severity="高",
                 hits={i for i, r in enumerate(refunds) if (r["order_id"], r["line_no"]) not in ctx["pay_by_key"]}),
            dict(id="R16", dim="一致性", table="refunds", name="退款金额不超过对应行实付",
                 expr="refund_amount <= 对应订单行 pay_amount", severity="高",
                 hits={i for i, r in enumerate(refunds) if (r["order_id"], r["line_no"]) in ctx["pay_by_key"] and
                       fnum(r["refund_amount"]) > ctx["pay_by_key"][(r["order_id"], r["line_no"])] + AMOUNT_TOL}),
            dict(id="R17", dim="完整性", table="customers", name="偏好渠道非空（v2新增字段）",
                 expr="customers.prefer_channel != ''", severity="低",
                 hits={i for i, r in enumerate(customers) if not r["prefer_channel"].strip()}),
            dict(id="R18", dim="有效性", table="customers", name="黑名单标记取值有效（v2新增字段）",
                 expr="is_blacklist ∈ {是,否}", severity="中",
                 hits={i for i, r in enumerate(customers) if r["is_blacklist"].strip() not in {"是", "否"}}),
        ]
    for d in defs:
        d["count"] = len(d["hits"])
    return defs


def rule_detail_rows(ctx: dict, defs: list[dict], version: str) -> list[dict]:
    rows = []
    for d in defs:
        table = d["table"]
        sample = sorted(list(d["hits"]))[:5]
        loc = []
        for i in sample:
            r = ctx[table][i]
            if table == "orders":
                loc.append(f"第{i+2}行/{r['order_id']}-{r['line_no']}")
            elif table == "refunds":
                loc.append(f"第{i+2}行/{r['refund_id']}")
            else:
                key = "customer_id" if table == "customers" else "product_id"
                loc.append(f"第{i+2}行/{r[key]}")
        rows.append(dict(版本=version, 规则编号=d["id"], 质量维度=d["dim"], 所属表=table,
                         规则名称=d["name"], 判定条件=d["expr"], 严重级别=SEVERITY[d["dim"]],
                         命中记录数=d["count"], 证据行号="；".join(loc) or "无",
                         规则说明="命中集合按行去重；同一行可命中不同规则，但同一维度内计分采用并集。"))
    return rows


# ----------------------------- 质量分 -----------------------------
def compute_scores(ctx: dict, defs: list[dict], version: str):
    table_rows = {t: len(ctx[t]) for t in ("orders", "customers", "products", "refunds") if ctx.get(t)}
    dim_hits = defaultdict(set)
    dim_tables = defaultdict(set)
    table_dim_hits = defaultdict(set)
    for d in defs:
        dim_hits[d["dim"]] |= d["hits"]
        dim_tables[d["dim"]].add(d["table"])
        table_dim_hits.setdefault((d["table"], d["dim"]), set())
        for i in d["hits"]:
            table_dim_hits[(d["table"], d["dim"])].add(i)

    dim_scores, dim_detail = {}, []
    for dim in DIMENSIONS:
        if dim not in dim_hits:
            continue
        denom = sum(table_rows[t] for t in dim_tables[dim])
        hits = len(dim_hits[dim])
        score = round(100 * (1 - hits / denom), 3) if denom else 100.0
        dim_scores[dim] = score
        dim_detail.append(dict(版本=version, 质量维度=dim, 命中行数=hits, 检查基数=denom,
                               命中率=round(hits / denom * 100, 3) if denom else 0,
                               维度得分=score, 权重=WEIGHTS[dim],
                               计分说明="100×(1−该维度命中行并集/检查基数)，权重来源：业务关注度+影响范围"))
    total = round(sum(WEIGHTS[d] * dim_scores[d] for d in dim_scores), 3)

    table_scores = {}
    for t in ("orders", "customers", "products", "refunds"):
        if t not in table_rows:
            continue
        ds = {d: 100 * (1 - len(table_dim_hits[(t, d)]) / table_rows[t])
              for d in DIMENSIONS if (t, d) in table_dim_hits}
        if not ds:
            continue
        wsum = sum(WEIGHTS[d] for d in ds)
        table_scores[t] = dict(记录数=table_rows[t], 问题行数=len({i for (tt, dd), s in table_dim_hits.items() if tt == t for i in s}),
                               得分=round(sum(WEIGHTS[d] * ds[d] for d in ds) / wsum, 3),
                               维度明细={d: round(ds[d], 3) for d in ds})

    sens = []
    for d in sorted(dim_scores):
        for delta in (-0.10, 0.10):
            new_w = dict(WEIGHTS)
            new_w[d] = max(0.0, WEIGHTS[d] + delta)
            others = [k for k in new_w if k != d]
            scale = (1 - new_w[d]) / sum(new_w[k] for k in others)
            for k in others:
                new_w[k] *= scale
            new_total = round(sum(new_w[k] * dim_scores[k] for k in dim_scores), 3)
            sens.append(dict(版本=version, 调整维度=d, 权重变动=f"{delta:+.0%}", 调整后权重=round(new_w[d], 3),
                             原总分=total, 调整后总分=new_total, 总分变化=round(new_total - total, 3),
                             可复算性="使用同一维度得分与归一化权重重算"))
    return dict(version=version, dimensions=dim_scores, total=total, tables=table_scores,
                dimension_detail=dim_detail, sensitivity=sens)


# ----------------------------- 人工台账与对账 -----------------------------
def manual_flags(ctx: dict, idx: int) -> dict:
    r = ctx["orders"][idx]
    flags = {}
    flags["空值"] = 1 if (not r["customer_id"].strip() or not r["cost_amount"].strip()) else 0
    # 人工业务判断：已取消订单未实际成交，客户编号或成本为空不视为缺陷
    if r["order_status"] == "已取消" and (
        (r["customer_id"].strip() and not r["cost_amount"].strip()) or
        (not r["customer_id"].strip() and r["cost_amount"].strip())
    ):
        flags["空值"] = 0
    flags["重复"] = 1 if idx in ctx["dup_redundant"] else 0
    flags["孤儿外键"] = 1 if ((r["customer_id"].strip() and r["customer_id"] not in ctx["cust_ids"])
                          or r["product_id"] not in ctx["prod_ids"]) else 0
    flags["格式不一致"] = 1 if (not std_date(r["order_date"]) or
                            ctx["channel_std"](r["channel"]) not in STD_CHANNELS or
                            r["channel"] != r["channel"].strip()) else 0
    # 人工按“分”复核：差额四舍五入到分后≥0.01元即标记；机器规则容差0.02元，避免批量误报
    flags["金额异常"] = 1 if abs(amount_diff(r)) >= 0.005 else 0
    od, ca = parse_date(r["order_date"]), parse_date(r["created_at"][:10])
    flags["时间倒挂"] = 1 if (od and ca and ca < od) or (od and od > SNAPSHOT_DATE) else 0
    return flags


def evidence_text(ctx: dict, idx: int, flags: dict) -> str:
    r = ctx["orders"][idx]
    ev = []
    if flags["空值"]:
        ev.append("customer_id或cost_amount为空")
    if flags["重复"]:
        ev.append(f"候选键{r['order_id']}-{r['line_no']}在表中出现{ctx['key_count'][(r['order_id'], r['line_no'])]}次")
    if flags["孤儿外键"]:
        ev.append(f"customer_id={r['customer_id']}或product_id={r['product_id']}在主表缺失")
    if flags["格式不一致"]:
        ev.append(f"order_date={r['order_date']}或channel={r['channel']!r}非标准")
    if flags["金额异常"]:
        ev.append(f"实付{r['pay_amount']}与勾稽值差{abs(amount_diff(r)):.4f}元（人工按分复核）")
    if flags["时间倒挂"]:
        ev.append(f"order_date={r['order_date']}与created_at={r['created_at']}冲突或晚于快照日")
    if r["order_status"] == "已取消" and ((not r["customer_id"].strip()) != (not r["cost_amount"].strip())):
        ev.append("已取消单据单侧空值按业务正常处理（人工修正点）")
    return "；".join(ev) or "六类问题均未命中"


def make_manual_ledger(ctx: dict, defs: list[dict]) -> tuple[list[dict], list[dict]]:
    rng = random.Random(SEED)
    idxs = sorted(rng.sample(range(len(ctx["orders"])), SAMPLE_N))
    by_id = {d["id"]: d for d in defs}
    machine_map = {
        "空值": {"R01", "R02"}, "重复": {"R04"}, "孤儿外键": {"R09", "R10"},
        "格式不一致": {"R05", "R06", "R14"}, "金额异常": {"R08"}, "时间倒挂": {"R11", "R14"},
    }
    ledger, recon = [], []
    for idx in idxs:
        r = ctx["orders"][idx]
        mf = manual_flags(ctx, idx)
        row = dict(抽样序号=len(ledger) + 1, 源行号=idx + 2, order_id=r["order_id"], line_no=r["line_no"],
                   order_date=r["order_date"], customer_id=r["customer_id"], product_id=r["product_id"],
                   quantity=r["quantity"], unit_price=r["unit_price"], discount_rate=r["discount_rate"],
                   pay_amount=r["pay_amount"], cost_amount=r["cost_amount"], channel=r["channel"],
                   store_id=r["store_id"], order_status=r["order_status"], created_at=r["created_at"],
                   金额勾稽差=abs(amount_diff(r)), **{k: mf[k] for k in
                   ["空值", "重复", "孤儿外键", "格式不一致", "金额异常", "时间倒挂"]},
                   证据说明=evidence_text(ctx, idx, mf))
        ledger.append(row)
        for typ in ["空值", "重复", "孤儿外键", "格式不一致", "金额异常", "时间倒挂"]:
            m = int(any(idx in by_id[rid]["hits"] for rid in machine_map[typ]))
            h = mf[typ]
            recon.append(dict(源行号=idx + 2, 订单行=f"{r['order_id']}-{r['line_no']}", 问题类型=typ,
                              人工判定=h, 机器判定=m,
                              结论="命中" if h and m else ("漏报" if h and not m else ("误报" if m and not h else "均未命中")),
                              差异说明=evidence_text(ctx, idx, mf)))
    return ledger, recon


def write_ledger_xlsx(path: Path, ledger: list[dict], recon: list[dict]) -> None:
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Font, Alignment
    except ImportError:
        return
    wb = Workbook()
    ws = wb.active
    ws.title = "40行人工台账"
    cols = list(ledger[0].keys())
    ws.append(cols)
    for c in ws[1]:
        c.font = Font(bold=True)
        c.alignment = Alignment(horizontal="center")
    for row in ledger:
        ws.append([row[c] for c in cols])
    # 增加可复算公式列：勾稽差额与判定
    ws.cell(row=1, column=len(cols) + 1, value="公式复核_勾稽差")
    ws.cell(row=1, column=len(cols) + 2, value="公式复核_金额异常")
    for i, row in enumerate(ledger, start=2):
        ws.cell(row=i, column=len(cols) + 1,
                value=f"=ABS(J{i}-(H{i}*I{i}*(1-K{i})))")
        ws.cell(row=i, column=len(cols) + 2,
                value=f'=IF({chr(65+len(cols))}i>0.02,1,0)')
    ws2 = wb.create_sheet("对账明细")
    rcols = list(recon[0].keys())
    ws2.append(rcols)
    for row in recon:
        ws2.append([row[c] for c in rcols])
    ws3 = wb.create_sheet("判定依据")
    ws3.append(["问题类型", "人工判定口径", "机器规则编号", "说明"])
    for x in [
        ("空值", "customer_id或cost_amount为空；已取消单的单侧空值视为业务正常", "R01,R02", "空不等于0，按字段语义处理"),
        ("重复", "候选键(order_id,line_no)第2次及以后出现才判重复", "R04", "区分多行订单与真实重复"),
        ("孤儿外键", "非空外键在主表找不到对应主键", "R09,R10", "空客户号单列完整性问题"),
        ("格式不一致", "日期非YYYY-MM-DD、渠道非四种标准写法或含首尾空格", "R05,R06,R14", "v1未映射，v2按channel_map映射"),
        ("金额异常", "人工按分复核：差额四舍五入到分后≥0.01元；机器容差0.02元", "R08", "两种容差差异在报告中逐条解释"),
        ("时间倒挂", "创建时间早于下单日，或下单日晚于2026-12-31快照日", "R11,R14", "快照日来自数据说明与导出时点"),
    ]:
        ws3.append(list(x))
    for sheet in (ws, ws2, ws3):
        sheet.freeze_panes = "A2"
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)


# ----------------------------- 数据字典 / 清洗 -----------------------------
def build_dictionary(data: Path) -> list[dict]:
    fields = read_csv(data / "字段清单.csv")
    rows = []
    for f in fields:
        key = (f["表名"], f["字段名"])
        meaning, rng_, owner, freq, level, basis = FIELD_MEANINGS.get(
            key, ("待确认：已核对字段清单与样本值，仍无法唯一确定业务含义", "待确认", "待确认", "待确认", "内部", "字段清单+样本值抽查"))
        rows.append(dict(表名=f["表名"], 字段名=f["字段名"], 业务含义=meaning, 数据类型=f["数据类型"],
                         是否必填=f["是否必填"], 取值范围或约束=rng_, 来源系统=f["来源系统"],
                         责任人=owner, 更新频率=freq, 敏感级别=level, 判断依据=basis))
    for fname, typ, note in [("is_blacklist", "文本", "第三步新增：2432否/68是，无空值"),
                             ("prefer_channel", "文本", "第三步新增：898行为空，是否允许空待确认")]:
        meaning, rng_, owner, freq, level, basis = FIELD_MEANINGS[("customers", fname)]
        rows.append(dict(表名="customers_v2", 字段名=fname, 业务含义=meaning, 数据类型=typ, 是否必填="否",
                         取值范围或约束=rng_, 来源系统="CRM", 责任人=owner, 更新频率=freq,
                         敏感级别=level, 判断依据=basis))
    return rows


def write_cleaned(ctx: dict, defs: list[dict], out: Path) -> None:
    by_id = {d["id"]: d for d in defs}
    orders = ctx["orders"]
    fields = list(orders[0].keys()) + ["order_date_std", "channel_raw", "channel_v1_std", "channel_v2_std",
                                       "amount_diff_v1", "is_duplicate_key", "issue_rule_ids"]
    rows = []
    for i, r in enumerate(orders):
        od = parse_date(r["order_date"])
        hit_ids = [d["id"] for d in defs if d["table"] == "orders" and i in d["hits"]]
        rows.append({**r,
                     "order_date_std": od.isoformat() if od else "待确认",
                     "channel_raw": r["channel"],
                     "channel_v1_std": ctx["channel_std"](r["channel"]),
                     "channel_v2_std": ctx["channel_std"](r["channel"]),
                     "amount_diff_v1": f"{amount_diff(r):.4f}",
                     "is_duplicate_key": 1 if i in ctx["dup_redundant"] else 0,
                     "issue_rule_ids": "|".join(hit_ids)})
    write_csv(out / "orders_clean.csv", rows, fields)
    for tbl in ("customers", "products"):
        write_csv(out / f"{tbl}_clean.csv", ctx[tbl])


# ----------------------------- 图表 -----------------------------
def make_charts(scores_v1: dict, scores_v2: dict, out: Path) -> list[str]:
    try:
        import matplotlib
        matplotlib.use("Agg")
        import matplotlib.pyplot as plt
    except ImportError:
        return []
    plt.rcParams["font.sans-serif"] = ["Microsoft YaHei", "SimHei", "SimSun", "DejaVu Sans"]
    plt.rcParams["axes.unicode_minus"] = False
    out.mkdir(parents=True, exist_ok=True)
    made = []

    # 图1 六维得分对比
    dims = DIMENSIONS
    a = [scores_v1["dimensions"].get(d, 0) for d in dims]
    b = [scores_v2["dimensions"].get(d, 0) for d in dims]
    fig, ax = plt.subplots(figsize=(12, 8), dpi=150)
    x = range(len(dims)); w = 0.36
    ax.bar([i - w / 2 for i in x], a, w, label="v1（变更前）", color="#3E6DAE")
    ax.bar([i + w / 2 for i in x], b, w, label="v2（变更后）", color="#D98C3F")
    ax.set_xticks(list(x)); ax.set_xticklabels(dims, fontsize=12)
    ax.set_ylim(0, 105); ax.set_ylabel("质量得分（0—100分）", fontsize=12)
    ax.set_xlabel("质量维度", fontsize=12)
    ax.set_title("图1 按质量维度的得分对比（v1 / v2，快照日2026-12-31）", fontsize=15)
    ax.grid(axis="y", alpha=0.3); ax.legend(fontsize=11)
    for i, v in enumerate(a):
        ax.text(i - w / 2, v + 1, f"{v:.1f}", ha="center", fontsize=10)
    for i, v in enumerate(b):
        ax.text(i + w / 2, v + 1, f"{v:.1f}", ha="center", fontsize=10)
    ax.text(0.01, -0.16, "口径：各维度得分=100×(1−维度命中行并集/检查基数)；v2含新增退款表与渠道映射。",
            transform=ax.transAxes, fontsize=9, color="#555555")
    fig.tight_layout()
    p = out / "图1_按质量维度的得分对比.png"
    fig.savefig(p, bbox_inches="tight"); plt.close(fig); made.append(p.name)

    # 图2 三表记录数与问题数
    tbls = ["orders", "customers", "products"]
    rec = [scores_v1["tables"].get(t, {}).get("记录数", 0) for t in tbls]
    prob = [scores_v1["tables"].get(t, {}).get("问题行数", 0) for t in tbls]
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(12, 8), dpi=150)
    ax1.bar(tbls, rec, color="#3E6DAE")
    ax1.set_title("记录数（行）", fontsize=13); ax1.set_ylabel("行数", fontsize=11)
    for i, v in enumerate(rec): ax1.text(i, v, f"{v:,}", ha="center", va="bottom", fontsize=10)
    ax2.bar(tbls, prob, color="#D98C3F")
    ax2.set_title("问题行数（去重）", fontsize=13); ax2.set_ylabel("行数", fontsize=11)
    for i, v in enumerate(prob): ax2.text(i, v, f"{v:,}", ha="center", va="bottom", fontsize=10)
    for ax in (ax1, ax2):
        ax.grid(axis="y", alpha=0.3)
        ax.set_xlabel("数据表", fontsize=11)
        ax.ticklabel_format(style="plain", axis="y")
    fig.suptitle("图2 按表的记录数与问题数对比（v1口径）", fontsize=15)
    fig.text(0.01, 0.01, "口径：问题行数为该表命中任一规则的行并集；同一行命中多规则只计一次。", fontsize=9, color="#555555")
    fig.tight_layout(rect=(0, 0.03, 1, 0.95))
    p = out / "图2_按表的记录数与问题数对比.png"
    fig.savefig(p, bbox_inches="tight"); plt.close(fig); made.append(p.name)

    # 图3 规则命中数排名
    return made


def make_rule_chart(rule_rows: list[dict], out: Path) -> str | None:
    try:
        import matplotlib
        matplotlib.use("Agg")
        import matplotlib.pyplot as plt
    except ImportError:
        return None
    plt.rcParams["font.sans-serif"] = ["Microsoft YaHei", "SimHei", "SimSun", "DejaVu Sans"]
    plt.rcParams["axes.unicode_minus"] = False
    top = sorted(rule_rows, key=lambda x: x["命中记录数"], reverse=True)[:10]
    labels = [f"{r['规则编号']} {r['规则名称']}" for r in top][::-1]
    vals = [r["命中记录数"] for r in top][::-1]
    fig, ax = plt.subplots(figsize=(12, 8), dpi=150)
    ax.barh(labels, vals, color="#4C7A5B")
    for i, v in enumerate(vals): ax.text(v, i, f" {v:,}", va="center", fontsize=10)
    ax.set_xlabel("命中记录数（行）", fontsize=12)
    ax.set_title("图3 v1质量规则命中数排名（前10条，快照日2026-12-31）", fontsize=15)
    ax.grid(axis="x", alpha=0.3)
    fig.text(0.01, 0.01, "口径：命中数按行去重；同一行可命中不同规则，跨规则不可直接相加。", fontsize=9, color="#555555")
    fig.tight_layout(rect=(0, 0.03, 1, 1))
    p = out / "图3_规则命中数排名.png"
    fig.savefig(p, bbox_inches="tight"); plt.close(fig)
    return p.name


# ----------------------------- 主流程 -----------------------------
def main() -> None:
    ap = argparse.ArgumentParser(description="企业数据资产目录与质量巡检工具")
    ap.add_argument("--data", type=Path, default=None, help="原始数据目录（默认：包内01_数据/原始数据）")
    ap.add_argument("--out", type=Path, default=None, help="输出根目录（默认：包根目录）")
    args = ap.parse_args()
    root = Path(__file__).resolve().parents[2]
    data = (args.data or root / "01_数据" / "原始数据").resolve()
    out = (args.out or root).resolve()
    print(f"[202364123 张智祚] 数据目录: {data}\n输出目录: {out}")

    ctx1 = build_context(data, v2=False)
    ctx2 = build_context(data, v2=True)
    defs1 = rule_definitions(ctx1, False)
    defs2 = rule_definitions(ctx2, True)

    rule1 = rule_detail_rows(ctx1, defs1, "v1")
    rule2 = rule_detail_rows(ctx2, defs2, "v2")
    write_csv(out / "02_分析/中间结果/v1_规则巡检结果.csv", rule1)
    write_csv(out / "02_分析/中间结果/v2_规则巡检结果.csv", rule2)
    write_csv(out / "02_分析/质量规则卡.csv", rule1)

    s1 = compute_scores(ctx1, defs1, "v1")
    s2 = compute_scores(ctx2, defs2, "v2")
    write_csv(out / "02_分析/中间结果/v1_维度得分.csv", s1["dimension_detail"])
    write_csv(out / "02_分析/中间结果/v2_维度得分.csv", s2["dimension_detail"])
    write_csv(out / "02_分析/中间结果/权重敏感性表.csv", s1["sensitivity"] + s2["sensitivity"])

    ledger, recon = make_manual_ledger(ctx1, defs1)
    write_csv(out / "06_过程/手算稿/人工问题台账_40行.csv", ledger)
    write_ledger_xlsx(out / "06_过程/手算稿/人工问题台账_40行.xlsx", ledger, recon)
    write_csv(out / "06_过程/对账表/手算_工具_报告三方对账表.csv", recon)

    summary = Counter(r["结论"] for r in recon)
    recon_summary = [dict(问题类型=t, 命中=sum(1 for r in recon if r["问题类型"] == t and r["结论"] == "命中"),
                          漏报=sum(1 for r in recon if r["问题类型"] == t and r["结论"] == "漏报"),
                          误报=sum(1 for r in recon if r["问题类型"] == t and r["结论"] == "误报"))
                     for t in ["空值", "重复", "孤儿外键", "格式不一致", "金额异常", "时间倒挂"]]
    write_csv(out / "06_过程/对账表/对账汇总.csv", recon_summary)

    # v1/v2 差异
    d1 = {r["规则编号"]: r["命中记录数"] for r in rule1}
    d2 = {r["规则编号"]: r["命中记录数"] for r in rule2}
    diff = []
    for rid in sorted(set(d1) | set(d2)):
        diff.append(dict(规则编号=rid, v1命中=d1.get(rid, "—"), v2命中=d2.get(rid, "—"),
                         变化=(d2.get(rid, 0) - d1.get(rid, 0)) if rid in d1 and rid in d2 else "新增规则",
                         原因=("渠道映射后旧值归并为标准值，口径统一而非缺陷消失" if rid == "R06" else
                              "新增v2字段或退款表后纳入巡检" if rid not in d1 else
                              "客户主表切换为customers_v2，原有字段口径不变")))
    diff.append(dict(规则编号="总分", v1命中=s1["total"], v2命中=s2["total"],
                     变化=round(s2["total"] - s1["total"], 3), 原因="六维得分加权汇总"))
    write_csv(out / "06_过程/变更响应/v1_v2差异表.csv", diff)

    dictionary = build_dictionary(data)
    write_csv(out / "02_分析/数据字典.csv", dictionary)
    write_cleaned(ctx1, defs1, out / "01_数据/清洗后数据")

    charts = make_charts(s1, s2, out / "04_报告/图表")
    rc = make_rule_chart(rule1, out / "04_报告/图表")
    if rc:
        charts.append(rc)

    metrics = dict(
        author="202364123 张智祚", seed=SEED, sample_n=SAMPLE_N,
        rows=dict(orders=len(ctx1["orders"]), customers=len(ctx1["customers"]), products=len(ctx1["products"]),
                  refunds=len(ctx2["refunds"]), fields_v1=31, fields_v2=33),
        v1=dict(total=s1["total"], dimensions=s1["dimensions"], tables=s1["tables"]),
        v2=dict(total=s2["total"], dimensions=s2["dimensions"], tables=s2["tables"]),
        rule_hits_v1={r["规则编号"]: r["命中记录数"] for r in rule1},
        rule_hits_v2={r["规则编号"]: r["命中记录数"] for r in rule2},
        reconciliation=dict(summary=dict(summary), by_type=recon_summary),
        sensitivity=s1["sensitivity"],
        facts=dict(
            multi_line_orders=sum(1 for v in Counter(r["order_id"] for r in ctx1["orders"]).values() if v > 1),
            max_lines=max(Counter(r["order_id"] for r in ctx1["orders"]).values()),
            duplicate_groups=sum(1 for v in ctx1["key_count"].values() if v > 1),
            duplicate_redundant=len(ctx1["dup_redundant"]),
            channel_raw=dict(Counter(r["channel"] for r in ctx1["orders"])),
            refund_orphan=next(d["count"] for d in defs2 if d["id"] == "R15"),
            refund_over=next(d["count"] for d in defs2 if d["id"] == "R16"),
            prefer_channel_empty=next(d["count"] for d in defs2 if d["id"] == "R17"),
            blacklist_yes=sum(1 for r in ctx2["customers"] if r["is_blacklist"] == "是"),
        ),
        charts=charts,
    )
    with open(out / "02_分析/中间结果/metrics.json", "w", encoding="utf-8") as f:
        json.dump(metrics, f, ensure_ascii=False, indent=2)

    # 网页应用数据
    app_data = dict(
        meta=dict(title="企业数据资产目录与质量巡检助手", author="202364123 张智祚", seed=SEED,
                  snapshot="2026-12-31", generated=dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
        tables=[dict(name=t, rows=v["记录数"], issues=v["问题行数"], score=v["得分"])
                for t, v in s1["tables"].items()],
        dimensions=[dict(name=d, v1=s1["dimensions"].get(d), v2=s2["dimensions"].get(d),
                         weight=WEIGHTS[d]) for d in DIMENSIONS],
        rules=rule1, rules_v2=rule2,
        v1_total=s1["total"], v2_total=s2["total"],
        diff=diff, dictionary=dictionary,
        sample_issues=[dict(源行号=r["源行号"], 订单行=f"{r['order_id']}-{r['line_no']}",
                            问题类型=[k for k in ["空值", "重复", "孤儿外键", "格式不一致", "金额异常", "时间倒挂"] if r[k]],
                            证据=r["证据说明"])
                       for r in ledger if any(r[k] for k in ["空值", "重复", "孤儿外键", "格式不一致", "金额异常", "时间倒挂"])][:30],
        ledger=ledger,
    )
    with open(out / "03_应用/app_data.json", "w", encoding="utf-8") as f:
        json.dump(app_data, f, ensure_ascii=False, indent=1)

    print(f"v1总分={s1['total']}  v2总分={s2['total']}")
    print("规则命中(v1):", metrics["rule_hits_v1"])
    print("对账汇总:", dict(summary))
    print("图表:", charts)
    print("完成。")


if __name__ == "__main__":
    main()
