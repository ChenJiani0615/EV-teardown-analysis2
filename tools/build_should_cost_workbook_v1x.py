#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Should-Cost 工作簿生成器 —— **v1x**（PPC = MAT + VA，逐件 M1–M5 计价）。

**本文件是仓库内唯一的正式成本生成器。** 规则权威定义见
`.github/skills/ev-teardown-benchmark/SKILL.md` 的「Should-Cost」节与
`references/workbook-spec.md`，此处不重复，只记实现要点。

| 项 | 做法 |
|---|---|
| 价格标签 | **`Price Method` M1–M5** |
| 计入判定 | **`Counted In Total` / `Counted Amount` 两列** |
| 区间 | **`Unit Price(=Base)` + `Price Low` + `Price High` 并存** |
| 汇总 | **只对 `Counted Amount` 求和** |
| 结论 | **`4-Summary` 首行结论句 + 已锚定/全口径双数** |
| 导出 | **`PPT_EXPORT` 固定块带 `completeness`** |

三条口径决定（写在这里，避免读者自己猜）
=====================================
1. **MAT 与 VA 不重叠。** 外购件（M1/M3/M4/M5）取的是**交付价**，已含供应商加工，
   所以这些行不再生成工序行；自制件（M2）取的是**材料成本**，加工放到 `3-ProcessCost`
   的 PDC。同一笔钱只出现一次。
2. **候选统一校验。** 禁止 token/by_key 或主材质量兜底绕过目录闸门。
   取证输入与目录候选验证区间、单位、证据和适用边界后按 M1–M5 排序。
3. **VA 混合口径。** `VA = PDC已知 + (MAT未建工艺部分 × k)`；MOH 是 VA 内部拆分。
   `k` 来自 L2 校准比例，只作用于没建工序的那部分 MAT，避免与 PDC 重叠。

工程约束（吃过亏，逐条有出处）
============================
* 空价必须是空字符串 `""`，**不许写 0**：写 0 会把「缺价」伪装成「零成本」。
* 公式长度 < 8192 字符（曾出现 14995 字符单元格 → Excel 拒开，openpyxl 却读得干净）。
* 整列引用必须 `$T:$T`（带冒号）；`$T$T` 非法，Excel 拒开。
* 跨表引用带表名，列字母只从本文件 `make_cols()` 取。
* 说明文字以 `=` 开头会把 Excel 判文件非法 → 统一转全角 `＝`。
* 透视块必须配一行闭合差公式，这是唯一能抓到口径混算的机制。

用法
----
    py -3 -X utf8 tools/build_should_cost_workbook_v1x.py ^
        --bom     data/<product>/derived/<product>-leaves.csv ^
        --attrs   data/<product>/derived/<product>-attributes.csv ^
        --prices  data/<product>/derived/<product>-price-evidence.csv ^
        --catalog data/benchmark/benchmark-price-catalog-v1x.csv ^
        --product "EX90 rear inverter" ^
        --out     reports/EX90_RearInverter_ShouldCost_v1x.xlsx
"""
from __future__ import annotations

import math
import json
import argparse
import csv
import re
import sys
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

sys.path.insert(0, str(Path(__file__).resolve().parent))
from report_paths import report_path, require_new_output, save_workbook_atomic
from workbook_style import format_should_cost
from engineering_parameters import parameter_rows, material_adjustment, route_overrides, tooling_cost, homogeneous_set_price
from catalog_v1x import load_catalog, match_price  # noqa: E402
from domain_classify import (func_prefix_for, function_category, is_buy, name_subject,  # noqa: E402
                             route_for, route_strength)

# ================================================================ 样式
HDR_FILL = PatternFill("solid", fgColor="305496")
HDR_FONT = Font(name="微软雅黑", size=9, bold=True, color="FFFFFF")
BODY_FONT = Font(name="微软雅黑", size=9)
BOLD_FONT = Font(name="微软雅黑", size=9, bold=True)
TITLE_FONT = Font(name="微软雅黑", size=13, bold=True, color="1F3864")
SEC_FONT = Font(name="微软雅黑", size=11, bold=True, color="1F3864")
NOTE_FONT = Font(name="微软雅黑", size=9, color="595959")
WARN_FONT = Font(name="微软雅黑", size=9, italic=True, color="C00000")
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
STATUS_FILL = {
    "Verified": None,
    "Calculated": PatternFill("solid", fgColor="DDEBF7"),
    "Estimated": PatternFill("solid", fgColor="FFF2CC"),
    "Scenario": PatternFill("solid", fgColor="FCE4D6"),
    "Unknown": PatternFill("solid", fgColor="FCE4E4"),
}
MONEY = '#,##0.00'
KG = '0.000'
RATIO = '0.0000'
PCT = '0.0%'

# ================================================================ 参数表
# (ID, 名称, 值, 单位, 状态, 来源/说明)
PARAMS: list[tuple] = [
    # ---- 口径声明（Step 1）
    ("REPORT_DATE", "报告日期", date.today().isoformat(), "-", "Verified", "生成日"),
    ("PRICE_BASE", "价格基期", "逐行混合", "-", "Estimated", "见逐件目录 Price Year；未做跨年调整"),
    ("TARGET_YEAR", "目标年份", "未指定", "-", "Unknown", "需项目输入；当前未做跨年调整"),
    ("SCENARIO", "情景", "现状", "-", "Estimated", "竞品默认『现状』；自家产品默认『含全部措施』"),
    ("CUR", "币种", "CNY", "-", "Estimated", "目录与报告均为 CNY"),
    ("SRC_VER", "来源版本", "本次输入 + v1x 目录", "-", "Estimated", "逐件价格来源见 2-BOM"),
    # ---- 材料单价（只用于 M2 材料影子，不用于目录补位）
    ("AL_PRICE", "铝压铸合金单价", 23.9, "CNY/kg", "Estimated", "长江现货 A00 @2026-10-28"),
    ("CU_PRICE", "铜单价", 110.5, "CNY/kg", "Estimated", "长江现货 1# 电解铜 @2026-10-28"),
    ("ST_PRICE", "钢单价", 8.0, "CNY/kg", "Estimated", "冷轧/镀锌板"),
    ("PLASTIC_PRICE", "通用工程塑料单价", 25.0, "CNY/kg", "Estimated", "未单列牌号时用"),
    ("FERRITE_PRICE", "铁氧体单价", 30.0, "CNY/kg", "Estimated", "烧结磁芯"),
    ("ELASTOMER_PRICE", "弹性体单价", 32.0, "CNY/kg", "Estimated", "TPV/TPS"),
    ("FOAM_PRICE", "PE 泡棉单价", 15.0, "CNY/kg", "Estimated", "模切片"),
    ("ADHESIVE_PRICE", "胶粘剂单价", 60.0, "CNY/kg", "Estimated", "结构胶/密封胶同价"),
    ("MAT_PRICE_LOW_RATIO", "M2 材料价 Low 系数", 0.8, "-", "Estimated", "规划敏感性假设，待材料采购价校准"),
    ("MAT_PRICE_HIGH_RATIO", "M2 材料价 High 系数", 1.3, "-", "Estimated", "规划敏感性假设，待材料采购价校准"),
    # ---- 设备与人工费率（工序表用）
    ("RATE_CAST", "压铸机综合费率", 180.0, "CNY/h", "Estimated", "全包费率；口径须与报告一致"),
    ("RATE_STAMP", "冲压机综合费率", 95.0, "CNY/h", "Estimated", "同上"),
    ("RATE_CNC", "CNC / 清洗综合费率", 110.0, "CNY/h", "Estimated", "同上"),
    ("RATE_INJ", "注塑机综合费率", 120.0, "CNY/h", "Estimated", "同上"),
    ("RATE_ASSY", "装配工位综合费率", 75.0, "CNY/h", "Estimated", "同上"),
    ("RATE_TEST", "测试工位综合费率", 90.0, "CNY/h", "Estimated", "同上"),
    ("PLATE_PRICE", "电镀外协单价", 22.0, "CNY/kg", "Estimated", "按净重计价"),
    # ---- VA（Step 5）
    ("K_VA_LOW", "VA/MAT 比例 k（Low）", 0.080, "-", "Estimated", "校准文件 B 节：k 8.0%–12.2%"),
    ("K_VA_BASE", "VA/MAT 比例 k（Base）", 0.096, "-", "Estimated", "中位 9.6%，n=6"),
    ("K_VA_HIGH", "VA/MAT 比例 k（High）", 0.122, "-", "Estimated", ""),
    ("MOH_RATIO", "MOH/MAT", 0.012, "-", "Estimated",
     "★ 只用于把 VA 拆成 PDC 与 MOH，不得在 VA 之上再叠一层"),
    # ---- Legacy disabled reserve parameters (schema compatibility only)
    ("S_CHEM", "停用：历史隐含件比例（兼容字段）", 0.0, "-", "Calculated", "完整拆解默认不补偿；有证据的遗漏物料单独列入 BOM"),
    ("S_CHEM_LOW", "停用：历史隐含件比例（兼容字段）", 0.0, "-", "Calculated", "完整拆解默认不补偿；有证据的遗漏物料单独列入 BOM"),
    ("S_CHEM_HIGH", "停用：历史隐含件比例（兼容字段）", 0.0, "-", "Calculated", "完整拆解默认不补偿；有证据的遗漏物料单独列入 BOM"),
    ("S_FAST", "停用：历史隐含件比例（兼容字段）", 0.0, "-", "Calculated", "完整拆解默认不补偿；有证据的遗漏物料单独列入 BOM"),
    ("S_FAST_LOW", "停用：历史隐含件比例（兼容字段）", 0.0, "-", "Calculated", "完整拆解默认不补偿；有证据的遗漏物料单独列入 BOM"),
    ("S_FAST_HIGH", "停用：历史隐含件比例（兼容字段）", 0.0, "-", "Calculated", "完整拆解默认不补偿；有证据的遗漏物料单独列入 BOM"),
    # ---- 阈值（Step 7）
    ("TH_M5_L1", "结论等级 1 的非锚定占比上限", 0.15, "-", "Estimated", "★ 经验设定，待校准"),
    ("TH_M5_L3", "结论等级 3 的非锚定占比下限", 0.40, "-", "Estimated", "★ 经验设定，待校准"),
    ("RANGE_MAX_RATIO", "区间可用上限（High/Low）", 1.5, "倍", "Estimated",
     "≤ 取均值；> 取几何均值并标『区间暂估』"),
    ("WIDE_RATIO", "宽区间阈值（High/Low）", 10.0, "倍", "Estimated", "> 标 [宽>10×] 并进待取证前 5"),
]
PV = {p[0]: p[2] for p in PARAMS}


# ================================================================ 列定义（单一真源）
def make_cols(spec: list[tuple[str, str, int]]) -> tuple[list[str], list[int], dict[str, str]]:
    keys = [k for k, _, _ in spec]
    return ([lab for _, lab, _ in spec], [w for _, _, w in spec],
            {k: get_column_letter(i) for i, k in enumerate(keys, start=1)})


BOM_SPEC = [
    ("level", "Level", 24), ("part", "Part No", 16), ("name", "Name / Model", 30),
    ("rowtype", "Row Type", 9), ("func", "Function", 7), ("cat", "Category", 13),
    ("makebuy", "Make/Buy", 9), ("bucket", "Cost Bucket", 13),
    ("qty", "Qty per Unit", 8), ("netwt", "Net Weight (kg)", 10),
    ("qty_basis", "Quantity Basis", 13), ("qty_ev", "Quantity Evidence", 22),
    ("price", "Unit Price (= Base)", 12), ("p_low", "Price Low", 10),
    ("p_high", "Price High", 10), ("method", "Price Method", 9),
    ("price_basis", "Unit Price Basis", 58), ("price_ev", "Price Evidence", 22),
    ("fit", "Fit Check", 13), ("price_date", "Price Date", 10),
    ("purch_qty", "Purchase Qty", 10), ("deliv", "Delivery Term", 14),
    ("tooling_in", "Tooling In Price", 9),
    ("counted", "Counted In Total", 9), ("counted_amt", "Counted Amount", 13),
    ("counted_note", "Counted Note", 30),
    ("amt_low", "Amt Low", 10), ("amt_high", "Amt High", 10),
    ("valid", "Valid Interval", 10), ("physical_mass", "Physical Mass per Unit (kg)", 12),
    ("mass_status", "Mass Boundary", 16),
    ("record_id", "Record ID", 20), ("parent_part", "Parent Part No", 20),
    ("parent_record", "Parent Record ID", 20),
    ("has_l0", "Has L0 Route", 10),
]

PROC_SPEC = [
    ("step", "Step", 6), ("part", "Part No", 16), ("proc", "Process", 20),
    ("cat", "Category", 8), ("bearer", "Cost Bearer", 10), ("site", "Site", 10),
    ("cycle", "Cycle (s)", 10), ("cycle_basis", "Cycle Basis", 14),
    ("rate", "Machine Rate", 11), ("rate_basis", "Rate Basis", 20),
    ("cons", "Consumable", 11), ("yld", "Step Yield", 9),
    ("direct", "Step Direct (CNY)", 13), ("cumul", "Cumulative Cost (CNY)", 14),
    ("is_last", "Is Last Step (Y/N)", 11), ("strength", "Route Strength", 12),
    ("input_valid", "Step Inputs Valid", 12), ("chain_valid", "Route Valid", 12),
    ("active", "Included In PPC", 12), ("ready", "Required Step Valid", 14),
    ("bom_row", "Source BOM Row", 12),
    ("scene_low", "Process Amt Low", 13), ("scene_base", "Process Amt Base", 13),
    ("scene_high", "Process Amt High", 13),
    ("pieces", "Pieces per Cycle", 13), ("tooling_unit", "Separate Tooling per Good Unit", 18),
    ("tooling_basis", "Tooling Evidence", 45),
]

VA_SPEC = [
    ("item", "VA 项", 32), ("block", "分块", 13),
    ("low", "金额 Low", 12), ("base", "金额 Base", 12), ("high", "金额 High", 12),
    ("level", "方法层级", 9), ("site", "Site", 11),
    ("basis", "依据", 52), ("src", "来源", 26),
]

OPP_SPEC = [
    ("id", "ID", 6), ("title", "题目", 24), ("now", "现有方案", 22),
    ("alt", "替代方案", 22), ("mech", "工程依据", 26),
    ("gross", "毛潜力 (CNY/pc)", 13), ("effort", "Effort (CNY/pc)", 13),
    ("net", "净潜力 (CNY/pc)", 12),
    ("mat_imp", "MAT Impact", 10), ("va_imp", "VA Impact", 10),
    ("tool_imp", "Tooling Impact", 11),
    ("in_dtc", "已在 DtC", 9), ("in_rpp", "已在 RPP", 9),
    ("phase", "Phase 增量", 11), ("mech_tag", "降本机制", 14),
    ("dedup", "防重复计数组", 12), ("hg", "HG", 6),
    ("conf", "证据可信度", 13), ("risk", "风险", 18),
    ("weeks", "验证周期", 9), ("status", "状态", 22), ("prio", "优先级", 8),
]

SENS_SPEC = [
    ("drv", "驱动因素", 26), ("pbase", "基准值", 16),
    ("low", "Low", 16), ("base", "Base", 16), ("high", "High", 18),
    ("impact", "影响额（绝对值）", 15), ("share", "影响占比", 10),
    ("dir", "方向", 18), ("note", "说明", 46), ("src", "来源参数", 22),
]

EVD_SPEC = [
    ("item", "项", 20), ("content", "内容", 56), ("src", "来源/位置", 30),
    ("status", "状态", 11), ("conf", "置信度", 9),
    ("impact", "影响成本项", 16), ("todo", "待确认问题", 42), ("owner", "负责人", 10),
]


# ================================================================ 读数据
SPLIT_COLS = ["AL (kg)", "CU (kg)", "STEEL (kg)", "PLASTIC (kg)", "ELASTOMER (kg)",
              "FERRITE (kg)", "FOAM (kg)", "ADHESIVE (kg)", "OTHER (kg)"]
SPLIT_PARAM = {"AL (kg)": "AL_PRICE", "CU (kg)": "CU_PRICE", "STEEL (kg)": "ST_PRICE",
               "PLASTIC (kg)": "PLASTIC_PRICE", "ELASTOMER (kg)": "ELASTOMER_PRICE",
               "FERRITE (kg)": "FERRITE_PRICE", "FOAM (kg)": "FOAM_PRICE",
               "ADHESIVE (kg)": "ADHESIVE_PRICE", "OTHER (kg)": "PLASTIC_PRICE"}


def _f(v) -> float | None:
    v = (v or "").strip() if isinstance(v, str) else ""
    try:
        return float(v) if v and math.isfinite(float(v)) else None
    except ValueError:
        return None


def load_leaves(path: Path) -> list[dict]:
    """读叶件清单。允许 Total Weight 为空（标准件：质量已被父件合并，这是正确口径）。"""
    out = []
    with path.open(encoding="utf-8-sig", newline="") as f:
        for source_row, r in enumerate(csv.DictReader(f), start=2):
            raw_qty = _f(r.get("Quantity"))
            qty_valid = raw_qty is not None and math.isfinite(raw_qty) and raw_qty > 0
            qty = raw_qty if qty_valid else 1.0
            raw_part = (r.get("CS Part") or "").strip()
            def weight(key):
                raw=(r.get(key) or "").strip()
                if not raw or raw.lower() in ("unknown","n/a","na","未知","—","-"):
                    return None
                val=_f(raw)
                if val is None or val<0:
                    raise ValueError(f"invalid BOM mass at row {source_row}: {key}")
                return val
            tw,pw,fw=(weight(k) for k in ("Total Weight (kg)","Part Weight","Fastener Weight"))
            basis = (r.get("Part Weight Basis") or "per-unit").strip().lower()
            if basis not in ("per-unit", "row-total"):
                raise ValueError("unknown Part Weight Basis at row " + str(source_row))
            mass_basis = r.get("Mass Accounting") or "unknown"
            if basis == "row-total" and pw is not None:
                pw = pw / qty if qty_valid else None
            if fw and ((r.get("Fastener Weight Role") or "").lower() != "reference" or not (r.get("Mass Evidence") or "").strip()):
                mass_basis = "unresolved fastener mass"
            if pw is None and tw is not None and not fw and qty_valid:
                pw = tw / qty
            if not qty_valid and pw is not None:
                mass_basis = "unresolved quantity for mass"
            out.append({
                "part": raw_part or f"UNIDENTIFIED-ROW-{source_row}",
                "id_assumed": not bool(raw_part),
                "name": (r.get("Name") or "").strip(),
                "qty": qty,
                "qty_assumed": not qty_valid,
                "qty_raw": r.get("Quantity"),
                "qty_basis": (r.get("Quantity Basis") or r.get("Qty Basis") or "").strip(),
                "net_weight": pw,
                "total_weight": tw if tw is not None else (pw * qty if pw is not None else None),
                "record_id": (r.get("Record ID") or raw_part or f"ROW-{source_row}").strip(),
                "source_row": r.get("Source Row") or source_row,
                "source_path": r.get("Source Path") or "",
                "mass_basis": mass_basis,
                "mass_evidence": r.get("Mass Evidence") or "",
                "raw_mass_basis": r.get("Raw Part Weight Basis") or basis,
                "record_role": r.get("Record Role") or "",
                "parent_record": r.get("Parent Record ID") or "",
                "group": (r.get("Material Group") or "").strip(),
                "species": (r.get("Material Species") or "").strip(),
                "length": _f(r.get("Length")) or 0.0,
                "width": _f(r.get("Width")) or 0.0,
                "itf": _f(r.get("Number of Interface")) or 0.0,
                "ptype": (r.get("Part Type") or "").strip(),
                "parent": (r.get("Parent Part No") or "").strip(),
            })
    by_id = {}
    by_part = {}
    for lf in out:
        if lf["record_id"] in by_id:
            raise ValueError("ambiguous duplicate CS Part: provide unique Record ID")
        by_id[lf["record_id"]] = lf
        by_part.setdefault(lf["part"], []).append(lf)
    for lf in out:
        current, seen = lf, set()
        while current:
            rid = current['record_id']
            if rid in seen:
                raise ValueError('cyclic BOM hierarchy')
            seen.add(rid)
            if current.get('parent_record'):
                current = by_id.get(current['parent_record'])
            else:
                candidates = by_part.get(current.get('parent'), [])
                if len(candidates) > 1:
                    raise ValueError('ambiguous parent: provide Parent Record ID')
                current = candidates[0] if candidates else None
    raw_quantities = {r["record_id"]: r["qty"] for r in out}
    def effective_qty(lf, seen):
        rid = lf["record_id"]
        if rid in seen:
            raise ValueError("cyclic BOM hierarchy")
        if lf["qty_basis"].lower() not in ("per parent", "每父件", "每上级总成"):
            return raw_quantities[rid]
        parent = by_id.get(lf["parent_record"])
        if parent is None:
            candidates = by_part.get(lf["parent"], [])
            if len(candidates) != 1:
                raise ValueError("ambiguous or missing parent for per-parent quantity: " + rid)
            parent = candidates[0]
        value=raw_quantities[rid] * effective_qty(parent, seen | {rid})
        lf["qty_context_assumed"]=bool(parent["qty_assumed"] or parent.get("qty_context_assumed"))
        return value
    quantities = {lf["record_id"]: effective_qty(lf, set()) for lf in out}
    for lf in out:
        lf["qty"] = quantities[lf["record_id"]]
        if lf.get("qty_context_assumed"):
            lf["mass_basis"]="unresolved parent quantity for mass"

    return out


def parse_material_splits(row, record_id):
    result = {}
    for key in SPLIT_COLS:
        raw = row.get(key)
        if raw is None or not str(raw).strip():
            result[key] = 0.0
            continue
        value = _f(str(raw))
        if value is None or value < 0:
            raise ValueError(f"{record_id}: invalid material split {key}; require finite nonnegative kg per piece")
        result[key] = value
    return result


def load_attrs(path: Path | None) -> dict[str, dict]:
    """读属性表。

    ★ 除已知列外的**任意附加列**都按小写列名收集进 `attrs`，供目录
      `Required Attribute` 匹配（如 `layers=4` / `thread=M5` / `vds_V=1200`）。
      这样目录加子档不必改生成器 schema——否则子档永远命中不了（曾是这样）。
    """
    if not path or not path.exists():
        return {}
    KNOWN = {"CS Part", "Procurement Object", "Bottom-up Model (Y/N)",
             "Material Split Basis", "Notes", *SPLIT_COLS}
    out: dict[str, dict] = {}
    with path.open(encoding="utf-8-sig", newline="") as f:
        rdr = csv.DictReader(f)
        extra = [c for c in (rdr.fieldnames or []) if c and c not in KNOWN]
        for r in rdr:
            part = (r.get("Record ID") or r.get("CS Part") or "").strip()
            if not part:
                continue
            a: dict[str, object] = {}
            for c in extra:
                v = (r.get(c) or "").strip()
                if not v:
                    continue
                try:
                    a[c.strip().lower()] = float(v)
                except ValueError:
                    a[c.strip().lower()] = v
            if part in out:
                raise ValueError("ambiguous duplicate attribute identity: " + part)
            out[part] = {
                "object": (r.get("Procurement Object") or "").strip(),
                "bottomup": (r.get("Bottom-up Model (Y/N)") or "").strip().upper() == "Y",
                "splits": parse_material_splits(r, part),
                "split_basis": (r.get("Material Split Basis") or "").strip(),
                "notes": (r.get("Notes") or "").strip(),
                "attrs": a,
            }
    return out


def load_prices(path: Path | None, *, strict_m5: bool = False) -> dict[str, dict]:
    """Load task-local evidence; evidence_candidate validates method and boundary."""
    if not path or not path.exists():
        return {}
    out = {}
    with path.open(encoding="utf-8-sig", newline="") as f:
        for r in csv.DictReader(f):
            p = (r.get("Record ID") or r.get("CS Part") or "").strip()
            if not p:
                continue
            if p in out:
                raise ValueError("ambiguous duplicate price identity: " + p)
            out[p] = {
                "low": _f(r.get("Price Low (CNY)")),
                "high": _f(r.get("Price High (CNY)")),
                "basis": (r.get("Price Basis") or "").strip(),
                "date": (r.get("Source Date") or "").strip(),
                "deliv": (r.get("Delivery Term") or r.get("Delivered Price Boundary") or "").strip(),
                "unit": (r.get("Basis Unit") or "CNY/piece").strip(),
                "purch_qty": (r.get("Purchase Qty") or "").strip(),
                "tooling": (r.get("Tooling In Price") or "?").strip() or "?",
                # P0-2 可选证据分级列（缺列需核对明确报价证据）
                "price_class": (r.get("Price Class") or "").strip(),
                "price_type": (r.get("Price Type") or "").strip(),
                "price_status": (r.get("Price Status") or "").strip(),
                "m5_model": (r.get("M5 Model") or "").strip(),
                "m5_breakdown": (r.get("M5 Breakdown") or "").strip(),
                "strict_m5": strict_m5,
                "set_qty": _f(r.get("Pieces per Set")),
                "set_homogeneous": (r.get("Identical Pieces per Set") or "").strip(),
                "set_basis": (r.get("Set Composition Evidence") or "").strip(),
                # P0-2 显式 Base（有明确推导的工程估价必须保留，不被 pick_base 覆盖）
                "base": _f(r.get("Price Base (CNY)")),
            }
    return out


def load_opps(path: Path | None) -> list[dict]:
    if not path or not path.exists():
        return []
    out = []
    with path.open(encoding="utf-8-sig", newline="") as f:
        for row in csv.DictReader(f):
            if not (row.get("title") or "").strip():
                continue
            out.append({
                "id": (row.get("id") or "").strip(),
                "title": (row.get("title") or "").strip(),
                "now": (row.get("now") or "").strip(),
                "alt": (row.get("alt") or "").strip(),
                "mech": (row.get("mech") or "").strip(),
                "gross": _f(row.get("gross")),
                "effort": _f(row.get("effort")),
                "mat_imp": (row.get("mat_imp") or "无").strip() or "无",
                "va_imp": (row.get("va_imp") or "无").strip() or "无",
                "tool_imp": (row.get("tool_imp") or "无").strip() or "无",
                "in_dtc": (row.get("in_dtc") or "").strip(),
                "in_rpp": (row.get("in_rpp") or "").strip(),
                "phase": (row.get("phase") or "").strip(),
                "mech_tag": (row.get("mech_tag") or "").strip(),
                "dedup": (row.get("dedup") or "").strip(),
                "hg": (row.get("hg") or "HG0").strip(),
                # ★ 外部条目一律 Hypothetical：不得从 CSV 带进 Verified
                "conf": "Hypothetical",
                "risk": (row.get("risk") or "").strip(),
                "weeks": (row.get("weeks") or "").strip(),
                "status": "Hypothetical Opportunity",
                "prio": (row.get("prio") or "中").strip(),
            })
    return out


# ================================================================ 取值规则
def pick_base(low: float | None, high: float | None) -> tuple:
    """≤ RANGE_MAX_RATIO 取均值；> 取几何均值并标『区间暂估』；> WIDE_RATIO 标 [宽>10×]。"""
    if not low or not high:
        return (low or high), ""
    ratio = high / low
    tag = ""
    if ratio > PV["WIDE_RATIO"]:
        tag = "[宽>10×]"
    elif ratio > PV["RANGE_MAX_RATIO"]:
        tag = "区间暂估"
    base = (low * high) ** 0.5 if ratio > PV["RANGE_MAX_RATIO"] else (low + high) / 2
    return base, tag


MASS_AXIS = (("metal", "mass_axis_metal"), ("aluminium", "mass_axis_metal"),
             ("aluminum", "mass_axis_metal"), ("copper", "mass_axis_metal"),
             ("steel", "mass_axis_metal"), ("plastic", "mass_axis_plastic"),
             ("polymer", "mass_axis_plastic"), ("pbt", "mass_axis_plastic"),
             ("pps", "mass_axis_plastic"), ("elastomer", "mass_axis_elastomer"),
             ("rubber", "mass_axis_elastomer"), ("tpv", "mass_axis_elastomer"),
             ("epdm", "mass_axis_elastomer"), ("foam", "mass_axis_foam"),
             ("pur", "mass_axis_foam"))


# 无分层时按材料族取单价参数。★ 必须先按族判，再回落到通用塑料价；
#   否则不锈钢螺钉、铝散热片都会被按"通用塑料 25 元/kg"计价（曾发生）。
SPECIES_PRICE = (("stainless", "ST_PRICE"), ("steel", "ST_PRICE"),
                 ("aluminium", "AL_PRICE"), ("aluminum", "AL_PRICE"),
                 ("alsi", "AL_PRICE"), ("adc", "AL_PRICE"),
                 ("copper", "CU_PRICE"), ("cu ", "CU_PRICE"),
                 ("epdm", "ELASTOMER_PRICE"), ("silicone", "ELASTOMER_PRICE"),
                 ("rubber", "ELASTOMER_PRICE"), ("tpe", "ELASTOMER_PRICE"),
                 ("tpv", "ELASTOMER_PRICE"), ("nbr", "ELASTOMER_PRICE"),
                 ("ferrite", "FERRITE_PRICE"),
                 ("foam", "FOAM_PRICE"), ("pur", "FOAM_PRICE"),
                 ("adhesive", "ADHESIVE_PRICE"), ("resin", "ADHESIVE_PRICE"),
                 ("plastic", "PLASTIC_PRICE"), ("pbt", "PLASTIC_PRICE"),
                 ("pps", "PLASTIC_PRICE"), ("pa66", "PLASTIC_PRICE"),
                 ("pa6", "PLASTIC_PRICE"), ("pom", "PLASTIC_PRICE"),
                 ("pc ", "PLASTIC_PRICE"), ("fr4", "PLASTIC_PRICE"))


def species_price_pid(group: str, species: str) -> str:
    txt = f"{group} {species}".lower()
    for k, pid in SPECIES_PRICE:
        if k in txt:
            return pid
    return "PLASTIC_PRICE"


# ★ 混合材料 / 材料未知的判定。只能用**单一材料族**做质量轴粗估：
#   若 species 是一串并列材料（如 "Copper Unknown, Plastic Unknown, Ferrite,
#   Steel Unknown"），按关键字顺序命中哪一个纯属运气——EX90 真实清单里
#   0.525 kg 的混合件曾被按 ST_PRICE 算成 4.20 元。这类行必须判为未定价。
_MULTI_SPLIT_RE = re.compile(r"[,;，；]")
# ★ 必须带词边界：`n/?a` 不带 \b 会命中 "ENAC43500" 里的 "NA"，
#   把明确的 Aluminium ENAC43500 误判成材料未知（EX90 上发生过）。
_UNKNOWN_RE = re.compile(r"unknown|未知|待确认|\bn/?a\b", re.I)


def species_families(group: str, species: str) -> list[str]:
    """把 species 文本拆成命中的材料族参数 ID 列表（去重，保序）。"""
    out: list[str] = []
    txt = f"{group} {species}".lower()
    for k, pid in SPECIES_PRICE:
        if k in txt and pid not in out:
            out.append(pid)
    return out


def mixed_species_reason(group: str, species: str) -> str:
    """返回非空串 = 该行不能按质量轴粗估，串内容即原因。"""
    txt = f"{group} {species}".strip()
    fams = species_families(group, species)
    if group.strip().lower().startswith("mixed") or "混合" in txt:
        return "材料族为「混合材料」，未做拆解分层，不能按单一材料族单价粗估"
    if _UNKNOWN_RE.search(species or "") or _UNKNOWN_RE.search(group or ""):
        return "材料族含 Unknown，未测明具体合金/牌号，不能按单一材料族单价粗估"
    if len(_MULTI_SPLIT_RE.findall(species or "")) >= 1 and len(fams) > 1:
        return (f"材料族并列 {len(fams)} 种（{'+'.join(fams)}），"
                f"未做拆解分层，不能按单一材料族单价粗估")
    return ""


def material_cost(splits: dict, net_wt: float, group: str = "",
                  species: str = "", params=None) -> tuple:
    """M2 材料成本（只算材料；加工由 3-ProcessCost 承担，绝不在此叠加）。"""
    params = PV if params is None else params
    if splits and any(not isinstance(v, (int, float)) or isinstance(v, bool)
                      or not math.isfinite(v) or v < 0 for v in splits.values()):
        return None, "材料分层无效：必须为非负有限单件质量"
    if splits and any(v > 0 for v in splits.values()):
        if any(k not in SPLIT_PARAM and v > 0 for k,v in splits.items()):
            return None, "材料分层存在未映射的材料类别"
        split_mass = sum(splits.values())
        if net_wt is not None and (not math.isfinite(net_wt) or net_wt <= 0 or
                                  abs(split_mass-net_wt) > max(1e-6, .01*net_wt)):
            return None, f"材料分层未闭合：分层 {split_mass:g} kg vs 单件净重 {net_wt:g} kg；核实口径后再估 M2"
        mat, used = 0.0, []
        for c, pid in SPLIT_PARAM.items():
            kg = splits.get(c, 0.0)
            if kg > 0:
                mat += kg * params[pid]
                used.append(c.replace(" (kg)", ""))
        if mat > 0:
            return mat, "材料分层：" + "+".join(used) + ("；净重未知，质量闭合未核验" if net_wt is None else "；分层与净重在筛查公差内")
        return None, "材料分层为 0"
    if net_wt and net_wt > 0:
        bad = mixed_species_reason(group, species)
        if bad:
            return None, bad
        pid = species_price_pid(group, species)
        return (net_wt * params[pid],
                f"无分层，按净重 × 材料族单价 {pid} = {params[pid]} 元/kg 粗估")
    return None, "无材料分层且无净重"


def process_total(routes):
    """Per-finished-unit serial yield: earlier operations bear downstream scrap."""
    total = 0.0
    for costs, yields, qty in routes:
        if len(costs) != len(yields) or not math.isfinite(qty) or qty <= 0:
            raise ValueError("invalid process quantity/route")
        cumulative = 0.0
        for cost, yld in zip(costs, yields):
            if not math.isfinite(cost) or cost < 0 or not math.isfinite(yld) or not 0 < yld <= 1:
                raise ValueError("invalid process cost/yield")
            cumulative = (cumulative + cost) / yld
        total += qty * cumulative
    return total


def valid_interval(low, base, high):
    return all(isinstance(v, (int, float)) and not isinstance(v, bool) and math.isfinite(v) and v > 0 for v in (low, base, high)) and low <= base <= high


M5_MODELS = {"cold_plate", "metal", "plastic", "fastener", "bare_pcb", "pcba",
             "semiconductor", "magnetics", "connector", "tim", "other"}


def expected_m5_model(name):
    head, _ = name_subject(name or "")
    if re.search(r"\b(?:cover|bracket|holder|clip|housing|shield|gasket|seal|adapter|support|frame|spacer)\b|盖板|支架|壳体|垫片|密封圈", head):
        # A mechanical accessory is not classified as an electronic functional part.
        return None
    rules = [
        ("cold_plate", r"cold[ -]?plate|cooling[ -]?plate|冷板|水冷板"),
        ("pcba", r"\bpcba\b|printed circuit board assembly|电路板总成"),
        ("bare_pcb", r"\bbare pcb\b|bare printed circuit board|裸板"),
        ("connector", r"\b(?:connector|terminal|wire harness)\b|连接器|端子|线束"),
        ("semiconductor", r"\b(?:mosfet|igbt|diode|semiconductor|power module|chip)\b|功率模块|半导体|芯片"),
        ("magnetics", r"\b(?:inductor|choke|transformer)\b|电感|变压器"),
        ("fastener", r"\b(?:screw|bolt|nut|washer|fastener)\b|螺钉|螺栓|螺母|紧固件"),
        ("tim", r"\b(?:thermal interface material|thermal pad|thermal grease|tim|gap filler)\b|导热垫|导热脂|导热凝胶"),
    ]
    for model,pattern in rules:
        if re.search(pattern,head):
            return model
    return None


def m5_breakdown_valid(ev, low, base, high, lf=None):
    """Validate arithmetic and structured provenance, not engineering truth."""
    model = str(ev.get("m5_model") or "").strip().lower()
    raw = ev.get("m5_breakdown")
    if not model or model not in M5_MODELS or not raw or not ev.get("purch_qty"):
        return False
    if lf:
        expected = expected_m5_model(lf.get("name") or lf.get("species"))
        if expected and model != expected:
            return False
    try:
        rows = json.loads(raw) if isinstance(raw, str) else raw
        if not isinstance(rows, list) or not rows or not all(isinstance(r, dict) for r in rows):
            return False
        categories = set()
        for row in rows:
            if not all(isinstance(row.get(k), str) and row[k].strip() for k in ("category", "name", "source", "calculation")):
                return False
            values = [row.get(k) for k in ("low", "base", "high")]
            if not all(isinstance(v, (int, float)) and not isinstance(v, bool) and math.isfinite(v) and v >= 0 for v in values) or not values[0] <= values[1] <= values[2]:
                return False
            categories.add(row["category"].strip().lower())
        if model == "cold_plate" and not {"material", "forming", "inspection"}.issubset(categories):
            return False
        totals = [sum(r[k] for r in rows) for k in ("low", "base", "high")]
        return all(math.isclose(x, y, rel_tol=1e-8, abs_tol=1e-6) for x,y in zip(totals, (low,base,high)))
    except (ValueError, TypeError, KeyError, OverflowError):
        return False


def evidence_candidate(ev, at, lf=None):
    if not ev:
        return None
    lo, hi = ev.get("low"), ev.get("high")
    base = ev.get("base")
    if base is None and valid_interval(lo, lo, hi):
        base = pick_base(lo, hi)[0]
    if not valid_interval(lo, base, hi):
        return None
    if not ev.get("basis") or not ev.get("deliv") or not ev.get("date"):
        return None
    unit = ev.get("unit", "CNY/piece").lower()
    if unit not in ("cny/piece", "cny/pc", "cny/pcs"):
        return None
    ptype = ev.get("price_type", "").strip().lower()
    status = ev.get("price_status", "").strip().lower()
    if status in ("invalid", "expired", "rejected", "superseded"):
        return None
    fit = at.get("attrs", {})
    fit_pass = str(fit.get("fit_check", "")).lower() == "pass" and all(fit.get(k) for k in ("fit_function","fit_spec","fit_volume","fit_year","fit_scope","fit_evidence"))
    quote = ptype in ("quotation", "quote", "supplier quote", "采购报价", "报价", "invoice", "contract")
    # Legacy input requires identifiable quotation evidence, never an implicit M1.
    legacy_quote = not ptype and any(t in ev["basis"].lower() for t in ("supplier quote", "quotation", "发票", "合同", "供应商报价", "供应商邮件报价"))
    if (quote or legacy_quote) and ev.get("purch_qty") and status not in ("estimated", "assumed", "draft"):
        method = "M1"
    elif ptype in ("comparable market price", "comparable market") and fit_pass:
        method = "M3"
    elif ptype in ("parametric estimate", "unsupported assumption", "规划暂估", "工程估价", "comparable market price", "comparable market"):
        method = "M5"
    else:
        return None
    structured = False
    if method == "M5":
        structured = m5_breakdown_valid(ev, lo, base, hi, lf)
        if (ev.get("strict_m5") or ev.get("m5_model") or ev.get("m5_breakdown")) and (not structured or ev.get("base") is None):
            return None
    detail = ("；M5 model=" + str(ev.get("m5_model")) + "；breakdown=" + json.dumps(json.loads(ev["m5_breakdown"]) if isinstance(ev["m5_breakdown"],str) else ev["m5_breakdown"], ensure_ascii=False) if structured else "；旧输入：未核验结构化参数" if method == "M5" else "")
    return dict(method=method, low=lo, base=base, high=hi, complete=True,
                basis=("[规划暂估，非采购报价] " if method == "M5" else "") + ev["basis"] + detail,
                ev="取证价表", date=ev["date"], deliv=ev["deliv"], purch_qty=ev.get("purch_qty", ""),
                tooling=ev.get("tooling", "?"), tier="", fit=method + "·证据输入", reason="")


def resolve_price(lf, at, ev, catalog):
    """Validate candidates once, then select M1 > M2 > M3/M4 > reasoned M5 > proxy M5."""
    ev = homogeneous_set_price(ev) if ev else None
    supplied = evidence_candidate(ev, at, lf)
    if supplied and supplied["method"] == "M1":
        return supplied
    default = _resolve_default(lf, at, catalog)
    if ev and not supplied:
        default["basis"] += "；本次输入估价未通过证据/结构化推导检查，不得冒充有效报价"
    if valid_interval(default.get("low"), default.get("base"), default.get("high")):
        if default["method"] in ("M2", "M3", "M4"):
            rank = {"M1":0,"M2":1,"M3":2,"M4":3,"M5":4}
            return supplied if supplied and rank[supplied["method"]] < rank[default["method"]] else default
        if supplied:
            return supplied
        return default
    if supplied:
        return supplied
    if ev:
        default["reason"] += "；输入价格未通过区间/证据/单位校验，须补价"
        default["basis"] += "；" + default["reason"]
    return default


def _resolve_default(lf, at, catalog):
    params = at.get("_parameters", PV)
    material_issue = ""
    # ---- M2 材料影子（仅自制候选；材料成本 ≠ 交付价 → complete=False）
    # ★ 硬闸门：没有名字/型号时 is_buy("") 恒为 False，会把**每一行**都当成自制件，
    #   于是 PCB 被按塑料价 25 元/kg 算成 0.58 元（EX90 真实清单上发生过）。
    #   无名称时必须有材料分层、或属性表明确写了自制件，才允许走 M2。
    named = bool((lf["name"] or "").strip())
    claims_make = at.get("object", "").strip().startswith("自制")
    has_splits = bool(at.get("splits") and any(v > 0 for v in at["splits"].values()))
    # ★ EE 类别（电子总成/端子/传感器等外购件）即使属性表给了材料分层也**绝不走 M2**：
    #   它们的价值在功能与供应链，不在原料 kg；分层仅作结构对照。若按分层材料成本出价
    #   会系统性严重低估（EX90 端子曾因 OTHER 按 25 元/kg 被算成零头）。EE 件只能走
    #   取证价 / 目录面积或件价，否则留白——「宁可粗，不可假」的反面：假精度不如留白。
    ee_tokens = ("pcb", "pcba", "connector", "terminal", "sensor", "capacitor",
                 "mosfet", "igbt", "diode", "fuse", "wire harness", "mcu", "pmic",
                 "电路板", "连接器", "端子", "传感器", "电容", "芯片")
    # Parent context after the comma is not the physical object.
    head, _ = name_subject(lf.get("name") or "")
    ee_text = " ".join((lf.get("group") or "", lf.get("species") or "", head)).lower()
    is_ee = (lf.get("group") or "").strip().lower().startswith("ee") or any(
        token in ee_text for token in ee_tokens)
    if (not is_buy(lf["name"]) and not is_ee
            and (claims_make or at.get("bottomup"))):
        mat, why = material_cost(at.get("splits", {}), lf["net_weight"],
                                 lf.get("group", ""), lf.get("species", ""), params=params)
        if mat:
            pa=at.get("attrs", {})
            mat, loss_basis = material_adjustment(mat,pa)
            return {"method": "M2", "low": mat * params["MAT_PRICE_LOW_RATIO"],
                    "high": mat * params["MAT_PRICE_HIGH_RATIO"],
                    "base": mat, "complete": False,
                    "basis": (f"[假设] 材料单价不确定区间 {params['MAT_PRICE_LOW_RATIO']}–"
                              f"{params['MAT_PRICE_HIGH_RATIO']}×；{why}；{loss_basis}；加工见 3-ProcessCost"),
                    "ev": "材料分层 / 净重", "date": "", "deliv": "本厂", "purch_qty": "",
                    "tooling": "?", "tier": "", "fit": "材料", "reason": ""}
        material_issue = why

    # ---- 目录匹配（M3 / M4 / M5）
    # ★ 件名为空时回落到 species 首段：EX90 真实清单只有 Material Species 没有 Name，
    #   而 species 里的 "PCB" / "Capacitor" 正是目录的 Match Head Prefix。
    head = (lf["name"] or "").split(",")[0].strip().lower()
    if not head:
        head = (lf["species"] or "").split(",")[0].strip().lower()
    ctx = {"net_weight": lf["net_weight"], "length": lf["length"], "width": lf["width"]}
    # ★ 必须把属性表的附加列传进去，否则目录 49 个子档永远不可能命中（曾是这样：
    #   传空 dict → 子档 Required Attribute 全部"未知" → 全部退父档，分层信息白填）
    hit = match_price(head, lf["species"], at.get("attrs", {}) or {}, ctx, catalog)
    if hit:
        basis = hit["basis"] + ("；M2 未采用：" + material_issue if material_issue else "")
        fit = "子档命中" if hit["subtier"] else "父档命中"
        # ★ 父档本有子档、本件却落在父档 = 属性缺失（层数/铜厚/螺纹/引脚数未知）。
        #   这时用的是**通用档**价，属假设，Basis 必须以 `[假设]` 开头，
        #   否则读者会把"4 层通用面积价"当成"这块板的实测档位"。
        kids = catalog["by_parent"].get(hit["key"]) or []
        if not hit["subtier"] and kids:
            reqs = sorted({r["req_attr"].split("=")[0].split(">")[0].split("<")[0].strip()
                           for r in kids if r["req_attr"]})
            missing = [k for k in reqs
                       if (at.get("attrs", {}) or {}).get(k.lower()) in (None, "")]
            if missing:
                basis = (f"[假设] 属性缺失({'.'.join(missing)})，按父档通用价 {hit['key']}；"
                         + basis)
                fit = "父档回退（属性缺失）"
        method = "M5" if fit.startswith("父档回退") else hit["method"]
        # ★ 换算口径必须写进 Fit：目录行是 CNY/kg 或 CNY/m2 时，件价是**乘出来**的，
        #   不是目录直接给的件价；Anchor=envelope 的行更只是工程包络。读者必须一眼
        #   看出这一行是「同族档 + 换算」还是「同族档实测件价」。
        _bu = hit["row"]["basis_unit"].lower()
        if "/kg" in _bu:
            fit += "·按净重换算"
        elif "/m2" in _bu or "/m²" in _bu:
            fit += "·按面积换算"
        if hit["row"]["anchor"].lower() == "envelope":
            fit += "·工程包络"
        if method == "M3":
            fit_attrs = at.get("attrs", {}) or {}
            fit_value = str(fit_attrs.get("fit_check", "")).lower()
            required_fit = ("fit_function", "fit_spec", "fit_volume", "fit_year",
                            "fit_scope", "fit_evidence")
            missing_fit = [k for k in required_fit if not str(fit_attrs.get(k, "")).strip()]
            if fit_value in ("pass", "yes", "y", "通过") and not missing_fit:
                fit += "·M3 Fit Check 已通过"
                basis += f"；Fit Check 证据：{fit_attrs['fit_evidence']}"
            else:
                method = "M5"
                fit += "·Fit Check 未证实，降级 M5"
                basis = "[假设] 校准件适配性未核验（缺 " + ", ".join(missing_fit or ["fit_check=pass"]) + "）；" + basis
        return {"method": method, "low": hit["low"], "high": hit["high"],
                "base": hit["base"], "complete": True, "basis": basis,
                "ev": f"目录 {hit['key']}", "date": hit["row"]["src_date"],
                "deliv": "目录基准（交付价）", "purch_qty": "", "tooling": hit["tooling"],
                "tier": hit["tier"], "fit": fit,
                "reason": ""}

    # No by_key lookup or token-family proxy may bypass catalog constraints.
    # Missing delivery price is an Agent pricing task, never raw-material price for EE.
    reason = "无有效同族规格/交付边界候选；补什么：功能、规格、单位、年份及有推导的工程估价"
    if material_issue:
        reason += "；M2 未采用：" + material_issue
    return dict(method="未定价", low=None, base=None, high=None, complete=False,
                basis="[Unknown] " + reason, ev="", date="", deliv="", purch_qty="",
                tooling="?", tier="", fit="Unknown（无有效同族候选）", reason=reason)


# ================================================================ 写表工具
def write_header(ws, row: int, labels: list[str], widths: list[int]) -> None:
    for i, (lab, w) in enumerate(zip(labels, widths), start=1):
        c = ws.cell(row=row, column=i, value=lab)
        c.fill = HDR_FILL
        c.font = HDR_FONT
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDER
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.row_dimensions[row].height = 32


def prose(v):
    """★ 只用于标题 / 注释这类散文。

    散文以 '=' 开头时 Excel 会当成公式并报语法错，故转全角 '＝'。
    公式单元格绝不能走这个函数——v1x 早期版本把 write_body 也套了它，
    结果全部公式变成文本，4-Summary 引用后满屏 #VALUE!。
    """
    if isinstance(v, str) and v.lstrip().startswith("="):
        return "＝" + v.lstrip()[1:]
    return v


def write_body(ws, row: int, values: list, status: str | None = None) -> None:
    """数据行：一律原样写入，写在 `=` 开头的字符串就是要变成公式。"""
    for i, v in enumerate(values, start=1):
        c = ws.cell(row=row, column=i, value=v)
        c.font = BODY_FONT
        c.border = BORDER
        c.alignment = Alignment(vertical="top", wrap_text=True)
    if status and STATUS_FILL.get(status):
        for i in range(1, len(values) + 1):
            ws.cell(row=row, column=i).fill = STATUS_FILL[status]


def note(ws, row: int, text: str, font=NOTE_FONT) -> int:
    ws.cell(row=row, column=1, value=prose(text)).font = font
    return row + 1


def block(ws, start: int, title: str, rows: list[tuple],
          cols=("项目", "金额 / 值", "说明")) -> dict:
    ws.cell(row=start, column=1, value=title).font = SEC_FONT
    for i, h in enumerate(cols, start=1):
        c = ws.cell(row=start + 1, column=i, value=h)
        c.fill = HDR_FILL
        c.font = HDR_FONT
        c.border = BORDER
        c.alignment = Alignment(horizontal="center", vertical="center")
    r = start + 2
    marks: dict[str, int] = {}
    for lab, val, nte, st in rows:
        c1 = ws.cell(row=r, column=1, value=prose(lab))
        c1.font = BODY_FONT
        c1.border = BORDER
        # ★ 第 2 列是数值/公式，绝不能转义
        c2 = ws.cell(row=r, column=2, value=val)
        c2.font = BODY_FONT
        c2.border = BORDER
        if st and STATUS_FILL.get(st):
            c2.fill = STATUS_FILL[st]
        c3 = ws.cell(row=r, column=3, value=prose(nte))
        c3.font = NOTE_FONT
        c3.border = BORDER
        marks[lab] = r
        r += 1
    return {"first": start + 2, "last": r - 1, "next": r + 1, "marks": marks}


# ================================================================ 主构建
def build(leaves: list[dict], out: Path, *, product: str = "Product",
          attrs: dict | None = None, prices: dict | None = None,
          catalog: dict | None = None, opps: list[dict] | None = None,
          src_names: dict | None = None, func_prefix: str | None = None, parameters=None) -> dict:
    attrs = attrs or {}
    prices = prices or {}
    catalog = catalog if catalog is not None else load_catalog()
    sn = src_names or {}
    prefix = func_prefix_for(product, func_prefix)
    active_parameters=parameter_rows(PARAMS,parameters)
    run_params={p[0]:p[2] for p in active_parameters}

    wb = Workbook()
    wb.properties.identifier = sn.get("product_id")
    wb.properties.subject = sn.get("scope_id")
    wb.remove(wb.active)
    bom_labels, bom_widths, B = make_cols(BOM_SPEC)
    proc_labels, proc_widths, P3 = make_cols(PROC_SPEC)
    va_labels, va_widths, V = make_cols(VA_SPEC)

    # ============================================================ 1-Assumptions
    ws1 = wb.create_sheet("1-Assumptions")
    ws1["A1"] = f"{product} — 假设与费率（v1x：PPC = MAT + VA，逐件 M1–M5）"
    ws1["A1"].font = TITLE_FONT
    ws1["A2"] = "参数唯一源：本书所有费率、比例、k、s、阈值只出现在本表，其他表引用单元格，不写死数字。"
    ws1["A2"].font = WARN_FONT
    write_header(ws1, 4, ["参数ID", "参数", "值", "单位", "状态", "来源/说明"],
                 [18, 40, 14, 10, 12, 80])
    ref: dict[str, str] = {}
    r = 5
    for pid, lab, val, unit, st, nte in active_parameters:
        write_body(ws1, r, [pid, lab, val, unit, st, nte], st)
        ws1.cell(row=r, column=3).number_format = (
            RATIO if isinstance(val, float) and abs(val) < 2 else '#,##0.####')
        ref[pid] = f"'1-Assumptions'!$C${r}"
        r += 1

    # Derived parameters; historical reserve sizing fields are compatibility-only.
    r += 1
    ws1.cell(row=r, column=1,
             value="派生参数（含停用的历史预留兼容字段）").font = SEC_FONT
    write_header(ws1, r + 1, ["参数ID", "参数", "值", "单位", "状态", "来源/说明"],
                 [18, 40, 14, 10, 12, 80])
    dr = r + 2
    # ★ 2-BOM 尚未建立，公式里的行区间只能先占位，等 2-BOM 建完再回填
    derived_at: dict[str, int] = {}
    # ★ 必须逐条顺序求值：T0 的公式要用到刚写入的行号，不能在一个元组里一起构造
    for pid, lab, unit, nte in (
        ("L_NON_HIDDEN", "非预留行计入金额合计 L", "CNY",
         "排除 Row Type = 预留 的行，避免循环引用"),
        ("S_SUM", "历史隐含件比例合计（停用）", "-", "兼容字段，不影响成本"),
        ("T0", "历史定尺寸基数 T0（停用）", "CNY",
         "兼容字段，不影响成本"),
        ("L_TOTAL_KG", "汇总件质量合计（kg/台）", "kg",
         "净重 × Qty，只对 Row Type=汇总件求和（物理层级，独立于成本计入）；"
         "不用 Total Weight 字段（拆解表里语义不一致）"),
        ("L_UNPRICED_KG", "汇总件未定价质量合计（kg/台）", "kg",
         "分子；与 L_TOTAL_KG 同口径（汇总件），用于算质量覆盖缺口"),
    ):
        if pid in ("L_NON_HIDDEN", "L_TOTAL_KG", "L_UNPRICED_KG"):
            formula = None                      # 回填
        elif pid == "S_SUM":
            formula = "=0"
        else:
            formula = f'={ref["L_NON_HIDDEN"]}'
        write_body(ws1, dr, [pid, lab, formula, unit, "Calculated", nte], "Calculated")
        ws1.cell(row=dr, column=3).number_format = (
            KG if unit == "kg" else MONEY if unit == "CNY" else RATIO)
        derived_at[pid] = dr
        ref[pid] = f"'1-Assumptions'!$C${dr}"
        dr += 1
    dr += 1
    for t in (
        "★ 自动比例预留已停用；旧参数与两条零额行仅为兼容。"
        "真实遗漏物料须依据证据另列 BOM，未知缺口只披露。",
        "★ 废料回收未单列建模；需要时只针对可回收金属单独核算。",
        "★ MOH 已在 VA 内：MOH/MAT 只用于 VA 内部拆分，不得在 VA 之上再叠一层。",
        "★ 有明确投资、有效寿命、生命周期需求及费率排除证据时可单列工装；设备折旧未独立建模。",
        "★ 外购件取交付价，已含供应商加工；不要再为它生成工序行，否则重复计价。",
    ):
        dr = note(ws1, dr, t)
    ws1.freeze_panes = "A5"

    # ============================================================ 2-BOM
    ws2 = wb.create_sheet("2-BOM")
    ws2["A1"] = "MAT —— 逐件定价表（Unit Price = 本行采用单价；Price Low/High = 区间，永远保留）"
    ws2["A1"].font = TITLE_FONT
    ws2["A2"] = ("★ 汇总只对 Counted Amount 求和。父件按总成价计入时子件仍显示参考估价且 "
                 "Counted In Total = N；同一件不得同时按总成价与展开成本计入。")
    ws2["A2"].font = WARN_FONT
    write_header(ws2, 4, bom_labels, bom_widths)

    parts: list[dict] = []
    present_ids = {(lf.get("part") or "").strip() for lf in leaves}
    by_leaf_id = {lf["part"]: lf for lf in leaves}

    def hierarchy_path(lf, seen=None):
        seen = seen or set()
        part_id, parent_id = lf["part"], lf.get("parent", "")
        if not parent_id or part_id in seen:
            return part_id
        if parent_id in by_leaf_id:
            return hierarchy_path(by_leaf_id[parent_id], seen | {part_id}) + "/" + part_id
        return parent_id + "/" + part_id
    def input_record(records, lf):
        rid = lf.get("record_id", lf["part"])
        if rid in records:
            return records[rid]
        if sum(x["part"] == lf["part"] for x in leaves) > 1 and lf["part"] in records:
            raise ValueError("ambiguous shared input: use Record ID for " + lf["part"])
        return records.get(lf["part"], {})
    r = 5
    for lf in leaves:
        at = dict(input_record(attrs, lf), _parameters=run_params)
        func, cat = function_category(lf["name"], lf["species"], prefix)
        gp = resolve_price(lf, at, input_record(prices, lf), catalog)
        priced = valid_interval(gp["low"], gp["base"], gp["high"]) and math.isfinite(lf["qty"]) and lf["qty"] > 0
        candidates = [x for x in leaves if x["part"] == lf.get("parent") and x["record_id"] != lf["record_id"]]
        if lf.get("parent_record"):
            parent_present = any(x["record_id"] == lf["parent_record"] for x in leaves)
        else:
            if len(candidates)>1:
                raise ValueError("ambiguous parent: provide Parent Record ID")
            parent_present = bool(candidates)
        counted = priced and not parent_present
        route_text, steps = route_for(lf["name"], lf["species"])
        pa=at.get("attrs",{})
        plan=route_overrides(pa) if gp["method"]=="M2" and not parent_present else None
        if plan:
            steps=[(x["process"],"加工",x["cycle"],"CUSTOM",1,x["cons"],x["yield"]) for x in plan]
            route_text=" → ".join(x["process"] for x in plan)
        strength = route_strength(route_text)
        # 只有「材料成本」行（M2）才需要工序；交付价行不再生成工序
        need_pdc = bool(counted and not gp["complete"] and (strength == "Normal" or plan))
        tool_amount,tool_basis=tooling_cost(pa) if need_pdc else (0.0,"not modeled")
        if not need_pdc and any(k in pa for k in ("tooling_investment_cny","tool_life_good_units","lifetime_demand_units")) and gp["method"]=="M2" and counted:
            raise ValueError("Separate tooling needs a selected L0 route")
        values = [
            lf.get("source_path") or (lf["record_id"] if lf["record_id"] != lf["part"] else hierarchy_path(lf)), lf["part"], lf["name"], "参考件" if parent_present else "汇总件", func, cat,
            "Make" if gp["method"] == "M2" else "Buy",
            "MAT-自制并入" if gp["method"] == "M2" else "MAT-零部件",
            lf["qty"], lf["net_weight"] if lf["net_weight"] is not None else None,
            "暂定 1（原数量缺失/≤0）" if lf.get("qty_assumed") else
            "父级数量暂估（每父件换算）" if lf.get("qty_context_assumed") else
            lf.get("qty_basis") or "清单 Quantity（每台待核）",
            (sn.get("leaves") or "叶件清单") + f"；source row={lf.get('source_row')}；record={lf.get('record_id')}" +
            (f"；原数量={lf.get('qty_raw')}" if lf.get("qty_raw") is not None else "") +
            ("；件号缺失，临时行号" if lf.get("id_assumed") else ""),
            gp["base"], gp["low"], gp["high"], gp["method"] or "未定价",
            gp["basis"], gp["ev"], gp["fit"], gp["date"],
            gp["purch_qty"], gp["deliv"], gp["tooling"],
            f'=IF(AND({B["rowtype"]}{r}="汇总件",{B["valid"]}{r}),"Y","N")',
            f'=IF(${B["counted"]}{r}="Y",${B["price"]}{r}*${B["qty"]}{r},"")',
            # ★ P0-4 三口径：参考件（父件已计入）缺价**不阻断 PPC 完整性**，
            #   但仍须规划参考价 → 单独点名，不与汇总件缺价混同。
            ("父件已计入，本行只展示参考单价" if parent_present and priced else
             "父件已计入；本参考件未定价，不阻断 PPC 完整性（见全实物行覆盖披露）"
             if parent_present else
             "件号缺失，须映射回原始行" if lf.get("id_assumed") else
             "数量/层级暂估，合计待核" if (lf.get("qty_assumed") or lf.get("qty_context_assumed")) else
             "" if priced else "未定价：不计入合计，列入待取证清单"),
            f'=IF(AND(${B["counted"]}{r}="Y",ISNUMBER(${B["p_low"]}{r})),'
            f'${B["p_low"]}{r}*${B["qty"]}{r},"")',
            f'=IF(AND(${B["counted"]}{r}="Y",ISNUMBER(${B["p_high"]}{r})),'
            f'${B["p_high"]}{r}*${B["qty"]}{r},"")',
        ]
        valid_formula = (f'=IFERROR(AND(ISNUMBER({B["price"]}{r}),ISNUMBER({B["p_low"]}{r}),'
                         f'ISNUMBER({B["p_high"]}{r}),{B["p_low"]}{r}>0,'
                         f'{B["price"]}{r}>={B["p_low"]}{r},{B["price"]}{r}<={B["p_high"]}{r},'
                         f'ISNUMBER({B["qty"]}{r}),{B["qty"]}{r}>0),FALSE)')
        # Physical boundary is explicit: reference mass is unknown unless stated included.
        mass_status = ("included in parent" if parent_present and any(t in lf.get("mass_basis", "").lower() for t in ("含在父", "included in parent"))
                       else "unknown" if parent_present or lf["net_weight"] is None or str(lf.get("mass_basis","")).startswith("unresolved") else "independent")
        mass_formula = f'=IF(AND({B["mass_status"]}{r}="independent",ISNUMBER({B["netwt"]}{r})),{B["netwt"]}{r}*{B["qty"]}{r},"")'
        values.extend([valid_formula, mass_formula, mass_status,
                       lf.get('record_id', lf['part']), lf.get('parent',''), lf.get('parent_record',''), 'Y' if need_pdc else 'N'])
        write_body(ws2, r, values, "Estimated" if priced else "Unknown")
        for k in ("price", "p_low", "p_high", "counted_amt", "amt_low", "amt_high"):
            ws2[f"{B[k]}{r}"].number_format = MONEY
        ws2[f"{B['netwt']}{r}"].number_format = KG
        class_name = lf["name"] or lf["species"].split(",")[0]
        parts.append({"row": r, "part": lf["part"], "parent": lf.get("parent", ""),
                      "name": lf["name"], "qty": lf["qty"],
                      "func": func, "cat": cat, "method": gp["method"], "priced": priced,
                      "tier": gp["tier"], "low": gp["low"], "high": gp["high"],
                      "base": gp["base"], "net_weight": lf["net_weight"],
                      # ★ 披露用：无同类价格族（fit 以 Unknown 开头）的件必须能被数出来。
                      #   它的 base 为 None，与「有价但方法粗」是两回事，不得混在一个计数器里。
                      "fit": gp["fit"],
                      "no_family": str(gp["fit"]).startswith("Unknown"),
                      "need_pdc": need_pdc, "steps": steps if need_pdc else [],
                      "strength": strength, "reason": gp["reason"],
                      "counted": counted, "reserve_class":
                      ("FAST" if re.search(r"fastener|screw|bolt|nut|washer|螺钉|螺栓|螺母|垫圈", class_name, re.I)
                       else "CHEM" if re.search(r"adhesive|sealant|grease|thermal paste|gap filler|scrap|胶|密封剂|硅脂|废料", class_name, re.I)
                       else None),
                      "qty_assumed": bool(lf.get("qty_assumed") or lf.get("qty_context_assumed")),
                      "id_assumed": bool(lf.get("id_assumed")),
                      "process_attrs": at.get("attrs", {}), "process_plan":plan,
                      "tooling_amount":tool_amount,"tooling_basis":tool_basis,
                      # ★ P0-4 三口径分离（不得合并成一个布尔）：
                      #   should_count = 应计入（业务选定的采购/成本边界，父口径下子件为 False）
                      #   priced       = 有有效价格（L/B/H 齐全）
                      #   counted      = 当前有金额贡献（should_count 且 priced）
                      # 缺价不得把件从「应计入」分母里移走——否则缺价件会静默消失。
                      "should_count": not parent_present})
        r += 1

    # Disabled legacy reserve rows preserve downstream export compatibility only.
    # Evidence-backed missing items must be entered as physical BOM rows.
    phys_last = r - 1
    res_rows: list[int] = []
    for key, bucket in (
        ("CHEM", "MAT-Chem"),
        ("FAST", "MAT-零部件"),
    ):
        lo_f = mid_f = hi_f = 0.0  # No percentage-based additions, even if legacy s is edited.
        values = [
            None, f"RESERVE-{key}", f"隐含件预留（{key}）", "预留", prefix,
            # ★ 必须与功能域透视里那一行完全一致，否则透视不闭合
            "隐含件预留", "Buy", bucket,
            1, None, "停用", "完整拆解默认不预留",
            mid_f, lo_f, hi_f, "M5",
            "历史兼容行：固定为零；有遗漏证据时另列实物件并估价",
            "停用比例预留", "—", "",
            "", "未记录", "?",
            "Y",
            f'=IF(${B["counted"]}{r}="Y",${B["price"]}{r}*${B["qty"]}{r},"")',
            "历史兼容零额行：不增加 MAT，不计入实物覆盖",
            f'=IF(ISNUMBER(${B["p_low"]}{r}),${B["p_low"]}{r}*${B["qty"]}{r},"")',
            f'=IF(ISNUMBER(${B["p_high"]}{r}),${B["p_high"]}{r}*${B["qty"]}{r},"")',
        ]
        write_body(ws2, r, values, "Scenario")
        ws2.cell(row=r, column=1, value="RESERVE")
        for k in ("price", "p_low", "p_high", "counted_amt", "amt_low", "amt_high"):
            ws2[f"{B[k]}{r}"].number_format = MONEY
        res_rows.append(r)
        r += 1
    bom_last = r - 1
    ws2.freeze_panes = "D5"

    # ★ 数据行区间（有界）。绝不能用整列：整列里 100 万空行也会命中
    #   SUMIFS(...,"<>预留") 与 COUNTIF(...,"") —— 曾导致结论句报「1048574 个实物行」。
    RT_B = f"'2-BOM'!${B['rowtype']}$5:${B['rowtype']}${bom_last}"
    AMT_B = f"'2-BOM'!${B['counted_amt']}$5:${B['counted_amt']}${bom_last}"
    MTH_B = f"'2-BOM'!${B['method']}$5:${B['method']}${bom_last}"
    FUNC_B = f"'2-BOM'!${B['func']}$5:${B['func']}${bom_last}"
    CAT_B = f"'2-BOM'!${B['cat']}$5:${B['cat']}${bom_last}"
    KG_B = f"'2-BOM'!${B['physical_mass']}$5:${B['physical_mass']}${bom_last}"
    VALID_B = f"'2-BOM'!${B['valid']}$5:${B['valid']}${bom_last}"
    MASS_STATUS_B = f"'2-BOM'!${B['mass_status']}$5:${B['mass_status']}${phys_last}"
    FIT_B = f"'2-BOM'!${B['fit']}$5:${B['fit']}${bom_last}"
    rng = {"rt": RT_B, "amt": AMT_B, "m": MTH_B, "func": FUNC_B, "cat": CAT_B,
           "fit": FIT_B, "bom_last": bom_last}

    # ★ 回填 1-Assumptions 的派生参数（2-BOM 现在才有确定行数）
    # ★ P0-5：质量覆盖按**物理层级**（Row Type = 汇总件）独立去重，
    #   与成本计入层级（Counted In Total）无关——参考件的质量已含在父件净重里，
    #   若不排除会把同一批质量算两遍，伪造出 >100% 的覆盖。
    ws1.cell(row=derived_at["L_NON_HIDDEN"], column=3,
             value=f'=SUMIFS({AMT_B},{RT_B},"<>预留")')
    ws1.cell(row=derived_at["L_NON_HIDDEN"], column=3).number_format = MONEY
    # ★ 质量覆盖缺口的口径源：净重 × Qty，只对汇总件求和。两条都排除预留行
    #   （预留行没有净重）。
    #   分子按 Method="未定价" 筛，与 A1 / subtotal_label 的缺价判据同一个。
    ws1.cell(row=derived_at["L_TOTAL_KG"], column=3,
             value=f'=SUM({KG_B})')
    ws1.cell(row=derived_at["L_TOTAL_KG"], column=3).number_format = KG
    ws1.cell(row=derived_at["L_UNPRICED_KG"], column=3,
             value=f'=SUMIFS({KG_B},{VALID_B},FALSE)')
    ws1.cell(row=derived_at["L_UNPRICED_KG"], column=3).number_format = KG

    fn = bom_last + 2
    for t, f_ in (
        ("★ 空价必须为空串（不是 0）。写成 0 会把『缺价』伪装成『零成本』，且 SUM 会静默吞掉。",
         WARN_FONT),
        ("★ 父件展开：子件参考价之和与父件价不一致时只列差额，不调平。", NOTE_FONT),
        ("★ Price Method：M1 取证价 / M2 影子计算（只含材料，加工在 3-ProcessCost）/ "
         "M3 校准锚点 / M4 目录有来源区间 / M5 工程暂估/合格目录代理。", NOTE_FONT),
        ("★ [宽>10×] 行须先进待取证清单前 5；[包络] 表示目录无实证锚点。", NOTE_FONT),
    ):
        fn = note(ws2, fn, t, f_)
    # 父子并存时自动只计入父件；子件继续显示参考单价，供展开核对。
    _ids = {(p["part"] or "").strip() for p in parts}
    _dup = sorted({(lf["part"], (lf.get("parent") or "").strip())
                   for lf in leaves
                   if (lf.get("parent") or "").strip()
                   and (lf.get("parent") or "").strip() in _ids
                   and (lf.get("parent") or "").strip() != (lf["part"] or "").strip()})
    if _dup:
        fn = note(ws2, fn,
                  f"⚠ 父子并存 {len(_dup)} 组（父件与子件同时在本清单内）："
                  f"{', '.join(f'{c}∈{p}' for c, p in _dup[:8])}"
                  f"{' …' if len(_dup) > 8 else ''}。"
                  f"当前按父件总成价计入，子件为参考价。可人工切换为展开计价，但须保持只计一层。",
                  WARN_FONT)
        fn = note(ws2, fn, "父子参考价差额（父件金额 − 直接子件金额；不用于合计）", SEC_FONT)
        by_id = {p["part"]: p for p in parts}
        for parent_id in sorted({parent for _, parent in _dup}):
            parent = by_id[parent_id]
            child_rows = [p["row"] for p in parts if p["parent"] == parent_id]
            ws2.cell(fn, 1, parent_id)
            ws2.cell(fn, 2, "父件金额")
            ws2.cell(fn, 3, f'=${B["price"]}{parent["row"]}*${B["qty"]}{parent["row"]}')
            ws2.cell(fn, 4, "子件展开")
            child_terms = "+".join(f'${B["price"]}{cr}*${B["qty"]}{cr}' for cr in child_rows)
            ws2.cell(fn, 5, f'={child_terms}')
            ws2.cell(fn, 6, "差额")
            ws2.cell(fn, 7, f'=C{fn}-E{fn}')
            for col in (3, 5, 7):
                ws2.cell(fn, col).number_format = MONEY
            fn += 1

    # ============================================================ 3-ProcessCost
    ws3 = wb.create_sheet("3-ProcessCost")
    ws3["A1"] = "VA —— 增值成本（L0 工序 + L2 比例）；MOH 仅展示内部拆分"
    ws3["A1"].font = TITLE_FONT
    ws3["A2"] = ("★ 只有 M2（材料成本）行在这里生成工序，因为它们的单价不含加工；"
                 "M1/M3/M4/M5 行取的是交付价，已含供应商加工，这里不再生成，否则重复计价。")
    ws3["A2"].font = WARN_FONT
    write_header(ws3, 4, proc_labels, proc_widths)

    pr, pdc_rows, routed_parts = 5, [], []
    scene_columns = {k: P3["scene_"+k] for k in ("low","base","high")}
    for p in parts:
        if not p["steps"]:
            continue
        routed_parts.append(p["part"])
        n = len(p["steps"])
        pa = p["process_attrs"]
        factors = {"low": float(pa.get("process_cost_low_factor", 1)), "base": 1.0,
                   "high": float(pa.get("process_cost_high_factor", 1))}
        if not valid_interval(factors["low"], 1, factors["high"]):
            raise ValueError("invalid process scenario factors")
        if (factors["low"] != 1 or factors["high"] != 1) and not pa.get("process_scenario_basis"):
            raise ValueError("process scenario factors require process_scenario_basis")
        process_total([([0]*n, [step[-1] for step in p["steps"]], p["qty"])])
        for i, (proc, cat, cycle, rate_pid, ops, cons, yld) in enumerate(p["steps"], start=1):
            custom=p["process_plan"][i-1] if p.get("process_plan") else None
            pieces=custom["pieces"] if custom else 1
            tool=p["tooling_amount"] if i==n else 0
            tc=f'${P3["tooling_unit"]}{pr}'
            pc=f'${P3["pieces"]}{pr}'
            yc=f'${P3["yld"]}{pr}'
            common=f'ISNUMBER({yc}),{yc}>0,{yc}<=1,ISNUMBER({tc}),{tc}>=0,ISNUMBER({pc}),{pc}>=1,INT({pc})={pc}'
            if rate_pid is None:
                kg=f"'2-BOM'!${B['netwt']}{p['row']}"
                raw=f'{ref["PLATE_PRICE"]}*{kg}'
                valid=f'AND({common},ISNUMBER({ref["PLATE_PRICE"]}),{ref["PLATE_PRICE"]}>0,ISNUMBER({kg}),{kg}>0)'
                rate_cell,rate_basis,cons_v=None,"外协：单价 × 基数 ÷ 良率",None
            else:
                cc,rc,cv=(f'${P3[k]}{pr}' for k in ("cycle","rate","cons"))
                raw=f'({cc}/3600*{rc}+{cv})/{pc}'
                valid=f'AND({common},ISNUMBER({cc}),{cc}>0,ISNUMBER({rc}),{rc}>0,ISNUMBER({cv}),{cv}>=0)'
                rate_cell,rate_basis,cons_v=(custom["rate"],custom["source"],cons) if custom else (f'={ref[rate_pid]}',f"1-Assumptions {rate_pid}",cons)
            input_valid=f'=IFERROR({valid},FALSE)'
            direct=f'=IFERROR(IF(${P3["input_valid"]}{pr},{raw}/{yc},""),"")'
            chain=f'AND(${P3["input_valid"]}{pr},ISNUMBER(${P3["direct"]}{pr})'
            if i>1:
                chain+=f',${P3["chain_valid"]}{pr-1},ISNUMBER(${P3["cumul"]}{pr-1})'
            chain_valid=f'=IFERROR({chain}),FALSE)'
            cumulative=f'${P3["direct"]}{pr}'
            if i>1:cumulative+=f'+${P3["cumul"]}{pr-1}/{yc}'
            cumul=f'=IFERROR(IF(${P3["chain_valid"]}{pr},{cumulative},""),"")'
            active=f"=IFERROR(AND('2-BOM'!${B['counted']}{p['row']}=\"Y\",'2-BOM'!${B['valid']}{p['row']}),FALSE)"
            ready=f'=IFERROR(OR(NOT(${P3["active"]}{pr}),AND(${P3["chain_valid"]}{pr},ISNUMBER(${P3["cumul"]}{pr}))),FALSE)'
            scene_amounts=[]
            for scenario,factor in factors.items():
                scene_amounts.append(f'=IF(${P3["active"]}{pr},IF(${P3["ready"]}{pr},(${P3["cumul"]}{pr}*{factor}+{tc})*\'2-BOM\'!${B["qty"]}{p["row"]},""),0)' if i==n else None)
            write_body(ws3,pr,[i,p["part"],proc,cat,"本件","subcontract" if rate_pid is None else "in-house",
                cycle if rate_pid else None,("任务工序证据" if custom else "模板节拍") if rate_pid else "外协无节拍",rate_cell,rate_basis,
                cons_v,yld,direct,cumul,"Y" if i==n else "",p["strength"],input_valid,chain_valid,active,ready,p["row"],*scene_amounts,pieces,tool,p["tooling_basis"] if i==n else ""],"Scenario")
            for k in ("rate","cons","direct","cumul"):ws3[f"{P3[k]}{pr}"].number_format=MONEY
            pdc_rows.append(pr);pr+=1
    proc_last = pr - 1
    if pdc_rows:
        ready_range=f"'3-ProcessCost'!${P3['ready']}$5:${P3['ready']}${proc_last}"
        ar=f"'3-ProcessCost'!${P3['active']}$5:${P3['active']}${proc_last}"
        lr=f"'3-ProcessCost'!${P3['is_last']}$5:${P3['is_last']}${proc_last}"
        sr={k:f"'3-ProcessCost'!${col}$5:${col}${proc_last}" for k,col in scene_columns.items()}
        valid_amounts=(f'SUMPRODUCT(--({ar}=TRUE),--({lr}="Y"),--({ready_range}=TRUE),'
            +','.join(f'--ISNUMBER({sr[k]})' for k in sr)
            +f',--({sr["low"]}>=0),--({sr["base"]}>={sr["low"]}),--({sr["high"]}>={sr["base"]}))')
        missing_amounts=f'COUNTIFS({ar},TRUE,{lr},"Y",{ready_range},TRUE)-({valid_amounts})'
        process_invalid=f'ROWS({ready_range})-COUNTIF({ready_range},TRUE)+({missing_amounts})'
        process_valid=f'IFERROR(({process_invalid})=0,FALSE)'
    else:
        process_valid,process_invalid='TRUE','0'


    # VA 汇总（独立列块）
    va_top = proc_last + 2
    ws3.cell(row=va_top, column=1, value="VA 合计（Low / Base / High + 方法层级）").font = SEC_FONT
    write_header(ws3, va_top + 1, va_labels, va_widths)
    vr = va_top + 2
    m_rng = MTH_B
    amt_rng = AMT_B
    rt_rng = RT_B
    fit_rng = FIT_B
    # ★ k 只覆盖「没有任何 L0 工序」的 MAT。判据必须是「该件是否有工序行」，
    #   不能用 Method="M2" 代替：M2 但 Route Strength=Weak 的件（螺钉、导热垫）
    #   既没有工序行、又会被 M2 判据排除在 k 之外 → 变成零加工的黑洞（曾发生）。
    k_scenarios = {}
    for scenario, amount_column in (("low", B["amt_low"]), ("base",B["counted_amt"]),("high",B["amt_high"])):
        amount_range = f"'2-BOM'!${amount_column}$5:${amount_column}${bom_last}"
        route_range = f"'2-BOM'!${B['has_l0']}$5:${B['has_l0']}${bom_last}"
        covered = f'SUMIFS({amount_range},{route_range},"Y")'
        k_scenarios[scenario] = f'MAX(0,SUMIFS({amount_range},{rt_rng},"<>预留")-({covered}))'
    k_base = k_scenarios["base"]
    va_first = vr

    if pdc_rows:
        pdc_sum = {k:f"SUM('3-ProcessCost'!${col}$5:${col}${proc_last})" for k,col in scene_columns.items()}
        write_body(ws3, vr, [
            "PDC（L0 工序合计）", "PDC", f'=IF({process_valid},{pdc_sum["low"]},"")', f'=IF({process_valid},{pdc_sum["base"]},"")', f'=IF({process_valid},{pdc_sum["high"]},"")',
            "L0", "in-house", "串联良率累计×每总成数量；场景系数来自属性表，未提供则保持基准且不声称工序不确定性已建模",
            "3-ProcessCost 工序行 Is Last Step = Y",
        ], "Calculated")
    else:
        write_body(ws3, vr, [
            "PDC（无 L0 工序输入）", "PDC", None, None, None,
            "—", "—", "无任何行建了工序：本项为空，VA 全由 L2 比例给出，须在 7-Evidence 披露",
            "—",
        ], "Unknown")
    for k in ("low", "base", "high"):
        ws3[f"{V[k]}{vr}"].number_format = MONEY
    vr += 1

    write_body(ws3, vr, [
        "PDC + PDOH + PAC（L2 比例，只覆盖无 L0 工序的 MAT）", "PDC+PDOH+PAC",
        f'=({k_scenarios["low"]})*{ref["K_VA_LOW"]}', f'=({k_base})*{ref["K_VA_BASE"]}',
        f'=({k_scenarios["high"]})*{ref["K_VA_HIGH"]}',
        "L2", "in-house",
        "k 的基数 = 全部非预留 MAT − 已建 L0 工序件的 MAT，"
        "避免与 L0 工序重复；判据按『是否有工序行』而非 Method=M2",
        "1-Assumptions K_VA_LOW / BASE / HIGH",
    ], "Estimated")
    for k in ("low", "base", "high"):
        ws3[f"{V[k]}{vr}"].number_format = MONEY
    vr += 1

    pdc_presence = f'ISNUMBER({V["base"]}{va_first}),' if pdc_rows else ''
    moh = (f'IF(AND({process_valid},{pdc_presence}ISNUMBER({V["base"]}{va_first+1})),'
           f'MIN(SUM({V["base"]}{va_first}:{V["base"]}{vr-1}),'
           f'SUMIFS({amt_rng},{rt_rng},"<>预留")*{ref["MOH_RATIO"]}),"")')
    write_body(ws3, vr, [
        "MOH（VA 内部拆分，不叠加）", "MOH", f"={moh}", f"={moh}", f"={moh}",
        "L2", "in-house", "MOH 已在 VA 内，不得在 VA 之上再加一层",
        "1-Assumptions MOH_RATIO",
    ], "Estimated")
    for k in ("low", "base", "high"):
        ws3[f"{V[k]}{vr}"].number_format = MONEY
    vr += 1

    va_values=[]
    for scenario in ("low","base","high"):
        col=V[scenario];required=[f'ISNUMBER({col}{va_first+1})']
        terms=[f'{col}{va_first+1}']
        if pdc_rows:
            required.append(f'ISNUMBER({col}{va_first})');terms.append(f'{col}{va_first}')
        va_values.append(f'=IF(AND({process_valid},{",".join(required)}),{"+".join(terms)},"")')
    write_body(ws3, vr, ["VA 合计","合计",*va_values,"L0+L2","—",
        "已选 L0 必须逐工序有效；缺输入不自动转 L2。排除的 BOM 行不贡献工序金额。",
        "Required Step Valid + 本表上方各行"],"Calculated")
    for k in ("low", "base", "high"):
        ws3[f"{V[k]}{vr}"].number_format = MONEY
    VA_TOTAL = {k: f"'3-ProcessCost'!${V[k]}${vr}" for k in ("low", "base", "high")}
    va_total_row = vr
    ws3.freeze_panes = "C5"
    note(ws3, vr + 2, "★ 外协工序：单价 × 基数 ÷ 良率，不走设备费率。")
    note(ws3, vr + 3, "★ 外购件不进本表；VA 只含增值动作。")
    note(ws3, vr + 4, "★ Route Strength = Weak 的行表示件名只能判到装配级，属弱推断，不建 L0 工序。")

    # ============================================================ 4-Summary
    ws4 = wb.create_sheet("4-Summary")
    n_priced = sum(1 for p in parts if p["priced"])
    n_unpriced = len(parts) - n_priced
    n_m5 = sum(1 for p in parts if p["method"] == "M5")
    n_qty_assumed = sum(1 for p in parts if p["qty_assumed"])
    n_required_qty_assumed = sum(1 for p in parts if p["qty_assumed"] and p["should_count"])
    n_id_assumed = sum(1 for p in parts if p["id_assumed"])
    n_res = len(res_rows)
    # ★ 成本覆盖缺口：未定价件既没有单价、也没有金额，所以「合计」只覆盖了有价件。
    #   必须按**件数**与按**质量**两条口径同时披露——只给件数会让读者以为缺口很小
    #   （一颗 1.4 kg 的电感和一颗 3 g 的 O 圈在件数上等价）。
    #   质量用 净重 × Qty 求，且不用 Total Weight 字段（该字段在拆解表里语义不一致）。
    # ★ P0-4 三口径：完整性分母 = 应计入件（汇总件），参考件缺价不进这个分母，
    #   否则父口径下子件缺价会把 PPC 误判成不完整。
    n_no_family = sum(1 for p in parts if p.get("no_family"))
    n_should = sum(1 for p in parts if p["should_count"])
    n_ref = len(parts) - n_should
    n_unpriced_should = sum(1 for p in parts
                            if p["should_count"] and not p["priced"])
    n_unpriced_ref = sum(1 for p in parts
                         if not p["should_count"] and not p["priced"])
    mass_total = sum((p["net_weight"] or 0.0) * p["qty"] for p in parts
                     if p["should_count"])
    mass_unpriced = sum((p["net_weight"] or 0.0) * p["qty"]
                        for p in parts if p["should_count"] and not p["priced"])
    mass_ref = sum((p["net_weight"] or 0.0) * p["qty"] for p in parts
                   if not p["should_count"])
    n_zero_kg = sum(1 for p in parts
                    if p["should_count"] and not (p["net_weight"] or 0.0))
    mass_cover_pct = (1 - mass_unpriced / mass_total) if mass_total else 0.0
    missing_fams = sorted({p["fit"].replace("Unknown（", "").replace("）", "")
                           for p in parts if p.get("no_family")})

    mat_anch_base = "+".join(
        f'SUMIFS({amt_rng},{rt_rng},"<>预留",{m_rng},"{m}")' for m in ("M1", "M2", "M3", "M4"))
    mat_full = f'SUMIFS({amt_rng},{rt_rng},"<>预留")+SUMIFS({amt_rng},{rt_rng},"预留")'
    lo_rng = f"'2-BOM'!${B['amt_low']}$5:${B['amt_low']}${bom_last}"
    hi_rng = f"'2-BOM'!${B['amt_high']}$5:${B['amt_high']}${bom_last}"
    mat_full_lo = (f'SUMIFS({lo_rng},{rt_rng},"<>预留")+SUMIFS({lo_rng},{rt_rng},"预留")')
    mat_full_hi = (f'SUMIFS({hi_rng},{rt_rng},"<>预留")+SUMIFS({hi_rng},{rt_rng},"预留")')

    ws4["A1"] = ""  # 占位，最后回填结论句
    ws4["A2"] = "★ 『已出价』不等于『可靠』：M5 与预留占比必须同时显示，二者不得合并成一个数。"
    ws4["A2"].font = WARN_FONT
    ws4["A3"] = ("★ Low/High 仅传播价格与比例区间，条件于当前数量假设；"
                 f"{n_qty_assumed} 行数量/层级暂估（其中应计入 {n_required_qty_assumed} 行）；+1 件情景见 6-Sensitivity。")
    ws4["A3"].font = NOTE_FONT

    b1 = block(ws4, 4, "口径块（Step 1 / 一）", [
        ("报告日期", "=" + ref["REPORT_DATE"], "生成日", "Verified"),
        ("价格基期", "=" + ref["PRICE_BASE"], "年", "Estimated"),
        ("目标年份", "=" + ref["TARGET_YEAR"], "年", "Estimated"),
        ("情景", "=" + ref["SCENARIO"], "竞品默认现状", "Estimated"),
        ("币种", "=" + ref["CUR"], "", "Estimated"),
        ("来源版本", "=" + ref["SRC_VER"], "", "Estimated"),
    ])

    b2 = block(ws4, b1["next"] + 1, "MAT / VA / PPC（PPC = MAT + VA）", [
        ("已锚定 MAT（M1–M4）", f"={mat_anch_base}",
         "只含 M1–M4 行；这是可对外引用的部分", "Calculated"),
        ("全口径 MAT（含 M5 与预留）", f"={mat_full}",
         "含 M5 与预留行；PPC 标题数用此口径", "Calculated"),
        ("VA（Base）", "=" + VA_TOTAL["base"], "L0 + L2（MOH 已包含）", "Calculated"),
        ("PPC（Base，全口径）", None, "= 全口径 MAT + VA", "Calculated"),
        ("PPC（Low）", None, "M1–M4 与 M5、预留全部取 Low", "Calculated"),
        ("PPC（High）", None, "同上，取 High", "Calculated"),
    ])
    m2 = b2["marks"]
    r_anch = m2["已锚定 MAT（M1–M4）"]
    r_full = m2["全口径 MAT（含 M5 与预留）"]
    r_va = m2["VA（Base）"]
    r_ppc = m2["PPC（Base，全口径）"]
    r_plo = m2["PPC（Low）"]
    r_phi = m2["PPC（High）"]
    ws4[f"B{r_ppc}"] = f'=IF(AND(ISNUMBER(B{r_full}),ISNUMBER(B{r_va})),B{r_full}+B{r_va},"")'
    ws4[f"B{r_plo}"] = f'=IF(ISNUMBER({VA_TOTAL["low"]}),{mat_full_lo}+{VA_TOTAL["low"]},"")'
    ws4[f"B{r_phi}"] = f'=IF(ISNUMBER({VA_TOTAL["high"]}),{mat_full_hi}+{VA_TOTAL["high"]},"")'
    for rr in (r_anch, r_full, r_va, r_ppc, r_plo, r_phi):
        ws4[f"B{rr}"].number_format = MONEY
    for rr in (r_anch, r_full, r_ppc):
        ws4[f"B{rr}"].font = BOLD_FONT

    # ---- 成本覆盖缺口（Unknown 披露）
    # ★ 没有合理价格依据的件一律不出价（2-BOM 单价留空、Counted In Total=N）。
    #   代价是合计变成**不完整小计**，因此这里必须把缺口摆出来，而不是让读者
    #   把 PPC 当成完整成本。件数与质量两条口径并列：质量口径才能说明缺口大小。
    # ★ 本块所有数值都是**公式**，与 A1 / subtotal_label / 1-Assumptions 派生参数同源，
    #   不写死 Python 算出来的数（写死的数会随定价链变动而陈旧，且看不出来）。
    # ★ P0-4 三口径：完整性分母 = 应计入件（Row Type=汇总件）。参考件（父件已计入）
    #   缺价不进完整性分母——父件有价且选定父口径时，子件缺价不阻断 PPC 完整性；
    #   参考件覆盖单独披露（全实物行口径）。父件缺价而子件有价时，父件仍是应计入
    #   且未定价 → PPC 仍不完整，不自动展开成子件汇总（D5）。
    b2b = block(ws4, b2["next"] + 1, "成本覆盖缺口（无同类价格族 = 不出价）", [
        ("未定价件数（应计入）",
         f'=COUNTIFS({rt_rng},"汇总件",{VALID_B},FALSE)',
         "完整性分母 = 应计入件（汇总件）；这些行没有单价、不计入任何合计，"
         "列在待取证清单里", "Unknown"),
        ("未定价占比（按应计入件数）",
         f'=IF(COUNTIF({rt_rng},"汇总件")=0,"",'
         f'COUNTIFS({rt_rng},"汇总件",{VALID_B},FALSE)/COUNTIF({rt_rng},"汇总件"))',
         "按应计入件数；件数小不代表缺口小", "Calculated"),
        ("未定价质量（kg/台）", f'={ref["L_UNPRICED_KG"]}',
         "净重 × Qty，只对汇总件求和；不用 Total Weight 字段（拆解表里语义不一致）",
         "Calculated"),
        ("质量覆盖（物理层级，非成本口径）",
         f'=IF(OR({ref["L_TOTAL_KG"]}=0,COUNTIF({MASS_STATUS_B},"unknown")>0),"",1-{ref["L_UNPRICED_KG"]}/{ref["L_TOTAL_KG"]})',
         "1 − 未定价质量 ÷ 汇总件质量；按净重×每总成数量、独立物理层级去重，"
         "不等同成本计入层级；判断小计可用性的主口径", "Calculated"),
        ("其中 Fit = Unknown（无同类价格族）",
         f'=COUNTIFS({rt_rng},"汇总件",{fit_rng},"Unknown*")',
         "其余未定价行为净重/尺寸缺失，补拆解数据即可出价", "Unknown"),
        ("全实物行覆盖（含参考件）",
         f'=COUNTIFS({rt_rng},"<>预留",{VALID_B},TRUE)/COUNTIF({rt_rng},"<>预留")',
         "参考件缺价不阻断 PPC 完整性，但单独披露：全实物行（含参考件）有价占比；"
         "参考件仍需规划参考价", "Unknown"),
        ("参考件缺价数",
         f'=COUNTIFS({rt_rng},"参考件",{VALID_B},FALSE)',
         "父件已计入而参考子件未定价的行数；不进完整性分母，进规划参考价队列",
         "Unknown"),
        ("PPC 口径", None,
         "A1 与 subtotal_label 同源引用本格；应计入件缺价 > 0 时不得写成完整 PPC",
         "Calculated"),
    ])
    m2b = b2b["marks"]
    r_unp = m2b["未定价件数（应计入）"]
    r_unp_share = m2b["未定价占比（按应计入件数）"]
    r_unp_kg = m2b["未定价质量（kg/台）"]
    r_cover = m2b["质量覆盖（物理层级，非成本口径）"]
    r_nofam = m2b["其中 Fit = Unknown（无同类价格族）"]
    r_fullcov = m2b["全实物行覆盖（含参考件）"]
    r_ref_unp = m2b["参考件缺价数"]
    r_ppc_cal = m2b["PPC 口径"]
    ws4[f"B{r_unp_share}"].number_format = PCT
    ws4[f"B{r_cover}"].number_format = PCT
    ws4[f"B{r_fullcov}"].number_format = PCT
    ws4[f"B{r_unp_kg}"].number_format = KG
    # ★ 一句话成品串：缺价行数由公式实时计数，与 A1 同口径，永远不可能写死
    va_valid = "AND(" + process_valid + "," + ",".join(f"ISNUMBER({VA_TOTAL[k]})" for k in ("low","base","high")) + f",{VA_TOTAL['low']}>=0,{VA_TOTAL['base']}>={VA_TOTAL['low']},{VA_TOTAL['high']}>={VA_TOTAL['base']})"
    complete_check = f"AND(B{r_unp}=0,{va_valid})"  # price/process coverage, not quantity verification
    qty_notice = f"；{n_required_qty_assumed} 行应计入数量暂估，仅供规划" if n_required_qty_assumed else ""
    ws4[f"B{r_ppc_cal}"] = (
        f'=IF(AND(B{r_unp}=0,{va_valid}),"价格/工序完整 PPC（PPC = MAT + VA{qty_notice}）",'
        f'"不完整 PPC（PPC = MAT + VA，缺价 "&B{r_unp}&" 件未计入，'
        f'按质量覆盖 "&IF(ISNUMBER(B{r_cover}),TEXT(B{r_cover},"0.0%"),"未知")&IF({process_valid},"","；工序未完成")&"{qty_notice}）")')
    ws4[f"B{r_ppc_cal}"].font = BOLD_FONT

    # 方法占比：5 行分行披露（M1+M2 / M3 / M4 / M5 / 预留），不允许合并
    # ★ 必须接在 b2b 之后：接在 b2 之后会与「成本覆盖缺口」块字面重行、把它整块覆盖掉。
    s3 = b2b["next"] + 1
    ws4.cell(row=s3, column=1, value="方法占比（分行披露，不得合并成一个数）").font = SEC_FONT
    write_header(ws4, s3 + 1, ["方法", "件数", "金额", "占全口径 MAT", "说明"],
                 [30, 10, 14, 13, 46])
    method_rows = [
        ("M1 取证价", ("M1",), "可追溯到报价 / 发票"),
        ("M2 影子计算（材料成本）", ("M2",), "可在本工作簿复算；加工在 3-ProcessCost"),
        ("M3 校准锚点", ("M3",), "来自三份报告，须过 Fit Check"),
        ("M4 目录有来源区间", ("M4",), "来源与日期可追溯"),
        ("M5 工程暂估/合格目录代理", ("M5",), "区间宽，进待取证清单"),
        ("预留（隐含件）", None, "不计入已出价行数"),
    ]
    mr = s3 + 2
    for lab, mthds, nte in method_rows:
        if mthds:
            cnt = "+".join(f'COUNTIFS({rt_rng},"<>预留",{m_rng},"{m}")' for m in mthds)
            amt = "+".join(f'SUMIFS({amt_rng},{rt_rng},"<>预留",{m_rng},"{m}")' for m in mthds)
        else:
            cnt = f'COUNTIF({rt_rng},"预留")'
            amt = f'SUMIFS({amt_rng},{rt_rng},"预留")'
        ws4.cell(row=mr, column=1, value=lab).font = BODY_FONT
        ws4.cell(row=mr, column=2, value=f"={cnt}").font = BODY_FONT
        c = ws4.cell(row=mr, column=3, value=f"={amt}")
        c.number_format = MONEY
        c.font = BODY_FONT
        c4 = ws4.cell(row=mr, column=4, value=f'=IF($B${r_full}=0,"",C{mr}/$B${r_full})')
        c4.number_format = PCT
        c4.font = BODY_FONT
        ws4.cell(row=mr, column=5, value=nte).font = NOTE_FONT
        for i in range(1, 6):
            ws4.cell(row=mr, column=i).border = BORDER
        mr += 1
    row_m5 = s3 + 2 + 4
    row_res = s3 + 2 + 5

    rn = mr
    ws4.cell(row=rn, column=1, value="非锚定占比 =（M5 + 预留）÷ 全口径 MAT").font = BOLD_FONT
    c = ws4.cell(row=rn, column=4,
                 value=f'=IF($B${r_full}=0,"",(C{row_m5}+C{row_res})/$B${r_full})')
    c.number_format = PCT
    c.font = BOLD_FONT
    c.border = BORDER
    ws4.cell(row=rn, column=5, value="结论等级由这一个数决定；阈值在 1-Assumptions").font = NOTE_FONT
    nonanch = f"$D${rn}"

    # 结论等级（Step 7）
    rl = rn + 2
    ws4.cell(row=rl, column=1,
             value="结论等级（取各项最低档；阈值为经验设定，待校准）").font = SEC_FONT
    write_header(ws4, rl + 1, ["等级", "判据", "可给的结论"], [10, 34, 54])
    for i, (lvl, cond, allowed) in enumerate((
        (1, f'=IF({nonanch}<={ref["TH_M5_L1"]},"非锚定 ≤ 15% → 满足","不满足")',
         "功能域占比；Top-N 单件排序还须通过区间稳定性检查"),
        (2, f'=IF({nonanch}<={ref["TH_M5_L3"]},"非锚定 15%–40% → 满足","不满足")',
         "功能域区间与差距方向，不给单件排序"),
        (3, f'=IF({nonanch}>{ref["TH_M5_L3"]},"非锚定 > 40% → 满足","不满足")',
         "定性判断与数量级"),
    )):
        rr = rl + 2 + i
        ws4.cell(row=rr, column=1, value=lvl).font = BODY_FONT
        ws4.cell(row=rr, column=2, value=cond).font = BODY_FONT
        ws4.cell(row=rr, column=3, value=allowed).font = BODY_FONT
        for j in range(1, 4):
            ws4.cell(row=rr, column=j).border = BORDER
    level_formula = (f'=IF({nonanch}<={ref["TH_M5_L1"]},1,'
                     f'IF({nonanch}<={ref["TH_M5_L3"]},2,3))')
    ws4.cell(row=rl + 6, column=1, value="当前等级").font = BOLD_FONT
    ws4.cell(row=rl + 6, column=2, value=level_formula).font = BOLD_FONT
    ws4.cell(row=rl + 6, column=3,
             value="Top-N 出口须与此等级一致；等级 2 及以下不导出单件排序").font = NOTE_FONT

    # 功能域透视
    sp = rl + 9
    ws4.cell(row=sp, column=1,
             value="功能域透视（Function × Category；只对 Counted Amount 求和）").font = SEC_FONT
    write_header(ws4, sp + 1, ["Function", "Category", "MAT", "Share %", "说明"],
                 [12, 20, 14, 11, 40])
    cats = sorted({(p["func"], p["cat"]) for p in parts})
    # ★ 预留行必须也进透视，否则透视永远不闭合（曾差 −76.13，恰好等于预留合计）
    res_func, res_cat = prefix, "隐含件预留"
    sr = sp + 2
    for i, (fu, ca) in enumerate(cats):
        rr = sr + i
        ws4.cell(row=rr, column=1, value=fu).font = BODY_FONT
        ws4.cell(row=rr, column=2, value=ca).font = BODY_FONT
        c = ws4.cell(row=rr, column=3,
                     value=f'=SUMIFS({amt_rng},{FUNC_B},"{fu}",{CAT_B},"{ca}")')
        c.number_format = MONEY
        c.font = BODY_FONT
    rr = sr + len(cats)
    ws4.cell(row=rr, column=1, value=res_func).font = BODY_FONT
    ws4.cell(row=rr, column=2, value=res_cat).font = BODY_FONT
    c = ws4.cell(row=rr, column=3,
                 value=f'=SUMIFS({amt_rng},{RT_B},"预留")')
    c.number_format = MONEY
    c.font = BODY_FONT
    ws4.cell(row=rr, column=5,
             value="隐含件预留（Chem+Scrap / 紧固件），只计全口径").font = NOTE_FONT
    n_piv = len(cats) + 1
    tot_row = sr + n_piv
    ws4.cell(row=tot_row, column=1, value="合计").font = BOLD_FONT
    c = ws4.cell(row=tot_row, column=3, value=f"={mat_full}")
    c.number_format = MONEY
    c.font = BOLD_FONT
    for i in range(n_piv):
        c4 = ws4.cell(row=sr + i, column=4,
                      value=f'=IF($C${tot_row}=0,"",C{sr + i}/$C${tot_row})')
        c4.number_format = PCT
        c4.font = BODY_FONT
    ws4.cell(row=tot_row + 1, column=1,
             value="闭合差（透视各行合计 − 明细全口径合计；必须恒为 0）").font = WARN_FONT
    c = ws4.cell(row=tot_row + 1, column=3,
                 value=f'=SUM(C{sr}:C{tot_row - 1})-C{tot_row}')
    c.number_format = MONEY
    c.font = WARN_FONT

    # 待取证清单
    tp = tot_row + 3
    ws4.cell(row=tp, column=1,
             value="待取证清单（按 (High − Low) × Qty 降序，前 10）").font = SEC_FONT
    write_header(ws4, tp + 1, ["Part No", "Name", "方法", "区间宽度×数量", "优先级"],
                 [16, 34, 10, 15, 10])
    ranked = sorted(parts, key=lambda p: -(((p["high"] or 0) - (p["low"] or 0)) * p["qty"]))
    tr = tp + 2
    for i, p in enumerate([x for x in ranked if x["priced"]][:10], start=1):
        ws4.cell(row=tr, column=1, value=p["part"]).font = BODY_FONT
        ws4.cell(row=tr, column=2, value=p["name"]).font = BODY_FONT
        ws4.cell(row=tr, column=3, value=p["method"]).font = BODY_FONT
        c = ws4.cell(row=tr, column=4,
                     value=f'=IFERROR((\'2-BOM\'!${B["p_high"]}{p["row"]}'
                           f'-\'2-BOM\'!${B["p_low"]}{p["row"]})'
                           f'*\'2-BOM\'!${B["qty"]}{p["row"]},"")')
        c.number_format = MONEY
        ws4.cell(row=tr, column=5, value=i).font = BODY_FONT
        tr += 1
    unpriced = [p for p in parts if not p["priced"]]
    if unpriced:
        tr += 1
        ws4.cell(row=tr, column=1,
                 value="未定价行（不计入合计，需补取证价或型号）").font = WARN_FONT
        tr += 1
        for p in unpriced:
            ws4.cell(row=tr, column=1, value=p["part"]).font = BODY_FONT
            ws4.cell(row=tr, column=2, value=p["name"]).font = BODY_FONT
            ws4.cell(row=tr, column=3, value=p["reason"][:250]).font = NOTE_FONT
            tr += 1

    # PPT_EXPORT
    # Base 排名相邻件若区间交叉，则不能把 Top-N 排名写成确定顺序。
    rank_parts = sorted((p for p in parts if p["counted"]),
                        key=lambda p: -(p["base"] or 0) * p["qty"])
    rank_pairs = list(zip(rank_parts[:10], rank_parts[1:11]))
    rank_checks = [f"'2-BOM'!${B['amt_low']}{a['row']}>'2-BOM'!${B['amt_high']}{b['row']}"
                   for a, b in rank_pairs]
    rank_stable = "AND(" + ",".join(rank_checks) + ")" if rank_checks else "TRUE"
    px = tr + 2
    ws4.cell(row=px, column=1,
             value="PPT_EXPORT（固定块，供幻灯片生成器按名取值）").font = SEC_FONT
    write_header(ws4, px + 1, ["键", "值", "说明"], [26, 32, 58])
    ppr = px + 2
    ppt = [
        # ★ P0-4：completeness 只看**应计入件**（汇总件）的缺价；参考件缺价不阻断
        #   完整性，另见 ref_unpriced_n / full_row_coverage。
        ("process_status", f'=IF({process_valid},"complete","partial")', "已选 L0 工序有效性；已排除 BOM 行不贡献金额"),
        ("invalid_process_steps", f'={process_invalid}', "必要工序无效/缺输入数，不自动走 L2"),
        ("completeness", f'=IF({complete_check},"complete","partial")',
         "应计入件价格覆盖率；可信度另看 m5_reserve_share 与 level"),
        # ★ 图表标题要用的**成品字符串**：不靠人去拼，避免在 PPT 里手写错口径。
        #   partial 时的缺价件数与完整串一律取自 B{r_ppc_cal}，与 4-Summary 同源。
        ("subtotal_label", f"=B{r_ppc_cal}",
         "直接粘为图表/表头标题；与 4-Summary「PPC 口径」同一格，不可能写出两种说法"),
        ("m5_reserve_share", f"={nonanch}", "兼容键：M5 与零额历史预留占 MAT"),
        ("m5_share", f'=IF($B${r_full}=0,"",C{row_m5}/$B${r_full})', "M5 实物金额占 MAT"),
        ("mat_anchored", f"=B{r_anch}", "M1–M4"),
        ("mat_full", f"=B{r_full}", "含 M5 与预留"),
        ("va_base", f"=B{r_va}", "VA 合计（L0 + L2，MOH 已包含）"),
        ("ppc_base", f"=B{r_ppc}", "MAT + VA"),
        ("ppc_low", f"=B{r_plo}", "区间下界"),
        ("ppc_high", f"=B{r_phi}", "区间上界"),
        ("caliber", "PPC = MAT + VA（Bosch ME / PCB-CN 口径）", "口径声明"),
        ("price_base_year", "=" + ref["PRICE_BASE"], "价格基期"),
        ("target_year", "=" + ref["TARGET_YEAR"], "目标年份"),
        ("level", level_formula, "结论等级"),
        ("topn_rank_stability", f'=IF({rank_stable},"稳定","区间重叠")',
         "按 Base 排序后比较相邻件 Low/High；区间重叠时不得宣称确定排名"),
        ("topn", f'=IF(AND({nonanch}<={ref["TH_M5_L1"]},{rank_stable}),"允许","不导出")',
         "Top-N 单件排序导出开关；非锚定占比及区间稳定性须同时过闸"),
        ("unpriced_n", f"=B{r_unp}", "应计入件未定价数；目标为 0，非 0 时合计是不完整小计"),
        ("unpriced_share", f"=B{r_unp_share}", "未定价占比（按应计入件数）"),
        ("coverage_by_mass", f"=B{r_cover}", "质量覆盖（物理层级，非成本口径）；null 串见 subtotal_label"),
        ("full_row_coverage", f"=B{r_fullcov}", "全实物行（含参考件）有价占比；参考件缺价不阻断完整性"),
        ("ref_unpriced_n", f"=B{r_ref_unp}", "参考件缺价数；进规划参考价队列，不进完整性分母"),
        ("no_family_n", f"=B{r_nofam}", "其中 Fit=Unknown（无同类价格族）的件数"),
        ("ppc_label", f"=B{r_ppc_cal}", "完整 / 不完整 PPC 的成品字符串"),
        ("qty_assumed_n", n_qty_assumed, "数量或父子换算暂估件数；须单独复核"),
        ("required_qty_assumed_n", n_required_qty_assumed, "应计入行的数量暂估数"),
        ("quantity_status", "planning_only" if n_required_qty_assumed else "no_assumed_required_qty", "数量暂估时仅供规划；无暂估不等于已实测"),
        ("id_assumed_n", n_id_assumed, "缺件号、使用临时行号的件数"),
    ]
    for k, v, nte in ppt:
        ws4.cell(row=ppr, column=1, value=k).font = BODY_FONT
        # ★ 第 2 列可能是公式或纯文本（caliber），公式必须原样写入
        c = ws4.cell(row=ppr, column=2, value=v)
        c.font = BODY_FONT
        if k in ("m5_reserve_share","m5_share") or k in ("unpriced_share", "coverage_by_mass",
                                            "full_row_coverage"):
            c.number_format = PCT
        elif k in ("mat_anchored", "mat_full", "va_base", "ppc_base", "ppc_low", "ppc_high"):
            c.number_format = MONEY
        ws4.cell(row=ppr, column=3, value=nte).font = NOTE_FONT
        ppr += 1

    # 结论句（全部数字来自公式，无手写数）
    # ★ 缺价 > 0 时这句话必须自称「不完整 PPC」，否则读者会把缺件的合计当成完整成本。
    # ★ P0-4：待补件数 = 应计入件（汇总件）未定价数；参考件缺价不进这个数，
    #   另在全实物行覆盖披露行单独给出。
    ws4["A1"] = (
        f'="清单 "&COUNTIF({rt_rng},"汇总件")&" 个应计入件,已出价 "'
        f'&COUNTIFS({rt_rng},"汇总件",{VALID_B},TRUE)&",待补 "'
        f'&COUNTIFS({rt_rng},"汇总件",{VALID_B},FALSE)'
        f'&IF(B{r_unp}=0,";","(按质量覆盖 "&IF(ISNUMBER(B{r_cover}),TEXT(B{r_cover},"0.0%"),"未知")&");")'
        f'&IF({complete_check},"价格/工序完整 PPC ","不完整 PPC ")&"{qty_notice} "'
        f'&IF(ISNUMBER(B{r_ppc}),TEXT(B{r_ppc},"#,##0"),"不可用")&" 元/台(区间 "&IF(ISNUMBER(B{r_plo}),TEXT(B{r_plo},"#,##0"),"不可用")'
        f'&"–"&IF(ISNUMBER(B{r_phi}),TEXT(B{r_phi},"#,##0"),"不可用")&"),其中 M5 与预留占 "&TEXT({nonanch},"0.0%")&"。"'
    )
    ws4["A1"].font = Font(name="微软雅黑", size=11, bold=True, color="1F3864")
    ws4.freeze_panes = "A3"

    # ============================================================ 5-Opportunities
    ws5 = wb.create_sheet("5-Opportunities")
    opp_labels, opp_widths, O = make_cols(OPP_SPEC)
    ws5["A1"] = "降本机会 —— 毛 / Effort / 净分列；同一成本项目只计一次"
    ws5["A1"].font = TITLE_FONT
    ws5["A2"] = ("★ 净潜力 = 毛潜力 − Effort，仅当两者均为 CNY/pc；工装（kCNY / mCNY）另列，"
                 "不折算进单件。同防重复计数组的措施不得重复计节省。")
    ws5["A2"].font = WARN_FONT
    write_header(ws5, 4, opp_labels, opp_widths)
    allowed = {"mat_imp": ("MAT", "无", ""), "va_imp": ("VA", "无", ""),
               "tool_imp": ("Tooling", "无", "")}
    orow = 5
    for o in (opps or []):
        # 归属列语义校验：值必须与列名一致，不能只判非空
        for k, ok in allowed.items():
            if o[k] not in ok:
                o[k] = "无"
        net = (f'=IF(AND(ISNUMBER(${O["gross"]}{orow}),ISNUMBER(${O["effort"]}{orow})),'
               f'${O["gross"]}{orow}-${O["effort"]}{orow},"")')
        write_body(ws5, orow, [
            o["id"], o["title"], o["now"], o["alt"], o["mech"],
            o["gross"], o["effort"], net, o["mat_imp"], o["va_imp"], o["tool_imp"],
            o["in_dtc"], o["in_rpp"], o["phase"], o["mech_tag"], o["dedup"],
            o["hg"], o["conf"], o["risk"], o["weeks"], o["status"], o["prio"],
        ], "Estimated")
        for k in ("gross", "effort", "net"):
            ws5[f"{O[k]}{orow}"].number_format = MONEY
        orow += 1
    if not opps:
        orow = note(ws5, orow, "未提供机会表：本表为空。降本次目属产品数据，不由生成器编造。",
                    WARN_FONT)
    orow = note(ws5, orow + 1,
                "★ MAT Impact 只接受 MAT/无/空；VA Impact 只接受 VA/无/空；"
                "Tooling Impact 只接受 Tooling/无/空。")
    orow = note(ws5, orow,
                "★ HG 记实施成熟度（0–5），证据可信度（Verified / Modeled / Hypothetical）"
                "另记一列，两坐标独立。")
    orow = note(ws5, orow, "★ 外部条目一律 Hypothetical：不得从 CSV 带进 Verified / HG4 / HG5。")
    ws5.freeze_panes = "C5"

    # ============================================================ 6-Sensitivity
    ws6 = wb.create_sheet("6-Sensitivity")
    sens_labels, sens_widths, S = make_cols(SENS_SPEC)
    ws6["A1"] = "敏感性 —— 单因子 Low/Base/High；影响额取绝对值，方向另列"
    ws6["A1"].font = TITLE_FONT
    ws6["A2"] = ("★ 影响额取绝对值 + 单列方向说明；取绝对值后不得再用符号判断增减。"
                 "禁止『总成本 ±10%』式假敏感性。")
    ws6["A2"].font = WARN_FONT
    write_header(ws6, 4, sens_labels, sens_widths)
    def method_sum(amount_range, method):
        return f'=SUMIFS({amount_range},{rt_rng},"<>预留",{m_rng},"{method}")'

    def reserve_sum(amount_range):
        return f'=SUMIFS({amount_range},{rt_rng},"预留")'

    l2_row = va_first + 1
    sens = [
        ("M2 材料单价区间", "M2 已计入金额",
         method_sum(lo_rng, "M2"), method_sum(amt_rng, "M2"), method_sum(hi_rng, "M2"),
         "因子↑→成本↑", "材料单价假设传播到已计入 M2 件；加工另见 VA",
         "2-BOM M2 / MAT_PRICE_LOW_RATIO / HIGH_RATIO"),
        ("VA 比例 k", "未建工序 MAT × k",
         f"='3-ProcessCost'!${V['low']}${l2_row}",
         f"='3-ProcessCost'!${V['base']}${l2_row}",
         f"='3-ProcessCost'!${V['high']}${l2_row}",
         "因子↑→成本↑", "只作用于 L2 覆盖的 MAT；MOH 已包含",
         "K_VA_LOW / BASE / HIGH"),
        ("M5 价格区间", "M5 已计入金额",
         method_sum(lo_rng, "M5"), method_sum(amt_rng, "M5"), method_sum(hi_rng, "M5"),
         "区间端点变化", "逐件代理价区间同向变化的保守情景",
         "2-BOM Price Low / Base / High"),
        ("隐含件预留区间", "预留金额",
         reserve_sum(lo_rng), reserve_sum(amt_rng), reserve_sum(hi_rng),
         "停用", "历史兼容行固定为零；真实遗漏另列实物",
         "2-BOM RESERVE"),
    ]
    if n_qty_assumed:
        q_refs = ",".join(f"'2-BOM'!${B['price']}${p['row']}" for p in parts
                          if p["counted"] and p["qty_assumed"])
        sens.append(("暂估数量各 +1（增量）", "当前数量暂估口径", 0, 0,
                     f"=SUM({q_refs})" if q_refs else 0,
                     "数量↑→成本↑", "所有计入的暂估数量行各加 1 件；情景增量，不是预测高值",
                     "2-BOM Quantity Basis / Unit Price"))
    srow = 5
    for drv, pbase, lo, ba, hi, dirc, nte, src in sens:
        impact = f'=MAX(ABS({S["low"]}{srow}-{S["base"]}{srow}),ABS({S["high"]}{srow}-{S["base"]}{srow}))'
        share = f'=IFERROR({S["impact"]}{srow}/\'4-Summary\'!$B${r_ppc},"")'
        write_body(ws6, srow, [drv, pbase, lo, ba, hi, impact, share, dirc, nte, src],
                   "Estimated")
        for col in ("low", "base", "high", "impact"):
            ws6[f"{S[col]}{srow}"].number_format = MONEY
        ws6[f"{S['share']}{srow}"].number_format = PCT
        srow += 1
    srow = note(ws6, srow + 1,
                "★ 年产量、采购阶梯、PCB 层数、SG&A 尚未接入本工作簿敏感性公式；"
                "缺输入时不展示虚构影响额。", WARN_FONT)
    srow = note(ws6, srow,
                "★ 一旦建模，影响额须取 ABS() 并把方向写进方向列——"
                "取绝对值后再用符号判增减会得出相反结论。")
    ws6.freeze_panes = "A5"

    # ============================================================ 7-Evidence
    ws7 = wb.create_sheet("7-Evidence")
    evd_labels, evd_widths, _ = make_cols(EVD_SPEC)
    ws7["A1"] = "证据与缺口 —— 来源写到可复核粒度；待确认问题写『缺什么证据能回答』"
    ws7["A1"].font = TITLE_FONT
    write_header(ws7, 3, evd_labels, evd_widths)
    m5_parts = [p for p in parts if p["method"] == "M5"]
    wide = [p for p in parts if p["tier"] == "[宽>10×]"]
    ev_rows = [
        ("M5 清单", f"{len(m5_parts)} 行使用 M5 工程暂估/合格目录代理；不得用于定点谈判",
         "2-BOM Price Method = M5", "Estimated", "低", "MAT",
         "逐件补型号 / 规格并重匹配目录；自制结构件可建 M2，电子件优先补按件报价", ""),
        ("[宽>10×] 清单", f"{len(wide)} 行区间宽于 10×",
         "2-BOM Unit Price Basis 含 [宽>10×]", "Estimated", "低", "MAT",
         "先用可见属性拆子档；拆不开再补取证", ""),
        ("出价覆盖", f"='4-Summary'!B{r_fullcov}",
         "2-BOM Price Method / Unit Price", "Calculated", "按方法分级", "MAT",
         "优先核实高金额、高宽度的 M5 件", ""),
        # ★ 缺族就标 Unknown，不为凑覆盖率为缺族件借别的族的价格。
        #   代价是合计变成不完整小计，因此本行与 4-Summary「成本覆盖缺口」同源披露。
        # ★ P0-4/P0-5：完整性分母 = 应计入件（汇总件）；质量覆盖按物理层级独立去重，
        #   参考件质量已含在父件净重里，不重复计入。
        ("工序完整性", f'=IF({process_valid},"已计入工序有效","工序未完成：补齐关键输入；不自动改走L2")',
         "3-ProcessCost Required Step Valid", "Calculated", "按输入", "VA", "核对节拍/费率/良率和 BOM 贡献边界", ""),
        ("价格与 PPC 完整性", f"='4-Summary'!B{r_ppc_cal}",
         "4-Summary / Valid Interval", "Calculated", "按证据", "MAT/VA",
         "缺价先定向取证，后工程估价回填；参考件另补", ""),
        ("质量覆盖口径",
         f"质量覆盖 = 1 − 未定价质量 ÷ 汇总件质量（净重 × 每总成数量，独立物理层级去重）；"
         f"参考件质量 {mass_ref:.3f} kg；未证实包含关系时质量覆盖显示未知；"
         f"{n_zero_kg} 个应计入件净重为 0/缺失（不计入质量分母，件数口径仍覆盖）",
         "1-Assumptions L_TOTAL_KG / L_UNPRICED_KG + 4-Summary 质量覆盖行",
         "Calculated", "中", "MAT",
         "缺什么：净重缺失件的称重数据；质量覆盖不设阈值，只作披露", ""),
        ("计价单位纯度",
         "目录 CNY/set（整套）行不参与单件匹配：现存的 IGBT 模块整套、"
         "DC-Link 整套、PTC+HVAC 连接器整套都不会被折成单件价；"
         "CNY/kg、CNY/m2 行按净重 / 面积换算并在 Fit Check 标注换算方式",
         "catalog_v1x.match_price 的 set 过滤 + 2-BOM Fit Check",
         "Verified", "高", "MAT",
         "需要成套价时必须显式给出套装边界，不能拿单件清单反推", ""),
        ("数量与身份缺口", f"{n_qty_assumed} 行数量/父子换算暂估；{n_id_assumed} 行缺件号",
         "2-BOM Quantity Basis / Quantity Evidence / Counted Note", "Unknown", "低", "MAT",
         "补原始件号、每总成数量及父子数量口径", ""),
        ("VA 方法层级",
         f"VA = L0（有工序行的件）+ L2（k 覆盖未建工序的 MAT）混合口径；"
         f"k = {run_params['K_VA_LOW']:.3f} / {run_params['K_VA_BASE']:.3f} / {run_params['K_VA_HIGH']:.3f}",
         "3-ProcessCost 方法层级列", "Estimated", "中", "VA",
         "缺什么：供应商 SMT 单点成本、产量、人工工作量（HCi）", ""),
        ("PDC 覆盖", f"{len(routed_parts)} 个件建了 L0 工序；"
                  "其余件分两类：M1/M3/M4/M5 的加工已含在交付价里，"
                  "M2 且无工序行的件由 L2 比例 k 覆盖",
         "3-ProcessCost Step 列", "Estimated", "中", "VA",
         "缺什么：自制 / 外购的真实分工与采购对象", ""),
        ("MOH 口径", "MOH 只用于 VA 内部拆分，未在 VA 之上叠加",
         "1-Assumptions MOH_RATIO", "Estimated", "中", "VA",
         "缺什么：报告的分项间接费比例表", ""),
        ("隐含件预留", "自动比例补偿停用；兼容行固定为零，遗漏物料须有证据并单列",
         "2-BOM RESERVE 兼容零额行", "Calculated", "—", "MAT",
         "未知遗漏只披露；已含外购总成不得另计", ""),
        ("工装", "件价是否含工装由 Tooling In Price 承载；未明说时记 '?'；"
                 "仅有单列工装证据且未包含在费率时，L0 终工序按有效寿命和生命周期需求摊销；缺数据不虚构",
         "2-BOM Tooling In Price", "Estimated", "中", "工装摊销",
         "缺什么：模具费报价、寿命模次", ""),
        ("产量", "生命周期需求可用于有证据的独立工装摊销；无采购阶梯/产量场景证据时不展示虚构影响额",
         "当前模型未包含产量驱动", "Unknown", "无", "折旧 / 摊销",
         "缺什么：项目产量规划", ""),
        ("价格基期", "目录逐行 Price Year 混合；未做跨年调整，不可声称全部同年可比",
         "目录 Price Year + 1-Assumptions PRICE_BASE", "Estimated", "中", "全部",
         "缺什么：目标年份的物料价格指数", ""),
        ("证据状态口径", "竞品成本最高 Estimated；计算状态 F（公式可复算）/ M（手输），"
                     "F 不代表已验证",
         "本表", "Verified", "高", "—", "无需补充", ""),
        ("版本说明", "本工作簿为 Should-Cost 口径（PPC = MAT + VA，M1–M5）；"
                 "参数与列名的唯一真源是本生成器与 1-Assumptions",
         "1-Assumptions + 本文件 PARAMS", "Verified", "高", "—",
         "口径变更须同时改生成器、1-Assumptions 与 workbook-spec.md 三处", ""),
        ("来源保密", "基准数据来自 Bosch Confidential 报告：引用保留来源，"
                 "按报告访问范围存放，不外发",
         "Bosch CTM / P2 / PTU", "Verified", "高", "—",
         "不得把数值放到公开渠道检索", ""),
    ]
    e = 4
    for row in ev_rows:
        write_body(ws7, e, list(row), row[3])
        e += 1
    e = note(ws7, e + 1,
             "★ 待确认缩写原样保留：PDOH、RPP、RBHP、EVOB、PMoC、PM5、HCi、PCi、HSP、"
             "CIPG、EAC、DCL。", WARN_FONT)
    ws7.freeze_panes = "A4"

    out.parent.mkdir(parents=True, exist_ok=True)
    format_should_cost(wb,bom_last=bom_last,process_last=proc_last)
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.calculation.calcMode = "auto"
    save_workbook_atomic(wb, out)
    return {"out": str(out), "rows": len(parts), "reserve_rows": n_res,
            "priced": n_priced, "unpriced": n_unpriced, "m5": n_m5,
            "pdc_parts": len(routed_parts), "va_total_row": va_total_row,
            "ppc_row": r_ppc, "nonanch_row": rn, "bom_last": bom_last}


# ================================================================ CLI
def main() -> int:
    ap = argparse.ArgumentParser(description="Should-Cost 工作簿生成器 v1x")
    ap.add_argument("--bom", required=True, help="叶件清单 CSV")
    ap.add_argument("--out", required=True, help="输出 xlsx，正式交付位于 reports/")
    ap.add_argument("--overwrite", action="store_true", help="明确允许更新同一任务的既有输出")
    ap.add_argument("--attrs", help="属性表 CSV（九类材料分层 / 采购对象，可选）")
    ap.add_argument("--prices", help="取证/工程估价 CSV（M1/M3/M5）")
    ap.add_argument("--strict-m5", action="store_true", help="New analysis: require task-local model, explicit base, purchasing quantity and reconciled parameter breakdown for supplied M5")
    ap.add_argument("--opps", help="降本机会 CSV（可选）")
    ap.add_argument("--catalog", help="价格目录 CSV（默认 v1x 目录）")
    ap.add_argument("--parameters", help="获准本地工程参数覆盖 CSV；不改永久默认值")
    ap.add_argument("--product", default="Product", help="显示名称，不作为已核验产品身份")
    ap.add_argument("--product-id", default=None, help="与 Benchmark 0-Scope 相同的显式 Product ID")
    ap.add_argument("--scope-id", default=None, help="与 Benchmark 0-Scope 相同的显式 Scope ID")
    ap.add_argument("--function-prefix", default=None)
    ap.add_argument("--no-catalog-fill", action="store_true",
                    help="已废弃；逐件必须出价，本地目录始终用于补价")
    ap.add_argument("--no-benchmark-fill", action="store_true",
                    help="[已废弃] 旧名，等同 --no-catalog-fill")
    a = ap.parse_args()

    if a.no_benchmark_fill or a.no_catalog_fill:
        print("WARN: --no-catalog-fill 已废弃；每个实物件必须出价，本地目录仍用于补位", file=sys.stderr)

    target = require_new_output(report_path(Path(a.out)), a.overwrite)
    leaves = load_leaves(Path(a.bom))
    catalog = load_catalog(Path(a.catalog) if a.catalog else None)
    info = build(
        leaves, target, product=a.product,
        attrs=load_attrs(Path(a.attrs) if a.attrs else None),
        prices=load_prices(Path(a.prices) if a.prices else None, strict_m5=a.strict_m5),
        catalog=catalog,
        opps=load_opps(Path(a.opps) if a.opps else None),
        src_names={"leaves": Path(a.bom).name, "product_id": a.product_id, "scope_id": a.scope_id},
        func_prefix=a.function_prefix, parameters=a.parameters,
    )
    print("OK", info)
    print("NEXT REQUIRED: recalculate all formulas in local Excel (CalculateFullRebuild or full recalculation), save, verify the Excel deliverable; openpyxl does not write formula caches. HTML/PPTX generation is paused.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
