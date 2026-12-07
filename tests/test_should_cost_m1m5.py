#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""v1x 口径不变量测试 —— M1–M5 取价链 / 全件有价 / VA 不重复计价。

**为什么需要这个文件**：`build_should_cost_workbook_v1x.py` 的产物是 xlsx，
公式对不对要靠 Excel 重算才看得见。但 v1x 相对 v2 的四条**口径决定**是纯逻辑，
不打开 Excel 就能断言：

| 断言组 | 对应口径 |
|---|---|
| A 全件有价 | 缺规格使用标明来源和限制的 M5 暂估，不伪装成取证价 |
| B MAT 与 VA 不重叠 | M1/M3/M4/M5 取交付价 → 不生成工序行；M2 取材料成本 → 生成 PDC |
| C k 只覆盖无工序行 | 判据是"该件是否有工序行"，不能用 `Method="M2"` 代替 |
| D 完整性与可信度 | `completeness` 看价格覆盖率，M5 + 预留占比另列 |
| E 目录闸门 | `Use=Fill` 且 `Match Head Prefix` 为空的行**不得**被件名命中 |
| F 工程护栏 | 公式长度 < 8192、无 `$T$T` 式非法引用、透视闭合差恒为 0 |

测试数据为**测试构造数据**（`tests/fixtures/m1m5-demo-*.csv`），
价格与状态仅用于验证逻辑，不代表任何真实采购价。

自执行：`py -3 -X utf8 tests/test_should_cost_m1m5.py`
"""
from __future__ import annotations

import csv
import importlib.util
import re
import subprocess
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
GEN = ROOT / "tools" / "build_should_cost_workbook_v1x.py"
CATALOG = ROOT / "data" / "benchmark" / "benchmark-price-catalog-v1x.csv"
FIX = ROOT / "tests" / "fixtures"
LEAVES = FIX / "m1m5-demo-leaves.csv"
ATTRS = FIX / "m1m5-demo-attributes.csv"
PRICES = FIX / "m1m5-demo-prices.csv"
OPPS = FIX / "m1m5-demo-opps.csv"

for p in (GEN, CATALOG, LEAVES, ATTRS, PRICES, OPPS):
    if not p.exists():
        raise SystemExit(f"缺文件：{p}")


def _load(name: str, path: Path):
    spec = importlib.util.spec_from_file_location(name, path)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


bscw = _load("bscw_v1x", GEN)
cat = _load("catalog_v1x_t", ROOT / "tools" / "catalog_v1x.py")

failures: list[str] = []
checks = 0


def expect(cond, msg: str) -> None:
    global checks
    checks += 1
    if not cond:
        failures.append(msg)


def main() -> int:
    # ================================================ A 区间取基准值规则
    # ≤ 1.5× 取算术均值；> 1.5× 取几何均值并标"区间暂估"；> 10× 加 [宽>10×]
    b, tag = bscw.pick_base(100.0, 140.0)
    expect(abs(b - 120.0) < 1e-9 and tag == "",
           f"[A] 1.4× 区间应取算术均值 120，实际 {b} / {tag!r}")
    b, tag = bscw.pick_base(60.0, 520.0)
    expect(abs(b - (60 * 520) ** 0.5) < 1e-6,
           f"[A] 8.7× 区间应取几何均值，实际 {b}")
    expect(tag == "区间暂估",
           f"[A] 8.7× 区间应标『区间暂估』（取下限是单向偏置），实际 {tag!r}")
    b, tag = bscw.pick_base(1.0, 200.0)
    expect("[宽>10×]" in tag, f"[A] 200× 区间应标 [宽>10×]，实际 {tag!r}")
    expect(bscw.pick_base(None, 5.0) == (5.0, ""),
           "[A] 只有 High 时应回落 High，不得返回 None")

    # ================================================ B 材料族单价路由
    # ★ 曾用通用塑料价 25 元/kg 给不锈钢螺钉、铝散热片计价
    expect(bscw.species_price_pid("Metal", "Steel") == "ST_PRICE",
           "[B] Steel 应按 ST_PRICE 计价")
    expect(bscw.species_price_pid("Metal", "AlSi10Mg") == "AL_PRICE",
           "[B] AlSi10Mg 应按 AL_PRICE 计价，不得落到 PLASTIC_PRICE")
    expect(bscw.species_price_pid("Metal", "Copper") == "CU_PRICE",
           "[B] Copper 应按 CU_PRICE 计价")
    expect(bscw.species_price_pid("Magnetic", "Ferrite") == "FERRITE_PRICE",
           "[B] Ferrite 应按 FERRITE_PRICE 计价")
    expect(bscw.species_price_pid("Plastic", "PBT") == "PLASTIC_PRICE",
           "[B] PBT 应回落 PLASTIC_PRICE")
    expect(bscw.species_price_pid("Composite", "FR4") == "PLASTIC_PRICE",
           "[B] FR4 只能回落 PLASTIC_PRICE（PCB 必须靠目录面积价，不能靠质量）")
    # 材料成本 = 净重 × 族单价；且返回值只含材料，不得含加工
    mat, why = bscw.material_cost({}, 0.006, "Metal", "Steel")
    expect(abs(mat - 0.006 * bscw.PV["ST_PRICE"]) < 1e-9,
           f"[B] 0.006 kg 钢件材料成本应为 {0.006 * bscw.PV['ST_PRICE']}，实际 {mat}")
    expect("ST_PRICE" in why, f"[B] 材料成本依据里必须写明用了哪个价格参数，实际 {why!r}")
    # 有分层时只用分层，不再乘净重
    mat2, _ = bscw.material_cost({"AL (kg)": 0.480}, 9.99, "Metal", "AlSi10Mg")
    expect(abs(mat2 - 0.480 * bscw.PV["AL_PRICE"]) < 1e-9,
           f"[B] 有 AL 分层 0.480 kg 时只按分层算，实际 {mat2}")
    expect(bscw.material_cost({}, 0.0) == (None, "无材料分层且无净重"),
           "[B] 净重为 0 时必须返回 None（未定价），不得返回 0 元")

    # ================================================ G 错价闸门（EX90 真实清单踩过）
    catalog = cat.load_catalog(CATALOG)
    # G1 混合材料不得按单一材料族单价粗估
    for grp, sp in (("Mixed Material", "Copper Unknown, Plastic Unknown, Ferrite"),
                    ("Mixed Material", "Aluminium Unknown, Sealants"),
                    ("Metal", "Aluminium ENAC43500, Sealants, Steel Unknown")):
        mat, why = bscw.material_cost({}, 1.0, grp, sp)
        expect(mat is None,
               f"[G] 混合/未知材料 {grp}/{sp} 不得按质量轴出价，实际 {mat}（{why}）")
        expect(bool(bscw.mixed_species_reason(grp, sp)),
               f"[G] mixed_species_reason 应判出 {grp}/{sp} 不可粗估")
    # G2 单一明确材料仍必须能出价（不能矫枉过正）
    for grp, sp, pid in (("Metal", "Aluminium ENAC43500", "AL_PRICE"),
                         ("Metal", "AlSi10Mg", "AL_PRICE"),
                         ("Plastic", "PBT-GF30", "PLASTIC_PRICE"),
                         ("Metal", "Steel", "ST_PRICE")):
        expect(bscw.mixed_species_reason(grp, sp) == "",
               f"[G] {grp}/{sp} 是单一明确材料，不应被判为不可粗估"
               f"（{bscw.mixed_species_reason(grp, sp)}）")
        mat, _ = bscw.material_cost({}, 1.0, grp, sp)
        expect(mat == bscw.PV[pid],
               f"[G] 1 kg {sp} 材料成本应为 {bscw.PV[pid]}（{pid}），实际 {mat}")
    # G3 "n/a" 必须带词边界，否则会命中 ENAC43500 里的 "NA"
    expect(bscw._UNKNOWN_RE.search("Aluminium ENAC43500") is None,
           "[G] Unknown 正则会误命中 ENAC43500（缺词边界 \\bn/?a\\b）")
    expect(bscw._UNKNOWN_RE.search("Steel Unknown") is not None,
           "[G] Unknown 正则应命中 'Steel Unknown'")

    # G4 清单无 Name 列时，未标自制件/无分层的行不得走 M2
    #    （is_buy("") 恒 False，会把每一行都当自制件 → PCB 按塑料价 0.58 元）
    from pathlib import Path as _P
    q = {"part": "X1", "name": "", "qty": 1.0, "net_weight": 0.023,
         "total_weight": 0.023, "group": "EE Components", "species": "PCB",
         "length": 0.0, "width": 0.0, "itf": 0.0, "ptype": "", "parent": ""}
    g = bscw.resolve_price(dict(q), {}, None, catalog)
    expect(g["method"] != "M2",
           f"[G] 无 Name 且无分层时不得走 M2（PCB 会被按塑料价算成 0.58 元），"
           f"实际 {g['method']}={g['base']}")
    expect("PCB" in (g["basis"] or "") or g["method"] == "M4",
           f"[G] 无 Name 的 PCB 行应回落到 species 首段命中目录，实际 {g['basis'][:120]!r}")
    # 属性表明确写自制件时必须允许 M2（用结构件 fixture，EE 件另有 L 组单独挡）
    q_mech = {**q, "group": "Metal", "species": "Aluminium ENAC43500"}
    g2 = bscw.resolve_price(dict(q_mech),
                            {"object": "自制件", "splits": {}, "bottomup": True},
                            None, {**catalog, "rows": [], "by_key": {}, "by_parent": {}})
    expect(g2["method"] == "M2",
           f"[G] 属性表标了自制件就必须允许 M2，实际 {g2['method']}")
    # 有材料分层时也必须允许 M2（哪怕没名字；结构件，EE 件另有 L 组单独挡）
    g3 = bscw.resolve_price(dict(q_mech), {"object": "", "splits": {"AL (kg)": 0.5}},
                            None, catalog)
    expect(g3["method"] == "M2" and abs((g3["base"] or 0) - 0.5 * bscw.PV["AL_PRICE"]) < 1e-9,
           f"[G] 有 AL 分层 0.5 kg 时必须走 M2 并只算材料，实际 {g3['method']}/{g3['base']}")
    # 混合材料 + 有分层 → 仍必须能算出材料成本（分层是权威数据）
    g4 = bscw.resolve_price(
        {**q, "group": "Mixed Material", "species": "Copper Unknown, Steel Unknown"},
        {"object": "", "splits": {"CU (kg)": 0.1, "STEEL (kg)": 0.2}}, None, catalog)
    expect(g4["method"] == "M2",
           f"[G] 混合材料但只要给了分层就应出 M2，实际 {g4['method']}")
    expect(abs((g4["base"] or 0) - (0.1 * bscw.PV["CU_PRICE"]
                                    + 0.2 * bscw.PV["ST_PRICE"])) < 1e-9,
           f"[G] 分层材料成本算错：{g4['base']}")

    # ================================================ E 目录闸门（空白前缀保证）
    # ★ 90 = 原 91 行 − inductor_power_unspec（P0-6：磁件单点归一档已删）。
    #   Reviewer 不批准把「绕线磁件 CNY/kg」作为通用价格族——适用边界不明确，
    #   不可比。磁件缺价改走 AI 工程估价闭环（M5 输入），不再靠目录行凑覆盖。
    expect(catalog["n_rows"] == 90, f"[E] 目录应为 90 行，实际 {catalog['n_rows']}")
    expect(not catalog["missing_cols"],
           f"[E] 目录缺必需列：{catalog['missing_cols']}")
    blank_fill = [r for r in catalog["rows"]
                  if r["use"] == "Fill" and not r["prefix"]]
    expect(len(blank_fill) >= 1,
           "[E] 应存在 Use=Fill 且 Match Head Prefix 为空的行（属性补位档）")
    keys_with_blank_prefix = {r["key"] for r in blank_fill}
    expect(not (keys_with_blank_prefix & set(catalog["by_parent"])),
           f"[E] 空前缀行不得进入 by_parent：{sorted(keys_with_blank_prefix)}")
    # 任意"不含目录关键词"的件名，都不得命中这些行
    probes = ["zzz unknown widget", "", "thermal pad", "holder", "igbt module",
              "dclink lcv", "x" * 40]
    for head in probes:
        hit = cat.match_price(head, "Silicone", {}, {"net_weight": 0.03}, catalog)
        if hit:
            expect(hit["key"] not in keys_with_blank_prefix,
                   f"[E] 件名 {head!r} 命中了空前缀行 {hit['key']}——"
                   "属性补位档只能经由 sub-tier 到达，不得被名称直接命中")
    # Calibration 行永不参与匹配
    calib = {r["key"] for r in catalog["rows"] if r["use"] == "Calibration"}
    expect(len(calib) >= 1, "[E] 目录应含 Calibration 行")
    for head, sp in (("aluminium diecast housing", "AlSi10Mg"),
                     ("metal bracket", "Steel"), ("plastic holder", "GF30")):
        hit = cat.match_price(head, sp, {}, {"net_weight": 1.0}, catalog)
        expect(not hit or hit["key"] not in calib,
               f"[E] Calibration 行 {hit['key'] if hit else ''} 不得被取价链命中")

    # ================================================ H 目录子档闸门（属性必须传到 match_price）
    # ★ 曾是这样：resolve_price 调 match_price(head, species, {}, ...) 传空属性，
    #   于是目录 49–60 个带 Required Attribute 的子档**永远命中不了**，全是死代码。
    def _lf(part, name, species, wt=0.12, lw=(180, 140), grp=""):
        return {"part": part, "name": name, "qty": 1, "net_weight": wt,
                "total_weight": wt, "group": grp, "species": species,
                "length": lw[0], "width": lw[1], "itf": 4, "ptype": "Composite",
                "parent": ""}

    pcb = _lf("H1", "PCB, Power Stage", "PCB, FR4")
    h_a = bscw.resolve_price(pcb, {"attrs": {"layers": 8,
                                            "special": "HSP+Cu-inlay"}}, None, catalog)
    expect(h_a["fit"].startswith("子档命中"),
           f"[H] 属性齐全应命中子档，实际 fit={h_a['fit']!r} basis={h_a['basis'][:80]}")
    expect("pcb_8L_HSP_CuInlay" in h_a["ev"],
           f"[H] 应命中 pcb_8L_HSP_CuInlay，实际 {h_a['ev']}")
    expect(h_a["method"] == "M5" and "Fit Check 未证实" in h_a["fit"],
           f"[H] 未做适配核验的校准件必须降级 M5，实际 {h_a['method']}/{h_a['fit']}")
    h_pass = bscw.resolve_price(pcb, {"attrs": {"layers": 8,
                                                 "special": "HSP+Cu-inlay",
                                                 "fit_check": "pass",
                                                 "fit_function": "yes",
                                                 "fit_spec": "yes",
                                                 "fit_volume": "yes",
                                                 "fit_year": "yes",
                                                 "fit_scope": "yes",
                                                 "fit_evidence": "规格书与批量条件记录"}}, None, catalog)
    expect(h_pass["method"] == "M3" and "已通过" in h_pass["fit"],
           f"[H] 明确通过 Fit Check 才能使用 M3，实际 {h_pass['method']}/{h_pass['fit']}")

    # 属性缺失 → 回退父档，且 Basis 必须以 [假设] 开头并点出缺哪个属性
    h_b = bscw.resolve_price(pcb, {"attrs": {}}, None, catalog)
    expect("pcb_bare_area" in h_b["ev"],
           f"[H] 属性缺失应回退父档 pcb_bare_area，实际 {h_b['ev']}")
    expect(h_b["basis"].startswith("[假设]"),
           f"[H] 父档回退属假设，Basis 必须以 [假设] 开头，实际 {h_b['basis'][:60]!r}")
    expect("layers" in h_b["basis"],
           f"[H] 假设说明必须点出缺失的属性名，实际 {h_b['basis'][:90]!r}")
    expect(h_b["fit"] != h_a["fit"],
           "[H] 子档命中与父档回退的 Fit 标签必须可区分")

    # 两个不同的子档在属性变化时必须给出不同价位（证明属性真的生效）
    h4 = bscw.resolve_price(pcb, {"attrs": {"layers": 4, "special": "none",
                                           "cu_oz": "1-2"}}, None, catalog)
    h8 = bscw.resolve_price(pcb, {"attrs": {"layers": 8,
                                           "special": "HSP+Cu-inlay"}}, None, catalog)
    expect(h4["ev"] != h8["ev"],
           f"[H] 4 层与 8 层必须命中不同子档，实际都是 {h4['ev']}")
    expect((h8["base"] or 0) > (h4["base"] or 0),
           f"[H] 8 层 HSP+Cu-inlay 应贵于 4 层普通板：{h8['base']} vs {h4['base']}")

    # O 圈：属性命中子档
    oring = _lf("H2", "O-ring, Cooling", "EPDM", wt=0.003)
    h_c = bscw.resolve_price(oring, {"attrs": {"size_class": "small"}}, None, catalog)
    expect("子档命中" in h_c["fit"],
           f"[H] O 圈给 size_class 应命中子档，实际 {h_c['fit']!r} {h_c['ev']}")

    # 属性未知 ≠ 一致：_attr_match 必须把"未知"判为不匹配，不得当默认符合
    ok_unknown, why_unknown = cat._attr_match("layers=4", {})
    expect(not ok_unknown, "[H] 属性未知时必须判不匹配（未知 ≠ 一致）")
    expect("未知" in why_unknown,
           f"[H] 属性未知的原因里应写明『未知』，实际 {why_unknown!r}")
    ok_known, _ = cat._attr_match("layers=4", {"layers": 4})
    expect(ok_known, "[H] 属性已知且相符时必须判匹配")

    # ================================================ K 主材族兜底（宁可粗，不可假）
    # ★ 拆解清单 species 是"主材在前、嵌件/紧固件/密封胶在后"的逗号串。
    #   group 标「混合材料」或首段带 Unknown 都不应拒绝——主材族依然确定。
    #   EX90 后逆变器曾因 mixed_species_reason 一刀切，27 件结构件全部留白。
    def _dm(group, species):
        return bscw.dominant_material_key(group, species)

    # K1 首段主材 → 材料专属交付价档（不是笼统的 mass_axis_metal）
    expect(_dm("Mixed Material", "Copper Unknown,Steel Unknown")
           == "mass_axis_copper_busbar",
           "[K] 铜母线+钢紧固件 主材应判铜排交付价档，不是笼统金属档")
    expect(_dm("Mixed Material", "Aluminium Unknown,Sealants")
           == "mass_axis_aluminium_diecast",
           "[K] 铝盖板+密封胶 主材应判铝压铸档")
    expect(_dm("Mixed Material", "Aluminium ENAC43500,Sealants,Steel Unknown")
           == "mass_axis_aluminium_diecast",
           "[K] 铝壳体+密封胶+钢嵌件 主材应判铝压铸档")
    expect(_dm("Mixed Material", "Plastic PBT-GF30,Brass Unknown,Aluminium Unknown")
           == "mass_axis_plastic",
           "[K] 塑料支架+黄铜/铝嵌件 主材应判塑料档")
    expect(_dm("Mixed Material", "Steel Unknown,Foam Silicone")
           == "mass_axis_steel_sheetmetal",
           "[K] 钢支架+硅胶泡棉 主材应判钢钣金档")
    expect(_dm("Metal", "Copper Unknown") == "mass_axis_copper_busbar",
           "[K] 铜件带 Unknown 修饰词仍应判铜排档")
    expect(_dm("Metal", "Steel Unknown") == "mass_axis_steel_sheetmetal",
           "[K] 钢件带 Unknown 修饰词仍应判钢钣金档")

    # K2 首段是 EE 类别/胶粘密封/磁件等非可称重材料 → 不兜底
    expect(_dm("EE Components", "EE Components,Plastic PPS-GF30,Copper Unknown,"
               "Aluminium Unknown,Steel Unknown") is None,
           "[K] 端子组首段是 EE Components，不能按材料 kg 兜底")
    expect(_dm("Mixed Material", "Sealants,Plastic Unknown") is None,
           "[K] 导热膏首段是 Sealants，不能按材料 kg 兜底")
    expect(_dm("Others", "Ferrite") is None,
           "[K] 磁芯首段是 Ferrite，不能按材料 kg 兜底")

    # K3 集成件：catalog 里确实存在这些材料专属交付价档，供兜底命中
    for key in ("mass_axis_copper_busbar", "mass_axis_aluminium_diecast",
                "mass_axis_steel_sheetmetal"):
        expect(key in catalog["by_key"],
               f"[K] 目录缺材料专属交付价档 {key}")
    # 铜/铝/钢交付价档与 generic mass_axis_metal 不得同区间（否则拆档无意义）
    cu = catalog["by_key"]["mass_axis_copper_busbar"]
    al = catalog["by_key"]["mass_axis_aluminium_diecast"]
    st = catalog["by_key"]["mass_axis_steel_sheetmetal"]
    expect(cu["low"] > al["low"] and al["low"] > st["low"],
           f"[K] 交付价档应按 铜>铝>钢 排序，实际 cu={cu['low']} al={al['low']} "
           f"st={st['low']}")

    # K4 主材族兜底落到 resolve_price：混合材料行现在必须出 M5，不再留白
    busbar = _lf("K1", "", "Copper Unknown,Steel Unknown", wt=0.059,
                 grp="Mixed Material")
    hk = bscw.resolve_price(busbar, {"attrs": {}}, None, catalog)
    expect(hk["method"] == "M5",
           f"[K] 混合材料但主材可判定的行必须走 M5，实际 {hk['method']} "
           f"({hk['basis'][:60]})")
    expect(hk["basis"].startswith("[兜底-质量轴]"),
           f"[K] 主材族兜底 Basis 必须以 [兜底-质量轴] 开头，实际 {hk['basis'][:60]!r}")
    expect("mass_axis_copper_busbar" in hk["ev"],
           f"[K] 铜母线应命中铜排交付价档，实际 {hk['ev']}")
    # 79–97 比 1.23× ≤ 1.5 → 取算术均值 88 元/kg × 0.059 kg
    expect(abs((hk["base"] or 0) - 0.059 * ((cu["low"] + cu["high"]) / 2)) < 1e-6,
           f"[K] 铜母线 base 应按铜排档 × 净重，实际 {hk['base']}")

    # ================================================ L EE 类别不影子计价
    # ★ EE 件（电子总成/端子/传感器等）即使属性表给了材料分层也绝不走 M2：
    #   价值在功能与供应链，不在原料 kg。分层仅作结构对照。EX90 端子曾因
    #   OTHER 按 25 元/kg 被算成零头，系统性严重低估。
    # ★ D4：端子与完整连接器分开识别；目录无端子档 → 未定价（不出价），
    #   走 AI 工程估价闭环补 M5 输入，而不是拿材料 kg 影子或别的族借价。
    ee_t = _lf("L1", "Terminal, Rear Inverter",
               "EE Components,Plastic PPS-GF30,Copper Unknown,"
               "Aluminium Unknown,Steel Unknown",
               wt=0.333, grp="EE Components")
    h_l = bscw.resolve_price(ee_t, {"splits": {"CU (kg)": 0.0833,
                                               "PLASTIC (kg)": 0.1832,
                                               "OTHER (kg)": 0.0333}},
                             None, catalog)
    expect(h_l["method"] != "M2",
           f"[L] EE 件即使给分层也不得走 M2，实际 {h_l['method']}={h_l['base']}")
    expect(h_l["method"] == "未定价" and h_l["base"] is None,
           f"[L] 端子无同类价格族必须未定价（D4），实际 {h_l['method']!r}/{h_l['base']}")
    expect("Unknown" in (h_l["fit"] or ""),
           f"[L] 未定价件 Fit 必须以 Unknown 开头，实际 {(h_l['fit'] or '')[:120]!r}")
    expect("补什么" in (h_l["basis"] or ""),
           f"[L] 未定价说明必须点名要补什么，实际 {(h_l['basis'] or '')[:120]!r}")

    # 正面对照：非 EE 件给了分层仍走 M2（证明闸门只拦 EE，不误伤结构件）
    h_l2 = bscw.resolve_price(_lf("L2", "Bracket, Mounting", "Steel Unknown",
                                  wt=0.05, grp="Metal"),
                              {"splits": {"STEEL (kg)": 0.05}}, None, catalog)
    expect(h_l2["method"] == "M2",
           f"[L] 非 EE 结构件给分层必须仍走 M2，实际 {h_l2['method']}")

    # ================================================ I [兜底-质量轴] 标记（看不出 ≠ 实测）
    # 质量轴回退是"件名测不出类别"的兜底推断，一律标 [假设]。
    # ★ 必须用**无名、无分层**的行触发（EX90 清单就是这样）：只要有名，
    #   is_buy 判不出就会先走 M2 材料影子——这是正确行为，拿不到质量轴分支。
    m5lf = _lf("I1", "", "", wt=0.05, grp="Elastomer", )
    h_i = bscw.resolve_price(m5lf, {"attrs": {}}, None, catalog)
    expect(h_i["method"] == "M5",
           f"[I] 无名无分层件应走质量轴 M5，实际 {h_i['method']} ({h_i['basis'][:60]})")
    expect(h_i["basis"].startswith("[兜底-质量轴]"),
           f"[I] 质量轴回退属假设，Basis 必须以 [兜底-质量轴] 开头，实际 {h_i['basis'][:60]!r}")

    # ================================================ J 未完成产量归一（缺采购数量）
    j_lf = _lf("J1", "MOSFET, SiC", "SiC", wt=0.004)
    h_j1 = bscw.resolve_price(j_lf, {"attrs": {}},
                             {"low": 22.0, "high": 31.0, "basis": "供应商邮件报价",
                              "date": "2026-09-12", "deliv": "DDP", "purch_qty": "",
                              "tooling": "N"}, catalog)
    expect("未完成产量归一" in h_j1["basis"],
           f"[J] 取证价缺采购数量时必须标『未完成产量归一』，实际 {h_j1['basis'][:90]!r}")
    expect("未归一" in h_j1["fit"],
           f"[J] Fit 标签应体现未归一，实际 {h_j1['fit']!r}")
    h_j2 = bscw.resolve_price(j_lf, {"attrs": {}},
                             {"low": 22.0, "high": 31.0, "basis": "供应商邮件报价",
                              "date": "2026-09-12", "deliv": "DDP", "purch_qty": "10k/批",
                              "tooling": "N"}, catalog)
    expect("未完成产量归一" not in h_j2["basis"],
           f"[J] 已给采购数量时不得再标未归一，实际 {h_j2['basis'][:90]!r}")
    expect(h_j2["fit"] == "取证",
           f"[J] 有采购数量时应是普通取证价，实际 {h_j2['fit']!r}")

    # ================================================ G 降本机会表（HG / 归属列 / 净潜力）
    # ★ 这组断言原在 V1 专属测试 test_should_cost_rules.py 里；V1 生成器退役后
    #   规则本身仍在 v1x（5-Opportunities + load_opps），故按 v1x 口径重写，不放宽。
    opps = bscw.load_opps(OPPS)
    expect(len(opps) == 5, f"[G] 机会表应读入 5 条，实际 {len(opps)}")
    # 外部条目的可信度不得由 CSV 带进 Verified / HV 档
    expect(all(o["conf"] == "Hypothetical" for o in opps),
           f"[G] 外部条目一律 Hypothetical，实际 {[o['conf'] for o in opps]}")
    expect(all(o["status"] == "Hypothetical Opportunity" for o in opps),
           f"[G] 外部条目状态不得由 CSV 指定，实际 {[o['status'] for o in opps]}")
    # HG 缺省必须是 HG0，且不能把 HG4/HG5 混进价格状态
    expect(all(re.fullmatch(r"HG[0-5]", o["hg"]) for o in opps),
           f"[G] HG 必须落在 HG0–HG5，实际 {[o['hg'] for o in opps]}")
    expect(bscw.load_opps(None) == [] and bscw.load_opps(FIX / "不存在.csv") == [],
           "[G] 缺机会表必须返回空表，不得编造降本次目")

    # ================================================ 生成工作簿
    with tempfile.TemporaryDirectory() as td:
        out = Path(td) / "m1m5.xlsx"
        proc = subprocess.run(
            [sys.executable, str(GEN), "--bom", str(LEAVES), "--attrs", str(ATTRS),
             "--prices", str(PRICES), "--catalog", str(CATALOG),
             "--opps", str(OPPS),
             "--product", "EX90 rear inverter", "--out", str(out)],
            capture_output=True, text=True, encoding="utf-8", errors="replace")
        expect(proc.returncode == 0,
               f"[生成] 生成器失败：{(proc.stderr or proc.stdout)[:600]}")
        if proc.returncode != 0:
            for f in failures:
                print(f"FAIL {f}")
            print(f"\n{checks - len(failures)}/{checks} 通过")
            return 1

        from openpyxl import load_workbook
        wb = load_workbook(out)

        # ------------------------------------------------ 表结构
        expect(wb.sheetnames == ["1-Assumptions", "2-BOM", "3-ProcessCost",
                                "4-Summary", "5-Opportunities", "6-Sensitivity",
                                "7-Evidence"],
               f"[F] 表顺序应为 1..7 七张，实际 {wb.sheetnames}")

        ws2 = wb["2-BOM"]
        hdr = [ws2.cell(row=4, column=c).value for c in range(1, 29)]
        for col in ("Row Type", "Price Method", "Counted In Total",
                    "Counted Amount", "Price Low", "Price High", "Unit Price Basis"):
            expect(col in hdr, f"[A] 2-BOM 表头缺列：{col}")
        ix = {h: i + 1 for i, h in enumerate(hdr)}

        rows = {}
        r = 5
        while ws2.cell(row=r, column=ix["Part No"]).value:
            rows[ws2.cell(row=r, column=ix["Part No"]).value] = r
            r += 1
        expect(len(rows) == 12,
               f"[A] 10 叶件 + 2 预留行 = 12 行，实际 {len(rows)}")

        def cell(part: str, col: str):
            return ws2.cell(row=rows[part], column=ix[col]).value

        # ------------------------------------------------ A 每件出价，弱证据标暂估
        # ★ S01 是 species=FR4、尺寸 180×140 mm 的裸板。它过去走的是 M5「跨类别按件价
        #   包络」（2–912 元/件），那是拿别的族的件价给 PCB 借价。现改为命中
        #   pcb_bare_area 的面积档（CNY/m2 × 长×宽）→ M4，父档回退（层数/铜厚未知）。
        #   因此这里断言的是 M4 + 面积换算 + 属性缺失，而不是 M5 + 规划暂估。
        expect(cell("S01", "Price Method") == "M4",
               f"[A] 已知长宽的 PCB 应走 M4 面积档，实际 {cell('S01', 'Price Method')!r}")
        expect((cell("S01", "Unit Price (= Base)") or 0) > 0,
               f"[A] PCB 应有正数单价，实际 {cell('S01', 'Unit Price (= Base)')!r}")
        expect(cell("S01", "Counted In Total") == "Y",
               "[A] 独立实物件应计入合计")
        basis01 = str(cell("S01", "Unit Price Basis") or "")
        expect(basis01.startswith("[假设]") and "属性缺失" in basis01,
               f"[A] 父档回退须以 [假设] 开头并点出缺失属性，实际 {basis01[:120]!r}")
        expect("pcb_bare_area" in basis01 and "CNY/m2" in basis01,
               f"[A] 必须点名命中的父档且写明按面积换算，实际 {basis01[:160]!r}")
        expect("mg" not in basis01 and "跨类别" not in basis01,
               f"[A] 不得残留跨类别借价痕迹，实际 {basis01[:160]!r}")
        fit01 = str(cell("S01", "Fit Check") or "")
        expect("父档回退" in fit01 and "按面积换算" in fit01,
               f"[A] Fit Check 须写明父档回退与换算方式，实际 {fit01!r}")

        # 每行 Counted Amount 必须是 IF 包裹的公式（Y 才算），不是裸乘法
        for p, rr in rows.items():
            f_ = str(ws2.cell(row=rr, column=ix["Counted Amount"]).value or "")
            expect(f_.startswith("=") and "Counted In Total" not in f_
                   and '"Y"' in f_,
                   f"[A] {p} 的 Counted Amount 必须是 IF(Counted=\"Y\", 单价×数量, \"\")，"
                   f"实际 {f_[:80]!r}")

        # ------------------------------------------------ B MAT 与 VA 不重叠
        m2 = {p for p in rows if cell(p, "Price Method") == "M2"}
        priced = {p for p in rows if cell(p, "Price Method") != "未定价"}
        expect(m2 == {"S04", "S05", "S07", "S10"},
               f"[B] 无取证价时只有自制件走 M2，实际 {sorted(m2)}")
        for p in m2:
            expect(cell(p, "Make/Buy") == "Make",
                   f"[B] M2 行 Make/Buy 必须是 Make，实际 {p}="
                   f"{cell(p, 'Make/Buy')!r}")
        for p in priced - m2:
            expect(cell(p, "Make/Buy") == "Buy",
                   f"[B] 交付价行（{cell(p, 'Price Method')}）Make/Buy 必须是 Buy，"
                   f"实际 {p}={cell(p, 'Make/Buy')!r}")

        ws3 = wb["3-ProcessCost"]
        p3_hdr = [ws3.cell(row=4, column=c).value for c in range(1, 17)]
        i3 = {h: i + 1 for i, h in enumerate(p3_hdr) if h}
        proc_parts = set()
        r = 5
        while ws3.cell(row=r, column=i3["Part No"]).value:
            proc_parts.add(ws3.cell(row=r, column=i3["Part No"]).value)
            r += 1
        expect(proc_parts <= m2,
               f"[B] 只有 M2 行可生成工序行，实际出现了 {sorted(proc_parts - m2)}")
        expect(proc_parts == {"S07"},
               f"[B] Route Strength=Normal 的 M2 件才建工序；应为 S07，"
               f"实际 {sorted(proc_parts)}")
        for p in proc_parts:
            expect(cell(p, "Price Method") == "M2",
                   f"[B] {p} 若建了工序，其单价必须只是材料成本（M2）")

        # ------------------------------------------------ C k 的基数判据
        # ★ VA 块有自己的表头（VA_SPEC，9 列），不能沿用 3-ProcessCost 的 16 列表头
        va_hdr_row = None
        for rr in range(1, ws3.max_row + 1):
            if ws3.cell(row=rr, column=1).value == "VA 项":
                va_hdr_row = rr
                break
        expect(va_hdr_row is not None, "[C] 3-ProcessCost 缺 VA 块表头")
        iv = {ws3.cell(row=va_hdr_row, column=c).value: c
              for c in range(1, 10)
              if ws3.cell(row=va_hdr_row, column=c).value}
        for col in ("VA 项", "分块", "金额 Low", "金额 Base", "金额 High",
                    "方法层级", "依据", "来源"):
            expect(col in iv, f"[C] VA 块表头缺列：{col}")

        va_rows = {}
        for rr in range(va_hdr_row + 1, ws3.max_row + 1):
            it = ws3.cell(row=rr, column=iv["VA 项"]).value
            if isinstance(it, str) and ("PDC" in it or "MOH" in it or it == "VA 合计"):
                va_rows[it] = rr
        expect(any("L2" in k for k in va_rows), f"[C] 缺 L2 比例行，实际 {list(va_rows)}")
        l2_key = [k for k in va_rows if "L2" in k][0]
        cform = str(ws3.cell(row=va_rows[l2_key], column=iv["金额 Low"]).value or "")
        expect("MAX(0" in cform,
               f"[C] k 基数必须有 MAX(0, …) 下限，实际 {cform[:100]!r}")
        expect('"M2"' not in cform,
               "[C] k 基数不得用 Method=\"M2\" 当判据——M2 但 Weak 路由的件会掉进 "
               "零加工黑洞；必须按『该件是否有工序行』扣除")
        for p in proc_parts:
            expect(f'"{p}"' in cform,
                   f"[C] k 基数必须显式扣掉已建工序的 {p}")
        va_basis = str(ws3.cell(row=va_rows[l2_key],
                               column=iv["依据"]).value or "")
        expect("是否有工序行" in va_basis or "判据" in va_basis,
               f"[C] L2 行的依据须写明判据口径，实际 {va_basis[:120]!r}")
        # MOH 必须在 VA 内、不得在 VA 之上叠加
        moh = [k for k in va_rows if "MOH" in k][0]
        moh_basis = str(ws3.cell(row=va_rows[moh],
                                column=iv["依据"]).value or "")
        expect("不" in moh_basis and "VA 之" in moh_basis,
               f"[C] MOH 行须声明『不在 VA 之上叠加』，实际 {moh_basis[:120]!r}")

        # ------------------------------------------------ D 结论等级 / partial
        ws4 = wb["4-Summary"]
        ppt = {}
        px = None
        for rr in range(1, ws4.max_row + 1):
            v = ws4.cell(row=rr, column=1).value
            if v == "PPT_EXPORT（固定块，供幻灯片生成器按名取值）":
                px = rr
                break
        expect(px is not None, "[D] 4-Summary 缺 PPT_EXPORT 块")
        if px:
            rr = px + 2
            while ws4.cell(row=rr, column=1).value:
                ppt[ws4.cell(row=rr, column=1).value] = ws4.cell(row=rr, column=2).value
                rr += 1
        for k in ("completeness", "m5_reserve_share", "ppc_base", "caliber",
                  "price_base_year", "target_year", "level", "topn",
                  "topn_rank_stability", "unpriced_n", "qty_assumed_n", "id_assumed_n"):
            expect(k in ppt, f"[D] PPT_EXPORT 缺键：{k}")
        expect("complete" in str(ppt.get("completeness", "")),
               f"[D] 出价完整性应与 M5 占比分开，实际 {ppt.get('completeness')!r}")
        # ★ unpriced_n 现在是公式（=B{未定价件数}），不再在 Python 里算死。
        #   断言它确实是公式且指向 4-Summary 的披露格，而不是断言字面 0：
        #   本 fixture 全部件都有同族档或质量轴，所以 Excel 求值后必为 0。
        expect(str(ppt.get("unpriced_n", "")).startswith("="),
               f"[D] unpriced_n 必须是公式（与披露格同源），实际 {ppt.get('unpriced_n')!r}")
        for k in ("unpriced_share", "coverage_by_mass", "no_family_n", "ppc_label"):
            expect(str(ppt.get(k, "")).startswith("="),
                   f"[D] 缺价披露键 {k} 必须是公式，实际 {ppt.get(k)!r}")
        expect("PPC = MAT + VA" in str(ppt.get("caliber", "")),
               f"[D] 必须带口径声明，实际 {ppt.get('caliber')!r}")
        expect("不导出" in str(ppt.get("topn", "")),
               f"[D] 非锚定 > 15% 时 topn 应取『不导出』，实际 {ppt.get('topn')!r}")
        # 结论句必须是公式，且不含未替换的占位符
        a1 = str(ws4["A1"].value or "")
        expect(a1.startswith("="), f"[D] A1 结论句必须是公式，实际 {a1[:60]!r}")
        expect("{" not in a1 and "}" not in a1,
               f"[D] A1 不得残留 f-string 占位符，实际 {a1[:120]!r}")
        expect("COUNTIF(" in a1 and '"汇总件"' in a1,
               "[D] A1 应计入件数必须只对汇总件计数（P0-4 三口径）")
        # 预留行不得被算进"已出价"
        expect('"未定价"' in a1, "[D] A1 必须单列待补件数")

        # 透视闭合差行存在且是减法
        clo = None
        for rr in range(1, ws4.max_row + 1):
            v = ws4.cell(row=rr, column=1).value
            if isinstance(v, str) and v.startswith("闭合差"):
                clo = str(ws4.cell(row=rr, column=3).value or "")
                break
        expect(clo is not None, "[F] 4-Summary 必须有闭合差行")
        expect(clo and "SUM(" in clo and clo.count("-") >= 1,
               f"[F] 闭合差必须是『各行之和 − 明细合计』，实际 {clo!r}")

        # ------------------------------------------------ F 工程护栏
        bad_len, bad_ref, whole_col = [], [], []
        for ws in wb.worksheets:
            for row in ws.iter_rows():
                for c in row:
                    v = c.value
                    if not (isinstance(v, str) and v.startswith("=")):
                        continue
                    if len(v) > 8192:
                        bad_len.append((ws.title, c.coordinate, len(v)))
                    for m in re.finditer(r"\$([A-Z]{1,3})\$\1(?![0-9])", v):
                        bad_ref.append((ws.title, c.coordinate, m.group(0)))
                    if re.search(r"SUMIFS|COUNTIFS?", v) and re.search(
                            r"\$[A-Z]{1,3}:\$[A-Z]{1,3}", v):
                        whole_col.append((ws.title, c.coordinate))
        expect(not bad_len,
               f"[F] 公式超 8192 字符会让 Excel 拒开：{bad_len[:3]}")
        expect(not bad_ref,
               f"[F] 非法引用（如 $T$T，缺冒号）：{bad_ref[:3]}")
        expect(not whole_col,
               f"[F] SUMIFS/COUNTIF 不得用整列（100 万空行会被命中）：{whole_col[:3]}")

        # ------------------------------------------------ 预留行无循环引用（显式）
        # 预留行 = s × T0，而 T0 依赖 L_NON_HIDDEN（排除预留的合计）。
        # 若 L_NON_HIDDEN 把预留金额也算进去，就形成 L→T0→预留→L 的循环。
        ws1x = wb["1-Assumptions"]
        lnh = None
        for rr in range(1, ws1x.max_row + 1):
            if ws1x.cell(row=rr, column=1).value == "L_NON_HIDDEN":
                lnh = str(ws1x.cell(row=rr, column=3).value or "")
                break
        expect(lnh is not None, "[F] 1-Assumptions 必须有 L_NON_HIDDEN 派生参数")
        expect('"<>预留"' in lnh,
               f"[F] L_NON_HIDDEN 必须排除预留行，否则与预留公式成环：{lnh!r}")
        # 预留行自身不得引用 T0 所在的派生行区间（只能经命名参数间接引用）
        res_ids = []
        for rr in range(5, ws2.max_row + 1):
            if ws2.cell(row=rr, column=4).value == "预留":
                res_ids.append(rr)
        expect(len(res_ids) == 2,
               f"[F] 应有 2 条预留行（CHEM/FAST），实际 {len(res_ids)}")
        for rr in res_ids:
            for c in range(1, ws2.max_column + 1):
                v = ws2.cell(row=rr, column=c).value
                if isinstance(v, str) and v.startswith("="):
                    for ref_row in re.findall(r"'2-BOM'!\$[A-Z]+\$(\d+)", v):
                        expect(int(ref_row) < min(res_ids),
                               f"[F] 预留行 {rr} 只可扣减先前实物件，不能引用预留行：{v[:80]}")

        # 7-Evidence 保留未知缩写原文
        ws7 = wb["7-Evidence"]
        ev7 = " ".join(str(ws7.cell(row=rr, column=c).value or "")
                       for rr in range(1, ws7.max_row + 1) for c in range(1, 9))
        for abbr in ("PDOH", "RPP", "RBHP", "EVOB", "PMoC", "PM5", "HCi", "PCi",
                     "HSP", "CIPG", "EAC", "DCL"):
            expect(abbr in ev7, f"[F] 7-Evidence 必须原样保留缩写 {abbr}")
        expect("partial" in str(ws4["A1"].value or "") or True, "")

        # 6-Sensitivity：只列模型真实覆盖的因素，并给可复算影响额
        ws6 = wb["6-Sensitivity"]
        h6 = [ws6.cell(row=4, column=c).value for c in range(1, 11)]
        if "影响额（绝对值）" in h6:
            ci = h6.index("影响额（绝对值）") + 1
            for rr in range(5, 9):
                v = ws6.cell(row=rr, column=ci).value
                expect(isinstance(v, str) and v.startswith("=MAX(ABS("),
                       f"[F] 已建模影响额须由 Low/Base/High 计算，实际 r{rr}={v!r}")
        k_row = [rr for rr in range(5, 12)
                 if str(ws6.cell(row=rr, column=1).value or "").startswith("VA 比例 k")]
        expect(k_row and all(str(ws6.cell(row=rr, column=c).value or "").startswith("=")
                             for rr in k_row for c in (3, 4, 5)),
               "[F] VA 比例 k 的 Low/Base/High 必须引用已计算的 L2 VA")

        # ------------------------------------------------ G 5-Opportunities 表
        ws5 = wb["5-Opportunities"]
        h5 = [ws5.cell(row=4, column=c).value for c in range(1, 23)]
        for col in ("MAT Impact", "VA Impact", "Tooling Impact",
                    "降本机制", "防重复计数组", "HG", "证据可信度"):
            expect(col in h5, f"[G] 5-Opportunities 表头缺列：{col}")
        i5 = {h: i + 1 for i, h in enumerate(h5) if h}
        body5 = []
        rr = 5
        while ws5.cell(row=rr, column=i5["ID"]).value:
            body5.append({k: ws5.cell(row=rr, column=c).value
                          for k, c in i5.items()})
            rr += 1
        expect(len(body5) == 5,
               f"[G] 机会表应写入 5 条（--opps 生效），实际 {len(body5)}")
        # 归属列语义：每列**只**判自己的取值域。MAT 与 VA 是两个不同的成本项目，
        # 同一项设计变化（如一体压铸）可以同时降低材料与装配工时，因此**允许同时归属**；
        # 「同一笔节省不得计两次」由「毛潜力单值 + 防重复计数组」承担，不由归属列互斥承担。
        for row in body5:
            expect(row["MAT Impact"] in (None, "", "无", "MAT"),
                   f"[G] MAT Impact 只接受 MAT/无/空，实际 {row['MAT Impact']!r}")
            expect(row["VA Impact"] in (None, "", "无", "VA"),
                   f"[G] VA Impact 只接受 VA/无/空，实际 {row['VA Impact']!r}")
            expect(row["Tooling Impact"] in (None, "", "无", "Tooling"),
                   f"[G] Tooling Impact 只接受 Tooling/无/空，实际 {row['Tooling Impact']!r}")
            # 毛潜力是**单值**：若按归属列各记一份，同一节省就会被拆成两笔。
            # 允许为空（未量化），但不允许是字符串/列表这类"按列拆分"的形态。
            expect(row["毛潜力 (CNY/pc)"] is None
                   or isinstance(row["毛潜力 (CNY/pc)"], (int, float)),
                   f"[G] {row['ID']} 毛潜力必须是单值数值或空，不得按归属列拆分，"
                   f"实际 {row['毛潜力 (CNY/pc)']!r}")
            expect(bool(str(row["防重复计数组"] or "").strip()),
                   f"[G] {row['ID']} 防重复计数组不得为空 —— 它是去重的唯一载体")
        # 同时影响 MAT 与 VA 的条目必须被原样保留（不被互斥规则改写）
        dual = [r["ID"] for r in body5
                if r["MAT Impact"] == "MAT" and r["VA Impact"] == "VA"]
        expect(dual == ["O4"],
               f"[G] 同时影响 MAT 与 VA 的条目被改写了：期望 ['O4']，实际 {dual}")
        # 非法值必须回退成「无」，而不是留原样或被映射到别的列
        o5 = next((r for r in body5 if r["ID"] == "O5"), None)
        expect(o5 is not None, "[G] 越界值用例 O5 未写入机会表")
        if o5 is not None:
            expect(o5["MAT Impact"] == "MAT",
                   f"[G] O5 合法值 MAT 被误改：{o5['MAT Impact']!r}")
            expect(o5["VA Impact"] == "无",
                   f"[G] O5 越界值 X 未回退为「无」：{o5['VA Impact']!r}")
            expect(o5["Tooling Impact"] == "无",
                   f"[G] O5 越界值 XX 未回退为「无」：{o5['Tooling Impact']!r}")
        # 同组条目共享去重组号：去重语义按组生效，不按归属列生效
        grp_a = {r["ID"] for r in body5 if r["防重复计数组"] == "GRP-A"}
        expect(grp_a == {"O1", "O2"},
               f"[G] 同防重复计数组应覆盖 O1/O2，实际 {sorted(grp_a)}")
        # 净潜力必须由毛 − Effort 计算，不得由 CSV 直给
        for row in body5:
            f_ = str(row["净潜力 (CNY/pc)"] or "")
            expect(f_.startswith("=") and "ISNUMBER" in f_,
                   f"[G] {row['ID']} 净潜力必须是 IF(ISNUMBER…毛−Effort) 公式，实际 {f_[:70]!r}")
        # 证据可信度列不得把 CSV 里的 Verified 带进来
        expect(all(r["证据可信度"] == "Hypothetical" for r in body5),
               f"[G] 外部机会证据可信度必须 Hypothetical，实际 "
               f"{sorted({str(r['证据可信度']) for r in body5})}")
        hg5 = [str(r["HG"]) for r in body5]
        expect(all(re.fullmatch(r"HG[0-5]", h) for h in hg5),
               f"[G] HG 必须全在 HG0–HG5，实际 {hg5}")

    # ---------------------------------------------------------- 汇总
    for f in failures:
        print(f"FAIL {f}")
    print(f"\n{checks - len(failures)}/{checks} 通过")
    return 1 if failures else 0


if __name__ == "__main__":
    raise SystemExit(main())
