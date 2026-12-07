#!/usr/bin/env python3
"""跨品类语义不变量测试（仅标准库）。

**为什么需要这个文件**：`test_part_table_check.py` 是基线快照比对，只能告诉你
"输出变了"，不能告诉你"语义错了"。它无法发现"把液冷判成 T0"这种错误——
只要基线一开始就是错的，快照永远正确。

本文件断言的是**不变量**，不是快照。每一条都对应一次真实故障：

| 断言 | 来源故障 |
|---|---|
| 机械总成的液冷必须被认出（T 轴不得为 None） | Rear E-Drive 盲测：`Cover, Coolant Channel` + `Pipe, Coolant In/Out` 全部漏检 → 输出"倾向 T0（无主动冷却）" |
| 机械堵盖不得计入"储能与滤波" | `End Cap` / `Cap, ... Clutch` 命中裸关键词 `cap` → 3 个机械件被算成电容 |
| 功率电子总成的"储能与滤波"必须仍被覆盖 | 收紧 `cap` → `capacitor` 后，DCDC/OBCM/逆变器不得因此漏掉真实电容 |
| 缺价格族不得被跨类别借价（不变量 6） | 旧 `resolve_price` 在无前缀命中时按全目录件价中位数出价：0.09 kg 保险丝盖板被算成 32.86 元、OBCM 绕线电感被算成 46.4 元 |

**两个故障的共同根因**：关键词表按 3 个功率电子样本调出，对机械总成过拟合。
所有旧 fixture 都来自功率电子，所以永远测不出来。
"""

from __future__ import annotations

import csv
import importlib.util
import json
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SCRIPT = ROOT / ".github" / "skills" / "ev-teardown-benchmark" / "scripts" / "part_table_check.py"
TOOLS = ROOT / "tools"
if str(TOOLS) not in sys.path:
    sys.path.insert(0, str(TOOLS))
CATALOG_PATH = ROOT / "data" / "benchmark" / "benchmark-price-catalog-v1x.csv"


def _mod(name: str, path: Path):
    spec = importlib.util.spec_from_file_location(name, path)
    obj = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(obj)
    return obj


cost = _mod("cost_cross", TOOLS / "build_should_cost_workbook_v1x.py")
cat = _mod("catalog_cross", TOOLS / "catalog_v1x.py")

# (清单相对路径, 品类说明)
# ★ 功率电子的三份清单用 tests/fixtures/ 下的**脱敏副本**（已入库），只在副本缺失时回退
#   到 data/ 下的真实拆解导出（被 .gitignore 排除）。本文件测的是**跨品类关键词不变量**，
#   只依赖件名与材料种，与件号无关，所以脱敏后断言强度不变。
FIX = ROOT / "tests" / "fixtures"
CASES = {
    "mechanical": ROOT / "tests" / "fixtures" / "edrive-rear-mechanical.csv",
    "dcdc": FIX / "sc-dcdc-leaves-basic.csv"
            if (FIX / "sc-dcdc-leaves-basic.csv").exists()
            else ROOT / "data" / "ex90-ultra-DCDC" / "derived" / "dcdc-leaves.csv",
    "obcm": FIX / "sc-obcm-leaves.csv"
            if (FIX / "sc-obcm-leaves.csv").exists()
            else ROOT / "data" / "ex90-ultra-obcm" / "derived" / "obcm-leaves.csv",
    "inverter": FIX / "sc-inverter-leaves.csv"
                if (FIX / "sc-inverter-leaves.csv").exists()
                else ROOT / "data" / "ex90-rear-inverter" / "derived" / "inverter-assy-leaves.csv",
}


def load(name: str) -> dict:
    path = CASES[name]
    if not path.exists():
        raise SystemExit(f"跨品类测试需要 {path}，但它不存在" +
                         "（tests/fixtures/ 下的脱敏副本应已入库；请检查是否被误删）")
    proc = subprocess.run(
        [sys.executable, str(SCRIPT), str(path), "--format", "json"],
        capture_output=True, text=True, encoding="utf-8",
    )
    if proc.returncode != 0:
        raise SystemExit(f"脚本在 {name} 上执行失败：\n{proc.stderr}")
    return json.loads(proc.stdout)


def slot(result: dict, name: str) -> dict:
    for entry in result["function_slots"]:
        if entry["slot"] == name:
            return entry
    raise SystemExit(f"功能槽 {name} 不存在")


def main() -> int:
    failures: list[str] = []
    checks = 0

    def expect(cond: bool, msg: str) -> None:
        nonlocal checks
        checks += 1
        if not cond:
            failures.append(msg)

    # ---------- 不变量 1：机械总成的液冷必须被认出 ----------
    mech = load("mechanical")
    t = mech["integration_level"]["thermal"]
    expect(t["level"] is not None,
           f"[mechanical] T 轴为 None —— 液冷被漏检。level={t['level']!r}；reasons={t['reasons']}")
    expect(t.get("plate_count", 0) >= 1,
           f"[mechanical] 未识别到冷却通道本体（plate_count={t.get('plate_count')}）。"
           " `Cover, Coolant Channel Rear E-Drive` 应计入")
    expect(t.get("port_count", 0) >= 1,
           f"[mechanical] 未识别到冷却液进出口（port_count={t.get('port_count')}）。"
           " `Pipe, ... Coolant Inlet/Outlet` 应计入")
    expect(isinstance(t["level"], str) and ("T1" in t["level"] or "T2" in t["level"]),
           f"[mechanical] T 轴等级不是液冷档：{t['level']!r}")

    # ---------- 不变量 2：机械堵盖不得计入储能与滤波 ----------
    stor = slot(mech, "储能与滤波")
    expect(not stor["covered"],
           f"[mechanical] 储能与滤波被假阳性覆盖，命中件号={stor['parts']}。"
           " 这三个应是 End Cap / Cap, Clutch 机械堵盖，不是电容")

    # ---------- 不变量 3：功率电子总成的储能与滤波不得因收紧关键词而丢失 ----------
    for name in ("dcdc", "obcm", "inverter"):
        data = load(name)
        s = slot(data, "储能与滤波")
        expect(s["covered"],
               f"[{name}] 储能与滤波不再被覆盖 —— 收紧 `cap` 时误伤了真实电容/磁件。"
               f" 命中件号={s['parts']}")

    # ---------- 不变量 4：功率电子总成的 T 轴不得比修复前更弱 ----------
    # 注意：DCDC/OBCM 的「冷却板」从未单列，其冷却件形态是 `Cooling Pipe, Inlet`，
    # 本体是 Pipe。旧规则只认 plate 本体 → 这两件被漏检，T 轴为 None（既有缺陷）。
    # 新规则认得它们 → 不入 plate（本体非结构件）但入 port（本体是管）。
    # 这里断言的是**单调性**：新规则认出的冷却件必须是旧规则的超集。
    OLD_PLATE_HEADS = ("coldplate", "cold plate", "cooling plate", "cooler",
                       "heatsink", "heat sink", "radiator", "冷板", "散热器")
    OLD_PORT_HEADS = ("adapter", "fitting", "hose", "inlet", "outlet", "nozzle",
                      "接头", "水管", "进出 口", "进出口")
    for name in ("dcdc", "obcm", "inverter"):
        data = load(name)
        t2 = data["integration_level"]["thermal"]
        hits = set(t2.get("cooling_part_ids", []))
        # 旧规则会命中的件（用旧词表在原始清单上重算）
        legacy = set()
        for p in data["parts"]:
            head, tail = (p["name"].split(",", 1) + [""])[:2]
            head, tail = head.strip().lower(), tail.strip().lower()
            intrin = f'{head} {str(p.get("material_species") or "").lower()}'
            if any(w in intrin for w in OLD_PLATE_HEADS):
                legacy.add(p["cs_part"])
            elif any(w in intrin for w in OLD_PORT_HEADS) and any(
                    w in tail for w in ("coolant", "cooling", "inlet", "outlet", "water", "冷却", "液")):
                legacy.add(p["cs_part"])
        missed = legacy - hits
        expect(not missed,
               f"[{name}] 新规则漏掉了旧规则本已认出的冷却件：{sorted(missed)}")

    # ---------- 不变量 5：DCDC 的 Cooling Pipe 必须被认出（旧规则漏检的真实案例）----------
    if "dcdc" in CASES and CASES["dcdc"].exists():
        dcdc = load("dcdc")
        t3 = dcdc["integration_level"]["thermal"]
        expect(t3.get("port_count", 0) >= 2,
               f"[dcdc] `Cooling Pipe, Inlet` / `Cooling Pipe, Outlet` 未被识别为冷却液接口"
               f"（port_count={t3.get('port_count')}）。这是与 E-Drive 同源的漏检缺陷")

    # ---------- 不变量 6：缺价格族不得被跨类别借价（mandate #8）----------
    # 旧 `resolve_price` 在「件名无目录前缀命中」时会取**全目录件价中位数**当代理价：
    # 0.094 kg 的保险丝盖板被算成 32.86 元、0.318 kg 的镁冷板被算成 31.02 元、
    # OBCM 两颗绕线电感被算成 46.4 元。这不是取整误差，是把发电机件塞进密封件。
    #
    # 断言的是**机制**，不是某个件的数字：任何一条来自真实清单的件，其 Fit Check
    # 都不允许出现「跨类别 / 电子类别」这两个已废弃的代理标记；且凡是终判
    # Unknown 的行，单价必须为空、不得有 low/high。
    catalog6 = cat.load_catalog(CATALOG_PATH)
    assert catalog6["n_rows"] > 0, "价格目录为空，不变量 6 无从验证"
    cross_fits: list[str] = []
    bad_unknown: list[str] = []
    priced_same_family = 0
    unpriced_seen = 0
    for name in ("dcdc", "obcm", "inverter"):
        if not CASES[name].exists():
            continue
        for lf in cost.load_leaves(CASES[name]):
            gp = cost.resolve_price(lf, {}, None, catalog6)
            fit6 = str(gp["fit"])
            if "跨类别" in fit6 or "电子类别" in fit6:
                cross_fits.append(f"{name}/{lf['part']}={fit6}")
            if gp["method"] == "未定价":
                unpriced_seen += 1
                if gp["base"] is not None or gp["low"] is not None or gp["high"] is not None:
                    bad_unknown.append(f"{name}/{lf['part']}")
            elif gp["base"] is not None and gp["base"] > 0:
                priced_same_family += 1
    expect(not cross_fits,
           "[不变量6] 仍有件被跨类别/电子类别借价：" + "；".join(cross_fits[:6]))
    expect(not bad_unknown,
           "[不变量6] 终判 Unknown 的行不得带任何价格：" + "；".join(bad_unknown[:6]))
    expect(priced_same_family > 0,
           "[不变量6] 三份真实清单一件都没出价 —— 同族档路径被整体打断了")

    # ---------- 不变量 6b：CNY/set 行不得被单件匹配（计价单位纯度）----------
    # 目录里 `conn_ptc_hvac_separate` 是整套价（43–52 元/套）。它换到一颗 MOSFET
    # 或一个端子上就是一个总成的钱塞进一个零件。这里直接用匹配器验证它取不到。
    set_keys = {r["key"] for r in catalog6["rows"]
                if r["basis_unit"].lower() == "cny/set"
                or r["qty_basis"].lower() == "per set"}
    expect(bool(set_keys), f"[不变量6b] 目录应含 CNY/set 行，实际 {sorted(set_keys)}")
    probes6 = ("connector", "connector hv", "mosfet", "terminal", "fuse",
               "sh film capacitor", "sensor", "inductor")
    for head in probes6:
        for sp in ("Connector", "PBT", "Ceramic", "Copper"):
            hit6 = cat.match_price(head, sp, {}, {"net_weight": 0.05}, catalog6)
            if hit6:
                expect(hit6["key"] not in set_keys,
                       f"[不变量6b] 单件 {head!r}/{sp!r} 命中了整套价 {hit6['key']}")

    # ---------- 不变量 6c：无同类价格族 = 不出价，不是给 0，也不是借别的族 ----------
    orphan = {"part": "ORPHAN", "name": "Gizmo, Aux", "species": "Unobtainium Unknown",
              "group": "EE Components", "net_weight": 0.02, "qty": 1.0,
              "length": 0.0, "width": 0.0}
    gp6 = cost.resolve_price(orphan, {}, None, catalog6)
    expect(gp6["method"] == "未定价",
           f"[不变量6c] 无同族档的件必须标未定价（不得写 M5），实际 {gp6['method']!r}")
    expect(gp6["base"] is None and gp6["low"] is None and gp6["high"] is None,
           f"[不变量6c] 未定价件不得带价格，实际 base={gp6['base']!r}")
    expect(str(gp6["fit"]).startswith("Unknown"),
           f"[不变量6c] Fit Check 必须以 Unknown 开头，实际 {gp6['fit']!r}")
    expect(str(gp6["basis"]).startswith("[Unknown]") and "补什么" in gp6["basis"],
           f"[不变量6c] Basis 必须以 [Unknown] 开头并给出补证要求，实际 {gp6['basis'][:120]!r}")

    if failures:
        print("--- 跨品类不变量失败 ---")
        for f in failures:
            print(f)
        return 1

    print(f"全部通过（{checks} 条跨品类不变量，覆盖 4 个品类：机械电驱 / DC-DC / OBCM / 逆变器；"
          f"不变量 6 另在 3 份真实清单上逐件核过 {priced_same_family} 条同族出价、"
          f"{unpriced_seen} 条未定价）。")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())