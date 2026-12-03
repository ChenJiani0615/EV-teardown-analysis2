#!/usr/bin/env python3
"""基准列门禁检查（Benchmark Basis Gate）——只读，不修改输入。

设计目的（针对实际发生过的漏检）:一份 Mode A 基准工作簿的"业界通用方案／比较基准"
列被**参照样本**污染——把手上这个参照样本（如 Volvo EX90 后逆变器）的特征当作
"行业基准"写进第二列，而不是从近 5 年量产 OEM / Tier-1 方案中挑选。本脚本在
出表前把"基准列必须是行业基准、不是参照样本"变成一次可执行的门禁。

它检查 A/B/C 三张对标表的第二列（业界通用方案／比较基准）：
    1. 三段式完整：<具体路线>｜<适用范围>｜<出处标注> 缺一段即不合格
    2. 出处标注只允许三种：〔出处：…〕 / 〔模型先验，未核验〕 / 〔待确认：需 …〕
    3. 参照样本 token 不得出现在第二列（默认按 EX90 参照样本内置规则，可换）
    4. 优点/缺点列不得把"参照样本"当作比较对象写死（参照样本 token 出现在第 3/4 列）
    5. 模型先验占比过高（>50% 基准行）必须显式声明（结论段需写"本次基准主要来自
       模型先验"），否则不合格

用法::

    py -3 benchmark_basis_check.py reports/<产品>_Benchmark_ModeA.xlsx
    py -3 benchmark_basis_check.py <文件> --ref-sample volvo-ex90 --json --out gate.json

只依赖标准库 + openpyxl（读 xlsx 需要）。stdout 已切到 UTF-8，避免 Windows cp936/cp1252
中文崩溃。退出码 0 = 通过，非 0 = 不通过（门禁）。

参照样本 token 规则：默认内置 Volvo EX90 后逆变器（本 skill 的参考基准稿样本）：
    EX90 / Volvo / A282 / 12 颗分立 / 3.87 kg 壳体 / 枕式钎焊格纹 / LEM 分离式电流传感器
若本次任务对象本身就是 EX90 或参照样本不同，用 --ref-sample 传入别的 token 文件。
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path

try:
    from openpyxl import load_workbook
except ImportError:  # pragma: no cover
    sys.stderr.write("读取 xlsx 需要 openpyxl：pip install openpyxl\n")
    raise SystemExit(2)

# ---------------------------------------------------------------------------
# 参照样本 token（默认内置 Volvo EX90 后逆变器；可用 --ref-sample 覆盖）
# ---------------------------------------------------------------------------
DEFAULT_REF_TOKENS = [
    "EX90", "Volvo", "沃尔沃",
    "A282",                       # Volvo 件号前缀
    "12 颗分立", "12颗分立",       # EX90 后逆变器功率级形态（6 颗 vs EX90 12 颗）
    "9.083", "3.87 kg", "2.463 kg", "1.404 kg",  # EX90 关键质量
]
# 注：不收录「枕式钎焊」「菱形格纹」「LEM」等——它们是合法行业术语，
# 出现在真实行业基准里不算污染；只有「EX90」等样本专属 token 才判定为污染。

# 三种合法出处标注
VALID_SOURCE_MARKS = [
    "〔出处：", "〔模型先验，未核验〕", "〔待确认：需",
]

# 三张对标表 sheet 名（含带前缀 / 无前缀两种落地形态）
BENCH_SHEETS = ["A-Mech", "B-Material", "C-Cost"]
BENCH_SHEETS_PREFIXED = ["8-Bench-A-Mech", "8-Bench-B-Material", "8-Bench-C-Cost"]

# 基准列 / 优点列 / 缺点列的列下标（0-based）
COL_TOPIC, COL_BENCH, COL_ADV, COL_DIS = 0, 1, 2, 3

REF_TOKEN_RE = None


def load_tokens(ref_sample: str | None) -> list[str]:
    """读参照样本 token 文件，或返回内置默认。"""
    if not ref_sample:
        return list(DEFAULT_REF_TOKENS)
    p = Path(ref_sample)
    if not p.exists():
        sys.stderr.write(f"参照样本 token 文件不存在: {p}\n")
        raise SystemExit(2)
    toks = [ln.strip() for ln in p.read_text(encoding="utf-8").splitlines() if ln.strip()]
    if not toks:
        sys.stderr.write(f"参照样本 token 文件为空: {p}\n")
        raise SystemExit(2)
    return toks


def compile_tokens(tokens: list[str]) -> re.Pattern | None:
    """把 token 编译成一条正则（大小写不敏感）。空 token 返回 None。"""
    esc = [re.escape(t) for t in tokens if t.strip()]
    if not esc:
        return None
    return re.compile("|".join(esc), re.IGNORECASE)


def find_bench_sheets(wb) -> list[str]:
    """在工作簿里找三张对标表。带前缀优先，其次无前缀。"""
    names = set(wb.sheetnames)
    found = []
    for want in BENCH_SHEETS_PREFIXED:
        if want in names:
            found.append(want)
    if found:
        return found
    for want in BENCH_SHEETS:
        if want in names:
            found.append(want)
    return found


# SKILL 规定基准行编号：机械 M01…、材料 MAT01…、成本 C01…
BENCH_ROW_NUMBER_RE = re.compile(r"^\s*(?:M\d+|MAT\d+|C\d+)\b")


def is_bench_row(topic) -> bool:
    """判断这一行是不是真正的基准行（带 M/MAT/C 编号）。
    标题行（A. 机械结构分析表）、C 表免责块（概念/是否可算）不算基准行。"""
    if not isinstance(topic, str):
        return False
    return bool(BENCH_ROW_NUMBER_RE.match(topic.strip()))


def is_header(row) -> bool:
    """判断这一行是不是表头（含 '业界通用方案' 或 '比较基准'）。"""
    for v in row:
        if isinstance(v, str) and ("业界通用方案" in v or "比较基准" in v):
            return True
    return False


def check_cell(cell: str | None, sheet: str, row: int, tokens_re, issues: list, stats: dict) -> None:
    """检查一个基准列单元格：三段式、出处标注、参照样本 token。"""
    if cell is None or not str(cell).strip():
        issues.append(f"{sheet} 第 {row} 行：基准列空白（必须有 3 段）")
        stats["blank"] += 1
        return

    text = str(cell)
    # 1) 三段式
    parts = [p.strip() for p in text.split("｜")]
    if len(parts) < 3:
        issues.append(f"{sheet} 第 {row} 行：基准列不是三段式（<路线>｜<适用范围>｜<出处>）→ {text[:60]}")
        stats["not_3part"] += 1
    else:
        # 路线段不能是"传统方案/主流方案/减少xx"这类空泛表述
        route = parts[0]
        if re.fullmatch(r"(传统方案|主流方案|业界主流|减少[^｜]+)", route.strip()):
            issues.append(f"{sheet} 第 {row} 行：基准路线是空泛表述（{route[:40]}），必须写具体路线")
            stats["vague_route"] += 1

    # 2) 出处标注合法
    source_part = parts[-1] if len(parts) >= 3 else text
    has_valid = any(source_part.startswith(m) for m in VALID_SOURCE_MARKS)
    if not has_valid:
        issues.append(f"{sheet} 第 {row} 行：出处标注不是三种合法写法之一（当前: {source_part[:40]}）")
        stats["bad_source"] += 1

    # 3) 参照样本 token 不得出现在基准列
    if tokens_re:
        for m in tokens_re.finditer(text):
            issues.append(
                f"{sheet} 第 {row} 行：基准列出现参照样本 token「{m.group(0)}」——"
                f"基准列描述'别人怎么做'，参照样本是本产品不是行业基准"
            )
            stats["ref_in_bench"] += 1
            break  # 每格只报一次


def check_adv_dis(cell: str | None, sheet: str, row: int, col_name: str, tokens_re, issues: list, stats: dict) -> None:
    """优点/缺点列不得把参照样本当作比较对象写死。"""
    if not cell or not tokens_re:
        return
    text = str(cell)
    for m in tokens_re.finditer(text):
        issues.append(
            f"{sheet} 第 {row} 行 {col_name}列：出现参照样本 token「{m.group(0)}」——"
            f"优缺点必须针对基准列对象，不得把参照样本当比较对象写死"
        )
        stats["ref_in_advdis"] += 1
        break


def main() -> int:
    global REF_TOKEN_RE
    ap = argparse.ArgumentParser(
        description="基准列门禁：校验 A/B/C 对标表的'业界通用方案／比较基准'列是行业基准而非参照样本",
    )
    ap.add_argument("path", type=Path, help="Mode A 基准工作簿 xlsx（或 CSV/Excel 零件清单的同类表）")
    ap.add_argument("--ref-sample", type=str, default=None,
                    help="参照样本 token 文件路径；默认内置 Volvo EX90 后逆变器 token")
    ap.add_argument("--json", action="store_true", help="输出 JSON 到 --out")
    ap.add_argument("--out", type=Path, default=None, help="--json 时写出的文件")
    args = ap.parse_args()

    # stdout 切 UTF-8
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except AttributeError:  # pragma: no cover
        pass

    tokens = load_tokens(args.ref_sample)
    REF_TOKEN_RE = compile_tokens(tokens)

    wb = load_workbook(args.path, read_only=True, data_only=True)
    bench_sheets = find_bench_sheets(wb)

    if not bench_sheets:
        sys.stderr.write(f"未找到对标表 sheet（期望 A-Mech / B-Material / C-Cost 或带 8-Bench- 前缀）\n")
        wb.close()
        return 2

    issues: list[str] = []
    stats = {"rows": 0, "blank": 0, "not_3part": 0, "vague_route": 0,
             "bad_source": 0, "ref_in_bench": 0, "ref_in_advdis": 0, "model_prior": 0}

    for sheet in bench_sheets:
        ws = wb[sheet]
        for idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
            if not row or not row[0]:
                continue
            if is_header(row):
                continue
            topic = row[COL_TOPIC]
            if not is_bench_row(topic):
                continue
            stats["rows"] += 1
            bench = row[COL_BENCH] if len(row) > COL_BENCH else None
            adv = row[COL_ADV] if len(row) > COL_ADV else None
            dis = row[COL_DIS] if len(row) > COL_DIS else None

            check_cell(bench, sheet, idx, REF_TOKEN_RE, issues, stats)

            # 出处是〔模型先验，未核验〕 → 计数
            if isinstance(bench, str) and "〔模型先验，未核验〕" in bench:
                stats["model_prior"] += 1

            check_adv_dis(adv, sheet, idx, "优点", REF_TOKEN_RE, issues, stats)
            check_adv_dis(dis, sheet, idx, "缺点", REF_TOKEN_RE, issues, stats)

    # 模型先验占比过高 → 结论段必须声明（本脚本只检测，声明由人工在结论里写）
    if stats["rows"] > 0 and stats["model_prior"] / stats["rows"] > 0.5:
        issues.append(
            f"模型先验基准占比 {stats['model_prior']}/{stats['rows']} > 50%："
            f"结论段必须显式声明'本次基准主要来自模型先验，未经外部核验，不宜直接用于定点决策'"
        )
        stats["high_model_prior"] = 1

    wb.close()

    ok = not issues
    result = {"ok": ok, "issues": issues, "stats": stats, "sheets": bench_sheets}
    if args.json:
        data = json.dumps(result, ensure_ascii=False, indent=2)
        if args.out:
            Path(args.out).write_text(data, encoding="utf-8")
        else:
            print(data)
    else:
        print(f"检查: {args.path}")
        print(f"对标表: {', '.join(bench_sheets)} | 基准行: {stats['rows']}")
        print(f"通过: {'YES' if ok else 'NO'}")
        for issue in issues:
            print("  ✗", issue)
        if ok:
            print("基准列全部合规：三段式完整、出处合法、无参照样本污染。")

    return 0 if ok else 1


if __name__ == "__main__":
    raise SystemExit(main())
