#!/usr/bin/env python3
"""基准列门禁检查（Benchmark Basis Gate）——只读，不修改输入。

设计目的（针对实际发生过的漏检）:一份四表基准工作簿的"业界通用方案／比较 基准"
列被**参照样本**污染——把手上这个参照样本（如 Volvo EX90 后逆变器）的特征当作
"行业基准"写进第二列，而不是从近 5 年量产 OEM / Tier-1 方案中挑选。本脚本在
出表前把"基准列必须是行业基准、不是参照样本"变成一次可执行的门禁。

它检查 A/B/C 三张对标表的第二列（可比方案／比较基准）及 D 表前置关系：
    1. 三段式完整：<具体路线>｜<适用范围>｜<出处标注> 缺一段即不合格
    2. 出处标注只允许三种：〔出处：…〕 / 〔模型先验，未核验〕 / 〔待确认：需 …〕
    3. 本产品 token 不得出现在第二列（通过 --ref-sample 指定）
    4. 优点/缺点评价本次被拆解产品相对于第二列路线；本产品 token 仅禁止出现在基准列
    5. 模型先验占比过高（>50% 基准行）必须在结论段显式声明
    6. D 表逐行写 `前置：Dxx / 无 / 未知`；后置依赖与未知却未标候选路线均失败

用法::

    py -3 benchmark_basis_check.py reports/<产品>_Benchmark_ModeA.xlsx
    py -3 benchmark_basis_check.py <文件> --ref-sample volvo-ex90 --json --out gate.json

只依赖标准库 + openpyxl（读 xlsx 需要）。stdout 已切到 UTF-8，避免 Windows cp936/cp1252
中文崩溃。退出码 0 = 通过，非 0 = 不通过（门禁）。

token 文件每行一个当前产品专属词（车型、件号前缀等）。未传时跳过产品身份污染检查，
其余三段式和来源检查照常执行；不可固定排除 EX90，因为它也可能是其他产品的可比案例。
"""

from __future__ import annotations

import argparse
import json
import math
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[4] / "tools"))
from workbook_identity import workbook_identity

try:
    from openpyxl import load_workbook
except ImportError:  # pragma: no cover
    sys.stderr.write("读取 xlsx 需要 openpyxl：pip install openpyxl\n")
    raise SystemExit(2)

# ---------------------------------------------------------------------------
# 本产品 token（由调用方按项目提供）
# ---------------------------------------------------------------------------
DEFAULT_REF_TOKENS = []  # 本次产品由调用方通过 --ref-sample 指定，不固定排除 EX90。
# 只使用本产品专属标识；通用工程术语不应当作身份 token。

# 三种合法出处标注
VALID_SOURCE_MARKS = [
    "〔出处：", "〔模型先验，未核验〕", "〔待确认：需",
]

# 三张对标表 sheet 名（含带前缀 / 无前缀两种落地形态）
BENCH_SHEETS = ["A-Mech", "B-Material", "C-Cost"]
BENCH_SHEETS_PREFIXED = ["8-Bench-A-Mech", "8-Bench-B-Material", "8-Bench-C-Cost"]
BENCH_SHEETS_CHINESE = ["A. 机械结构分析表", "B. 材料应用分析表", "C. 成本构成分析表"]
PROCESS_SHEETS = ["8-Bench-D-Process", "D-Process", "D. 总装工艺流程表"]

# 基准列 / 优点列 / 缺点列的列下标（0-based）
COL_TOPIC, COL_BENCH, COL_ADV, COL_DIS = 0, 1, 2, 3

REF_TOKEN_RE = None


def check_engineering_row(row, sheet, idx, issues):
    """Structural guard only; engineering truth still needs human review."""
    text = " ".join(str(x or "") for x in row)
    basis = str(row[1] or "") if len(row) > 1 else ""
    if not any(t in basis for t in ("直接可比", "条件可比", "不可比")):
        issues.append(f"{sheet}:{idx} missing per-metric comparability")
    if "条件可比" in basis and not all(t in basis for t in ("调整", "假设")):
        issues.append(f"{sheet}:{idx} conditional comparison needs adjustment and assumptions")
    if "不可比" in basis and any(t in text for t in ("排名第一", "行业最佳", "优于所有")):
        issues.append(f"{sheet}:{idx} incomparable route cannot be ranked")
    insight = str(row[4] or "") if len(row) > 4 else ""
    if not insight.strip():
        issues.append(f"{sheet}:{idx} missing insight; engineering quality requires human review")


def load_tokens(ref_sample: str | None) -> list[str]:
    """读本产品 token 文件；无文件时不做身份污染判断。"""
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
    """在工作簿里找三张对标表。"""
    names = set(wb.sheetnames)
    found = []
    for variants in zip(BENCH_SHEETS_PREFIXED, BENCH_SHEETS, BENCH_SHEETS_CHINESE):
        selected = next((name for name in variants if name in names), None)
        if selected:
            found.append(selected)
    return found


def check_process_order(wb, issues: list[str]) -> int:
    """校验 D 表显式前置关系；未知关系只能作为候选路线。"""
    name = next((s for s in PROCESS_SHEETS if s in wb.sheetnames), None)
    if not name:
        issues.append("缺少 D 总装工艺流程表")
        return 0
    rows = []
    for idx, cells in enumerate(wb[name].iter_rows(values_only=True), start=1):
        first = str(cells[0] or "").strip() if cells else ""
        match = re.match(r"^(D\d+)\b", first)
        if match:
            rows.append((match.group(1), idx, str(cells[3] or "") if len(cells) > 3 else ""))
    if not rows:
        issues.append(f"{name} 没有 D 编号工序行")
        return 0
    ids = {step: pos for pos, (step, _, _) in enumerate(rows)}
    if len(ids) != len(rows):
        issues.append(f"{name} 工序编号重复")
    for pos, (step, row, basis) in enumerate(rows):
        match = re.search(r"前置\s*[：:]\s*([^；;|｜]+)", basis)
        if not match:
            issues.append(f"{name} 第 {row} 行 {step}：缺结构化前置关系（前置：Dxx / 无 / 未知）")
            continue
        pred_text = match.group(1).strip()
        preds = re.findall(r"D\d+", pred_text)
        if "未知" in pred_text and "候选" not in basis:
            issues.append(f"{name} 第 {row} 行 {step}：前置未知时须标候选路线")
        if not preds and not ("无" in pred_text or "未知" in pred_text):
            issues.append(f"{name} 第 {row} 行 {step}：前置关系为空或格式不明")
        for pred in preds:
            if pred not in ids:
                issues.append(f"{name} 第 {row} 行 {step}：前置 {pred} 不在 D 表")
            elif ids[pred] >= pos:
                issues.append(f"{name} 第 {row} 行 {step}：前置 {pred} 未排在本步骤之前，顺序矛盾")
    return len(rows)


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
    if len(parts) != 3 or not all(parts):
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
    if source_part.startswith("〔出处："):
        has_valid = bool(source_part.endswith("〕") and source_part[4:-1].strip())
    if source_part.startswith("〔待确认：需"):
        has_valid = bool(source_part.endswith("〕") and source_part[6:-1].strip())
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


# Explicit authoring contract for current four-table reports. No keyword scoring of
# engineering insight quality; the checks below validate roles, traceability and fields.
ROW_ID = re.compile(r"^\s*(MAT\d+|M\d+|C\d+|D\d+)\b")
FIELD_SEP = r"[；;\n]"
COST_REF = re.compile(r"(?:2-BOM|3-ProcessCost|4-Summary|5-Opportunity|5-Opportunities|6-Sensitivity|7-Evidence)![A-Z]{1,3}[1-9]\d*",re.I)


def field(text, label):
    m = re.search(r"(?:^|[；;\n])\s*"+re.escape(label)+r"\s*[:：]\s*([^；;\n]+)",text)
    return m.group(1).strip() if m else ""


def scope_text(wb):
    return "\n".join(str(c) for ws in wb.worksheets
                     if ws.title in ("0-Scope","8-Bench-0-Scope","0. 对象、证据范围与关键不确定项")
                     for row in ws.iter_rows(values_only=True) for c in row if c is not None)


def check_analysis_contract(wb, issues, cost_path=None):
    """Check the new analysis contract without inventing content or declaring design truth."""
    stats={"role_rows":0,"comparison_rows":0,"cost_link_rows":0,"qualitative_cost_rows":0,"assembly_rows":0}
    scope=scope_text(wb)
    cost=None
    cost_identity_verified=False
    cache={}
    seen={}
    try:
        # The combined workbook is also an admissible source.
        if cost_path:
            cost=load_workbook(cost_path,read_only=True,data_only=True)
        elif "2-BOM" in wb.sheetnames:
            cost=wb
        left=workbook_identity(wb)
        if cost:
            right=workbook_identity(cost)
            cost_identity_verified=all(left.get(k) and left.get(k)==right.get(k) for k in ("product_id","scope_id"))
            if not cost_identity_verified:
                issues.append("Cost source must match explicit Product ID and Scope ID")
        for sheet in find_bench_sheets(wb):
            for idx,row in enumerate(wb[sheet].iter_rows(values_only=True),1):
                if not row or not row[0]:continue
                m=ROW_ID.match(str(row[0]))
                if not m:continue
                rid=m[1]
                label=f"{sheet}:{idx} {rid}"
                if rid in seen:issues.append(f"{label}: duplicate report row ID")
                seen[rid]=label
                if len(row)<5 or not all(str(x or "").strip() for x in row[:5]):
                    issues.append(f"{label}: all five analysis columns require content")
                    continue
                topic,basis,adv,dis,insight=map(str,row[:5])
                if not all(re.match(r"^\s*本品\s*[:：]\s*\S",v) for v in (adv,dis)):
                    issues.append(f"{label}: both relative advantages/disadvantages must explicitly evaluate 本品")
                else:stats["role_rows"]+=1
                parts=basis.split("｜")
                if len(parts)==3:
                    metric,own,comparison,boundary=(field(parts[1],k) for k in ("指标","本品","基准","边界"))
                    state=field(parts[1],"可比性")
                    if not all((metric,own,comparison,boundary)) or state not in ("直接可比","条件可比","不可比"):
                        issues.append(f"{label}: comparison needs metric, actual product condition, baseline condition, boundary and comparability")
                    elif state=="条件可比" and not (field(parts[1],"调整") and field(parts[1],"假设")):
                        issues.append(f"{label}: conditional comparison needs explicit adjustment and assumptions")
                    else:stats["comparison_rows"]+=1
                # Record retrieval/disposition once per report row, in existing 0-Scope.
                if not re.search(r"(?m)^\s*"+re.escape(rid)+r"\s+检索\s*[:：]\s*\S",scope):
                    issues.append(f"{label}: missing row-level retrieval record in 0-Scope")
                if not rid.startswith("C"):continue
                mode=field(insight,"成本口径")
                if mode=="定性":
                    stats["qualitative_cost_rows"]+=1
                    if not field(insight,"缺口"):
                        issues.append(f"{label}: qualitative cost row requires missing inputs")
                    if re.search(r"(?:CNY|RMB|USD|EUR|元|人民币|美元)\s*[/]?\s*\d|\d(?:[\d.,]*)\s*(?:CNY|RMB|USD|EUR|元|人民币|美元)|(?:降本|节省|成本占比)\s*[:：约为]?\s*\d+(?:\.\d+)?\s*%",topic+" "+adv+" "+dis+" "+insight,re.I):
                        issues.append(f"{label}: qualitative cost row contains a numerical cost claim")
                elif mode in ("估算","取证"):
                    refs=field(insight,"成本引用")
                    tokens=[x.strip() for x in re.split(r"[,，]",refs) if x.strip()]
                    if not cost or not cost_identity_verified or not tokens or not field(insight,"计算"):
                        issues.append(f"{label}: numerical cost analysis needs matching workbook, cell references and calculation")
                        continue
                    valid=True
                    for token in tokens:
                        if not COST_REF.fullmatch(token):
                            issues.append(f"{label}: invalid cost cell reference {token}")
                            valid=False
                            continue
                        sheet_name,coordinate=token.split("!")
                        if sheet_name not in cost.sheetnames:
                            issues.append(f"{label}: missing cost sheet {sheet_name}")
                            valid=False
                            continue
                        key=(sheet_name,coordinate)
                        if key not in cache:cache[key]=cost[sheet_name][coordinate].value
                        value=cache[key]
                        if not isinstance(value,(int,float)) or isinstance(value,bool) or not math.isfinite(value):
                            issues.append(f"{label}: cost reference {token} must contain a finite cached number; recalculate")
                            valid=False
                    if valid:stats["cost_link_rows"]+=1
                else:
                    issues.append(f"{label}: cost insight needs 成本口径：定性/估算/取证")
        name=next((s for s in PROCESS_SHEETS if s in wb.sheetnames),None)
        installed={}
        if name:
            for idx,row in enumerate(wb[name].iter_rows(values_only=True),1):
                if not row or not row[0]:continue
                m=ROW_ID.match(str(row[0]))
                if not m or not m[1].startswith("D"):continue
                rid=m[1];label=f"{name}:{idx} {rid}"
                if len(row)<7 or not all(str(x or "").strip() for x in row[:7]):
                    issues.append(f"{label}: all seven process fields require content")
                    continue
                obj,op,dependency,control,defect,evidence=map(str,row[1:7])
                if not field(dependency,"依据"):
                    issues.append(f"{label}: dependency needs actual basis or an explicit unknown reason")
                if not re.search(r"资料事实|工程输入|工程推断|待确认|推断|候选",evidence):
                    issues.append(f"{label}: missing process evidence status")
                # First installation and later torque/inspection are different operations.
                # A physical first-installation group cannot be counted at two steps.
                group=field(op,"首次安装")
                if group:
                    for gid in re.split(r"[,，]",group):
                        gid=gid.strip()
                        if not gid:continue
                        if gid in installed:issues.append(f"{label}: first-installation group {gid} already assigned to {installed[gid]}")
                        else:installed[gid]=rid
                if not field(defect,"检查"):
                    issues.append(f"{label}: defect needs an inspection method or explicit missing method")
                stats["assembly_rows"]+=1
    except (OSError,ValueError,KeyError,TypeError) as exc:
        issues.append(f"Analysis contract input invalid: {exc}")
    finally:
        if cost is not None and cost is not wb:cost.close()
    return stats


def discovery_report_context(wb):
    """Resolve explicit analysis identity and actual numbered report rows."""
    identity=workbook_identity(wb)
    disclosure=[]
    scope_names=("0-Scope","8-Bench-0-Scope","0. 对象、证据范围与关键不确定项")
    for ws in wb.worksheets:
        if ws.title not in scope_names:
            continue
        for row in ws.iter_rows(values_only=True):
            for i,v in enumerate(row):
                if v is None:continue
                value=str(v).strip()
                disclosure.append(value)
    rows={}
    duplicates=[]
    for name in find_bench_sheets(wb)+[n for n in PROCESS_SHEETS if n in wb.sheetnames]:
        for row in wb[name].iter_rows(values_only=True):
            if not row or not row[0]:continue
            m=re.match(r"^\s*(MAT\d+|M\d+|C\d+|D\d+)\b",str(row[0]))
            if not m:continue
            rid=m.group(1)
            if rid in rows:duplicates.append(rid)
            rows[rid]=" ".join(str(c or "") for c in row)
    return identity, rows, duplicates, " ".join(disclosure)


def readability_warnings(wb):
    """Advisory only: identify dense prose, not language quality or engineering truth."""
    warnings=[]
    sheets=find_bench_sheets(wb)+[s for s in PROCESS_SHEETS if s in wb.sheetnames]
    for sheet in sheets:
        for index,row in enumerate(wb[sheet].iter_rows(values_only=True),1):
            if not row or not ROW_ID.match(str(row[0] or "")):continue
            # Comparison/metadata cells deliberately retain structured fields.
            is_process=sheet in PROCESS_SHEETS
            columns=(1,2,4,5) if is_process else (0,2,3,4)
            for j in columns:
                if j>=len(row) or not isinstance(row[j],str):continue
                original=row[j]
                # Exclude machine-readable metadata, citations and ordinary measurement units.
                value=re.sub(r"〔[^〕]*〕|【[^】]*】","",original)
                value=re.split(r"(?:^|[；;\n])\s*(?:成本口径|成本引用|计算|缺口|首次安装|检查)\s*[:：]",value,maxsplit=1)[0]
                value=re.sub(r"\b(?:CNY|RMB|USD|EUR|W|kW|g|kg|mm|m|J|N|MPa|K|h|s|pc|pcs)/(?:kg|g|mm|m|K|h|s|pc|pcs|unit)\b","",value,flags=re.I)
                reasons=[]
                cjk=len(re.findall(r"[\u3400-\u9fff]",value))
                words=len(re.findall(r"\b[A-Za-z]+(?:-[A-Za-z]+)*\b",value))
                if cjk>240 or words>100 or len(value)>1100:
                    reasons.append("long narrative; review repetition and separate evidence")
                if len(re.findall(r"(?:\bw/\b|\bw/o\b|(?<!\w)w/|\+|→|⇒|/)",value))>=4:
                    reasons.append("dense symbols; express relationships in complete sentences")
                if re.search(r"(?:\b[A-Z]{2,8}\b[\s,+/&-]+){4}\b[A-Z]{2,8}\b",value):
                    reasons.append("dense acronym sequence; clarify unfamiliar terms")
                if reasons:
                    warnings.append(f"{sheet}:{index} column {j+1}: "+"; ".join(reasons))
    return warnings


def main() -> int:
    global REF_TOKEN_RE
    ap = argparse.ArgumentParser(
        description="基准列门禁：校验 A/B/C 对标表的'业界通用方案／比较基准'列是行业基准而非参照样本",
    )
    ap.add_argument("path", type=Path, help="四表基准工作簿 xlsx（或 CSV/Excel 零件清单的同类表）")
    ap.add_argument("--ref-sample", type=str, default=None,
                    help="本产品 token 文件路径；未提供则跳过身份污染检查")
    ap.add_argument("--engineering-contract", action="store_true", help="检查逐指标可比性与候选验证链")
    ap.add_argument("--finding-contract", action="store_true", help="New analysis: require complete Finding Discovery process and report traceability")
    ap.add_argument("--analysis-contract", action="store_true", help="Current four-table content and cost traceability contract; also implied by --finding-contract")
    ap.add_argument("--should-cost",type=Path,help="Same-scope recalculated Should-Cost workbook for numerical C-table claims")
    ap.add_argument("--discovery",type=Path,help="Local discovery directory generated by surface_scan.py index")
    ap.add_argument("--photo-root",type=Path,help="Original local photo directory (omit only for explicit no-photo analysis)")
    ap.add_argument("--json", action="store_true", help="输出 JSON 到 --out")
    ap.add_argument("--out", type=Path, default=None, help="--json 时写出的文件")
    args = ap.parse_args()
    if args.finding_contract and not args.discovery:
        ap.error("--finding-contract requires --discovery")
    if args.photo_root and not args.discovery:
        ap.error("--photo-root requires --discovery")

    # stdout 切 UTF-8
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except AttributeError:  # pragma: no cover
        pass

    tokens = load_tokens(args.ref_sample)
    REF_TOKEN_RE = compile_tokens(tokens)

    wb = load_workbook(args.path, read_only=True, data_only=True)
    bench_sheets = find_bench_sheets(wb)

    if len(bench_sheets) != 3:
        sys.stderr.write("未找到完整的 A/B/C 对标表（支持 ASCII、8-Bench-、中文表名）\n")
        wb.close()
        return 2

    issues: list[str] = []
    stats = {"rows": 0, "blank": 0, "not_3part": 0, "vague_route": 0,
             "bad_source": 0, "ref_in_bench": 0, "ref_in_advdis": 0, "model_prior": 0}

    for sheet in bench_sheets:
        ws = wb[sheet]
        sheet_rows = 0
        for idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
            if not row or not row[0]:
                continue
            if is_header(row):
                continue
            topic = row[COL_TOPIC]
            if not is_bench_row(topic):
                continue
            stats["rows"] += 1
            sheet_rows += 1
            bench = row[COL_BENCH] if len(row) > COL_BENCH else None
            adv = row[COL_ADV] if len(row) > COL_ADV else None
            dis = row[COL_DIS] if len(row) > COL_DIS else None

            check_cell(bench, sheet, idx, REF_TOKEN_RE, issues, stats)
            if args.engineering_contract:
                check_engineering_row(row, sheet, idx, issues)

            # 出处是〔模型先验，未核验〕 → 计数
            if isinstance(bench, str) and "〔模型先验，未核验〕" in bench:
                stats["model_prior"] += 1

            # Product tokens are legitimate in its own relative advantages/disadvantages.
        if sheet_rows == 0:
            issues.append(f"{sheet} 没有可检查的编号基准行")

    if stats["rows"] == 0:
        issues.append("三张对标表没有可检查的 M/MAT/C 编号行")
    stats["process_rows"] = check_process_order(wb, issues)

    # 模型先验占比过高时核对结论的真实披露，不把已披露的报告误判为失败。
    if stats["rows"] > 0 and stats["model_prior"] / stats["rows"] > 0.5:
        conclusion = " ".join(str(c) for ws in wb.worksheets
                              if "结论" in ws.title or "Conclusion" in ws.title
                              for row in ws.iter_rows(values_only=True) for c in row if c)
        disclosed = "模型先验" in conclusion and bool(re.search(r"未(?:经(?:外部)?)?核验", conclusion))
        if not disclosed:
            issues.append(
                f"模型先验基准占比 {stats['model_prior']}/{stats['rows']} > 50%："
                "结论段须披露主要来自模型先验且未经核验"
            )
        stats["high_model_prior"] = 1

    if args.analysis_contract or args.finding_contract:
        stats["analysis_contract"]=check_analysis_contract(wb,issues,args.should_cost)
    if args.discovery:
        from surface_scan import validate_discovery
        try:
            identity, report_rows, duplicates, disclosure = discovery_report_context(wb)
        except ValueError as exc:
            issues.append(str(exc))
            identity, report_rows, duplicates, disclosure = {}, {}, [], ""
        if duplicates:
            issues.append("Finding mapping requires unique report row IDs: "+", ".join(duplicates))
        discovery_issues, discovery_stats = validate_discovery(args.discovery,args.photo_root,report_rows,identity)
        issues.extend(discovery_issues)
        stats["finding_discovery"]=discovery_stats
        if not re.search(r"Finding Discovery\s*[:：]",disclosure,re.I):
            issues.append("0-Scope must disclose Finding Discovery coverage and limitations")
        if discovery_stats.get("limitations") and not re.search(r"Finding Discovery\s*[:：]\s*LIMITED\b",disclosure,re.I):
            issues.append("0-Scope must label Finding Discovery: LIMITED when evidence has limitations")
        if args.finding_contract and discovery_stats.get("vision",{}).get("status") == "VISION_VERIFIED":
            counts = re.findall(r"(\d+) indexed, (\d+) detail reviews?\b", disclosure)
            expected = (str(discovery_stats["photos"]), str(discovery_stats["detail_reviewed"]))
            if counts != [expected]:
                issues.append(f"0-Scope must report exact coverage: {expected[0]} indexed, {expected[1]} detail reviews")
        high_pending = discovery_stats.get("high_pending_count",0)
        if high_pending:
            # Preserve important low-confidence hypotheses without pushing them
            # into a formal four-table conclusion. Backlog count+next action
            # must remain visible to the engineer in the existing 0-Scope.
            m = re.search(r"Finding Backlog\s*[:：]\s*high-pending\s*=\s*(\d+)\s*[；;]\s*(?:next|下一步|补证)\s*[:：]\s*(\S[^；;]*)",disclosure,re.I)
            if not m or int(m[1])!=high_pending or not m[2].strip():
                issues.append(f"0-Scope must disclose Finding Backlog: high-pending={high_pending}; next: <verification gap>")
    editorial=readability_warnings(wb)
    wb.close()

    ok = not issues
    result = {"ok": ok, "issues": issues, "stats": stats, "sheets": bench_sheets,
              "readability_warnings": editorial}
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
        for warning in editorial:
            print("  READABILITY REVIEW (non-blocking):",warning)
        if ok:
            print("基准列全部合规：三段式完整、出处合法、无参照样本污染。")
            if args.analysis_contract or args.finding_contract:
                print("Four-table analysis structure and traceability checked; engineering validity requires review.")
            print("Finding Discovery process checked (not engineering truth)." if args.discovery else "Legacy structure-only check: Finding Discovery NOT checked.")

    return 0 if ok else 1


if __name__ == "__main__":
    raise SystemExit(main())
