#!/usr/bin/env python3
"""Finding 召回/精确度评估：把台账 findings.csv 与工程师确认的清单对照。

参考清单 CSV 列：Ref ID, Record IDs, Keywords, Title
  * Record IDs：件号，逗号分隔，可空
  * Keywords：关键词，逗号分隔，可空（在台账行的 Observation/Interface/Problem/Mechanism/Benefit 里找）
  * 两列至少填一列。两列都填时必须同时命中（件号有交集 且 关键词命中）。

台账行只统计 Status 为 finding / candidate 的行。

口径提醒：
  * 召回 = 被命中的参考条数 / 参考总条数。
  * 精确度只是下限：工程师清单不完整，未命中的台账行可能是真发现。
    不要把它当成"误报率"，用它看台账里有多少行没有被任何参考条目解释。
  * 本脚本只做字符串匹配，不判断物理对错。
"""

from __future__ import annotations

import argparse
import csv
import json
import re
import sys
from pathlib import Path

LEDGER_STATUS = {"finding", "candidate"}
TEXT_COLUMNS = ("Observation", "Interface", "Problem", "Mechanism", "Benefit", "Alternative")


def _split(text: str) -> list[str]:
    return [v.strip() for v in re.split(r"[,;，；]", text or "") if v.strip()]


def _read(path: Path) -> list[dict[str, str]]:
    with path.open(encoding="utf-8-sig", newline="") as handle:
        return [{k: (v or "").strip() for k, v in row.items() if k} for row in csv.DictReader(handle)]


def load_reference(path: Path) -> list[dict[str, object]]:
    refs = []
    for row in _read(path):
        ids, keys = _split(row.get("Record IDs", "")), _split(row.get("Keywords", ""))
        if not ids and not keys:
            raise ValueError(f"{row.get('Ref ID') or '?'}: 需要 Record IDs 或 Keywords 至少一列")
        refs.append({"id": row.get("Ref ID", ""), "title": row.get("Title", ""),
                     "ids": ids, "keys": [k.lower() for k in keys]})
    if not refs:
        raise ValueError("参考清单为空")
    return refs


def matches(ref: dict[str, object], row: dict[str, str]) -> bool:
    if ref["ids"] and not set(ref["ids"]) & set(_split(row.get("Record IDs", ""))):
        return False
    if ref["keys"]:
        text = " ".join(row.get(c, "") for c in TEXT_COLUMNS).lower()
        if not any(k in text for k in ref["keys"]):
            return False
    return True


def evaluate(refs: list[dict[str, object]], findings: list[dict[str, str]]) -> dict[str, object]:
    ledger = [r for r in findings if r.get("Status", "").lower() in LEDGER_STATUS]
    hit_refs, explained = {}, set()
    for ref in refs:
        got = [r.get("Finding ID", "") for r in ledger if matches(ref, r)]
        if got:
            hit_refs[ref["id"]] = got
            explained.update(got)
    missed = [r for r in refs if r["id"] not in hit_refs]
    unexplained = [r.get("Finding ID", "") for r in ledger if r.get("Finding ID", "") not in explained]
    return {
        "reference_total": len(refs),
        "reference_hit": len(hit_refs),
        "recall": len(hit_refs) / len(refs),
        "ledger_total": len(ledger),
        "ledger_explained": len(ledger) - len(unexplained),
        "precision_lower_bound": ((len(ledger) - len(unexplained)) / len(ledger)) if ledger else None,
        "missed": [{"id": r["id"], "title": r["title"]} for r in missed],
        "unexplained_ledger_rows": unexplained,
        "hits": hit_refs,
    }


def render(result: dict[str, object]) -> str:
    p = result["precision_lower_bound"]
    lines = [
        f"召回：{result['reference_hit']}/{result['reference_total']} = {result['recall']:.0%}",
        "精确度下限：" + (f"{result['ledger_explained']}/{result['ledger_total']} = {p:.0%}" if p is not None else "台账无 finding/candidate 行")
        + "（工程师清单不完整，未解释的行不等于误报）",
    ]
    if result["missed"]:
        lines.append("漏掉的参考条目：")
        lines += [f"  - {m['id']} {m['title']}" for m in result["missed"]]
    if result["unexplained_ledger_rows"]:
        lines.append("未被参考解释的台账行（待工程师确认是真发现还是噪声）：" + ", ".join(result["unexplained_ledger_rows"]))
    return "\n".join(lines)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Finding 召回/精确度评估")
    parser.add_argument("--reference", type=Path, required=True, help="工程师确认的参考清单 CSV")
    parser.add_argument("--findings", type=Path, required=True, help="台账 findings.csv")
    parser.add_argument("--json", action="store_true")
    args = parser.parse_args(argv)
    result = evaluate(load_reference(args.reference), _read(args.findings))
    text = json.dumps(result, ensure_ascii=False, indent=2) if args.json else render(result)
    try:
        print(text)
    except UnicodeEncodeError:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        print(text)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
