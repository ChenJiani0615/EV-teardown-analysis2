#!/usr/bin/env python3
"""四表 Markdown → xlsx 导出的回归测试（仅标准库 + openpyxl）。

**为什么需要这个文件**：`tools/export_report.py` 有两条调用 `write_xlsx()` 的分支
（`--append-to` 追加 / 独立导出）。`--alias-names` 和 `--sheet-prefix` 一开始只接到
了追加分支，独立导出分支少传这两个参数——**没有报错、脚本照常打印"已写入"**，
只是表名退回中文长标题（`A. 机械结构分析表`），被 Excel 31 字符限制从汉字中间截断。

这与"给函数传空 dict 让 60 行规则变死代码"是同一类失效：可选参数的默认值 =
静默关闭功能。所以本文件不测 `write_xlsx()` 函数本身（它一直是对的），
而是**从 CLI 入口跑两条分支**，断言参数真的生效为可观测特征。

| 断言 | 来源故障 |
|---|---|
| 独立导出 + `--alias-names` 得到 `A-Mech` 而不是中文标题 | 参数在独立分支被丢弃 |
| 独立导出 + `--sheet-prefix` 前缀真的出现在表名里 | 同上 |
| 追加导出不改动已有页签、不覆盖同名表 | 追加模式丢数据 |
| 页签数 = Markdown 二级标题数 | 章节切分丢表 |
| 四表必备页签齐全（A/B/C/D） | 某节解析失败后静默少一表 |

运行：`py -3 tests/test_export_report.py`
"""
from __future__ import annotations

import subprocess
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
EXPORT = ROOT / "tools" / "export_report.py"

FAILS: list[str] = []


def ck(name: str, ok: bool, detail: str = "") -> None:
    print(("  ok   " if ok else "  FAIL ") + name + (f"  ← {detail}" if not ok and detail else ""))
    if not ok:
        FAILS.append(name)


SAMPLE_MD = """# 演示总成 拆解对标分析

## 0. 对象、证据范围与关键不确定项

**对象**：演示件。

## A. 机械结构分析表

| 题目／一句话解释 | 可比方案／比较基准 | 相对优点 | 相对缺点 | 由此得到的启发 |
|---|---|---|---|---|
| **M01 Demo** | 路线｜范围｜〔模型先验，未核验〕 | 优点 | 缺点 | 启发 |

## B. 材料应用分析表

| 题目／一句话解释 | 可比方案／比较基准 | 相对优点 | 相对缺点 | 由此得到的启发 |
|---|---|---|---|---|
| **MAT01 Demo** | 路线｜范围｜〔模型先验，未核验〕 | 优点 | 缺点 | 启发 |

## C. 成本构成分析表

> 无逐件报价，不写金额。

| 题目／一句话解释 | 可比方案／比较基准 | 相对优点 | 相对缺点 | 由此得到的启发 |
|---|---|---|---|---|
| **C01 Demo** | 路线｜范围｜〔模型先验，未核验〕 | 优点 | 缺点 | 启发 |

## D. 总装工艺流程表

| 步骤 | 对象／部件 | 工艺或操作 | 先决条件及顺序依据 | 关键控制点 | 潜在缺陷及检查方式 | 证据状态 |
|---|---|---|---|---|---|---|
| D01 | 上盖 | 拧紧 | 前置：无（起始步骤）；候选路线 | 扭矩待验证 | 松脱 → 扭矩抽检 | 〔模型先验〕 |

## 结论

- 演示结论。
"""


def run(args: list[str]) -> subprocess.CompletedProcess:
    return subprocess.run([sys.executable, str(EXPORT), *args],
                          capture_output=True, text=True, encoding="utf-8", errors="replace")


def names(path: Path) -> list[str]:
    from openpyxl import load_workbook
    wb = load_workbook(path)
    try:
        return list(wb.sheetnames)
    finally:
        wb.close()


def main() -> int:
    from openpyxl import Workbook

    (ROOT/"reports"/"_drafts").mkdir(exist_ok=True)
    tmp = Path(tempfile.mkdtemp(prefix="exportrep_", dir=ROOT/"reports"/"_drafts"))
    md = tmp / "bench.md"
    md.write_text(SAMPLE_MD, encoding="utf-8")

    # 1) 独立导出：中文标题（对照）
    plain = tmp / "plain.xlsx"
    r = run([str(md), "--xlsx", str(plain)])
    got = names(plain) if plain.exists() else []
    ck("独立导出成功", r.returncode == 0 and plain.exists(), r.stdout + r.stderr)
    ck("无 --alias-names 时用中文标题", any("机械" in n for n in got), str(got))

    # 2) 独立导出 + 短表名：这正是曾经被静默丢弃的参数
    alias = tmp / "alias.xlsx"
    r = run([str(md), "--xlsx", str(alias), "--alias-names"])
    got = names(alias) if alias.exists() else []
    ck("独立导出接上 --alias-names", "A-Mech" in got, str(got))
    ck("四表短名齐全", all(x in got for x in ("A-Mech", "B-Material", "C-Cost", "D-Process")), str(got))
    ck("结论与补充需求有短名", "E-Conclusion" in got, str(got))
    ck("页签数 = Markdown 二级标题数（6）", len(got) == 6, str(got))

    # 3) 独立导出 + 前缀
    pref = tmp / "pref.xlsx"
    r = run([str(md), "--xlsx", str(pref), "--alias-names", "--sheet-prefix", "8-Bench-"])
    got = names(pref) if pref.exists() else []
    ck("独立导出接上 --sheet-prefix", got and all(n.startswith("8-Bench-") for n in got), str(got))
    ck("前缀后表名 <= 31 字符", all(len(n) <= 31 for n in got), str(got))

    # 4) 追加导出：不动已有表，不覆盖同名
    book = tmp / "combo.xlsx"
    wb = Workbook()
    wb.active.title = "1-Assumptions"
    wb.create_sheet("A-Mech")          # 故意同名，验证不覆盖而是加序号
    wb.save(book)
    wb.close()
    r = run([str(md), "--append-to", str(book), "--alias-names", "--sheet-prefix", "8-Bench-"])
    got = names(book) if book.exists() else []
    ck("追加导出成功", r.returncode == 0, r.stdout + r.stderr)
    ck("追加不删除已有页签", "1-Assumptions" in got and "A-Mech" in got, str(got))
    ck("追加不覆盖同名表", "8-Bench-A-Mech" in got, str(got))
    ck("追加后页签数 = 2 + 6", len(got) == 8, str(got))

    if FAILS:
        print(f"\n失败 {len(FAILS)} 项：" + "、".join(FAILS))
        return 1
    print("\n全部通过（独立导出与追加导出两条分支的表名参数均生效）。")
    return 0


if __name__ == "__main__":
    sys.exit(main())
