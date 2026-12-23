#!/usr/bin/env python3
"""把 Markdown 报告导出为 Excel（默认）；需要时再额外导出 Word。

只支持本 skill 产出用到的子集：标题、段落、引用块、有序/无序列表、管道表格、
行内 **粗体** 与 `代码`。不追求通用 Markdown 兼容。

正式导出需 --active-skill、--discovery、--photo-root（无图仅 --limited-no-photo）。
仅 reports/_drafts/ 内允许不经检查的格式预览。

依赖: openpyxl（必需）、python-docx（仅 --docx 时）
"""

from __future__ import annotations

import argparse
import math
import os
import shutil
import subprocess
import sys
import tempfile
from report_paths import REPORTS
import re
from pathlib import Path
from report_paths import report_path, preserve_report_source, require_new_output, save_workbook_atomic
from workbook_style import format_benchmark
from workbook_identity import collect_identity, workbook_identity, FIELDS

try:
    from docx import Document
    from docx.enum.section import WD_ORIENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt, RGBColor
except ImportError:
    Document = None
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------- 解析

LIST_RE = re.compile(r"^([-*]|\d+\.)\s+")
SEP_CELL_RE = re.compile(r"^:?-{2,}:?$")


def parse_blocks(text: str) -> list[tuple]:
    lines = text.splitlines()
    blocks: list[tuple] = []
    i = 0
    while i < len(lines):
        stripped = lines[i].strip()
        if not stripped:
            i += 1
            continue

        if stripped.startswith("#"):
            level = len(stripped) - len(stripped.lstrip("#"))
            blocks.append(("h", level, stripped[level:].strip()))
            i += 1
            continue

        if stripped.startswith("|"):
            rows: list[list[str]] = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                cells = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                if not all(SEP_CELL_RE.match(c) or not c for c in cells):
                    rows.append(cells)
                i += 1
            if rows:
                width = max(len(r) for r in rows)
                rows = [r + [""] * (width - len(r)) for r in rows]
                blocks.append(("table", rows))
            continue

        if stripped.startswith(">"):
            buf = []
            while i < len(lines) and lines[i].strip().startswith(">"):
                buf.append(lines[i].strip().lstrip(">").strip())
                i += 1
            blocks.append(("quote", " ".join(b for b in buf if b)))
            continue

        if LIST_RE.match(stripped):
            items, ordered = [], bool(re.match(r"^\d+\.", stripped))
            while i < len(lines) and LIST_RE.match(lines[i].strip()):
                items.append(LIST_RE.sub("", lines[i].strip()))
                i += 1
            blocks.append(("list", items, ordered))
            continue

        buf = []
        while i < len(lines):
            cur = lines[i].strip()
            if not cur or cur.startswith(("#", "|", ">")) or LIST_RE.match(cur):
                break
            buf.append(cur)
            i += 1
        blocks.append(("p", " ".join(buf)))
    return blocks


def plain(text: str) -> str:
    text = text.replace("<br>", " / ")
    text = re.sub(r"\*\*(.+?)\*\*", r"\1", text)
    return text.replace("`", "")


def excel_text(text: str) -> str:
    # Preserve authored line breaks in table cells instead of replacing them with slashes.
    return plain(re.sub(r'<br\s*/?>', '\n', text, flags=re.I))


def add_runs(paragraph, text: str, size: float | None = None, bold: bool = False,
             color: tuple[int, int, int] | None = None) -> None:
    for part in re.split(r"(\*\*.+?\*\*)", text):
        if not part:
            continue
        is_bold = bold
        if part.startswith("**") and part.endswith("**") and len(part) > 4:
            part, is_bold = part[2:-2], True
        run = paragraph.add_run(part.replace("`", ""))
        run.bold = is_bold
        if size:
            run.font.size = Pt(size)
        if color:
            run.font.color.rgb = RGBColor(*color)
        run.font.name = "微软雅黑"
        run._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), "微软雅黑")


# ---------------------------------------------------------------- Excel

COL_WIDTHS = {
    2: [12, 60],
    3: [26, 34, 44],
    4: [24, 34, 34, 44],
    5: [28, 46, 40, 40, 40],
    6: [16, 30, 26, 26, 26, 20],
    7: [7, 30, 26, 30, 26, 30, 22],
    8: [14, 22, 5, 9, 8, 16, 7, 28],
}
HEADER_FILL = PatternFill("solid", fgColor="305496")
TITLE_FONT = Font(name="微软雅黑", size=14, bold=True, color="1F3864")
SUB_FONT = Font(name="微软雅黑", size=11, bold=True, color="1F3864")
BODY_FONT = Font(name="微软雅黑", size=9)
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def disp_len(value: object) -> int:
    return sum(2 if ord(ch) > 127 else 1 for ch in str(value))


def est_lines(text: object, width: float) -> int:
    if text is None or str(text) == "":
        return 1
    return sum(max(1, math.ceil(disp_len(seg) / max(4.0, width * 1.0)))
               for seg in str(text).split("\n"))


def safe_title(name: str) -> str:
    cleaned = re.sub(r"[\[\]:*?/\\]", "", name)
    cleaned = re.sub(r"\s+", " ", cleaned).strip() or "Sheet"
    return cleaned[:31]


# benchmark 报告的二节标题 → 短的 ASCII 表名（中文标题被 31 字符截断会切在字中间，
# 且中文表名在跨机/跨工具传递时容易出现编码问题）
BENCH_SHEET_ALIAS = {
    "0.": "0-Scope",
    "0bis": "0b-Architecture",
    "0ter": "0c-FastenerRev",
    "A.": "A-Mech",
    "B.": "B-Material",
    "C.": "C-Cost",
    "D.": "D-Process",
    "结论": "E-Conclusion",
    "补充需求": "F-Requests",
}


def alias_sheet_name(heading: str) -> str:
    """把 benchmark 的中文章节名映射成短 ASCII 表名；无匹配则原样清洗。"""
    for key, alias in BENCH_SHEET_ALIAS.items():
        if heading.startswith(key):
            return alias
    return safe_title(heading)


def write_xlsx(blocks: list[tuple], path: Path, *, append_to: Path | None = None,
               prefix: str = "", alias_names: bool = False) -> None:
    """Markdown → Excel.

    append_to  : 把本文件切出的表**追加**到已有工作簿（用于"should-cost 7 表 + benchmark
                 四表"合成一个交付件），已存在的同名表不覆盖，改为追加序号后缀。
    prefix     : 给每张表名加前缀，便于把 benchmark 表排在 7 表之后（如 `8-Bench-`）。
    alias_names: 用 BENCH_SHEET_ALIAS 把中文长标题换成短 ASCII 表名。
    """
    exists = append_to is not None and append_to.exists()
    if exists:
        from openpyxl import load_workbook
        wb = load_workbook(append_to)
        path = append_to
    else:
        wb = Workbook()
        wb.remove(wb.active)

    # 按二级标题切分；文档开头的标题并入第一节，避免留一个只有标题的空表
    sections: list[tuple[str, list[tuple]]] = []
    pending: list[tuple] = []
    for block in blocks:
        if block[0] == "h" and block[1] == 2:
            sections.append((safe_title(block[2]), [block]))
        elif sections:
            sections[-1][1].append(block)
        else:
            pending.append(block)
    if not sections:
        sections = [("总览", pending)]
    else:
        sections[0][1][:0] = pending

    # Collect scope identity before adding any sheet. Existing core properties and
    # scope cells must agree; do not overwrite an unrelated workbook's metadata.
    scope_rows = []
    for name,sheet_blocks in sections:
        if alias_sheet_name(name) != "0-Scope":
            continue
        for block in sheet_blocks:
            if block[0] in ("p","quote"):
                scope_rows.append([plain(block[1])])
            elif block[0]=="table":
                scope_rows.extend([[plain(c) for c in row] for row in block[1]])
            elif block[0]=="list":
                scope_rows.extend([[plain(item)] for item in block[1]])
    existing=workbook_identity(wb)
    incoming=collect_identity(scope_rows)
    if exists and "2-BOM" in wb.sheetnames:
        if not all(existing.get(k) and incoming.get(k) for k in ("product_id","scope_id")):
            wb.close()
            raise ValueError("Append to Should-Cost requires explicit Product ID and Scope ID on both inputs")
    identity=collect_identity(scope_rows,existing)
    for _,key,prop in FIELDS:
        if key in identity:
            setattr(wb.properties,prop,identity[key])
    used: set[str] = set(wb.sheetnames) if exists else set()
    for name, sheet_blocks in sections:
        base = alias_sheet_name(name) if alias_names else name
        title = safe_title(prefix + base)
        suffix = 2
        while title in used:
            title = safe_title(f"{prefix}{base}-{suffix}")
            suffix += 1
        used.add(title)

        ws = wb.create_sheet(title)
        ws.sheet_view.showGridLines = False
        # 列数 = 本表内最宽表格的列数（无表格的表按 1 列，避免给无表格的结论表
        # 多画出死列；也避免 8 列质量表被当 5 列塞进等宽兜底）。
        col_count = max((len(block[1][0]) for block in sheet_blocks
                         if block[0] == "table"), default=1)
        widths = COL_WIDTHS.get(col_count, [28] * col_count)
        for idx, width in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(idx)].width = width

        row = 1
        table_ranges = []
        for block in sheet_blocks:
            kind = block[0]
            if kind == "h":
                level, text = block[1], plain(block[2])
                cell = ws.cell(row=row, column=1, value=text)
                cell.font = TITLE_FONT if level <= 2 else SUB_FONT
                cell.alignment = Alignment(vertical="center")
                ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=col_count)
                ws.row_dimensions[row].height = 26 if level <= 2 else 20
                row += 2
            elif kind in ("p", "quote"):
                text = plain(block[1])
                cell = ws.cell(row=row, column=1, value=text)
                cell.font = Font(name="微软雅黑", size=9, italic=(kind == "quote"),
                                 color="595959" if kind == "quote" else "000000")
                cell.alignment = Alignment(wrap_text=True, vertical="top")
                ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=col_count)
                ws.row_dimensions[row].height = min(409, max(15, est_lines(text, sum(widths)) * 13 + 4))
                row += 1
            elif kind == "list":
                items, ordered = block[1], block[2]
                for n, item in enumerate(items, start=1):
                    bullet = f"{n}. " if ordered else "• "
                    cell = ws.cell(row=row, column=1, value=bullet + plain(item))
                    cell.font = BODY_FONT
                    cell.alignment = Alignment(wrap_text=True, vertical="top", indent=1)
                    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=col_count)
                    ws.row_dimensions[row].height = min(
                        409, max(15, est_lines(item, sum(widths)) * 13 + 4)
                    )
                    row += 1
                row += 1
            elif kind == "table":
                rows = block[1]
                table_ranges.append((row, row+len(rows)-1, len(rows[0])))
                for r_idx, cells in enumerate(rows):
                    is_header = r_idx == 0
                    for c_idx, value in enumerate(cells):
                        cell = ws.cell(row=row, column=c_idx + 1, value=excel_text(value))
                        cell.border = BORDER
                        cell.alignment = Alignment(wrap_text=True, vertical="top" if not is_header else "center")
                        if is_header:
                            cell.font = Font(name="微软雅黑", size=9, bold=True, color="FFFFFF")
                            cell.fill = HEADER_FILL
                        else:
                            cell.font = BODY_FONT
                    ws.row_dimensions[row].height = min(
                        409,
                        max(18, max(est_lines(c, w) for c, w in zip(cells, widths)) * 13 + 6),
                    )
                    row += 1
                row += 1

        ws.freeze_panes = "A2"
        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        format_benchmark(ws,alias_sheet_name(name),table_ranges)

    save_workbook_atomic(wb, path)


# ---------------------------------------------------------------- Word

DOC_COL_WIDTHS = {
    2: [6.0, 20.0],
    3: [5.0, 9.0, 12.5],
    4: [4.2, 7.2, 7.0, 8.3],
    5: [4.8, 6.4, 5.1, 5.1, 5.2],
    6: [3.2, 6.0, 5.2, 5.2, 5.2, 3.0],
    7: [1.3, 4.6, 4.0, 4.4, 3.8, 4.4, 3.0],
    8: [3.0, 4.4, 1.4, 2.0, 1.6, 3.2, 1.4, 5.0],
}


def no_split(row) -> None:
    """禁止行跨页断开：否则一行会从页底开始、被切成两页。"""
    tr_pr = row._tr.get_or_add_trPr()
    el = OxmlElement("w:cantSplit")
    el.set(qn("w:val"), "true")
    tr_pr.append(el)


def set_cell_bg(cell, hex_color: str) -> None:
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:fill"), hex_color)
    cell._tc.get_or_add_tcPr().append(shd)


def mark_header_row(row) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    el = OxmlElement("w:tblHeader")
    el.set(qn("w:val"), "true")
    tr_pr.append(el)


def write_docx(blocks: list[tuple], path: Path, footer_text: str) -> None:
    if Document is None:
        raise RuntimeError("Word export requires python-docx; Excel export does not")
    doc = Document()
    section = doc.sections[0]
    section.orientation = WD_ORIENT.LANDSCAPE
    section.page_width, section.page_height = Cm(29.7), Cm(21)
    for attr in ("top_margin", "bottom_margin"):
        setattr(section, attr, Cm(1.8))
    section.left_margin = section.right_margin = Cm(1.5)

    normal = doc.styles["Normal"]
    normal.font.name = "微软雅黑"
    normal.font.size = Pt(10)
    normal.element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), "微软雅黑")

    footer = section.footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_runs(footer, footer_text, size=8, color=(0x80, 0x80, 0x80))
    add_runs(footer, "　　p.", size=8, color=(0x80, 0x80, 0x80))
    run = footer.add_run()
    for tag, attr in (("w:fldChar", "begin"), ("w:instrText", None), ("w:fldChar", "end")):
        el = OxmlElement(tag)
        if attr:
            el.set(qn("w:fldCharType"), attr)
        else:
            el.set(qn("xml:space"), "preserve")
            el.text = " PAGE "
        run._r.append(el)
    run.font.size = Pt(8)

    table_index = 0
    for block in blocks:
        kind = block[0]
        if kind == "h":
            level, text = block[1], plain(block[2])
            if level == 1:
                para = doc.add_paragraph()
                add_runs(para, text, size=18, bold=True, color=(0x1F, 0x38, 0x64))
            else:
                para = doc.add_paragraph()
                add_runs(para, text, size=13 if level == 2 else 11, bold=True,
                         color=(0x1F, 0x38, 0x64))
                para.paragraph_format.space_before = Pt(10 if level == 2 else 6)
        elif kind == "p":
            para = doc.add_paragraph()
            add_runs(para, block[1], size=10)
            para.paragraph_format.space_after = Pt(4)
        elif kind == "quote":
            para = doc.add_paragraph()
            para.paragraph_format.left_indent = Cm(0.6)
            add_runs(para, block[1], size=9, color=(0x59, 0x59, 0x59))
        elif kind == "list":
            items, ordered = block[1], block[2]
            for n, item in enumerate(items, start=1):
                para = doc.add_paragraph()
                para.paragraph_format.left_indent = Cm(0.6)
                para.paragraph_format.space_after = Pt(2)
                add_runs(para, (f"{n}. " if ordered else "• ") + item, size=10)
        elif kind == "table":
            rows = block[1]
            cols = len(rows[0])
            table_index += 1
            table = doc.add_table(rows=1, cols=cols)
            table.style = "Table Grid"
            table.autofit = False
            layout = OxmlElement("w:tblLayout")
            layout.set(qn("w:type"), "fixed")
            table._tbl.tblPr.append(layout)
            widths = DOC_COL_WIDTHS.get(cols, [26.5 / cols] * cols)

            header = table.rows[0]
            mark_header_row(header)
            no_split(header)
            for idx, value in enumerate(rows[0]):
                cell = header.cells[idx]
                cell.width = Cm(widths[idx])
                set_cell_bg(cell, "305496")
                para = cell.paragraphs[0]
                para.paragraph_format.space_after = Pt(0)
                add_runs(para, value, size=8.5, bold=True, color=(0xFF, 0xFF, 0xFF))

            for cells in rows[1:]:
                row = table.add_row()
                no_split(row)
                for idx, value in enumerate(cells):
                    cell = row.cells[idx]
                    cell.width = Cm(widths[idx])
                    para = cell.paragraphs[0]
                    para.paragraph_format.space_after = Pt(0)
                    add_runs(para, value, size=8.5)

            doc.add_paragraph().paragraph_format.space_after = Pt(2)

    doc.save(path)


# ---------------------------------------------------------------- CLI

def main() -> int:
    parser = argparse.ArgumentParser(description="Markdown 报告 → Excel（默认）/ Word（可选）")
    parser.add_argument("src", type=Path, help="Markdown 报告路径")
    parser.add_argument("--xlsx", type=Path, default=None, help="Excel 输出路径，缺省同名")
    parser.add_argument(
        "--append-to", type=Path, default=None,
        help="把表追加进已有工作簿（例如 should-cost 7 表 + benchmark 四表合成一个文件）",
    )
    parser.add_argument(
        "--sheet-prefix", default="",
        help="给每张表名加前缀，便于排在已有表之后，例如 '8-Bench-'",
    )
    parser.add_argument(
        "--alias-names", action="store_true",
        help="用短 ASCII 表名（benchmark 四表：0-Scope/A-Mech/B-Material/C-Cost/D-Process…）",
    )
    parser.add_argument(
        "--docx", type=Path, nargs="?", const=Path("__auto__"), default=None,
        help="额外导出 Word；不带值时用同名 .docx",
    )
    parser.add_argument("--footer", default="ME 团队内部资料 · 拆解对标分析", help="Word 页脚文字")
    parser.add_argument("--overwrite", action="store_true", help="明确更新同一任务的既有独立输出")
    parser.add_argument("--discovery", type=Path)
    parser.add_argument("--active-skill", type=Path)
    parser.add_argument("--photo-root", type=Path)
    parser.add_argument("--limited-no-photo", action="store_true")
    parser.add_argument("--ref-sample", type=Path)
    parser.add_argument("--should-cost", type=Path)
    args = parser.parse_args()

    if not args.src.exists():
        raise SystemExit(f"找不到文件：{args.src}")

    # All formal CLI outputs are stored in repository reports/; keep original input unchanged.
    if args.append_to is not None:
        original = args.append_to.resolve()
        args.append_to = report_path(args.append_to)
        if original != args.append_to:
            raise SystemExit("--append-to must reference the actual existing workbook inside reports/; no basename redirection")
        if not args.append_to.exists():
            raise SystemExit(f"--append-to target missing: {args.append_to}")
    else:
        args.xlsx = require_new_output(report_path(args.xlsx or args.src.with_suffix(".xlsx")), args.overwrite)
    # Keep the source beside the selected output; never replace a different source silently.
    source_target = (args.append_to or args.xlsx).parent / args.src.name
    blocks = parse_blocks(args.src.read_text(encoding="utf-8"))
    if not blocks:
        raise SystemExit(f"{args.src} 没有解析出任何内容")
    dest = args.append_to or args.xlsx
    drafts = REPORTS.resolve() / "_drafts"
    draft = dest.is_relative_to(drafts)
    if draft:
        print("DRAFT ONLY: no formal acceptance in reports/_drafts")
    else:
        if not args.discovery or not args.active_skill or bool(args.photo_root) == args.limited_no_photo:
            parser.error("Formal export requires --active-skill --discovery and exactly one of "
                         "--photo-root or --limited-no-photo. Preview only in reports/_drafts/")
        scripts = REPORTS.parent / ".github/skills/ev-teardown-benchmark/scripts"
        checks = ["--discovery", str(args.discovery)]
        if args.photo_root:
            checks.extend(["--photo-root", str(args.photo_root)])
        for command in [
            ["verify_skill_version.py", "--repo-root", str(REPORTS.parent),
             "--active-skill", str(args.active_skill), "--json"],
            ["surface_scan.py", "discovery-check", *checks],
        ]:
            if subprocess.call([sys.executable, str(scripts / command[0]), *command[1:]]):
                raise SystemExit("Pre-export gate blocked. Original files unchanged.")
    if args.docx is not None:
        docx_path = source_target.with_suffix(".docx") if args.docx == Path("__auto__") else report_path(args.docx)
        if draft != docx_path.is_relative_to(drafts) or docx_path.suffix.lower() != ".docx":
            parser.error("Invalid Word target or mixed draft and formal outputs")
    if dest.suffix.lower() != ".xlsx" or dest == source_target:
        parser.error("A distinct XLSX target is required")
    # Never append directly to an existing cost workbook until all checks pass.
    with tempfile.TemporaryDirectory(dir=dest.parent, prefix=".review-") as temp:
        staged = Path(temp) / "check.xlsx"
        if args.append_to:
            shutil.copyfile(dest, staged)
        write_xlsx(blocks, staged, append_to=staged if args.append_to else None,
                   prefix=args.sheet_prefix, alias_names=args.alias_names)
        if not draft:
            import excel_delivery
            if args.append_to:
                excel_delivery.rebuild(staged)
            excel_delivery.check(staged)
            if args.should_cost:
                excel_delivery.check(args.should_cost)
            cmd = [sys.executable, str(scripts / "benchmark_basis_check.py"), str(staged),
                   "--engineering-contract", "--finding-contract", *checks]
            for name, value in [("--should-cost", args.should_cost), ("--ref-sample", args.ref_sample)]:
                if value:
                    cmd.extend([name, str(value)])
            if subprocess.call(cmd):
                raise SystemExit("Workbook gate blocked. Original files unchanged.")
        args.src = preserve_report_source(args.src, target=source_target, overwrite=args.overwrite)
        os.replace(staged, dest)
    print(f"已写入 {dest}")
    if args.append_to:
        return 0

    if args.docx is not None:
        docx_path = args.src.with_suffix(".docx") if args.docx == Path("__auto__") else args.docx
        write_docx(blocks, require_new_output(report_path(docx_path), args.overwrite), args.footer)
        print(f"已写入 {docx_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
