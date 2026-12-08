"""Shared presentation-only formatting for generated Excel reports.

No numeric values, formulas, identity, sheet names or reference coordinates change.
Keep evidence accessible; grouping is expanded by default.
"""
from copy import copy
import math
import re
import unicodedata
import warnings

from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.cell.cell import MergedCell

NAVY="203A58"
TEXT="243447"
MUTED="516477"
LINE="E0E7EF"
STRIPE="F3F7FB"
WHITE="FFFFFF"
TEAL="D9EEE9"
FONT="微软雅黑"
MAX_HEIGHT=409
EDGE=Side(style="thin",color=LINE)
BORDER=Border(bottom=EDGE)
TAB={"0-Scope":"74869B","A-Mech":"315F8D","B-Material":"287C79",
     "C-Cost":"79643F","D-Process":"48658A","E-Conclusion":"315F8D",
     "F-Requests":"74869B","4-Summary":"287C79"}
BENCH_WIDTHS={
    "A-Mech":[32,45,32,32,44],
    "B-Material":[32,45,32,32,44],
    "C-Cost":[32,45,32,32,44],
    "D-Process":[10,29,28,40,31,37,25],
    "0-Scope":[31,36,36,36,42],
    "E-Conclusion":[112],
    "F-Requests":[9,30,55,44],
}

def fill(color):
    return PatternFill("solid",fgColor=color)

def rgb(cell):
    f=cell.fill
    return f.fgColor.rgb[-6:] if f.patternType=="solid" and f.fgColor.type=="rgb" else None

def header(cell):
    return rgb(cell) in {"305496",NAVY}

def display_width(text):
    return sum(2 if unicodedata.east_asian_width(c) in ("W","F") else 1 for c in str(text))

def wrap_lines(value,width,points=11):
    """Conservative visual estimate including native line breaks and CJK.
    Reserve extra space for font metrics, cell padding and long unbroken tokens.
    """
    usable=max(4,(width-2)*10.0/points*.92)
    lines=0
    for segment in str(value or "").splitlines() or [""]:
        count=1
        used=0
        for token in re.findall(r"[\u3400-\u9fff\u3000-\u303f\uff00-\uffef]|[^\s\u3400-\u9fff\u3000-\u303f\uff00-\uffef]+|\s+",segment):
            length=display_width(token)
            if length>usable:
                if used:count+=1;used=0
                count+=max(0,math.ceil(length/usable)-1)
                used=length%usable or usable
            elif used and used+length>usable:
                count+=1;used=length
            else:used+=length
        lines+=count
    return max(1,lines)

def _base_sheet(ws,tab=None,zoom=90):
    ws.sheet_view.showGridLines=False
    ws.sheet_view.zoomScale=zoom
    ws.sheet_view.zoomScaleNormal=100
    ws.sheet_properties.outlinePr.summaryRight=False
    ws.sheet_properties.pageSetUpPr.fitToPage=True
    ws.page_setup.orientation="landscape"
    ws.page_setup.fitToWidth=1
    ws.page_setup.fitToHeight=0
    if tab:ws.sheet_properties.tabColor=tab

def _dimensions(ws,widths):
    for i,width in enumerate(widths,1):
        ws.column_dimensions[get_column_letter(i)].width=width

def _group(ws,letters):
    # Keep each column's existing width; openpyxl group() would replace them.
    for letter in letters:
        ws.column_dimensions[letter].outlineLevel=1
        ws.column_dimensions[letter].hidden=False

def _style_rows(ws,*,accent_columns=None,summary=False,merge_notes=False):
    merged={}
    for rg in ws.merged_cells.ranges:
        merged[(rg.min_row,rg.min_col)]=rg.max_col
    widths={i:ws.column_dimensions[get_column_letter(i)].width for i in range(1,ws.max_column+1)}
    overflow=[]
    for row in ws.iter_rows():
        live=[c for c in row if not isinstance(c,MergedCell) and c.value is not None]
        if not live:continue
        r=live[0].row
        is_header=any(header(c) for c in live)
        heading=not is_header and len(live)==1 and live[0].column==1 and (live[0].font.sz or 0)>=11 and live[0].font.bold
        # Only merge rows with one text value. Never merge over other values/formulas.
        if merge_notes and not is_header and len(live)==1 and live[0].column==1 and live[0].data_type!="f" and isinstance(live[0].value,str):
            end=min(ws.max_column,5 if summary else 8)
            if end>1 and (r,1) not in merged:
                ws.merge_cells(start_row=r,start_column=1,end_row=r,end_column=end)
                merged[(r,1)]=end
        max_lines=1
        max_points=11
        for c in live:
            old_font=copy(c.font)
            points=14 if heading and r==1 else 12 if heading else 11
            max_points=max(max_points,points)
            if is_header:
                c.fill=fill(NAVY)
                c.font=Font(name=FONT,size=11,bold=True,color=WHITE)
                c.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True)
            elif heading:
                c.font=Font(name=FONT,size=points,bold=True,color=NAVY)
                c.fill=fill(STRIPE)
                c.alignment=Alignment(vertical="center",wrap_text=True)
            else:
                # Preserve bold/italic and the existing red warning text.
                color=TEXT
                if old_font.color and old_font.color.type=="rgb" and old_font.color.rgb[-6:] in ("C00000","FF0000"):
                    color="9C322F"
                elif old_font.italic:color=MUTED
                c.font=Font(name=FONT,size=points,bold=bool(old_font.bold),italic=bool(old_font.italic),color=color)
                numeric=(isinstance(c.value,(int,float)) and not isinstance(c.value,bool)) or (c.data_type=="f" and c.number_format!="General")
                c.alignment=Alignment(horizontal="right" if numeric else "left",vertical="top",wrap_text=not numeric)
                if c.data_type=="f" and not numeric and summary:
                    max_lines=max(max_lines,2)
                existing=rgb(c)
                # Dense BOM and process sheets use subtle stripes. Existing status fills
                # stay on the explicitly identified status/method cells (and value cells).
                if accent_columns is not None and c.column not in accent_columns:
                    c.fill=fill(STRIPE if r%2==0 else WHITE)
                elif not existing:
                    c.fill=fill(STRIPE if r%2==0 else WHITE)
                if summary and c.column==2 and bool(old_font.bold):
                    c.fill=fill(TEAL)
                c.border=BORDER
            end=merged.get((r,c.column),c.column)
            width=sum(widths.get(i,13) for i in range(c.column,end+1))
            # Formula text is not the displayed value. Do not size rows by the formula.
            if c.data_type!="f":
                max_lines=max(max_lines,wrap_lines(c.value,width,points))
        h=max(30 if is_header else 34 if heading else 23, max_lines*(max_points+5)+9)
        if h>MAX_HEIGHT:overflow.append(r)
        ws.row_dimensions[r].height=min(MAX_HEIGHT,h)
    if overflow:
        warnings.warn(f"{ws.title}: rows {', '.join(map(str,overflow[:15]))} exceed Excel's row-height limit; full text retained, inspect formula bar or Markdown source.",stacklevel=2)

def format_benchmark(ws,kind,table_ranges):
    widths=BENCH_WIDTHS.get(kind)
    if widths:
        _dimensions(ws,[widths[i] if i<len(widths) else 28 for i in range(ws.max_column)])
    _base_sheet(ws,TAB.get(kind),85 if kind in ("A-Mech","B-Material","C-Cost","D-Process") else 95)
    if kind in ("A-Mech","B-Material","C-Cost","D-Process") and len(table_ranges)==1:
        top,bottom,last_col=table_ranges[0]
        ws.freeze_panes=f"B{top+1}"
        if bottom>top:
            ws.auto_filter.ref=f"A{top}:{get_column_letter(last_col)}{bottom}"
        ws.print_title_rows=f"{top}:{top}"
    else:ws.freeze_panes="A2"
    _style_rows(ws)

def format_should_cost(wb,*,bom_last,process_last):
    """Format the seven existing sheets, leaving all calculation cells unchanged."""
    for ws in wb.worksheets:
        _base_sheet(ws,TAB.get(ws.title,"506A85"),90)
        if ws.title=="2-BOM":
            _dimensions(ws,[21,18,32,12,9,14,11,15,11,14,17,28,16,14,14,13,60,29,22,14,14,19,15,14,17,34,15,15,14,16,19,20,20,20,14])
            for a,b in ((11,12),(17,23),(26,26),(29,35)):
                _group(ws,[get_column_letter(i) for i in range(a,b+1)])
            ws.auto_filter.ref=f"A4:{get_column_letter(ws.max_column)}{bom_last}"
            ws.freeze_panes="D5"
            ws.print_title_rows="4:4"
            _style_rows(ws,accent_columns={4,16,19,24,29,31},merge_notes=True)
        elif ws.title=="3-ProcessCost":
            _dimensions(ws,[13,19,28,12,13,13,13,20,15,28,14,13,16,18,14,15,17,14,15,18,15,17,17,17,16,21,45])
            _group(ws,[get_column_letter(i) for i in range(17,22)])
            if process_last>=5:
                ws.auto_filter.ref=f"A4:{get_column_letter(ws.max_column)}{process_last}"
            ws.freeze_panes="C5"
            ws.print_title_rows="4:4"
            _style_rows(ws,accent_columns={15,16,17,18,19,20},merge_notes=True)
        elif ws.title=="4-Summary":
            _dimensions(ws,[37,34,58,19,54])
            ws.freeze_panes="A3"
            _style_rows(ws,summary=True,merge_notes=True)
        else:
            _style_rows(ws,merge_notes=True)
    if "4-Summary" in wb.sheetnames:
        wb.active=wb.sheetnames.index("4-Summary")
