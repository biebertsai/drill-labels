from __future__ import annotations

import argparse
from collections import Counter
from copy import copy
from dataclasses import dataclass
from datetime import date, datetime
from email import policy
from email.parser import BytesParser
from html import escape
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from io import BytesIO
from math import fsum
from pathlib import Path
import os
import tempfile
import webbrowser
from zipfile import ZipFile

import xlrd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.worksheet.pagebreak import Break
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen.canvas import Canvas

VERSION = "0.3.2"
USAGE_NOTICE = "本程序为开源工具，旨在快速制作钻孔岩心牌及配套标签。程序完全在本机部署和运行，钻孔资料在本机处理。请遵守所在单位的数据管理及使用规定。计算结果可能存在误差，请在打印和制作岩心牌前阅读生成与核对报告，并结合原始资料人工复核最终结果。"
ROOT = Path(__file__).resolve().parent
LIMIT = 20 * 1024 * 1024
EPS = 1e-7
SHEETS = ("回次岩心", "钻孔岩性", "钻孔品位")
FONT = "宋体"
PDF_FONT = "LabelSong"


class InputError(ValueError):
    pass


@dataclass(frozen=True)
class Interval:
    key: str
    start: float
    end: float
    rock: str = ""
    core: float | None = None
    angle: object = None
    assay: object = None
    gold: object = None
    copper: object = None


def cell(row, i):
    return row[i] if i < len(row) else None


def number(value, label):
    try:
        result = round(float(value), 8)
        if not float("-inf") < result < float("inf"):
            raise ValueError()
        return result
    except (TypeError, ValueError, OverflowError):
        raise InputError(f"{label}不是有效数字") from None


def nullable(value, label):
    return None if value is None or value == "" else number(value, label)


def read_sheets(data, name):
    try:
        if Path(name).suffix.lower() == ".xls":
            book = xlrd.open_workbook(file_contents=data)
            return {n: list(book.sheet_by_name(n).get_rows()) for n in SHEETS}, True
        if Path(name).suffix.lower() == ".xlsx":
            # Bound decompression before parsing the workbook.
            with ZipFile(BytesIO(data)) as archive:
                if sum(i.file_size for i in archive.infolist()) > 100 * 1024 * 1024:
                    raise InputError("数据库解压后超过 100 MB")
            with BytesIO(data) as stream:
                book = load_workbook(stream, data_only=True, read_only=True)
                try:
                    return {n: list(book[n].values) for n in SHEETS}, False
                finally:
                    book.close()
    except InputError:
        raise
    except Exception as exc:
        raise InputError("无法读取数据库。请检查文件和三个必需工作表。") from exc
    raise InputError("请上传 .xls 或 .xlsx 文件")


def parse(data, name):
    matrices, legacy = read_sheets(data, name)
    boreholes = set()
    output = []
    for sheet, rows in matrices.items():
        records = []
        for line, row in enumerate(rows[1:], 2):
            if legacy:
                row = [item.value for item in row]
            hole = str(cell(row, 0) or "").strip()
            if not hole:
                continue
            boreholes.add(hole)
            loc = f"{sheet}第 {line} 行"
            if sheet == SHEETS[0]:
                a, b = (number(cell(row, i), loc) for i in (1, 2))
                core = number(cell(row, 4), loc)
                rate = nullable(cell(row, 6), loc)
                if b <= a or core < 0 or core > b-a+EPS:
                    raise InputError(f"{loc}的回次长度或岩心长无效")
                if rate is not None and abs(rate/100-core/(b-a)) > .00011:
                    raise InputError(f"{loc}的采取率与实测岩心长不符")
                item = Interval(str(len(records)+1), a, b, core=core)
            elif sheet == SHEETS[1]:
                a, b = (number(cell(row, i), loc) for i in (3, 4))
                if records:
                    a = records[-1].end
                key = str(cell(row, 1) or "").strip().removesuffix(".0")
                rock = str(cell(row, 12) or cell(row, 2) or "").strip().lstrip("$")
                if not key or not rock:
                    raise InputError(f"{loc}缺少层号或岩性")
                item = Interval(key, a, b, rock)
            else:
                a, b = (number(cell(row, i), loc) for i in (2, 3))
                key = str(cell(row, 1) or "").strip()
                if not key:
                    raise InputError(f"{loc}缺少样号")
                item = Interval(key, a, b, str(cell(row, 11) or "").strip(),
                                nullable(cell(row, 4), loc), cell(row, 6),
                                cell(row, 7), cell(row, 8), cell(row, 9))
            if item.end <= item.start or item.start < 0:
                raise InputError(f"{loc}深度区间无效")
            records.append(item)
        if not records:
            raise InputError(f"「{sheet}」没有可用记录")
        output.append(records)
    if len(boreholes) != 1:
        raise InputError("三个工作表必须对应同一个钻孔")
    runs, layers, samples = output
    dup = {key for key, count in Counter(s.key.casefold() for s in samples).items() if count > 1}
    if dup:
        details = "；".join(f"{s.key} {s.start:.2f}–{s.end:.2f} m" for s in samples if s.key.casefold() in dup)
        raise InputError(f"重复样号，请先核对数据库：{details}")
    if len({layer.key for layer in layers}) != len(layers):
        raise InputError("分层记录有重复层号")
    for i, run in enumerate(runs):
        previous = runs[i-1].end if i else 0
        if abs(run.start-previous) > EPS:
            raise InputError(f"第 {run.key} 回次起深和上一回次止深不连续")
    if abs(layers[0].start-runs[0].start)>EPS or abs(layers[-1].end-runs[-1].end)>EPS:
        raise InputError("分层范围与回次范围不一致")
    previous = 0.0
    for sample in samples:
        if sample.start < previous-EPS or sample.end > runs[-1].end+EPS:
            raise InputError(f"样品 {sample.key} 重叠、顺序异常或超出回次范围")
        previous = sample.end
    return boreholes.pop(), runs, layers, samples


def calculate(runs, layers, samples):
    used = [0.0] * len(runs)
    layer_labels, sample_labels = [], []
    for layer in layers:
        parts = []
        for i, run in enumerate(runs):
            lo, hi = max(layer.start, run.start), min(layer.end, run.end)
            if hi-lo <= EPS:
                continue
            length = run.core-used[i] if abs(hi-run.end)<=EPS else (hi-lo)*run.core/(run.end-run.start)
            parts.append((i+1, length))
            used[i] += length
        if not parts:
            raise InputError(f"第 {layer.key} 层没有对应回次")
        layer_labels.append((layer, parts[0][0], parts[-1][0], parts[0][1], parts[-1][1], fsum(length for _, length in parts)))
    if any(abs(u-r.core)>EPS for u,r in zip(used,runs)):
        raise InputError("分层分配后的岩心长与实测回次合计不一致")
    for sample in samples:
        hits = [i+1 for i,r in enumerate(runs) if min(r.end,sample.end)-max(r.start,sample.start)>EPS]
        if not hits:
            raise InputError(f"样品 {sample.key} 没有对应回次")
        rock = sample.rock or next((l.rock for l in layers if l.start<=sample.start+EPS and l.end>sample.start+EPS), "")
        sample_labels.append((sample, hits[0], hits[-1], rock))
    return layer_labels, sample_labels


def safe(value):
    if isinstance(value, str) and value.startswith(("=", "+", "-", "@")):
        return "'" + value
    return value


def date_text(d):
    return f"{d.year}年{d.month}月{d.day}日"


def label_fields(hole, district, entry, layered, person, day):
    rec, first, last, *extra = entry
    rock = rec.rock if layered else extra[0]
    lines = [
        [("矿区名称", False), (district, True), ("孔号", False), (hole, True)],
        [("层号" if layered else "样品编号", False), (rec.key if layered else f"{hole}-{rec.key}", True)],
        [("岩矿石名称", False), (rock, True)],
    ]
    for i,(caption,run,depth) in enumerate((("起回次",first,rec.start),("止回次",last,rec.end))):
        row = [(caption, False), (str(run), True)]
        if layered:
            row += [("岩心长", False), (f"{extra[i]:.2f}", True), ("m", False)]
        row += [("孔深", False), (f"{depth:.2f}", True), ("m", False)]
        lines.append(row)
    lines.append([("编录" if layered else "采样", False),(person,False),("日期",False),(date_text(day),False)])
    return lines


def make_excel(path, hole, district, groups, people, days, runs):
    book = Workbook()
    book.remove(book.active)
    edge = Side(style="medium", color="000000")
    for n,(name, entries) in enumerate(zip(("分层签", "样品签"),groups)):
        sheet = book.create_sheet(name)
        layered = n == 0
        for col in range(1,27):
            sheet.column_dimensions[sheet.cell(1,col).column_letter].width = 3.5 if col % 9 else 1.6
        for i,entry in enumerate(entries):
            r,c = 1+i//3*9,1+i%3*9
            sheet.merge_cells(start_row=r,start_column=c,end_row=r,end_column=c+7)
            title=sheet.cell(r,c,"钻孔分层签" if layered else "钻孔岩矿心样品签")
            title.font=Font(name=FONT,size=10)
            title.alignment=Alignment(horizontal="center",vertical="center")
            for j,fields in enumerate(label_fields(hole, district,entry,layered,people[n],days[n])):
                rr=r+(1,2,3,5,6,7)[j]
                if j == 1:
                    slots=[(0,2),(2,6)]
                elif j == 2:
                    slots=[(0,3),(3,5)]
                elif j in (3,4) and layered:
                    slots=[(0,1),(1,1),(2,1),(3,1),(4,1),(5,1),(6,1),(7,1)]
                elif j in (3,4):
                    slots=[(0,2),(2,2),(4,1),(5,2),(7,1)]
                elif j == 5:
                    slots=[(0,1),(1,2),(3,1),(4,4)]
                else:
                    slots=[(0,2),(2,2),(4,1),(5,3)]
                for (value,underline),(start,span) in zip(fields,slots):
                    if span>1:
                        sheet.merge_cells(start_row=rr,start_column=c+start,end_row=rr,end_column=c+start+span-1)
                    q=sheet.cell(rr,c+start,safe(value))
                    q.font=Font(name=FONT,size=8 if j in (0,3,4,5) else 9,underline="single" if underline else None)
                    q.alignment=Alignment(vertical="center",shrink_to_fit=True)
            for rr in range(r,r+8):
                sheet.row_dimensions[rr].height=14.5
                for cc in range(c,c+8):
                    q=sheet.cell(rr,cc)
                    q.border=Border(left=edge if cc==c else None,right=edge if cc==c+7 else None,
                                    top=edge if rr==r else None,bottom=edge if rr==r+7 else None)
            sheet.row_dimensions[r+8].height=14.5
        last=((len(entries)+2)//3)*9-1
        sheet.print_area=f"A1:Z{last}"
        sheet.page_setup.orientation="portrait"
        sheet.page_setup.paperSize=sheet.PAPERSIZE_A4
        sheet.page_setup.scale=90
        sheet.page_margins.left=sheet.page_margins.right=.16
        sheet.page_margins.top=.24
        sheet.page_margins.bottom=.10
        for r in range(54,last,54):
            sheet.row_breaks.append(Break(id=r))
        sheet.sheet_view.showGridLines=False
    trace=book.create_sheet("回次核对")
    trace.append(("回次","起深","止深","实测岩心长","采取率"))
    for r in runs:
        trace.append((int(r.key),r.start,r.end,r.core,r.core/(r.end-r.start)))
        trace.cell(trace.max_row,5).number_format="0.00%"
    source=book.create_sheet("分层与分样核对")
    source.append(("类型","层号或样号","起深","止深","岩性","起回次","止回次","起回次岩心长","止回次岩心长"))
    for i, group in enumerate(groups):
        for rec,first,last,*extra in group:
            source.append(("分层" if i==0 else "样品",safe(rec.key),rec.start,rec.end,
                           safe(rec.rock if i==0 else extra[0]),first,last,*(extra[:2] if i==0 else [])))
    totals = book.create_sheet("分层岩心长")
    totals.append(("层号", "起深（m）", "止深（m）", "岩性", "岩心长（m）", "采取率（%）"))
    for r, (layer, *_) in enumerate(groups[0], 2):
        formula = core_formula(f"B{r}", f"C{r}", len(runs))
        totals.append((safe(layer.key), layer.start, layer.end, safe(layer.rock),
                       formula, f"=IF(C{r}>B{r},E{r}/(C{r}-B{r})*100,0)"))
        totals.cell(r, 5).number_format = totals.cell(r, 6).number_format = "0.00"
    for sheet in (trace, source, totals):
        format_table(sheet)
    book.save(path)


def format_table(sheet):
    edge=Side(style="thin",color="B4C2CA")
    for row in sheet.iter_rows():
        for q in row:
            q.font=Font(name=FONT,size=10,bold=q.row==1)
            q.alignment=Alignment(vertical="center")
            q.border=Border(left=edge,right=edge,top=edge,bottom=edge)
            if isinstance(q.value,float) and q.number_format == "General":
                q.number_format="0.00"
    sheet.freeze_panes="A2"
    for col in sheet.columns:
        sheet.column_dimensions[col[0].column_letter].width=max(15,min(34,max(len(str(q.value or "")) for q in col)+4))


def core_formula(begin, end, run_count):
    last = run_count + 1
    start = f"'回次核对'!$B$2:$B${last}"
    stop = f"'回次核对'!$C$2:$C${last}"
    core = f"'回次核对'!$D$2:$D${last}"

    def cumulative(depth):
        return (
            f"SUMPRODUCT(--({depth}>={stop}-{EPS}),{core})"
            f"+SUMPRODUCT(--({depth}>{start}+{EPS}),--({depth}<{stop}-{EPS}),"
            f"({depth}-{start})/({stop}-{start}+({stop}={start})),{core})"
        )

    return f"=({cumulative(end)})-({cumulative(begin)})"


def make_register(path, hole, district, samples, runs):
    book = load_workbook(ROOT / "templates" / "采样登记表.xlsx")
    sheet = book.active
    sheet["A2"] = f"项目（矿区）名称：{district}"
    sheet["H2"] = f"钻孔编号：{hole}"
    for i, (sample, _, _, rock) in enumerate(samples, 1):
        r = i + 4
        values = (
            i, safe(sample.key), sample.start, sample.end, f"=D{r}-C{r}",
            core_formula(f"C{r}", f"D{r}", len(runs)),
            f"=IF(E{r}>0,F{r}/E{r}*100,0)", None, None, None, None, None, safe(rock),
        )
        sheet.row_dimensions[r].height = sheet.row_dimensions[5].height
        for c in range(1, 16):
            target = sheet.cell(r, c)
            if r != 5:
                target._style = copy(sheet.cell(5, c)._style)
            if c <= len(values):
                target.value = values[c-1]
        sheet.cell(r, 7).number_format = "0.00"
    trace = book.create_sheet("回次核对")
    trace.append(("回次", "起深", "止深", "实测岩心长"))
    for run in runs:
        trace.append((int(run.key), run.start, run.end, run.core))
    format_table(trace)
    book.save(path)

def make_pdf(path,hole,district,entries,layered,person,day):
    if PDF_FONT not in pdfmetrics.getRegisteredFontNames():
        font_path=Path(os.environ.get("WINDIR",r"C:\Windows"))/"Fonts"/"simsun.ttc"
        if not font_path.exists():
            raise InputError("缺少 Windows 宋体字体 simsun.ttc")
        pdfmetrics.registerFont(TTFont(PDF_FONT,str(font_path),subfontIndex=0))
    pdf=Canvas(str(path),pagesize=(595.2,842.04))
    pdf.setTitle(f"{hole} {'分层签' if layered else '样品签'}")
    for i,entry in enumerate(entries):
        if i and i%18==0:
            pdf.showPage()
        col=i%3
        left=(13.32+193.13*col) if layered else (30.96+180.65*col)
        top=16.8+130.70*((i%18)//3)
        width=(183.53 if col<2 else 181.46) if layered else 171.05
        def put(x,y,msg,size=9,underline=False,max_width=None):
            w=pdfmetrics.stringWidth(msg,PDF_FONT,size)
            if max_width and w>max_width:
                size*=max_width/w
                w=max_width
            pdf.setFont(PDF_FONT,size)
            pdf.drawString(left+x,842.04-top-y,msg)
            if underline:
                pdf.rect(left+x,842.04-top-y-1.2,w,.48,stroke=0,fill=1)
        pdf.setLineWidth(1.92)
        pdf.rect(left+.96,842.04-top-117.14,width-1.92,116.18)
        title="钻孔分层签" if layered else "钻孔岩矿心样品签"
        put((width-pdfmetrics.stringWidth(title,PDF_FONT,10))/2,12,title,10)
        fields=label_fields(hole, district,entry,layered,person,day)
        for j,(y,slots) in enumerate(zip((27,41,63,85,100,114),(
                ((3,45,95,119),width-123) if not layered else ((3,48,86,108),width-112),
                ((3,48),width-55),
                ((3,54),width-58),
                ((3,31,48,75,99,108,128,162),14) if layered else ((3,46,95,123,160),9),
                ((3,31,48,75,99,108,128,162),14) if layered else ((3,46,95,123,160),9),
                ((3,25,79,104),width-108),
            ))):
            offsets,last_width=slots
            for index,((msg,under),x) in enumerate(zip(fields[j],offsets)):
                avail=offsets[index+1]-x-1 if index+1<len(offsets) else last_width
                put(x,y,msg,8.4 if j>=3 else 9,under,max_width=avail)
    pdf.save()


def generate(data,name,district,people,days,folder):
    hole,runs,layers,samples=parse(data,name)
    if any(c in hole for c in '<>:"/\\|?*' ) or len(hole)>40 or not hole.strip('. '):
        raise InputError("钻孔编号含有无效文件名字符")
    groups=calculate(runs,layers,samples)
    paths=[folder/f"{hole} {suffix}" for suffix in ("分层签、样品签、分层岩芯长.xlsx","分层签.pdf","样品签.pdf","采样登记表.xlsx","生成与核对报告.txt")]
    make_excel(paths[0],hole,district,groups,people,days,runs)
    make_pdf(paths[1],hole,district,groups[0],True,people[0],days[0])
    make_pdf(paths[2],hole,district,groups[1],False,people[1],days[1])
    make_register(paths[3],hole,district,groups[1],runs)
    layered_core = fsum(entry[-1] for entry in groups[0])
    measured_core = fsum(run.core for run in runs)
    delta = layered_core - measured_core
    missing_rock = sum(not sample.rock for sample in samples)
    missing_core = sum(sample.core is None for sample in samples)
    lines = [
        f"钻孔标签生成与核对报告（v{VERSION}）",
        f"矿段名称：{district}",
        f"孔号：{hole}",
        f"源数据库：{Path(name).name}",
        f"编录：{people[0]}　{date_text(days[0])}",
        f"采样：{people[1]}　{date_text(days[1])}",
        f"回次：{len(runs)} 个，深度 {runs[0].start:.2f}–{runs[-1].end:.2f} m",
        f"分层签：{len(layers)} 张，A4 PDF {(len(layers)+17)//18} 页",
        f"样品签：{len(samples)} 张，A4 PDF {(len(samples)+17)//18} 页",
        f"采样登记表：{len(samples)} 条，样号唯一",
        f"样品岩性按起深所属层补取：{missing_rock} 条",
        f"源资料缺少样品岩芯长：{missing_core} 条（登记表按回次计算）",
        "",
        f"分层岩芯长合计：{layered_core:.2f} m",
        f"实测回次岩芯长合计：{measured_core:.2f} m",
        f"差值：{(0.0 if abs(delta)<=EPS else delta):.2f} m",
        f"核对结果：{'一致' if abs(delta)<=EPS else '不一致'}",
        "报告反映生成时的数据。若编辑 Excel 深度或回次数据，请重新生成报告。",
        "",
        "输出文件",
        *(path.name for path in paths),
    ]
    paths[4].write_text("\n".join(lines)+"\n", encoding="utf-8-sig")
    return paths


def page(error=""):
    alert=f'<div class="alert" role="alert">{escape(error)}</div>' if error else ""
    return f"""<!doctype html><html lang="zh-CN"><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>钻孔标签</title>
<style>
*{{box-sizing:border-box}}body{{margin:0;background:#edf2f3;color:#1a3035;font:16px 'Microsoft YaHei',sans-serif}}
main{{max-width:760px;margin:8vh auto;padding:32px}}h1{{font-size:38px;margin:0 0 8px}}
p{{color:#415a60}}form{{margin-top:26px;background:white;border:1px solid #cbdcde;border-radius:14px;padding:25px}}
label{{display:block;font-weight:600;margin-bottom:16px}}input{{display:block;width:100%;margin-top:6px;padding:10px;border:1px solid #9bb1b6;border-radius:6px;font:inherit}}
.grid{{display:grid;grid-template-columns:1fr 1fr;gap:0 15px}}button{{background:#12635e;color:white;padding:12px 22px;border:0;border-radius:6px;font:inherit;cursor:pointer}}
.alert{{white-space:pre-wrap;background:#ffeded;color:#7e2424;padding:12px;border-radius:6px;margin-top:18px}}
.notice{{margin-top:24px;padding:14px 18px;border-left:3px solid #12635e;background:#e3eeee}}
.notice h2{{font-size:17px;margin:0 0 6px}}.notice p{{font-size:14px;line-height:1.65;margin:0}}
@media(max-width:540px){{main{{margin:0;padding:18px}}.grid{{grid-template-columns:1fr}}}}
</style>
<main><h1>钻孔标签</h1><p>上传一个钻孔数据库，下载标签 Excel、两份 A4 PDF、采样登记表和核对报告。</p>
{alert}<form method="post" enctype="multipart/form-data">
<label>钻孔数据库<input type="file" name="database" accept=".xls,.xlsx" required></label>
<label>矿段名称<input name="district" maxlength="40" required></label>
<div class="grid"><label>编录人<input name="logger" maxlength="40" required></label>
<label>编录日期<input type="date" name="logged" required></label>
<label>采样人<input name="sampler" maxlength="40" required></label>
<label>采样日期<input type="date" name="sampled" required></label></div>
<button type="submit">生成并下载 ZIP</button></form><aside class="notice" aria-labelledby="notice-title">
<h2 id="notice-title">使用声明</h2><p>{escape(USAGE_NOTICE)}</p></aside></main></html>""".encode()


class Handler(BaseHTTPRequestHandler):
    def send_bytes(self,status,body,content_type,filename=None):
        self.send_response(status)
        self.send_header("Content-Type",content_type)
        self.send_header("Content-Length",str(len(body)))
        self.send_header("Cache-Control","no-store")
        if filename:
            self.send_header("Content-Disposition",f'attachment; filename="{filename}"')
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self):
        self.send_bytes(200,page(),"text/html; charset=utf-8")

    def do_POST(self):
        try:
            host = self.headers.get("Host")
            port = self.server.server_port
            if host not in (f"127.0.0.1:{port}", f"localhost:{port}"):
                raise InputError("请使用本地服务地址")
            if self.headers.get("Origin") not in (None,f"http://{host}"):
                raise InputError("请从本地页面提交")
            size=int(self.headers.get("Content-Length","0"))
            if not 0<size<=LIMIT:
                raise InputError("请上传小于 20 MB 的数据库")
            content=self.headers.get("Content-Type","")
            if not content.startswith("multipart/form-data;"):
                raise InputError("请从表单上传数据库")
            message=BytesParser(policy=policy.default).parsebytes(
                b"Content-Type: "+content.encode("ascii")+b"\r\n\r\n"+self.rfile.read(size))
            parts={p.get_param("name",header="content-disposition"):p for p in message.iter_parts()}
            def value(key):
                return parts[key].get_payload(decode=True).decode("utf-8").strip()
            district=value("district")
            if not district or len(district)>40 or any(ord(c)<32 for c in district):
                raise InputError("矿段名称须为 1–40 个字符")
            people=(value("logger"),value("sampler"))
            if any(not p or len(p)>40 or any(ord(c)<32 for c in p) for p in people):
                raise InputError("姓名须为 1–40 个字符")
            days=(date.fromisoformat(value("logged")),date.fromisoformat(value("sampled")))
            upload=parts["database"]
            buffer=BytesIO()
            with tempfile.TemporaryDirectory(prefix="drill-labels-") as tmp:
                paths=generate(upload.get_payload(decode=True),upload.get_filename() or "",district,people,days,Path(tmp))
                with ZipFile(buffer,"w") as archive:
                    for path in paths:
                        archive.write(path,path.name)
        except (InputError,ValueError,KeyError) as exc:
            self.send_bytes(422,page(str(exc)),"text/html; charset=utf-8")
            return
        except Exception:
            import traceback
            traceback.print_exc()
            self.send_bytes(500,page("生成失败，请查看本地终端。"),"text/html; charset=utf-8")
            return
        self.send_bytes(200,buffer.getvalue(),"application/zip","drill-labels.zip")


def main():
    parser=argparse.ArgumentParser()
    parser.add_argument("--version", action="version", version=VERSION)
    parser.add_argument("--port",type=int,default=8765)
    parser.add_argument("--no-browser",action="store_true")
    args=parser.parse_args()
    with ThreadingHTTPServer(("127.0.0.1",args.port),Handler) as server:
        url=f"http://127.0.0.1:{server.server_port}"
        print(url,flush=True)
        if not args.no_browser:
            webbrowser.open(url)
        try:
            server.serve_forever()
        except KeyboardInterrupt:
            pass


if __name__=="__main__":
    main()
