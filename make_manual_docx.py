# -*- coding: utf-8 -*-
"""把《使用手册.md》生成 GB/T 9704-2012 版式要素排版的标准 Word 文档。

用法：
    python make_manual_docx.py [源.md] [目标.docx]

设计取舍（使用手册非党政机关公文，只套用国标「版式核心」）：
  * 采用：A4 / 版心 156x225mm / 上37下35左28右26mm、2号小标宋标题、
    3号黑体·楷体·仿宋的标题层级、正文3号仿宋首行缩进2字符、固定行距28磅、
    每面22行网格、奇偶页不同的4号一字线页码。
  * 不采用（原文不存在，国标技能禁止杜撰）：红头、发文字号、主送机关、
    密级/紧急程度、签发人、落款署名与成文日期、附注、抄送。
  * 技术内容保留：Markdown 表格转真正的 Word 表格、命令行保留等宽代码块、
    界面截图嵌入；章序号保留阿拉伯数字以维持正文中的「见第 N 章」交叉引用。
  * 字体回退：本机未装「方正小标宋简体 / 仿宋_GB2312」，
    分别用「华文中宋 / 仿宋」替代；黑体 SimHei、楷体 KaiTi 均为系统自带。
"""

import re
import sys
from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt, RGBColor

ROOT = Path(__file__).resolve().parent
SRC = Path(sys.argv[1]) if len(sys.argv) > 1 else ROOT / "使用手册.md"
DST = Path(sys.argv[2]) if len(sys.argv) > 2 else ROOT / "使用手册.docx"
IMAGE = ROOT / "assets" / "ui_preview.png"

# ---- GB/T 9704-2012 字号 ----
SIZE_2 = Pt(22)      # 2 号
SIZE_3 = Pt(16)      # 3 号
SIZE_4 = Pt(14)      # 4 号
SIZE_5 = Pt(10.5)    # 5 号
LINE_28 = Pt(28)     # 固定行距 28 磅
INDENT_2 = Pt(32)    # 首行缩进 2 字符（3 号字 = 16pt x 2）

F_TITLE = "华文中宋"     # 替代「方正小标宋简体」
F_BODY = "仿宋"          # 替代「仿宋_GB2312」
F_HEI = "黑体"
F_KAI = "楷体"
F_LATIN = "Times New Roman"
F_MONO = "Consolas"


def set_font(run, east=F_BODY, size=SIZE_3, bold=False, latin=F_LATIN,
             color=None, mono=False):
    run.font.name = latin
    run.font.size = size
    run.font.bold = bold
    if color is not None:
        run.font.color.rgb = color
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    rfonts.set(qn("w:ascii"), F_MONO if mono else latin)
    rfonts.set(qn("w:hAnsi"), F_MONO if mono else latin)
    rfonts.set(qn("w:eastAsia"), F_MONO if mono else east)
    return run


def shade(element, fill):
    """给段落或单元格加底纹。"""
    pr = element.get_or_add_pPr() if hasattr(element, "get_or_add_pPr") else None
    if pr is None:
        pr = element.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    pr.append(shd)


def para_format(p, *, indent=INDENT_2, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                line=LINE_28, before=0, after=0, left=0):
    pf = getattr(p, "paragraph_format", p)
    pf.first_line_indent = indent
    pf.left_indent = Pt(left)
    pf.alignment = align
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    if line is None:
        pf.line_spacing = 1.0
        pf.line_spacing_rule = WD_LINE_SPACING.SINGLE
    else:
        pf.line_spacing = line
        pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    return p


INLINE = re.compile(r"(\*\*.+?\*\*|`[^`]+`|\[[^\]]+\]\([^)]+\)|\*[^*]+\*)")


def add_runs(p, text, *, east=F_BODY, size=SIZE_3, bold=False, color=None):
    """解析行内 **加粗** / `代码` / [链接]() / *斜体*。"""
    for token in INLINE.split(text):
        if not token:
            continue
        if token.startswith("**") and token.endswith("**"):
            set_font(p.add_run(token[2:-2]), east=east, size=size,
                     bold=True, color=color)
        elif token.startswith("`") and token.endswith("`"):
            r = set_font(p.add_run(token[1:-1]), size=SIZE_5,
                         mono=True, color=RGBColor(0x1F, 0x3A, 0x6E))
            r._r.get_or_add_rPr().append(_run_shd("EDF2FF"))
        elif token.startswith("["):
            m = re.match(r"\[([^\]]+)\]\([^)]+\)", token)
            set_font(p.add_run(m.group(1) if m else token),
                     east=east, size=size, bold=bold, color=color)
        elif token.startswith("*") and token.endswith("*"):
            set_font(p.add_run(token[1:-1]), east=F_KAI, size=size,
                     color=color)
        else:
            set_font(p.add_run(token), east=east, size=size,
                     bold=bold, color=color)


def _run_shd(fill):
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:fill"), fill)
    return shd


def add_page_field(p):
    for piece in ("－  ", None, "  －"):
        if piece is None:
            r = p.add_run()
            set_font(r, east="宋体", size=SIZE_4)
            begin = OxmlElement("w:fldChar")
            begin.set(qn("w:fldCharType"), "begin")
            instr = OxmlElement("w:instrText")
            instr.set(qn("xml:space"), "preserve")
            instr.text = " PAGE "
            end = OxmlElement("w:fldChar")
            end.set(qn("w:fldCharType"), "end")
            for el in (begin, instr, end):
                r._r.append(el)
        else:
            set_font(p.add_run(piece), east="宋体", size=SIZE_4)


# ---------------------------------------------------------------- 文档骨架

def setup_page(doc):
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Mm(210), Mm(297)
    sec.top_margin, sec.bottom_margin = Mm(37), Mm(35)
    sec.left_margin, sec.right_margin = Mm(28), Mm(26)
    sec.header_distance, sec.footer_distance = Mm(15), Mm(20)

    # 每面 22 行 / 每行 28 字的版心网格（linePitch 单位 1/20 磅）
    sect_pr = sec._sectPr
    old = sect_pr.find(qn("w:docGrid"))
    if old is not None:
        sect_pr.remove(old)
    grid = OxmlElement("w:docGrid")
    grid.set(qn("w:type"), "linesAndChars")
    grid.set(qn("w:linePitch"), "560")   # 28 磅 x 20
    grid.set(qn("w:charSpace"), "0")
    sect_pr.append(grid)

    # 奇偶页不同 + 页码：单页居右、双页居左，4 号一字线
    doc.settings.odd_and_even_pages_header_footer = True
    for footer, align in ((sec.footer, WD_ALIGN_PARAGRAPH.RIGHT),
                          (sec.even_page_footer, WD_ALIGN_PARAGRAPH.LEFT)):
        p = footer.paragraphs[0]
        p.text = ""
        para_format(p, indent=0, align=align, line=None)
        add_page_field(p)

    # Word 打开时刷新域（页码）
    settings = doc.settings.element
    uf = OxmlElement("w:updateFields")
    uf.set(qn("w:val"), "true")
    settings.append(uf)


def build_styles(doc):
    normal = doc.styles["Normal"]
    normal.font.name = F_LATIN
    normal.font.size = SIZE_3
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), F_BODY)
    para_format(normal.paragraph_format, indent=INDENT_2)

    styles = {
        "CN_Title": (F_TITLE, SIZE_2, False),
        "CN_H1": (F_HEI, SIZE_3, False),
        "CN_H2": (F_KAI, SIZE_3, False),
        "CN_H3": (F_BODY, SIZE_3, True),
        "CN_Body": (F_BODY, SIZE_3, False),
        "CN_Note": (F_KAI, SIZE_3, False),
        "CN_Table": (F_BODY, SIZE_5, False),
        "CN_Code": (F_BODY, SIZE_5, False),
        "CN_Toc": (F_BODY, SIZE_4, False),
        "CN_Caption": (F_KAI, SIZE_5, False),
    }
    for name, (font, size, bold) in styles.items():
        st = doc.styles.add_style(name, 1)  # WD_STYLE_TYPE.PARAGRAPH
        st.base_style = normal
        st.font.name = F_LATIN
        st.font.size = size
        st.font.bold = bold
        st._element.get_or_add_rPr().get_or_add_rFonts().set(
            qn("w:eastAsia"), font)
        st.quick_style = True


# ---------------------------------------------------------------- Markdown 解析

def parse_table(lines, i):
    rows = []
    while i < len(lines) and lines[i].strip().startswith("|"):
        cells = [c.strip() for c in lines[i].strip().strip("|").split("|")]
        if not all(re.fullmatch(r":?-{2,}:?", c or "") for c in cells):
            rows.append(cells)
        i += 1
    return rows, i


def render_table(doc, rows):
    if not rows:
        return
    cols = max(len(r) for r in rows)
    t = doc.add_table(rows=len(rows), cols=cols)
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = True
    for ri, row in enumerate(rows):
        for ci in range(cols):
            cell = t.cell(ri, ci)
            text = row[ci] if ci < len(row) else ""
            p = cell.paragraphs[0]
            p.clear()
            para_format(p, indent=0, align=WD_ALIGN_PARAGRAPH.LEFT, line=None)
            add_runs(p, text, east=F_HEI if ri == 0 else F_BODY,
                     size=SIZE_5, bold=(ri == 0))
            if ri == 0:
                shade(cell._tc, "EDF2FF")
    doc.add_paragraph().paragraph_format.space_after = Pt(0)


def render_block(doc, kind, text, *, heading_text=None):
    if kind == "h1":
        p = doc.add_paragraph(style="CN_H1")
        para_format(p, indent=0, align=WD_ALIGN_PARAGRAPH.LEFT,
                    before=14, after=8)
        add_runs(p, text, east=F_HEI, size=SIZE_3)
    elif kind == "h2":
        p = doc.add_paragraph(style="CN_H2")
        para_format(p, indent=0, align=WD_ALIGN_PARAGRAPH.LEFT,
                    before=10, after=5)
        add_runs(p, text, east=F_KAI, size=SIZE_3)
    elif kind == "h3":
        p = doc.add_paragraph(style="CN_H3")
        para_format(p, indent=0, align=WD_ALIGN_PARAGRAPH.LEFT, after=3)
        add_runs(p, text, east=F_BODY, size=SIZE_3, bold=True)
    elif kind == "note":
        p = doc.add_paragraph(style="CN_Note")
        para_format(p, indent=0, left=24, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                    line=LINE_28, before=4, after=4)
        shade(p._p, "F3F6FC")
        add_runs(p, text, east=F_KAI, size=SIZE_3)
    elif kind == "code":
        for line in text.split("\n"):
            p = doc.add_paragraph(style="CN_Code")
            para_format(p, indent=0, left=12,
                        align=WD_ALIGN_PARAGRAPH.LEFT, line=None)
            shade(p._p, "F5F7FB")
            set_font(p.add_run(line or " "), size=SIZE_5, mono=True)
    elif kind == "li":
        p = doc.add_paragraph(style="CN_Body")
        para_format(p, indent=INDENT_2)
        add_runs(p, text, east=F_BODY, size=SIZE_3)
    elif kind == "caption":
        p = doc.add_paragraph(style="CN_Caption")
        para_format(p, indent=0, align=WD_ALIGN_PARAGRAPH.CENTER, line=None)
        add_runs(p, text, east=F_KAI, size=SIZE_5,
                 color=RGBColor(0x6B, 0x78, 0x99))
    else:
        p = doc.add_paragraph(style="CN_Body")
        para_format(p, indent=INDENT_2)
        add_runs(p, text, east=F_BODY, size=SIZE_3)


def build_body(doc, lines):
    stats = {"h1": 0, "h2": 0, "h3": 0, "para": 0, "li": 0,
             "table": 0, "code": 0, "note": 0, "image": 0}
    i, in_toc = 0, False
    while i < len(lines):
        raw = lines[i].rstrip()
        s = raw.strip()
        if not s:
            i += 1
            continue

        # 跳过 Markdown 里的目录块（Word 目录单独生成）
        if s.startswith("## 目录"):
            in_toc = True
            i += 1
            continue
        if in_toc:
            if s.startswith("## "):
                in_toc = False
            else:
                i += 1
                continue

        if s.startswith("```"):
            i += 1
            buf = []
            while i < len(lines) and not lines[i].strip().startswith("```"):
                buf.append(lines[i].rstrip())
                i += 1
            i += 1
            render_block(doc, "code", "\n".join(buf))
            stats["code"] += 1
            continue

        if s.startswith("|"):
            rows, i = parse_table(lines, i)
            render_table(doc, rows)
            stats["table"] += 1
            continue

        if s == "---":
            i += 1
            continue

        if s.startswith("# "):          # 文档主标题：首页已排，正文不重复
            i += 1
            continue

        if s.startswith("> "):          # 引用 / 提示框
            buf = []
            while i < len(lines) and lines[i].strip().startswith("> "):
                buf.append(lines[i].strip()[2:].strip())
                i += 1
            # 首页元信息块（含「适用版本」）跳过，已在标题页呈现
            if any("适用版本" in b for b in buf):
                continue
            render_block(doc, "note", " ".join(buf))
            stats["note"] += 1
            continue

        if s.startswith("### "):
            render_block(doc, "h2", s[4:].strip())
            stats["h2"] += 1
            i += 1
            continue
        if s.startswith("## "):
            render_block(doc, "h1", s[3:].strip())
            stats["h1"] += 1
            i += 1
            # 第 3 章「界面导览」后插入界面截图
            if "界面导览" in s and IMAGE.exists():
                p = doc.add_paragraph()
                para_format(p, indent=0, align=WD_ALIGN_PARAGRAPH.CENTER,
                            line=None, before=6, after=2)
                p.add_run().add_picture(str(IMAGE), width=Mm(146))
                render_block(doc, "caption",
                             "图 1　主窗口界面（v1.4.0）：品牌头、步骤条、文件卡片、"
                             "留痕模式栏、操作按钮、运行日志与状态栏")
                stats["image"] += 1
            continue

        if s.startswith("- ") or re.match(r"^\d+\.\s", s):
            body = ("· " + s[2:].strip()) if s.startswith("- ") else s
            render_block(doc, "li", body)
            stats["li"] += 1
            i += 1
            continue

        if s.startswith("*") and s.endswith("*") and not s.startswith("**"):
            i += 1                      # 末尾斜体说明，首页已注
            continue

        render_block(doc, "para", s)
        stats["para"] += 1
        i += 1
    return stats


def build_title_page(doc, chapters):
    for _ in range(3):
        p = doc.add_paragraph()
        para_format(p, indent=0, line=LINE_28)

    p = doc.add_paragraph(style="CN_Title")
    para_format(p, indent=0, align=WD_ALIGN_PARAGRAPH.CENTER,
                line=Pt(40), after=10)
    set_font(p.add_run("AIGC 文档过程存证工作台"), east=F_TITLE,
             size=SIZE_2)

    p = doc.add_paragraph()
    para_format(p, indent=0, align=WD_ALIGN_PARAGRAPH.CENTER,
                line=Pt(36), after=18)
    set_font(p.add_run("使　用　手　册"), east=F_TITLE, size=SIZE_2)

    p = doc.add_paragraph()
    para_format(p, indent=0, align=WD_ALIGN_PARAGRAPH.CENTER, line=LINE_28)
    set_font(p.add_run("（适用版本 v1.4.0）"), east=F_KAI, size=SIZE_4)

    for _ in range(4):
        p = doc.add_paragraph()
        para_format(p, indent=0, line=LINE_28)

    for line in ("文档日期：2026年11月11日",
                 "对应产物：AIGCCertStudio.exe（windows-x86_64-v140）",
                 "编制依据：GB/T 9704—2012《党政机关公文格式》版式要素",
                 "内容来源：使用手册.md（v1.4.0 源码同步）"):
        p = doc.add_paragraph()
        para_format(p, indent=0, align=WD_ALIGN_PARAGRAPH.CENTER,
                    line=LINE_28)
        set_font(p.add_run(line), east=F_BODY, size=SIZE_4)


def build_toc(doc, chapters):
    p = doc.add_paragraph(style="CN_Title")
    para_format(p, indent=0, align=WD_ALIGN_PARAGRAPH.CENTER,
                line=Pt(40), after=20)
    set_font(p.add_run("目　　录"), east=F_TITLE, size=SIZE_2)
    for title in chapters:
        p = doc.add_paragraph(style="CN_Toc")
        para_format(p, indent=0, align=WD_ALIGN_PARAGRAPH.LEFT, line=LINE_28)
        add_runs(p, title, east=F_BODY, size=SIZE_4)


def main():
    lines = SRC.read_text(encoding="utf-8").splitlines()
    chapters = [m.group(1).strip()
                for line in lines
                if (m := re.match(r"^##\s+(\d+\.\s+.+)$", line))]

    doc = Document()
    setup_page(doc)
    build_styles(doc)

    build_title_page(doc, chapters)
    doc.add_page_break()
    build_toc(doc, chapters)
    doc.add_page_break()
    stats = build_body(doc, lines)

    doc.core_properties.title = "AIGC 文档过程存证工作台 使用手册"
    doc.core_properties.subject = "v1.4.0 · GB/T 9704-2012 版式要素"
    doc.core_properties.author = "AIGC 文档过程存证工作台项目组"
    doc.core_properties.keywords = "使用手册;存证;GB/T 9704-2012"

    doc.save(str(DST))
    print("OUTPUT", DST)
    print("CHAPTERS", len(chapters))
    print("STATS", stats)


if __name__ == "__main__":
    main()
