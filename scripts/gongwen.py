#!/usr/bin/env python3
"""从带段落标记的文稿新建 DOCX，或只修改原稿中指定段落的排版。"""
import argparse
import sys
from io import BytesIO
from pathlib import Path

try:
    from docx import Document
    from docx.enum.style import WD_STYLE_TYPE
    from docx.enum.text import WD_ALIGN_PARAGRAPH as Align, WD_TAB_ALIGNMENT
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Mm, Pt, RGBColor
    from docx.text.run import Run
except ModuleNotFoundError:
    sys.exit("请使用已安装 python-docx 的 Python 3 环境。")


# 表中没有下划线，写入 Word 时使用对应字族名。
FANG = "仿宋_GB2312"
STYLES = {
    "标题": ("Title", "方正小标宋_GBK", 22),
    "正文": ("Normal", FANG, 16),
    "一级": ("Heading 1", "黑体", 16),
    "二级": ("Heading 2", "楷体_GB2312", 16),
    "三级": ("Heading 3", FANG, 16),
    "版记": ("公文版记", FANG, 14),
    **{k: ("公文" + k, FANG, 16) for k in ("主送", "附件", "落款", "日期")},
}
MARGINS = {"top_margin": 37, "bottom_margin": 35, "left_margin": 28, "right_margin": 26}
HEADINGS = ("一级", "二级", "三级")
SLOTS = ("ascii", "hAnsi", "eastAsia", "cs")


def child(parent, tag, **values):
    node = parent.find(qn("w:" + tag))
    if node is None:
        node = OxmlElement("w:" + tag)
        parent.append(node)
    for key, value in values.items():
        node.set(qn("w:" + key), str(value))
    return node


def typography(obj, role, bold_title):
    _, family, points = STYLES[role]
    obj.font.name = family
    obj.font.size = Pt(points)
    if role == "标题" and bold_title:
        obj.font.bold = True
        obj.font.cs_bold = True
    props = obj._element.get_or_add_rPr()
    names = props.find(qn("w:rFonts"))
    for key in list(names.attrib):
        if key.lower().endswith("theme"):
            del names.attrib[key]
    for key in SLOTS:
        names.set(qn("w:" + key), family)
    child(props, "szCs", val=2 * points)


def spacing(obj):
    prop = obj._element.get_or_add_pPr()
    grid = child(prop, "snapToGrid", val=0)
    # 在 OOXML 中，是否对齐网格要放在行距、缩进等属性之前。
    prop.remove(grid)
    prop.insert_element_before(grid, "w:spacing", "w:ind", "w:contextualSpacing",
                               "w:mirrorIndents", "w:suppressOverlap", "w:jc",
                               "w:textDirection", "w:textAlignment", "w:textboxTightWrap",
                               "w:outlineLvl", "w:rPr", "w:sectPr", "w:pPrChange")
    obj.paragraph_format.line_spacing = Pt(28)


def new_styles(doc, bold_title):
    for role, (name, _, _) in STYLES.items():
        if name in doc.styles:
            style = doc.styles[name]
        else:
            style = doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
            style.base_style = doc.styles["Normal"]
            style.quick_style = True
        # 仅清理新文档内置样式继承的主题、彩色边线和默认粗斜体。
        for old in style.element.xpath("./w:rPr|./w:pPr"):
            style.element.remove(old)
        style.font.color.rgb = RGBColor(0, 0, 0)
        typography(style, role, bold_title)
        spacing(style)
        fmt = style.paragraph_format
        fmt.space_before = Pt(0)
        fmt.space_after = Pt(0)
        fmt.first_line_indent = Pt(32 if role in ("正文", "附件", *HEADINGS) else 0)
        fmt.alignment = Align.LEFT
        if role == "正文":
            fmt.alignment = Align.JUSTIFY
        elif role == "标题":
            fmt.alignment = Align.CENTER
            fmt.space_after = Pt(28)
        elif role in HEADINGS:
            child(style.element.get_or_add_pPr(), "outlineLvl", val=HEADINGS.index(role))
        elif role in ("落款", "日期"):
            fmt.alignment = Align.RIGHT
            fmt.right_indent = Pt(32)
            if role == "落款":
                fmt.space_before = Pt(28)
        elif role == "版记":
            fmt.tab_stops.add_tab_stop(Mm(156), WD_TAB_ALIGNMENT.RIGHT)
        if role in ("标题", "主送", "落款", *HEADINGS):
            fmt.keep_with_next = True
            fmt.keep_together = True
        if role != "正文":
            style.next_paragraph_style = doc.styles["Normal"]


def rows(path):
    for i, raw in enumerate(path.read_text(encoding="utf-8-sig").splitlines(), 1):
        if not raw.strip():
            continue
        left, bar, right = raw.partition("|")
        if not bar or not right.strip():
            raise ValueError(f"输入第 {i} 行缺少竖线或右侧内容")
        yield i, left.strip(), right


def check_role(i, role):
    if role not in STYLES:
        raise ValueError(f"第 {i} 行的段落类型应为 {'、'.join(STYLES)} 之一")


def new_doc(source, bold_title):
    doc = Document()
    section = doc.sections[0]
    section.page_width, section.page_height = Mm(210), Mm(297)
    for grid in section._sectPr.xpath("./w:docGrid"):
        section._sectPr.remove(grid)
    new_styles(doc, bold_title)
    data = {}
    previous = None
    for i, role, text in rows(source):
        check_role(i, role)
        p = doc.add_paragraph(style=STYLES[role][0])
        p.add_run(text)
        if role == "标题":
            doc.core_properties.title = text[:255]
        if role == "版记" and previous is not None:
            if data[len(data)] != "版记":
                p.paragraph_format.space_before = Pt(28)
            if data[len(data)] in ("日期", "落款", "版记"):
                previous.paragraph_format.keep_with_next = True
        data[len(data) + 1] = role
        previous = p
    doc.core_properties.author = ""
    doc.core_properties.comments = ""
    return doc, data


def read_map(source, count):
    data = {}
    for i, key, value in rows(source):
        role = value.strip()
        check_role(i, role)
        if not key.isdecimal() or not 1 <= int(key) <= count or int(key) in data:
            raise ValueError(f"第 {i} 行的段号无效、超出范围或重复")
        data[int(key)] = role
    return data


def text_runs(p):
    # 包括超链接内的文本。不要重建段落、改写域指令或深入嵌套文本框。
    for node in p._p.xpath("./w:r[w:t] | ./w:hyperlink/w:r[w:t]"):
        yield Run(node, p)


def apply(doc, data, margins, fresh, bold_title):
    if not data:
        raise ValueError("没有指定任何段落")
    if margins:
        for section in doc.sections:
            for name, mm in MARGINS.items():
                setattr(section, name, Mm(mm))
    paragraphs = doc.paragraphs
    for n, role in data.items():
        p = paragraphs[n - 1]
        if not fresh and p._p.xpath(".//w:ins|.//w:del|.//w:sdt|.//w:txbxContent|.//w:fldSimple|.//w:fldChar"):
            raise ValueError(f"第 {n} 段含修订、控件、文本框或域，请从映射中移出并单独处理")
        runs = list(text_runs(p))
        if not runs:
            raise ValueError(f"第 {n} 段无普通文字，请检查段号")
        spacing(p)
        for run in runs:
            typography(run, role, bold_title)


def checked_save(doc, data, margins, original, target, bold_title):
    if target.suffix.lower() != ".docx":
        raise ValueError("输出文件名应以 .docx 结尾")
    stream = BytesIO()
    doc.save(stream)
    saved = Document(stream)
    paragraphs = saved.paragraphs
    if [p.text for p in paragraphs] != original:
        raise ValueError("段落文字发生变化")
    if margins:
        for section in saved.sections:
            for name, mm in MARGINS.items():
                if getattr(section, name).twips != Mm(mm).twips:
                    raise ValueError(f"页边距校验失败 {name}")
    for n, role in data.items():
        p = paragraphs[n - 1]
        _, family, points = STYLES[role]
        if not p._p.xpath('./w:pPr/w:spacing[@w:lineRule="exact" and @w:line="560"]'):
            raise ValueError(f"第 {n} 段固定行距校验失败")
        runs = list(text_runs(p))
        if not runs:
            raise ValueError(f"第 {n} 段文字丢失")
        for run in runs:
            if role == "标题" and bold_title and (run.bold is not True or run.font.cs_bold is not True):
                raise ValueError(f"第 {n} 段主标题加粗校验失败")
            names = run._r.rPr.rFonts
            if run.font.size != Pt(points) or any(names.get(qn("w:" + k)) != family for k in SLOTS):
                raise ValueError(f"第 {n} 段字体或字号校验失败")
    target.parent.mkdir(parents=True, exist_ok=True)
    with target.open("xb") as out:
        out.write(stream.getvalue())
    print(f"已写入 {target}。已校验 {len(data)} 段的字体设置、字号和固定行距，"
          + ("已核对各节页边距。" if margins else "保留原页边距。"))


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="mode", required=True)
    new = sub.add_parser("new", help="由“类型|文字”逐行新建")
    new.add_argument("draft", type=Path)
    new.add_argument("output", type=Path)
    view = sub.add_parser("list", help="列出文档主文段号、样式和文字")
    view.add_argument("docx", type=Path)
    edit = sub.add_parser("format", help="按“段号|类型”设置原稿的字体、字号、行距")
    edit.add_argument("docx", type=Path)
    edit.add_argument("mapping", type=Path)
    edit.add_argument("output", type=Path)
    edit.add_argument("--margins", action="store_true", help="同时对所有节应用公文页边距")
    for command in (new, edit):
        command.add_argument("--no-title-bold", dest="bold_title", action="store_false",
                             help="不额外加粗主标题。新稿用常规字重，套排时保留原字重")
    args = parser.parse_args()
    fresh = args.mode == "new"
    if fresh:
        doc, data = new_doc(args.draft, args.bold_title)
    else:
        doc = Document(args.docx)
        if args.mode == "list":
            for n, p in enumerate(doc.paragraphs, 1):
                print(n, p.style.name, repr(p.text), sep="\t")
            print(f"另有 {len(doc.tables)} 个顶层表格，未编段号。", file=sys.stderr)
            return
        data = read_map(args.mapping, len(doc.paragraphs))
    original = [p.text for p in doc.paragraphs]
    margins = fresh or args.margins
    apply(doc, data, margins, fresh, args.bold_title)
    checked_save(doc, data, margins, original, args.output, args.bold_title)


if __name__ == "__main__":
    try:
        main()
    except FileExistsError as exc:
        sys.exit(f"输出已存在，请另选文件名。{exc.filename}")
    except (ValueError, OSError) as exc:
        sys.exit(str(exc))
