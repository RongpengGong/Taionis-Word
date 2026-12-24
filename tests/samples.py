"""Generate two independent manuscripts with python-docx, for offline testing."""

import sys
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH as Align
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor


def sample(base, ref):
    doc = Document()
    s = doc.sections[0]
    s.page_width = Cm(21)
    s.page_height = Cm(29.7)
    s.left_margin = s.right_margin = Cm(2.6 if ref else 2)
    s.top_margin = s.bottom_margin = Cm(2.5 if ref else 2)
    h = s.header.paragraphs[0]
    r = h.add_run(
        "TAIONIS     /     研究札记                                      "
        + ("排版范文" if ref else "示例稿件     01")
    )
    r.font.size = Pt(10)
    r.font.color.rgb = RGBColor.from_string("627287")

    def para(t, role="body", container=None):
        p = (
            (container or doc).add_paragraph()
            if container is None
            else container.paragraphs[0]
        )
        if role == "title":
            p.style = "Title"
        if role == "h1":
            p.style = "Heading 1"
        r = p.add_run(t)
        if ref:
            title = role == "title"
            head = role == "h1"
            small = role in ("cell", "thead", "cap")
            p.alignment = (
                Align.CENTER
                if title or small
                else Align.JUSTIFY
                if role == "body"
                else Align.LEFT
            )
            p.paragraph_format.first_line_indent = Pt(24 if role == "body" else 0)
            p.paragraph_format.space_before = Pt(8 if head else 2)
            p.paragraph_format.space_after = Pt(6 if title else 3)
            p.paragraph_format.line_spacing = 1.24 if not small else 1.0
            if head or title or role == "cap":
                p.paragraph_format.keep_with_next = True
            r.bold = role in ("title", "h1", "thead")
            r.font.size = Pt(20 if title else 15 if head else 10.5 if small else 12)
            r.font.name = "Times New Roman"
            r._element.rPr.rFonts.set(
                qn("w:eastAsia"),
                "PingFang SC" if title or head or small else "Songti SC",
            )
            r.font.color.rgb = RGBColor.from_string(
                "185598" if head else "132C47" if title else "223546"
            )
        else:
            r.font.name = "Arial"
            r._element.rPr.rFonts.set(qn("w:eastAsia"), "PingFang SC")
            r.font.size = Pt(11)
            r.bold = False
            r.font.color.rgb = RGBColor.from_string("444444")
            p.alignment = Align.LEFT
            p.paragraph_format.line_spacing = 1.0
            p.paragraph_format.space_after = Pt(5)
            p.paragraph_format.space_before = Pt(0)
        return p

    para("校园公共空间的午间使用观察" if ref else "街道树荫与夏季步行路线选择", "title")
    para(
        "摘要  这是一份用于提取样式的范文。"
        if ref
        else "摘要  本文用模拟观察记录，比较午间行人在不同遮阴条件下的路线选择。所有数字仅作排版演示。",
        "abstract",
    )
    para(
        "关键词  公共空间  观察" if ref else "关键词  行人行为　街道树荫　路线选择",
        "kw",
    )
    para("1  观察设计" if ref else "1  路线与观察时段", "h1")
    p = para(
        "范文第一段记录了选取观察点的原则。"
        if ref
        else "选择两条连接地铁站与图书馆的步行路线。两条路线长度相近，均设有一个过街路口。观察员在分岔口记录行人的选择。"
    )
    if not ref:
        p.add_run("每人只计一次。").bold = True
    para(
        "范文第二段说明观察时间。"
        if ref
        else "观察时段为三个工作日的午间。每次观察持续三十分钟，起止时间保持一致。记录表只包含路线和人数。"
    )
    para("2  记录摘要" if ref else "2  两条路线的使用情况", "h1")
    para(
        "范文第三段概述观察结果。"
        if ref
        else "在三次观察中，选择林荫路的人数均较多。合计记录 120 人次，其中 78 人次选择林荫路，占全部记录的 65%。"
    )
    para(
        "表 1  范文统计表" if ref else "表 1  三次午间观察的路线选择（模拟人次）", "cap"
    )
    table = doc.add_table(rows=4, cols=4)
    table.style = "Light Shading Accent 1" if ref else "Light Grid Accent 1"
    for i, vals in enumerate(
        [
            ["观察时段", "林荫路", "广场路", "合计"],
            ["第一天", "25", "15", "40"],
            ["第二天", "27", "13", "40"],
            ["第三天", "26", "14", "40"],
        ]
    ):
        for j, t in enumerate(vals):
            para("样例" if ref else t, "thead" if i == 0 else "cell", table.cell(i, j))
    para("3  讨论" if ref else "3  解释与局限", "h1")
    para(
        "范文第四段阐述局限。"
        if ref
        else "这组记录只能描述两个路口之间的路线选择。沿街店铺、过街等待时间及行人的目的地也可能影响选择。后续观察可加入晚间时段，比较日照减弱后的路线分布。"
    )
    doc.save(base / ("reference.docx" if ref else "draft.docx"))


if __name__ == "__main__":
    base = Path(sys.argv[1])
    base.mkdir(exist_ok=True, parents=True)
    for ref in (True, False):
        sample(base, ref)
