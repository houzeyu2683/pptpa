"""產生範例簡報（假資料）：python examples/make_demo.py examples/demo.pptx"""
import sys

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Inches, Pt


def make(path):
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    s = prs.slides.add_slide(prs.slide_layouts[5])
    s.shapes.title.text = "每日工作報告"
    box = s.shapes.add_textbox(Inches(1), Inches(2), Inches(8), Inches(3))
    box.name = "完成事項"
    tf = box.text_frame
    p = tf.paragraphs[0]
    r = p.add_run(); r.text = "狀態："; r.font.bold = True; r.font.size = Pt(20)
    r.font.color.rgb = RGBColor(0xC0, 0, 0)
    r = p.add_run(); r.text = "進行中"; r.font.size = Pt(20); r.font.name = "Arial"
    for t in ("整理需求", "撰寫文件"):
        p = tf.add_paragraph(); p.level = 1
        r = p.add_run(); r.text = t; r.font.size = Pt(16); r.font.italic = True
    s.notes_slide.notes_text_frame.text = "記得提到時程"

    s = prs.slides.add_slide(prs.slide_layouts[5])
    s.shapes.title.text = "進度表"
    t = s.shapes.add_table(3, 2, Inches(1), Inches(2), Inches(8), Inches(2))
    t.name = "進度"
    for i, row in enumerate([("項目", "進度"), ("登入功能", "60%"), ("報表", "20%")]):
        for j, v in enumerate(row):
            t.table.cell(i, j).text = v
    cd = CategoryChartData(); cd.categories = ["一", "二"]; cd.add_series("工時", (3, 5))
    s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(9.5), Inches(2), Inches(3), Inches(3), cd)
    prs.save(path)


if __name__ == "__main__":
    make(sys.argv[1])
