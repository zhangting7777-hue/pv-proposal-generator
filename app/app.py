# ============================================================
# 光伏项目建议书自动生成系统 - Streamlit 网页版
# ============================================================
# 用法:
#   本地运行: streamlit run app.py
#   团队使用: 部署到 Streamlit Cloud 后分享网址即可
# ============================================================

import streamlit as st
import pandas as pd
from pptx import Presentation
from pptx.util import Pt, Cm, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
from lxml import etree
from docx import Document
from docx.shared import Pt as DocxPt, Cm as DocxCm, RGBColor as DocxRGB
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
import io

from pv_calc import calc_proposal

# ============================================================
# 配色方案
# ============================================================
NAVY   = RGBColor(0x1A, 0x2B, 0x4C)
GREEN  = RGBColor(0x2E, 0xA9, 0x68)
LBG    = RGBColor(0xEA, 0xF1, 0xF8)
LBG2   = RGBColor(0xF5, 0xF9, 0xFC)
WHITE  = RGBColor(0xFF, 0xFF, 0xFF)
GREY   = RGBColor(0x5A, 0x6B, 0x85)
CARD   = RGBColor(0xD7, 0xE3, 0xEF)
SKY    = RGBColor(0x18, 0x5F, 0xA5)
GOLD   = RGBColor(0xD4, 0xAF, 0x37)
ORANGE = RGBColor(0xFF, 0x8C, 0x00)
DARK   = RGBColor(0x0A, 0x1A, 0x2F)
ACCENT = RGBColor(0x00, 0xC8, 0x7A)

FONT = "Noto Sans CJK SC"
SLIDE_W = 16256000
SLIDE_H = 9144000

def emu(inches):
    return Emu(int(inches * 914400))

# ============================================================
# PPT 生成函数
# ============================================================

def add_text_shape(slide, text, x, y, w, h, size=14, bold=False,
                  color=NAVY, align=PP_ALIGN.LEFT, font=FONT):
    tb = slide.shapes.add_textbox(emu(x), emu(y), emu(w), emu(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = Pt(8)
    tf.margin_right = Pt(8)
    tf.margin_top = Pt(4)
    tf.margin_bottom = Pt(4)
    lines = text.split("\n")
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        run = p.add_run()
        run.text = line
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.color.rgb = color
        run.font.name = font
    return tb


def add_rect_shape(slide, x, y, w, h, fill_color, line_color=None):
    s = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, emu(x), emu(y), emu(w), emu(h))
    s.fill.solid()
    s.fill.fore_color.rgb = fill_color
    if line_color:
        s.line.color.rgb = line_color
        s.line.width = Pt(1)
    else:
        s.line.fill.background()
    s.shadow.inherit = False
    return s


def add_card_shape(slide, x, y, w, h, fill=WHITE, border=CARD, radius_idx=0.08):
    s = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, emu(x), emu(y), emu(w), emu(h))
    s.adjustments[0] = radius_idx
    s.fill.solid()
    s.fill.fore_color.rgb = fill
    if border:
        s.line.color.rgb = border
        s.line.width = Pt(0.75)
    else:
        s.line.fill.background()
    s.shadow.inherit = False
    return s


def add_bg_slide(prs):
    """添加一张带浅灰背景的幻灯片"""
    blank = prs.slide_layouts[6]
    slide = prs.slides.add_slide(blank)
    # 背景
    bg = add_rect_shape(slide, 0, 0, 17.8, 10, LBG2)
    # 置底
    spTree = slide.shapes._spTree
    spTree.remove(bg._element)
    spTree.insert(2, bg._element)
    return slide


def add_table_slide(prs, data, col_widths, font_size=10):
    """添加带数据的表格"""
    rows = len(data)
    cols = len(data[0])
    tbl_shape = prs.slides[-1].shapes.add_table(
        rows, cols, emu(0.6), emu(0), emu(16.6), emu(3))
    tbl = tbl_shape.table
    total = sum(col_widths)
    for i, cw in enumerate(col_widths):
        tbl.columns[i].width = emu(16.6 * cw / total)
    for r in range(rows):
        tbl.rows[r].height = emu(3 / rows)
        for c in range(cols):
            cell = tbl.cell(r, c)
            cell.margin_left = Pt(6)
            cell.margin_right = Pt(6)
            cell.margin_top = Pt(2)
            cell.margin_bottom = Pt(2)
            tf = cell.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER if c > 0 else PP_ALIGN.LEFT
            run = p.add_run()
            run.text = str(data[r][c])
            run.font.size = Pt(font_size)
            run.font.name = FONT
            if r == 0:
                run.font.bold = True
                run.font.color.rgb = WHITE
                cell.fill.solid()
                cell.fill.fore_color.rgb = NAVY
            else:
                run.font.color.rgb = NAVY
                cell.fill.solid()
                cell.fill.fore_color.rgb = LBG2 if r % 2 == 0 else WHITE
    return tbl_shape


def generate_ppt(data, company, scheme_label):
    """生成PPT文件，返回BytesIO"""
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H

    # ---- 第1页：投资概览 ----
    s1 = add_bg_slide(prs)

    # 顶部装饰线
    add_rect_shape(s1, 0, 0, 17.8, 0.08, GREEN)
    add_rect_shape(s1, 0, 0.1, 17.8, 0.03, GOLD)

    # 标题
    add_text_shape(s1, f"{company} · 项目投资测算", 0.6, 0.35, 16, 0.8,
                   size=28, bold=True, color=NAVY)

    # 四宫格
    cw, ch, gap = 3.9, 1.7, 0.22
    sy = 1.7
    cards = [
        (0.6, "装机容量", f"{data['capacity_kw']:.2f}", "千瓦 kW", NAVY),
        (0.6+cw+gap, "投资单价", f"{data['unit_price']:.2f}", "元/瓦", ORANGE),
        (0.6+2*(cw+gap), "优惠投资总价", f"{data['total_invest']:.1f}", "万元（含税9%）", GREEN),
        (0.6+3*(cw+gap), "安装方式", scheme_label, f"年发电量 {data['annual_gen']:.1f} 万度", SKY),
    ]
    for sx, lbl, val, unit, col in cards:
        c = add_card_shape(s1, sx, sy, cw, ch, fill=LBG, border=col)
        add_text_shape(s1, lbl, sx+0.15, sy+0.1, cw-0.2, 0.35, size=11, color=GREY)
        add_text_shape(s1, val, sx+0.15, sy+0.42, cw-0.2, 0.7, size=24, bold=True, color=col)
        add_text_shape(s1, unit, sx+0.15, sy+ch-0.45, cw-0.2, 0.35, size=10, color=GREY)

    # 收益三卡片
    ry = 3.7
    rw = (16.6 - 2*0.25) / 3
    rdata = [
        (0.6, "业主消纳比例", f"{int(data['utilization']*100)}%",
         f"每年自用电量 {data['annual_gen']*data['utilization']:.1f} 万度", SKY),
        (0.6+rw+0.25, "年综合收益", f"{data['annual_rev']:.1f} 万元",
         f"25年累计收益 {data['cum25']:.1f} 万元", GREEN),
        (0.6+2*(rw+0.25), "投资回本周期", f"{data['payback']:.2f} 年",
         f"回本后每年净收益 {data['annual_rev']:.1f} 万元", ORANGE),
    ]
    for rx, lbl, val, sub, col in rdata:
        c = add_card_shape(s1, rx, ry, rw, 1.6, fill=WHITE, border=col)
        add_text_shape(s1, lbl, rx+0.18, ry+0.12, rw-0.3, 0.35, size=11, color=GREY)
        add_text_shape(s1, val, rx+0.18, ry+0.45, rw-0.3, 0.7, size=26, bold=True, color=col)
        add_text_shape(s1, sub, rx+0.18, ry+1.2, rw-0.3, 0.35, size=10, color=GREY)

    # 25年表格
    add_text_shape(s1, "25年发电量与收益预测（关键年份）", 0.6, 5.55, 8, 0.4,
                   size=13, bold=True, color=NAVY)

    show_y = [1, 2, 3, 5, 10, 15, 20, 25]
    tbl_data = [["年份", "总发电量(万度)", "自用电量(万度)", "年收益(万元)", "累计收益(万元)"]]
    for yd in data["years"]:
        if yd["year"] in show_y:
            tbl_data.append([
                f"第{yd['year']}年",
                f"{yd['gen']:.2f}",
                f"{yd['self_use']:.2f}",
                f"{yd['rev']:.2f}",
                f"{yd['cum_rev']:.1f}",
            ])
    add_table_slide(prs, tbl_data, [1, 1, 1, 1, 1])

    # 底部说明
    note = ("计算：总投资=容量×单价×0.1；年发电量=容量×小时÷10000；"
            "年收益=发电量×电价×(0.55+0.45×消纳)；首年衰减2%，第2-25年衰减0.3%/年")
    add_text_shape(s1, note, 0.6, 9.2, 16.6, 0.6, size=9, color=GREY)

    # 底部信息栏
    add_rect_shape(s1, 0, 9.5, 17.8, 0.5, DARK)
    add_text_shape(s1, "福建鑫科新能源科技有限公司", 0.6, 9.55, 10, 0.4, size=10, color=GREY)

    # ---- 第2页：25年综合价值展望 ----
    s2 = add_bg_slide(prs)
    add_rect_shape(s2, 0, 0, 17.8, 0.08, ACCENT)
    add_text_shape(s2, f"{company} · 25年综合价值展望", 0.6, 0.35, 16, 0.8,
                   size=28, bold=True, color=NAVY)

    # 柱状图（发电量走势）
    lw = 16.6 * 0.55
    add_text_shape(s2, "发电量与收益走势（每5年）", 0.6, 1.5, lw, 0.4, size=13, bold=True, color=NAVY)

    milestones = [yd for yd in data["years"] if yd["year"] in (1, 5, 10, 15, 20, 25)]
    max_g = max(m["gen"] for m in milestones)
    bar_area_h = 4.5
    n = len(milestones)
    bw = lw / n * 0.45
    bx0 = 0.6 + (lw - n*bw) / 2

    for i, m in enumerate(milestones):
        bx = bx0 + i * bw
        bh = bar_area_h * (m["gen"] / max_g) * 0.8
        by = 5.8 - bh
        bar = add_rect_shape(s2, bx, by, bw*0.9, bh, GREEN)
        add_text_shape(s2, f"{m['gen']:.1f}", bx-0.1, by-0.35, bw+0.2, 0.3,
                       size=9, bold=True, color=NAVY, align=PP_ALIGN.CENTER)
        add_text_shape(s2, f"第{m['year']}年", bx-0.1, 5.85, bw+0.2, 0.3,
                       size=9, color=GREY, align=PP_ALIGN.CENTER)
        add_text_shape(s2, f"{m['cum_rev']:.0f}万", bx-0.1, 6.15, bw+0.2, 0.3,
                       size=8, color=SKY, align=PP_ALIGN.CENTER)

    # 右侧节能减排
    rx = 0.6 + lw + 0.4
    rw2 = 17.8 - lw - 1.0

    add_text_shape(s2, "节能减排效益（25年累计）", rx, 1.5, rw2, 0.4,
                   size=13, bold=True, color=NAVY)

    eco_card = add_card_shape(s2, rx, 2.0, rw2, 1.6, fill=LBG, border=ACCENT)
    add_text_shape(s2, "等效减少 CO₂ 排放", rx+0.2, 2.1, rw2-0.4, 0.35, size=11, color=ACCENT)
    add_text_shape(s2, f"{data['co2_saved']:.0f} 吨", rx+0.2, 2.45, rw2-0.4, 0.6,
                   size=22, bold=True, color=ACCENT)
    add_text_shape(s2, f"节约标准煤 {data['coal_saved']:.0f} 吨", rx+0.2, 3.05, rw2-0.4, 0.35, size=10, color=GREY)

    # 亮点
    add_text_shape(s2, "项目投资亮点", rx, 3.85, rw2, 0.4, size=13, bold=True, color=NAVY)
    highlights = [
        ("2年整体电站质保", "高出行业平均水平一倍，质保期内含组件清洁与线路检测"),
        ("超一线龙头品牌", "组件：隆基/晶科/晶澳；逆变器：华为/阳光电源"),
        ("五道防水工艺", "专利级防水夹具，不破坏原屋面结构，滴水不漏"),
        ("终身低成本运维", "过保后运维约2.5分/瓦/年，资产终身高效运转"),
    ]
    hy = 4.35
    for title, desc in highlights:
        hc = add_card_shape(s2, rx, hy, rw2, 1.1, fill=WHITE, border=CARD)
        add_text_shape(s2, title, rx+0.18, hy+0.08, rw2-0.3, 0.35, size=11, bold=True, color=NAVY)
        add_text_shape(s2, desc, rx+0.18, hy+0.45, rw2-0.3, 0.55, size=9, color=GREY)
        hy += 1.2

    note2 = "数据测算依据国家能源局减排系数（标准煤0.328kg/度，CO₂ 0.997kg/度），仅供参考。"
    add_text_shape(s2, note2, 0.6, 9.2, 16.6, 0.6, size=9, color=GREY)
    add_rect_shape(s2, 0, 9.5, 17.8, 0.5, DARK)
    add_text_shape(s2, "福建鑫科新能源科技有限公司", 0.6, 9.55, 10, 0.4, size=10, color=GREY)

    output = io.BytesIO()
    prs.save(output)
    output.seek(0)
    return output


# ============================================================
# Word 生成函数
# ============================================================

def hex_docx(r, g, b):
    return DocxRGB(r, g, b)

NAVY_D  = hex_docx(0x1A, 0x2B, 0x4C)
GREEN_D = hex_docx(0x2E, 0xA9, 0x68)
GREY_D  = hex_docx(0x5A, 0x6B, 0x85)
GREEN2_D = hex_docx(0x0F, 0x6E, 0x56)
WHITE_D = hex_docx(0xFF, 0xFF, 0xFF)


def set_cell_shading(cell, fill_hex):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = etree.SubElement(tcPr, qn('w:shd'))
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), fill_hex)
    tcPr.append(shd)


def generate_word(data, params):
    """生成Word文档"""
    doc = Document()
    sec = doc.sections[0]
    sec.top_margin = DocxCm(2.5)
    sec.bottom_margin = DocxCm(2.5)
    sec.left_margin = DocxCm(2.5)
    sec.right_margin = DocxCm(2.5)

    company = params['company']
    scheme_label = "阳光棚安装" if params['scheme'] == "阳光棚" else "整列式安装"

    def heading(text, size=16):
        p = doc.add_paragraph()
        run = p.add_run(text)
        run.font.size = DocxPt(size)
        run.font.bold = True
        run.font.color.rgb = NAVY_D
        run.font.name = "Noto Sans CJK SC"
        return p

    def para(text, size=11, color=None, bold=False, italic=False):
        p = doc.add_paragraph()
        run = p.add_run(text)
        run.font.size = DocxPt(size)
        run.font.bold = bold
        run.font.italic = italic
        if color:
            run.font.color.rgb = color
        run.font.name = "Noto Sans CJK SC"
        return p

    # ---- 封面 ----
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("光伏项目投资建议书")
    run.font.size = DocxPt(28)
    run.font.bold = True
    run.font.color.rgb = NAVY_D
    run.font.name = "Noto Sans CJK SC"

    p2 = doc.add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run2 = p2.add_run(company)
    run2.font.size = DocxPt(20)
    run2.font.color.rgb = GREY_D
    run2.font.name = "Noto Sans CJK SC"

    para("福建鑫科新能源科技有限公司", size=14, color=GREY_D)
    para("鑫科新能源｜省心更省钱", size=12, color=GREEN_D, italic=True)
    doc.add_page_break()

    # ---- 一、项目投资概览 ----
    heading("一、项目投资概览", 15)
    para(f"本测算基于 {company} 屋顶分布式光伏项目，数据由鑫科新能源标准测算模型生成，实际数值以现场踏勘结果为准。",
         size=10, color=GREY_D, italic=True)

    rows_data = [
        ["装机容量", f"{params['capacity']:.2f} kW"],
        ["投资单价", f"{params['price']:.2f} 元/瓦（全防水安装）"],
        ["优惠投资总价", f"{data['total_invest']:.1f} 万元（含税9%）"],
        ["国网平均电价", f"{params['grid_price']:.2f} 元/度"],
        ["年可利用小时数", f"{params['hours']} 小时"],
        ["安装方式", scheme_label],
        ["业主消纳比例", f"{int(params['utilization']*100)}%"],
        ["年发电量", f"{data['annual_gen']:.1f} 万度"],
        ["年综合收益", f"{data['annual_rev']:.1f} 万元"],
        ["投资回本周期", f"{data['payback']:.2f} 年"],
        ["25年累计收益", f"{data['cum25']:.1f} 万元"],
    ]
    tbl1 = doc.add_table(rows=len(rows_data), cols=2)
    tbl1.style = 'Table Grid'
    tbl1.alignment = WD_TABLE_ALIGNMENT.CENTER
    for ri, (k, v) in enumerate(rows_data):
        tbl1.rows[ri].cells[0].text = k
        tbl1.rows[ri].cells[1].text = v
        for ci in range(2):
            p_cell = tbl1.rows[ri].cells[ci].paragraphs[0]
            p_cell.alignment = WD_ALIGN_PARAGRAPH.LEFT
            run = p_cell.runs[0] if p_cell.runs else p_cell.add_run()
            run.font.size = DocxPt(10)
            run.font.name = "Noto Sans CJK SC"
            if ci == 0:
                run.font.color.rgb = GREY_D
            elif ri == 8:  # 年综合收益高亮
                run.font.color.rgb = GREEN2_D
                run.font.bold = True
            else:
                run.font.color.rgb = NAVY_D

    doc.add_paragraph()

    # ---- 二、25年收益预测 ----
    heading("二、25年发电量与收益预测（关键年份）", 15)
    show_y = [1, 2, 3, 5, 10, 15, 20, 25]
    tbl2 = doc.add_table(rows=1+len(show_y), cols=5)
    tbl2.style = 'Table Grid'
    tbl2.alignment = WD_TABLE_ALIGNMENT.CENTER
    headers2 = ["年份", "总发电量(万度)", "自用电量(万度)", "年收益(万元)", "累计收益(万元)"]
    for ci, h in enumerate(headers2):
        cell = tbl2.rows[0].cells[ci]
        cell.text = h
        set_cell_shading(cell, "1A2B4C")
        p_h = cell.paragraphs[0]
        p_h.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p_h.runs[0]
        r.font.bold = True
        r.font.color.rgb = WHITE_D
        r.font.size = DocxPt(9)
        r.font.name = "Noto Sans CJK SC"

    for ri, y in enumerate(show_y):
        yd = data["years"][y-1]
        row_data = [
            f"第{y}年",
            f"{yd['gen']:.2f}",
            f"{yd['self_use']:.2f}",
            f"{yd['rev']:.2f}",
            f"{yd['cum_rev']:.1f}",
        ]
        for ci, val in enumerate(row_data):
            cell = tbl2.rows[ri+1].cells[ci]
            cell.text = val
            p_c = cell.paragraphs[0]
            p_c.alignment = WD_ALIGN_PARAGRAPH.CENTER if ci > 0 else WD_ALIGN_PARAGRAPH.LEFT
            r = p_c.runs[0]
            r.font.size = DocxPt(9)
            r.font.name = "Noto Sans CJK SC"
            r.font.color.rgb = NAVY_D

    para("计算公式说明：总投资(万元)=装机容量(kW)×单价(元/瓦)×0.1；"
          "年发电量=装机容量×年可利用小时数÷10000；"
          "年收益=年发电量×国网电价×(0.55+0.45×消纳比例)；"
          "首年衰减2%，第2-25年每年衰减0.3%。",
          size=9, color=GREY_D, italic=True)

    doc.add_paragraph()

    # ---- 三、节能减排 ----
    heading("三、节能减排效益", 15)
    tbl3 = doc.add_table(rows=3, cols=2)
    tbl3.style = 'Table Grid'
    tbl3.alignment = WD_TABLE_ALIGNMENT.CENTER
    env_rows = [
        ("指标", "25年累计"),
        ("等效减少 CO₂ 排放", f"{data['co2_saved']:.0f} 吨"),
        ("节约标准煤", f"{data['coal_saved']:.0f} 吨"),
    ]
    for ri, (k, v) in enumerate(env_rows):
        tbl3.rows[ri].cells[0].text = k
        tbl3.rows[ri].cells[1].text = v
        for ci in range(2):
            p_c = tbl3.rows[ri].cells[ci].paragraphs[0]
            p_c.alignment = WD_ALIGN_PARAGRAPH.LEFT
            r = p_c.runs[0]
            r.font.size = DocxPt(10)
            r.font.name = "Noto Sans CJK SC"
            if ri == 0:
                r.font.bold = True
                r.font.color.rgb = WHITE_D
                set_cell_shading(tbl3.rows[ri].cells[ci], "1A2B4C")
            elif ci == 1:
                r.font.color.rgb = GREEN2_D
                r.font.bold = True
            else:
                r.font.color.rgb = NAVY_D

    para("数据测算依据国家能源局减排系数（标准煤 0.328kg/度，CO₂ 0.997kg/度），仅供参考。",
          size=9, color=GREY_D, italic=True)

    doc.add_paragraph()

    # ---- 四、项目投资亮点 ----
    heading("四、项目投资亮点", 15)
    highlights = [
        ("2年整体电站质保", "高出行业平均水平一倍，质保期内含组件深度清洁（每年2次）与每月线路全面检测，承诺48小时内响应处理故障。"),
        ("超一线龙头品牌", "光伏组件选用隆基（LONGi）、晶科（Jinko）、晶澳（JA Solar）；逆变器选用华为（Sungrow）。"),
        ("五道防水工艺", "深层封堵、焊缝全覆盖、平面密封、砂浆填平，管墩加固——专利级防水夹具，不破坏原屋面结构，滴水不漏。"),
        ("终身低成本运维", "过保后运维及清洗服务仅按约每年3.5分/瓦（运维）/2.5分/瓦（清洗）收取，确保资产终身高效运转。"),
        ("五星级管家服务", "从意向沟通、现场踏勘、合同签订，电力报装，施工安装到并网验收，智能监控，全周期一站式服务。"),
    ]
    for title, desc in highlights:
        p_h = doc.add_paragraph()
        r1 = p_h.add_run(f"{title}：")
        r1.font.bold = True
        r1.font.color.rgb = NAVY_D
        r1.font.size = DocxPt(10)
        r1.font.name = "Noto Sans CJK SC"
        r2 = p_h.add_run(desc)
        r2.font.color.rgb = GREY_D
        r2.font.size = DocxPt(10)
        r2.font.name = "Noto Sans CJK SC"

    doc.add_paragraph()

    # ---- 五、联系我们 ----
    heading("五、联系我们", 15)
    para("专属顾问：张经理  18367911260", size=13, bold=True, color=NAVY_D)
    para("福建鑫科新能源科技有限公司", size=11, color=GREY_D)

    output = io.BytesIO()
    doc.save(output)
    output.seek(0)
    return output


# ============================================================
# Streamlit 网页界面
# ============================================================

st.set_page_config(page_title="光伏项目建议书生成系统", page_icon="☀️", layout="wide")

st.title("☀️ 光伏项目建议书自动生成系统")
st.markdown("**福建鑫科新能源科技有限公司** | 输入项目参数，一键生成PPT和Word项目建议书")
st.markdown("---")

# ---- 侧边栏参数 ----
with st.sidebar:
    st.header("📋 项目参数设置")

    company = st.text_input("业主企业名称", value="福建XX有限公司")

    col1, col2 = st.columns(2)
    with col1:
        capacity = st.number_input("装机容量(kW)", value=162.54, step=0.01, format="%.2f")
    with col2:
        unit_price = st.number_input("投资单价(元/瓦)", value=2.40, step=0.01, format="%.2f")

    col3, col4 = st.columns(2)
    with col3:
        grid_price = st.number_input("国网电价(元/度)", value=0.73, step=0.01, format="%.2f")
    with col4:
        annual_hours = st.number_input("年利用小时数(h)", value=1200, step=10)

    utilization = st.slider("消纳比例(%)", min_value=10, max_value=100, value=95, step=5) / 100
    scheme = st.radio("安装方式", ["阵列式", "阳光棚"], index=0)

    st.markdown("---")
    st.markdown("**📌 计算公式**")
    st.caption("总投资=容量×单价×0.1 | 年发电量=容量×小时÷10000 | 年收益=发电量×电价×(0.55+0.45×消纳)")

# ---- 计算 ----
params = {
    'company': company,
    'capacity': capacity,
    'price': unit_price,
    'grid_price': grid_price,
    'hours': annual_hours,
    'utilization': utilization,
    'scheme': scheme,
}
data = calc_proposal(capacity, unit_price, grid_price, annual_hours, utilization, scheme)
scheme_label = "阳光棚安装" if scheme == "阳光棚" else "整列式安装"

# ---- 核心指标 ----
st.subheader(f"📊 {company} 光伏项目测算结果")

m1, m2, m3, m4 = st.columns(4)
with m1:
    st.metric("🏭 装机容量", f"{data['capacity_kw']:.2f} kW")
    st.metric("💰 总投资额", f"{data['total_invest']:.1f} 万元")
with m2:
    st.metric("⚡ 年发电量", f"{data['annual_gen']:.2f} 万度")
    st.metric("🔌 国网电价", f"{data['grid_price']} 元/度")
with m3:
    st.metric("💹 年综合收益", f"{data['annual_rev']:.1f} 万元/年")
    st.metric("⏱️ 回本周期", f"{data['payback']:.2f} 年")
with m4:
    st.metric("📈 消纳比例", f"{int(utilization*100)}%")
    st.metric("📉 25年累计收益", f"{data['cum25']:.1f} 万元")

st.markdown("---")

# ---- 25年数据表 ----
st.subheader("📅 25年发电量与收益预测（关键年份）")

show_y = [1, 2, 3, 5, 10, 15, 20, 25]
df_years = pd.DataFrame([
    {
        "年份": f"第{y}年",
        "发电量(万度)": f"{data['years'][y-1]['gen']:.3f}",
        "自用电量(万度)": f"{data['years'][y-1]['self_use']:.3f}",
        "年收益(万元)": f"{data['years'][y-1]['rev']:.2f}",
        "累计收益(万元)": f"{data['years'][y-1]['cum_rev']:.1f}",
    }
    for y in show_y
])
st.dataframe(df_years, use_container_width=True, hide_index=True)

st.markdown("---")

# ---- 生成项目书 ----
st.subheader("📄 生成项目建议书")

col_ppt, col_word = st.columns(2)

with col_ppt:
    st.markdown("**📊 PPT演示格式**")
    if st.button("📥 生成PPT项目书", type="primary", use_container_width=True):
        with st.spinner("正在生成PPT..."):
            ppt_io = generate_ppt(data, company, scheme_label)
            st.success("✅ PPT生成成功！")
            st.download_button(
                label="⬇️ 下载PPT文件",
                data=ppt_io,
                file_name=f"{company}_{capacity}kW_光伏项目建议书.pptx",
                mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                use_container_width=True
            )

with col_word:
    st.markdown("**📝 Word文档格式**")
    if st.button("📥 生成Word项目书", type="primary", use_container_width=True):
        with st.spinner("正在生成Word文档..."):
            word_io = generate_word(data, params)
            st.success("✅ Word文档生成成功！")
            st.download_button(
                label="⬇️ 下载Word文件",
                data=word_io,
                file_name=f"{company}_{capacity}kW_光伏项目建议书.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True
            )

st.markdown("---")
st.caption("💡 说明：首年衰减2%，第2-25年每年衰减0.3%。数据仅供参考，实际以现场踏勘为准。")
