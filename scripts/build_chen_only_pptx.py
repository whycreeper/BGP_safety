# -*- coding: utf-8 -*-
"""
编译生成第二部分（传统机器学习、数据与评估比较，3 分钟精简版 4 页）答辩 PPT：
    陈纪东部分_传统机器学习与数据评估比较.pptx

运行方式（在仓库根目录执行）：
    python3 scripts/draw_chen_figures.py
    python3 scripts/build_chen_only_pptx.py
"""

import os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.xmlchemy import OxmlElement

THU_PURPLE = RGBColor(0x66, 0x08, 0x74)
THU_PURPLE_LIGHT = RGBColor(0xF6, 0xF0, 0xF8)
THU_PURPLE_BORDER = RGBColor(0xD5, 0xBD, 0xDC)
THU_PURPLE_ROW = RGBColor(0xF8, 0xF3, 0xFA)

DARK_TEXT = RGBColor(0x1F, 0x1F, 0x1F)
BODY_TEXT = RGBColor(0x30, 0x30, 0x30)
MUTED_TEXT = RGBColor(0x66, 0x66, 0x66)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)

CARD_GRAY = RGBColor(0xF6, 0xF7, 0xF9)
CARD_BORDER = RGBColor(0xDC, 0xDF, 0xE6)
DIVIDER_GRAY = RGBColor(0xE6, 0xE6, 0xEC)

SUBTLE_BLUE_BG = RGBColor(0xF0, 0xF5, 0xFA)
SUBTLE_BLUE_BD = RGBColor(0xBD, 0xD2, 0xE8)

FONT_MAIN = "Microsoft YaHei"
TOTAL_SLIDES = 4


def set_run_font(run, font_size, bold=False, color=DARK_TEXT, font_name=FONT_MAIN):
    """统一绑定西文与东亚中文字体标签及 zh-CN 避头尾语言属性。"""
    run.font.name = font_name
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.color.rgb = color

    rPr = run._r.get_or_add_rPr()
    rPr.set("lang", "zh-CN")
    rPr.set("altLang", "en-US")
    for tag in ("a:latin", "a:ea", "a:cs"):
        el = rPr.find(f"{{{rPr.nsmap['a']}}}{tag.split(':')[1]}")
        if el is None:
            el = OxmlElement(tag)
            rPr.append(el)
        el.set("typeface", font_name)


def apply_kinsoku(p):
    p._pPr.set("eaLnBrk", "1")
    p._pPr.set("hangingPunct", "1")


def set_cell_border(cell, border_color="DCDFE6", width_pt=0.75):
    tcPr = cell._tc.get_or_add_tcPr()
    w = str(int(width_pt * 12700))
    for edge in ("lnL", "lnR", "lnT", "lnB"):
        old = tcPr.find(f"{{http://schemas.openxmlformats.org/drawingml/2006/main}}{edge}")
        if old is not None:
            tcPr.remove(old)
        ln = OxmlElement(f"a:{edge}")
        ln.set("w", w)
        ln.set("cap", "flat")
        ln.set("cmpd", "sng")
        ln.set("algn", "ctr")
        solid = OxmlElement("a:solidFill")
        srgb = OxmlElement("a:srgbClr")
        srgb.set("val", border_color)
        solid.append(srgb)
        ln.append(solid)
        tcPr.append(ln)


def add_textbox(slide, left, top, width, height, text, font_size=14.0, bold=False,
                color=DARK_TEXT, align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.TOP, line_spacing=1.28):
    tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = Inches(0.04)
    tf.margin_right = Inches(0.04)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)

    for idx, line in enumerate(text.split("\n")):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        apply_kinsoku(p)
        p.alignment = align
        p.line_spacing = line_spacing
        if idx > 0:
            p.space_before = Pt(3)
        r = p.add_run()
        r.text = line
        set_run_font(r, font_size, bold=bold, color=color)
    return tb


def add_header(slide, section_kicker, title, subtitle, page_num):
    bar = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(0.68), Inches(0.45), Inches(0.10), Inches(0.64)
    )
    bar.fill.solid()
    bar.fill.fore_color.rgb = THU_PURPLE
    bar.line.fill.background()
    bar.shadow.inherit = False

    add_textbox(slide, 0.92, 0.37, 9.25, 0.52, title,
                font_size=25.5, bold=True, color=DARK_TEXT)
    add_textbox(slide, 0.92, 0.89, 11.75, 0.35, subtitle,
                font_size=13.8, bold=False, color=MUTED_TEXT)

    add_textbox(slide, 9.45, 0.45, 3.20, 0.35, f"{section_kicker}   |   {page_num} / {TOTAL_SLIDES}",
                font_size=12.5, bold=False, color=MUTED_TEXT, align=PP_ALIGN.RIGHT)

    line = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(0.68), Inches(1.30), Inches(11.97), Inches(0.015)
    )
    line.fill.solid()
    line.fill.fore_color.rgb = DIVIDER_GRAY
    line.line.fill.background()
    line.shadow.inherit = False


def add_footer(slide, text):
    add_textbox(slide, 0.68, 7.03, 11.97, 0.30, text,
                font_size=10.2, bold=False, color=MUTED_TEXT, line_spacing=1.15)


def add_structured_card(slide, left, top, width, height, title, items,
                        fill_color=CARD_GRAY, border_color=CARD_BORDER,
                        title_color=THU_PURPLE, title_size=15.0, body_size=12.0,
                        space_after_item=7, pad_x=0.18, pad_y=0.14, pad_bottom=0.10,
                        bullet_prefix="• ", valign=MSO_ANCHOR.TOP, line_spacing=1.22,
                        title_space_after=6):
    rect = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        Inches(left), Inches(top), Inches(width), Inches(height)
    )
    rect.adjustments[0] = 0.03
    rect.fill.solid()
    rect.fill.fore_color.rgb = fill_color
    rect.line.color.rgb = border_color
    rect.line.width = Pt(1.25)
    rect.shadow.inherit = False

    tf = rect.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = Inches(pad_x)
    tf.margin_right = Inches(pad_x)
    tf.margin_top = Inches(pad_y)
    tf.margin_bottom = Inches(pad_bottom)

    used = False
    if title:
        p = tf.paragraphs[0]
        used = True
        apply_kinsoku(p)
        p.alignment = PP_ALIGN.LEFT
        p.space_after = Pt(title_space_after)
        r = p.add_run()
        r.text = title
        set_run_font(r, title_size, bold=True, color=title_color)

    for idx, item in enumerate(items):
        p = tf.paragraphs[0] if not used else tf.add_paragraph()
        used = True
        apply_kinsoku(p)
        p.alignment = PP_ALIGN.LEFT
        p.line_spacing = line_spacing
        p.space_after = Pt(space_after_item if idx < len(items) - 1 else 0)

        if isinstance(item, tuple):
            lead, desc = item
            r1 = p.add_run()
            r1.text = f"{bullet_prefix}{lead}：" if desc else f"{bullet_prefix}{lead}"
            set_run_font(r1, body_size, bold=True, color=DARK_TEXT)
            if desc:
                r2 = p.add_run()
                r2.text = desc
                set_run_font(r2, body_size, bold=False, color=BODY_TEXT)
        else:
            r = p.add_run()
            r.text = item
            is_hi = item.startswith("→")
            set_run_font(r, body_size, bold=is_hi, color=THU_PURPLE if is_hi else BODY_TEXT)
    return rect


def add_stage_pill(slide, left, top, width, height, stage_title, stage_desc, highlight=False):
    rect = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height)
    )
    rect.adjustments[0] = 0.08
    rect.fill.solid()
    rect.fill.fore_color.rgb = THU_PURPLE_LIGHT if highlight else CARD_GRAY
    rect.line.color.rgb = THU_PURPLE_BORDER if highlight else CARD_BORDER
    rect.line.width = Pt(1.25)
    rect.shadow.inherit = False

    tf = rect.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Inches(0.16)
    tf.margin_right = Inches(0.16)
    tf.margin_top = Inches(0.08)
    tf.margin_bottom = Inches(0.08)

    p1 = tf.paragraphs[0]
    apply_kinsoku(p1)
    p1.alignment = PP_ALIGN.LEFT
    p1.space_after = Pt(3)
    r1 = p1.add_run()
    r1.text = stage_title
    set_run_font(r1, 13.6, bold=True, color=THU_PURPLE)

    p2 = tf.add_paragraph()
    apply_kinsoku(p2)
    p2.alignment = PP_ALIGN.LEFT
    p2.line_spacing = 1.18
    r2 = p2.add_run()
    r2.text = stage_desc
    set_run_font(r2, 11.4, bold=False, color=BODY_TEXT)
    return rect


def add_accent_banner(slide, left, top, width, height, lead_text, body_text,
                      bg_color=SUBTLE_BLUE_BG, bd_color=SUBTLE_BLUE_BD,
                      stripe_color=THU_PURPLE, font_size=13.2):
    box = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height)
    )
    box.adjustments[0] = 0.04
    box.fill.solid()
    box.fill.fore_color.rgb = bg_color
    box.line.color.rgb = bd_color
    box.line.width = Pt(1.2)
    box.shadow.inherit = False

    stripe = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(0.11), Inches(height)
    )
    stripe.fill.solid()
    stripe.fill.fore_color.rgb = stripe_color
    stripe.line.fill.background()
    stripe.shadow.inherit = False

    tb = slide.shapes.add_textbox(
        Inches(left + 0.24), Inches(top + 0.08), Inches(width - 0.36), Inches(height - 0.16)
    )
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Inches(0.02)
    tf.margin_right = Inches(0.02)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)

    p = tf.paragraphs[0]
    apply_kinsoku(p)
    p.alignment = PP_ALIGN.LEFT
    p.line_spacing = 1.28
    r1 = p.add_run()
    r1.text = lead_text
    set_run_font(r1, font_size, bold=True, color=THU_PURPLE)
    r2 = p.add_run()
    r2.text = body_text
    set_run_font(r2, font_size, bold=False, color=DARK_TEXT)
    return box


def add_arrow(slide, left, top, w=0.26, h=0.24):
    arr = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(left), Inches(top), Inches(w), Inches(h))
    arr.fill.solid()
    arr.fill.fore_color.rgb = THU_PURPLE_BORDER
    arr.line.fill.background()
    arr.shadow.inherit = False
    return arr


def add_styled_table(slide, left, top, width, height, headers, rows, col_widths,
                     header_font=11.4, body_font=10.5, bold_col0=True, highlight_last_row=False):
    n_rows = len(rows) + 1
    n_cols = len(headers)
    table_shape = slide.shapes.add_table(n_rows, n_cols, Inches(left), Inches(top), Inches(width), Inches(height))
    tbl = table_shape.table

    for idx, cw in enumerate(col_widths):
        tbl.columns[idx].width = Inches(cw)

    for c_idx, h_text in enumerate(headers):
        cell = tbl.cell(0, c_idx)
        cell.fill.solid()
        cell.fill.fore_color.rgb = THU_PURPLE
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        cell.margin_left = Inches(0.08)
        cell.margin_right = Inches(0.08)
        cell.margin_top = Inches(0.05)
        cell.margin_bottom = Inches(0.05)
        set_cell_border(cell, "660874", 0.6)
        p = cell.text_frame.paragraphs[0]
        apply_kinsoku(p)
        p.alignment = PP_ALIGN.LEFT
        p.line_spacing = 1.15
        r = p.add_run()
        r.text = h_text
        set_run_font(r, header_font, bold=True, color=WHITE)

    for r_idx, row_data in enumerate(rows, start=1):
        is_last = (r_idx == len(rows))
        if highlight_last_row and is_last:
            bg = SUBTLE_BLUE_BG
        else:
            bg = WHITE if r_idx % 2 == 1 else THU_PURPLE_ROW
        for c_idx, val in enumerate(row_data):
            cell = tbl.cell(r_idx, c_idx)
            cell.fill.solid()
            cell.fill.fore_color.rgb = bg
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = Inches(0.08)
            cell.margin_right = Inches(0.08)
            cell.margin_top = Inches(0.04)
            cell.margin_bottom = Inches(0.04)
            set_cell_border(cell, "D5BDDC" if (highlight_last_row and is_last) else "DCDFE6", 0.6)
            p = cell.text_frame.paragraphs[0]
            apply_kinsoku(p)
            p.alignment = PP_ALIGN.LEFT
            p.line_spacing = 1.18
            r = p.add_run()
            r.text = val
            is_bold = (c_idx == 0 and bold_col0) or (highlight_last_row and is_last and c_idx in (0, 4))
            color = THU_PURPLE if (c_idx == 0 and bold_col0) else BODY_TEXT
            if highlight_last_row and is_last and c_idx == 4:
                color = THU_PURPLE
            set_run_font(r, body_font, bold=is_bold, color=color)

    return table_shape


def add_notes(slide, text):
    slide.notes_slide.notes_text_frame.text = text


def build_deck(out_path, fig_dir):
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.50)
    blank = prs.slide_layouts[6]

    # =========================================================================
    # SLIDE 1: 传统机器学习演进：从时间片统计到细粒度事件
    # =========================================================================
    s1 = prs.slides.add_slide(blank)
    add_header(
        s1,
        "传统机器学习演进",
        "传统机器学习演进：从时间片统计到真实事件",
        "脱离拥有者私有真值后，早期宏观时间片分类跨事件泛化脆弱，推动方法转向图特征与细粒度事件判别",
        1
    )

    # Compact 3-stage top ribbon
    pw = 3.74
    pg = 0.375
    pills = [
        ("① 更新统计分片 (2005–2014)", "小波/通告量/路径长度 · MineNet'05、HPSR/ICMLC'12、SMC'14", False),
        ("② 图特征与画像 (2019)", "AS 图中心性、5 年前缀画像 · Big-DAMA'19、Testart (IMC'19)", False),
        ("③ 事件特征与路由树 (2022–2025)", "MOAS 关系、新链路特征、路由树 · Themis'22、DFOH'24、Ares'25", True),
    ]
    for i, (pt, pd, hi) in enumerate(pills):
        px = 0.68 + i * (pw + pg)
        add_stage_pill(s1, px, 1.46, pw, 1.06, pt, pd, highlight=hi)
        if i < 2:
            add_arrow(s1, px + pw + 0.055, 1.87)

    # Bottom-left empirical chart
    s1.shapes.add_picture(
        os.path.join(fig_dir, "chen_cross_event_collapse.png"),
        Inches(0.68), Inches(2.70), width=Inches(6.35)
    )

    # Bottom-right concise synthesis card
    add_structured_card(
        s1, 7.20, 2.70, 5.45, 3.68,
        title="早期路线为何难落地，如何转向？",
        items=[
            ("时间片标签过粗",
             "按分钟切分 3 起蠕虫窗口（7,200 分片/事件），仅判“是否震荡”，无法定位受害前缀与恶意 AS，换事件测试指标暴跌"),
            ("AS 图特征过渡 (Big-DAMA'19)",
             "改用 14 维拓扑图特征检测 4 起真实泄漏/劫持（正例仅占 3.8%），SVM 权衡最佳，摆脱纯通告量噪声"),
            ("长期行为画像 (Testart IMC'19)",
             "5 年 52 维特征标记 934 个疑似连续劫持 AS（命中黑名单高 10×），但混入 18 家合法 DDoS 清洗商，仅宜做风险评分"),
            "→ 演进结论：实用检测须下沉到具体 MOAS、新链路或路由树",
        ],
        fill_color=CARD_GRAY, border_color=CARD_BORDER,
        title_size=15.6, body_size=12.1, space_after_item=8, pad_x=0.20, pad_y=0.16,
        line_spacing=1.22, title_space_after=8
    )

    add_footer(s1, "数据出处：Zhang 等 (MineNet'05)；Al-Rousan 等 (HPSR'12 表 VII、ICMLC'12 表 5)；Li 等 (SMC'14 表 V–VI)；Sanchez 等 (Big-DAMA'19)；Testart 等 (IMC'19)。")
    add_notes(
        s1,
        "【讲稿 P1（00:00–00:40）】缺少拥有者私有真值时，传统机器学习成为全网检测的重要路线，经历上方三阶段演进。"
        "早期工作按分钟提取更新量特征在蠕虫数据上分类，但左图表明其跨事件泛化极差：SVM 测 Slammer 有 86.1% F1，换测 Nimda 骤降至 22.2%，正常流量误报两到四成。"
        "2019 年转向 AS 图特征与 5 年行为画像，但后者易误报清洗商。因此近年研究将粒度下沉至具体 MOAS、新链路与路由树。"
    )

    # =========================================================================
    # SLIDE 2: 代表系统突破：Themis、DFOH 与 Ares
    # =========================================================================
    s2 = prs.slides.add_slide(blank)
    add_header(
        s2,
        "代表系统剖析",
        "代表系统突破：Themis、DFOH 与 Ares",
        "从起源冲突前级过滤，到绕过 RPKI-ROV 的伪造新链路判别，再拓展至无新边的路由树聚类",
        2
    )

    w3 = 3.82
    g3 = 0.255
    systems = [
        ("Themis (USENIX'22) · 起源过滤",
         [("机制", "6 类 26 维关系/活跃度特征 + Extra-Trees，前置在 Argus 探测之前"),
          ("收益", "实测召回 99.2%，削减探测开销 56.7%，60 天在线漏报 0.65%"),
          ("边界", "仅检 MOAS 起源劫持，终判仍依赖数据面")],
         CARD_GRAY, CARD_BORDER),
        ("DFOH (NSDI'24) · 新链路判别",
         [("机制", "27 维抗投毒特征（含邻居 PeeringDB）+ 8 档 AS 均衡采样 RF"),
          ("收益", "均衡集 TPR 90.9% / FPR 1.9%，全网仅报 17.5 条/天（≈5 min）"),
          ("边界", "仅监测 300 天新边，复用既有边的 Type-U 召回 0%")],
         CARD_GRAY, CARD_BORDER),
        ("Ares (USENIX'25) · 路由树聚类",
         [("机制", "观测前缀路由树加权编辑距离 + 5 min 增量聚类与 H1–H4 过滤"),
          ("收益", "12 起历史事件全检出；非 Tier-1 召回 97.2%/99.3%，单批 6.33 s"),
          ("边界", "Tier-1 攻击召回骤降；不检 MOAS；需 50 GB 内存")],
         THU_PURPLE_LIGHT, THU_PURPLE_BORDER),
    ]
    for i, (st, sitems, fc, bc) in enumerate(systems):
        sx = 0.68 + i * (w3 + g3)
        add_structured_card(
            s2, sx, 1.44, w3, 2.52,
            title=st, items=sitems,
            fill_color=fc, border_color=bc,
            title_size=14.0, body_size=11.3, space_after_item=6, pad_x=0.16, pad_y=0.14,
            pad_bottom=0.10, line_spacing=1.18, title_space_after=6
        )

    s2.shapes.add_picture(
        os.path.join(fig_dir, "chen_dfoh_ares_benchmark.png"),
        Inches(0.68), Inches(4.08), width=Inches(11.97)
    )

    add_footer(s2, "数据出处：Qin 等 (Themis, USENIX'22 第 5/7 节)；Holterbach 等 (DFOH, NSDI'24 第 6–7 节)；Tao 等 (Ares, USENIX'25 表 4–9，图 b 取精确前缀全体均值)。")
    add_notes(
        s2,
        "【讲稿 P2（00:40–01:30）】近年三套代表系统推动该路线落地：起源劫持上，Themis 用 26 维特征训练 Extra-Trees 过滤合法 MOAS，以 99.2% 召回削减 Argus 过半探测开销。"
        "路径伪造上，DFOH 提取 27 维抗投毒特征判别新 AS 链路；图 a 表明常规随机采样 96% 为边缘边，均衡集 TPR 仅 49.1%（SEAL 更仅 19.3%），改用 8 档均衡采样后达 90.9%，全网日均仅 17.5 条告警。"
        "针对无新边的 Type-U 攻击，Ares 用前缀路由树加权编辑距离聚类与规则过滤，图 b 显示其召回仍达 83.9%–96.5%，而 DFOH 归零；但 Tier-1 攻击仍是盲区。"
    )

    # =========================================================================
    # SLIDE 3: 数据源与评估口径比较：为何分数不能直接排名？
    # =========================================================================
    s3 = prs.slides.add_slide(blank)
    add_header(
        s3,
        "数据与评估比较",
        "数据源与评估口径比较：为何分数不能直接排名？",
        "同一系统换评估集可差 40+ 个百分点，样本粒度、正例定义与外部库噪声决定纸面数字不能横向硬比",
        3
    )

    add_styled_table(
        s3, 0.68, 1.44, 11.97, 2.38,
        headers=["评估分歧维度", "常见实验口径差异", "代表文献实证对比", "对横向比较的影响"],
        rows=[
            ["评估粒度不同",
             "分钟片 / 新链路 / 告警 / 事件",
             "HPSR'12 (7,200 分片) vs DFOH (单边) vs Ares (路由树告警)",
             "时间片高分 ≠ 准确定位前缀与恶意 AS"],
            ["真值与合成偏差",
             "蠕虫窗口 / 仿真注入 / 公开披露",
             "3 起蠕虫 vs 1.8 万合成链路 vs 12 起真实路径劫持",
             "蠕虫偏洪泛；合成依假设；真实偏大事故"],
            ["正例与指标口径",
             "FPR (正常分母) vs 查准率 (告警分母)",
             "Ares 实网 63.0% 查准率中，73.6% (553/751) 为 DDoS 清洗",
             "将清洗计入 TP 或剔除未确认抬高精度"],
            ["采集视野与外部库",
             "单采集器 vs 全局 VPs；IRR/CAIDA 噪声",
             "DFOH：自家均衡集 90.9% vs Ares 单采集器 Type-1 46.9%",
             "视野偏核心、IRR 可投毒、CAIDA 缺 Sibling"],
        ],
        col_widths=[1.62, 2.75, 4.10, 3.50],
        header_font=11.4, body_font=10.5, bold_col0=True
    )

    s3.shapes.add_picture(
        os.path.join(fig_dir, "chen_eval_discrepancy.png"),
        Inches(0.68), Inches(3.96), width=Inches(11.97)
    )

    add_footer(s3, "数据出处：Al-Rousan (HPSR'12)；DFOH (NSDI'24 第 7.1/7.4 节)；Ares (USENIX'25 表 5–7 & 表 10，剔除 467 未确认与 7 实验告警)。")
    add_notes(
        s3,
        "【讲稿 P3（01:30–02:15）】横向调研发现，不同论文分数不可直接排名，存在上方四类口径分歧。"
        "图 a 拆解 Ares 实网 1,666 条告警：剔除 467 条未确认告警后虽报告 63.0% 查准率，但所谓真阳性中 73.6% 实为合法 Anti-DDoS 清洗，疑似劫持仅 20 条。"
        "图 b 看同一套 DFOH：自家均衡集 90.9%，换到 Ares 单采集器仿真 Type-1 跌至 46.9%，Type-U 归零。因此评测必须对齐观测视野与误报负载。"
    )

    # =========================================================================
    # SLIDE 4: 跨范式文献比较矩阵与向深度学习的过渡
    # =========================================================================
    s4 = prs.slides.add_slide(blank)
    add_header(
        s4,
        "文献比较矩阵",
        "跨范式文献比较矩阵与向深度学习的过渡",
        "从检测对象、输入先验、评估基准与告警负载横向对齐三类范式，明确手工特征的表达边界",
        4
    )

    add_styled_table(
        s4, 0.68, 1.46, 11.97, 4.12,
        headers=["范式与代表工作", "检测对象", "核心输入与先验", "评估单位与数据集", "典型表现 / 告警负载", "核心适用边界"],
        rows=[
            ["规则 · Argus / ARTEMIS",
             "起源 / 路径劫持",
             "主动 Ping 或本地私有真值",
             "MOAS / 实时更新",
             "ARTEMIS 秒级零误报",
             "禁探盲区，或仅限拥有者自护"],
            ["传统 ML · Al-Rousan (2012)",
             "路由震荡 / 蠕虫",
             "37 维更新量与路径统计",
             "1 分钟片 / 3 蠕虫",
             "Slammer 86%→Nimda 22%",
             "粗粒度分片，跨事件泛化弱"],
            ["传统 ML · Themis (2022)",
             "起源劫持 (MOAS)",
             "26 维关系特征 + RPKI/IRR",
             "MOAS 对 / 3,708+实网",
             "召回 99.2%，探测降 56.7%",
             "仅起源劫持，终判依赖数据面"],
            ["传统 ML · DFOH (2024)",
             "伪造起源劫持",
             "27 维新链路 + PeeringDB",
             "新 AS 边 / 1.8 万+全年",
             "TPR 90.9%，17.5 条/天",
             "仅监测新链路，Type-U 召回 0%"],
            ["混合结构 · Ares (2025)",
             "全类路径劫持",
             "路由树 WED + CAIDA 关系",
             "5 分钟树 / 12+1,706 仿真",
             "非 Tier-1 97.2%，2.31 条/时",
             "需 50 GB 内存，Tier-1 攻击难检"],
            ["深度与语义 · BEAM / Parade / LLM",
             "劫持 / 泄漏 / 路径",
             "动态图、角色/前缀语义、检索",
             "路由变更 / 实网与事件",
             "→ 见第三部分详析",
             "受采集覆盖、核心 AS 与核查约束"],
        ],
        col_widths=[2.18, 1.48, 2.34, 2.08, 1.97, 1.92],
        header_font=11.4, body_font=10.8, bold_col0=True, highlight_last_row=True
    )

    add_accent_banner(
        s4, 0.68, 5.78, 11.97, 1.08,
        "第二部分结论与下文承接：",
        "传统 ML 与路由树方案已能以可控告警量覆盖 MOAS 与多数路径伪造；"
        "但当异常路径完全复用历史既有链路，或涉及核心中转 AS 的细微策略偏移时，手工边特征逼近上限 —— 下面由第三部分介绍动态图、路由语义与大模型方案。",
        font_size=13.5
    )
    add_footer(s4, "跨三部分代表性文献统一比较矩阵；第一部分详见王天淏文稿，第三部分详见郑嘉宇文稿。")
    add_notes(
        s4,
        "【讲稿 P4（02:15–03:00）】最后用比较矩阵串联三部分：ARTEMIS 秒级零误报但仅限自护；传统 ML 与路由树方案突破私有真值限制，已能以低告警覆盖 MOAS 与多数路径伪造。"
        "但它们强依赖手工特征与外部关系库：一旦路径完全复用既有边，或核心中转 AS 发生细微角色与传播习惯偏移，局部边特征即逼近上限。"
        "下面交由第三部分介绍动态图、路由语义与大模型方案，谢谢！"
    )

    prs.save(out_path)
    print(f"GENERATED_OK: {out_path}")


if __name__ == "__main__":
    base_dir = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    build_deck(
        os.path.join(base_dir, "陈纪东部分_传统机器学习与数据评估比较.pptx"),
        os.path.join(base_dir, "figures"),
    )
