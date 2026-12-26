# -*- coding: utf-8 -*-
"""
编译生成第一部分（背景与问题定义 + 启发式规则与多平面核验）6 页答辩 PPT：
    王天淏部分_背景定义与启发式规则核验.pptx

运行方式（在仓库根目录执行）：
    python scripts/draw_ppt_figures.py
    python scripts/build_wang_only_pptx.py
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

DARK_TEXT = RGBColor(0x1F, 0x1F, 0x1F)
BODY_TEXT = RGBColor(0x30, 0x30, 0x30)
MUTED_TEXT = RGBColor(0x66, 0x66, 0x66)

CARD_GRAY = RGBColor(0xF6, 0xF7, 0xF9)
CARD_BORDER = RGBColor(0xDC, 0xDF, 0xE6)
DIVIDER_GRAY = RGBColor(0xE6, 0xE6, 0xEC)

SUBTLE_BLUE_BG = RGBColor(0xF0, 0xF5, 0xFA)
SUBTLE_BLUE_BD = RGBColor(0xBD, 0xD2, 0xE8)
SUBTLE_WARM_BG = RGBColor(0xFC, 0xF5, 0xEE)
SUBTLE_WARM_BD = RGBColor(0xE6, 0xCA, 0xAA)

FONT_MAIN = "Microsoft YaHei"
TOTAL_SLIDES = 6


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


def add_textbox(slide, left, top, width, height, text, font_size=15.2, bold=False,
                color=DARK_TEXT, align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.TOP, line_spacing=1.35):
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
            p.space_before = Pt(4)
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

    add_textbox(slide, 0.92, 0.37, 9.5, 0.52, title,
                font_size=26.5, bold=True, color=DARK_TEXT)
    add_textbox(slide, 0.92, 0.89, 11.2, 0.35, subtitle,
                font_size=14.2, bold=False, color=MUTED_TEXT)

    add_textbox(slide, 9.20, 0.45, 3.45, 0.35, f"{section_kicker}   |   {page_num} / {TOTAL_SLIDES}",
                font_size=12.5, bold=False, color=MUTED_TEXT, align=PP_ALIGN.RIGHT)

    line = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(0.68), Inches(1.30), Inches(11.97), Inches(0.015)
    )
    line.fill.solid()
    line.fill.fore_color.rgb = DIVIDER_GRAY
    line.line.fill.background()
    line.shadow.inherit = False


def add_structured_card(slide, left, top, width, height, title, items,
                        fill_color=CARD_GRAY, border_color=CARD_BORDER,
                        title_color=THU_PURPLE, title_size=19, body_size=15.0,
                        space_after_item=13, pad_x=0.24, pad_y=0.22, bullet_prefix="• ",
                        valign=MSO_ANCHOR.TOP):
    rect = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        Inches(left), Inches(top), Inches(width), Inches(height)
    )
    rect.adjustments[0] = 0.028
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
    tf.margin_bottom = Inches(0.16)

    used = False
    if title:
        p = tf.paragraphs[0]
        used = True
        apply_kinsoku(p)
        p.alignment = PP_ALIGN.LEFT
        p.space_after = Pt(12)
        r = p.add_run()
        r.text = title
        set_run_font(r, title_size, bold=True, color=title_color)

    for idx, item in enumerate(items):
        p = tf.paragraphs[0] if not used else tf.add_paragraph()
        used = True
        apply_kinsoku(p)
        p.alignment = PP_ALIGN.LEFT
        p.line_spacing = 1.36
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


def add_arrow(slide, left, top, w=0.28, h=0.26):
    arr = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(left), Inches(top), Inches(w), Inches(h))
    arr.fill.solid()
    arr.fill.fore_color.rgb = THU_PURPLE_BORDER
    arr.line.fill.background()
    arr.shadow.inherit = False
    return arr


def add_notes(slide, text):
    slide.notes_slide.notes_text_frame.text = text


def build_deck(out_path, fig1_path):
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.50)
    blank = prs.slide_layouts[6]

    w3 = 3.82
    g3 = 0.255

    # =========================================================================
    # SLIDE 1: 域间路由背景与三类核心异常
    # =========================================================================
    s1 = prs.slides.add_slide(blank)
    add_header(
        s1,
        "背景与问题定义",
        "域间路由背景与三类核心异常",
        "BGP 默认自治域间诚实协作且缺乏内生校验，异常路由通告可迅速引发流量劫持或黑洞",
        1
    )

    s1.shapes.add_picture(fig1_path, Inches(0.82), Inches(1.40), width=Inches(11.69))

    defs = [
        ("起源劫持",
         ["• 未授权 AS 直接冒充目标前缀起源",
          "• 宣告更长子前缀时可截获全球流量"]),
        ("路由泄漏",
         ["• 起源与物理链路均真实存在",
          "• 违背商业无谷原则违规向外导出"]),
        ("路径操纵",
         ["• 保留合法起源，中间捏造虚假边",
          "• 绕过起源校验，缩短跳数诱骗选路"]),
    ]
    for i, (dt, ditem) in enumerate(defs):
        cx = 0.68 + i * (w3 + g3)
        add_structured_card(
            s1, cx, 5.10, w3, 1.94,
            title=dt, items=ditem,
            fill_color=THU_PURPLE_LIGHT if i == 2 else CARD_GRAY,
            border_color=THU_PURPLE_BORDER if i == 2 else CARD_BORDER,
            title_size=18, body_size=14.6, space_after_item=8, pad_x=0.22, pad_y=0.18
        )

    add_notes(s1, "【讲稿 P1】各位老师同学好，作为第一部分，我首先界定域间路由异常的问题背景，随后介绍第一类检测方案——启发式规则与多平面核验。BGP 协议缺乏内生真实性校验，面临三类核心异常：一是未授权 AS 冒充起源的起源劫持（尤其是宣告更长子前缀时会借最长前缀匹配截获全球流量）；二是物理链路真实存在、但违背商业无谷原则违规导出的路由泄漏；三是保留合法起源 AS、但在路径中间捏造虚假邻接边以缩短跳数的路径操纵。")

    # =========================================================================
    # SLIDE 2: 异常检测的现实必要性与核心难点
    # =========================================================================
    s2 = prs.slides.add_slide(blank)
    add_header(
        s2,
        "背景与问题定义",
        "异常检测的现实必要性与核心难点",
        "事前密码学认证无法覆盖路径伪造与路由泄漏，而事中检测需直面良性运维同构与局部视野限制",
        2
    )

    add_structured_card(
        s2, 0.68, 1.58, 5.80, 5.36,
        title="为什么必须依赖事中异常检测？",
        items=[
            ("起源验证 (RPKI-ROV) 存在盲区",
             "仅校验“前缀—起源”绑定，对保留合法起源的路径操纵与路由泄漏无效"),
            ("全路径签名 (BGPsec) 难以落地",
             "逐跳在线签名与验签开销高昂，部分部署下易被绕过，至今未能规模商用"),
            ("日常运维误配置频发",
             "人工编号笔误与过滤缺失难以靠协议杜绝，必须依靠实时异常检测及时止损"),
        ],
        fill_color=CARD_GRAY, border_color=CARD_BORDER,
        title_size=19, body_size=15.0, space_after_item=22, pad_y=0.26
    )

    add_structured_card(
        s2, 6.85, 1.58, 5.80, 5.36,
        title="控制平面异常检测难在哪里？",
        items=[
            ("合法路由变更与攻击高度同构",
             "多宿主切换、流量工程与云端 DDoS 代播均产生新起源或新边，超 90% 属良性"),
            ("公开采集点的拓扑视野不完整",
             "RouteViews / RIPE RIS 集中于核心层，大量边缘对等链路不可见，易漏检局部异常"),
            ("真实确认标签极度稀缺",
             "经运营商公开证实的真实攻击事件仅数十例，相对每日千万级正常更新极端失衡"),
        ],
        fill_color=THU_PURPLE_LIGHT, border_color=THU_PURPLE_BORDER,
        title_size=19, body_size=15.0, space_after_item=22, pad_y=0.26
    )

    add_notes(s2, "【讲稿 P2】既然三类异常危害巨大，为什么不能只靠安全路由协议解决？左边展示了预防协议的缺口：RPKI-ROV 只校验前缀和起源绑定，原理上拦不住路径操纵和路由泄漏；而管全路径的 BGPsec 因计算开销与部署门槛至今没法商用，因此事中实时异常检测不可或缺。但右边也指出了做检测的核心难点：一是日常多宿主切换、流量工程和 DDoS 清洗代播在控制平面上与攻击高度同构；二是公开采集点看不到大量边缘对等链路；三是公开确认的真实攻击样本极度稀缺。")

    # =========================================================================
    # SLIDE 3: 启发式规则与多平面核验：演进概览
    # =========================================================================
    s3 = prs.slides.add_slide(blank)
    add_header(
        s3,
        "启发式规则与多平面核验",
        "启发式规则与多平面核验：演进概览",
        "基于协议规范与运维先验的白盒判据，无需黑盒模型训练，是工业界最早落地且部署最广的路线",
        3
    )

    cw = 3.74
    cg = 0.375
    stages = [
        ("阶段一：纯控制平面规则",
         [("活跃时期", "2006 年起"),
          ("核心判据", "历史窗口与无谷准则"),
          ("代表方案", "PHAS、PGBGP"),
          ("演进瓶颈", "良性同构导致高误报")]),
        ("阶段二：跨平面主动探测",
         [("活跃时期", "2007 – 2012 年"),
          ("核心判据", "终端指纹与连通探测"),
          ("代表方案", "iSPY、Argus"),
          ("演进瓶颈", "禁探网络与透明转发")]),
        ("阶段三：跨层与本地真值",
         [("活跃时期", "2015 – 2019 年"),
          ("核心判据", "TLS 证书与本地真值"),
          ("代表方案", "HEAP、ARTEMIS"),
          ("演进边界", "零误报依赖私有真值")]),
    ]
    for i, (st, sitems) in enumerate(stages):
        sx = 0.68 + i * (cw + cg)
        add_structured_card(
            s3, sx, 1.72, cw, 3.66,
            title=st, items=sitems,
            fill_color=CARD_GRAY if i != 2 else THU_PURPLE_LIGHT,
            border_color=CARD_BORDER if i != 2 else THU_PURPLE_BORDER,
            title_size=18.5, body_size=14.8, space_after_item=16, pad_x=0.22, pad_y=0.26
        )
        if i < 2:
            add_arrow(s3, sx + cw + 0.048, 3.42)

    focus_box = s3.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.68), Inches(5.76), Inches(11.97), Inches(1.16)
    )
    focus_box.adjustments[0] = 0.04
    focus_box.fill.solid()
    focus_box.fill.fore_color.rgb = SUBTLE_BLUE_BG
    focus_box.line.color.rgb = SUBTLE_BLUE_BD
    focus_box.line.width = Pt(1.25)
    focus_box.shadow.inherit = False

    stripe = s3.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(0.68), Inches(5.76), Inches(0.12), Inches(1.16)
    )
    stripe.fill.solid()
    stripe.fill.fore_color.rgb = THU_PURPLE
    stripe.line.fill.background()
    stripe.shadow.inherit = False

    add_textbox(
        s3, 0.98, 5.93, 11.45, 0.84,
        "本节聚焦探讨问题：面对实网超 90% 的合法商业路由变更，\n"
        "上述三阶段方案分别引入了何种“核验证据”来消解误报？每类证据的边界又在哪里？",
        font_size=15.2, bold=True, color=DARK_TEXT, line_spacing=1.35
    )

    add_notes(s3, "【讲稿 P3】基于这一背景，我们来看第一大类方案：启发式规则与多平面核验。它的特点是不依赖黑盒模型训练，直接利用协议规范与运维先验做白盒判别，也是工业界部署最广的一类方案。过去二十年它清晰走过了三个阶段：从纯控制平面新颖性规则，演进到控制加数据平面联合主动探测，再到引入跨层 TLS 证书与拥有者本地权威真值。接下来三页，我们就聚焦回答一个核心问题：面对超过 90% 的合法商业路由变更，这三个阶段分别靠什么新证据把误报压下来，每类证据又卡在什么边界上。")

    # =========================================================================
    # SLIDE 4: 阶段一 —— 纯控制平面规则与同构误报瓶颈
    # =========================================================================
    s4 = prs.slides.add_slide(blank)
    add_header(
        s4,
        "启发式规则与多平面核验",
        "阶段一：纯控制平面规则与同构误报瓶颈",
        "依托被动 BGP 历史窗口、无谷准则或通告突发性捕获异常，但“历史未见”不等于“恶意攻击”",
        4
    )

    add_structured_card(
        s4, 0.68, 1.58, 5.80, 5.36,
        title="控制平面新颖性与策略判据",
        items=[
            ("PHAS (2006)",
             "监测前缀起源与末跳集合变更，实时推送拥有者人工确认"),
            ("Pretty Good BGP (2006)",
             "建立 10 天滑动信任窗，将未见新起源调低优先级隔离 24 小时"),
            ("BogusBGP (2007)",
             "从历史路由学习有向邻接边，以方向一致性等价校验无谷策略违背路径"),
            ("BurstyBGP (2021)",
             "统计更新报文到达间隔的突发性聚簇，识别大规模路由震荡窗口"),
        ],
        fill_color=CARD_GRAY, border_color=CARD_BORDER,
        title_size=19, body_size=14.6, space_after_item=15, pad_y=0.24
    )

    add_structured_card(
        s4, 6.85, 1.58, 5.80, 5.36,
        title="为何陷入误报与漏报困境？",
        items=[
            ("多宿主与流量工程干扰",
             "主备链路切换与细粒度前缀拆解时刻产生合法新子前缀与新邻接边"),
            ("云端 DDoS 清洗代播同构",
             "遇袭时由云清洗商临时宣告客户前缀，控制面表征与起源劫持完全一致"),
            ("低频隐蔽操纵易漏报",
             "单前缀精准路径伪造不引发宏观通告突发，局部观测盲区亦放大边误判"),
            "→ 演进推力：纯控制面缺乏物理终点真值，迫使引入数据平面主动探测",
        ],
        fill_color=SUBTLE_WARM_BG, border_color=SUBTLE_WARM_BD,
        title_size=19, body_size=14.6, space_after_item=15, pad_y=0.24
    )

    add_notes(s4, "【讲稿 P4】第一阶段完全基于被动收集的控制平面报文：PHAS 监测起源变动通知拥有者；Pretty Good BGP 用 10 天滑动窗口把未见起源降级隔离 24 小时；BogusBGP 检查有向边是否违反无谷原则；BurstyBGP 统计报文到达突发性。它们零主动探测开销，但撞上了右侧的瓶颈：多宿主倒换、前缀拆解，尤其是云端 DDoS 清洗商临时代播客户前缀，控制面表现与劫持一模一样；而低频单前缀路径伪造又不触发突发阈值，迫使研究走向阶段二。")

    # =========================================================================
    # SLIDE 5: 阶段二 —— 控制与数据平面联合主动探测
    # =========================================================================
    s5 = prs.slides.add_slide(blank)
    add_header(
        s5,
        "启发式规则与多平面核验",
        "阶段二：控制与数据平面联合主动探测",
        "核心思路：合法切换仍指向同一物理网络实体，真实劫持则导致终端特征分裂或回包黑洞",
        5
    )

    probes = [
        ("终端指纹与路径分叉核验",
         [("代表工作", "Hu & Mao (2007)、Zheng (2007)"),
          ("引入证据", "多点探测比对主机 OS 与时间戳指纹矛盾，或监测跳数突变与参考点路径分叉"),
          ("消歧效果", "有效区分同归属地的多宿主切换与异地冒充劫持")]),
        ("受害域外探不可达签名",
         [("代表工作", "iSPY (2008)"),
          ("引入证据", "前缀拥有者主动向外部中转域发探针，捕获污染区回包被黑洞吞噬的单向断连"),
          ("消歧效果", "无需第三方配合，分钟级区分外部劫持与本地链路故障")]),
        ("跨平面可达相关系数",
         [("代表工作", "Argus (2012)"),
          ("引入证据", "实时计算各观测点控制面切向新起源与数据面 Ping 断连的相关系数指纹"),
          ("消歧效果", "在全局监测视角下定量剥离常规拥塞丢包与良性多宿主")]),
    ]
    for i, (pt, pitems) in enumerate(probes):
        px = 0.68 + i * (w3 + g3)
        add_structured_card(
            s5, px, 1.58, w3, 3.98,
            title=pt, items=pitems,
            fill_color=CARD_GRAY if i != 2 else THU_PURPLE_LIGHT,
            border_color=CARD_BORDER if i != 2 else THU_PURPLE_BORDER,
            title_size=18.5, body_size=14.5, space_after_item=14, pad_x=0.22, pad_y=0.24
        )

    add_structured_card(
        s5, 0.68, 5.82, 11.97, 1.12,
        title=None,
        items=[("阶段二物理证据盲区",
                "目标网段无存活主机或防火墙禁 Ping；合法 Anycast 多地服务器异构；以及攻击者将截获流量透明回传真服务器（中间人窃听）时数据面仍正常可达")],
        fill_color=SUBTLE_WARM_BG, border_color=SUBTLE_WARM_BD,
        body_size=14.5, space_after_item=0, pad_y=0.18, valign=MSO_ANCHOR.MIDDLE
    )

    add_notes(s5, "【讲稿 P5】阶段二通过控制面触发、数据面主动探测来消解歧义：如果是合法切换，数据包最终仍命中同一物理网络；如果是劫持，数据面就会分裂。Hu & Mao 比对多点探测返回的终端 OS 协议栈指纹矛盾；iSPY 由受害拥有者向外发探针捕获成片单向黑洞；清华提出的 Argus 则实时计算各观测点控制面路由切换与数据面 Ping 断连的相关系数指纹。这把误报压低了几个数量级，但底部三类物理盲区无法靠可达性解决：防火墙禁 Ping、Anycast 异构，尤其是攻击者实施中间人透明回传不断流时数据面仍正常可达，迫使阶段三转向跨层证书与本地权威配置。")

    # =========================================================================
    # SLIDE 6: 阶段三 —— 跨层证书取证与本地权威真值核对
    # =========================================================================
    s6 = prs.slides.add_slide(blank)
    add_header(
        s6,
        "启发式规则与多平面核验",
        "阶段三：跨层证书取证与本地权威真值核对",
        "依托密码学证书连续性或拥有者私有配置达成高确凿判定，并确立向后续学习范式过渡的分水岭",
        6
    )

    add_structured_card(
        s6, 0.68, 1.56, 5.80, 3.98,
        title="第三方跨层知识与密码学证书取证",
        items=[
            ("HEAP (2016)",
             "结合 IRR 注册库组织关系，核验异常前后目标服务 TLS 证书公钥是否连续，证伪良性迁移"),
            ("HijackClass (2019)",
             "引入 AS Hegemony 路径依赖度与编辑距离规则，区分运维输入笔误与伪造路径"),
            ("证据边界",
             "IRR 记录常陈旧失真，未部署 HTTPS/TLS 业务的前缀存在取证空白"),
        ],
        fill_color=CARD_GRAY, border_color=CARD_BORDER,
        title_size=18.5, body_size=14.5, space_after_item=14, pad_y=0.22
    )

    add_structured_card(
        s6, 6.85, 1.56, 5.80, 3.98,
        title="自治域本地私有真值自核对与反制",
        items=[
            ("Self-Reliant (2015)",
             "利用本域路由表交叉检查并发送无害试探通告，无需披露商业隐私即可自检泄漏"),
            ("ARTEMIS (2018)",
             "拥有者本地维护完备的合法前缀、起源与直连邻居真值表，秒级零误报检出并自动拆解反制"),
            ("证据边界",
             "仅能保护额外部署系统的拥有者自身，远端深层伪造路径受采集视野制约"),
        ],
        fill_color=THU_PURPLE_LIGHT, border_color=THU_PURPLE_BORDER,
        title_size=18.5, body_size=14.5, space_after_item=14, pad_y=0.22
    )

    add_structured_card(
        s6, 0.68, 5.80, 11.97, 1.14,
        title=None,
        items=[("第一部分结论与下文承接",
                "规则核验的“秒级零误报”严格依赖拥有者私有真值（自护首选 ARTEMIS）；面向无私有先验的全网监测，静态规则难以刻画深层伪造路径与远端泄漏 —— 由此引出第二部分：机器学习与拓扑结构特征")],
        fill_color=SUBTLE_BLUE_BG, border_color=SUBTLE_BLUE_BD,
        body_size=14.4, space_after_item=0, pad_y=0.18, valign=MSO_ANCHOR.MIDDLE
    )

    add_notes(s6, "【讲稿 P6（第一部分收束交棒）】阶段三绕开脆弱的主机 Ping 探测，转向两类更硬的证据：第三方视角下，HEAP 核验异常前后目标服务的 TLS 证书公钥连续性排除良性迁移，HijackClass 用 AS Hegemony 区分运维手误；拥有者自护视角下，ARTEMIS 直接在本地维护完备的合法前缀与直连邻居表，实现秒级零误报检出与一分钟内自动拆解反制。至此第一部分得出清晰结论：规则核验的零误报严格建立在拥有者自知私有真值之上；一旦转向无私有配置的全网第三方监测，静态规则便难以捕捉绕过 ROV 的深层伪造路径与远端泄漏。下面交由第二部分队友介绍机器学习与拓扑结构特征方案如何突破这一边界。")

    prs.save(out_path)
    print(f"GENERATED_OK: {out_path}")


if __name__ == "__main__":
    base_dir = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    build_deck(
        os.path.join(base_dir, "王天淏部分_背景定义与启发式规则核验.pptx"),
        os.path.join(base_dir, "figures", "bgp_three_anomalies_ppt.png"),
    )
