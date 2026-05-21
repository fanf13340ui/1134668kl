#!/usr/bin/env python3
"""
Generate a 14-page PPTX prototype for:
课题二：全球变化多因子耦合对传染病传播的影响及机制研究
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Cm, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from copy import deepcopy

# ========== Color Palette ==========
DARK_BLUE = RGBColor(0x1F, 0x3A, 0x68)
CYAN_GREEN = RGBColor(0x2B, 0xB3, 0xA4)
WARM_ORANGE = RGBColor(0xE8, 0xA3, 0x3D)
LIGHT_BG = RGBColor(0xF4, 0xF6, 0xFA)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
BLACK = RGBColor(0x00, 0x00, 0x00)
DARK_TEXT = RGBColor(0x2C, 0x2C, 0x2C)

# Disease colors
CLR_FLU = RGBColor(0x2E, 0x78, 0xD2)      # Blue - Influenza
CLR_COVID = RGBColor(0xD9, 0x4F, 0x4F)    # Red - COVID
CLR_AVIAN = RGBColor(0x86, 0x57, 0xB5)    # Purple - Avian flu
CLR_DENGUE = RGBColor(0xE0, 0x8A, 0x2C)   # Orange - Dengue

# Lighter variants
CLR_LIGHT_BLUE = RGBColor(0xD6, 0xE8, 0xFA)
CLR_MID_BLUE = RGBColor(0x3A, 0x6B, 0xB5)
CLR_ACCENT_BLUE = RGBColor(0x4A, 0x90, 0xD9)
CLR_RED_ALERT = RGBColor(0xE8, 0x5B, 0x5B)

prs = Presentation()
prs.slide_width = Inches(13.33)
prs.slide_height = Inches(7.5)



# ========== Helper Functions ==========

def add_shape_with_text(slide, left, top, width, height, text, 
                        font_size=12, bold=False, color=DARK_TEXT,
                        fill_color=None, alignment=PP_ALIGN.CENTER,
                        shape_type=MSO_SHAPE.ROUNDED_RECTANGLE,
                        font_name='Microsoft YaHei'):
    """Add a shape with centered text."""
    shape = slide.shapes.add_shape(shape_type, left, top, width, height)
    if fill_color:
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill_color
    else:
        shape.fill.background()
    shape.line.fill.background()
    tf = shape.text_frame
    tf.word_wrap = True
    tf.auto_size = None
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = alignment
    run = p.add_run()
    run.text = text
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.color.rgb = color
    run.font.name = font_name
    return shape


def add_text_box(slide, left, top, width, height, text,
                 font_size=14, bold=False, color=DARK_TEXT,
                 alignment=PP_ALIGN.LEFT, font_name='Microsoft YaHei'):
    """Add a text box."""
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = alignment
    run = p.add_run()
    run.text = text
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.color.rgb = color
    run.font.name = font_name
    return txBox



def add_multi_line_textbox(slide, left, top, width, height, lines,
                           font_size=12, color=DARK_TEXT,
                           alignment=PP_ALIGN.LEFT, bold_first=False,
                           font_name='Microsoft YaHei'):
    """Add a text box with multiple lines."""
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    for i, line in enumerate(lines):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.alignment = alignment
        p.space_after = Pt(4)
        run = p.add_run()
        run.text = line
        run.font.size = Pt(font_size)
        run.font.color.rgb = color
        run.font.name = font_name
        if bold_first and i == 0:
            run.font.bold = True
    return txBox


def add_arrow(slide, left, top, width, height, color=DARK_BLUE):
    """Add a right-pointing arrow."""
    shape = slide.shapes.add_shape(
        MSO_SHAPE.RIGHT_ARROW, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()
    return shape


def set_slide_bg(slide, color=LIGHT_BG):
    """Set slide background color."""
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = color



def add_title_bar(slide, title_text, subtitle_text=None):
    """Add a consistent title bar at the top of the slide."""
    # Title background bar
    bar = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(0), Inches(0),
        Inches(13.33), Inches(1.0))
    bar.fill.solid()
    bar.fill.fore_color.rgb = DARK_BLUE
    bar.line.fill.background()
    # Title text
    add_text_box(slide, Inches(0.5), Inches(0.15), Inches(12), Inches(0.6),
                 title_text, font_size=26, bold=True, color=WHITE,
                 alignment=PP_ALIGN.LEFT)
    if subtitle_text:
        add_text_box(slide, Inches(0.5), Inches(0.6), Inches(12), Inches(0.35),
                     subtitle_text, font_size=12, color=RGBColor(0xCC, 0xDD, 0xFF),
                     alignment=PP_ALIGN.LEFT)


def add_bottom_summary(slide, text, top=Inches(6.7)):
    """Add a bottom summary bar."""
    bar = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(0.5), top,
        Inches(12.33), Inches(0.55))
    bar.fill.solid()
    bar.fill.fore_color.rgb = DARK_BLUE
    bar.line.fill.background()
    add_text_box(slide, Inches(0.7), top, Inches(12), Inches(0.55),
                 text, font_size=11, color=WHITE, alignment=PP_ALIGN.CENTER)


# ========== Page 1: Cover ==========
def create_slide_01_cover():
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # Blank
    set_slide_bg(slide, DARK_BLUE)
    
    # Decorative top accent line
    line = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(0), Inches(0),
        Inches(13.33), Inches(0.08))
    line.fill.solid()
    line.fill.fore_color.rgb = CYAN_GREEN
    line.line.fill.background()
    
    # Main title
    add_text_box(slide, Inches(1), Inches(2.0), Inches(11.33), Inches(1.5),
                 "课题二：全球变化多因子耦合对\n传染病传播的影响及机制研究",
                 font_size=36, bold=True, color=WHITE,
                 alignment=PP_ALIGN.CENTER)
    
    # Subtitle line
    add_text_box(slide, Inches(2), Inches(3.8), Inches(9.33), Inches(0.6),
                 "Global Change Multi-factor Coupling Effects on Infectious Disease Transmission",
                 font_size=14, color=RGBColor(0xAA, 0xCC, 0xFF),
                 alignment=PP_ALIGN.CENTER)
    
    # Disease icons row
    diseases = [("流感", CLR_FLU), ("新冠肺炎", CLR_COVID),
                ("禽流感", CLR_AVIAN), ("登革热", CLR_DENGUE)]
    start_x = 3.5
    for i, (name, clr) in enumerate(diseases):
        x = start_x + i * 1.8
        add_shape_with_text(slide, Inches(x), Inches(4.8), Inches(1.5), Inches(0.5),
                           name, font_size=11, bold=True, color=WHITE,
                           fill_color=clr)
    
    # Bottom info
    add_text_box(slide, Inches(1), Inches(6.2), Inches(11.33), Inches(0.8),
                 "汇报人：XXX    |    单位：XXX    |    2026年X月",
                 font_size=12, color=RGBColor(0x99, 0xBB, 0xEE),
                 alignment=PP_ALIGN.CENTER)

create_slide_01_cover()



# ========== Page 2: Table of Contents ==========
def create_slide_02_toc():
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "目 录", "CONTENTS")
    
    toc_items = [
        ("01", "研究背景与目标", "📖"),
        ("02", "研究内容与技术路线", "🔬"),
        ("03", "任务分解及主要研究工作", "📋"),
        ("04", "实施计划与考核指标", "📅"),
        ("05", "预期成果和效益", "🏆"),
        ("06", "创新点与工作基础", "💡"),
    ]
    
    start_y = 1.4
    for i, (num, title, icon) in enumerate(toc_items):
        y = start_y + i * 0.95
        # Number circle
        add_shape_with_text(slide, Inches(2.0), Inches(y), Inches(0.7), Inches(0.7),
                           num, font_size=16, bold=True, color=WHITE,
                           fill_color=DARK_BLUE, shape_type=MSO_SHAPE.OVAL)
        # Title text
        add_text_box(slide, Inches(3.0), Inches(y + 0.1), Inches(7), Inches(0.5),
                     f"{title}", font_size=18, bold=False, color=DARK_TEXT,
                     alignment=PP_ALIGN.LEFT)
        # Underline
        line = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, Inches(3.0), Inches(y + 0.65),
            Inches(7), Inches(0.02))
        line.fill.solid()
        line.fill.fore_color.rgb = RGBColor(0xDD, 0xDD, 0xDD)
        line.line.fill.background()

create_slide_02_toc()



# ========== Page 3: Research Background ==========
def create_slide_03_background():
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "研究背景", "Research Background")
    
    # Left section - Driving factors
    add_text_box(slide, Inches(0.5), Inches(1.2), Inches(3.5), Inches(0.4),
                 "全球变化驱动因素", font_size=13, bold=True, color=DARK_BLUE)
    drivers = ["气候变暖", "土地利用变化", "生物多样性丧失", "人口流动", "行为干预/非药物干预"]
    for i, d in enumerate(drivers):
        add_shape_with_text(slide, Inches(0.7), Inches(1.7 + i * 0.75),
                           Inches(3.0), Inches(0.55), d,
                           font_size=11, color=DARK_BLUE,
                           fill_color=CLR_LIGHT_BLUE)
    
    # Middle arrows
    add_arrow(slide, Inches(4.0), Inches(3.2), Inches(0.8), Inches(0.4), CYAN_GREEN)
    
    # Middle section - Transmission system (Triangle)
    add_text_box(slide, Inches(5.0), Inches(1.2), Inches(3.5), Inches(0.4),
                 "传播系统", font_size=13, bold=True, color=DARK_BLUE)
    # Three nodes of triangle
    add_shape_with_text(slide, Inches(5.8), Inches(1.8), Inches(1.8), Inches(0.6),
                       "病原体", font_size=12, bold=True, color=WHITE,
                       fill_color=DARK_BLUE, shape_type=MSO_SHAPE.OVAL)
    add_shape_with_text(slide, Inches(4.9), Inches(3.5), Inches(1.8), Inches(0.6),
                       "宿主/人群", font_size=11, bold=True, color=WHITE,
                       fill_color=CLR_MID_BLUE, shape_type=MSO_SHAPE.OVAL)
    add_shape_with_text(slide, Inches(6.8), Inches(3.5), Inches(1.8), Inches(0.6),
                       "媒介/环境", font_size=11, bold=True, color=WHITE,
                       fill_color=CLR_ACCENT_BLUE, shape_type=MSO_SHAPE.OVAL)
    
    # Right arrow
    add_arrow(slide, Inches(8.8), Inches(3.2), Inches(0.8), Inches(0.4), WARM_ORANGE)
    
    # Right section - Risk changes
    add_text_box(slide, Inches(9.8), Inches(1.2), Inches(3.2), Inches(0.4),
                 "传播风险变化", font_size=13, bold=True, color=DARK_BLUE)
    risks = [("暴发风险上升", CLR_RED_ALERT), 
             ("长期趋势改变", WARM_ORANGE),
             ("传播路径重塑", CLR_COVID)]
    for i, (r, clr) in enumerate(risks):
        add_shape_with_text(slide, Inches(9.8), Inches(1.8 + i * 0.9),
                           Inches(2.8), Inches(0.6), r,
                           font_size=11, bold=True, color=WHITE,
                           fill_color=clr)
    
    # Bottom summary bar
    add_bottom_summary(slide, 
        "核心瓶颈：缺乏能够同时处理多因子耦合、跨空间尺度和完整因果链的模型体系",
        top=Inches(5.5))

create_slide_03_background()



# ========== Page 4: Research Objectives ==========
def create_slide_04_objectives():
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "研究目标", "Research Objectives")
    
    # Left - Overall objective (large card)
    obj_box = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.5), Inches(1.3),
        Inches(4.5), Inches(4.5))
    obj_box.fill.solid()
    obj_box.fill.fore_color.rgb = DARK_BLUE
    obj_box.line.fill.background()
    
    add_text_box(slide, Inches(0.7), Inches(1.5), Inches(4.1), Inches(0.5),
                 "总体目标", font_size=16, bold=True, color=CYAN_GREEN,
                 alignment=PP_ALIGN.CENTER)
    add_multi_line_textbox(slide, Inches(0.8), Inches(2.1), Inches(4.0), Inches(3.5),
        ['构建\u201c全球变化\u2014传染病传播\u201d多维数据库，',
         '融合可解释机器学习、结构方程模型与传播动力学模型，',
         '阐明全球变化多因子对典型传染病传播的独立效应、',
         '耦合机制与风险路径。'],
        font_size=12, color=WHITE, alignment=PP_ALIGN.LEFT)
    
    # Right - 4 sub-objectives (2x2 grid)
    sub_objs = [
        ("①构建数据库", "构建全球变化因子—传染病\n传播响应多维时空数据库"),
        ("②识别机制", "识别气象、人类活动、健康行为、\n非药物干预等关键驱动因子\n及其交互路径"),
        ("③开发模型", "原创开发4个机理与数据双驱\n的多因子耦合传播模型"),
        ("④评估情景", "定量评估不同组合情景下\n大流行传播格局与路径"),
    ]
    
    positions = [(5.5, 1.3), (8.5, 1.3), (5.5, 4.0), (8.5, 4.0)]
    card_colors = [CLR_FLU, CLR_COVID, CLR_AVIAN, CLR_DENGUE]
    
    for i, ((title, desc), (x, y)) in enumerate(zip(sub_objs, positions)):
        # Card
        card = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y),
            Inches(2.8), Inches(2.3))
        card.fill.solid()
        card.fill.fore_color.rgb = LIGHT_BG
        card.line.color.rgb = card_colors[i]
        card.line.width = Pt(2)
        
        # Title with accent
        add_text_box(slide, Inches(x + 0.1), Inches(y + 0.1),
                     Inches(2.6), Inches(0.4),
                     title, font_size=12, bold=True, color=card_colors[i])
        # Description
        add_text_box(slide, Inches(x + 0.1), Inches(y + 0.55),
                     Inches(2.6), Inches(1.6),
                     desc, font_size=10, color=DARK_TEXT)
    
    # Right vertical accent bar
    bar = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(12.0), Inches(1.3),
        Inches(0.6), Inches(5.3))
    bar.fill.solid()
    bar.fill.fore_color.rgb = WARM_ORANGE
    bar.line.fill.background()
    add_text_box(slide, Inches(11.6), Inches(3.2), Inches(1.4), Inches(1.5),
                 "风\n险\n预\n警\n与\n精\n准\n防\n控",
                 font_size=10, bold=True, color=WARM_ORANGE,
                 alignment=PP_ALIGN.CENTER)

create_slide_04_objectives()



# ========== Page 5: Research Content ==========
def create_slide_05_content():
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "研究内容", "Research Content & Key Scientific Questions")
    
    # Top - Four disease cards
    diseases = [("流感", CLR_FLU), ("新冠肺炎", CLR_COVID),
                ("禽流感", CLR_AVIAN), ("登革热", CLR_DENGUE)]
    for i, (name, clr) in enumerate(diseases):
        x = 1.5 + i * 2.8
        add_shape_with_text(slide, Inches(x), Inches(1.2), Inches(2.3), Inches(0.55),
                           name, font_size=13, bold=True, color=WHITE,
                           fill_color=clr)
    
    # Middle - 5-node process flow
    add_text_box(slide, Inches(0.5), Inches(2.0), Inches(3), Inches(0.3),
                 "研究主线流程：", font_size=11, bold=True, color=DARK_BLUE)
    
    flow_steps = ["数据库构建", "关键因子筛选", "因果路径解析", "多因子耦合建模", "情景模拟与\n风险评估"]
    flow_colors = [RGBColor(0x5B, 0xA3, 0xD9), RGBColor(0x4A, 0x90, 0xD2),
                   RGBColor(0x3A, 0x7D, 0xC0), RGBColor(0x2A, 0x6A, 0xAE),
                   RGBColor(0x1F, 0x3A, 0x68)]
    
    for i, (step, clr) in enumerate(zip(flow_steps, flow_colors)):
        x = 0.8 + i * 2.5
        add_shape_with_text(slide, Inches(x), Inches(2.4), Inches(2.0), Inches(0.7),
                           step, font_size=10, bold=True, color=WHITE,
                           fill_color=clr)
        if i < 4:
            add_arrow(slide, Inches(x + 2.0), Inches(2.6),
                     Inches(0.5), Inches(0.25), CYAN_GREEN)
    
    # Bottom - 4 scientific questions
    add_text_box(slide, Inches(0.5), Inches(3.5), Inches(5), Inches(0.3),
                 "拟解决的关键科学问题：", font_size=12, bold=True, color=DARK_BLUE)
    
    questions = [
        "Q1: 识别四种传染病传播风险演变的关键驱动因子",
        "Q2: 揭示关键驱动因子之间的协同/拮抗作用与因果路径网络",
        "Q3: 量化多因子耦合对四种传染病传播的联合效应",
        "Q4: 预测不同全球变化与干预策略情境下的传播格局与路径演变",
    ]
    
    for i, q in enumerate(questions):
        row = i // 2
        col = i % 2
        x = 0.7 + col * 6.3
        y = 4.0 + row * 1.3
        
        # Q label
        add_shape_with_text(slide, Inches(x), Inches(y), Inches(0.5), Inches(0.5),
                           f"Q{i+1}", font_size=10, bold=True, color=WHITE,
                           fill_color=DARK_BLUE, shape_type=MSO_SHAPE.OVAL)
        # Question text
        add_text_box(slide, Inches(x + 0.6), Inches(y), Inches(5.5), Inches(0.9),
                     q[4:], font_size=11, color=DARK_TEXT)

create_slide_05_content()



# ========== Page 6: Technical Roadmap ==========
def create_slide_06_tech_route():
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "技术路线", "Technical Roadmap")
    
    # 5-layer architecture
    layers = [
        ("研究对象", ["流感", "新冠肺炎", "禽流感", "登革热"],
         RGBColor(0xE8, 0xF4, 0xFD)),
        ("数据层", ["传染病监测", "气象环境", "空气污染", "人口流动", "健康行为", "非药物干预", "社会经济"],
         RGBColor(0xD1, 0xEC, 0xF9)),
        ("方法层", ["Lasso回归", "贝叶斯时空分析", "可解释机器学习", "贝叶斯SEM", "因果推断", "传播动力学"],
         RGBColor(0xB3, 0xDB, 0xF2)),
        ("模型层", ["流感多因子耦合模型", "新冠多因子耦合模型", "禽流感多层网络模型", "登革热耦合模型"],
         RGBColor(0x8AC, 0xBE, 0xE8) if False else RGBColor(0x8A, 0xCB, 0xE8)),
        ("应用层", ["情景模拟", "传播规模预测", "时空路径评估", "风险预警", "精准防控"],
         RGBColor(0x5B, 0xA3, 0xD9)),
    ]
    
    y_start = 1.2
    for li, (layer_name, items, bg_color) in enumerate(layers):
        y = y_start + li * 1.05
        
        # Layer band background
        band = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, Inches(0.3), Inches(y),
            Inches(12.7), Inches(0.9))
        band.fill.solid()
        band.fill.fore_color.rgb = bg_color
        band.line.fill.background()
        
        # Layer label
        label_color = DARK_BLUE if li < 3 else WHITE
        add_shape_with_text(slide, Inches(0.4), Inches(y + 0.15),
                           Inches(1.3), Inches(0.55), layer_name,
                           font_size=10, bold=True, color=WHITE,
                           fill_color=DARK_BLUE)
        
        # Items as chips
        n = len(items)
        chip_w = min(1.7, (10.5) / n)
        for ci, item in enumerate(items):
            cx = 2.0 + ci * (chip_w + 0.15)
            text_color = DARK_BLUE if li < 4 else WHITE
            chip_fill = WHITE if li < 4 else DARK_BLUE
            add_shape_with_text(slide, Inches(cx), Inches(y + 0.2),
                               Inches(chip_w), Inches(0.45), item,
                               font_size=8, color=text_color,
                               fill_color=chip_fill)
    
    # Bottom summary with loop concept
    add_bottom_summary(slide,
        '形成"机制识别\u2014情景模拟\u2014政策评估"的闭环技术体系',
        top=Inches(6.7))

create_slide_06_tech_route()



# ========== Page 7: Task Relationships ==========
def create_slide_07_tasks():
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "任务间关系", "Task Decomposition & Relationships")
    
    # Top common input bar
    add_shape_with_text(slide, Inches(1.5), Inches(1.2), Inches(10.3), Inches(0.5),
                       "公共输入：全球变化多因子时空数据库 + 统一关键因子识别框架",
                       font_size=11, bold=True, color=DARK_BLUE,
                       fill_color=CLR_LIGHT_BLUE)
    
    # 4 task cards
    tasks = [
        ("任务一：流感", "融合机器学习与结构方程模型\n解析全球变化多因子耦合\n对流感传播的影响及机制", CLR_FLU),
        ("任务二：新冠", "机理与数据双驱下全球变化\n对新冠传播的耦合效应\n及中介路径研究", CLR_COVID),
        ("任务三：禽流感", "融合可解释机器学习与多层\n网络动力学模型的禽流感\n跨种传播风险评估", CLR_AVIAN),
        ("任务四：登革热", "全球变化多因子驱动的登革热\n环境—人—蚊耦合动力学\n模型构建与机制解析", CLR_DENGUE),
    ]
    
    for i, (title, desc, clr) in enumerate(tasks):
        x = 0.7 + i * 3.2
        # Card background
        card = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(2.0),
            Inches(2.9), Inches(3.0))
        card.fill.solid()
        card.fill.fore_color.rgb = LIGHT_BG
        card.line.color.rgb = clr
        card.line.width = Pt(2.5)
        
        # Color top accent
        accent = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, Inches(x), Inches(2.0),
            Inches(2.9), Inches(0.12))
        accent.fill.solid()
        accent.fill.fore_color.rgb = clr
        accent.line.fill.background()
        
        # Title
        add_text_box(slide, Inches(x + 0.1), Inches(2.2), Inches(2.7), Inches(0.5),
                     title, font_size=12, bold=True, color=clr,
                     alignment=PP_ALIGN.CENTER)
        # Description
        add_text_box(slide, Inches(x + 0.15), Inches(2.8), Inches(2.6), Inches(2.0),
                     desc, font_size=9, color=DARK_TEXT,
                     alignment=PP_ALIGN.CENTER)
    
    # Bottom convergence box
    conv_box = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(1.5), Inches(5.5),
        Inches(10.3), Inches(0.7))
    conv_box.fill.solid()
    conv_box.fill.fore_color.rgb = DARK_BLUE
    conv_box.line.fill.background()
    add_text_box(slide, Inches(1.5), Inches(5.55), Inches(10.3), Inches(0.6),
                 "共同支撑 4 种典型传染病多因子耦合模型原创开发",
                 font_size=13, bold=True, color=WHITE,
                 alignment=PP_ALIGN.CENTER)
    
    # Relationship keywords
    keywords = ["共同数据框架", "统一因子识别", "差异化传播机制", "病种特异模型", "综合风险路径评估"]
    for i, kw in enumerate(keywords):
        x = 0.8 + i * 2.5
        add_text_box(slide, Inches(x), Inches(6.4), Inches(2.3), Inches(0.4),
                     kw, font_size=9, color=DARK_BLUE,
                     alignment=PP_ALIGN.CENTER)

create_slide_07_tasks()



# ========== Page 8: Task 1 Detail ==========
def create_slide_08_task1():
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "任务一：流感传播风险多因子耦合建模", "Task 1: Influenza")
    
    # Left panel - Scientific question
    q_box = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.3), Inches(1.3),
        Inches(3.3), Inches(3.5))
    q_box.fill.solid()
    q_box.fill.fore_color.rgb = CLR_LIGHT_BLUE
    q_box.line.color.rgb = CLR_FLU
    q_box.line.width = Pt(1.5)
    
    add_text_box(slide, Inches(0.5), Inches(1.4), Inches(3.0), Inches(0.4),
                 "科学问题", font_size=12, bold=True, color=CLR_FLU)
    add_multi_line_textbox(slide, Inches(0.5), Inches(1.9), Inches(3.0), Inches(2.8),
        ["全球变化背景下，气象因素、空气污染、人口流动、健康行为、",
         "非药物干预和社会经济因素如何独立或耦合影响流感传播？"],
        font_size=10, color=DARK_TEXT)
    
    # Middle - 4-step vertical timeline
    add_text_box(slide, Inches(3.8), Inches(1.2), Inches(5.5), Inches(0.3),
                 "研究内容流程", font_size=12, bold=True, color=DARK_BLUE)
    
    steps = [
        ("1 数据库构建", '构建"全球变化\u2014人类行为\u2014流感传播"多源时空数据库'),
        ("2 关键因子识别", "XGBoost、SHAP、DLNM识别关键驱动因子，量化暴露—反应关系"),
        ("3 因果路径分解", "DAG与多水平SEM分解直接效应、间接效应和总效应"),
        ("4 动力学模型", "多因子耦合流感传播动力学模型，模拟不同情景传播规模"),
    ]
    
    for i, (title, desc) in enumerate(steps):
        y = 1.6 + i * 1.2
        # Step circle
        add_shape_with_text(slide, Inches(3.9), Inches(y), Inches(0.4), Inches(0.4),
                           str(i+1), font_size=9, bold=True, color=WHITE,
                           fill_color=CLR_FLU, shape_type=MSO_SHAPE.OVAL)
        # Step content
        add_text_box(slide, Inches(4.4), Inches(y - 0.05), Inches(4.8), Inches(0.25),
                     title, font_size=10, bold=True, color=DARK_BLUE)
        add_text_box(slide, Inches(4.4), Inches(y + 0.25), Inches(4.8), Inches(0.7),
                     desc, font_size=9, color=DARK_TEXT)
    
    # Right panel - Method tools
    add_text_box(slide, Inches(9.5), Inches(1.2), Inches(3.5), Inches(0.3),
                 "方法工具", font_size=12, bold=True, color=DARK_BLUE)
    
    tools = ["数据同化", "时空对齐", "XGBoost", "SHAP", "DLNM",
             "DAG", "MLSEM", "动力学模型", "情景模拟"]
    for i, tool in enumerate(tools):
        row = i // 3
        col = i % 3
        x = 9.5 + col * 1.25
        y = 1.6 + row * 0.7
        add_shape_with_text(slide, Inches(x), Inches(y),
                           Inches(1.15), Inches(0.5), tool,
                           font_size=8, color=DARK_BLUE,
                           fill_color=CLR_LIGHT_BLUE)
    
    # Bottom output bar
    add_bottom_summary(slide,
        "产出：1份流感全球变化影响因素清单 + 1个机理与数据双驱的多因子耦合流感传播模型",
        top=Inches(6.0))

create_slide_08_task1()



# ========== Page 9: Task 1 Technical Route ==========
def create_slide_09_task1_route():
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "任务一技术路线", "Task 1: Influenza - Technical Pipeline")
    
    # 4-stage horizontal pipeline
    stages = [
        ("阶段1", "多源数据构建", 
         ["流感监测数据", "气象环境数据", "空气质量数据", "人口流动数据", "疫苗接种数据", "公卫干预数据", "社会经济数据"]),
        ("阶段2", "关键因子识别",
         ["数据可获得性评估", "完整性评估", "共线性筛查", "XGBoost+时空块交叉验证", "SHAP重要性排序", "SHAP交互值"]),
        ("阶段3", "效应量化与路径分解",
         ["DLNM暴露—反应曲线", "滞后效应识别", "DAG因果角色界定", "多水平SEM", "直接/间接/总效应"]),
        ("阶段4", "模型构建与情景预测",
         ["多因子耦合动力学模型", "模型校准与回测", "气候变化情景", "差异化干预策略", "传播规模与路径预测"]),
    ]
    
    stage_colors = [
        RGBColor(0x5B, 0xA3, 0xD9),
        RGBColor(0x4A, 0x90, 0xD2),
        RGBColor(0x3A, 0x6A, 0xAE),
        RGBColor(0x1F, 0x3A, 0x68),
    ]
    
    for si, (stage_num, stage_name, items) in enumerate(stages):
        x = 0.4 + si * 3.3
        
        # Stage header (chevron-like shape)
        header = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(1.3),
            Inches(3.0), Inches(0.7))
        header.fill.solid()
        header.fill.fore_color.rgb = stage_colors[si]
        header.line.fill.background()
        add_text_box(slide, Inches(x + 0.1), Inches(1.35), Inches(2.8), Inches(0.6),
                     f"{stage_num}\n{stage_name}",
                     font_size=10, bold=True, color=WHITE,
                     alignment=PP_ALIGN.CENTER)
        
        # Arrow between stages
        if si < 3:
            add_arrow(slide, Inches(x + 3.0), Inches(1.55),
                     Inches(0.3), Inches(0.2), CYAN_GREEN)
        
        # Items list
        for ii, item in enumerate(items):
            y = 2.2 + ii * 0.6
            add_shape_with_text(slide, Inches(x + 0.1), Inches(y),
                               Inches(2.8), Inches(0.45), item,
                               font_size=8, color=DARK_TEXT,
                               fill_color=LIGHT_BG)
    
    # Stage transition labels
    transitions = ["多源时空数据集", "关键因子清单", "效应量参数"]
    for ti, label in enumerate(transitions):
        x = 3.0 + ti * 3.3
        add_text_box(slide, Inches(x), Inches(6.3), Inches(1.5), Inches(0.3),
                     label, font_size=7, color=CYAN_GREEN,
                     alignment=PP_ALIGN.CENTER)

create_slide_09_task1_route()



# ========== Page 10: Task Summary ==========
def create_slide_10_summary():
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "研究任务总结", "Research Task Summary")
    
    # 5 summary cards in a row
    summaries = [
        ("01", "构建多维数据库", "整合全球变化因子、行为\n因素、干预措施与传染病\n传播响应数据"),
        ("02", "识别关键驱动因子", "筛选气象、人类活动、\n健康行为和非药物干预\n中的核心变量"),
        ("03", "解析耦合机制路径", '揭示协同/拮抗作用及\n"全球变化\u2014人类行为\u2014\n传播风险"因果网络'),
        ("04", "开发四类病种模型", "分别构建流感、新冠、\n禽流感、登革热多因子\n耦合传播模型"),
        ("05", "情景模拟评估", "预测不同全球变化和\n干预策略下的传播\n格局与路径"),
    ]
    
    card_shades = [
        RGBColor(0xE8, 0xF4, 0xFD),
        RGBColor(0xD6, 0xEC, 0xFA),
        RGBColor(0xC0, 0xE0, 0xF5),
        RGBColor(0xA8, 0xD4, 0xF0),
        RGBColor(0x8A, 0xCB, 0xE8),
    ]
    
    for i, (num, title, desc) in enumerate(summaries):
        x = 0.5 + i * 2.55
        # Card
        card = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(1.3),
            Inches(2.35), Inches(3.8))
        card.fill.solid()
        card.fill.fore_color.rgb = card_shades[i]
        card.line.fill.background()
        
        # Number badge
        add_shape_with_text(slide, Inches(x + 0.7), Inches(1.5),
                           Inches(0.8), Inches(0.8), num,
                           font_size=18, bold=True, color=WHITE,
                           fill_color=DARK_BLUE, shape_type=MSO_SHAPE.OVAL)
        # Title
        add_text_box(slide, Inches(x + 0.1), Inches(2.5), Inches(2.15), Inches(0.5),
                     title, font_size=10, bold=True, color=DARK_BLUE,
                     alignment=PP_ALIGN.CENTER)
        # Description
        add_text_box(slide, Inches(x + 0.1), Inches(3.0), Inches(2.15), Inches(1.8),
                     desc, font_size=9, color=DARK_TEXT,
                     alignment=PP_ALIGN.CENTER)
    
    # Bottom flow axis
    flow_labels = ["独立因素解析", "多因素耦合", "因果路径分解", "动力学建模", "情景模拟评估"]
    for i, label in enumerate(flow_labels):
        x = 0.8 + i * 2.5
        add_shape_with_text(slide, Inches(x), Inches(5.6), Inches(2.0), Inches(0.5),
                           label, font_size=9, bold=True, color=WHITE,
                           fill_color=DARK_BLUE)
        if i < 4:
            add_arrow(slide, Inches(x + 2.0), Inches(5.7),
                     Inches(0.5), Inches(0.25), CYAN_GREEN)

create_slide_10_summary()



# ========== Page 11: Schedule (Gantt Chart) ==========
def create_slide_11_schedule():
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "进度安排", "Implementation Schedule (2026.03 - 2029.02)")
    
    # Time axis header
    periods = ["2026H1\n(03-08)", "2026H2\n(09-02)", "2027H1\n(03-08)", 
               "2027H2\n(09-02)", "2028H1\n(03-08)", "2028H2\n(09-02)"]
    
    gantt_left = 2.8
    col_w = 1.65
    row_h = 1.1
    
    # Column headers
    for i, period in enumerate(periods):
        x = gantt_left + i * col_w
        add_shape_with_text(slide, Inches(x), Inches(1.3), Inches(col_w - 0.05), Inches(0.6),
                           period, font_size=8, bold=True, color=WHITE,
                           fill_color=DARK_BLUE)
    
    # Task rows
    task_names = [
        ("任务一：流感", CLR_FLU),
        ("任务二：新冠", CLR_COVID),
        ("任务三：禽流感", CLR_AVIAN),
        ("任务四：登革热", CLR_DENGUE),
    ]
    
    # Phase labels for task 1
    phases_t1 = ["数据库\n构建", "驱动因子\n筛选", "因果路径\n分解", "模型开发\n与验证", "成果总结\n论文撰写", "论文发表\n结题报告"]
    # Phase labels for tasks 2-4 (simplified)
    phases_other = ["数据库\n构建", "因子\n识别", "路径\n解析", "模型\n构建", "成果\n总结", "结题"]
    
    for ti, (task_name, task_color) in enumerate(task_names):
        y = 2.1 + ti * row_h
        
        # Row label
        add_text_box(slide, Inches(0.3), Inches(y + 0.1), Inches(2.4), Inches(0.6),
                     task_name, font_size=10, bold=True, color=task_color)
        
        # Gantt bars
        phases = phases_t1 if ti == 0 else phases_other
        for pi in range(6):
            x = gantt_left + pi * col_w
            # Use lighter shade for tasks 2-4
            opacity_color = task_color if ti == 0 else RGBColor(
                min(255, task_color[0] + 60),
                min(255, task_color[1] + 60),
                min(255, task_color[2] + 60))
            
            bar = slide.shapes.add_shape(
                MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x + 0.02), Inches(y),
                Inches(col_w - 0.08), Inches(0.7))
            bar.fill.solid()
            bar.fill.fore_color.rgb = opacity_color
            bar.line.fill.background()
            
            phase_text = phases[pi] if pi < len(phases) else ""
            add_text_box(slide, Inches(x + 0.05), Inches(y + 0.05),
                         Inches(col_w - 0.15), Inches(0.6),
                         phase_text, font_size=7, color=WHITE,
                         alignment=PP_ALIGN.CENTER)
    
    # Milestones
    add_text_box(slide, Inches(0.3), Inches(6.0), Inches(12), Inches(0.4),
                 "关键里程碑：◆ 2027.02 完成关键因子清单   ◆ 2028.02 完成4个模型   ◆ 2029.02 结题验收",
                 font_size=10, bold=True, color=DARK_BLUE)

create_slide_11_schedule()



# ========== Page 12: Innovation Points ==========
def create_slide_12_innovation():
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "创新点", "Innovation Highlights")
    
    innovations = [
        ("创新点 1", "多因子耦合机制识别",
         "从单一因素分析扩展到气象、人类活动、健康行为和非药物干预的联合效应识别",
         "传统：单因子 → 本研究：多因子耦合",
         CLR_FLU),
        ("创新点 2", "因果识别与动力学模型融合",
         "将DAG、结构方程模型和DLNM提取的效应量参数化嵌入传播动力学模型",
         "传统：统计模型 → 本研究：统计+动力学融合",
         CYAN_GREEN),
        ("创新点 3", "多病种情景模拟评估",
         "面向流感、新冠、禽流感和登革热，开发4个病种特异的机理与数据双驱模型",
         "传统：单病种 → 本研究：4病种比较建模",
         WARM_ORANGE),
    ]
    
    for i, (badge, title, desc, compare, accent_color) in enumerate(innovations):
        x = 0.5 + i * 4.3
        
        # Card background
        card = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(1.3),
            Inches(3.9), Inches(4.2))
        card.fill.solid()
        card.fill.fore_color.rgb = LIGHT_BG
        card.line.color.rgb = accent_color
        card.line.width = Pt(2)
        
        # Badge
        add_shape_with_text(slide, Inches(x + 1.2), Inches(1.5),
                           Inches(1.5), Inches(0.5), badge,
                           font_size=10, bold=True, color=WHITE,
                           fill_color=accent_color)
        
        # Title
        add_text_box(slide, Inches(x + 0.2), Inches(2.2), Inches(3.5), Inches(0.5),
                     title, font_size=13, bold=True, color=DARK_BLUE,
                     alignment=PP_ALIGN.CENTER)
        
        # Description
        add_text_box(slide, Inches(x + 0.2), Inches(2.8), Inches(3.5), Inches(1.8),
                     desc, font_size=10, color=DARK_TEXT,
                     alignment=PP_ALIGN.CENTER)
        
        # Comparison tag
        add_shape_with_text(slide, Inches(x + 0.3), Inches(4.6),
                           Inches(3.3), Inches(0.5), compare,
                           font_size=8, color=accent_color,
                           fill_color=WHITE)
    
    # Bottom method system summary
    add_text_box(slide, Inches(0.5), Inches(5.8), Inches(12.3), Inches(0.4),
                 "方法体系：", font_size=11, bold=True, color=DARK_BLUE)
    
    method_steps = ["多因子识别", "因果路径分解", "动力学参数化", "情景模拟评估"]
    for i, ms in enumerate(method_steps):
        x = 2.0 + i * 2.8
        add_shape_with_text(slide, Inches(x), Inches(6.2), Inches(2.2), Inches(0.45),
                           ms, font_size=9, bold=True, color=WHITE,
                           fill_color=DARK_BLUE)
        if i < 3:
            add_arrow(slide, Inches(x + 2.2), Inches(6.3),
                     Inches(0.5), Inches(0.2), CYAN_GREEN)

create_slide_12_innovation()



# ========== Page 13: Expected Outcomes ==========
def create_slide_13_outcomes():
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "预期成果", "Expected Outcomes & Benefits")
    
    # 2x2 KPI Dashboard
    modules = [
        ("模型成果", 
         ["1个流感多因子耦合传播动力学模型",
          "1个全球变化新冠传播模型",
          "1个禽流感多层网络动力学模型",
          "1个登革热环境—人—蚊耦合模型"],
         "4 个原创模型", DARK_BLUE),
        ("风险评估成果",
         ["评估全球变化对大流行传播格局的影响",
          "模拟不同情境传播规模与时空路径",
          "支撑风险预警和精准干预策略"],
         "风险路径评估", CLR_ACCENT_BLUE),
        ("论文与人才",
         ["发表SCI论文 3—4 篇",
          "培养研究生 3—4 名"],
         "3-4篇SCI | 3-4名研究生", CYAN_GREEN),
        ("社会效益",
         ["为重大传染病风险预测提供科学依据",
          "提升国家主动防控能力",
          "增强区域韧性与国际学术影响力"],
         "科学依据+防控能力", WARM_ORANGE),
    ]
    
    positions = [(0.5, 1.3), (6.9, 1.3), (0.5, 4.2), (6.9, 4.2)]
    
    for i, ((title, items, highlight, color), (x, y)) in enumerate(zip(modules, positions)):
        # Card
        card = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y),
            Inches(6.0), Inches(2.6))
        card.fill.solid()
        card.fill.fore_color.rgb = LIGHT_BG
        card.line.color.rgb = color
        card.line.width = Pt(2)
        
        # Title bar
        title_bar = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, Inches(x), Inches(y),
            Inches(6.0), Inches(0.5))
        title_bar.fill.solid()
        title_bar.fill.fore_color.rgb = color
        title_bar.line.fill.background()
        add_text_box(slide, Inches(x + 0.2), Inches(y + 0.05),
                     Inches(3.5), Inches(0.4),
                     title, font_size=11, bold=True, color=WHITE)
        
        # Highlight number/text
        add_text_box(slide, Inches(x + 3.5), Inches(y + 0.05),
                     Inches(2.3), Inches(0.4),
                     highlight, font_size=10, bold=True, color=WHITE,
                     alignment=PP_ALIGN.RIGHT)
        
        # Items
        for ii, item in enumerate(items):
            add_text_box(slide, Inches(x + 0.3), Inches(y + 0.6 + ii * 0.45),
                         Inches(5.5), Inches(0.4),
                         f"• {item}", font_size=9, color=DARK_TEXT)

create_slide_13_outcomes()



# ========== Page 14: Acknowledgements ==========
def create_slide_14_thanks():
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, DARK_BLUE)
    
    # Decorative top accent line
    line = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(0), Inches(0),
        Inches(13.33), Inches(0.08))
    line.fill.solid()
    line.fill.fore_color.rgb = CYAN_GREEN
    line.line.fill.background()
    
    # Thank you text
    add_text_box(slide, Inches(2), Inches(2.5), Inches(9.33), Inches(1.5),
                 "感谢聆听",
                 font_size=48, bold=True, color=WHITE,
                 alignment=PP_ALIGN.CENTER)
    
    add_text_box(slide, Inches(2), Inches(4.0), Inches(9.33), Inches(0.8),
                 "THANK YOU",
                 font_size=24, color=RGBColor(0xAA, 0xCC, 0xFF),
                 alignment=PP_ALIGN.CENTER)
    
    add_text_box(slide, Inches(2), Inches(5.0), Inches(9.33), Inches(0.6),
                 "敬请各位专家批评指正",
                 font_size=16, color=RGBColor(0xCC, 0xDD, 0xFF),
                 alignment=PP_ALIGN.CENTER)
    
    # Contact info
    add_text_box(slide, Inches(2), Inches(6.0), Inches(9.33), Inches(0.5),
                 "汇报人：XXX    |    邮箱：xxx@xxx.edu.cn",
                 font_size=12, color=RGBColor(0x99, 0xBB, 0xEE),
                 alignment=PP_ALIGN.CENTER)

create_slide_14_thanks()


# ========== Save ==========
output_path = "/projects/sandbox/1134668kl/课题二_全球变化多因子耦合对传染病传播的影响及机制研究.pptx"
prs.save(output_path)
print(f"PPTX saved to: {output_path}")
print(f"Total slides: {len(prs.slides)}")
