#!/usr/bin/env python3
# PPT深挖第十五轮：抽卡定风格+原话归类+配图清单
# 主题：发布会路演/内部汇报/丑图改造/一键生成对比/代码生成PPT，各9页16:9
# 分级原则（本轮新增，来自第50-54篇学习）：
#   发布会/路演：深色大面积+红橙点缀+大字号层级拉开，可震撼，但结论先行
#   内部汇报：浅色克制、母版统一、整齐优先，炫酷不能替代结论
#   丑图改造：浅色工作台风，前后对照，步骤可核对，原图信息锁定
#   一键生成对比：浅色评测风，时间账算全（生成≠交付），路线按交付选
#   代码生成PPT：深色编辑器风，等宽字体点缀，天然可编辑、改数改代码
# 延续系统：12栏栅格、结论标题、每页≤3行、镂空位、原生图表纵轴从0、
#   落到人、第8页检查表（本轮按场合定制）、备注含口径/未知/示例标注
import os, copy
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.oxml.ns import qn
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_TICK_MARK

OUT = os.path.dirname(os.path.abspath(__file__))
WHITE = RGBColor(0xFF,0xFF,0xFF)
FONT = "Noto Sans CJK SC"; MONO = "DejaVu Sans Mono"
def C(h): return RGBColor.from_string(h)

MARGIN, GUTTER, COLS = 0.7, 0.24, 12
COL_W = (13.333 - 2*MARGIN - (COLS-1)*GUTTER) / COLS
def col_x(i):  return MARGIN + i*(COL_W+GUTTER)
def span_w(n): return n*COL_W + (n-1)*GUTTER
T_TITLE, T_SUB, T_BODY = 40, 24, 20

def font(run, size, bold=False, color=None, name=FONT):
    f = run.font; f.name = name; f.size = Pt(size); f.bold = bold
    if color is not None: f.color.rgb = color
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:ea","a:cs"):
        e = rPr.find(qn(tag))
        if e is None:
            e = rPr.makeelement(qn(tag), {}); rPr.append(e)
        e.set("typeface", name)

def tb(s,x,y,w,h,text,size=T_BODY,bold=False,color=None,align=PP_ALIGN.LEFT,leading=1.3,name=FONT):
    box = s.shapes.add_textbox(Inches(x),Inches(y),Inches(w),Inches(h))
    tf = box.text_frame; tf.word_wrap = True
    for i,ln in enumerate(text.split("\n")):
        p = tf.paragraphs[0] if i==0 else tf.add_paragraph()
        p.alignment = align; p.line_spacing = leading; p.space_after = Pt(2)
        r = p.add_run(); r.text = ln; font(r,size,bold,color,name)
    return box

def rect(s,x,y,w,h,fill):
    sh = s.shapes.add_shape(MSO_SHAPE.RECTANGLE,Inches(x),Inches(y),Inches(w),Inches(h))
    sh.fill.solid(); sh.fill.fore_color.rgb = fill; sh.line.fill.background(); sh.shadow.inherit=False
    return sh

def hairline(s,deck,x,y,w): return rect(s,x,y,w,0.014,deck["gray"])
def notes(s,t): s.notes_slide.notes_text_frame.text = t + " 口径与未知项见本页标注，示例数据正式使用前换真。"

def apply_master(prs, deck):
    master = prs.slide_masters[0]
    master.background.fill.solid(); master.background.fill.fore_color.rgb = deck["bg"]
    tmp = prs.slides.add_slide(prs.slide_layouts[6])
    for i in range(COLS):
        rect(tmp, col_x(i), 0.16, COL_W, 0.035, deck["accent"] if i == 0 else deck["gray"])
    rect(tmp, 0, 7.42, 13.333, 0.08, deck["accent"])
    tb(tmp, col_x(0), 7.08, span_w(10), 0.3, deck["footer"], 10.5, False, deck["gray"], name=deck.get("mono",FONT))
    spTree = master.shapes._spTree
    for shp in list(tmp.shapes):
        spTree.append(copy.deepcopy(shp._element))
    sldId = prs.slides._sldIdLst[-1]
    prs.part.drop_rel(sldId.rId); del prs.slides._sldIdLst[-1]

def blank(prs): return prs.slides.add_slide(prs.slide_layouts[6])

def header(s, deck, title, page):
    tb(s, col_x(0), 0.34, span_w(9), 0.35, deck["kicker"], 12, True, deck["gray"], name=deck.get("mono",FONT))
    tb(s, col_x(0), 0.78, span_w(12), 0.95, title, T_TITLE, True, deck["ink"], leading=1.15)
    tb(s, col_x(10), 7.08, span_w(2), 0.3, f"{page:02d} / 09", 10.5, False, deck["gray"], PP_ALIGN.RIGHT)

def slot(s, deck, col, y, ncols, h, label, hint):
    x, w = col_x(col), span_w(ncols)
    sh = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    sh.fill.background()
    sh.line.color.rgb = deck["accent"]; sh.line.width = Pt(2)
    sh.line.dash_style = MSO_LINE_DASH_STYLE.DASH; sh.shadow.inherit = False
    for (x1,y1,x2,y2) in [(x,y,x+w,y+h),(x+w,y,x,y+h)]:
        ln = s.shapes.add_connector(1, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
        ln.line.color.rgb = deck["gray"]; ln.line.width = Pt(0.75); ln.shadow.inherit = False
    tb(s, x+0.3, y+h/2-0.55, w-0.6, 0.55, label, T_SUB, True, deck["accent"], PP_ALIGN.CENTER)
    tb(s, x+0.3, y+h/2+0.1, w-0.6, 0.7, hint, 13, False, deck["gray"], PP_ALIGN.CENTER)
    return sh

def cover(prs, deck):
    s = blank(prs); a = deck["accent"]; big = deck.get("cover_size", T_TITLE)
    if deck.get("dark"): rect(s, 0, 0, 13.333, 0.14, a)
    tb(s, col_x(0), 0.95, span_w(8), 0.4, deck["kicker"], 14, True, a, name=deck.get("mono",FONT))
    tb(s, col_x(0), 1.55, span_w(8), 2.2, deck["title"], big, True, deck["ink"], leading=1.18)
    tb(s, col_x(0), 3.95, span_w(8), 0.6, deck["subtitle"], T_BODY, False, deck["gray"])
    hairline(s, deck, col_x(0), 5.3, span_w(8))
    tb(s, col_x(0), 5.55, span_w(8), 0.4, deck["meta"], 13, False, deck["gray"], name=deck.get("mono",FONT))
    slot(s, deck, 8, 0.95, 4, 5.45, deck["cover_slot_label"], deck["cover_slot"])
    tb(s, col_x(10), 7.08, span_w(2), 0.3, "01 / 09", 10.5, False, deck["gray"], PP_ALIGN.RIGHT)
    notes(s, deck["cover_note"] + f" 本轮方法：{deck['grade']}。版式12栏8+4，配色≤3。")

def conclusion(prs, deck, page=2):
    spec = deck["conclusion"]; s = blank(prs); header(s, deck, spec["title"], page)
    assert len(spec["items"]) == 3
    for i,(label,desc) in enumerate(spec["items"]):
        y = 2.25 + i*1.5
        tb(s, col_x(0), y, span_w(1), 0.6, f"0{i+1}", T_SUB, True, deck["accent"], name=deck.get("mono",FONT))
        tb(s, col_x(1), y-0.04, span_w(6), 0.55, label, T_SUB, True, deck["ink"])
        tb(s, col_x(1), y+0.58, span_w(6), 0.5, desc, T_BODY, False, deck["gray"])
        if i < 2: hairline(s, deck, col_x(0), y+1.24, span_w(7))
    slot(s, deck, 7, 2.25, 5, 4.3, spec["slot_label"], spec["slot"])
    notes(s, spec["note"])

def story(prs, deck, page=3):
    spec = deck["story"]; s = blank(prs); header(s, deck, spec["title"], page)
    assert len(spec["beats"]) == 4
    hairline(s, deck, col_x(0), 3.1, span_w(12))
    for i,(label,desc) in enumerate(spec["beats"]):
        x = col_x(i*3)
        sh = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(2.8), Inches(0.62), Inches(0.62))
        sh.fill.solid(); sh.fill.fore_color.rgb = deck["accent"]; sh.line.fill.background(); sh.shadow.inherit=False
        tb(s, x, 2.94, 0.62, 0.35, str(i+1), 18, True, deck["on_accent"], PP_ALIGN.CENTER)
        if i < 3: tb(s, col_x(i*3+2)+COL_W-0.1, 2.9, 0.6, 0.4, "›", T_SUB, True, deck["gray"], PP_ALIGN.CENTER)
        tb(s, x, 3.75, span_w(3), 0.55, label, T_SUB, True, deck["ink"])
        tb(s, x, 4.4, span_w(3), 1.1, desc, T_BODY, False, deck["gray"])
    tb(s, col_x(0), 6.05, span_w(12), 0.5, spec["line"], T_BODY, True, deck["accent"])
    notes(s, spec["note"])

def chart_page(prs, deck, page=4):
    spec = deck["chart"]; s = blank(prs); header(s, deck, spec["title"], page)
    slot(s, deck, 0, 2.15, 7, 4.25, spec["slot_label"], spec["slot"])
    tb(s, col_x(0), 6.52, span_w(7), 0.3, spec["unit"], 11, False, deck["gray"])
    cd = CategoryChartData(); cd.categories = spec["cats"]
    for name, vals in spec["series"]: cd.add_series(name, vals)
    gf = s.shapes.add_chart(spec["type"], Inches(col_x(7)), Inches(2.15), Inches(span_w(5)), Inches(3.0), cd)
    ch = gf.chart; ch.has_title = False; ch.has_legend = False
    va = ch.value_axis; va.minimum_scale = 0
    va.has_major_gridlines = True; va.major_gridlines.format.line.color.rgb = deck["gray"]
    va.tick_labels.font.size = Pt(11); va.tick_labels.font.name = FONT
    va.tick_labels.font.color.rgb = deck["ink"]
    va.major_tick_mark = XL_TICK_MARK.OUTSIDE
    ca = ch.category_axis; ca.tick_labels.font.size = Pt(12); ca.tick_labels.font.name = FONT
    ca.tick_labels.font.color.rgb = deck["ink"]
    for ser in ch.series:
        try:
            fill = ser.format.fill; fill.solid(); fill.fore_color.rgb = deck["accent"]
        except Exception: pass
        try:
            ser.format.line.color.rgb = deck["accent"]; ser.format.line.width = Pt(2.75)
        except Exception: pass
        ser.has_data_labels = True; dl = ser.data_labels; dl.show_value = True
        dl.position = XL_LABEL_POSITION.OUTSIDE_END; dl.font.size = Pt(11); dl.font.name = FONT
        dl.font.color.rgb = deck["ink"]; dl.number_format = '0'
    tb(s, col_x(7), 5.3, span_w(5), 0.35, "原生占位图 · 双击改数", 12, True, deck["gray"])
    tb(s, col_x(7), 5.72, span_w(5), 0.95, spec["read"], T_BODY, True, deck["ink"])
    notes(s, spec["note"] + " 镂空图表位贴外部图，右侧原生图保留可编辑口径；纵轴从0起，数字页不用生图。")

def photo_page(prs, deck, page=5):
    spec = deck["photo"]; s = blank(prs); header(s, deck, spec["title"], page)
    slot(s, deck, 0, 2.15, 8, 4.4, spec["slot_label"], spec["slot"])
    tb(s, col_x(0), 6.65, span_w(8), 0.3, spec["caption"], 11, False, deck["gray"])
    for i, row in enumerate(spec["rows"]):
        y = 2.5 + i*1.55
        tb(s, col_x(8), y, span_w(1), 0.55, f"0{i+1}", T_SUB, True, deck["accent"], name=deck.get("mono",FONT))
        tb(s, col_x(9), y+0.02, span_w(3), 1.15, row, T_BODY, True, deck["ink"])
        if i < 2: hairline(s, deck, col_x(8), y+1.22, span_w(4))
    notes(s, spec["note"] + " 照片替换后检查：不拉伸、不遮脸、图注写明时间地点来源。")

def compare(prs, deck, page=6):
    spec = deck["compare"]; s = blank(prs); header(s, deck, spec["title"], page)
    hairline(s, deck, col_x(0), 2.35, span_w(6))
    tb(s, col_x(0), 2.52, span_w(6), 0.35, spec.get("left_tag","避开"), 13, True, deck["gray"])
    tb(s, col_x(0), 2.98, span_w(6), 0.85, spec["left"], T_SUB, True, deck["gray"], leading=1.2)
    rect(s, col_x(6), 2.35, span_w(6), 1.55, deck["accent"])
    tb(s, col_x(6)+0.3, 2.52, span_w(6)-0.6, 0.35, spec.get("right_tag","选它"), 13, True, deck["on_accent"])
    tb(s, col_x(6)+0.3, 2.98, span_w(6)-0.6, 0.85, spec["right"], T_SUB, True, deck["on_accent"], leading=1.2)
    for i, row in enumerate(spec["rows"]):
        y = 4.45 + i*1.18
        tb(s, col_x(0), y, span_w(1), 0.55, f"0{i+2}", T_SUB, True, deck["accent"], name=deck.get("mono",FONT))
        tb(s, col_x(1), y-0.04, span_w(11), 0.8, row, T_SUB, True, deck["ink"], leading=1.2)
        if i == 0: hairline(s, deck, col_x(0), y+0.92, span_w(12))
    notes(s, spec["note"])

def next_page(prs, deck, page=7):
    rows, note = deck["next"]; s = blank(prs); header(s, deck, "落到人：下一步谁做、何时交", page)
    tb(s, col_x(1), 2.0, span_w(6), 0.35, "下一步", 12, True, deck["gray"])
    tb(s, col_x(7), 2.0, span_w(2), 0.35, "责任人", 12, True, deck["gray"])
    tb(s, col_x(9), 2.0, span_w(3), 0.35, "期限", 12, True, deck["gray"], PP_ALIGN.RIGHT)
    for i,(act,owner,when) in enumerate(rows):
        y = 2.6 + i*1.35
        tb(s, col_x(0), y, span_w(1), 0.55, f"0{i+1}", T_SUB, True, deck["accent"], name=deck.get("mono",FONT))
        tb(s, col_x(1), y-0.04, span_w(6), 0.85, act, T_SUB, True, deck["ink"], leading=1.2)
        tb(s, col_x(7), y, span_w(2), 0.6, owner, T_BODY, True, deck["accent"])
        tb(s, col_x(9), y, span_w(3), 0.6, when, T_BODY, False, deck["gray"], PP_ALIGN.RIGHT)
        if i < 2: hairline(s, deck, col_x(0), y+1.05, span_w(12))
    notes(s, note)

def checklist8(prs, deck, page=8):
    s = blank(prs); header(s, deck, deck["check_title"], page)
    tb(s, col_x(9), 0.34, span_w(3), 0.35, "导出前必查", 12, True, deck["accent"], PP_ALIGN.RIGHT)
    assert len(deck["check"]) == 6
    for i, item in enumerate(deck["check"]):
        col, row = (0 if i % 2 == 0 else 6), i // 2
        x, y = col_x(col), 2.55 + row*1.42
        sh = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y+0.05), Inches(0.34), Inches(0.34))
        sh.fill.background(); sh.line.color.rgb = deck["accent"]; sh.line.width = Pt(2.25); sh.shadow.inherit=False
        tb(s, x+0.62, y-0.04, span_w(6)-0.62, 0.7, item, T_SUB, True, deck["ink"])
        if row < 2 and col == 0: hairline(s, deck, col_x(0), y+1.1, span_w(12))
    notes(s, deck["check_note"])

def closing(prs, deck, page=9):
    spec = deck["closing"]; s = blank(prs); a = deck["accent"]
    rect(s, 0, 0, 0.28, 7.42, a)
    tb(s, col_x(0), 1.2, span_w(11), 0.4, deck["kicker"], 14, True, a, name=deck.get("mono",FONT))
    tb(s, col_x(0), 1.95, span_w(11), 1.9, spec["title"], deck.get("cover_size",T_TITLE), True, deck["ink"], leading=1.2)
    tb(s, col_x(0), 4.2, span_w(11), 0.6, spec["line"], T_BODY, False, deck["gray"])
    hairline(s, deck, col_x(0), 5.35, span_w(11))
    tb(s, col_x(0), 5.62, span_w(11), 0.45, spec["cta"], 16, True, a)
    tb(s, col_x(10), 7.08, span_w(2), 0.3, "09 / 09", 10.5, False, deck["gray"], PP_ALIGN.RIGHT)
    notes(s, spec["note"])


# ---- 第十五轮新增三页型（来自第55-59篇学习）----
def style_pick(prs, deck, page=2):
    spec = deck["style"]; s = blank(prs); header(s, deck, spec["title"], page)
    assert len(spec["samples"]) == 4
    for i,(name,desc) in enumerate(spec["samples"]):
        x = col_x(i*3); chosen = (i == spec["chosen"])
        sh = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(2.15), Inches(span_w(3)), Inches(3.1))
        if chosen:
            sh.fill.solid(); sh.fill.fore_color.rgb = deck["accent"]; sh.line.fill.background()
        else:
            sh.fill.background(); sh.line.color.rgb = deck["gray"]; sh.line.width = Pt(1.5)
            sh.line.dash_style = MSO_LINE_DASH_STYLE.DASH
        sh.shadow.inherit = False
        fg = deck["on_accent"] if chosen else deck["ink"]
        sub = deck["on_accent"] if chosen else deck["gray"]
        tb(s, x+0.25, 2.4, span_w(3)-0.5, 0.5, chr(65+i), T_SUB, True, fg)
        tb(s, x+0.25, 3.05, span_w(3)-0.5, 0.9, name, T_SUB, True, fg, leading=1.2)
        tb(s, x+0.25, 4.05, span_w(3)-0.5, 0.9, desc, 14, False, sub, leading=1.25)
        tb(s, x+0.25, 4.78, span_w(3)-0.5, 0.35, "★ 定版锚点" if chosen else "落选留档", 13, True, fg)
    tb(s, col_x(0), 5.6, span_w(12), 0.55, spec["line"], T_BODY, True, deck["accent"])
    tb(s, col_x(0), 6.25, span_w(12), 0.4, "抽卡定风格：先出4张样张挑1张作锚点，再延伸整套，不用形容词定风格。", 13, False, deck["gray"])
    notes(s, spec["note"] + " 方法：4张样张同内容不同风格，挑1张定版，落选留档可回退；整套以锚点延伸保一致。")

def quote_sort(prs, deck, page=3):
    spec = deck["quote"]; s = blank(prs); header(s, deck, spec["title"], page)
    tb(s, col_x(0), 1.95, span_w(6), 0.35, "口述原话（不编新词）", 12, True, deck["gray"])
    tb(s, col_x(7), 1.95, span_w(5), 0.35, "归类后的标题（从原话挑）", 12, True, deck["accent"])
    assert len(spec["rows"]) == 3
    for i,(raw,title) in enumerate(spec["rows"]):
        y = 2.55 + i*1.35
        tb(s, col_x(0), y, span_w(6), 0.95, "“" + raw + "”", T_BODY, False, deck["ink"], leading=1.25)
        tb(s, col_x(6), y+0.05, span_w(1), 0.5, "→", T_SUB, True, deck["accent"], PP_ALIGN.CENTER)
        tb(s, col_x(7), y-0.02, span_w(5), 0.95, title, T_SUB, True, deck["accent"], leading=1.2)
        if i < 2: hairline(s, deck, col_x(0), y+1.08, span_w(12))
    tb(s, col_x(0), 6.7, span_w(12), 0.35, "只归类、挑标题、排序——内容是自己的话，就不像AI写的。", 13, False, deck["gray"])
    notes(s, spec["note"] + " 方法：口述原话喂入，要求不编新词、只归类挑标题排序；设计系统挂载一次全套复用，小改自己动手。")

def image_list(prs, deck, page=4):
    spec = deck["imglist"]; s = blank(prs); header(s, deck, spec["title"], page)
    heads = [(0,1,"页"),(1,5,"每页标题"),(6,4,"配哪张图"),(10,2,"状态")]
    for col,n,label in heads:
        tb(s, col_x(col), 1.95, span_w(n), 0.35, label, 12, True, deck["gray"],
           PP_ALIGN.RIGHT if col==10 else PP_ALIGN.LEFT)
    hairline(s, deck, col_x(0), 2.38, span_w(12))
    assert len(spec["rows"]) == 4
    for i,(pg,title,img,st) in enumerate(spec["rows"]):
        y = 2.65 + i*0.98
        tb(s, col_x(0), y, span_w(1), 0.5, pg, T_BODY, True, deck["accent"])
        tb(s, col_x(1), y-0.03, span_w(5), 0.7, title, T_SUB, True, deck["ink"], leading=1.15)
        tb(s, col_x(6), y, span_w(4), 0.7, img, T_BODY, False, deck["gray"], leading=1.2)
        tb(s, col_x(10), y, span_w(2), 0.5, st, T_BODY, True, deck["accent"], PP_ALIGN.RIGHT)
        if i < 3: hairline(s, deck, col_x(0), y+0.78, span_w(12))
    tb(s, col_x(0), 6.75, span_w(12), 0.35, "先列清单确认再生成，图不对题当场拦；原文图提取不重画，不要底部小字提前说。", 13, False, deck["gray"])
    notes(s, spec["note"] + " 方法：生成前列每页标题+配图清单并确认；论文/研报原图定位引用不让AI重画图表。")

def deck_base(**kw):
    d = dict(bg=WHITE, ink=C("141414"), gray=C("6B7280"), on_accent=WHITE)
    d.update(kw); return d

DECKS = [
 deck_base(file="01-抗体药物.pptx", accent=C("0F766E"),
  grade="抽卡定风格+原话归类+配图清单；学术汇报克制，证据等级先行",
  kicker="抗体药物 · 示例", footer="抽卡定风格 · 原话归类 · 配图清单 · 数据为示例",
  title="先讲证据\n再讲前景", subtitle="靶点、亲和力、安全性、进展，一页讲清",
  meta="适应症：＿＿＿　｜　阶段：临床前/临床　｜　数据为示例",
  cover_slot_label="结构图位", cover_slot="替换为抗体结构示意\n竖版裁切 · 标注来源",
  cover_note="证据：数据为示例结构，正式汇报换真实研究数据并注明出处；不构成诊疗建议，疗效表述以注册研究为准。",
  style=dict(title="抽卡定风格：学术克制版胜出", chosen=1,
   samples=[("深色震撼","大面积深底\n发布会感强"),("学术克制","白底细线\n图表优先"),("杂志编辑","大标题留白\n故事感强"),("商务蓝图","色块分区\n汇报感强")],
   line="选B：学术场合图表是主角，风格退后一步。",
   note="样张同内容四风格对比；学术汇报选克制版，震撼版留给发布会场合。"),
  quote=dict(title="原话归类：自己的话当标题",
   rows=[("这个靶点在肿瘤里高表达，正常组织很少","靶点选择性有依据"),
         ("亲和力测了三轮，数值一轮比一轮稳","亲和力三轮验证"),
         ("安全性还没做完，现在不能把话说满","安全性待补齐")],
   note="原话为示例口述；正式稿用研究者原话归类，不编新词，未完成项如实标注。"),
  imglist=dict(title="配图清单：生成前先确认",
   rows=[("P5","亲和力逐轮收敛","原文结合曲线图","已确认"),("P6","安全性不藏短板","毒理结果原表","待补数"),
         ("封面","先讲证据再讲前景","抗体结构示意","已确认"),("附录","方法可复现","实验流程原图","已确认")],
   note="配图清单示例；原文图提取不重画，缺图待补不让AI编造。"),
  chart=dict(title="看清亲和力：三轮数值收敛", type=XL_CHART_TYPE.COLUMN_CLUSTERED,
   cats=["第1轮","第2轮","第3轮","对照"], series=[("亲和力指数（示例）",(42,58,71,35))],
   slot_label="原文图位（镂空）", slot="贴入原文结合曲线\n标注实验条件",
   unit="镂空位 · 亲和力指数（示例，口径见备注）", read="三轮收敛\n对照组拉开差距",
   note="证据（示例）：检测方法、样本量、重复次数放备注；示例数据不可引用，不构成诊疗建议。"),
  compare=dict(title="砍掉前景吹嘘：换成证据等级", left="前景无限，证据没跟上", right="证据到哪，话说到哪",
   rows=["前景大不等于可信","等级对应表述边界"],
   note="证据（示例）：证据等级划分与未完成研究清单放备注。"),
  next=([("补安全性数据：毒理收尾","研究负责人","本季度"),("核原文图：逐张对出处","汇报人","上会前"),("更新清单：缺图销账","项目支持","本月内")],
   "证据：未完成研究与缺图清单放备注；未补齐不对外宣称。"),
  check_title="第8页检查表：抗体篇逐项打勾",
  check=["风格锚点已定版","标题出自原话","配图清单已确认","原文图未重画","安全性未说满","示例数据已换真"],
  check_note="检查：抽卡锚点、原话标题、配图清单、原文图、表述边界、示例换真六项。",
  closing=dict(title="证据到哪\n话说到哪", line="风格已定版，配图清单在备注，缺项不编造。",
   cta="下一步：补安全性 → 核原文图 → 销缺图账",
   note="结尾：重申证据边界，不新增疗效承诺。")),
 deck_base(file="02-短视频运营.pptx", accent=C("E11D48"),
  grade="抽卡定风格+原话归类+配图清单；运营复盘先讲完播再讲播放",
  kicker="短视频运营 · 示例", footer="抽卡定风格 · 原话归类 · 配图清单 · 数据为示例",
  title="先讲完播\n再讲播放", subtitle="选题、钩子、完播、转化，一页讲清",
  meta="账号：＿＿＿　｜　周期：＿＿＿　｜　数据为示例",
  cover_slot_label="封面截图位", cover_slot="替换为爆款视频封面\n竖版裁切 · 9:16",
  cover_note="证据：数据为示例结构，正式复盘换后台真实数据并注明统计周期；不承诺流量与收益。",
  style=dict(title="抽卡定风格：杂志编辑版胜出", chosen=2,
   samples=[("深色震撼","霓虹大字\n夜店感强"),("学术克制","白底细线\n太素"),("杂志编辑","大标题留白\n封面感强"),("商务蓝图","色块分区\n太正经")],
   line="选C：封面感对齐短视频语境，数据页仍克制。",
   note="样张同内容四风格；运营复盘选杂志版，数据页回到克制保可读。"),
  quote=dict(title="原话归类：自己的话当标题",
   rows=[("开头三秒没钩子，后面拍再好也没人看","钩子决定去留"),
         ("完播上来了，评论区才开始有人说话","完播带动互动"),
         ("播放看着高，转化一查全是空的","播放不等于转化")],
   note="原话为示例口述；正式稿用运营原话归类，数据口径放备注。"),
  imglist=dict(title="配图清单：生成前先确认",
   rows=[("P5","完播率逐周爬升","后台趋势截图","已确认"),("P6","播放不等于转化","转化漏斗原图","已确认"),
         ("封面","先讲完播再讲播放","爆款封面截图","已确认"),("附录","选题库可复用","选题表截图","待更新")],
   note="配图清单示例；后台截图脱敏，缺图待补不编造。"),
  chart=dict(title="看清完播：完播率逐周爬升", type=XL_CHART_TYPE.COLUMN_CLUSTERED,
   cats=["第1周","第2周","第3周","第4周"], series=[("完播率%（示例）",(18,24,31,38))],
   slot_label="后台图位（镂空）", slot="贴入后台趋势截图\n注明统计周期",
   unit="镂空位 · 完播率 %（示例，口径见备注）", read="完播38%\n钩子改版后爬升",
   note="证据（示例）：样本视频数、口径、改版节点放备注；示例数据不可引用。"),
  compare=dict(title="砍掉播放崇拜：换成完播转化", left="播放高就报喜", right="完播转化一起看",
   rows=["播放高不等于有效","完播对应内容质量"],
   note="证据（示例）：转化定义与归因窗口放备注。"),
  next=([("钩子库沉淀：三秒模板","内容负责人","本月内"),("复盘低完播：逐条拆","运营支持","每周"),("更新选题库：标完播","账号运营","下周一")],
   "证据：低完播清单与钩子模板放备注。"),
  check_title="第8页检查表：短视频篇逐项打勾",
  check=["风格锚点已定版","标题出自原话","配图清单已确认","后台截图已脱敏","口径周期已注明","示例数据已换真"],
  check_note="检查：锚点、原话、清单、脱敏、口径、换真六项。",
  closing=dict(title="完播先行\n转化收口", line="风格已定版，选题库在备注，播放不报喜。",
   cta="下一步：沉淀钩子 → 拆低完播 → 更新选题库",
   note="结尾：重申完播与转化双指标，不承诺流量。")),
 deck_base(file="03-投资分析.pptx", accent=C("1E3A5F"),
  grade="抽卡定风格+原话归类+配图清单；投资分析先讲风险再讲收益",
  kicker="投资分析 · 示例", footer="抽卡定风格 · 原话归类 · 配图清单 · 数据为示例",
  title="先讲风险\n再讲收益", subtitle="逻辑、估值、风险、仓位，一页讲清",
  meta="标的：＿＿＿　｜　周期：＿＿＿　｜　数据为示例",
  cover_slot_label="走势图位", cover_slot="替换为标的走势图\n竖版裁切 · 标注区间",
  cover_note="证据：数据为示例结构，不构成投资建议；正式分析换真实财报与行情并注明来源与日期。",
  style=dict(title="抽卡定风格：商务蓝图版胜出", chosen=3,
   samples=[("深色震撼","红橙大字\n煽动感强"),("学术克制","白底细线\n偏论文"),("杂志编辑","大标题留白\n偏故事"),("商务蓝图","色块分区\n决策感强")],
   line="选D：投资决策要分区清楚，煽动风先排除。",
   note="样张同内容四风格；投资场合选蓝图版，震撼版易误导先排除。"),
  quote=dict(title="原话归类：自己的话当标题",
   rows=[("便宜不是买入理由，逻辑没验证完","低估值不等于机会"),
         ("最坏情况先算，仓位才敢往上加","先算最坏情况"),
         ("财报没出之前，所有判断都是暂时的","判断等财报验证")],
   note="原话为示例口述；正式稿用分析师原话归类，不构成投资建议。"),
  imglist=dict(title="配图清单：生成前先确认",
   rows=[("P5","估值分位看位置","估值分位原图","已确认"),("P6","风险清单先摊开","风险矩阵原表","已确认"),
         ("封面","先讲风险再讲收益","走势图截图","待更新"),("附录","假设可追溯","模型假设表","已确认")],
   note="配图清单示例；行情图注明区间与来源，缺图不编造。"),
  chart=dict(title="看清估值：分位回到中枢下方", type=XL_CHART_TYPE.COLUMN_CLUSTERED,
   cats=["2022","2023","2024","2025"], series=[("估值分位%（示例）",(72,58,44,36))],
   slot_label="原文图位（镂空）", slot="贴入估值分位原图\n注明数据源",
   unit="镂空位 · 估值分位 %（示例，口径见备注）", read="分位36%\n逻辑待财报验证",
   note="证据（示例）：估值方法、样本区间、数据源放备注；示例不可引用，不构成投资建议。"),
  compare=dict(title="砍掉收益承诺：换成风险清单", left="只讲能赚多少", right="先讲最坏会亏多少",
   rows=["收益承诺不可信","风险对应仓位纪律"],
   note="证据（示例）：最坏情景测算与仓位规则放备注。"),
  next=([("等财报验证：逻辑复核","分析负责人","财报后"),("更新风险清单：逐项过","风控支持","每月"),("仓位纪律：写死上限","投资决策","下单前")],
   "证据：假设表与仓位规则放备注；未验证不加仓。"),
  check_title="第8页检查表：投资篇逐项打勾",
  check=["风格锚点已定版","标题出自原话","配图清单已确认","数据源已注明","无收益承诺表述","示例数据已换真"],
  check_note="检查：锚点、原话、清单、来源、无承诺、换真六项。",
  closing=dict(title="风险先行\n收益后置", line="假设与仓位纪律在备注，判断等验证。",
   cta="下一步：等财报 → 过风险清单 → 守仓位上限",
   note="结尾：重申风险与纪律，不构成投资建议。")),
 deck_base(file="04-组织发展.pptx", accent=C("6D28D9"),
  grade="抽卡定风格+原话归类+配图清单；组织发展先讲人效再讲人数",
  kicker="组织发展 · 示例", footer="抽卡定风格 · 原话归类 · 配图清单 · 数据为示例",
  title="先讲人效\n再讲人数", subtitle="结构、梯队、机制、文化，一页讲清",
  meta="组织：＿＿＿　｜　周期：＿＿＿　｜　数据为示例",
  cover_slot_label="组织图位", cover_slot="替换为组织结构图\n竖版裁切 · 脱敏版",
  cover_note="证据：数据为示例结构，正式汇报换真实组织数据并脱敏到部门层级，不点名个人评价。",
  style=dict(title="抽卡定风格：学术克制版胜出", chosen=1,
   samples=[("深色震撼","大字压场\n压迫感强"),("学术克制","白底细线\n讨论感强"),("杂志编辑","大标题留白\n偏宣传"),("商务蓝图","色块分区\n偏汇报")],
   line="选B：组织议题要能讨论，克制版留白给发言。",
   note="样张同内容四风格；组织讨论选克制版，避免压迫感。"),
  quote=dict(title="原话归类：自己的话当标题",
   rows=[("人加了不少，活还是堵在同两个人身上","堵点不在人数"),
         ("梯队断层了，骨干一走项目就停","梯队先于扩张"),
         ("机制不改，招再多人也是重复劳动","机制决定人效")],
   note="原话为示例口述；正式稿用管理者原话归类，个人评价脱敏。"),
  imglist=dict(title="配图清单：生成前先确认",
   rows=[("P5","人效逐季改善","人效趋势原图","已确认"),("P6","梯队断层先补","梯队盘点原表","已脱敏"),
         ("封面","先讲人效再讲人数","组织结构图","已脱敏"),("附录","机制清单可查","机制文档截图","已确认")],
   note="配图清单示例；组织图与盘点表脱敏到部门层级。"),
  chart=dict(title="看清人效：人均产出逐季改善", type=XL_CHART_TYPE.COLUMN_CLUSTERED,
   cats=["Q1","Q2","Q3","Q4"], series=[("人效指数（示例）",(82,90,97,105))],
   slot_label="原文图位（镂空）", slot="贴入人效趋势原图\n注明统计口径",
   unit="镂空位 · 人效指数（示例，口径见备注）", read="人效105\n机制改版后改善",
   note="证据（示例）：产出口径、人数口径、改版节点放备注；示例不可引用。"),
  compare=dict(title="砍掉盲目扩编：换成补梯队机制", left="忙就加人，越加越堵", right="先补梯队与机制",
   rows=["人数多不等于产能高","梯队对应抗风险"],
   note="证据（示例）：堵点分析与梯队盘点放备注，脱敏。"),
  next=([("补梯队断层：关键岗备份","组织负责人","本季度"),("改机制堵点：逐项销账","部门负责人","本月内"),("人效复盘：口径统一","运营支持","下季度")],
   "证据：关键岗清单与堵点台账放备注，脱敏。"),
  check_title="第8页检查表：组织篇逐项打勾",
  check=["风格锚点已定版","标题出自原话","配图清单已确认","个人评价已脱敏","人效口径已注明","示例数据已换真"],
  check_note="检查：锚点、原话、清单、脱敏、口径、换真六项。",
  closing=dict(title="人效先行\n梯队兜底", line="堵点台账在备注，扩编先过机制关。",
   cta="下一步：补梯队 → 销堵点 → 统一口径",
   note="结尾：重申人效与梯队，不点名个人。")),
 deck_base(file="05-社会责任.pptx", accent=C("4D7C0F"),
  grade="抽卡定风格+原话归类+配图清单；社会责任先讲减排实绩再讲形象",
  kicker="社会责任 · 示例", footer="抽卡定风格 · 原话归类 · 配图清单 · 数据为示例",
  title="先讲实绩\n再讲形象", subtitle="减排、社区、供应链、披露，一页讲清",
  meta="主体：＿＿＿　｜　年度：＿＿＿　｜　数据为示例",
  cover_slot_label="现场照片位", cover_slot="替换为项目现场照\n竖版裁切 · 人物授权",
  cover_note="证据：数据为示例结构，未经第三方核查不宣称达标；正式披露换核查数据并注明标准与范围。",
  style=dict(title="抽卡定风格：杂志编辑版胜出", chosen=2,
   samples=[("深色震撼","大字口号\n宣传感强"),("学术克制","白底细线\n偏报告"),("杂志编辑","大标题留白\n纪实感强"),("商务蓝图","色块分区\n偏汇报")],
   line="选C：纪实感压过口号感，实绩页仍克制。",
   note="样张同内容四风格；社会责任选纪实版，口号版易显漂绿先排除。"),
  quote=dict(title="原话归类：自己的话当标题",
   rows=[("减排数字没核查之前，我们不往外报","未核查不宣称"),
         ("社区项目做了三年，照片比口号管用","实绩胜过口号"),
         ("供应链那头没管住，报告写再好也虚","供应链是短板")],
   note="原话为示例口述；正式稿用项目方原话归类，核查状态如实标注。"),
  imglist=dict(title="配图清单：生成前先确认",
   rows=[("P5","排放强度逐年下降","核查报告原图","待核查"),("P6","供应链短板摊开","审计结果原表","已确认"),
         ("封面","先讲实绩再讲形象","项目现场照片","已授权"),("附录","披露口径可查","标准对照表","已确认")],
   note="配图清单示例；照片授权、核查状态逐项标注，缺项不编造。"),
  chart=dict(title="看清减排：排放强度逐年下降", type=XL_CHART_TYPE.COLUMN_CLUSTERED,
   cats=["2022","2023","2024","2025"], series=[("排放强度指数（示例）",(100,92,85,78))],
   slot_label="核查图位（镂空）", slot="贴入核查报告原图\n注明标准与范围",
   unit="镂空位 · 排放强度指数（示例，口径见备注）", read="强度78\n待第三方核查",
   note="证据（示例）：核算标准、范围、核查状态放备注；未核查不宣称达标，示例不可引用。"),
  compare=dict(title="砍掉口号漂绿：换成核查实绩", left="口号拉满，数字没核查", right="核查到哪，披露到哪",
   rows=["形象好不等于真减排","核查对应可信度"],
   note="证据（示例）：核查机构、标准、未覆盖范围放备注。"),
  next=([("送第三方核查：排放数据","责任负责人","本年度"),("补供应链审计：短板销账","采购支持","本季度"),("披露口径统一：标准对照","运营支持","报告前")],
   "证据：核查计划与审计台账放备注；未核查不宣称。"),
  check_title="第8页检查表：责任篇逐项打勾",
  check=["风格锚点已定版","标题出自原话","配图清单已确认","照片授权已确认","核查状态已标注","示例数据已换真"],
  check_note="检查：锚点、原话、清单、授权、核查、换真六项。",
  closing=dict(title="实绩先行\n形象后置", line="核查状态在备注，未核查不宣称达标。",
   cta="下一步：送核查 → 补审计 → 统一口径",
   note="结尾：重申实绩与核查，不新增形象承诺。")),
]

def build(deck):
    prs = Presentation(); prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
    apply_master(prs, deck)
    cover(prs, deck); style_pick(prs, deck); quote_sort(prs, deck); image_list(prs, deck)
    chart_page(prs, deck, page=5); compare(prs, deck, page=6); next_page(prs, deck, page=7)
    checklist8(prs, deck, page=8); closing(prs, deck, page=9)
    assert len(prs.slides._sldIdLst) == 9
    path = os.path.join(OUT, deck["file"]); prs.save(path); print("saved", path)

if __name__ == "__main__":
    for d in DECKS: build(d)
