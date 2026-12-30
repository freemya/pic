from pathlib import Path
import io, urllib.request
import cairosvg
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "presentation" / "cosmic-cube-experience.pptx"
VIS = ROOT / "assets" / "premium"
PHOTO_DIR = ROOT / "assets" / "downloaded"
PHOTO_DIR.mkdir(parents=True, exist_ok=True)
COVER_URL = "https://raw.githubusercontent.com/freemya/pic/main/cosmic.png"
COVER = PHOTO_DIR / "cosmic.png"
if not COVER.exists():
    req = urllib.request.Request(COVER_URL, headers={"User-Agent":"CosmicCubeDeck/1.0"})
    with urllib.request.urlopen(req, timeout=60) as response:
        COVER.write_bytes(response.read())
assert COVER.stat().st_size > 500_000, "Source cover image download looks incomplete"

# Every topic and phrase below is derived from the supplied cosmic.png infographic.
# Extraordinary abilities are explicitly framed as fictional/speculative concepts.
slides = [
("总览｜宇宙魔方是什么","掌控空间、连接万界、实现无限可能的终极神器","原图将宇宙魔方设定为一个连接空间、时间、能量与多元现实的核心装置。整套演示按原图板块逐项解释。","vision","概念总览"),
("核心功能 01｜空间穿梭","瞬间抵达任何地点，甚至跨越宇宙","设定说明：空间穿梭意味着突破常规距离限制，在不同地点或宇宙之间建立快速通道。它是故事中的能力设定，不是现实可用的交通技术。","workflow","空间穿梭"),
("核心功能 02｜时间操控","回溯、加速、暂停时间，掌控时间流向","设定说明：时间操控包含回到过去、加快或减缓时间进程等想象。故事创作时需要明确规则、代价与因果边界，避免能力没有限制。","architecture","时间操控"),
("核心功能 03｜能量无限","吸收宇宙能量并转化为任意形式","设定说明：魔方可吸收、储存并转换能量，支持不同场景下的能量调用。可将能量来源、转换效率和使用代价设为世界观规则。","capabilities","能量转换"),
("核心功能 04｜规则重构","修改物理规则，创造全新现实","设定说明：规则重构意味着在设定范围内改变世界运行规则。叙事中应定义可修改的规则范围，以及修改后对环境和角色的影响。","governance","规则重构"),
("核心功能 05｜多元连接","打开平行宇宙之门，实现跨维度交流","设定说明：多元连接让不同平行世界建立联系，支持跨世界探索、信息交换与角色互动。可用入口条件和稳定性构建剧情张力。","architecture","多元连接"),
("终极特性 01｜无限维度","可穿梭任意空间与时间","这是原图中的世界观属性：魔方不受单一空间维度限制。可在故事中用维度层级、通行条件和认知门槛来解释。","vision","无限维度"),
("终极特性 02｜全能能量","汲取并转化宇宙能量","设定强调能量的广泛来源与多种转换形式。为保持故事张力，可补充容量、稳定性或使用者承载能力等约束。","capabilities","全能能量"),
("终极特性 03｜多元现实","连接平行宇宙与多重世界","魔方可以作为多重世界之间的枢纽。不同世界可以拥有不同历史、规则与生态，连接后也可能产生冲突或连锁影响。","architecture","多元现实"),
("终极特性 04｜意识共鸣","与持有者心灵完全融合","意识共鸣描述装置与持有者之间的深层连接。可以延展为意念触发、情绪反馈或共同成长等叙事机制。","vision","意识共鸣"),
("终极特性 05｜规则重构","改变物理与法则","该特性与核心功能中的规则重构相呼应：前者强调魔方的属性，后者强调具体使用方式。应明确改变规则的范围与后果。","governance","规则重构"),
("终极特性 06｜永恒存在","不受时间与毁灭的限制","原图将魔方设定为具有永恒性。可把它作为世界观中的古老遗物或宇宙常量，同时设计封印、失联或认知限制等情节条件。","delivery","永恒存在"),
("应用实例 01｜星际旅行与探索","瞬间穿越星系，探索未知的宇宙","场景拆解：选择目的地、开启空间通道、完成穿越并探索新区域。故事重点可放在未知环境、文明发现和探索伦理上。","delivery","星际探索"),
("应用实例 02｜拯救与守护","穿越时空拯救文明，阻止灾难的发生","场景拆解：识别危机、寻找可介入的时间节点、执行救援并面对因果影响。应设置干预边界，让选择具有真实叙事代价。","governance","拯救守护"),
("应用实例 03｜无限创造","构建理想世界，创造属于你的宇宙规则","场景拆解：提出世界构想、定义基础规则、生成环境与文明，再观察规则之间是否一致。适合用于世界观构建与创意设计。","capabilities","无限创造"),
("应用实例 04｜终极对决","操控时空与能量，击败一切敌人","场景拆解：识别对手能力、选择空间或能量策略、设置反制机制。为了保持冲突张力，对手也应有机会利用规则漏洞。","workflow","终极对决"),
("应用实例 05｜智慧进化","连接宇宙智慧，解锁无尽知识与力量","场景拆解：接入不同文明的知识、交叉理解并形成新洞见。可加入知识筛选、认知负荷和信息可信度等限制。","architecture","智慧进化"),
("超凡能力 01｜瞬移万里","一念之间，跨越星海","能力表现：以意念选择地点并完成空间转移。故事呈现可强调出发点、目的地和穿越过程，让读者理解能力如何改变行动半径。","workflow","瞬移万里"),
("超凡能力 02｜逆转时空","回到过去，或改变未来","能力表现：回到既定事件之前，或改变事件走向。建议明确时间线是否分支、记忆是否保留，以及改变历史需要付出的代价。","architecture","逆转时空"),
("超凡能力 03｜创造宇宙","从无到有，构建全新世界","能力表现：从初始条件出发，逐步构建空间、物质、生态与文明。可用一套一致的创世规则保证世界细节自洽。","capabilities","创造宇宙"),
("超凡能力 04｜能量无限","点亮星辰，驱动无限可能","能力表现：将能量转化为光、热、动力或其他形式。可通过规模、精度和稳定性体现能力层级，而不是只用数值堆叠。","vision","能量无限"),
("使用方式 01｜以意念唤醒魔方","或通过特定仪式启动","第一步：建立持有者与魔方的连接。原图给出意念唤醒或特定仪式两种启动方式，可将其写成不同角色的专属入口。","workflow","唤醒魔方"),
("使用方式 02｜明确你的目标与愿望","如穿越、创造、守护","第二步：明确希望实现的目标。目标越具体，越容易在故事中展示魔方选择了哪种能力、产生了什么结果。","delivery","明确目标"),
("使用方式 03｜借助魔方实现愿望","调用对应力量完成行动","第三步：调用对应能力并呈现结果。建议在设定中加入确认、代价或后果，让每次使用都推动情节，而非直接跳过冲突。","governance","实现愿望"),
("设定边界｜让无限可能仍然可信","能力越强，规则越需要清晰","本演示依据原图展开概念解释。空间穿梭、时间操控、无限能量和规则重构均属于科幻/幻想设定，不代表现实已证实的技术或物理能力。","governance","设定边界"),
("结语｜不只是力量，更是无限可能的开始","宇宙魔方：一个关于探索、创造与守护的想象","从穿越空间到连接多元现实，宇宙魔方为故事提供统一的能力核心。真正让世界观成立的，是清晰的规则、角色选择与行动后果。","vision","无限可能"),
]

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
blank = prs.slide_layouts[6]
NAVY = RGBColor(4, 9, 24)
PANEL = RGBColor(9, 21, 44)
WHITE = RGBColor(242, 247, 255)
MUTED = RGBColor(177, 195, 222)
CYAN = RGBColor(89, 225, 255)
GOLD = RGBColor(255, 204, 133)

def add_text(slide, text, x, y, w, h, size, color, bold=False, align=PP_ALIGN.LEFT):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = Inches(.02)
    tf.margin_right = Inches(.02)
    tf.margin_top = Inches(.02)
    p = tf.paragraphs[0]
    p.text = text
    p.alignment = align
    p.font.name = "Noto Sans CJK SC"
    p.font.size = Pt(size)
    p.font.bold = bold
    p.font.color.rgb = color
    return box

def add_bg(slide, index):
    # Deep-space canvas with layered nebula panels and a restrained star field.
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = NAVY
    haze = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(7.0), Inches(-1.45), Inches(8.4), Inches(8.4))
    haze.fill.solid()
    haze.fill.fore_color.rgb = RGBColor(13, 37, 76)
    haze.fill.transparency = 30
    haze.line.fill.background()
    haze2 = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(8.6), Inches(1.0), Inches(4.8), Inches(4.8))
    haze2.fill.solid()
    haze2.fill.fore_color.rgb = RGBColor(40, 24, 82)
    haze2.fill.transparency = 48
    haze2.line.fill.background()
    # fine orbital grid
    for x in range(0, 14):
        line = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x), Inches(.35), Inches(x), Inches(7.15))
        line.line.color.rgb = RGBColor(38, 68, 112)
        line.line.transparency = 78
        line.line.width = Pt(.35)
    for y in range(1, 8):
        line = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(.25), Inches(y), Inches(13.05), Inches(y))
        line.line.color.rgb = RGBColor(38, 68, 112)
        line.line.transparency = 82
        line.line.width = Pt(.35)
    # deterministic stars
    for n in range(58):
        x = ((n * 173) % 1270) / 100 + .18
        y = ((n * 97) % 680) / 100 + .12
        dot = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(y), Inches(.018 if n % 5 else .035), Inches(.018 if n % 5 else .035))
        dot.fill.solid()
        dot.fill.fore_color.rgb = RGBColor(150, 207, 255)
        dot.fill.transparency = 20 + (n % 4) * 15
        dot.line.fill.background()
    rail = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, Inches(.045))
    rail.fill.solid()
    rail.fill.fore_color.rgb = CYAN
    rail.line.fill.background()
    # small section index marker
    add_text(slide, "COSMIC CUBE  /  FIELD NOTES", .62, .22, 6.2, .24, 8, CYAN, True)

def add_line(slide, x1, y1, x2, y2, color=CYAN, width=1.6, transparency=0):
    ln = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    ln.line.color.rgb = color
    ln.line.width = Pt(width)
    ln.line.transparency = transparency
    return ln

def add_cube_hero(slide, idx):
    # Layered wireframe cube, orbital rings and luminous core: all native editable vectors.
    cx, cy = 10.05, 3.95
    for w, h, trans, col in [(4.55, 4.55, 76, RGBColor(38, 121, 177)),
                             (3.72, 3.72, 67, RGBColor(55, 163, 213))]:
        ring = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx-w/2), Inches(cy-h/2), Inches(w), Inches(h))
        ring.fill.background()
        ring.line.color.rgb = col
        ring.line.width = Pt(1.1)
        ring.line.transparency = trans
    # Isometric cube vertices
    top = (cx, cy-1.42)
    left = (cx-1.28, cy-.68)
    right = (cx+1.28, cy-.68)
    mid = (cx, cy+.05)
    ll = (cx-1.28, cy+.82)
    rr = (cx+1.28, cy+.82)
    bottom = (cx, cy+1.56)
    edges = [(top,left),(top,right),(left,mid),(right,mid),(left,ll),(right,rr),(ll,bottom),(rr,bottom),(mid,bottom),(mid,top)]
    for a,b in edges:
        add_line(slide, a[0],a[1],b[0],b[1], CYAN, 2.0, 4)
    # translucent core
    core = slide.shapes.add_shape(MSO_SHAPE.DIAMOND, Inches(cx-.52), Inches(cy-.58), Inches(1.04), Inches(1.16))
    core.fill.solid()
    core.fill.fore_color.rgb = RGBColor(32, 116, 160)
    core.fill.transparency = 35
    core.line.color.rgb = GOLD
    core.line.width = Pt(1.4)
    # orbiting satellites and energy traces
    for j, (dx,dy) in enumerate([(-2.15,-1.25),(2.0,-.98),(1.95,1.22),(-1.95,1.28)]):
        node = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx+dx-.07), Inches(cy+dy-.07), Inches(.14), Inches(.14))
        node.fill.solid()
        node.fill.fore_color.rgb = GOLD if j % 2 else CYAN
        node.line.fill.background()
    add_line(slide, 7.48, 5.93, 12.55, 5.93, GOLD, .8, 55)
    add_text(slide, "SPACE  /  TIME  /  ENERGY  /  REALITY", 7.35, 6.08, 5.5, .22, 8, MUTED, True, PP_ALIGN.CENTER)
    add_text(slide, f"0{idx:02d}", 11.82, 1.08, .8, .5, 20, GOLD, True, PP_ALIGN.RIGHT)

# Slide 1: preserve the exact supplied infographic as the opening page, without cropping.
s = prs.slides.add_slide(blank)
s.background.fill.solid()
s.background.fill.fore_color.rgb = NAVY
from PIL import Image
im = Image.open(COVER)
iw, ih = im.size
ratio = iw / ih
max_h = 7.28
pic_h = max_h
pic_w = pic_h * ratio
if pic_w > 13.0:
    pic_w = 13.0
    pic_h = pic_w / ratio
s.shapes.add_picture(str(COVER), Inches((13.333-pic_w)/2), Inches((7.5-pic_h)/2), width=Inches(pic_w), height=Inches(pic_h))
add_text(s, "原始概念总览图｜用户提供", .35, 7.22, 5.0, .18, 8, MUTED)

for i, (title, subtitle, body, visual, tag) in enumerate(slides, start=2):
    s = prs.slides.add_slide(blank)
    add_bg(s, i)
    # Editorial hierarchy: oversized chapter number, concise headline, luminous subhead.
    add_text(s, f"{i-1:02d}", .72, .78, 1.15, 1.0, 46, CYAN, True)
    add_text(s, title, 1.92, .92, 10.3, .68, 26, WHITE, True)
    add_line(s, 1.94, 1.72, 6.85, 1.72, CYAN, 1.2, 20)
    add_text(s, subtitle, 1.94, 1.92, 6.05, .78, 19, GOLD, True)
    # Glass-like editorial copy panel with a bright left edge.
    panel = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(1.92), Inches(3.05), Inches(5.35), Inches(2.62))
    panel.fill.solid()
    panel.fill.fore_color.rgb = RGBColor(8, 23, 48)
    panel.fill.transparency = 10
    panel.line.color.rgb = RGBColor(48, 130, 177)
    panel.line.transparency = 28
    panel.line.width = Pt(1.1)
    accent = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(1.92), Inches(3.35), Inches(.045), Inches(1.95))
    accent.fill.solid()
    accent.fill.fore_color.rgb = CYAN
    accent.line.fill.background()
    add_text(s, "FIELD INTELLIGENCE  /  " + tag.upper(), 2.2, 3.32, 4.7, .3, 9, CYAN, True)
    add_text(s, body, 2.2, 3.88, 4.55, 1.35, 15, MUTED)
    # The right half becomes a recurring visual signature rather than a small unrelated diagram.
    add_cube_hero(s, i-1)
    add_text(s, "概念设定 · 科幻 / 幻想表达", 1.94, 6.68, 5.4, .24, 8, MUTED)
    add_text(s, f"{i:02d}  /  {len(slides)+1:02d}", 11.55, 6.68, 1.0, .24, 9, CYAN, True, PP_ALIGN.RIGHT)

prs.save(OUT)
check = Presentation(OUT)
assert len(check.slides) == len(slides) + 1, (len(check.slides), len(slides)+1)
assert len(check.slides[0].shapes) >= 1
assert all(len(sl.shapes) >= 4 for sl in list(check.slides)[1:])
print(f"Built {OUT}; slides={len(check.slides)}; source_cover={iw}x{ih}; source_bytes={COVER.stat().st_size}")
