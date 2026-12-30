from pathlib import Path
import io
import urllib.request
import cairosvg
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "presentation" / "cosmic-cube-experience.pptx"
VIS = ROOT / "assets" / "premium"
slides = [
("宇宙魔方","万界入口，统一协作","将分散的工具、知识与智能体，编排成一个可控、可审计的工作空间。","vision"),
("从碎片化到统一入口","让人围绕目标工作，而不是被工具牵引","多系统切换造成上下文丢失、重复劳动与协作摩擦。统一入口把目标、上下文、工具和结果放在同一条工作链路中。","vision"),
("问题不是工具太少","而是工具之间缺少连续性","上下文割裂｜流程不可见｜权限难治理｜跨系统交接断点。规模越大，协调成本与风险越高。","vision"),
("产品定义","统一交互层 × 能力连接层 × 工作流编排层","宇宙魔方是协作编排层，不替代底层业务系统。它负责理解目标、连接能力、组织执行，并将结果与责任留痕。","architecture"),
("六维能力引擎","感知 · 知识 · 连接 · 编排 · 创造 · 治理","感知理解意图；知识提供可信上下文；连接调用外部能力；编排协调步骤；创造形成资产；治理确保过程可控。","capabilities"),
("从意图到成果","把复杂任务变成可检查的步骤","目标输入 → 上下文检索 → 计划预览 → 授权调用 → 结果校验 → 人工验收。高影响操作保留明确确认点。","workflow"),
("五层总体架构","分层解耦，接口清晰","体验入口、身份与策略、智能编排、连接器与工具、数据与观测。每层职责单一，支持独立演进与替换。","architecture"),
("体验架构","工作台、空间、任务、资产、活动记录","用户始终能看到当前目标、任务状态、所用能力、关键证据和下一步动作；执行过程可暂停、继续或交接。","architecture"),
("可审计的执行闭环","每一步可见、可控、可验证","提出目标 → 计划预览 → 权限检查 → 分步执行 → 结果验证 → 人工验收 → 留痕归档。失败提供重试、回滚或转人工路径。","workflow"),
("连接器生态","让能力通过标准接口进入工作流","通过 API、OAuth 与 Webhook 接入应用和数据源。连接器声明能力范围、数据权限、速率限制、错误语义与风险等级。","capabilities"),
("安全与治理","最小权限，策略先行","RBAC 管角色，ABAC 管上下文；采用短期凭证、密钥隔离、敏感操作审批、策略评估与完整审计。","governance"),
("数据与隐私","只访问完成任务所需的最小范围","按数据分类设置读取、写入、导出与保留策略。对敏感字段实施脱敏、隔离与访问留痕，避免不必要的数据复制。","governance"),
("可靠性与可观测性","让执行质量可量化、可追踪","记录任务状态、调用链、错误码、耗时、成本与人工干预。采用幂等设计、受控重试、超时预算和可解释执行摘要。","workflow"),
("典型应用场景","研究、项目、内容与运营","研究：多源检索与交叉验证；项目：任务拆解与进度同步；内容：素材汇总与审批发布；运营：跨系统数据汇总与例行自动化。","delivery"),
("产品边界","可信交付，不夸大承诺","可落地：软件连接、知识工作、流程自动化与治理。需验证：长链路自主执行与跨组织协作。‘万界’是体验隐喻，不是物理能力。","governance"),
("分阶段交付","先连接，再执行，后协作","阶段一：单用户工作台、基础连接器、只读检索。阶段二：审批工作流、受控写入、审计面板。阶段三：多智能体协作与组织级治理。","delivery"),
("验收指标","用数据证明价值","任务成功率、人工接管率、平均完成时长、单任务成本、权限违规数、审计覆盖率与用户满意度。上线前定义基线和目标阈值。","delivery"),
("让复杂协作变得清晰、可控、可持续","不是更多工具的堆叠","而是让工具围绕目标协同工作的统一体验。以明确授权、可验证结果和可追溯责任，建立值得信任的自动化。","vision"),
]
prs=Presentation()
prs.slide_width=Inches(13.333)
prs.slide_height=Inches(7.5)
blank=prs.slide_layouts[6]
NAVY=RGBColor(5,10,25); WHITE=RGBColor(242,247,255); MUTED=RGBColor(173,193,225); CYAN=RGBColor(86,229,255)

# Official NASA scientific imagery is fetched during the GitHub Actions build.
PHOTO_DIR = ROOT / 'assets' / 'downloaded'
PHOTO_DIR.mkdir(parents=True, exist_ok=True)
NASA_IMAGES = {
    'cosmic_web': 'https://svs.gsfc.nasa.gov/vis/a010000/a010900/a010943/test__left_00999.jpg',
    'planets': 'https://assets.science.nasa.gov/dynamicimage/assets/science/psd/solar/2023/10/planets3x3_pluto_colorMercury_axis_tilt_1080p.00001_print-1.jpg?format=jpeg&w=3072',
}
for key, url in NASA_IMAGES.items():
    target = PHOTO_DIR / f'{key}.jpg'
    if not target.exists():
        request = urllib.request.Request(url, headers={'User-Agent': 'CosmicCubePresentation/1.0'})
        with urllib.request.urlopen(request, timeout=45) as response:
            target.write_bytes(response.read())

def add_text(slide, text, x,y,w,h,size,color,bold=False):
    box=slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf=box.text_frame; tf.clear(); tf.word_wrap=True
    p=tf.paragraphs[0]; p.text=text
    p.font.name="Noto Sans CJK SC"; p.font.size=Pt(size); p.font.bold=bold; p.font.color.rgb=color
    return box

for idx,(title,sub,body,visual) in enumerate(slides,1):
    s=prs.slides.add_slide(blank)
    s.background.fill.solid(); s.background.fill.fore_color.rgb=NAVY
    s.shapes.add_shape(1, Inches(0), Inches(0), Inches(13.333), Inches(.07)).fill.solid()
    bar=s.shapes[0]; bar.fill.fore_color.rgb=CYAN; bar.line.fill.background()
    add_text(s, f"COSMIC CUBE  /  {idx:02d}                                      EXPERIENCE DESIGN", .65,.35,12,.3,9,CYAN,True)
    if idx in (1,5,7,9,11,16,18):
        png=cairosvg.svg2png(url=str(VIS/f"{visual}.svg"), output_width=1600, output_height=900)
        s.shapes.add_picture(io.BytesIO(png), Inches(.55), Inches(1.0), width=Inches(12.23), height=Inches(6.0))
        if idx == 1:
            s.shapes.add_picture(str(PHOTO_DIR / 'cosmic_web.jpg'), Inches(8.55), Inches(1.42), width=Inches(3.55), height=Inches(2.0))
            add_text(s, 'NASA SVS · Dark-matter cosmic-web simulation', 8.55,3.48,3.6,.25,8,MUTED)
        elif idx == 16:
            s.shapes.add_picture(str(PHOTO_DIR / 'planets.jpg'), Inches(8.25), Inches(1.5), width=Inches(3.8), height=2.14)
            add_text(s, 'NASA Science · Solar-system planetary mosaic', 8.25,3.7,3.8,.25,8,MUTED)
        # Add concise foreground title panel for readability
        panel=s.shapes.add_shape(1, Inches(.9), Inches(5.55), Inches(11.5), Inches(1.05))
        panel.fill.solid(); panel.fill.fore_color.rgb=RGBColor(7,18,40); panel.fill.transparency=12
        panel.line.color.rgb=CYAN; panel.line.transparency=65
        add_text(s,title,.0+1.2,5.67,10.7,.42,24,WHITE,True)
        add_text(s,sub,1.2,6.12,10.7,.3,12,MUTED)
    else:
        add_text(s,title,.85,1.35,11.6,1.0,31,WHITE,True)
        add_text(s,sub,.9,2.5,11.2,.75,21,CYAN,True)
        add_text(s,body,.9,3.55,10.9,1.65,18,MUTED)
        png=cairosvg.svg2png(url=str(VIS/f"{visual}.svg"), output_width=900, output_height=506)
        s.shapes.add_picture(io.BytesIO(png), Inches(7.6), Inches(4.65), width=Inches(4.9), height=Inches(2.75))
        add_text(s,"核心原则  /  可观察 · 可授权 · 可验证 · 可追溯",.9,6.65,6.2,.3,10,CYAN,True)
    add_text(s,f"{idx:02d}  /  18",11.9,7.12,.8,.2,9,MUTED)
prs.save(OUT)
deck=Presentation(OUT)
assert len(deck.slides)==18, len(deck.slides)
assert len(list(PHOTO_DIR.glob('*.jpg'))) >= 2
print(f'Built {OUT} with {len(deck.slides)} slides and embedded NASA imagery')

# Premium rendering build marker: 18-slide deck validation enabled.
