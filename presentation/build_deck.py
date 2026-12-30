from pathlib import Path
import io
import cairosvg
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "presentation" / "cosmic-cube-experience.pptx"
prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
blank = prs.slide_layouts[6]

def add_svg(path):
    png = cairosvg.svg2png(url=str(path), output_width=1920, output_height=1080)
    slide = prs.slides.add_slide(blank)
    slide.shapes.add_picture(io.BytesIO(png), 0, 0, width=prs.slide_width, height=prs.slide_height)

hero = ROOT / "assets" / "cosmic-cube-4k.svg"
if hero.exists():
    add_svg(hero)
for name in ["vision", "capabilities", "architecture", "workflow", "governance", "delivery"]:
    add_svg(ROOT / "presentation" / "visuals" / (name + ".svg"))

slide = prs.slides.add_slide(blank)
slide.background.fill.solid()
slide.background.fill.fore_color.rgb = RGBColor(5, 11, 27)
tb = slide.shapes.add_textbox(Inches(.8), Inches(.55), Inches(11.8), Inches(1))
p = tb.text_frame.paragraphs[0]
p.text = "研究依据与落地边界"
p.font.size = Pt(30)
p.font.bold = True
p.font.color.rgb = RGBColor(240, 245, 255)
rows = [
    "Microsoft Learn｜AI Agent Orchestration Patterns：编排、安全通信、最小权限与审计",
    "Microsoft Learn｜Develop an Agentic RAG Solution：检索工具化、动态检索与结果评估",
    "Google Cloud｜Agentic AI Design Patterns：协调器、并行任务与多智能体模式",
    "AWS Architecture Blog｜Governed, Observable Loop：步骤级追踪、延迟、Token 与工具状态",
    "AWS Machine Learning Blog｜AgentOps：治理安全、评估、运维与可观测性",
    "",
    "说明：本演示为概念参考架构，不代表仓库已部署相应云服务或已实现全部能力。",
    "实施前应结合身份源、数据分类、风险等级、SLA 与合规要求完成技术评审。",
]
for i, row in enumerate(rows):
    box = slide.shapes.add_textbox(Inches(1), Inches(1.75 + i * .58), Inches(11.3), Inches(.48))
    para = box.text_frame.paragraphs[0]
    para.text = row
    para.font.size = Pt(17 if i < 5 else 15)
    para.font.color.rgb = RGBColor(183, 201, 235)
prs.save(OUT)
print(OUT)
