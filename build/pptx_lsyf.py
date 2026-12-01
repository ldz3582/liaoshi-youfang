# -*- coding: utf-8 -*-
"""生成路演 PPT（16:9，暖色设计，可编辑文本 + 真实截图）。"""

from pathlib import Path

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt
from pptx.oxml.ns import qn

ROOT = Path(__file__).resolve().parents[1]
SHOTS = ROOT / "docs" / "shots"
OUT = ROOT / "docs" / "路演PPT_聊食有方.pptx"

BG = RGBColor(0xF6, 0xF2, 0xEA)
PANEL = RGBColor(0xFF, 0xFD, 0xF9)
INK = RGBColor(0x24, 0x1F, 0x19)
MUTED = RGBColor(0x6D, 0x63, 0x57)
LINE = RGBColor(0xE5, 0xDE, 0xD2)
BRAND = RGBColor(0xC0, 0x56, 0x21)
BRAND2 = RGBColor(0xE0, 0x8A, 0x4E)
GREEN = RGBColor(0x2F, 0x7D, 0x4F)
DARK = RGBColor(0x2C, 0x24, 0x1C)
CREAM = RGBColor(0xF8, 0xF1, 0xE7)

FONT = "PingFang SC"


def set_font(run, size=14, bold=False, color=INK, name=FONT, italic=False):
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.name = name
    run.font.color.rgb = color
    rPr = run._r.get_or_add_rPr()
    ea = rPr.find(qn("a:ea"))
    if ea is None:
        ea = rPr.makeelement(qn("a:ea"), {})
        rPr.append(ea)
    ea.set("typeface", name)


def text(slide, x, y, w, h, content, size=14, bold=False, color=INK,
         align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, line=1.25, space_after=0):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = 0
    tf.margin_top = tf.margin_bottom = 0
    lines = content if isinstance(content, list) else [content]
    for i, ln in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line
        p.space_after = Pt(space_after)
        if isinstance(ln, tuple):
            txt, kw = ln
        else:
            txt, kw = ln, {}
        r = p.add_run()
        r.text = txt
        set_font(r, size=kw.get("size", size), bold=kw.get("bold", bold),
                 color=kw.get("color", color), italic=kw.get("italic", False))
    return box


def rect(slide, x, y, w, h, fill=PANEL, line_color=None, radius=True, line_w=0.75):
    shape = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE if radius else MSO_SHAPE.RECTANGLE,
        Inches(x), Inches(y), Inches(w), Inches(h))
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill
    if line_color is None:
        shape.line.fill.background()
    else:
        shape.line.color.rgb = line_color
        shape.line.width = Pt(line_w)
    shape.shadow.inherit = False
    if radius:
        shape.adjustments[0] = 0.08
    return shape


def chip(slide, x, y, w, h, label, fill=CREAM, color=BRAND, size=11):
    rect(slide, x, y, w, h, fill=fill, line_color=LINE, radius=True)
    text(slide, x, y + 0.04, w, h - 0.05, label, size=size, bold=True, color=color,
         align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)


def new_slide(prs, bg=BG):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    s.background.fill.solid()
    s.background.fill.fore_color.rgb = bg
    return s


def header(slide, kicker, title, sub=""):
    text(slide, 0.7, 0.42, 8, 0.28, kicker, size=10.5, bold=True, color=BRAND)
    text(slide, 0.7, 0.72, 11.9, 0.75, title, size=30, bold=True, color=INK)
    if sub:
        text(slide, 0.7, 1.48, 11.9, 0.4, sub, size=13, color=MUTED)
    # 顶部细线
    ln = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.7), Inches(1.38), Inches(0.55), Inches(0.05))
    ln.fill.solid(); ln.fill.fore_color.rgb = BRAND; ln.line.fill.background(); ln.shadow.inherit = False


def footer(slide, n):
    text(slide, 0.7, 7.08, 6, 0.24, "聊食有方 · 校园体质 / 三餐 / 健身智能体", size=9, color=MUTED)
    text(slide, 11.8, 7.08, 0.8, 0.24, f"{n:02d}", size=9, color=MUTED, align=PP_ALIGN.RIGHT)


def picture(slide, path, x, y, w, h=None, border=True):
    kw = {"width": Inches(w)}
    if h:
        kw["height"] = Inches(h)
    pic = slide.shapes.add_picture(str(path), Inches(x), Inches(y), **kw)
    if border:
        pic.line.color.rgb = LINE
        pic.line.width = Pt(0.75)
    return pic


def note(slide, content):
    slide.notes_slide.notes_text_frame.text = content


prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)

# ============================================================ 01 封面
s = new_slide(prs, DARK)
band = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, Inches(7.5))
band.fill.solid(); band.fill.fore_color.rgb = DARK; band.line.fill.background(); band.shadow.inherit = False
circ = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(9.4), Inches(-1.6), Inches(6.2), Inches(6.2))
circ.fill.solid(); circ.fill.fore_color.rgb = RGBColor(0x3E, 0x2C, 0x1D); circ.line.fill.background(); circ.shadow.inherit = False
circ2 = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(10.6), Inches(3.2), Inches(4.6), Inches(4.6))
circ2.fill.solid(); circ2.fill.fore_color.rgb = RGBColor(0x34, 0x27, 0x1B); circ2.line.fill.background(); circ2.shadow.inherit = False

logo = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), Inches(0.62), Inches(0.52), Inches(0.52))
logo.fill.solid(); logo.fill.fore_color.rgb = BRAND; logo.line.fill.background(); logo.shadow.inherit = False
text(s, 0.8, 0.70, 0.52, 0.36, "食", size=18, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF), align=PP_ALIGN.CENTER)
text(s, 1.45, 0.66, 6, 0.3, "聊食有方", size=17, bold=True, color=CREAM)
text(s, 1.45, 0.98, 6, 0.24, "聊城大学校园健康智能体", size=10, color=RGBColor(0x9D, 0x8C, 0x79))

text(s, 0.8, 1.95, 9.6, 0.3, "LIAOCHENG UNIVERSITY · CAMPUS HEALTH", size=11, bold=True, color=RGBColor(0xE8, 0xB9, 0x8F))
text(s, 0.8, 2.35, 10.6, 2.1, [
    ("先测体质，", {"size": 46, "bold": True, "color": CREAM}),
    ("再让 AI 把今天吃什么和怎么练", {"size": 40, "bold": True, "color": CREAM}),
    ("算清楚。", {"size": 46, "bold": True, "color": BRAND2}),
], line=1.22)
text(s, 0.8, 4.85, 8.6, 0.9,
     "登录 → 体质检测 → 三餐方案 → 一键下单 → 食堂接单，再加一份能打卡的四周健身计划。",
     size=14, color=RGBColor(0xC9, 0xB4, 0x9F), line=1.7)
chip(s, 0.8, 5.62, 1.55, 0.4, "智能体 · 高阶组")
chip(s, 2.5, 5.62, 1.5, 0.4, "三 Agent 协同")
chip(s, 4.15, 5.62, 1.35, 0.4, "BYOK 双引擎")
text(s, 0.8, 6.55, 10, 0.3, "课程：软件测试 · 黑客松期中作业    组别：第 __ 组    组员：________ / ________    2026-12-01",
     size=10, color=RGBColor(0x8F, 0x7D, 0x6A))
note(s, "开场 20 秒：一个每天都要回答、却很少有人按体质回答的问题。我们把这件事算清楚。")

# ============================================================ 02 痛点
s = new_slide(prs)
header(s, "01 / WHY", "校园里「吃什么」是一个高频、低质量的决策", "不是没有选择，而是选择缺少依据")

cards = [
    ("选择困难", "窗口多、时间紧，最后总是那几样", "每天 3 次 × 一学期 100 天 = 300 次决策"),
    ("营养不透明", "价格看得见，热量与蛋白看不见", "减脂人群常把「少吃」当成「会吃」"),
    ("练不对", "想练但不知道练什么、怎么加量", "新手最容易在头两周练伤或放弃"),
]
for i, (t, d, m) in enumerate(cards):
    x = 0.7 + i * 4.12
    rect(s, x, 1.95, 3.82, 2.35)
    text(s, x + 0.28, 2.18, 3.3, 0.4, t, size=19, bold=True, color=INK)
    text(s, x + 0.28, 2.7, 3.3, 0.8, d, size=12.5, color=MUTED, line=1.6)
    text(s, x + 0.28, 3.62, 3.3, 0.5, m, size=10.5, color=BRAND, line=1.5)

rect(s, 0.7, 4.65, 11.93, 1.55, fill=PANEL, line_color=LINE)
text(s, 1.0, 4.9, 11.3, 0.5, "我们把问题收敛成一句可验收的话：", size=12, color=MUTED)
text(s, 1.0, 5.3, 11.3, 0.7,
     "输入体质与目标 → 输出今天三餐怎么吃、去哪儿取 → 再给一份能坚持的四周训练计划。",
     size=19, bold=True, color=BRAND)
text(s, 0.7, 6.55, 11.9, 0.4, "范围只做校内三食堂堂食，不做外卖、代取、药品与经营建议——先把一条链路做透。",
     size=11, color=MUTED)
footer(s, 2)
note(s, "痛点三连：选择困难、营养不透明、练不对。收敛成一句可验收的话。")

# ============================================================ 03 主链路
s = new_slide(prs)
header(s, "02 / LOOP", "一条完整闭环，五步，无分支回绕", "教师验收：未参与开发的同学不看说明书也能走完")
steps = [("01", "登录", "学号 / 商家账号"), ("02", "体质检测", "17 题 · 规则评估"),
         ("03", "三餐方案", "三 Agent · 11 项自检"), ("04", "一键下单", "按餐下单 · 模拟支付"),
         ("05", "食堂接单", "接单 → 制作 → 出餐")]
for i, (n, t, d) in enumerate(steps):
    x = 0.7 + i * 2.52
    rect(s, x, 2.05, 2.16, 1.55)
    text(s, x + 0.22, 2.2, 0.5, 0.3, n, size=11, bold=True, color=BRAND)
    text(s, x + 0.22, 2.55, 1.8, 0.4, t, size=16, bold=True, color=INK)
    text(s, x + 0.22, 3.05, 1.8, 0.45, d, size=10.5, color=MUTED, line=1.4)
    if i < 4:
        arrow = s.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(x + 2.2), Inches(2.68), Inches(0.28), Inches(0.26))
        arrow.fill.solid(); arrow.fill.fore_color.rgb = BRAND2; arrow.line.fill.background(); arrow.shadow.inherit = False

rect(s, 0.7, 3.9, 11.93, 2.3, fill=DARK, line_color=None)
text(s, 1.0, 4.1, 2.2, 0.3, "为什么能独立走完", size=11, bold=True, color=RGBColor(0xE8, 0xB9, 0x8F))
cols = [
    ("学生端", "登录 → 检测 → 方案 → 下单 → 看订单", "5 步，无分支"),
    ("商家端", "待接单 → 制作 → 待取餐 → 完成", "4 个状态，单向流转"),
    ("方案页", "每餐 11 项自检 + 8 步 trace", "可展开复核"),
]
for i, (a, b, c) in enumerate(cols):
    x = 1.0 + i * 3.85
    text(s, x, 4.55, 3.5, 0.3, a, size=13, bold=True, color=CREAM)
    text(s, x, 4.95, 3.5, 0.5, b, size=11, color=CREAM, line=1.45)
    text(s, x, 5.55, 3.5, 0.3, c, size=10, color=RGBColor(0xB7, 0xA1, 0x8C))
footer(s, 3)
note(s, "五步闭环。右侧是真实界面截图，每餐 11/11 达标，过程可展开。")

# ============================================================ 04 体质
s = new_slide(prs)
header(s, "03 / ASSESSMENT", "先算清楚你该吃多少、该练什么", "确定性规则，不靠大模型猜；同一份答案永远同一结果")
picture(s, SHOTS / "08-profile.png", 6.55, 1.9, 6.1)
text(s, 0.7, 1.95, 5.5, 0.4, "17 题 → 一份体质档案", size=15, bold=True, color=INK)
text(s, 0.7, 2.42, 5.5, 4.0, [
    ("身体成分", {"size": 11, "bold": True, "color": BRAND}),
    ("BMI · BMR（Mifflin-St Jeor）· TDEE", {"size": 11.5, "color": MUTED}),
    ("目标与安全兜底", {"size": 11, "bold": True, "color": BRAND}),
    ("减脂 −400 / 增肌 +300 / 控糖 −200 kcal；BMI < 18.5 自动改均衡", {"size": 11.5, "color": MUTED}),
    ("每日目标", {"size": 11, "bold": True, "color": BRAND}),
    ("热量下限 1200 kcal；蛋白按 1.2–1.8 g/kg；三餐 3:4:3", {"size": 11.5, "color": MUTED}),
    ("体质分与倾向", {"size": 11, "bold": True, "color": BRAND}),
    ("身体成分 25 + 运动 25 + 三餐 20 + 睡眠 20 + 活动 10", {"size": 11.5, "color": MUTED}),
], line=1.5, space_after=2)
rect(s, 0.7, 5.95, 5.5, 0.85, fill=CREAM, line_color=LINE)
text(s, 0.95, 6.08, 5.0, 0.6, "结果只用于饮食与运动建议，不构成医学诊断。", size=10.5, color=MUTED, line=1.5)
footer(s, 4)
note(s, "确定性规则：BMI、BMR、TDEE、热量、蛋白、体质分。BMI 偏低会自动改目标，这是安全兜底。")

# ============================================================ 05 三 Agent
s = new_slide(prs)
header(s, "04 / AGENT", "方案不是大模型随口编的，是三个 Agent 算出来的", "任务拆解 · 工具调用 · 知识库检索 · 反思校验")
agents = [
    ("检索 Agent", "按食堂 / 预算 / 辣度 / 忌口 / 素食过滤", "拆成 主食 · 蛋白 · 蔬菜 · 汤 四类", 0.7),
    ("搭配 Agent", "枚举组合，逐组校验六条硬约束", "按营养富余与性价比打分排序", 4.55),
    ("评析 Agent", "11 项营养自检，只评判不生成", "不达标定向补生成，最多 2 轮", 8.4),
]
for t, d1, d2, x in agents:
    rect(s, x, 2.0, 3.55, 2.15)
    text(s, x + 0.28, 2.2, 3.0, 0.35, t, size=17, bold=True, color=BRAND)
    text(s, x + 0.28, 2.7, 3.05, 0.6, d1, size=10.5, color=INK, line=1.5)
    text(s, x + 0.28, 3.35, 3.0, 0.6, d2, size=11.5, color=MUTED, line=1.5)
for x in (4.25, 8.1):
    a = s.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(x), Inches(2.9), Inches(0.28), Inches(0.28))
    a.fill.solid(); a.fill.fore_color.rgb = BRAND2; a.line.fill.background(); a.shadow.inherit = False

rect(s, 0.7, 4.55, 11.93, 1.55, fill=DARK, line_color=None)
text(s, 1.0, 4.75, 2.4, 0.3, "调度器 Orchestrator", size=11, bold=True, color=RGBColor(0xE8, 0xB9, 0x8F))
text(s, 1.0, 5.1, 11.2, 0.7,
     "每一步写 trace：parse_constraints → search_dishes → build_candidates → solve_combo → check_plan → relax_and_retry → nutrition_note。",
     size=12, color=CREAM, line=1.6)
text(s, 0.7, 6.4, 11.9, 0.55,
     "无解时不硬给方案：明确说明原因，并如实留下放宽记录。规则确定性，保证连续演示 3 次一致。",
     size=11.5, color=MUTED)
footer(s, 5)
note(s, "三 Agent 各自职责：检索只捞菜、搭配唯一决策、评析只评判。调度器把每一步写 trace。")

# ============================================================ 06 方案
s = new_slide(prs)
header(s, "05 / PLAN", "每餐 11 项自检，达标才交付", "热量、蛋白、蔬菜、预算、辣度、忌口、油炸、荤素结构、主料多样性……")
picture(s, SHOTS / "02-plan.png", 0.7, 1.95, 7.15)
text(s, 8.55, 1.95, 4.1, 0.35, "方案页能看懂的三件事", size=13, bold=True, color=BRAND)
items = [
    ("11 / 11 达标", "每餐右上角直接给结论，点开看每一项实际值"),
    ("差额透明", "三餐 1690 kcal，目标 2010，差 320；给加餐建议，不偷偷改目标"),
    ("可调整", "换一换在备选间切换；去菜后重算营养与自检"),
]
for i, (t, d) in enumerate(items):
    y = 2.45 + i * 1.32
    rect(s, 8.55, y, 4.08, 1.08, fill=PANEL, line_color=LINE)
    text(s, 8.8, y + 0.13, 3.6, 0.3, t, size=13, bold=True, color=INK)
    text(s, 8.8, y + 0.48, 3.6, 0.5, d, size=10.5, color=MUTED, line=1.45)
footer(s, 6)
note(s, "11 项自检是硬门槛。差额透明是我们的取舍：宁可告诉用户还差多少，也不偷偷改目标。")

# ============================================================ 07 下单
s = new_slide(prs)
header(s, "06 / ORDER", "学生下单，食堂接单，状态全程可查", "单向状态机 + 权限校验：越权与非法流转一律拒绝")
picture(s, SHOTS / "07-orders.png", 0.7, 1.95, 6.05)
picture(s, SHOTS / "10-merchant.png", 7.0, 1.95, 5.63)
text(s, 0.7, 6.15, 5.9, 0.35, "学生端：状态 · 取餐码 · 时间线", size=11, bold=True, color=BRAND)
text(s, 7.0, 6.15, 5.6, 0.35, "商家端：待接单队列 · 出餐 · 菜品上下架", size=11, bold=True, color=BRAND)
text(s, 0.7, 6.55, 11.9, 0.4,
     "pending → accepted → cooking → ready → done；学生仅待接单可取消，已接单需联系食堂。",
     size=11, color=MUTED)
footer(s, 7)
note(s, "左右对照：学生订单与商家工作台。状态机单向，越权测试都覆盖了。")

# ============================================================ 08 健身
s = new_slide(prs)
header(s, "07 / FITNESS", "健身计划是完整版：四周周期 + 40 个动作 + 打卡周报", "不是给一张动作清单，而是按目标、水平、周次排到每一天")
picture(s, SHOTS / "05-fitness.png", 0.7, 1.9, 7.1)
cols = [
    ("4 周 × 7 天", "适应 → 加量 → 强化 → 减载"),
    ("40 个动作", "要领 / 常见错误 / 替代动作"),
    ("安全替换", "BMI ≥ 28 自动换低冲击"),
    ("打卡周报", "完成率 / 分钟 / 连续天数 / 建议"),
]
for i, (t, d) in enumerate(cols):
    y = 1.95 + i * 1.2
    rect(s, 8.95, y, 3.65, 0.98, fill=PANEL, line_color=LINE)
    text(s, 9.15, y + 0.12, 3.2, 0.3, t, size=12.5, bold=True, color=BRAND)
    text(s, 9.15, y + 0.46, 3.2, 0.4, d, size=10.5, color=MUTED, line=1.4)
footer(s, 8)
note(s, "健身计划完整版：4 周、40 动作、渐进减载、低冲击替换、打卡周报。")

# ============================================================ 09 BYOK
s = new_slide(prs)
header(s, "08 / BYOK", "自带 Key 接大模型，没 Key 也能完整演示", "OpenAI 兼容协议：DeepSeek / OpenAI / Kimi / GLM / 通义 / 本地 Ollama")
picture(s, SHOTS / "09-settings.png", 0.7, 1.9, 5.55)
text(s, 6.55, 1.95, 6.1, 0.35, "四个落地场景，全部带规则兜底", size=13, bold=True, color=BRAND)
rows = [
    ("一句话点餐", "自然语言 → 结构化约束", "大模型 JSON / 规则解析"),
    ("营养师点评", "结合三餐与档案", "模型点评 / 规则摘要"),
    ("健身教练", "结合档案与计划", "模型回答 / 关键词兜底"),
    ("报告解读", "把数字翻译成人话", "模型解读 / 模板"),
]
for i, (a, b, c) in enumerate(rows):
    y = 2.45 + i * 0.95
    rect(s, 6.55, y, 6.05, 0.8, fill=PANEL, line_color=LINE)
    text(s, 6.78, y + 0.1, 1.5, 0.3, a, size=11.5, bold=True, color=INK)
    text(s, 8.3, y + 0.1, 2.0, 0.3, b, size=10.5, color=MUTED)
    text(s, 10.35, y + 0.1, 2.1, 0.3, c, size=10, color=BRAND)
text(s, 6.55, 6.35, 6.1, 0.6,
     "Key 只存本机、只发往你填的 BaseURL；界面只显示掩码；结果标注 llm / rule，不伪装。",
     size=10.5, color=MUTED, line=1.5)
footer(s, 9)
note(s, "BYOK 是可选增强：有 Key 用模型，没 Key 或失败回退规则，主链路不断。")

# ============================================================ 10 指标
s = new_slide(prs)
header(s, "09 / EVIDENCE", "测试与评测：真实执行，可复核", "31 条自动化用例 + 80 条金标 + 2 个盲测集")
metrics = [("31 / 31", "自动化用例通过"), ("98.75%", "正式集正确率"), ("99.73%", "正式集召回率"), ("100%", "盲测 A / B")]
for i, (v, k) in enumerate(metrics):
    x = 0.7 + i * 3.05
    rect(s, x, 1.95, 2.8, 1.45, fill=PANEL, line_color=LINE)
    text(s, x + 0.25, 2.1, 2.3, 0.55, v, size=25, bold=True, color=BRAND)
    text(s, x + 0.25, 2.8, 2.3, 0.3, k, size=10.5, color=MUTED)

chart_data = CategoryChartData()
chart_data.categories = ["正常任务", "边界与歧义", "对抗与超范围", "盲测 A", "盲测 B"]
chart_data.add_series("正确率(%)", (100, 100, 91.7, 100, 100))
gf = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, Inches(0.7), Inches(3.7), Inches(6.2), Inches(2.9), chart_data)
chart = gf.chart
chart.has_legend = False
chart.font.size = Pt(10)
chart.font.name = FONT
chart.value_axis.minimum_scale = 0
chart.value_axis.maximum_scale = 100
plot = chart.plots[0]
plot.has_data_labels = True
plot.data_labels.font.size = Pt(10)
plot.data_labels.number_format = '0.0"%"'
plot.data_labels.number_format_is_linked = False
plot.gap_width = 55
for series in plot.series:
    for i, point in enumerate(series.points):
        point.format.fill.solid()
        point.format.fill.fore_color.rgb = BRAND if i != 2 else BRAND2

rect(s, 7.15, 3.7, 5.45, 2.9, fill=DARK)
text(s, 7.4, 3.9, 5.0, 0.3, "开发中真实抓到 8 个缺陷", size=11, bold=True, color=RGBColor(0xE8, 0xB9, 0x8F))
text(s, 7.4, 4.28, 4.95, 2.1, [
    ("D-01 菜品下架后生成方案 500", {"size": 10.5, "color": CREAM}),
    ("D-02 同秒重复生成方案主键冲突", {"size": 10.5, "color": CREAM}),
    ("D-03 档案路由白屏 / D-04 秒当分钟", {"size": 10.5, "color": CREAM}),
    ("D-05 每日目标差额未解释", {"size": 10.5, "color": CREAM}),
    ("全部修复并回归；唯一失分样本是判定词表假阴性", {"size": 10, "color": RGBColor(0xB7, 0xA1, 0x8C)}),
], line=1.55, space_after=2)
text(s, 0.7, 6.72, 8, 0.3, "执行命令：python3 tests/run_tests.py ｜ python3 tools/evaluate.py", size=9.5, color=MUTED)
footer(s, 10)
note(s, "测试是这门课的核心：31/31、98.75/99.73、盲测 100%。8 个缺陷都是真实抓到并修复的。")

# ============================================================ 11 收尾
s = new_slide(prs, DARK)
band = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, Inches(7.5))
band.fill.solid(); band.fill.fore_color.rgb = DARK; band.line.fill.background(); band.shadow.inherit = False
text(s, 0.8, 0.75, 8, 0.3, "10 / BOUNDARY", size=10.5, bold=True, color=RGBColor(0xE8, 0xB9, 0x8F))
text(s, 0.8, 1.15, 10.5, 0.9, "知道不做什么，和知道做什么一样重要。", size=30, bold=True, color=CREAM)
boundaries = ["不做真实支付与配送", "不做医学诊断与药品推荐", "不做校外外卖与代取",
              "不做多校区适配", "不做社交积分会员", "不做模型微调"]
for i, b in enumerate(boundaries):
    x = 0.8 + (i % 3) * 4.05
    y = 2.45 + (i // 3) * 0.75
    text(s, x, y, 3.8, 0.4, "— " + b, size=13, color=RGBColor(0xC9, 0xB4, 0x9F))
rect(s, 0.8, 4.15, 11.7, 1.35, fill=RGBColor(0x3A, 0x2B, 0x1E), line_color=None)
text(s, 1.05, 4.32, 11.2, 1.0, [
    ("数据声明：菜品、价格、营养值为按聊大西校区三食堂结构模拟的教学数据，非食堂官方发布。", {"size": 10.5, "color": RGBColor(0xB7, 0xA1, 0x8C)}),
    ("体质与健身建议不构成医学诊断；有伤病请先咨询校医院。", {"size": 10.5, "color": RGBColor(0xB7, 0xA1, 0x8C)}),
], line=1.55)
text(s, 0.8, 5.85, 11, 0.6, "聊食有方", size=26, bold=True, color=CREAM)
text(s, 0.8, 6.38, 11, 0.4, "先测体质，再算清楚今天吃什么、怎么练。谢谢。", size=13, color=BRAND2)
note(s, "收尾：声明边界与数据性质，强调不夸大。")

prs.save(str(OUT))
print("saved", OUT)
