# -*- coding: utf-8 -*-
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls

FONT = "微软雅黑"

BG = "F6F8FB"
WHITE = "FFFFFF"
NAVY = "0F2740"
TEXT = "1F2A37"
MUTED = "5B6B7C"
TEAL = "0E9F8A"
TEAL_DARK = "0A7A6A"
TEAL_LIGHT = "E6F4F1"
BLUE = "2F6FBA"
BLUE_LIGHT = "EAF1FA"
RED = "C64B4B"
RED_LIGHT = "FBEDED"
AMBER = "C9801F"
AMBER_LIGHT = "FBF3E4"
LINE = "D8E1EB"
CARD_LINE = "E4EBF3"
COVER_SUB = "B9CCE0"

SW = 13.333
SH = 7.5
ML = 0.72
CW = 11.893

prs = Presentation()
prs.slide_width = Inches(SW)
prs.slide_height = Inches(SH)
BLANK = prs.slide_layouts[6]


def rgb(h):
    return RGBColor.from_string(h)


def _set_run(run, size, color, bold=False, italic=False, name=FONT):
    f = run.font
    f.size = Pt(size)
    f.bold = bold
    f.italic = italic
    f.color.rgb = rgb(color)
    f.name = name
    rPr = run._r.get_or_add_rPr()
    ea = rPr.find(qn("a:ea"))
    if ea is None:
        ea = parse_xml('<a:ea %s typeface="%s"/>' % (nsdecls("a"), name))
        rPr.append(ea)
    else:
        ea.set("typeface", name)


def rect(slide, x, y, w, h, fill=None, line=None, rounded=False, radius=0.08,
         shape=None, line_w=0.75):
    if shape is None:
        shape = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    sp = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    sp.shadow.inherit = False
    if rounded and shape == MSO_SHAPE.ROUNDED_RECTANGLE:
        try:
            sp.adjustments[0] = radius
        except Exception:
            pass
    if fill is None:
        sp.fill.background()
    else:
        sp.fill.solid()
        sp.fill.fore_color.rgb = rgb(fill)
    if line is None:
        sp.line.fill.background()
    else:
        sp.line.color.rgb = rgb(line)
        sp.line.width = Pt(line_w)
    sp.text_frame.word_wrap = True
    return sp


def tb(slide, x, y, w, h, paras, anchor="top", margins=(0, 0, 0, 0), wrap=True):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = wrap
    tf.margin_left = Inches(margins[0])
    tf.margin_right = Inches(margins[1])
    tf.margin_top = Inches(margins[2])
    tf.margin_bottom = Inches(margins[3])
    tf.vertical_anchor = {"top": MSO_ANCHOR.TOP, "middle": MSO_ANCHOR.MIDDLE,
                          "bottom": MSO_ANCHOR.BOTTOM}[anchor]
    for i, p in enumerate(paras):
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        para.alignment = p.get("align", PP_ALIGN.LEFT)
        if p.get("space_after") is not None:
            para.space_after = Pt(p["space_after"])
        if p.get("space_before") is not None:
            para.space_before = Pt(p["space_before"])
        if p.get("line"):
            para.line_spacing = p["line"]
        runs = p.get("runs") or [(p.get("text", ""), {})]
        for text, opt in runs:
            r = para.add_run()
            r.text = text
            _set_run(r, opt.get("size", p.get("size", 14)),
                     opt.get("color", p.get("color", TEXT)),
                     opt.get("bold", p.get("bold", False)),
                     opt.get("italic", p.get("italic", False)))
    return box


def bullets(slide, x, y, w, h, items, size=13.5, color=TEXT, accent=TEAL,
            line=1.32, gap=8, marker="●", lead_color=NAVY, anchor="top"):
    paras = []
    for it in items:
        if isinstance(it, tuple):
            lead, rest = it
        else:
            lead, rest = None, it
        runs = [(marker + "  ", {"size": size * 0.6, "color": accent, "bold": True})]
        if lead:
            runs.append((lead, {"size": size, "color": lead_color, "bold": True}))
        if rest:
            runs.append((rest, {"size": size, "color": color}))
        paras.append({"runs": runs, "space_after": gap, "line": line})
    return tb(slide, x, y, w, h, paras, anchor=anchor)


def header(slide, section, title, subtitle=None):
    tb(slide, ML, 0.40, 8.5, 0.28,
       [{"text": section, "size": 11, "color": TEAL, "bold": True}])
    tb(slide, ML, 0.66, 11.4, 0.62,
       [{"text": title, "size": 26, "color": NAVY, "bold": True, "line": 1.0}])
    rect(slide, ML, 1.33, 0.58, 0.05, TEAL)
    if subtitle:
        tb(slide, 1.45, 1.20, 10.9, 0.3,
           [{"text": subtitle, "size": 11.5, "color": MUTED}])


def footer(slide, page):
    rect(slide, ML, 7.05, CW, 0.012, LINE)
    tb(slide, ML, 7.12, 8.5, 0.24,
       [{"text": "《工程伦理》课程实践 · AIGC 工程伦理思考", "size": 9, "color": MUTED}])
    tb(slide, 11.6, 7.12, 1.01, 0.24,
       [{"text": "%02d" % page, "size": 9, "color": MUTED, "align": PP_ALIGN.RIGHT}])


def takeaway(slide, text, y=6.08, h=0.62, label=""):
    rect(slide, ML, y, CW, h, fill=TEAL_LIGHT, rounded=True, radius=0.14)
    rect(slide, ML, y, 0.075, h, fill=TEAL)
    tb(slide, ML + 0.28, y, CW - 0.5, h,
       [{"runs": [(label + "  ｜  ", {"size": 12, "color": TEAL_DARK, "bold": True}),
                  (text, {"size": 12.5, "color": NAVY, "bold": True})]}],
       anchor="middle")


def card(slide, x, y, w, h, title, lines=None, accent=TEAL, num=None,
         fill=WHITE, title_size=15, body_size=12, body_color=TEXT,
         line=1.38, gap=5, title_color=NAVY, badge_fill=None):
    rect(slide, x, y, w, h, fill=fill, line=CARD_LINE, rounded=True, radius=0.06)
    rect(slide, x, y + 0.14, 0.065, h - 0.28, fill=accent)
    tx = x + 0.26
    ty = y + 0.16
    if num is not None:
        bf = badge_fill or accent
        b = rect(slide, x + 0.22, y + 0.18, 0.38, 0.38, fill=bf,
                 shape=MSO_SHAPE.OVAL)
        tfb = b.text_frame
        tfb.margin_left = 0
        tfb.margin_right = 0
        tfb.margin_top = 0
        tfb.margin_bottom = 0
        tfb.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tfb.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = num
        _set_run(r, 12, WHITE, True)
        tx = x + 0.72
        ty = y + 0.18
    tb(slide, tx, ty, w - (tx - x) - 0.2, 0.36,
       [{"text": title, "size": title_size, "color": title_color, "bold": True}])
    if lines:
        by = y + (0.62 if num is not None else 0.58)
        paras = []
        for ln in lines:
            if isinstance(ln, tuple):
                lead, rest = ln
                paras.append({"runs": [(lead, {"size": body_size, "color": NAVY, "bold": True}),
                                       (rest, {"size": body_size, "color": body_color})],
                              "space_after": gap, "line": line})
            else:
                paras.append({"runs": [("•  ", {"size": body_size * 0.9, "color": accent, "bold": True}),
                                       (ln, {"size": body_size, "color": body_color})],
                              "space_after": gap, "line": line})
        tb(slide, x + 0.26, by, w - 0.5, h - (by - y) - 0.12, paras)


def add_slide():
    s = prs.slides.add_slide(BLANK)
    rect(s, 0, 0, SW, SH, fill=BG)
    return s


def divider(idx, title, subtitle, keywords):
    s = add_slide()
    rect(s, 0, 0, SW, SH, fill=NAVY)
    rect(s, 0, 0, 0.16, SH, fill=TEAL)
    tb(s, 1.05, 2.15, 2.4, 1.5,
       [{"text": idx, "size": 84, "color": TEAL, "bold": True, "line": 0.95}])
    rect(s, 3.55, 2.55, 0.045, 1.55, fill="2F5B78")
    tb(s, 3.9, 2.5, 8.0, 0.8,
       [{"text": title, "size": 34, "color": WHITE, "bold": True}])
    tb(s, 3.9, 3.35, 8.0, 0.5,
       [{"text": subtitle, "size": 15, "color": COVER_SUB}])
    x = 3.9
    for kw in keywords:
        w = 0.28 * len(kw) + 0.5
        pill = rect(s, x, 4.1, w, 0.4, fill="173A57", rounded=True, radius=0.5)
        t = pill.text_frame
        t.margin_top = 0
        t.margin_bottom = 0
        t.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = t.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = kw
        _set_run(r, 11.5, "9FD8CE", True)
        x += w + 0.18
    return s


# ----------------------------------------------------------------------------
# 01 Cover
# ----------------------------------------------------------------------------
s = prs.slides.add_slide(BLANK)
rect(s, 0, 0, SW, SH, fill=NAVY)
rect(s, 0, 0, SW, 0.14, fill=TEAL)
tb(s, 1.0, 0.78, 8.0, 0.35,
   [{"text": "华东师范大学 · 软件工程", "size": 13, "color": "8FA6BE"}])

tb(s, 1.0, 2.05, 10.5, 0.4,
   [{"text": "《工程伦理》课程实践 · 分组汇报", "size": 14, "color": TEAL, "bold": True}])
tb(s, 0.96, 2.55, 10.6, 1.05,
   [{"text": "AIGC 工程伦理思考", "size": 50, "color": WHITE, "bold": True}])
tb(s, 1.0, 3.72, 10.0, 0.5,
   [{"text": "以 GitHub Copilot 集体诉讼与生成式内容标识制度为例", "size": 19, "color": COVER_SUB}])
rect(s, 1.0, 4.55, 1.6, 0.055, TEAL)

tb(s, 1.0, 5.05, 8.6, 1.55, [
    {"text": "汇报小组：第28组", "size": 13, "color": COVER_SUB, "space_after": 8},
    {"text": "组员：丁锐(71295902014) 刘昊明(71295902037) 张九思(71295902095)", "size": 13, "color": COVER_SUB, "space_after": 8},
    {"text": "汇报时间：2026 年 1 月", "size": 13, "color": COVER_SUB},
])

# ----------------------------------------------------------------------------
# 02 Agenda
# ----------------------------------------------------------------------------
s = add_slide()
header(s, "CONTENTS", "汇报目录", "AIGC 进入软件工程之后，责任如何重新分配")
agenda = [
    ("01", "选题背景", "AIGC 的工程化普及与治理落差", TEAL),
    ("02", "相关案例", "版权 / 责任 / 保密 / 真实性四类典型事件", BLUE),
    ("03", "存在的工程伦理问题", "知识产权 / 责任归属 / 透明真实 / 隐私安全", RED),
    ("04", "可能的解决办法", "伦理 / 技术 / 制度三个层面 + 研发流程落地", AMBER),
    ("05", "总结和展望", "三点认识 / 三个趋势与我们的建设性观点", NAVY),
]
y = 1.72
for no, name, desc, color in agenda:
    rect(s, ML, y, CW, 0.87, fill=WHITE, line=CARD_LINE, rounded=True, radius=0.12)
    rect(s, ML, y, 0.075, 0.87, fill=color)
    tb(s, ML + 0.32, y, 0.85, 0.87,
       [{"text": no, "size": 23, "color": color, "bold": True}], anchor="middle")
    tb(s, ML + 1.22, y, 3.2, 0.87,
       [{"text": name, "size": 17, "color": NAVY, "bold": True}], anchor="middle")
    tb(s, ML + 4.35, y, 7.2, 0.87,
       [{"text": desc, "size": 12.5, "color": MUTED}], anchor="middle")
    y += 1.0
footer(s, 2)

# ----------------------------------------------------------------------------
# 03 Divider 01
# ----------------------------------------------------------------------------
divider("01", "选题背景", "当 AIGC 从“演示品”变成“生产工具”", ["技术普及", "治理落差", "软件工程"])

# ----------------------------------------------------------------------------
# 04 背景 1
# ----------------------------------------------------------------------------
s = add_slide()
header(s, "01  选题背景", "AIGC 已经从“能玩”走向“在用”",
       "生成式人工智能进入真实研发链路，伦理问题随之从假设变为现实")
bullets(s, ML, 1.78, 6.35, 3.9, [
    ("技术拐点：", "2022 年底 ChatGPT 发布，生成式 AI 从演示阶段进入生产力阶段。"),
    ("工程普及：", "代码助手（GitHub Copilot、通义灵码等）成为开发者日常工具，使用比例快速攀升。"),
    ("形态扩展：", "生成内容从文本扩展到代码、图像、语音、视频，直接进入真实业务与对外交付。"),
    ("问题转移：", "工程伦理的关注点，从“技术能不能做”转向“出了事谁来负责”。"),
], size=14, gap=13, line=1.38)

s.shapes.add_picture("build/assets/adoption.png", Inches(7.45), Inches(1.78),
                     width=Inches(5.05))
card(s, 7.45, 4.58, 5.05, 1.28,
     "一个容易被忽略的反差",
     ["工具使用率已超六成，多数团队却仍无成文的 AIGC 使用规范与审核流程。"],
     accent=AMBER, title_size=13, body_size=11.5, body_color=MUTED)
takeaway(s, "技术普及的速度远快于规则建立的速度——这是当前 AIGC 伦理风险的共同背景。")

# ----------------------------------------------------------------------------
# 05 背景 2 timeline
# ----------------------------------------------------------------------------
s = add_slide()
header(s, "01  选题背景", "两年多来，代表性事件持续出现",
       "国内外已有多起涉及版权、责任、保密与真实性的软件工程伦理事件")
s.shapes.add_picture("build/assets/timeline.png", Inches(ML), Inches(1.92),
                     width=Inches(CW))
mini = [
    ("版权之争", "训练数据与生成结果的权属边界不清", RED),
    ("责任之问", "AI 出错后，开发者、平台与用户如何分担", AMBER),
    ("信任之困", "机密数据与真实内容面临外流和伪造风险", BLUE),
]
x = ML
for t, d, c in mini:
    rect(s, x, 4.82, 3.76, 1.05, fill=WHITE, line=CARD_LINE, rounded=True, radius=0.1)
    rect(s, x, 4.82, 0.07, 1.05, fill=c)
    tb(s, x + 0.26, 4.94, 3.3, 0.32,
       [{"text": t, "size": 14, "color": c, "bold": True}])
    tb(s, x + 0.26, 5.3, 3.35, 0.5,
       [{"text": d, "size": 11.5, "color": MUTED, "line": 1.3}])
    x += 4.065
footer(s, 5)

# ----------------------------------------------------------------------------
# 06 Divider 02
# ----------------------------------------------------------------------------
divider("02", "相关案例", "四个真实事件，对应四类伦理冲突", ["版权", "责任", "保密", "真实性"])

# ----------------------------------------------------------------------------
# 07 Case 1 Copilot
# ----------------------------------------------------------------------------
s = add_slide()
header(s, "02  相关案例", "案例一：GitHub Copilot —— 代码究竟是谁的？")
rect(s, ML, 1.62, CW, 0.5, fill=BLUE_LIGHT, rounded=True, radius=0.2)
tb(s, ML + 0.25, 1.62, CW - 0.5, 0.5,
   [{"text": "2022.11  ｜  美国加州北区联邦法院  ｜  原告：开源开发者集体  ｜  被告：GitHub、Microsoft、OpenAI",
     "size": 11.5, "color": NAVY, "bold": True}], anchor="middle")
cols = [
    ("事件经过", TEAL, [
        "原告认为 Copilot 在训练中使用了大量开源代码，生成结果时常输出与训练数据高度相似的片段。",
        "输出代码未保留原作者署名、版权声明与开源许可证信息，涉嫌违约、版权侵权及违反开源许可。",
        "核心诉求：停止使用受许可约束的代码，并建立溯源与署名机制。",
    ]),
    ("争议焦点", AMBER, [
        "训练阶段使用公开代码，是否构成“合理使用”？",
        "当生成片段与训练数据高度相似，责任属于模型提供方还是使用者？",
        "“Copilot 的建议”是否构成对代码合法性的担保？",
    ]),
    ("处理结果", BLUE, [
        "2024 年，法院驳回大部分指控，仅保留两项次要指控，案件未形成终局结论。",
        "但诉讼实际推动了行业讨论：训练数据合规、代码溯源、许可识别成为热门议题。",
        "多家企业随后出台规定，限制或要求审核 AI 生成的代码。",
    ]),
]
x = ML
for title, c, lines in cols:
    card(s, x, 2.33, 3.76, 2.95, title, lines, accent=c, title_size=15,
         body_size=11.2, line=1.32, gap=5)
    x += 4.065
takeaway(s, "法律尚无定论，但工程上不能等判决：许可合规必须前移到研发流程之中。")
footer(s, 7)

# ----------------------------------------------------------------------------
# 08 Case 2 Lawyers
# ----------------------------------------------------------------------------
s = add_slide()
header(s, "02  相关案例", "案例二：律师提交 AI 伪造判例 —— 谁对错误负责？")
rect(s, ML, 1.62, CW, 0.5, fill=RED_LIGHT, rounded=True, radius=0.2)
tb(s, ML + 0.25, 1.62, CW - 0.5, 0.5,
   [{"text": "2023  ｜  美国纽约南区联邦法院  ｜  Mata v. Avianca 案  ｜  原告律师与律所被处罚",
     "size": 11.5, "color": NAVY, "bold": True}], anchor="middle")
cols = [
    ("发生了什么", RED, [
        "律师使用 ChatGPT 检索支持性判例，得到 6 个看似可信的案例并写入法律文书。",
        "这些案例并不存在：案号、法官、判决内容均为模型虚构。",
        "对方律师与法官查证不到后，律师又让 AI 生成“证据”解释，进一步作出不实陈述。",
    ]),
    ("暴露的伦理问题", AMBER, [
        "把生成式 AI 当作权威信息源，跳过了最基本的核验义务。",
        "对法院的诚信义务、对委托人的勤勉义务被“外包”给工具。",
        "出错后继续用 AI 掩盖错误，问题从技术失误升级为职业失范。",
    ]),
    ("处理结果", BLUE, [
        "法院对相关律师及律所处以罚款，并移送律师纪律机构处理。",
        "多地法院随后要求披露是否使用 AI 起草文书，并提示核验责任。",
        "成为“AI 幻觉 + 专业责任”最具传播力的反面教材。",
    ]),
]
x = ML
for title, c, lines in cols:
    card(s, x, 2.33, 3.76, 2.95, title, lines, accent=c, title_size=15,
         body_size=11.5, line=1.34, gap=6)
    x += 4.065
takeaway(s, "AI 的输出是“待验证的候选答案”，专业人员的核验义务不能被工具替代。")
footer(s, 8)

# ----------------------------------------------------------------------------
# 09 Case 3 Samsung
# ----------------------------------------------------------------------------
s = add_slide()
header(s, "02  相关案例", "案例三：三星代码泄露 —— 数据边界如何失守",
       "2023 年 3 月，三星允许部分员工使用 ChatGPT 辅助工作后发生机密信息泄露事件")
cols = [
    ("泄露是怎么发生的", RED, [
        "员工为提高效率，将设备测量数据、内部代码等内容直接粘贴进 ChatGPT 对话框。",
        "输入内容可能被服务方用于模型训练或由人工审阅，企业机密越过了组织边界。",
        "事后短时间内连续出现多起类似上传事件，说明这不是个别人的疏忽。",
    ]),
    ("三星的应对", AMBER, [
        "一度禁止员工在内部设备与网络中使用外部生成式 AI 工具。",
        "启动内部专用 AI 工具研发，希望在保留效率的同时把数据留在企业内。",
        "把“允许使用什么工具、可以输入什么数据”变成明确的员工守则。",
    ]),
    ("行业共振", BLUE, [
        "Apple、JPMorgan 等企业相继限制员工将机密信息输入外部聊天机器人。",
        "2023 年后，众多科技公司发布内部 AIGC 使用规范，区分“可公开”与“禁输入”。",
        "安全厂商开始提供数据防泄漏（DLP）与 AI 网关类产品。",
    ]),
]
x = ML
for title, c, lines in cols:
    card(s, x, 2.05, 3.76, 3.5, title, lines, accent=c, title_size=15,
         body_size=12.5, line=1.45, gap=9)
    x += 4.065
takeaway(s, "对工程组织来说，最先到来的风险不是“AI 会犯错”，而是“数据会外流”。")
footer(s, 9)

# ----------------------------------------------------------------------------
# 10 Case 4 China policy & deepfake
# ----------------------------------------------------------------------------
s = add_slide()
header(s, "02  相关案例", "案例四：深度伪造与内容标识 —— 平台如何尽责",
       "从“事后追责”到“事前标识”，中国用制度回应生成内容的真实性风险")
card(s, ML, 1.72, 5.45, 1.55,
     "《生成式人工智能服务管理暂行办法》  2023.08 施行",
     ["明确服务提供者对训练数据、生成内容、用户权益的责任，",
      "要求对生成内容进行标识，不得生成虚假有害信息。"],
     accent=TEAL, title_size=13.5, body_size=11.5, body_color=TEXT)
card(s, ML, 3.45, 5.45, 1.55,
     "《人工智能生成合成内容标识办法》  2025.09 施行",
     ["要求同时添加显式标识（可见提示）与隐式标识（文件元数据），",
      "覆盖文本、图片、音频、视频、虚拟场景等多种形态。"],
     accent=TEAL, title_size=13.5, body_size=11.5, body_color=TEXT)
rect(s, ML, 5.22, 5.45, 0.62, fill=TEAL_LIGHT, rounded=True, radius=0.14)
tb(s, ML + 0.25, 5.22, 5.0, 0.62,
   [{"text": "制度逻辑：从事后追责 → 事前标识 → 全流程治理", "size": 11.5,
     "color": TEAL_DARK, "bold": True}], anchor="middle")

bullets(s, 6.55, 1.78, 6.05, 4.1, [
    ("AI 换脸诈骗：", "利用深度伪造冒充熟人视频通话，骗取企业财务转账。"),
    ("声音克隆：", "仅需数秒样本即可合成他人声音，被用于电信诈骗与虚假宣传。"),
    ("虚假信息：", "AI 生成图片、视频冒充新闻现场，在社交平台快速扩散。"),
    ("学术与代码：", "AI 代写、AI 生成代码的归属与质量责任，逐渐进入学校与企业的审查范围。"),
], size=13, gap=11, line=1.36)
takeaway(s, "技术层面无法完全消灭伪造，制度与工程需要共同回答“如何证明是真的、谁对内容负责”。")
footer(s, 10)

# ----------------------------------------------------------------------------
# 11 Divider 03
# ----------------------------------------------------------------------------
divider("03", "存在的工程伦理问题", "四个案例背后，是同一组结构性矛盾", ["知识产权", "责任归属", "透明真实", "隐私安全"])

# ----------------------------------------------------------------------------
# 12 Four problems
# ----------------------------------------------------------------------------
s = add_slide()
header(s, "03  工程伦理问题", "AIGC 带来的四类工程伦理问题",
       "共同根源：AI 系统的“不可解释性”与工程活动的“可追责性”之间存在张力")
probs = [
    ("01", "知识产权：数据与成果的边界", RED, [
        "训练数据的来源是否合法、许可是否被遵守？",
        "生成结果的权利归属于模型方、使用者还是原始作者？",
        "生成代码与开源片段高度相似时，如何识别与署名？",
    ]),
    ("02", "责任归属：多手问题与责任鸿沟", AMBER, [
        "模型提供方、部署企业、开发者、用户共同参与，责任被稀释。",
        "模型输出具有随机性，难以复现，出事后难以举证与定位。",
        "“我只是用了 AI 的建议”能否成为免责理由？",
    ]),
    ("03", "透明与真实：知情权与真实性", BLUE, [
        "用户往往不知道自己面对的是生成内容，知情权受损。",
        "AI 幻觉制造貌似权威的错误信息，误导决策。",
        "生成内容未标识时，伪造与真实难以区分。",
    ]),
    ("04", "隐私与安全：数据边界失守", TEAL, [
        "企业机密、个人数据可能被输入外部模型并用于训练。",
        "训练数据中的个人信息难以删除，存在“记忆泄露”风险。",
        "模型被滥用（诈骗、攻击代码生成）时，安全责任如何划分？",
    ]),
]
positions = [(ML, 1.72), (6.865, 1.72), (ML, 3.86), (6.865, 3.86)]
for (no, title, c, lines), (x, y) in zip(probs, positions):
    card(s, x, y, 5.745, 2.0, title, lines, accent=c, num=no,
         title_size=14.5, body_size=11.5, line=1.35, gap=4)
takeaway(s, "四个问题相互交织：谈版权绕不开数据，谈责任绕不开可追溯，谈真实绕不开标识。")
footer(s, 12)

# ----------------------------------------------------------------------------
# 13 Responsibility gap diagram
# ----------------------------------------------------------------------------
s = add_slide()
header(s, "03  工程伦理问题", "深入：从“人—工具”到“人—AI—人”",
       "参与主体增多、过程不透明，导致经典工程伦理中的“多手问题”与“责任鸿沟”被放大")
# Lane A
tb(s, ML, 1.78, 1.5, 0.5, [{"text": "传统模式", "size": 12, "color": MUTED, "bold": True}], anchor="middle")
lane_a = ["开发者", "工具 / 平台", "用户"]
xs = [2.25, 5.55, 8.85]
for i, (x, label) in enumerate(zip(xs, lane_a)):
    b = rect(s, x, 1.78, 2.25, 0.56, fill=WHITE, line=LINE, rounded=True, radius=0.18)
    t = b.text_frame
    t.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = t.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = label
    _set_run(r, 12, NAVY, True)
    if i < 2:
        rect(s, x + 2.25 + 0.08, 1.93, 0.42, 0.26, fill="9DB8D6", shape=MSO_SHAPE.RIGHT_ARROW)
tb(s, 11.35, 1.78, 1.26, 0.56, [{"text": "责任链清晰", "size": 11, "color": TEAL_DARK, "bold": True}], anchor="middle")

# Lane B
tb(s, ML, 2.78, 1.5, 0.5, [{"text": "AIGC 模式", "size": 12, "color": NAVY, "bold": True}], anchor="middle")
lane_b = ["开发者", "模型提供方", "部署平台", "用户"]
xsb = [2.25, 4.75, 7.25, 9.75]
for i, (x, label) in enumerate(zip(xsb, lane_b)):
    b = rect(s, x, 2.78, 2.15, 0.56, fill=WHITE, line="BFD8D3", rounded=True, radius=0.18)
    t = b.text_frame
    t.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = t.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = label
    _set_run(r, 12, NAVY, True)
    if i < 3:
        rect(s, x + 2.15 + 0.06, 2.93, 0.28, 0.26, fill=TEAL, shape=MSO_SHAPE.RIGHT_ARROW)
tb(s, 11.95, 2.78, 0.66, 0.56, [{"text": "？", "size": 20, "color": RED, "bold": True, "align": PP_ALIGN.CENTER}], anchor="middle")

# blackbox
rect(s, 4.75, 3.62, 4.65, 0.44, fill=RED_LIGHT, line="EBC3C3", rounded=True, radius=0.2)
tb(s, 4.75, 3.62, 4.65, 0.44,
   [{"text": "黑箱：训练数据不可见 · 输出不可复现 · 决策依据不可解释", "size": 10.5,
     "color": RED, "bold": True, "align": PP_ALIGN.CENTER}], anchor="middle")

issues = [
    ("责任稀释", "参与方越多，每一方都能把责任推给上游或下游。", AMBER),
    ("证据缺失", "过程不可复现，出了问题难以界定哪一环出错。", BLUE),
    ("问责错位", "使用者处于最容易被追责、却最缺乏控制力的位置。", RED),
]
x = ML
for i, (title, desc, c) in enumerate(issues):
    rect(s, x, 4.45, 3.76, 1.12, fill=WHITE, line=CARD_LINE, rounded=True, radius=0.1)
    rect(s, x, 4.45, 0.07, 1.12, fill=c)
    tb(s, x + 0.26, 4.58, 3.3, 0.32, [{"text": title, "size": 13.5, "color": c, "bold": True}])
    tb(s, x + 0.26, 4.94, 3.3, 0.55, [{"text": desc, "size": 11, "color": MUTED, "line": 1.3}])
    x += 4.065
takeaway(s, "工程伦理中的“多手问题”“责任鸿沟”在 AIGC 场景被放大：不是没人负责，而是难以说清谁负责。",
         y=5.85, h=0.72)
footer(s, 13)

# ----------------------------------------------------------------------------
# 14 Divider 04
# ----------------------------------------------------------------------------
divider("04", "可能的解决办法", "伦理、技术、制度：把原则变成可执行的约束", ["伦理视角", "技术视角", "制度视角"])

# ----------------------------------------------------------------------------
# 15 Solutions framework
# ----------------------------------------------------------------------------
s = add_slide()
header(s, "04  解决办法", "三层治理框架：伦理、技术、制度各司其职",
       "伦理定方向，技术给手段，制度划底线，三者需要相互支撑")
cols = [
    ("伦理视角", "确立“可负责”的工程原则", TEAL, [
        ("知情：", "让用户知道自己在与 AI 交互或使用生成内容。"),
        ("可控：", "关键环节保留人工判断与否决权。"),
        ("可责：", "每个参与者都清楚自己的责任边界。"),
        ("公正：", "尊重原作者与数据主体的权益。"),
    ]),
    ("技术视角", "让伦理要求可落地、可验证", BLUE, [
        ("数据溯源：", "记录数据来源、许可与处理过程。"),
        ("内容标识：", "水印、元数据、检测与溯源技术。"),
        ("质量护栏：", "幻觉检测、相似度比对、敏感信息过滤。"),
        ("日志审计：", "保留提示、版本、输出与决策记录。"),
    ]),
    ("制度视角", "把责任写进规则与组织", AMBER, [
        ("法律法规：", "办法、标识办法、版权与数据安全规则。"),
        ("组织规范：", "内部使用政策、审批与审查流程。"),
        ("行业标准：", "可信 AI 评估、认证与行业公约。"),
        ("职业伦理：", "将 AI 使用规范纳入工程师继续教育。"),
    ]),
]
x = ML
for title, sub, c, lines in cols:
    rect(s, x, 1.72, 3.76, 3.62, fill=WHITE, line=CARD_LINE, rounded=True, radius=0.06)
    rect(s, x, 1.72, 3.76, 0.72, fill=c, rounded=True, radius=0.06)
    rect(s, x, 2.16, 3.76, 0.28, fill=c)
    tb(s, x + 0.28, 1.76, 3.3, 0.36, [{"text": title, "size": 16, "color": WHITE, "bold": True}])
    tb(s, x + 0.28, 2.14, 3.3, 0.28, [{"text": sub, "size": 10.5, "color": "EAF3F1"}],
       anchor="middle")
    paras = []
    for lead, rest in lines:
        paras.append({"runs": [("•  ", {"size": 10, "color": c, "bold": True}),
                               (lead, {"size": 11.8, "color": NAVY, "bold": True}),
                               (rest, {"size": 11.8, "color": TEXT})],
                      "space_after": 9, "line": 1.34})
    tb(s, x + 0.26, 2.56, 3.3, 2.65, paras)
    x += 4.065
rect(s, ML, 5.58, CW, 0.78, fill=NAVY, rounded=True, radius=0.14)
tb(s, ML + 0.3, 5.58, CW - 0.6, 0.78,
   [{"runs": [("三者不是并列选项，而是同一治理体系的不同层面： ", {"size": 12.5, "color": "9FD8CE", "bold": True}),
              ("伦理提出“应该做什么”，技术解决“怎么做到”，制度确保“必须做到”。", {"size": 12.5, "color": WHITE, "bold": True})]}],
   anchor="middle")
footer(s, 15)

# ----------------------------------------------------------------------------
# 16 Engineering lifecycle
# ----------------------------------------------------------------------------
s = add_slide()
header(s, "04  解决办法", "工程落地：把伦理约束写进研发流程",
       "建议采用的“最小可行”做法——在每个阶段设置一个明确动作")
steps = [
    ("01", "需求与立项", ["判断是否必须使用 AIGC", "登记使用场景与数据处理方式"], TEAL),
    ("02", "数据与训练", ["审查数据许可与来源", "去标识化，保留出处记录"], TEAL),
    ("03", "开发与集成", ["生成代码须人工复核", "记录提示与模型版本"], BLUE),
    ("04", "测试与评估", ["增加幻觉、偏见、泄露测试", "对生成内容做相似度比对"], BLUE),
    ("05", "上线与运营", ["按要求添加显式/隐式标识", "日志留痕与事故响应"], AMBER),
]
w = (CW - 4 * 0.22) / 5
x = ML
for no, name, lines, c in steps:
    rect(s, x, 1.7, w, 1.78, fill=WHITE, line=CARD_LINE, rounded=True, radius=0.08)
    rect(s, x, 1.7, w, 0.07, fill=c)
    tb(s, x + 0.2, 1.86, 0.6, 0.34, [{"text": no, "size": 15, "color": c, "bold": True}])
    tb(s, x + 0.2, 2.2, w - 0.35, 0.32, [{"text": name, "size": 14, "color": NAVY, "bold": True}])
    paras = [{"runs": [("• ", {"size": 10, "color": c, "bold": True}),
                       (ln, {"size": 10.8, "color": MUTED})], "space_after": 3, "line": 1.3} for ln in lines]
    tb(s, x + 0.2, 2.58, w - 0.32, 0.85, paras)
    if no != "05":
        rect(s, x + w + 0.045, 2.45, 0.13, 0.28, fill="B9C9D9", shape=MSO_SHAPE.RIGHT_ARROW)
    x += w + 0.22

tb(s, ML, 3.68, 8.0, 0.34,
   [{"text": "最小可行清单（MVP Checklist）", "size": 14.5, "color": NAVY, "bold": True}])
checks = [
    ("数据来源清单", "每个数据集可追溯许可与处理记录", TEAL),
    ("人工复核点", "版权、安全、对外承诺类产出双人确认", BLUE),
    ("内容标识", "按监管要求添加显式与隐式标识", TEAL),
    ("事故响应", "输出可回滚、问题可定位、结果可申诉", AMBER),
]
cw2 = (CW - 3 * 0.25) / 4
x = ML
for title, desc, c in checks:
    rect(s, x, 4.12, cw2, 1.25, fill=WHITE, line=CARD_LINE, rounded=True, radius=0.08)
    rect(s, x, 4.12, 0.065, 1.25, fill=c)
    tb(s, x + 0.24, 4.26, cw2 - 0.4, 0.32, [{"text": title, "size": 13, "color": NAVY, "bold": True}])
    tb(s, x + 0.24, 4.64, cw2 - 0.4, 0.62, [{"text": desc, "size": 10.8, "color": MUTED, "line": 1.32}])
    x += cw2 + 0.25
takeaway(s, "伦理不是额外的文档工作，而应成为流程中的默认门禁：不满足就不往下走。")
footer(s, 16)

# ----------------------------------------------------------------------------
# 17 Divider 05
# ----------------------------------------------------------------------------
divider("05", "总结和展望", "把 AIGC 当作需要验证的协作者", ["三点认识", "三个趋势", "建设性观点"])

# ----------------------------------------------------------------------------
# 18 Summary & outlook
# ----------------------------------------------------------------------------
s = add_slide()
header(s, "05  总结和展望", "总结与展望", "从“出了问题再追责”，走向“在过程中可验证、可追溯”")
left = [
    ("不是偶发，而是结构性：", "AIGC 的伦理风险源于技术范式变化，而非某个产品的缺陷。"),
    ("核心矛盾是失衡：", "效率大幅提升，但责任的可追溯性没有同步建立。"),
    ("出路在工程化：", "把伦理原则转化为模板、门禁、日志与审核点。"),
]
right = [
    ("治理左移：", "合规要求从事后追责前移到需求与设计阶段。"),
    ("可信基础设施：", "溯源、水印、审计、评估将成为软件系统的基础组件。"),
    ("专业化与标准化：", "AI 工程伦理进入标准、认证与工程师职业培训体系。"),
]
for i, (heading, items, c) in enumerate([("总结：三点认识", left, TEAL), ("展望：三个趋势", right, BLUE)]):
    x0 = ML if i == 0 else 6.865
    tb(s, x0, 1.72, 5.6, 0.36, [{"text": heading, "size": 16, "color": c, "bold": True}])
    y = 2.22
    for j, (lead, rest) in enumerate(items):
        rect(s, x0, y, 5.745, 1.16, fill=WHITE, line=CARD_LINE, rounded=True, radius=0.08)
        b = rect(s, x0 + 0.22, y + 0.25, 0.42, 0.42, fill=c, shape=MSO_SHAPE.OVAL)
        t = b.text_frame
        t.margin_left = 0
        t.margin_right = 0
        t.margin_top = 0
        t.margin_bottom = 0
        t.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = t.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = str(j + 1)
        _set_run(r, 12, WHITE, True)
        tb(s, x0 + 0.82, y + 0.16, 4.75, 0.86, [
            {"runs": [(lead, {"size": 12.5, "color": NAVY, "bold": True})], "space_after": 2},
            {"text": rest, "size": 11.5, "color": MUTED, "line": 1.28},
        ])
        y += 1.3
rect(s, ML, 6.15, CW, 0.56, fill=TEAL_LIGHT, rounded=True, radius=0.16)
tb(s, ML + 0.3, 6.15, CW - 0.6, 0.56,
   [{"text": "一句话总结：让 AI 的每一次输出，都找得到来源、说得清责任、查得到记录。",
     "size": 12.5, "color": TEAL_DARK, "bold": True}], anchor="middle")
footer(s, 18)

# ----------------------------------------------------------------------------
# 19 Constructive viewpoints
# ----------------------------------------------------------------------------
s = add_slide()
header(s, "05  总结和展望", "我们的建设性观点", "面向开发者与团队的四条可执行建议")
views = [
    ("01", "不神化，也不妖魔化", "把 AIGC 当作“需要验证的协作者”，而不是“权威答案”。对输出保持合理的怀疑。", TEAL),
    ("02", "守住“人在回路”的关键节点", "涉及版权、安全、对外承诺的产出必须人工复核，并明确复核人。", BLUE),
    ("03", "让合规成为工程默认项", "数据来源、许可、标识、日志应写进项目模板与流水线门禁，而不是靠个人自觉。", AMBER),
    ("04", "把伦理判断当作职业能力", "评审清单中加入三个问题：谁负责？如何验证？出错怎么办？", RED),
]
pos = [(ML, 1.72), (6.865, 1.72), (ML, 3.86), (6.865, 3.86)]
for (no, title, desc, c), (x, y) in zip(views, pos):
    card(s, x, y, 5.745, 2.0, title, None, accent=c, num=no, title_size=15)
    tb(s, x + 0.82, y + 0.72, 4.75, 1.15,
       [{"text": desc, "size": 12.5, "color": TEXT, "line": 1.4}])
takeaway(s, "技术不会自动变善，但工程实践可以让它变得可负责。")
footer(s, 19)

# ----------------------------------------------------------------------------
# 20 Thanks
# ----------------------------------------------------------------------------
s = prs.slides.add_slide(BLANK)
rect(s, 0, 0, SW, SH, fill=NAVY)
rect(s, 0, 0, SW, 0.14, fill=TEAL)
tb(s, 1.0, 2.25, 10.0, 0.9,
   [{"text": "谢谢聆听 · 欢迎讨论", "size": 44, "color": WHITE, "bold": True}])
tb(s, 1.0, 3.7, 10.5, 0.4,
   [{"text": "《工程伦理》课程实践 ｜ AIGC 工程伦理思考", "size": 15, "color": COVER_SUB}])
footer(s, 20)

out = "build/AIGC工程伦理思考.pptx"
prs.save(out)
print("saved", out, "slides:", len(prs.slides))
