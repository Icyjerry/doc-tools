from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY, TA_LEFT
from reportlab.lib.pagesizes import letter
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import inch
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer


OUT_DIR = Path("/Users/jerrysmac/Documents/New project")
DOCX_PATH = OUT_DIR / "专题大课学习心得.docx"
PDF_PATH = OUT_DIR / "专题大课学习心得.pdf"
FONT_PATH = "/System/Library/Fonts/Supplemental/Songti.ttc"


TITLE = "在创造、传承与求真的坐标中理解青年责任"
SUBTITLE = "专题大课学习心得"


SECTIONS = [
    (
        "一、从“中国制造”走向“中国创造”：把个人理想放进国家发展的现场",
        [
            "这次专题大课给我最直接的感受，是“思政”并不只是抽象的价值表达，它也可以具体地落在企业、学术、数据、法治和每一个人的职业选择之中。刚开始听三场课时，我以为它们之间的联系不会太强：品牌建设像是管理学问题，历史地理像是人文学术问题，统计学又像是方法论问题。但从复旦法学的学习经验回头看，它们其实都在追问同一件事：面对一个正在变化的中国，青年人如何理解自己的位置，如何把知识、判断和责任转化为真实的行动。",
            "范秀成老师谈到，中国企业在财富世界五百强中的数量已经实现了巨大跨越，从1995年的少数几家发展到今天的大规模进入世界舞台。这一变化让我看到改革开放以来中国经济的强大韧性，也让我意识到“数量增长”并不天然等于“质量提升”。老师指出，中国企业仍面临“大而不强”的结构性问题：一些企业营业规模很大，但品牌影响力、利润率、全球市场控制力和高端技术壁垒仍有不足。这种判断非常清醒，因为真正的自信不是只看成绩，而是敢于正视差距。",
            "让我印象很深的是“微笑曲线”的分析。改革开放初期，“两头在外、大进大出”的模式使中国依靠劳动力、加工制造和全球分工迅速发展起来，解决了当时资金、技术和市场不足的问题。但在全球产业链中，附加值最高的往往不是中间加工环节，而是研发设计、品牌运营和渠道控制。过去我们能把产品做出来、做得多、做得快，已经十分不易；今天更重要的是能不能做得好、卖得贵、被世界认可，并且在全球供应链中拥有更强的话语权。",
            "因此，“中国制造向中国创造转变、中国速度向中国质量转变、中国产品向中国品牌转变”对我而言不再是一句口号，而是一个非常具体的现代化命题。海尔“砸冰箱”的故事说明，质量不是品牌的装饰，而是品牌的底座；比亚迪在新能源汽车上的突破说明，技术创新与绿色发展可以成为中国品牌走向世界的共同语言；泡泡玛特、Labubu等文创案例又提醒我们，未来的品牌竞争不仅靠功能和性价比，也靠文化表达、情绪价值和全球沟通能力。一个品牌能不能打动人，既要有硬实力，也要有理解人的能力。",
            "从法学专业的角度看，品牌强国也离不开法治支撑。企业的技术创新需要专利、商业秘密和公平竞争制度保护，文创品牌走向世界需要商标、著作权和跨境合规能力，新能源汽车等产业参与国际竞争也离不开对国际经贸规则、数据规则、消费者保护规则和环境规则的理解。范老师讲的是品牌，但我听到的还有法治化营商环境的重要性：一个国家的企业能否持续创新，既取决于企业自身的研发投入和市场洞察，也取决于制度能否稳定保护创新、惩治侵权、规范竞争，并为企业“走出去”提供可信赖的规则预期。",
            "这也让我反思自己的学习。平时在法学院读案例、看法条，很容易把“专业能力”理解为能不能准确引用规范、能不能写出合格的论证。但范老师的课程提醒我，真正有竞争力的能力还要能连接现实问题。比如一个中国品牌要走出去，背后既有技术和营销，也有知识产权、数据合规、消费者保护和国际规则。对青年人来说，爱国不是空泛的情绪，而是在自己的专业中把标准做得更高一点，把问题想得更具体一点。",
        ],
    ),
    (
        "二、从个人际遇到学术传承：把努力变成等待机遇的准备",
        [
            "葛剑雄老师的讲座给我的触动，是他把宏大的历史叙述落回到一个人的生命选择中。他谈人生、学术、传承和奉献，特别强调决定人生的因素既有天赋和经历，也有个人努力，而努力的意义在于为可能到来的机遇做好准备。老师讲到自己在特殊年代里没有停止读书、学习外语和思考问题，这一点让我很受触动。我们现在常说“卷”，但有时所谓努力只是围着眼前评价体系转；葛老师说的准备，更像是一种不急着马上兑现、但一直让自己保持清醒和能力的长期训练。",
            "我尤其记住了他对“过程就是收获”的理解。学习不是只有立刻变现才有意义，读过的书、思考过的问题、训练过的表达能力，都会在某个时刻成为人的底气。今天我们生活在条件相对优越的环境中，反而容易被即时反馈牵着走：一门课有没有用、一本书能不能马上提高绩点、一个技能能不能马上写进简历。葛老师的经历提醒我，真正深的学习往往具有滞后性。它可能短期看不见收益，却会悄悄改变一个人理解世界的方式，也会在时代需要时成为可用的能力。",
            "在学术部分，葛老师讲到谭其骧先生的治学精神：做研究要看前人做过没有，前人哪些是对的，哪些是错的，哪些还有完善余地。学术传承不是重复老师的话，也不是把经典供起来不敢触碰，而是在尊重前人的基础上继续追问、验证和超越。谭先生能够公开接受学生补充和修正自己的观点，甚至在晚年承认自己论文中的不足，这种精神非常难得。它让我看到，真正的学术尊严不在于永远不犯错，而在于始终把真理放在面子前面。",
            "这种精神对今天的大学生同样重要。我们处在信息高度发达的时代，资料似乎随手可得，但资料多不代表判断力强，引用多不代表理解深。面对任何观点，都应该追问依据是什么、逻辑是否成立、有没有被忽略的条件。葛老师提到历史地图集的编纂涉及边界、民族、地理和国家利益，需要严谨考证，也需要服从国家整体判断。这让我理解到，人文社会科学并不是“空谈”，它同样关乎国家叙事、文化认同和公共判断。越是看似文字性的工作，越需要责任感。",
            "葛老师关于AI的看法也很有启发。他认为AI是非常有效的工具，但人文价值、历史评价、情感和思想不能简单交给工具替代。AI可以帮助整理资料、发现线索，却不能替我们决定应该怎样评价一个历史人物、怎样理解一个时代、怎样承担价值选择。对我来说，这是一种很及时的提醒：面对新技术，既不能拒绝，也不能迷信。青年人应该主动学习和使用AI，但更要保持主体性，用人文精神和价值判断去引领工具，而不是把自己的思考能力外包给工具。",
        ],
    ),
    (
        "三、从统计思维到公共理性：在不确定中作出负责任的判断",
        [
            "傅博老师的课程把我的思考带到了另一个角度：现代社会越来越依靠数据，但数据本身并不会自动给出正确答案。统计学研究如何收集数据、分析数据、从数据中得出结论，并帮助人们进行预测和决策。我听到“辛普森悖论”“控制混杂”这些内容时，会自然联想到法学中的证据判断：同样一组事实，如果分类方式、比较对象和因果链条没有说清，结论就可能看似有力，实际却站不住。过去的数据多是结构化、规范化的；今天的数据可能是图像、声音、网络关系和行为轨迹，这要求我们不仅会使用数据，更要理解数据背后的假设和限制。",
            "剑桥大学“女士品茶”的例子很生动：一位女士声称自己能分辨奶先倒还是茶先倒，统计学并不是简单相信或否定她，而是设计实验、保证独立、量化概率，再根据结果作出判断。这个例子让我意识到，科学精神并不神秘，它首先是一种把问题说清楚、把证据摆出来、把不确定性量化的态度。生活中很多争论之所以难以推进，往往不是因为没有观点，而是因为缺少可检验的标准。统计思维能够帮助我们从“我觉得”走向“证据显示”。",
            "傅老师讲到反事实、控制混杂和辛普森悖论，也让我认识到，大数据并不天然等于真实。样本越大，可能包含的混杂因素也越复杂；相关关系并不必然说明因果关系；看似总体有效的结论，分组后可能呈现完全不同的结果。这对公共政策、医疗评估、资源配置和社会治理都非常重要。比如评估一项政策是否有效，不能只看一个总指标变好了没有，还要考虑地区差异、群体差异、时间因素和外部环境。数据可以让治理更精细，但前提是使用数据的人有批判性思维。",
            "把傅老师的课程与前两场课联系起来，我发现“统计思维”其实也是法学学习和青年责任的一部分。范老师讲品牌建设，需要企业理解市场和消费者，而这些离不开数据分析；葛老师讲学术求真，需要研究者尊重证据和逻辑，也与统计精神相通。对法学专业而言，证据、因果、程序和责任本来就是核心概念。无论是司法裁判中的事实认定，还是公共政策中的效果评估，抑或是平台治理、个人信息保护和算法规制，都不能只靠直觉和立场，还要依靠可靠证据、严谨推理和可检验的方法。真正有温度的法治关怀，不是停留在善意表达，而是努力把善意变成更公平、更有效、更可执行的制度设计。",
        ],
    ),
    (
        "四、我的收获：以专业为根，以时代为问，以人民为向",
        [
            "三场专题大课让我形成了一个更完整的认识：国家发展不是一个遥远的宏观概念，它会落在企业如何创新、学者如何求真、数据如何服务社会、青年如何选择道路这些具体问题上。范秀成老师让我看到中国经济从规模优势走向质量优势、品牌优势的必然要求；葛剑雄老师让我看到个人奋斗与历史机遇之间的关系，也看到学术传承中追求真理、奉献国家的精神；傅博老师让我看到现代治理和科学决策离不开数据方法，也离不开对不确定性的谦逊。",
            "如果说这三场课共同给了我一种提醒，那就是专业学习不能只停留在“把题做对”。复旦法学的训练要求我们理解规则、解释规则，也要思考规则背后的人和社会；法律学习不能只停留在法条和案例内部，还要回应国家发展、科技变革、人口结构、产业升级、文化传播和全球治理中的真实问题。品牌、学术、数据和法律看似相距很远，但最终都要回到人的生活质量、权利保障和共同发展上。",
            "今后的学习中，我希望自己能少一些急于下结论，多一些证据意识；少一些旁观者心态，多一些建设者意识。面对专业学习，要像葛老师所说那样为机遇做好准备，在看似平常的阅读、案例分析、法条解释和论文写作中积累能力；面对社会发展，要像范老师所提醒的那样理解质量、创新和品牌背后的国家竞争，也理解知识产权保护、国际规则衔接和公平竞争秩序的重要性；面对数据时代，要像傅老师所强调的那样保持好奇、跨学科和批判性思维。对我来说，青年责任不一定从很宏大的行动开始，它也可以从认真完成一次研究、写好一篇论文、做出一个可靠判断、守住一次规则意识开始。",
            "这次专题大课让我更深地理解了“学习心得”的意义。心得不是把老师的话重新排列一遍，而是在老师的讲述中找到自己与时代的连接点。中国正在从制造大国走向创造强国，从知识输入走向知识创新，从经验治理走向数据治理。身处其中的我们，既是受益者，也是参与者。唯有把个人成长放进国家发展的大背景中，把专业训练放进社会需要的大现场中，把理想信念落实到持续学习和踏实行动中，才能真正不辜负这个时代给予青年的机会。",
        ],
    ),
]


REFERENCES = [
    "范秀成：《从中国制造到中国创造——创建具有国际影响力的品牌》课程转写与概要。",
    "葛剑雄：《人生 传承 学术 奉献》课程转写与概要。",
    "傅博：《思政大课：统计与数据科学相关主题》课堂笔记。",
]


def set_run_font(run, font_name="Songti SC", size=None, bold=None, color=None):
    run.font.name = font_name
    run._element.rPr.rFonts.set(qn("w:eastAsia"), font_name)
    if size is not None:
        run.font.size = Pt(size)
    if bold is not None:
        run.font.bold = bold
    if color is not None:
        run.font.color.rgb = RGBColor.from_string(color)


def set_style_font(style, font_name="Songti SC", size=11, color="000000"):
    style.font.name = font_name
    style._element.rPr.rFonts.set(qn("w:eastAsia"), font_name)
    style.font.size = Pt(size)
    style.font.color.rgb = RGBColor.from_string(color)


def add_page_number(paragraph):
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = paragraph.add_run()
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = "PAGE"
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    fld_text = OxmlElement("w:t")
    fld_text.text = "1"
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run._r.extend([fld_begin, instr, fld_sep, fld_text, fld_end])


def apply_paragraph_format(paragraph, first_line=True):
    fmt = paragraph.paragraph_format
    fmt.space_before = Pt(0)
    fmt.space_after = Pt(8)
    fmt.line_spacing = 1.333
    if first_line:
        fmt.first_line_indent = Pt(22)
    paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY


def build():
    doc = Document()

    section = doc.sections[0]
    section.page_width = Inches(8.5)
    section.page_height = Inches(11)
    section.top_margin = Inches(1)
    section.bottom_margin = Inches(1)
    section.left_margin = Inches(1)
    section.right_margin = Inches(1)
    section.header_distance = Inches(0.492)
    section.footer_distance = Inches(0.492)

    normal = doc.styles["Normal"]
    set_style_font(normal, "Songti SC", 11, "000000")
    normal.paragraph_format.space_after = Pt(8)
    normal.paragraph_format.line_spacing = 1.333

    h1 = doc.styles["Heading 1"]
    set_style_font(h1, "Songti SC", 16, "2E74B5")
    h1.font.bold = True
    h1.paragraph_format.space_before = Pt(18)
    h1.paragraph_format.space_after = Pt(10)

    h2 = doc.styles["Heading 2"]
    set_style_font(h2, "Songti SC", 13, "2E74B5")
    h2.font.bold = True
    h2.paragraph_format.space_before = Pt(12)
    h2.paragraph_format.space_after = Pt(6)

    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.paragraph_format.space_after = Pt(4)
    run = title.add_run(TITLE)
    set_run_font(run, size=18, bold=True, color="0B2545")

    subtitle = doc.add_paragraph()
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    subtitle.paragraph_format.space_after = Pt(18)
    run = subtitle.add_run(SUBTITLE)
    set_run_font(run, size=12, bold=False, color="555555")

    intro = doc.add_paragraph()
    apply_paragraph_format(intro)
    run = intro.add_run(
        "通过学习三场专题大课，我更加真切地感受到，国家发展、学术传承、科学方法、法治建设与青年成长并不是彼此分离的主题。"
        "作为复旦大学法学专业的学生，我也更清楚地意识到，法律学习应当回应时代问题，理解责任，并最终服务人的发展。"
    )
    set_run_font(run)

    for heading, paragraphs in SECTIONS:
        p = doc.add_paragraph(style="Heading 1")
        p.add_run(heading)
        for text in paragraphs:
            para = doc.add_paragraph()
            apply_paragraph_format(para)
            run = para.add_run(text)
            set_run_font(run)

    ref_heading = doc.add_paragraph(style="Heading 1")
    ref_heading.add_run("参考资料")
    for item in REFERENCES:
        para = doc.add_paragraph()
        apply_paragraph_format(para, first_line=False)
        run = para.add_run(item)
        set_run_font(run, size=10.5, color="333333")

    footer = section.footer.paragraphs[0]
    add_page_number(footer)
    for run in footer.runs:
        set_run_font(run, size=9, color="666666")

    doc.save(DOCX_PATH)
    print(DOCX_PATH)


def build_pdf():
    pdfmetrics.registerFont(TTFont("SongtiSC", FONT_PATH, subfontIndex=0))

    title_style = ParagraphStyle(
        "Title",
        fontName="SongtiSC",
        fontSize=18,
        leading=24,
        textColor=colors.HexColor("#0B2545"),
        alignment=TA_CENTER,
        spaceAfter=6,
    )
    subtitle_style = ParagraphStyle(
        "Subtitle",
        fontName="SongtiSC",
        fontSize=12,
        leading=18,
        textColor=colors.HexColor("#555555"),
        alignment=TA_CENTER,
        spaceAfter=20,
    )
    h1_style = ParagraphStyle(
        "Heading1",
        fontName="SongtiSC",
        fontSize=14,
        leading=20,
        textColor=colors.HexColor("#2E74B5"),
        alignment=TA_LEFT,
        spaceBefore=12,
        spaceAfter=8,
    )
    body_style = ParagraphStyle(
        "Body",
        fontName="SongtiSC",
        fontSize=11,
        leading=17,
        alignment=TA_JUSTIFY,
        firstLineIndent=22,
        spaceAfter=7,
        wordWrap="CJK",
    )
    ref_style = ParagraphStyle(
        "Reference",
        fontName="SongtiSC",
        fontSize=10.5,
        leading=16,
        textColor=colors.HexColor("#333333"),
        alignment=TA_LEFT,
        spaceAfter=5,
        wordWrap="CJK",
    )

    doc = SimpleDocTemplate(
        str(PDF_PATH),
        pagesize=letter,
        rightMargin=inch,
        leftMargin=inch,
        topMargin=inch,
        bottomMargin=inch,
        title=TITLE,
        author="Codex",
    )

    story = [
        Paragraph(TITLE, title_style),
        Paragraph(SUBTITLE, subtitle_style),
        Paragraph(
            "通过学习三场专题大课，我更加真切地感受到，国家发展、学术传承、科学方法、法治建设与青年成长并不是彼此分离的主题。"
            "作为复旦大学法学专业的学生，我也更清楚地意识到，法律学习应当回应时代问题，理解责任，并最终服务人的发展。",
            body_style,
        ),
    ]

    for heading, paragraphs in SECTIONS:
        story.append(Paragraph(heading, h1_style))
        for text in paragraphs:
            story.append(Paragraph(text, body_style))

    story.append(Paragraph("参考资料", h1_style))
    for item in REFERENCES:
        story.append(Paragraph(item, ref_style))
    story.append(Spacer(1, 4))

    def footer(canvas, doc_obj):
        canvas.saveState()
        canvas.setFont("SongtiSC", 9)
        canvas.setFillColor(colors.HexColor("#666666"))
        canvas.drawCentredString(letter[0] / 2, 0.55 * inch, str(doc_obj.page))
        canvas.restoreState()

    doc.build(story, onFirstPage=footer, onLaterPages=footer)
    print(PDF_PATH)


if __name__ == "__main__":
    build()
    build_pdf()
