from pathlib import Path

from PIL import Image, ImageDraw, ImageFont
from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor


ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "output" / "report"
OUT.mkdir(parents=True, exist_ok=True)
DOCX_PATH = OUT / "sLLM_LoRA_SFT_과제_편집본.docx"
ARCH_PATH = OUT / "architecture.png"
CHART_PATH = OUT / "evaluation_chart.png"

NAVY = "17365D"
BLUE = "2F5597"
LIGHT_BLUE = "D9EAF7"
PALE = "F4F7FA"
GRAY = "666666"
WHITE = "FFFFFF"
RED = "A61B1B"
FONT = "AppleGothic"


def font(size: int):
    candidates = [
        "/System/Library/Fonts/AppleSDGothicNeo.ttc",
        "/System/Library/Fonts/Supplemental/Arial Unicode.ttf",
        "/Library/Fonts/Arial Unicode.ttf",
    ]
    for path in candidates:
        if Path(path).exists():
            return ImageFont.truetype(path, size)
    return ImageFont.load_default()


def make_architecture():
    img = Image.new("RGB", (1800, 1040), "white")
    draw = ImageDraw.Draw(img)
    title_f = font(42)
    box_f = font(27)
    small_f = font(23)
    draw.text((70, 40), "LoRA SFT 전체 파이프라인", fill="#17365D", font=title_f)

    def box(x, y, w, h, text, fill="#F4F7FA", outline="#2F5597", f=box_f):
        draw.rounded_rectangle((x, y, x + w, y + h), radius=18, fill=fill, outline=outline, width=4)
        lines = text.split("\n")
        heights = [draw.textbbox((0, 0), line, font=f)[3] for line in lines]
        yy = y + (h - sum(heights) - 10 * (len(lines) - 1)) / 2
        for line, hh in zip(lines, heights):
            bbox = draw.textbbox((0, 0), line, font=f)
            draw.text((x + (w - (bbox[2] - bbox[0])) / 2, yy), line, fill="#182230", font=f)
            yy += hh + 10

    def arrow(x1, y1, x2, y2):
        draw.line((x1, y1, x2, y2), fill="#506784", width=6)
        if abs(x2 - x1) > abs(y2 - y1):
            s = 1 if x2 > x1 else -1
            draw.polygon([(x2, y2), (x2 - 18 * s, y2 - 11), (x2 - 18 * s, y2 + 11)], fill="#506784")
        else:
            s = 1 if y2 > y1 else -1
            draw.polygon([(x2, y2), (x2 - 11, y2 - 18 * s), (x2 + 11, y2 - 18 * s)], fill="#506784")

    box(90, 140, 400, 120, "사내 규정·업무 매뉴얼", fill="#D9EAF7")
    arrow(490, 200, 610, 200)
    box(610, 140, 470, 120, "질문·모범 답변 데이터 생성")
    arrow(1080, 200, 1200, 200)
    box(1200, 120, 500, 160, "Train / Validation /\nEvaluation 데이터 분리", fill="#E7F1E5")

    box(120, 400, 420, 140, "Base Qwen2.5-1.5B-\nInstruct", fill="#E9EDF5")
    arrow(540, 470, 660, 470)
    box(660, 400, 420, 140, "LoRA Adapter 추가\n및 SFT 학습", fill="#FFF1D6")
    arrow(1080, 470, 1200, 470)
    box(1200, 400, 470, 140, "Validation Loss 확인\nAdapter 저장", fill="#FDE9E7")

    arrow(1435, 540, 1435, 660)
    box(1120, 660, 630, 140, "Base Model + 학습된 Adapter\n= Fine-tuned Model", fill="#D9EAF7")
    arrow(1120, 730, 1000, 730)
    box(540, 660, 460, 140, "Evaluation Dataset으로\nBase vs SFT 비교", fill="#E7F1E5")
    arrow(540, 730, 420, 730)
    box(80, 660, 340, 140, "최종 서비스 적용", fill="#17365D", outline="#17365D", f=box_f)
    draw.text((100, 890), "평가 지표: Keyword Score · Token F1 · Total Score · 미확인 규정 환각 여부", fill="#4C596A", font=small_f)
    img.save(ARCH_PATH, quality=95)


def make_chart():
    img = Image.new("RGB", (1500, 760), "white")
    draw = ImageDraw.Draw(img)
    title_f, label_f, value_f = font(40), font(28), font(26)
    draw.text((60, 35), "전체 Evaluation Dataset 20건 평균", fill="#17365D", font=title_f)
    metrics = [
        ("Keyword Score", 0.0650, 0.3150),
        ("Token F1", 0.0964, 0.3045),
        ("Total Score", 0.0862, 0.3776),
    ]
    left, chart_w = 360, 1030
    scale = chart_w / 0.45
    for i, (name, base, tuned) in enumerate(metrics):
        y = 165 + i * 175
        draw.text((60, y + 38), name, fill="#222222", font=label_f)
        draw.rounded_rectangle((left, y, left + int(base * scale), y + 50), radius=10, fill="#9AA6B2")
        draw.text((left + int(base * scale) + 14, y + 7), f"Base {base:.4f}", fill="#4A5560", font=value_f)
        draw.rounded_rectangle((left, y + 72, left + int(tuned * scale), y + 122), radius=10, fill="#2F5597")
        draw.text((left + int(tuned * scale) + 14, y + 79), f"SFT {tuned:.4f}", fill="#17365D", font=value_f)
    draw.text((60, 690), "20문항 중 SFT 모델 19승 · Base 모델 1승", fill="#A61B1B", font=label_f)
    img.save(CHART_PATH, quality=95)


def shade(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def set_cell_margins(cell, top=100, start=120, bottom=100, end=120):
    tc = cell._tc
    tc_pr = tc.get_or_add_tcPr()
    tc_mar = tc_pr.first_child_found_in("w:tcMar")
    if tc_mar is None:
        tc_mar = OxmlElement("w:tcMar")
        tc_pr.append(tc_mar)
    for m, v in (("top", top), ("start", start), ("bottom", bottom), ("end", end)):
        node = tc_mar.find(qn(f"w:{m}"))
        if node is None:
            node = OxmlElement(f"w:{m}")
            tc_mar.append(node)
        node.set(qn("w:w"), str(v))
        node.set(qn("w:type"), "dxa")


def set_repeat_table_header(row):
    tr_pr = row._tr.get_or_add_trPr()
    tbl_header = OxmlElement("w:tblHeader")
    tbl_header.set(qn("w:val"), "true")
    tr_pr.append(tbl_header)


def add_table(doc, headers, rows, widths_cm=None):
    table = doc.add_table(rows=1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    set_repeat_table_header(table.rows[0])
    for i, text in enumerate(headers):
        cell = table.rows[0].cells[i]
        cell.text = text
        shade(cell, NAVY)
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        if widths_cm:
            cell.width = Cm(widths_cm[i])
        for run in cell.paragraphs[0].runs:
            run.font.name = FONT
            run.font.size = Pt(9.5)
            run.bold = True
            run.font.color.rgb = RGBColor(255, 255, 255)
        cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_cell_margins(cell)
    for r_idx, row in enumerate(rows):
        cells = table.add_row().cells
        for i, value in enumerate(row):
            cells[i].text = str(value)
            if widths_cm:
                cells[i].width = Cm(widths_cm[i])
            if r_idx % 2:
                shade(cells[i], PALE)
            cells[i].vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            set_cell_margins(cells[i])
            p = cells[i].paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if i == 0 else WD_ALIGN_PARAGRAPH.CENTER
            for run in p.runs:
                run.font.name = FONT
                run.font.size = Pt(9.3)
    doc.add_paragraph().paragraph_format.space_after = Pt(0)
    return table


def configure_styles(doc):
    styles = doc.styles
    normal = styles["Normal"]
    normal.font.name = FONT
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
    normal.font.size = Pt(10.5)
    normal.font.color.rgb = RGBColor(32, 40, 50)
    normal.paragraph_format.space_after = Pt(6)
    normal.paragraph_format.line_spacing = 1.18
    for name, size, color, before, after in [
        ("Title", 25, NAVY, 0, 8),
        ("Subtitle", 12, GRAY, 0, 8),
        ("Heading 1", 16, NAVY, 14, 7),
        ("Heading 2", 12.5, BLUE, 10, 5),
        ("Heading 3", 11, NAVY, 8, 3),
    ]:
        style = styles[name]
        style.font.name = FONT
        style._element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
        style.font.size = Pt(size)
        style.font.color.rgb = RGBColor.from_string(color)
        style.font.bold = name != "Subtitle"
        style.paragraph_format.space_before = Pt(before)
        style.paragraph_format.space_after = Pt(after)
        style.paragraph_format.keep_with_next = True
    for name in ("List Bullet", "List Number"):
        style = styles[name]
        style.font.name = FONT
        style._element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
        style.font.size = Pt(10.5)
        style.paragraph_format.space_after = Pt(4)
        style.paragraph_format.line_spacing = 1.15


def add_para(doc, text, bold_start=None):
    p = doc.add_paragraph()
    if bold_start and text.startswith(bold_start):
        a = p.add_run(bold_start)
        a.bold = True
        p.add_run(text[len(bold_start):])
    else:
        p.add_run(text)
    return p


def add_bullet(doc, text):
    p = doc.add_paragraph(style="List Bullet")
    p.add_run(text)
    return p


def add_callout(doc, title, body, color=LIGHT_BLUE):
    table = doc.add_table(rows=1, cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = table.cell(0, 0)
    shade(cell, color)
    set_cell_margins(cell, 150, 180, 150, 180)
    p = cell.paragraphs[0]
    r = p.add_run(title)
    r.bold = True
    r.font.color.rgb = RGBColor.from_string(NAVY)
    p.add_run("\n" + body)
    doc.add_paragraph().paragraph_format.space_after = Pt(0)


def set_page_number(paragraph):
    paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    run = paragraph.add_run()
    fld_char1 = OxmlElement("w:fldChar")
    fld_char1.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = "PAGE"
    fld_char2 = OxmlElement("w:fldChar")
    fld_char2.set(qn("w:fldCharType"), "end")
    run._r.extend([fld_char1, instr, fld_char2])


def build():
    make_architecture()
    make_chart()
    doc = Document()
    configure_styles(doc)
    section = doc.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(2.1)
    section.bottom_margin = Cm(1.9)
    section.left_margin = Cm(2.2)
    section.right_margin = Cm(2.2)
    section.header_distance = Cm(0.9)
    section.footer_distance = Cm(0.9)
    header = section.header.paragraphs[0]
    header.text = "sLLM 및 Fine-Tuning 실습 보고서"
    header.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    for run in header.runs:
        run.font.name = FONT
        run.font.size = Pt(8.5)
        run.font.color.rgb = RGBColor.from_string(GRAY)
    set_page_number(section.footer.paragraphs[0])

    # Cover
    doc.add_paragraph().paragraph_format.space_after = Pt(48)
    kicker = doc.add_paragraph()
    kicker.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rr = kicker.add_run("sLLM 및 Fine-Tuning 실습 과제")
    rr.bold = True
    rr.font.size = Pt(12)
    rr.font.color.rgb = RGBColor.from_string(BLUE)
    title = doc.add_paragraph(style="Title")
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.add_run("기업 내부 규정 안내를 위한\nsLLM 및 LoRA SFT 적용")
    subtitle = doc.add_paragraph(style="Subtitle")
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    subtitle.add_run("Qwen2.5-1.5B-Instruct 기반 사내 업무지원 모델 학습 및 평가")
    doc.add_paragraph().paragraph_format.space_after = Pt(50)
    meta = doc.add_paragraph()
    meta.alignment = WD_ALIGN_PARAGRAPH.CENTER
    meta.add_run("작성자: [이름을 입력하세요]\n2026년 8월 13일").font.size = Pt(11)
    doc.add_page_break()

    # 1
    doc.add_heading("1. 이해관계자 가치(Pain Point)", level=1)
    doc.add_heading("1.1 제가 선택한 업무", level=2)
    add_para(doc, "오늘 배운 내용을 기업 내부 업무에 적용해 보면, 사내 규정과 업무 절차를 안내하는 임직원용 AI 서비스를 생각할 수 있다. 기업에는 인사 규정, 재택근무 기준, 정보보안 정책, 출장비 정산 방법과 같이 회사 내부에서만 사용하는 지식이 많다. AURORA 재택근무 등급, BLUE 정보보안 등급, ORBIT 긴급근무 코드처럼 해당 회사만 사용하는 용어도 존재한다.")
    doc.add_heading("1.2 Base 모델만 사용할 때의 문제", level=2)
    add_para(doc, "Qwen2.5-1.5B-Instruct와 같은 범용 Base 모델은 자연스러운 문장을 만들 수 있지만 특정 회사의 내부 규정까지 알고 있는 것은 아니다. 실제 평가에서도 Base 모델은 회사 고유의 기준보다 일반적인 기업 관행을 중심으로 답변했다. 더 큰 문제는 모르는 내용도 그럴듯하게 만들어 낼 수 있다는 점이다. 사용자가 이를 사실로 받아들이면 잘못된 업무 처리, 비용 정산 오류 또는 보안 위반으로 이어질 수 있다.")
    doc.add_heading("1.3 이해관계자가 겪는 불편", level=2)
    for text in [
        "일반 임직원은 여러 문서에서 필요한 규정을 직접 찾아야 해서 시간이 오래 걸린다.",
        "신입 직원은 회사 고유 코드와 예외 기준을 이해하기 어렵다.",
        "인사·보안 담당자는 비슷한 문의에 반복해서 답변해야 한다.",
        "관리자는 담당자마다 안내가 달라지는 문제를 줄일 필요가 있다.",
    ]:
        add_bullet(doc, text)
    add_para(doc, "오늘 실습을 통해 sLLM은 단순히 작은 모델이라는 뜻보다, 제한된 자원 안에서 특정 조직과 업무에 맞게 활용하는 모델이라는 점을 이해했다. SFT는 지식뿐 아니라 답변 순서와 판단 방식 같은 모델의 행동을 조정할 때 사용할 수 있다.")
    doc.add_page_break()

    # 2
    doc.add_heading("2. 이를 해결하기 위한 AI 솔루션", level=1)
    doc.add_heading("2.1 서비스 개요", level=2)
    add_para(doc, "제가 생각한 솔루션은 사내 규정과 업무 매뉴얼을 바탕으로 임직원의 질문에 답변하는 내부 업무지원 서비스이다. 사용자가 재택근무, 정보보안, 긴급근무 또는 교육비 규정을 질문하면 회사 기준에 맞는 적용 조건과 처리 절차를 안내한다.")
    doc.add_heading("2.2 핵심 기능", level=2)
    for text in [
        "사내 규정과 업무 절차를 자연어 질문으로 검색하고 안내한다.",
        "AURORA, BLUE, ORBIT 등 회사 고유 용어와 적용 기준을 설명한다.",
        "질문에 해당하는 절차와 예외 조건을 순서대로 안내한다.",
        "규정에 없는 내용은 임의로 판단하지 않고 담당 부서 확인을 안내한다.",
    ]:
        add_bullet(doc, text)
    doc.add_heading("2.3 sLLM과 SFT Pipeline의 역할", level=2)
    add_para(doc, "Base Qwen은 질문을 이해하고 자연어 답변을 생성하는 기본 역할을 한다. SFT Pipeline은 사내 규정과 모범 답변을 학습 데이터로 구성하여 회사 고유 용어, 답변 구조 및 예외 처리 방식을 LoRA Adapter에 학습시킨다. 예를 들어 답변을 ‘결론 → 적용 규정 → 세부 절차 → 예외 사항’ 순서로 작성하고, 불확실한 내용은 담당 부서에 확인하도록 만드는 것이 목표이다.")
    doc.add_heading("2.4 Knowledge 검색과 SFT의 차이", level=2)
    add_para(doc, "Knowledge 검색은 BGE-M3와 FAISS를 이용해 질문과 관련된 문서를 찾고 그 내용을 Qwen의 Context로 전달하는 방식이다. 최신 규정이나 답변 근거가 필요할 때 유용하다.")
    add_para(doc, "LoRA SFT는 회사 고유 용어, 답변 형식, 판단 방식을 모델에 학습시키는 방법이다. 새 규정이 생기면 데이터를 수정하고 다시 학습해야 한다는 차이가 있다.")
    add_para(doc, "실제 서비스에서는 SFT 모델이 회사에 맞는 방식으로 답변하고, Knowledge 검색이 최신 규정과 근거를 제공하도록 두 방법을 함께 사용하는 것이 적절하다고 생각한다.")
    doc.add_page_break()

    # 3 architecture
    doc.add_heading("3. LoRA SFT 아키텍처 구성도", level=1)
    add_para(doc, "사내 규정에서 질문과 모범 답변을 만든 뒤 Train, Validation, Evaluation Dataset으로 분리한다. Train 데이터로 Adapter를 학습하고, Validation 데이터로 학습 상태를 확인한다. Evaluation 데이터는 학습에 사용하지 않고 마지막에 Base 모델과 Fine-tuned 모델을 비교하는 데 사용한다.")
    pic = doc.add_picture(str(ARCH_PATH), width=Cm(16.0))
    pic_par = doc.paragraphs[-1]
    pic_par.alignment = WD_ALIGN_PARAGRAPH.CENTER
    caption = doc.add_paragraph("그림 1. 오늘 실습한 LoRA SFT 학습·평가 흐름")
    caption.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for run in caption.runs:
        run.italic = True
        run.font.size = Pt(9)
        run.font.color.rgb = RGBColor.from_string(GRAY)
    doc.add_heading("데이터셋별 역할", level=2)
    add_bullet(doc, "Train Dataset은 LoRA Adapter를 학습하는 데 사용했다.")
    add_bullet(doc, "Validation Dataset은 학습 중 Loss를 확인하는 데 사용했다.")
    add_bullet(doc, "Evaluation Dataset은 학습 후 Base 모델과 SFT 모델을 비교하는 데 사용했다.")
    doc.add_page_break()

    # 4 training
    doc.add_heading("4. LoRA 학습에서 확인한 내용", level=1)
    doc.add_heading("4.1 LoRA가 효율적인 이유", level=2)
    add_para(doc, "LoRA는 Base 모델의 전체 가중치를 다시 학습하지 않고 Attention Layer 일부에 작은 학습용 행렬을 추가한다. 파라미터 비교 실습에서는 q_proj와 v_proj에 Adapter를 붙였고, 전체 1,544,803,840개 중 1,089,536개만 학습 가능 상태가 되었다. 이는 전체의 약 0.0705%이다.")
    add_para(doc, "LoRA 적용 전에는 1,543,714,304개 파라미터가 모두 학습 가능했다. LoRA 적용 후 전체 파라미터는 1,544,803,840개가 되었지만, 실제 학습되는 파라미터는 1,089,536개로 전체의 0.0705%였다.")
    doc.add_heading("4.2 실제 SFT 학습 설정", level=2)
    add_bullet(doc, "Base Model: Qwen/Qwen2.5-1.5B-Instruct")
    add_bullet(doc, "학습 환경: Apple MPS, FP32 LoRA")
    add_bullet(doc, "Epoch 3, Learning Rate 0.0001")
    add_bullet(doc, "LoRA Rank 16, Alpha 32, Gradient Accumulation 8")
    add_bullet(doc, "최종 Train Loss 0.426826, Global Step 219")
    doc.add_heading("4.3 실습을 통해 알게 된 점", level=2)
    add_para(doc, "학습이 끝나면 Base 모델 전체를 새로 저장하는 것이 아니라 Adapter를 별도로 저장할 수 있다. 따라서 하나의 Base 모델에 인사, 보안, 고객상담처럼 업무별 Adapter를 따로 관리하는 방식도 가능하다. 적은 수의 파라미터만 학습하므로 전체 Fine-tuning보다 메모리와 저장 공간 측면에서 효율적이라는 점을 수치로 확인했다.")
    doc.add_page_break()

    # 5 model comparison
    doc.add_heading("5. Base Model과 SFT Model 비교", level=1)
    doc.add_heading("5.1 동일 질문 비교", level=2)
    add_callout(doc, "평가 질문", "Human AI Corporation의 ORBIT 긴급근무 코드 규정을 처음 접한 직원에게 적용 기준, 필요한 절차와 예외 사항을 설명해 주세요.", color="E7F1E5")
    add_para(doc, "Base 모델은 ORBIT의 회사 고유 의미를 알지 못해 일반적인 긴급근무와 비상 상황을 중심으로 설명했고, 실제 규정에 없는 조건도 포함했다.")
    add_para(doc, "SFT 모델은 ORBIT-1과 ORBIT-2 등 회사 고유 코드를 답변에 포함했고, Base보다 회사 규정에 가까운 방향으로 답변했다.")
    add_table(doc, ["평가 지표", "Base 모델", "SFT 모델"], [
        ("Keyword Score", "0.2000", "0.6000"),
        ("Token F1", "0.0198", "0.2632"),
        ("Total Score", "0.1459", "0.4989"),
    ], [6.0, 4.7, 4.8])
    doc.add_heading("5.2 전체 평가 결과", level=2)
    pic = doc.add_picture(str(CHART_PATH), width=Cm(15.6))
    doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_para(doc, "Evaluation Dataset 20개 중 SFT 모델이 19개 문항에서 더 높은 점수를 받았다. 평균 Keyword Score는 0.0650에서 0.3150으로, Token F1은 0.0964에서 0.3045로, Total Score는 0.0862에서 0.3776으로 개선되었다.")
    doc.add_page_break()

    # 6 eval snapshot
    doc.add_heading("6. 평가 화면 스냅샷", level=1)
    add_para(doc, "아래 영역에는 evaluate_model.py 실행 화면을 캡처하여 넣는다. 질문, Base 모델 응답, SFT 모델 응답, Keyword Score, Token F1 및 최종 비교 결과가 함께 보이도록 캡처하면 실제 구현과 검증의 근거가 된다.")
    placeholder = doc.add_table(rows=1, cols=1)
    placeholder.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = placeholder.cell(0, 0)
    shade(cell, "F2F2F2")
    set_cell_margins(cell, 650, 300, 650, 300)
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("[ evaluate_model.py 실행 화면을 여기에 삽입 ]\n\nWord에서 이 영역을 선택한 뒤\n삽입 → 그림을 이용해 캡처 이미지로 교체하세요.")
    r.font.size = Pt(14)
    r.font.color.rgb = RGBColor.from_string(GRAY)
    doc.add_paragraph()
    add_para(doc, "동일한 사내 규정 질문에 대해 두 모델의 답변을 비교한 결과, SFT 모델에서 회사 고유 키워드와 모범 답변의 반영 정도가 증가했다. Keyword Score와 Token F1도 Base 모델보다 높게 나타났다.")
    doc.add_heading("6.1 평가 결과를 보며 확인한 한계", level=2)
    add_para(doc, "정량 지표는 개선되었지만 모든 답변이 정확해진 것은 아니었다. 일부 SFT 답변에서는 회사 코드가 부정확하거나 필요한 규정이 빠졌고, 한국어 문장에 다른 언어 문자가 섞이는 현상도 있었다. 따라서 이번 결과는 모델이 완성되었다는 뜻보다, Base 모델보다 회사 업무에 맞는 방향으로 행동이 개선되었다는 의미로 보는 것이 맞다.")
    doc.add_page_break()

    # 7 reflection
    doc.add_heading("7. 결론 및 학습 소감", level=1)
    add_para(doc, "이번 실습에서 가장 크게 배운 점은 Fine-tuning을 완료한 것과 모델이 실제 업무에 사용할 만큼 정확해진 것은 서로 다르다는 점이다. Train Loss가 감소하고 평균 평가 점수가 높아졌더라도 개별 답변을 직접 확인하면 규정 누락이나 잘못된 표현이 남아 있을 수 있었다.")
    add_para(doc, "또한 기업의 모든 지식을 모델 파라미터에 학습시키는 것만으로는 부족하다는 점도 알게 되었다. 자주 변경되는 규정은 BGE-M3와 FAISS를 이용해 검색하고, 회사 고유의 답변 방식과 판단 행동은 LoRA SFT로 학습시키는 방식이 더 적절하다.")
    doc.add_heading("앞으로 개선할 부분", level=2)
    for text in [
        "회사 코드와 예외 조건이 정확하게 포함되도록 학습 데이터를 정제한다.",
        "같은 규정을 여러 표현으로 질문하는 데이터를 추가해 일반화 성능을 높인다.",
        "한국어 외 문자가 섞이거나 문장이 깨지는 사례를 찾아 학습 데이터와 생성 설정을 점검한다.",
        "Keyword Score와 Token F1뿐 아니라 전문가 검토와 근거 문서 일치 여부도 함께 평가한다.",
        "최종 서비스에서는 SFT와 Knowledge 검색을 결합하여 최신성과 답변 일관성을 함께 확보한다.",
    ]:
        add_bullet(doc, text)
    add_para(doc, "LoRA SFT는 매우 적은 수의 파라미터만 학습하면서도 모델의 답변 방향을 바꿀 수 있었다. Evaluation을 통해 개선 효과와 남아 있는 한계를 함께 확인했고, 실제 업무에 적용하려면 데이터 정제와 반복 평가가 더 필요하다는 것을 배웠다.")
    doc.add_heading("부록: 수정할 항목", level=2)
    add_bullet(doc, "표지의 작성자 이름을 입력한다.")
    add_bullet(doc, "6장의 회색 영역을 실제 평가 실행 화면으로 교체한다.")
    add_bullet(doc, "필요하면 수업명, 반, 제출일과 느낀 점을 본인 표현으로 추가한다.")

    doc.core_properties.title = "기업 내부 규정 안내를 위한 sLLM 및 LoRA SFT 적용"
    doc.core_properties.subject = "sLLM 및 Fine-Tuning 실습 과제"
    doc.core_properties.author = "[작성자 이름]"
    doc.save(DOCX_PATH)
    print(DOCX_PATH)


if __name__ == "__main__":
    build()
