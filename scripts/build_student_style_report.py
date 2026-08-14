from pathlib import Path

from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor


ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "output" / "report"
OUT.mkdir(parents=True, exist_ok=True)
DOCX = OUT / "sLLM_LoRA_SFT_학생보고서_편집본.docx"
ARCH = OUT / "architecture.png"
FONT = "AppleGothic"


def setup(doc):
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    sec.top_margin, sec.bottom_margin = Cm(2), Cm(2)
    sec.left_margin, sec.right_margin = Cm(2.3), Cm(2.3)
    normal = doc.styles["Normal"]
    normal.font.name = FONT
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
    normal.font.size = Pt(10.5)
    normal.paragraph_format.line_spacing = 1.25
    normal.paragraph_format.space_after = Pt(7)
    for name, size, before, after in [
        ("Title", 22, 0, 10),
        ("Heading 1", 15, 14, 8),
        ("Heading 2", 12, 10, 5),
    ]:
        st = doc.styles[name]
        st.font.name = FONT
        st._element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
        st.font.size = Pt(size)
        st.font.bold = True
        st.font.color.rgb = RGBColor(25, 25, 25)
        st.paragraph_format.space_before = Pt(before)
        st.paragraph_format.space_after = Pt(after)
        st.paragraph_format.keep_with_next = True
    for name in ("List Bullet", "List Number"):
        st = doc.styles[name]
        st.font.name = FONT
        st._element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
        st.font.size = Pt(10.5)
        st.paragraph_format.space_after = Pt(4)
        st.paragraph_format.line_spacing = 1.2
    header = sec.header.paragraphs[0]
    header.text = "sLLM 및 Fine-Tuning 실습 과제"
    header.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    for r in header.runs:
        r.font.name = FONT
        r.font.size = Pt(8)
        r.font.color.rgb = RGBColor(100, 100, 100)
    footer = sec.footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = footer.add_run()
    start = OxmlElement("w:fldChar")
    start.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.text = "PAGE"
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    run._r.extend([start, instr, end])


def para(doc, text):
    return doc.add_paragraph(text)


def bullet(doc, text):
    return doc.add_paragraph(text, style="List Bullet")


def shade(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), fill)
    tc_pr.append(shd)


def score_table(doc):
    data = [
        ("평가 지표", "Base 모델", "SFT 모델"),
        ("Keyword Score", "0.2000", "0.6000"),
        ("Token F1", "0.0198", "0.2632"),
        ("Total Score", "0.1459", "0.4989"),
    ]
    table = doc.add_table(rows=len(data), cols=3)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    widths = [Cm(6.4), Cm(4.5), Cm(4.5)]
    for i, row in enumerate(data):
        for j, value in enumerate(row):
            cell = table.cell(i, j)
            cell.width = widths[j]
            cell.text = value
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for r in p.runs:
                r.font.name = FONT
                r.font.size = Pt(9.5)
                if i == 0:
                    r.bold = True
            if i == 0:
                shade(cell, "E7E7E7")
            tc_pr = cell._tc.get_or_add_tcPr()
            mar = OxmlElement("w:tcMar")
            for side in ("top", "bottom", "start", "end"):
                el = OxmlElement(f"w:{side}")
                el.set(qn("w:w"), "100")
                el.set(qn("w:type"), "dxa")
                mar.append(el)
            tc_pr.append(mar)


def page_break(doc):
    doc.add_page_break()


def build():
    doc = Document()
    setup(doc)

    # Simple first page
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(80)
    title = doc.add_paragraph(style="Title")
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.add_run("sLLM 및 Fine-Tuning 실습 보고서")
    sub = doc.add_paragraph()
    sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = sub.add_run("기업 내부 규정 안내를 위한 LoRA SFT 적용")
    r.bold = True
    r.font.size = Pt(14)
    doc.add_paragraph().paragraph_format.space_after = Pt(70)
    info = doc.add_paragraph()
    info.alignment = WD_ALIGN_PARAGRAPH.CENTER
    info.add_run("1반  [이름 입력]\n2026. 08. 13.")
    page_break(doc)

    doc.add_heading("Chapter 1. 이해관계자 가치(Pain Point)", level=1)
    doc.add_heading("1. 범용 LLM을 그대로 사용할 때의 문제", level=2)
    para(doc, "오늘 실습한 내용을 회사 업무에 적용한다면 사내 규정을 알려 주는 서비스를 만들 수 있다고 생각했다. 회사에는 인사 규정, 재택근무 기준, 정보보안 정책처럼 외부에서는 알기 어려운 내용이 많다. AURORA, BLUE, ORBIT처럼 회사에서만 사용하는 코드도 있기 때문에 일반 LLM이 처음부터 정확히 알기는 어렵다.")
    para(doc, "실제로 Base Qwen에 회사 규정을 질문했을 때 문장은 자연스러웠지만 회사가 정한 내용보다 일반적인 기업 관행을 중심으로 답했다. 모르는 내용을 그럴듯하게 만들어 내는 경우도 있어서 그대로 사용하면 잘못된 규정 안내나 보안 문제로 이어질 수 있다고 보았다.")
    doc.add_heading("2. 누가 어떤 불편을 겪는가", level=2)
    para(doc, "일반 직원은 필요한 규정을 찾기 위해 여러 문서를 직접 열어 봐야 한다. 신입 직원은 회사에서만 사용하는 코드와 예외 조건이 익숙하지 않아 담당자에게 자주 물어볼 수밖에 없다. 인사팀이나 보안 담당자도 비슷한 질문에 계속 답해야 한다. 그래서 내부 지식에 맞는 답변을 제공하면 직원의 검색 시간을 줄이고 담당자의 반복 업무도 줄일 수 있다.")
    para(doc, "SFT는 질문과 정답 예시를 이용해 모델을 추가로 학습하는 방법이다. 회사 규정만 학습시키는 것이 아니라 답변하는 방식도 가르칠 수 있다. 예를 들어 결론을 먼저 말하게 하거나, 문서에 없는 내용은 추측하지 말고 담당 부서에 확인하라고 답하게 만들 수 있다.")

    doc.add_heading("Chapter 2. 이를 해결하기 위한 AI 서비스", level=1)
    doc.add_heading("1. 사내 규정 질의응답 서비스", level=2)
    para(doc, "제가 생각한 서비스는 직원이 사내 규정이나 업무 절차를 자연어로 질문하면 회사 기준에 맞게 답변해 주는 내부 AI 도우미이다. 재택근무 가능 횟수, 보안자료 취급 방법, 긴급근무 후 보고 절차 등을 질문하면 해당 코드와 예외 조건을 같이 알려 주는 방식이다.")
    doc.add_heading("2. sLLM과 SFT의 역할", level=2)
    para(doc, "Qwen2.5-1.5B-Instruct를 기본 모델로 사용했다. 여기에 사내 규정 질문과 모범 답변을 이용해 LoRA SFT를 진행했다. LoRA는 기본 모델 전체를 다시 학습하지 않고, 작게 추가한 부분만 학습하는 방법이다. 그래서 비교적 적은 자원으로 실습할 수 있었다.")
    doc.add_heading("3. Knowledge 검색과 SFT의 차이", level=2)
    para(doc, "BGE-M3와 FAISS를 사용한 Knowledge 검색은 질문과 관련된 문서를 찾아 Qwen에게 참고 내용으로 주는 방식이다. 문서를 바꾸면 새로운 규정을 바로 검색할 수 있다는 장점이 있다. 반면 SFT는 회사 코드와 답변 순서처럼 모델이 답하는 방식을 바꾸는 데 더 가깝다고 이해했다.")
    para(doc, "두 방법 중 하나만 사용해야 하는 것은 아니다. 자주 바뀌는 규정은 검색으로 가져오고, 회사에 맞는 답변 방식은 SFT로 학습시키면 실제 서비스에서 더 안정적으로 사용할 수 있다고 생각한다.")
    page_break(doc)

    doc.add_heading("Chapter 3. LoRA SFT 전체 흐름", level=1)
    para(doc, "먼저 사내 규정과 업무 매뉴얼을 질문과 모범 답변 형태로 만들었다. 데이터는 학습용(Train), 학습 상태 확인용(Validation), 최종 비교용(Evaluation)으로 나누었다. 학습용 데이터로 LoRA를 학습하고, 확인용 데이터로 오차값인 Loss를 살펴봤다. 최종 비교용 데이터는 학습에 넣지 않고 마지막에 두 모델을 비교할 때 사용했다.")
    if ARCH.exists():
        pic = doc.add_picture(str(ARCH), width=Cm(15.8))
        doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
        cap = doc.add_paragraph("그림 1. LoRA SFT 학습 및 평가 과정")
        cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for r in cap.runs:
            r.font.size = Pt(9)
            r.italic = True
    doc.add_heading("학습 순서", level=2)
    for text in [
        "사내 규정을 질문과 모범 답변 형태로 가공한다.",
        "Train 데이터로 LoRA Adapter를 학습한다.",
        "Validation Loss를 확인하고 학습된 Adapter를 저장한다.",
        "Base 모델에 Adapter를 결합하여 Fine-tuned 모델을 만든다.",
        "Evaluation 질문을 두 모델에 입력해 결과를 비교한다.",
    ]:
        bullet(doc, text)

    doc.add_heading("Chapter 4. LoRA 학습에서 확인한 내용", level=1)
    doc.add_heading("1. Parameter 비교", level=2)
    para(doc, "처음에는 Fine-tuning을 하면 모델의 모든 값이 다시 학습되는 것으로 생각했다. 하지만 LoRA를 적용하고 결과를 확인해 보니 실제로 바뀌는 값은 새로 추가한 LoRA 부분뿐이었다.")
    para(doc, "LoRA 적용 전에는 1,543,714,304개의 값이 모두 학습 가능했다. 적용 후 전체 값은 1,544,803,840개가 되었지만 실제 학습되는 값은 1,089,536개로 약 0.0705%였다. 전체 값이 줄어드는 것이 아니라 작은 학습 부분이 추가되고, 기존 모델은 대부분 그대로 유지된다는 점을 알게 되었다.")
    doc.add_heading("2. 실제 학습 설정", level=2)
    bullet(doc, "Base Model: Qwen/Qwen2.5-1.5B-Instruct")
    bullet(doc, "Apple MPS 환경에서 FP32 LoRA로 학습")
    bullet(doc, "Epoch 3, Learning Rate 0.0001")
    bullet(doc, "LoRA Rank 16, Alpha 32")
    bullet(doc, "최종 Train Loss 0.426826, Global Step 219")
    para(doc, "학습이 끝난 뒤에는 전체 모델이 아니라 LoRA 파일이 따로 저장되었다. 하나의 기본 모델을 두고 업무에 따라 LoRA 파일만 바꾸어 쓸 수 있다는 점도 장점이라고 이해했다.")
    page_break(doc)

    doc.add_heading("Chapter 5. Base 모델과 SFT 모델 비교", level=1)
    doc.add_heading("1. 같은 질문에 대한 응답 차이", level=2)
    para(doc, "평가 질문: Human AI Corporation의 ORBIT 긴급근무 코드 규정을 처음 접한 직원에게 적용 기준, 필요한 절차와 예외 사항을 설명해 주세요.")
    para(doc, "Base 모델은 ORBIT가 회사 고유 코드라는 사실을 알지 못해 일반적인 긴급근무와 비상 상황을 중심으로 답했다. 실제 사내 규정에 없는 조건도 포함되어 있었다.")
    para(doc, "SFT 모델은 ORBIT-1과 ORBIT-2 등 회사에서 사용하는 코드를 답변에 포함했다. 완전히 정확한 답변은 아니었지만 Base 모델보다 회사 규정에 가까운 방향으로 바뀐 것을 확인했다.")
    score_table(doc)
    doc.add_heading("2. 전체 Evaluation 결과", level=2)
    para(doc, "전체 20개 질문 중 SFT 모델이 19개에서 더 높은 점수를 받았고 Base 모델은 1개에서 더 높았다. 평균 Keyword Score는 0.0650에서 0.3150으로, Token F1은 0.0964에서 0.3045로, Total Score는 0.0862에서 0.3776으로 증가했다.")
    para(doc, "점수가 높아졌다는 것은 회사 코드와 정답 내용이 전보다 더 많이 들어갔다는 뜻이다. 하지만 SFT 답변을 직접 읽어 보니 회사 코드가 틀리거나 한국어 사이에 다른 언어 문자가 섞인 경우도 있었다. 그래서 점수만 보지 말고 실제 답변도 같이 확인해야 한다고 느꼈다.")

    doc.add_heading("Chapter 6. 평가 실행 화면", level=1)
    para(doc, "이 화면은 실제로 두 모델을 비교했다는 것을 보여 주기 위해 필요하다. 터미널에서 evaluate_model.py를 실행한 뒤, 질문과 두 모델의 답변 그리고 점수가 보이는 부분을 캡처해서 아래에 넣는다.")
    box = doc.add_table(rows=1, cols=1)
    box.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = box.cell(0, 0)
    shade(cell, "F2F2F2")
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(55)
    p.paragraph_format.space_after = Pt(55)
    r = p.add_run("[필수 캡처 삽입]\nevaluate_model.py 결과 중\n질문 + Base 답변 + SFT 답변 + 점수가 보이는 화면")
    r.font.size = Pt(13)
    r.font.color.rgb = RGBColor(100, 100, 100)
    para(doc, "캡처 방법: 터미널 결과에서 비교할 질문 한 개를 고른다. 질문, Base Answer, Fine-tuned Answer, Keyword Score, Token F1, Winner가 한 화면에 들어오게 터미널 창을 넓힌다. Mac에서 Shift + Command + 4를 누른 뒤 필요한 영역만 드래그한다.")
    para(doc, "화면을 확인하면 SFT 모델이 회사 관련 단어를 더 많이 사용하고 Token F1도 높아졌다는 것을 볼 수 있다. 하지만 일부 문장은 아직 부정확해서 학습 데이터를 더 다듬을 필요가 있다.")
    page_break(doc)

    doc.add_heading("Chapter 7. 실습을 통해 배운 점", level=1)
    para(doc, "이번 실습에서 가장 크게 배운 점은 Fine-tuning이 끝났다고 해서 모델이 바로 완성되는 것은 아니라는 것이다. 학습 중 오차가 줄고 평가 점수가 좋아져도 실제 답변에는 오류가 남을 수 있었다. 학습에 쓰지 않은 질문으로 다시 확인하고 답변 내용도 직접 읽어 봐야 했다.")
    para(doc, "또한 기업 지식을 모두 모델에 학습시키는 것보다 Knowledge 검색과 SFT의 역할을 나누는 것이 좋다는 점도 알게 되었다. 최신 규정은 BGE-M3와 FAISS로 검색하고, 답변 형식과 회사 고유의 판단 방식은 LoRA SFT로 학습시키는 방향이 더 현실적이라고 생각한다.")
    doc.add_heading("추가로 개선할 부분", level=2)
    bullet(doc, "회사 코드와 예외 조건이 정확하게 포함되도록 학습 데이터를 다시 확인한다.")
    bullet(doc, "같은 내용을 여러 방식으로 질문하는 데이터를 추가한다.")
    bullet(doc, "한국어 문장이 깨지거나 다른 언어가 섞이는 원인을 확인한다.")
    bullet(doc, "Keyword Score와 Token F1뿐 아니라 사람이 직접 답변 정확도를 평가한다.")
    para(doc, "LoRA는 전체 모델 중 매우 적은 Parameter만 학습하면서도 답변 방향을 바꿀 수 있었다. 이번 결과가 완벽하지는 않았지만 Base 모델과 Fine-tuned 모델을 직접 비교하면서 SFT가 어떤 효과를 내고 무엇을 더 개선해야 하는지 확인할 수 있었다.")

    doc.core_properties.title = "sLLM 및 Fine-Tuning 실습 보고서"
    doc.core_properties.author = "[이름 입력]"
    doc.save(DOCX)
    print(DOCX)


if __name__ == "__main__":
    build()
