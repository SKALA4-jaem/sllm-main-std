from pathlib import Path
from PIL import Image, ImageDraw, ImageFont
from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "output" / "report"
OUT.mkdir(parents=True, exist_ok=True)
FONT = "AppleGothic"


def img_font(size):
    return ImageFont.truetype("/System/Library/Fonts/AppleSDGothicNeo.ttc", size)


def diagram(path, title, rows):
    im = Image.new("RGB", (1800, 240 + len(rows) * 210), "white")
    d = ImageDraw.Draw(im)
    d.text((65, 40), title, fill="#222222", font=img_font(42))
    for ri, row in enumerate(rows):
        gap = 45
        max_box = (1640 - gap * (len(row) - 1)) // len(row)
        widths = [max(190, min(max_box, 135 + len(x) * 13)) for x in row]
        total = sum(widths) + gap * (len(row) - 1)
        x = (1800 - total) // 2
        y = 150 + ri * 210
        for i, (text, w) in enumerate(zip(row, widths)):
            fill = ["#E9F1F7", "#F6F6F6", "#EEF4E8", "#FFF2D9"][i % 4]
            d.rounded_rectangle((x, y, x+w, y+105), 14, fill=fill, outline="#555555", width=3)
            lines = text.split("\n")
            yy = y + 22
            for line in lines:
                bb = d.textbbox((0,0), line, font=img_font(25))
                d.text((x+(w-(bb[2]-bb[0]))/2, yy), line, fill="#222222", font=img_font(25))
                yy += 35
            if i < len(row)-1:
                d.line((x+w+8, y+53, x+w+gap-8, y+53), fill="#555555", width=5)
                d.polygon([(x+w+gap-8,y+53),(x+w+gap-25,y+43),(x+w+gap-25,y+63)], fill="#555555")
            x += w + gap
    im.save(path)


def setup(doc, day):
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    sec.top_margin = sec.bottom_margin = Cm(2)
    sec.left_margin = sec.right_margin = Cm(2.35)
    normal = doc.styles["Normal"]
    normal.font.name = FONT
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
    normal.font.size = Pt(10.5)
    normal.paragraph_format.line_spacing = 1.25
    normal.paragraph_format.space_after = Pt(7)
    for name, size in [("Title", 22), ("Heading 1", 15), ("Heading 2", 12)]:
        st = doc.styles[name]
        st.font.name = FONT
        st._element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
        st.font.size = Pt(size)
        st.font.bold = True
        st.font.color.rgb = RGBColor(25,25,25)
        st.paragraph_format.space_before = Pt(12 if name != "Title" else 0)
        st.paragraph_format.space_after = Pt(7)
        st.paragraph_format.keep_with_next = True
    for name in ("List Bullet", "List Number"):
        st = doc.styles[name]
        st.font.name = FONT
        st._element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
        st.font.size = Pt(10.5)
        st.paragraph_format.space_after = Pt(4)
    h = sec.header.paragraphs[0]
    h.text = f"sLLM 및 Fine-Tuning - {day}일차 실습 서브노트"
    h.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    for r in h.runs:
        r.font.size = Pt(8); r.font.color.rgb = RGBColor(100,100,100)
    f = sec.footer.paragraphs[0]; f.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = f.add_run(); a=OxmlElement("w:fldChar"); a.set(qn("w:fldCharType"),"begin")
    b=OxmlElement("w:instrText"); b.text="PAGE"; c=OxmlElement("w:fldChar"); c.set(qn("w:fldCharType"),"end")
    run._r.extend([a,b,c])


def cover(doc, day, subtitle):
    doc.add_paragraph().paragraph_format.space_after = Pt(80)
    p=doc.add_paragraph(style="Title"); p.alignment=WD_ALIGN_PARAGRAPH.CENTER
    p.add_run(f"sLLM 및 Fine-Tuning\n{day}일차 실습 서브노트")
    p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER
    r=p.add_run(subtitle); r.bold=True; r.font.size=Pt(13)
    doc.add_paragraph().paragraph_format.space_after=Pt(70)
    p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER
    p.add_run("1반  [이름 입력]\n2026. 08. 13.")
    doc.add_page_break()


def para(doc, text): doc.add_paragraph(text)
def bullet(doc, text): doc.add_paragraph(text, style="List Bullet")


def small_table(doc, data):
    t=doc.add_table(rows=len(data), cols=len(data[0])); t.alignment=WD_TABLE_ALIGNMENT.CENTER
    for i,row in enumerate(data):
        for j,val in enumerate(row):
            c=t.cell(i,j); c.text=str(val); c.vertical_alignment=WD_CELL_VERTICAL_ALIGNMENT.CENTER
            p=c.paragraphs[0]; p.alignment=WD_ALIGN_PARAGRAPH.CENTER
            for r in p.runs: r.font.name=FONT; r.font.size=Pt(9); r.bold=(i==0)
            if i==0:
                pr=c._tc.get_or_add_tcPr(); sh=OxmlElement("w:shd"); sh.set(qn("w:fill"),"E8E8E8"); pr.append(sh)
    doc.add_paragraph()


def placeholder(doc, text, height=45):
    t=doc.add_table(rows=1, cols=1); t.alignment=WD_TABLE_ALIGNMENT.CENTER
    c=t.cell(0,0); pr=c._tc.get_or_add_tcPr(); sh=OxmlElement("w:shd"); sh.set(qn("w:fill"),"F2F2F2"); pr.append(sh)
    p=c.paragraphs[0]; p.alignment=WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before=Pt(height); p.paragraph_format.space_after=Pt(height)
    r=p.add_run(text); r.font.size=Pt(12); r.font.color.rgb=RGBColor(100,100,100)
    doc.add_paragraph()


def screenshot(doc, path, caption, width=15.5):
    doc.add_picture(str(path), width=Cm(width))
    doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
    p = doc.add_paragraph(caption)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for r in p.runs:
        r.font.size = Pt(9)
        r.font.color.rgb = RGBColor(90, 90, 90)


def day1():
    arch=OUT/"day1_knowledge_flow.png"
    diagram(arch,"Mini Knowledge Base 흐름",[
        ["사내 문서", "BGE-M3\nEmbedding", "FAISS Index\n저장"],
        ["사용자 질문", "BGE-M3\nEmbedding", "FAISS 검색", "관련 문서", "Base Qwen", "답변"],
    ])
    d=Document(); setup(d,1); cover(d,1,"Knowledge 검색과 LoRA 구조 이해")
    d.add_heading("1. 이해관계자 가치(Pain Point)",1)
    para(d,"회사에는 인사 규정, 업무 매뉴얼, 보안 지침처럼 회사 안에서만 사용하는 자료가 많다. 일반 LLM은 인터넷과 공개 자료를 중심으로 학습했기 때문에 이런 사내 내용을 처음부터 모두 알 수 없다. 회사에서만 쓰는 용어나 승인 절차를 질문하면 일반적인 내용으로 답하거나 실제 규정에 없는 내용을 말할 수도 있다.")
    para(d,"이 문제는 규정을 찾아야 하는 직원, 회사 용어가 익숙하지 않은 신입 직원, 반복 질문에 답하는 담당자에게 불편을 준다. 회사 자료를 활용하는 sLLM을 만들면 직원은 문서를 일일이 찾는 시간을 줄일 수 있고, 담당자는 같은 질문에 반복해서 답하는 일을 줄일 수 있다. 회사 입장에서도 규정에 맞는 답변을 제공해 잘못된 안내를 줄일 수 있다.")

    d.add_heading("2. Knowledge Asset과 sLLM 활용",1)
    para(d,"Knowledge Asset은 회사가 가지고 있는 문서, 규정, 매뉴얼, 업무 경험 같은 지식을 뜻한다. 1일차 실습에서는 이 자료를 모델에 바로 학습시키지 않고, 질문과 관련된 문서를 먼저 찾은 뒤 Qwen에게 참고 내용으로 주는 방식을 확인했다.")
    para(d,"먼저 사내 문서를 BGE-M3로 숫자 벡터로 바꾸었다. BGE-M3는 문장의 뜻을 숫자로 표현하는 Embedding 모델이다. 변환된 벡터는 FAISS Index에 저장했다. 사용자가 질문하면 질문도 같은 방법으로 벡터로 만들고, FAISS가 뜻이 가까운 문서를 찾아 준다.")
    para(d,"검색된 문서 중 점수가 높은 문서만 Base Qwen2.5-1.5B-Instruct에 전달했다. 실습에서 ‘AI 교육비는 연간 얼마까지 지원받을 수 있나요?’라고 질문했을 때 교육비 지원 한도 문서가 0.7812점으로 가장 먼저 검색되었다. Qwen은 검색된 문서를 참고해 ‘연간 120만원까지 지원받을 수 있습니다.’라고 답했다.")
    para(d,"이 과정을 보면서 모델이 회사 규정을 원래 알고 있지 않아도, 필요한 문서를 그때 찾아서 주면 회사 업무 질문에 답할 수 있다는 점을 이해했다. 모든 문서를 한꺼번에 넣지 않고 질문과 가까운 문서만 찾는 것도 중요한 부분이었다.")

    d.add_heading("3. Mini Knowledge Base 구성도",1)
    p=d.add_picture(str(arch),width=Cm(16)); d.paragraphs[-1].alignment=WD_ALIGN_PARAGRAPH.CENTER
    para(d,"위쪽 흐름은 문서를 미리 저장하는 과정이고, 아래쪽 흐름은 사용자가 질문했을 때 답을 만드는 과정이다. BGE-M3는 문서와 질문을 같은 방식으로 바꾸고, FAISS는 그중 뜻이 가까운 문서를 찾는다. 마지막으로 Qwen이 찾은 문서를 참고해 답변한다.")
    screenshot(
        d,
        OUT / "screenshots" / "day1_knowledge_search.png",
        "그림 2. 질문과 관련된 문서를 검색한 뒤 Qwen이 답변한 결과",
        13.5,
    )

    d.add_heading("4. PEFT(LoRA) 적용 전·후 Parameter 비교",1)
    para(d,"LoRA 실습 전에는 Fine-Tuning을 하면 모델의 모든 값이 바뀌는 것으로 생각했다. 실제 출력을 확인해 보니 LoRA는 기존 모델을 대부분 그대로 두고 q_proj와 v_proj에 작은 학습 부분을 추가하는 방식이었다.")
    small_table(d,[("구분","전체 Parameter","학습 가능한 Parameter","비율"),("적용 전","1,543,714,304","1,543,714,304","100%"),("적용 후","1,544,803,840","1,089,536","0.0705%")])
    para(d,"LoRA 적용 후 전체 Parameter는 조금 늘었지만 실제로 학습하는 값은 약 0.0705%뿐이었다. 전체 모델을 모두 학습하지 않기 때문에 필요한 메모리와 시간이 줄고, 학습 결과도 작은 LoRA 파일로 따로 관리할 수 있다는 점이 효율적이라고 느꼈다.")
    screenshot(
        d,
        OUT / "screenshots" / "day1_lora_before.png",
        "그림 3. LoRA 적용 전에는 전체 Parameter가 학습 가능한 상태",
        8.8,
    )
    screenshot(
        d,
        OUT / "screenshots" / "day1_lora_after.png",
        "그림 4. LoRA 적용 후에는 전체의 0.0705%만 학습 가능",
        13.2,
    )

    d.add_heading("5. SFT 적용 방향과 다음 실습 연결",1)
    para(d,"Knowledge 검색은 필요한 문서를 찾아 모델에게 참고 자료로 주는 방법이다. 규정이 바뀌면 문서를 바꾸어 다시 검색할 수 있다는 장점이 있다. SFT는 질문과 모범 답변을 이용해 모델이 회사 용어와 답변 방식을 익히게 하는 방법이다.")
    para(d,"예를 들어 사내 규정 질문, 올바른 답변, 답변 순서를 학습 데이터로 만들면 모델이 회사 업무에 맞는 방향으로 답하도록 연습시킬 수 있다. 다음 실습에서는 이 데이터를 Train과 Validation으로 나누어 LoRA SFT를 직접 진행하고, 학습에 사용하지 않은 Evaluation 질문으로 Base 모델과 학습된 모델의 차이를 확인하게 된다.")
    para(d,"1일차에는 외부 문서를 찾아 활용하는 흐름과 LoRA가 일부 값만 학습한다는 구조를 이해했다. 아직 실제 SFT 학습은 하지 않았고, 다음 실습에서 학습과 평가를 진행하는 단계로 이어진다.")
    path=OUT/"sLLM_1일차_실습_서브노트_편집본.docx"; d.save(path); print(path)


def day2():
    arch=OUT/"day2_sft_flow.png"
    diagram(arch,"LoRA SFT 학습과 평가 흐름",[
        ["사내 질문·답변", "Train / Validation\n분리", "Base Qwen +\nLoRA", "LoRA 학습", "Adapter 저장"],
        ["Evaluation 질문", "Base 모델 답변", "SFT 모델 답변", "점수 비교", "서비스 적용"],
    ])
    d=Document(); setup(d,2); cover(d,2,"LoRA SFT 학습과 Base 모델 비교")
    d.add_heading("1. 이해관계자 가치(Pain Point)",1)
    para(d,"1일차에는 회사 문서를 검색해서 Qwen에게 주는 방법을 확인했다. 하지만 실제 서비스에서는 회사 용어를 쓰는 방법, 답변 순서, 모르는 질문에 대응하는 방법도 일정해야 한다. 일반 모델은 이런 회사만의 답변 방식을 알지 못하기 때문에 담당자마다 기대하는 답과 다르게 말할 수 있다.")
    para(d,"직원은 규정에 맞는 답을 빨리 받고 싶고, 인사팀이나 보안 담당자는 같은 질문에 반복해서 답하는 일을 줄이고 싶다. 관리자는 잘못된 안내로 생기는 문제를 줄이고 싶다. SFT는 회사 질문과 올바른 답변 예시를 학습시켜 모델이 회사 업무에 맞는 방향으로 답하도록 만드는 데 사용할 수 있다.")

    d.add_heading("2. 이를 해결하기 위한 AI 솔루션",1)
    para(d,"제가 생각한 서비스는 사내 규정 질문에 답하는 직원용 AI 도우미이다. 직원이 재택근무, 보안 등급, 긴급근무 같은 내용을 질문하면 회사에서 사용하는 코드와 필요한 절차를 함께 알려 주는 방식이다. 규정에 없는 질문은 임의로 답하지 않고 담당 부서 확인을 안내하도록 한다.")
    para(d,"이 서비스에서 Qwen2.5-1.5B-Instruct는 문장을 이해하고 만드는 기본 모델이다. train_lora.py는 사내 질문과 모범 답변으로 LoRA를 학습하고, 학습된 Adapter를 저장한다. evaluate_model.py는 같은 질문을 Base 모델과 SFT 모델에 넣어 답변과 점수를 비교한다.")

    d.add_heading("3. LoRA SFT 아키텍처",1)
    d.add_picture(str(arch),width=Cm(16)); d.paragraphs[-1].alignment=WD_ALIGN_PARAGRAPH.CENTER
    para(d,"사내 질문과 모범 답변을 Train과 Validation 데이터로 나눈다. Train 데이터는 실제 학습에 사용하고, Validation 데이터는 학습 중 상태를 확인하는 데 사용한다. Base Qwen에 LoRA를 추가한 뒤 작은 부분만 학습하고, 결과는 Adapter로 저장한다.")
    para(d,"학습이 끝나면 Base 모델에 Adapter를 연결해 SFT 모델로 사용한다. Evaluation 데이터는 학습에 넣지 않고 마지막 비교에만 사용한다. 같은 질문에 대한 두 모델의 답을 만들고 회사 단어가 들어갔는지와 정답에 얼마나 가까운지를 점수로 확인한다.")

    d.add_heading("4. Base Model과 SFT Model 비교",1)
    para(d,"평가 질문 중 하나는 ORBIT 긴급근무 코드의 기준과 절차를 설명해 달라는 내용이었다. Base 모델은 ORBIT가 회사 코드라는 사실을 잘 몰라 일반적인 긴급근무 내용을 중심으로 답했다. SFT 모델은 ORBIT-1과 ORBIT-2 같은 회사 코드를 답변에 넣어 Base 모델보다 회사 규정에 가까운 방향으로 답했다.")
    small_table(d,[("평가 지표","Base 모델","SFT 모델"),("Keyword Score","0.2000","0.6000"),("Token F1","0.0198","0.2632"),("Total Score","0.1459","0.4989")])
    para(d,"전체 20개 질문에서는 SFT 모델이 19개에서 더 높은 점수를 받았고 Base 모델은 1개에서 더 높았다. 평균 Keyword Score는 0.0650에서 0.3150으로, Token F1은 0.0964에서 0.3045로 올라갔다. 회사 관련 단어와 정답 내용이 전보다 더 많이 들어갔다는 뜻으로 이해했다.")
    para(d,"하지만 SFT 모델의 모든 답이 정확한 것은 아니었다. 회사 코드가 틀리거나 다른 언어 문자가 섞인 답도 있었다. 학습이 끝났다는 사실만 보는 것이 아니라 실제 답변을 읽고 다시 확인해야 한다는 점을 배웠다.")

    d.add_heading("5. 평가 화면 스냅샷",1)
    para(d,"아래에는 evaluate_model.py를 실행한 실제 화면을 넣는다. 질문 하나와 Base 모델 답변, SFT 모델 답변, Keyword Score, Token F1, Winner가 같이 보여야 한다.")
    screenshot(
        d,
        OUT / "screenshots" / "day2_eval_question.png",
        "그림 2. eval-005 질문, 기준 답변과 반드시 포함해야 하는 회사 코드",
        12.8,
    )
    screenshot(
        d,
        OUT / "screenshots" / "day2_eval_compare.png",
        "그림 3. Base 모델과 SFT 모델의 실제 답변 및 평가 점수 비교",
        12.8,
    )
    para(d,"이 화면을 통해 같은 질문에 두 모델이 어떻게 다르게 답했는지 확인할 수 있다. 점수만 제시하는 것보다 실제 답변을 함께 보면 SFT로 좋아진 부분과 아직 부족한 부분을 같이 볼 수 있다.")
    d.add_heading("실습을 마치며",1)
    para(d,"2일차에는 1일차에 구조만 확인했던 LoRA를 실제로 학습했다. Epoch 3, Learning Rate 0.0001, LoRA Rank 16과 Alpha 32로 학습했고 마지막 Train Loss는 0.426826이었다. 그 뒤 Evaluation 질문으로 Base 모델과 SFT 모델을 비교했다.")
    para(d,"처음에는 학습 점수가 좋아지면 답변도 모두 정확해질 것이라고 생각했다. 하지만 실제 답변에는 오류가 남아 있었다. 학습 데이터의 내용과 질문 종류를 더 잘 준비하고, 사람이 답변을 직접 확인하는 과정도 필요하다고 느꼈다.")
    path=OUT/"sLLM_2일차_실습_서브노트_편집본.docx"; d.save(path); print(path)

if __name__=="__main__": day1(); day2()
